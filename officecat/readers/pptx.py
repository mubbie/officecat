"""PowerPoint (.pptx) to markdown reader using bounded streaming OOXML parsing."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

from officecat.readers._errors import fail_ooxml_error, safe_stderr
from officecat.readers._ooxml import (
    InvalidArchiveError,
    OoxmlPackage,
    local_tag,
    open_ooxml,
)
from officecat.readers._sanitize import sanitize_inline, sanitize_prose


def _find_child(elem: ET.Element, name: str) -> ET.Element | None:
    for child in elem:
        if local_tag(child.tag) == name:
            return child
    return None


def _get_rel_id(elem: ET.Element) -> str | None:
    for k, v in elem.attrib.items():
        if local_tag(k) == "id" and "}" in k:
            return v
    return elem.get("id")


def _extract_txbody_text(txbody: ET.Element) -> str:
    """Extract text from a DrawingML <p:txBody> element iteratively."""
    paragraphs: list[str] = []
    for child in txbody:
        if local_tag(child.tag) != "p":
            continue
        parts: list[str] = []
        for p_child in child:
            ptag = local_tag(p_child.tag)
            if ptag in ("r", "fld"):
                for r_child in p_child:
                    if local_tag(r_child.tag) == "t" and r_child.text:
                        parts.append(r_child.text)
            elif ptag == "br":
                parts.append("\n")
        paragraphs.append("".join(parts))
    return "\n".join(paragraphs)


def _get_placeholder_info(sp_elem: ET.Element) -> tuple[str | None, str | None] | None:
    """Return (type, idx) for a shape's <p:ph> element, or None."""
    nv = _find_child(sp_elem, "nvSpPr")
    if nv is None:
        return None
    nv_pr = _find_child(nv, "nvPr")
    if nv_pr is None:
        return None
    ph = _find_child(nv_pr, "ph")
    if ph is None:
        return None
    return ph.get("type"), ph.get("idx")


def _is_title_shape(sp_elem: ET.Element) -> bool:
    info = _get_placeholder_info(sp_elem)
    if info is None:
        return False
    ph_type, ph_idx = info
    if ph_type in ("title", "ctrTitle"):
        return True
    if ph_type is None and ph_idx == "0":
        return True
    return False


def _get_pic_name(pic_elem: ET.Element) -> str:
    nv = _find_child(pic_elem, "nvPicPr")
    if nv is not None:
        cnv = _find_child(nv, "cNvPr")
        if cnv is not None:
            return cnv.get("name") or ""
    return ""


def _classify_pic_kind(pic_elem: ET.Element) -> str:
    """Classify a <p:pic> element as Video, Audio, Media, or Image."""
    nv = _find_child(pic_elem, "nvPicPr")
    if nv is None:
        return "Image"

    nv_pr = _find_child(nv, "nvPr")
    if nv_pr is not None:
        has_media_ext = False
        for node in nv_pr.iter():
            tag = local_tag(node.tag)
            if tag in ("videoFile", "quickTimeFile"):
                return "Video"
            if tag in ("audioFile", "audioCd", "wavAudioFile"):
                return "Audio"
            if tag == "media":
                has_media_ext = True
        if has_media_ext:
            return "Media"

    cnv = _find_child(nv, "cNvPr")
    if cnv is not None:
        for child in cnv:
            if (
                local_tag(child.tag) == "hlinkClick"
                and (child.get("action") or "").lower() == "ppaction://media"
            ):
                return "Media"

    return "Image"


def _find_table_dimensions(gf_elem: ET.Element) -> tuple[int, int] | None:
    """Return (rows, cols) if a <p:graphicFrame> contains an <a:tbl>."""
    graphic = _find_child(gf_elem, "graphic")
    if graphic is None:
        return None
    gdata = _find_child(graphic, "graphicData")
    if gdata is None:
        return None
    tbl = _find_child(gdata, "tbl")
    if tbl is None:
        return None

    rows = 0
    max_row_cols = 0
    grid_cols = 0
    for child in tbl:
        ctag = local_tag(child.tag)
        if ctag == "tblGrid":
            grid_cols = sum(1 for gc in child if local_tag(gc.tag) == "gridCol")
        elif ctag == "tr":
            rows += 1
            tc_count = sum(1 for tc in child if local_tag(tc.tag) == "tc")
            if tc_count > max_row_cols:
                max_row_cols = tc_count

    cols = grid_cols if grid_cols > 0 else max_row_cols
    return rows, cols


def _extract_notes_text(pkg: OoxmlPackage, slide_path: str) -> str:
    rels = pkg.read_rels(slide_path)
    notes_path: str | None = None
    for rel_type, target in rels.values():
        if rel_type.endswith("/notesSlide"):
            notes_path = target
            break
    if notes_path is None or not pkg.has_member(notes_path):
        return ""

    notes_root = pkg.parse_xml(notes_path)
    csld = _find_child(notes_root, "cSld")
    if csld is None:
        return ""
    sp_tree = _find_child(csld, "spTree")
    if sp_tree is None:
        return ""

    for shape in sp_tree:
        if local_tag(shape.tag) != "sp":
            continue
        ph = _get_placeholder_info(shape)
        if ph is not None and ph[0] == "body":
            txbody = _find_child(shape, "txBody")
            if txbody is None:
                return ""
            return sanitize_prose(_extract_txbody_text(txbody)).strip()
    return ""


def _resolve_presentation_path(pkg: OoxmlPackage) -> str:
    rels = pkg.read_rels("")
    for rel_type, target in rels.values():
        if rel_type.endswith("/officeDocument"):
            if pkg.has_member(target):
                return target
    if pkg.has_member("ppt/presentation.xml"):
        return "ppt/presentation.xml"
    raise InvalidArchiveError("Missing ppt/presentation.xml")


def _list_slide_paths(pkg: OoxmlPackage, pres_path: str) -> list[str]:
    pres_root = pkg.parse_xml(pres_path)
    pres_rels = pkg.read_rels(pres_path)
    sld_id_lst = _find_child(pres_root, "sldIdLst")
    if sld_id_lst is None:
        return []

    slide_paths: list[str] = []
    for sld_id in sld_id_lst:
        if local_tag(sld_id.tag) != "sldId":
            continue
        rid = _get_rel_id(sld_id)
        if rid is None:
            continue
        rel = pres_rels.get(rid)
        if rel is None:
            continue
        _rel_type, target = rel
        if not pkg.has_member(target):
            raise InvalidArchiveError(f"Missing slide part: {target}")
        slide_paths.append(target)
    return slide_paths


def to_markdown(
    path: Path,
    *,
    head: int | None = None,
    slide: int | None = None,
    **_kwargs,
) -> str:
    """Convert a pptx file to markdown."""
    try:
        with open_ooxml(path, ".pptx") as pkg:
            pres_path = _resolve_presentation_path(pkg)
            slide_paths = _list_slide_paths(pkg, pres_path)
            total_slides = len(slide_paths)

            if slide is not None:
                if slide < 1 or slide > total_slides:
                    safe_stderr(
                        f"Error: Slide {slide} not found. "
                        f"Document has {total_slides} slides."
                    )
                    raise SystemExit(1)
                selected = [(slide, slide_paths[slide - 1])]
            else:
                selected = list(enumerate(slide_paths, start=1))

            sections: list[str] = []
            line_count = 0

            for i, slide_path in selected:
                slide_root = pkg.parse_xml(slide_path)
                is_hidden = slide_root.get("show") == "0"

                csld = _find_child(slide_root, "cSld")
                sp_tree = _find_child(csld, "spTree") if csld is not None else None

                title_elem: ET.Element | None = None
                title_text: str | None = None

                if sp_tree is not None:
                    for shape in sp_tree:
                        if local_tag(shape.tag) == "sp" and _is_title_shape(shape):
                            title_elem = shape
                            txbody = _find_child(shape, "txBody")
                            if txbody is not None:
                                raw = _extract_txbody_text(txbody)
                                cleaned = sanitize_inline(raw).strip()
                                title_text = cleaned or None
                            break

                hidden_tag = " (Hidden)" if is_hidden else ""
                if title_text:
                    heading = f"## Slide {i}{hidden_tag}: {title_text}"
                else:
                    heading = f"## Slide {i}{hidden_tag}"

                body_lines: list[str] = [heading, ""]

                if sp_tree is not None:
                    for shape in sp_tree:
                        if shape is title_elem:
                            continue
                        stag = local_tag(shape.tag)
                        if stag == "pic":
                            pic_name = sanitize_inline(_get_pic_name(shape))
                            pic_kind = _classify_pic_kind(shape)
                            body_lines.append(f"*[{pic_kind}: {pic_name}]*")
                        elif stag == "grpSp":
                            body_lines.append("*[Grouped content]*")
                        elif stag == "graphicFrame":
                            dims = _find_table_dimensions(shape)
                            if dims is not None:
                                rows, cols = dims
                                body_lines.append(f"*[Table: {rows}x{cols}]*")
                        elif stag == "sp":
                            txbody = _find_child(shape, "txBody")
                            if txbody is not None:
                                text = sanitize_prose(
                                    _extract_txbody_text(txbody)
                                ).strip()
                                if text:
                                    body_lines.append(text)

                notes_text = _extract_notes_text(pkg, slide_path)
                if notes_text:
                    body_lines.append("")
                    note_lines = notes_text.splitlines()
                    body_lines.append(f"> **Notes:** {note_lines[0]}")
                    for extra_line in note_lines[1:]:
                        body_lines.append(f"> {extra_line}")

                section = "\n".join(body_lines)
                if sections:
                    line_count += 3  # "\n\n---\n\n" separator adds 3 lines
                sections.append(section)
                line_count += section.count("\n") + 1

                if head is not None and line_count >= head:
                    break

            return "\n\n---\n\n".join(sections)
    except SystemExit:
        raise
    except Exception as exc:
        fail_ooxml_error(path, exc)
