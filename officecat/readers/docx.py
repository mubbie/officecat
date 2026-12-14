"""Word (.docx) to markdown reader using bounded streaming OOXML parsing."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

from officecat.readers import _ooxml
from officecat.readers._errors import fail_ooxml_error
from officecat.readers._ooxml import (
    MAX_PARSE_XML_ELEMENTS,
    MAX_XML_PART_BYTES,
    InvalidArchiveError,
    OoxmlPackage,
    UnsafeArchiveError,
    local_tag,
    open_ooxml,
)
from officecat.readers._sanitize import escape_cell, sanitize_inline, sanitize_prose

MAX_TABLE_NESTING = 16
MAX_TABLE_COLS = 500
MAX_TEXTBOX_NESTING = 16

# Markup Compatibility prefixes whose DrawingML/WordprocessingML content we read.
_UNDERSTOOD_MC_PREFIXES = frozenset(
    {
        "wps",
        "wpg",
        "wpc",
        "wp",
        "wp14",
        "w",
        "w14",
        "w15",
        "w16",
        "v",
        "a",
        "r",
        "m",
        "mc",
    }
)

_SKIP_INLINE_TAGS = frozenset(
    {
        "pPr",
        "rPr",
        "del",
        "delText",
        "moveFrom",
        "instrText",
        "delInstrText",
        "fldData",
        "proofErr",
        "sdtPr",
        "sectPr",
        "tblPr",
        "tblGrid",
        "trPr",
        "tcPr",
    }
)


def _classify_style(style_name: str | None) -> str | None:
    """Map a docx paragraph style name to a markdown heading prefix or None."""
    if style_name is None:
        return None
    name = style_name.lower().strip()
    if "heading 1" in name or name in ("heading1", "title"):
        return "# "
    if "heading 2" in name or name == "heading2":
        return "## "
    if "heading 3" in name or name == "heading3":
        return "### "
    if (
        "heading 4" in name
        or "heading 5" in name
        or "heading 6" in name
        or name in ("heading4", "heading5", "heading6")
    ):
        return "#### "
    if "list" in name:
        return "- "
    return None


def _load_style_map(pkg: OoxmlPackage, doc_path: str) -> dict[str, str]:
    """Build {styleId: styleName} map from word/styles.xml if present."""
    rels = pkg.read_rels(doc_path)
    styles_path: str | None = None
    for rel_type, target in rels.values():
        if rel_type.endswith("/styles"):
            styles_path = target
            break
    if styles_path is None and pkg.has_member("word/styles.xml"):
        styles_path = "word/styles.xml"
    if styles_path is None or not pkg.has_member(styles_path):
        return {}

    styles: dict[str, str] = {}
    ancestors: list[ET.Element] = []
    in_style = False
    total_elems = 0
    elem_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS
    for event, elem, depth in pkg.iterparse_xml(
        styles_path, max_bytes=MAX_XML_PART_BYTES
    ):
        tag = local_tag(elem.tag)
        if event == "start":
            ancestors.append(elem)
            total_elems += 1
            if total_elems > elem_limit:
                raise UnsafeArchiveError(
                    "XML part exceeds safe element count limit."
                )
            if depth == 2 and tag == "style":
                in_style = True
            continue
        ancestors.pop()
        parent = ancestors[-1] if ancestors else None
        if depth == 2 and tag == "style":
            in_style = False
            style_id: str | None = None
            for k, v in elem.attrib.items():
                if local_tag(k) == "styleId":
                    style_id = v
                    break
            if style_id:
                for child in elem:
                    if local_tag(child.tag) == "name":
                        for k, v in child.attrib.items():
                            if local_tag(k) == "val":
                                styles[style_id] = v
                                break
                        break
            elem.clear()
            if parent is not None and len(parent) >= 512:
                parent.clear()
        elif not in_style and depth >= 2:
            elem.clear()
            if parent is not None and len(parent) >= 512:
                parent.clear()
    return styles


def _extract_paragraph_style_id(p_elem: ET.Element) -> str | None:
    for child in p_elem:
        if local_tag(child.tag) == "pPr":
            for prop in child:
                if local_tag(prop.tag) == "pStyle":
                    for k, v in prop.attrib.items():
                        if local_tag(k) == "val":
                            return v
            break
    return None


def _select_alternate_content(ac_elem: ET.Element) -> ET.Element | None:
    """Pick the first understood <mc:Choice>, or fall back to <mc:Fallback>."""
    fallback: ET.Element | None = None
    for child in ac_elem:
        ctag = local_tag(child.tag)
        if ctag == "Choice":
            requires = (child.get("Requires") or "").strip()
            if requires and all(
                tok in _UNDERSTOOD_MC_PREFIXES for tok in requires.split()
            ):
                return child
        elif ctag == "Fallback" and fallback is None:
            fallback = child
    return fallback


def _extract_paragraph_and_textboxes(
    p_elem: ET.Element,
    styles: dict[str, str],
    *,
    table_depth: int = 0,
    txbx_depth: int = 0,
    inline_textboxes: bool = False,
) -> tuple[str, list[str]]:
    """Extract visible text from a <w:p> and collect embedded text-box blocks."""
    parts: list[str] = []
    extra_blocks: list[str] = []
    # Explicit stack avoids Python recursion on adversarial XML.
    stack: list[ET.Element] = list(reversed(list(p_elem)))
    while stack:
        node = stack.pop()
        tag = local_tag(node.tag)
        if tag in _SKIP_INLINE_TAGS:
            continue
        if tag == "AlternateContent":
            chosen = _select_alternate_content(node)
            if chosen is not None:
                stack.extend(reversed(list(chosen)))
            continue
        if tag == "txbxContent":
            if txbx_depth < MAX_TEXTBOX_NESTING:
                extra_blocks.extend(
                    _extract_txbx_blocks(
                        node,
                        styles,
                        table_depth=table_depth,
                        txbx_depth=txbx_depth + 1,
                        inline_textboxes=inline_textboxes,
                    )
                )
            continue
        if tag == "t":
            if node.text:
                parts.append(node.text)
        elif tag == "tab":
            parts.append("\t")
        elif tag in ("br", "cr"):
            parts.append("\n")
        elif tag == "noBreakHyphen":
            parts.append("-")
        else:
            children = list(node)
            if children:
                stack.extend(reversed(children))
    return "".join(parts), extra_blocks


def _format_paragraph_blocks(
    p_elem: ET.Element,
    styles: dict[str, str],
    *,
    table_depth: int = 0,
    txbx_depth: int = 0,
) -> list[str]:
    """Format a <w:p> and any anchored text boxes as separate markdown blocks."""
    raw_text, extra_blocks = _extract_paragraph_and_textboxes(
        p_elem,
        styles,
        table_depth=table_depth,
        txbx_depth=txbx_depth,
    )
    style_id = _extract_paragraph_style_id(p_elem)
    style_name = styles.get(style_id, style_id) if style_id is not None else None
    prefix = _classify_style(style_name)
    if prefix and prefix.startswith("#"):
        text = sanitize_inline(raw_text).strip()
    else:
        text = sanitize_prose(raw_text).strip()

    out: list[str] = []
    if text:
        out.append(f"{prefix}{text}" if prefix else text)
    out.extend(extra_blocks)
    return out


def _extract_txbx_blocks(
    txbx_elem: ET.Element,
    styles: dict[str, str],
    *,
    table_depth: int,
    txbx_depth: int,
    inline_textboxes: bool = False,
) -> list[str]:
    """Extract paragraph/table blocks from a <w:txbxContent> container."""
    blocks: list[str] = []
    stack: list[ET.Element] = list(reversed(list(txbx_elem)))
    while stack:
        node = stack.pop()
        tag = local_tag(node.tag)
        if tag in _SKIP_INLINE_TAGS:
            continue
        if tag == "AlternateContent":
            chosen = _select_alternate_content(node)
            if chosen is not None:
                stack.extend(reversed(list(chosen)))
            continue
        if tag == "p":
            if inline_textboxes:
                raw_text, sub_blocks = _extract_paragraph_and_textboxes(
                    node,
                    styles,
                    table_depth=table_depth,
                    txbx_depth=txbx_depth,
                    inline_textboxes=True,
                )
                txt = raw_text.strip()
                if txt:
                    blocks.append(txt)
                blocks.extend(sub_blocks)
            else:
                blocks.extend(
                    _format_paragraph_blocks(
                        node,
                        styles,
                        table_depth=table_depth,
                        txbx_depth=txbx_depth,
                    )
                )
        elif tag == "tbl":
            next_depth = table_depth + 1
            if next_depth > MAX_TABLE_NESTING:
                raise UnsafeArchiveError(
                    "Table nesting depth exceeds safe limit."
                )
            if inline_textboxes:
                txt = _extract_cell_text(node, base_table_depth=next_depth).strip()
                if txt:
                    blocks.append(txt)
            else:
                md_table = _table_element_to_markdown(
                    node, base_table_depth=next_depth
                )
                if md_table:
                    blocks.append(md_table)
        elif tag in ("sdt", "sdtContent", "ins", "moveTo"):
            children = list(node)
            if children:
                stack.extend(reversed(children))
    return blocks


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    """Extract visible text from a <w:p> element iteratively."""
    raw_text, extra_blocks = _extract_paragraph_and_textboxes(
        p_elem, {}, inline_textboxes=True
    )
    if not extra_blocks:
        return raw_text
    parts = [raw_text.strip()] if raw_text.strip() else []
    parts.extend(b.strip() for b in extra_blocks if b.strip())
    return "\n".join(parts)


def _extract_cell_text(tc_elem: ET.Element, *, base_table_depth: int = 0) -> str:
    """Extract text from a <w:tc> element iteratively, including nested tables."""
    segments: list[str] = []
    # Stack entries are (element, table_nesting_depth).
    stack: list[tuple[ET.Element, int]] = [
        (child, base_table_depth) for child in reversed(list(tc_elem))
    ]
    while stack:
        node, tbl_depth = stack.pop()
        tag = local_tag(node.tag)
        if tag in _SKIP_INLINE_TAGS:
            continue
        if tag == "AlternateContent":
            chosen = _select_alternate_content(node)
            if chosen is not None:
                for child in reversed(list(chosen)):
                    stack.append((child, tbl_depth))
            continue
        if tag == "p":
            raw_text, extra_blocks = _extract_paragraph_and_textboxes(
                node,
                {},
                table_depth=tbl_depth,
                inline_textboxes=True,
            )
            txt = raw_text.strip()
            if txt:
                segments.append(txt)
            for extra in extra_blocks:
                cleaned = extra.strip()
                if cleaned:
                    segments.append(cleaned)
        elif tag == "tbl":
            next_depth = tbl_depth + 1
            if next_depth > MAX_TABLE_NESTING:
                raise UnsafeArchiveError(
                    "Table nesting depth exceeds safe limit."
                )
            for child in reversed(list(node)):
                stack.append((child, next_depth))
        elif tag in ("tr", "tc", "sdt", "sdtContent", "ins", "moveTo"):
            for child in reversed(list(node)):
                stack.append((child, tbl_depth))
    return " ".join(segments)


def _table_element_to_markdown(
    tbl_elem: ET.Element,
    *,
    max_lines: int | None = None,
    base_table_depth: int = 1,
) -> str:
    """Convert a <w:tbl> element to a markdown pipe table."""
    rows: list[list[str]] = []
    truncated_cols = False
    # Need at most max_lines rows (header + sep + data rows >= max_lines).
    max_rows = max(max_lines, 1) if max_lines is not None else None

    for child in tbl_elem:
        if local_tag(child.tag) != "tr":
            continue
        row_text: list[str] = []
        for cell_node in child:
            if local_tag(cell_node.tag) != "tc":
                continue
            if len(row_text) >= MAX_TABLE_COLS:
                truncated_cols = True
                break
            row_text.append(
                escape_cell(
                    _extract_cell_text(
                        cell_node, base_table_depth=base_table_depth
                    )
                )
            )
        if row_text:
            rows.append(row_text)
        if max_rows is not None and len(rows) >= max_rows:
            break

    if not rows:
        return ""

    col_count = max(len(r) for r in rows)
    headers = rows[0] + [""] * (col_count - len(rows[0]))

    lines: list[str] = [
        "| " + " | ".join(headers[:col_count]) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]

    for row in rows[1:]:
        padded = row + [""] * (col_count - len(row))
        lines.append("| " + " | ".join(padded[:col_count]) + " |")

    if truncated_cols:
        lines.append("")
        lines.append(f"*Table truncated to {MAX_TABLE_COLS} columns.*")

    return "\n".join(lines)


def _resolve_document_path(pkg: OoxmlPackage) -> str:
    rels = pkg.read_rels("")
    for rel_type, target in rels.values():
        if rel_type.endswith("/officeDocument"):
            if pkg.has_member(target):
                return target
    if pkg.has_member("word/document.xml"):
        return "word/document.xml"
    raise InvalidArchiveError("Missing word/document.xml")


def to_markdown(path: Path, *, head: int | None = None, **_kwargs) -> str:
    """Convert a docx file to markdown, preserving paragraph/table order."""
    try:
        with open_ooxml(path, ".docx") as pkg:
            doc_path = _resolve_document_path(pkg)
            styles = _load_style_map(pkg, doc_path)

            blocks: list[str] = []
            line_count = 0
            body_depth: int | None = None
            body_elem: ET.Element | None = None
            table_depth = 0
            p_depth: int | None = None
            p_elems = 0
            tbl_elems = 0
            unknown_elems = 0
            unknown_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS
            container_depths: list[int] = []
            ancestors: list[ET.Element] = []

            for event, elem, depth in pkg.iterparse_xml(
                doc_path, max_bytes=MAX_XML_PART_BYTES
            ):
                tag = local_tag(elem.tag)

                if event == "start":
                    ancestors.append(elem)
                    if body_depth is None:
                        if tag == "body":
                            body_depth = depth
                            body_elem = elem
                            container_depths.append(depth)
                        elif depth >= 2:
                            unknown_elems += 1
                            if unknown_elems > unknown_limit:
                                raise UnsafeArchiveError(
                                    "XML part exceeds safe element count limit."
                                )
                    else:
                        if tag == "tbl":
                            if table_depth == 0:
                                tbl_elems = 0
                            table_depth += 1
                            if table_depth > MAX_TABLE_NESTING:
                                raise UnsafeArchiveError(
                                    "Table nesting depth exceeds safe limit."
                                )
                        elif (
                            tag == "sdtContent"
                            and table_depth == 0
                            and p_depth is None
                            and container_depths
                            and depth == container_depths[-1] + 2
                        ):
                            container_depths.append(depth)
                        elif (
                            tag == "p"
                            and table_depth == 0
                            and p_depth is None
                            and container_depths
                            and depth == container_depths[-1] + 1
                        ):
                            p_depth = depth
                            p_elems = 0

                        if p_depth is not None:
                            p_elems += 1
                            if p_elems > MAX_PARSE_XML_ELEMENTS:
                                raise UnsafeArchiveError(
                                    "XML part exceeds safe element count limit."
                                )
                        elif table_depth > 0:
                            tbl_elems += 1
                            if tbl_elems > unknown_limit * 2:
                                raise UnsafeArchiveError(
                                    "XML part exceeds safe element count limit."
                                )
                        elif tag != "sdtContent":
                            unknown_elems += 1
                            if unknown_elems > unknown_limit:
                                raise UnsafeArchiveError(
                                    "XML part exceeds safe element count limit."
                                )
                    continue

                # event == "end"
                ancestors.pop()
                parent = ancestors[-1] if ancestors else None
                if body_depth is None:
                    if depth >= 2:
                        elem.clear()
                        if parent is not None and len(parent) >= 512:
                            parent.clear()
                    continue

                if depth == body_depth and tag == "body":
                    break

                if (
                    container_depths
                    and depth == container_depths[-1]
                    and tag == "sdtContent"
                ):
                    container_depths.pop()
                    elem.clear()
                    continue

                if tag == "tbl":
                    table_depth -= 1
                    if (
                        table_depth == 0
                        and container_depths
                        and depth == container_depths[-1] + 1
                    ):
                        remaining = (
                            max(head - line_count, 1)
                            if head is not None
                            else None
                        )
                        md_table = _table_element_to_markdown(
                            elem, max_lines=remaining
                        )
                        elem.clear()
                        if (
                            body_elem is not None
                            and len(container_depths) == 1
                            and depth == body_depth + 1
                            and len(body_elem) >= 256
                        ):
                            body_elem.clear()
                        if md_table:
                            if blocks:
                                line_count += 1
                            blocks.append(md_table)
                            line_count += md_table.count("\n") + 1
                            if head is not None and line_count >= head:
                                break
                    continue

                if (
                    tag == "p"
                    and table_depth == 0
                    and container_depths
                    and depth == container_depths[-1] + 1
                ):
                    if p_depth == depth:
                        p_depth = None
                    para_blocks = _format_paragraph_blocks(elem, styles)
                    elem.clear()
                    if (
                        body_elem is not None
                        and len(container_depths) == 1
                        and depth == body_depth + 1
                        and len(body_elem) >= 256
                    ):
                        body_elem.clear()

                    if not para_blocks:
                        unknown_elems += 1
                        if unknown_elems > unknown_limit:
                            raise UnsafeArchiveError(
                                "XML part exceeds safe element count limit."
                            )
                        continue

                    hit_head = False
                    for block in para_blocks:
                        if blocks:
                            line_count += 1
                        blocks.append(block)
                        line_count += block.count("\n") + 1
                        if head is not None and line_count >= head:
                            hit_head = True
                            break
                    if hit_head:
                        break
                    continue

                # Free non-content direct children of body so memory stays bounded.
                if (
                    table_depth == 0
                    and container_depths
                    and depth == container_depths[-1] + 1
                    and tag != "sdt"
                ):
                    elem.clear()

                if (
                    body_elem is not None
                    and table_depth == 0
                    and len(container_depths) == 1
                    and depth == body_depth + 1
                    and len(body_elem) >= 256
                ):
                    body_elem.clear()

            return "\n\n".join(blocks)
    except SystemExit:
        raise
    except Exception as exc:
        fail_ooxml_error(path, exc)
