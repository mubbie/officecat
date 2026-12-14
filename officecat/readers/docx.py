"""Word (.docx) to markdown reader using bounded streaming OOXML parsing."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

from officecat.readers._errors import fail_ooxml_error
from officecat.readers._ooxml import (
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
    for event, elem, _depth in pkg.iterparse_xml(
        styles_path, max_bytes=MAX_XML_PART_BYTES
    ):
        if event == "end" and local_tag(elem.tag) == "style":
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


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    """Extract visible text from a <w:p> element iteratively."""
    parts: list[str] = []
    # Explicit stack avoids Python recursion on adversarial XML.
    stack: list[ET.Element] = list(reversed(list(p_elem)))
    while stack:
        node = stack.pop()
        tag = local_tag(node.tag)
        if tag in ("pPr", "rPr", "del", "instrText", "fldSimple", "proofErr"):
            if tag == "fldSimple":
                # Keep visible runs inside simple fields.
                stack.extend(reversed(list(node)))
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
    return "".join(parts)


def _extract_cell_text(tc_elem: ET.Element) -> str:
    """Extract text from a <w:tc> element iteratively, including nested tables."""
    segments: list[str] = []
    # Stack entries are (element, table_nesting_depth).
    stack: list[tuple[ET.Element, int]] = [
        (child, 0) for child in reversed(list(tc_elem))
    ]
    while stack:
        node, tbl_depth = stack.pop()
        tag = local_tag(node.tag)
        if tag == "p":
            txt = _extract_paragraph_text(node).strip()
            if txt:
                segments.append(txt)
        elif tag == "tbl":
            next_depth = tbl_depth + 1
            if next_depth > MAX_TABLE_NESTING:
                raise UnsafeArchiveError(
                    "Table nesting depth exceeds safe limit."
                )
            for child in reversed(list(node)):
                stack.append((child, next_depth))
        elif tag in ("tr", "tc", "sdt", "sdtContent"):
            for child in reversed(list(node)):
                stack.append((child, tbl_depth))
    return " ".join(segments)


def _table_element_to_markdown(
    tbl_elem: ET.Element, *, max_lines: int | None = None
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
            row_text.append(escape_cell(_extract_cell_text(cell_node)))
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
            container_depths: list[int] = []

            for event, elem, depth in pkg.iterparse_xml(
                doc_path, max_bytes=MAX_XML_PART_BYTES
            ):
                tag = local_tag(elem.tag)

                if event == "start":
                    if body_depth is None:
                        if tag == "body":
                            body_depth = depth
                            body_elem = elem
                            container_depths.append(depth)
                    else:
                        if tag == "tbl":
                            table_depth += 1
                            if table_depth > MAX_TABLE_NESTING:
                                raise UnsafeArchiveError(
                                    "Table nesting depth exceeds safe limit."
                                )
                        elif (
                            tag == "sdtContent"
                            and table_depth == 0
                            and container_depths
                            and depth == container_depths[-1] + 2
                        ):
                            container_depths.append(depth)
                    continue

                # event == "end"
                if body_depth is None:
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
                    raw_text = _extract_paragraph_text(elem)
                    style_id = _extract_paragraph_style_id(elem)
                    elem.clear()

                    style_name = (
                        styles.get(style_id, style_id)
                        if style_id is not None
                        else None
                    )
                    prefix = _classify_style(style_name)
                    if prefix and prefix.startswith("#"):
                        text = sanitize_inline(raw_text).strip()
                    else:
                        text = sanitize_prose(raw_text).strip()

                    if not text:
                        continue

                    block = f"{prefix}{text}" if prefix else text
                    if blocks:
                        line_count += 1
                    blocks.append(block)
                    line_count += block.count("\n") + 1
                    if head is not None and line_count >= head:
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
