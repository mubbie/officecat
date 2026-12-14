"""Excel (.xlsx) to markdown reader using bounded streaming OOXML parsing."""

from __future__ import annotations

import datetime
import math
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path

from officecat.readers._errors import fail_ooxml_error, safe_stderr
from officecat.readers._ooxml import (
    MAX_STREAM_PART_BYTES,
    MAX_XML_PART_BYTES,
    InvalidArchiveError,
    OoxmlPackage,
    UnsafeArchiveError,
    local_tag,
    open_ooxml,
)
from officecat.readers._sanitize import (
    col_letter,
    decode_ooxml_escapes,
    escape_cell,
    sanitize_inline,
)

DEFAULT_ROW_CAP = 500
DEFAULT_COL_CAP = 256
MAX_COL_CAP = 16_384
ROW_COUNT_SCAN_LIMIT = 10_000
MAX_SHARED_STRINGS = 5_000_000
MAX_TOTAL_CELLS = 10_000_000

_BUILTIN_DATE_FMTS = {
    14, 15, 16, 17, 27, 28, 29, 30, 31, 36,
    50, 51, 52, 53, 54, 55, 56, 57, 58,
}
_BUILTIN_TIME_FMTS = {18, 19, 20, 21, 32, 33, 34, 35, 45, 46, 47}
_BUILTIN_DATETIME_FMTS = {22}

_QUOTED_OR_ESCAPED_RE = re.compile(r'"[^"]*"|\\.|_.|\*.')
_BRACKET_RE = re.compile(r"\[[^\]]*\]")
_DURATION_RE = re.compile(r"\[[hms]+\]", re.IGNORECASE)

# Cell values collected during pass 1: either resolved text or ("sst", index).
_CellToken = str | tuple[str, int]


def _format_cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if hasattr(value, "isoformat"):
        return str(value.isoformat())
    return str(value)


def _col_index_from_ref(ref: str) -> int | None:
    """Parse 0-based column index from an A1-style cell reference."""
    col = 0
    letters = 0
    for ch in ref:
        o = ord(ch)
        if 65 <= o <= 90:
            letters += 1
            if letters > 6:
                return MAX_COL_CAP + 1
            col = col * 26 + (o - 64)
        elif 97 <= o <= 122:
            letters += 1
            if letters > 6:
                return MAX_COL_CAP + 1
            col = col * 26 + (o - 96)
        else:
            break
    if letters == 0 or col <= 0:
        return None
    return col - 1


def _classify_format_code(code: str) -> str | None:
    """Classify an Excel custom number format code as date/time/datetime/timedelta."""
    # Only inspect the first (positive) section.
    first_section = code.split(";")[0]
    cleaned = _QUOTED_OR_ESCAPED_RE.sub("", first_section)
    if _DURATION_RE.search(cleaned):
        return "timedelta"
    cleaned = _BRACKET_RE.sub("", cleaned).lower()
    has_date = ("y" in cleaned) or ("d" in cleaned)
    has_time = ("h" in cleaned) or ("s" in cleaned)
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    return None


def _load_style_date_kinds(
    pkg: OoxmlPackage, wb_rels: dict[str, tuple[str, str]]
) -> list[str | None]:
    """Return a list mapping cell style index `s` -> date/time kind or None."""
    styles_path: str | None = None
    for rel_type, target in wb_rels.values():
        if rel_type.endswith("/styles"):
            styles_path = target
            break
    if styles_path is None and pkg.has_member("xl/styles.xml"):
        styles_path = "xl/styles.xml"
    if styles_path is None or not pkg.has_member(styles_path):
        return []

    root = pkg.parse_xml(styles_path, max_bytes=MAX_XML_PART_BYTES)
    custom_fmts: dict[int, str | None] = {}
    xf_kinds: list[str | None] = []

    for child in root:
        ctag = local_tag(child.tag)
        if ctag == "numFmts":
            for nf in child:
                if local_tag(nf.tag) != "numFmt":
                    continue
                nid_s = nf.get("numFmtId")
                code = nf.get("formatCode")
                if nid_s is not None and code is not None:
                    try:
                        custom_fmts[int(nid_s)] = _classify_format_code(code)
                    except ValueError:
                        pass
        elif ctag == "cellXfs":
            for xf in child:
                if local_tag(xf.tag) != "xf":
                    continue
                nid_s = xf.get("numFmtId")
                kind: str | None = None
                if nid_s is not None:
                    try:
                        nid = int(nid_s)
                    except ValueError:
                        nid = -1
                    if nid in _BUILTIN_DATE_FMTS:
                        kind = "date"
                    elif nid in _BUILTIN_TIME_FMTS:
                        kind = "time"
                    elif nid in _BUILTIN_DATETIME_FMTS:
                        kind = "datetime"
                    elif nid in custom_fmts:
                        kind = custom_fmts[nid]
                xf_kinds.append(kind)

    return xf_kinds


def _format_excel_serial(val: float, kind: str, *, date1904: bool) -> str:
    """Format an Excel serial float according to its date/time kind."""
    if math.isnan(val) or math.isinf(val):
        return _format_cell(val)

    if kind == "timedelta":
        if abs(val) > 3_650_000:
            return _format_cell(val)
        total_secs = val * 86400.0
        if abs(total_secs - round(total_secs)) < 1e-3:
            total_secs = float(round(total_secs))
        return str(datetime.timedelta(seconds=total_secs))

    if val < 0 or val > 2_958_465:
        return _format_cell(val)

    whole = int(math.floor(val))
    frac = val - whole
    secs_float = frac * 86400.0
    if abs(secs_float - round(secs_float)) < 1e-3:
        secs_int = int(round(secs_float))
        micros = 0
        if secs_int >= 86400:
            whole += secs_int // 86400
            secs_int %= 86400
    else:
        secs_int = int(secs_float)
        micros = int(round((secs_float - secs_int) * 1_000_000))
        if micros >= 1_000_000:
            micros -= 1_000_000
            secs_int += 1
        if secs_int >= 86400:
            whole += secs_int // 86400
            secs_int %= 86400

    hours, rem = divmod(secs_int, 3600)
    minutes, seconds = divmod(rem, 60)

    if kind == "time" and whole == 0:
        return datetime.time(hours, minutes, seconds, micros).isoformat()

    try:
        if date1904:
            base = datetime.date(1904, 1, 1) + datetime.timedelta(days=whole)
        elif whole < 60:
            base = datetime.date(1899, 12, 31) + datetime.timedelta(days=whole)
        else:
            base = datetime.date(1899, 12, 30) + datetime.timedelta(days=whole)
    except OverflowError:
        return _format_cell(val)

    if kind == "date" and secs_int == 0 and micros == 0:
        return base.isoformat()

    return datetime.datetime(
        base.year, base.month, base.day, hours, minutes, seconds, micros
    ).isoformat()


def _extract_si_text(elem: ET.Element) -> str:
    """Extract text from <si> or <is>, skipping phonetic <rPh> runs."""
    parts: list[str] = []
    for child in elem:
        ctag = local_tag(child.tag)
        if ctag == "t":
            if child.text:
                parts.append(child.text)
        elif ctag == "r":
            for r_child in child:
                if local_tag(r_child.tag) == "t" and r_child.text:
                    parts.append(r_child.text)
    return decode_ooxml_escapes("".join(parts))


def _load_needed_shared_strings(
    pkg: OoxmlPackage,
    wb_rels: dict[str, tuple[str, str]],
    needed: set[int],
) -> dict[int, str]:
    """Stream xl/sharedStrings.xml keeping only indices present in `needed`."""
    if not needed:
        return {}

    sst_path: str | None = None
    for rel_type, target in wb_rels.values():
        if rel_type.endswith("/sharedStrings"):
            sst_path = target
            break
    if sst_path is None and pkg.has_member("xl/sharedStrings.xml"):
        sst_path = "xl/sharedStrings.xml"
    if sst_path is None or not pkg.has_member(sst_path):
        return {}

    max_needed = max(needed)
    found: dict[int, str] = {}
    si_index = 0
    sst_root: ET.Element | None = None

    for event, elem, depth in pkg.iterparse_xml(
        sst_path, max_bytes=MAX_STREAM_PART_BYTES
    ):
        tag = local_tag(elem.tag)
        if event == "start":
            if depth == 1:
                sst_root = elem
            continue

        if depth == 2 and tag == "si":
            if si_index in needed:
                found[si_index] = _extract_si_text(elem)
            elem.clear()
            if sst_root is not None and len(sst_root) >= 512:
                sst_root.clear()
            si_index += 1
            if si_index > max_needed or len(found) == len(needed):
                break
            if si_index >= MAX_SHARED_STRINGS:
                raise UnsafeArchiveError(
                    "Shared strings table exceeds safe size limit."
                )

    return found


@dataclass
class _SheetData:
    name: str
    header_row: dict[int, _CellToken] = field(default_factory=dict)
    has_header: bool = False
    data_rows: list[dict[int, _CellToken]] = field(default_factory=list)
    total_rows: int = 0
    row_count_capped: bool = False
    min_col_kept: int | None = None
    max_col_kept: int = -1
    max_col_seen: int = -1
    cells_truncated: bool = False
    is_chart_sheet: bool = False


def _parse_cell_token(
    cell_elem: ET.Element,
    xf_date_kinds: list[str | None],
    *,
    date1904: bool,
    needed_sst: set[int],
) -> _CellToken | None:
    cell_type = cell_elem.get("t") or ""
    v_text: str | None = None
    is_elem: ET.Element | None = None

    for child in cell_elem:
        ctag = local_tag(child.tag)
        if ctag == "v":
            v_text = child.text
        elif ctag == "is":
            is_elem = child

    if cell_type == "inlineStr":
        if is_elem is None:
            return None
        txt = _extract_si_text(is_elem)
        return txt if txt != "" else None

    if v_text is None:
        return None

    if cell_type == "s":
        try:
            idx = int(v_text)
        except ValueError:
            return None
        if idx < 0:
            return None
        needed_sst.add(idx)
        return ("sst", idx)

    if cell_type == "b":
        return "True" if v_text in ("1", "true", "True") else "False"

    if cell_type == "str":
        return decode_ooxml_escapes(v_text)

    if cell_type == "e":
        return v_text

    if cell_type == "d":
        return v_text

    # Numeric (default when t is omitted or "n").
    try:
        num = float(v_text)
    except ValueError:
        return v_text

    s_attr = cell_elem.get("s")
    if s_attr is not None:
        try:
            s_idx = int(s_attr)
        except ValueError:
            s_idx = -1
        if 0 <= s_idx < len(xf_date_kinds):
            date_kind = xf_date_kinds[s_idx]
            if date_kind is not None:
                return _format_excel_serial(num, date_kind, date1904=date1904)

    return _format_cell(num)


def _read_sheet(
    pkg: OoxmlPackage,
    sheet_name: str,
    sheet_path: str,
    *,
    headers: int,
    row_cap: int | None,
    col_cap: int,
    stop_at_cap: bool,
    xf_date_kinds: list[str | None],
    date1904: bool,
    needed_sst: set[int],
    cell_budget: list[int],
) -> _SheetData:
    data = _SheetData(name=sheet_name)
    sheet_data_elem: ET.Element | None = None
    in_sheet_data = False
    non_empty_row_idx = 0

    for event, elem, depth in pkg.iterparse_xml(
        sheet_path, max_bytes=MAX_STREAM_PART_BYTES
    ):
        tag = local_tag(elem.tag)

        if event == "start":
            if not in_sheet_data and tag == "sheetData":
                in_sheet_data = True
                sheet_data_elem = elem
            continue

        # event == "end"
        if not in_sheet_data:
            if depth == 2:
                elem.clear()
            continue

        if tag == "sheetData":
            break

        if tag != "row":
            continue

        # If we already hit row_cap, we only need to check whether more
        # non-empty rows exist (up to ROW_COUNT_SCAN_LIMIT).
        if row_cap is not None and len(data.data_rows) >= row_cap:
            has_any = False
            for c_elem in elem:
                if local_tag(c_elem.tag) != "c":
                    continue
                for child in c_elem:
                    ctag = local_tag(child.tag)
                    if ctag == "v" and child.text is not None:
                        has_any = True
                        break
                    if ctag == "is":
                        has_any = True
                        break
                if has_any:
                    break
            elem.clear()
            if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
                sheet_data_elem.clear()
            if has_any:
                data.total_rows += 1
                if stop_at_cap:
                    data.row_count_capped = True
                    break
                if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                    data.row_count_capped = True
                    break
            continue

        row_cells: dict[int, _CellToken] = {}
        prev_col = -1
        row_max_col = -1

        for c_elem in elem:
            if local_tag(c_elem.tag) != "c":
                continue
            ref = c_elem.get("r")
            col_idx = _col_index_from_ref(ref) if ref else None
            if col_idx is None:
                col_idx = prev_col + 1
            prev_col = col_idx

            tok = _parse_cell_token(
                c_elem,
                xf_date_kinds,
                date1904=date1904,
                needed_sst=needed_sst,
            )
            if tok is None or tok == "":
                continue

            if col_idx > row_max_col:
                row_max_col = col_idx
            if col_idx < col_cap:
                row_cells[col_idx] = tok

        elem.clear()
        if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
            sheet_data_elem.clear()

        if row_max_col < 0:
            continue

        non_empty_row_idx += 1

        if headers > 0:
            if non_empty_row_idx < headers:
                continue
            if non_empty_row_idx == headers:
                data.header_row = row_cells
                data.has_header = True
                if row_max_col > data.max_col_seen:
                    data.max_col_seen = row_max_col
                if row_cells:
                    kept_min = min(row_cells)
                    kept_max = max(row_cells)
                    if data.min_col_kept is None or kept_min < data.min_col_kept:
                        data.min_col_kept = kept_min
                    if kept_max > data.max_col_kept:
                        data.max_col_kept = kept_max
                continue

        if row_max_col > data.max_col_seen:
            data.max_col_seen = row_max_col
        if row_cells:
            kept_min = min(row_cells)
            kept_max = max(row_cells)
            if data.min_col_kept is None or kept_min < data.min_col_kept:
                data.min_col_kept = kept_min
            if kept_max > data.max_col_kept:
                data.max_col_kept = kept_max

        data.total_rows += 1
        data.data_rows.append(row_cells)

        cell_budget[0] -= max(len(row_cells), 1)
        if cell_budget[0] <= 0:
            data.cells_truncated = True
            break

        if stop_at_cap and row_cap is not None and len(data.data_rows) >= row_cap:
            break

    return data


def _resolve_workbook_path(pkg: OoxmlPackage) -> str:
    rels = pkg.read_rels("")
    for rel_type, target in rels.values():
        if rel_type.endswith("/officeDocument"):
            if pkg.has_member(target):
                return target
    if pkg.has_member("xl/workbook.xml"):
        return "xl/workbook.xml"
    raise InvalidArchiveError("Missing xl/workbook.xml")


def _parse_workbook(
    pkg: OoxmlPackage, wb_path: str
) -> tuple[list[tuple[str, str | None, str]], bool, dict[str, tuple[str, str]]]:
    wb_root = pkg.parse_xml(wb_path, max_bytes=MAX_XML_PART_BYTES)
    wb_rels = pkg.read_rels(wb_path)
    date1904 = False
    sheets: list[tuple[str, str | None, str]] = []

    for child in wb_root:
        ctag = local_tag(child.tag)
        if ctag == "workbookPr":
            if (child.get("date1904") or "").lower() in ("1", "true"):
                date1904 = True
        elif ctag == "sheets":
            for sh in child:
                if local_tag(sh.tag) != "sheet":
                    continue
                name = sh.get("name") or ""
                rid: str | None = None
                for k, v in sh.attrib.items():
                    if local_tag(k) == "id" and "}" in k:
                        rid = v
                        break
                target_path: str | None = None
                rel_type = ""
                if rid and rid in wb_rels:
                    rel_type, target_path = wb_rels[rid]
                sheets.append((name, target_path, rel_type))

    return sheets, date1904, wb_rels


def _resolve_token(tok: _CellToken | None, sst: dict[int, str]) -> str:
    if tok is None:
        return ""
    if isinstance(tok, tuple):
        return escape_cell(sst.get(tok[1], ""))
    return escape_cell(tok)


def to_markdown(
    path: Path,
    *,
    head: int | None = None,
    sheet: str | None = None,
    headers: int = 1,
    show_all: bool = False,
    **_kwargs,
) -> str:
    """Convert an xlsx file to markdown tables."""
    try:
        with open_ooxml(path, ".xlsx") as pkg:
            wb_path = _resolve_workbook_path(pkg)
            all_sheets, date1904, wb_rels = _parse_workbook(pkg, wb_path)
            all_sheet_names = [s[0] for s in all_sheets]

            if sheet is not None:
                if sheet in all_sheet_names:
                    sheets_to_read = [
                        s for s in all_sheets if s[0] == sheet
                    ][:1]
                else:
                    try:
                        idx = int(sheet)
                        if 1 <= idx <= len(all_sheets):
                            sheets_to_read = [all_sheets[idx - 1]]
                        else:
                            avail = ", ".join(
                                sanitize_inline(n) for n in all_sheet_names
                            )
                            safe_stderr(
                                f"Error: Sheet index {idx} out of range. "
                                f"Available: {avail}"
                            )
                            raise SystemExit(1)
                    except ValueError:
                        avail = ", ".join(
                            sanitize_inline(n) for n in all_sheet_names
                        )
                        safe_stderr(
                            f"Error: Sheet '{sanitize_inline(sheet)}' not found. "
                            f"Available: {avail}"
                        )
                        raise SystemExit(1)
            else:
                sheets_to_read = list(all_sheets)

            xf_date_kinds = _load_style_date_kinds(pkg, wb_rels)
            col_cap = MAX_COL_CAP if show_all else DEFAULT_COL_CAP
            needed_sst: set[int] = set()
            collected: list[_SheetData] = []
            cell_budget = [MAX_TOTAL_CELLS]
            est_lines = 0

            for sheet_name, target_path, rel_type in sheets_to_read:
                if head is not None and est_lines >= head:
                    break

                if target_path is None or not pkg.has_member(target_path):
                    collected.append(_SheetData(name=sheet_name))
                    est_lines += 6
                    continue

                if rel_type.endswith("/chartsheet"):
                    collected.append(
                        _SheetData(name=sheet_name, is_chart_sheet=True)
                    )
                    est_lines += 6
                    continue

                if head is not None:
                    # Need at most remaining lines (heading/blank/header/sep = 4).
                    remaining = max(head - est_lines, 1)
                    sheet_row_cap: int | None = remaining
                    stop_at_cap = True
                else:
                    sheet_row_cap = None if show_all else DEFAULT_ROW_CAP
                    stop_at_cap = False

                sdata = _read_sheet(
                    pkg,
                    sheet_name,
                    target_path,
                    headers=headers,
                    row_cap=sheet_row_cap,
                    col_cap=col_cap,
                    stop_at_cap=stop_at_cap,
                    xf_date_kinds=xf_date_kinds,
                    date1904=date1904,
                    needed_sst=needed_sst,
                    cell_budget=cell_budget,
                )
                collected.append(sdata)
                if collected and len(collected) > 1:
                    est_lines += 3
                est_lines += 4 + len(sdata.data_rows)

                if cell_budget[0] <= 0:
                    break

            sst_map = _load_needed_shared_strings(pkg, wb_rels, needed_sst)

            sections: list[str] = []
            for sdata in collected:
                safe_name = sanitize_inline(sdata.name)
                section_lines: list[str] = [f"## Sheet: {safe_name}", ""]

                if sdata.is_chart_sheet:
                    section_lines.append("*Chart sheet.*")
                    sections.append("\n".join(section_lines))
                    continue

                if not sdata.has_header and not sdata.data_rows:
                    section_lines.append("*Empty sheet.*")
                    sections.append("\n".join(section_lines))
                    continue

                min_col = sdata.min_col_kept if sdata.min_col_kept is not None else 0
                col_end = sdata.max_col_kept + 1
                col_count = col_end - min_col
                if col_count <= 0:
                    if sdata.max_col_seen >= col_cap:
                        section_lines.append(
                            f"*All data lies beyond column {col_cap:,} "
                            f"(sheet spans {sdata.max_col_seen + 1:,} columns). "
                            f"Use --all to view.*"
                        )
                    else:
                        section_lines.append("*Empty sheet.*")
                    sections.append("\n".join(section_lines))
                    continue

                header_max_col = max(sdata.header_row, default=-1)
                header_cells = [
                    _resolve_token(sdata.header_row.get(c), sst_map)
                    if sdata.has_header and c in sdata.header_row
                    else (
                        ""
                        if sdata.has_header and c <= header_max_col
                        else col_letter(c)
                    )
                    for c in range(min_col, col_end)
                ]

                section_lines.append("| " + " | ".join(header_cells) + " |")
                section_lines.append("| " + " | ".join(["---"] * col_count) + " |")

                max_render_rows = max(MAX_TOTAL_CELLS // max(col_count, 1), 1)
                rows_to_render = sdata.data_rows
                if len(rows_to_render) > max_render_rows:
                    rows_to_render = rows_to_render[:max_render_rows]
                    sdata.cells_truncated = True

                for row_dict in rows_to_render:
                    cells = [
                        _resolve_token(row_dict.get(c), sst_map)
                        for c in range(min_col, col_end)
                    ]
                    section_lines.append("| " + " | ".join(cells) + " |")

                notices: list[str] = []
                if sdata.total_rows > len(sdata.data_rows):
                    if sdata.row_count_capped:
                        notices.append(
                            f"*Showing {len(sdata.data_rows)} of "
                            f"{sdata.total_rows:,}+ rows.*"
                        )
                    else:
                        notices.append(
                            f"*Showing {len(sdata.data_rows)} of "
                            f"{sdata.total_rows:,} rows.*"
                        )
                if sdata.max_col_seen >= col_cap:
                    notices.append(
                        f"*Columns beyond {col_cap:,} omitted "
                        f"(sheet spans {sdata.max_col_seen + 1:,} columns).*"
                    )
                if sdata.cells_truncated:
                    notices.append(
                        "*Output truncated after reaching maximum cell safety limit.*"
                    )
                if notices:
                    section_lines.append("")
                    section_lines.extend(notices)

                sections.append("\n".join(section_lines))

            return "\n\n---\n\n".join(sections)
    except SystemExit:
        raise
    except Exception as exc:
        fail_ooxml_error(path, exc)
