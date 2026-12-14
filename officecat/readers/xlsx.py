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
MAX_EXCEL_ROW = 1_048_576
MAX_CONSECUTIVE_BLANK_ROWS = 10
ROW_COUNT_SCAN_LIMIT = 10_000
MAX_SHARED_STRINGS = 5_000_000
MAX_TOTAL_CELLS = 10_000_000
MAX_ROW_ELEMENTS = 500_000
MAX_SI_ELEMENTS = 100_000
MAX_OUTPUT_CHARS = 256 * 1024 * 1024

_BUILTIN_DATE_FMTS = {
    14, 15, 16, 17, 27, 28, 29, 30, 31, 36,
    50, 51, 52, 53, 54, 55, 56, 57, 58,
}
_BUILTIN_TIME_FMTS = {18, 19, 20, 21, 32, 33, 34, 35, 45, 46, 47}
_BUILTIN_FRAC_TIME_FMTS = {47}
_BUILTIN_DATETIME_FMTS = {22}

_QUOTED_OR_ESCAPED_RE = re.compile(r'"[^"]*"|\\.|_.|\*.')
_BRACKET_RE = re.compile(r"\[[^\]]*\]")
_DURATION_RE = re.compile(r"\[[hms]+\]", re.IGNORECASE)
_FRAC_SEC_RE = re.compile(r"(?:s+|\[s+\])\.0+", re.IGNORECASE)
_AMPM_RE = re.compile(r"am/pm|a/p", re.IGNORECASE)
_DT_TOKEN_RE = re.compile(r"y+|d+|m+|h+|s+")

# Style date spec: (kind, has_fractional_seconds).
_DateStyle = tuple[str, bool]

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


def _row_index_from_ref(ref: str) -> int | None:
    """Parse 1-based row index from an A1-style cell reference."""
    digits_start = 0
    for ch in ref:
        o = ord(ch)
        if 65 <= o <= 90 or 97 <= o <= 122:
            digits_start += 1
        else:
            break
    if digits_start == 0 or digits_start >= len(ref):
        return None
    tail = ref[digits_start:]
    if not tail.isascii() or not tail.isdigit():
        return None
    val = int(tail)
    return val if val >= 1 else None


def _row_index_from_elem(row_elem: ET.Element, prev_sheet_row: int) -> int | None:
    """Determine the strictly increasing 1-based sheet row index for <row>.

    Returns None for out-of-range rows beyond Excel's 1,048,576-row limit.
    """
    r_attr = row_elem.get("r")
    if r_attr and r_attr.isascii() and r_attr.isdigit():
        r_val = int(r_attr)
        if r_val > MAX_EXCEL_ROW:
            return None
        if r_val > prev_sheet_row:
            return r_val
    else:
        for child in row_elem:
            if local_tag(child.tag) == "c":
                ref = child.get("r")
                if ref:
                    r_val_opt = _row_index_from_ref(ref)
                    if r_val_opt is not None:
                        if r_val_opt > MAX_EXCEL_ROW:
                            return None
                        if r_val_opt > prev_sheet_row:
                            return r_val_opt
                break
    nxt = prev_sheet_row + 1
    return nxt if nxt <= MAX_EXCEL_ROW else None


def _classify_format_code(code: str) -> str | None:
    """Classify an Excel custom number format code as date/time/datetime/timedelta."""
    # Only inspect the first (positive) section.
    first_section = code.split(";")[0]
    cleaned = _QUOTED_OR_ESCAPED_RE.sub("", first_section)
    if _DURATION_RE.search(cleaned):
        return "timedelta"
    cleaned = _BRACKET_RE.sub("", cleaned)
    cleaned = _AMPM_RE.sub("", cleaned).lower()
    tokens = _DT_TOKEN_RE.findall(cleaned)
    if not tokens:
        return None
    has_date = False
    has_time = False
    for idx, tok in enumerate(tokens):
        ch = tok[0]
        if ch in ("y", "d"):
            has_date = True
        elif ch in ("h", "s"):
            has_time = True
        elif ch == "m":
            prev_is_h = idx > 0 and tokens[idx - 1][0] == "h"
            next_is_s = idx + 1 < len(tokens) and tokens[idx + 1][0] == "s"
            if len(tok) <= 2 and (prev_is_h or next_is_s):
                has_time = True
            else:
                has_date = True
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    return None


def _format_has_fractional_seconds(code: str) -> bool:
    """Return True if an Excel custom format code requests sub-second digits."""
    first_section = code.split(";")[0]
    cleaned = _QUOTED_OR_ESCAPED_RE.sub("", first_section)
    return _FRAC_SEC_RE.search(cleaned) is not None


def _load_style_date_kinds(
    pkg: OoxmlPackage, wb_rels: dict[str, tuple[str, str]]
) -> list[_DateStyle | None]:
    """Return a list mapping cell style index `s` -> (date/time kind, frac_secs)."""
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
    custom_fmts: dict[int, _DateStyle | None] = {}
    xf_kinds: list[_DateStyle | None] = []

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
                        kind = _classify_format_code(code)
                        custom_fmts[int(nid_s)] = (
                            (kind, _format_has_fractional_seconds(code))
                            if kind is not None
                            else None
                        )
                    except ValueError:
                        pass
        elif ctag == "cellXfs":
            for xf in child:
                if local_tag(xf.tag) != "xf":
                    continue
                nid_s = xf.get("numFmtId")
                style: _DateStyle | None = None
                if nid_s is not None:
                    try:
                        nid = int(nid_s)
                    except ValueError:
                        nid = -1
                    if nid in custom_fmts:
                        style = custom_fmts[nid]
                    elif nid in _BUILTIN_DATE_FMTS:
                        style = ("date", False)
                    elif nid in _BUILTIN_TIME_FMTS:
                        style = ("time", nid in _BUILTIN_FRAC_TIME_FMTS)
                    elif nid in _BUILTIN_DATETIME_FMTS:
                        style = ("datetime", False)
                xf_kinds.append(style)

    return xf_kinds


def _format_excel_serial(
    val: float,
    kind: str,
    *,
    date1904: bool,
    fractional_seconds: bool = False,
) -> str:
    """Format an Excel serial float according to its date/time kind."""
    if math.isnan(val) or math.isinf(val):
        return _format_cell(val)

    if kind == "timedelta":
        if abs(val) > 3_650_000:
            return _format_cell(val)
        if fractional_seconds:
            total_ms = round(val * 86_400_000)
            return str(datetime.timedelta(milliseconds=total_ms))
        total_secs = round(val * 86_400)
        return str(datetime.timedelta(seconds=total_secs))

    if val < 0 or val > 2_958_465:
        return _format_cell(val)

    whole = int(math.floor(val))
    frac = val - whole
    if fractional_seconds:
        total_ms = round(frac * 86_400_000)
        if total_ms >= 86_400_000:
            whole += total_ms // 86_400_000
            total_ms %= 86_400_000
        secs_int, millis = divmod(total_ms, 1000)
        micros = millis * 1000
    else:
        secs_int = round(frac * 86_400)
        if secs_int >= 86_400:
            whole += secs_int // 86_400
            secs_int %= 86_400
        micros = 0

    hours, rem = divmod(secs_int, 3600)
    minutes, seconds = divmod(rem, 60)

    if kind == "time" or (whole == 0 and not date1904):
        return datetime.time(hours, minutes, seconds, micros).isoformat()

    # Excel's 1900 date system includes the non-existent leap day 1900-02-29
    # at serial 60; preserve it as a distinct date so 59 and 60 do not collide.
    if not date1904 and whole == 60:
        if kind == "date" and secs_int == 0 and micros == 0:
            return "1900-02-29"
        return (
            "1900-02-29T"
            + datetime.time(hours, minutes, seconds, micros).isoformat()
        )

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
    """Stream xl/sharedStrings.xml keeping only pre-escaped indices in `needed`."""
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
    ancestors: list[ET.Element] = []
    in_si = False
    si_elems = 0

    for event, elem, depth in pkg.iterparse_xml(
        sst_path, max_bytes=MAX_STREAM_PART_BYTES
    ):
        tag = local_tag(elem.tag)
        if event == "start":
            ancestors.append(elem)
            if depth == 1:
                sst_root = elem
            elif depth == 2 and tag == "si":
                in_si = True
                si_elems = 0
            elif in_si:
                si_elems += 1
                if si_elems > MAX_SI_ELEMENTS:
                    raise UnsafeArchiveError(
                        "Shared string entry exceeds safe element count limit."
                    )
            continue

        ancestors.pop()
        parent = ancestors[-1] if ancestors else None

        if depth == 2 and tag == "si":
            in_si = False
            if si_index in needed:
                found[si_index] = escape_cell(_extract_si_text(elem))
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
        elif not in_si and depth >= 2:
            elem.clear()
            if parent is not None and len(parent) >= 512:
                parent.clear()

    return found


@dataclass
class _SheetData:
    name: str
    header_row: dict[int, _CellToken] = field(default_factory=dict)
    has_header: bool = False
    # Each entry is either a sparse cell dict or an int count of omitted blank rows.
    data_rows: list[dict[int, _CellToken] | int] = field(default_factory=list)
    total_rows: int = 0
    last_phys_row: int = 0
    row_count_capped: bool = False
    min_col_kept: int | None = None
    max_col_kept: int = -1
    max_col_seen: int = -1
    cells_truncated: bool = False
    is_chart_sheet: bool = False


def _parse_cell_token(
    cell_elem: ET.Element,
    xf_date_kinds: list[_DateStyle | None],
    *,
    date1904: bool,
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
            date_style = xf_date_kinds[s_idx]
            if date_style is not None:
                date_kind, frac_secs = date_style
                return _format_excel_serial(
                    num,
                    date_kind,
                    date1904=date1904,
                    fractional_seconds=frac_secs,
                )

    return _format_cell(num)


def _record_kept_row(
    data: _SheetData,
    row_cells: dict[int, _CellToken],
    needed_sst: set[int],
    sst_ref_counts: dict[int, int],
) -> None:
    if not row_cells:
        return
    kept_min = min(row_cells)
    kept_max = max(row_cells)
    if data.min_col_kept is None or kept_min < data.min_col_kept:
        data.min_col_kept = kept_min
    if kept_max > data.max_col_kept:
        data.max_col_kept = kept_max
    for tok in row_cells.values():
        if isinstance(tok, tuple):
            idx = tok[1]
            needed_sst.add(idx)
            sst_ref_counts[idx] = sst_ref_counts.get(idx, 0) + 1


def _row_has_non_empty_cell(row_elem: ET.Element) -> bool:
    for c_elem in row_elem:
        if local_tag(c_elem.tag) != "c":
            continue
        for child in c_elem:
            ctag = local_tag(child.tag)
            if ctag == "v" and child.text is not None:
                return True
            if ctag == "is":
                for sub in child.iter():
                    if local_tag(sub.tag) == "t" and sub.text:
                        return True
    return False


def _read_sheet(
    pkg: OoxmlPackage,
    sheet_name: str,
    sheet_path: str,
    *,
    headers: int,
    row_cap: int | None,
    col_cap: int,
    stop_at_cap: bool,
    xf_date_kinds: list[_DateStyle | None],
    date1904: bool,
    needed_sst: set[int],
    sst_ref_counts: dict[int, int],
    cell_budget: list[int],
) -> _SheetData:
    data = _SheetData(name=sheet_name)
    sheet_data_elem: ET.Element | None = None
    sheet_data_depth: int | None = None
    in_row = False
    row_elems = 0
    ancestors: list[ET.Element] = []
    prev_sheet_row = 0
    first_used_row: int | None = None
    prev_nonempty_phys = 0

    for event, elem, depth in pkg.iterparse_xml(
        sheet_path, max_bytes=MAX_STREAM_PART_BYTES
    ):
        tag = local_tag(elem.tag)

        if event == "start":
            ancestors.append(elem)
            if sheet_data_depth is None:
                if tag == "sheetData":
                    sheet_data_depth = depth
                    sheet_data_elem = elem
            elif not in_row:
                if depth == sheet_data_depth + 1 and tag == "row":
                    in_row = True
                    row_elems = 0
            else:
                row_elems += 1
                if row_elems > MAX_ROW_ELEMENTS:
                    raise UnsafeArchiveError(
                        "Worksheet row exceeds safe element count limit."
                    )
            continue

        # event == "end"
        ancestors.pop()
        parent = ancestors[-1] if ancestors else None

        if sheet_data_depth is None:
            if depth >= 2:
                elem.clear()
                if parent is not None and len(parent) >= 512:
                    parent.clear()
            continue

        if depth == sheet_data_depth and tag == "sheetData":
            break

        if not in_row:
            if depth > sheet_data_depth:
                elem.clear()
                if parent is not None and len(parent) >= 512:
                    parent.clear()
            continue

        if depth != sheet_data_depth + 1 or tag != "row":
            continue

        in_row = False

        sheet_row = _row_index_from_elem(elem, prev_sheet_row)
        if sheet_row is None:
            elem.clear()
            if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
                sheet_data_elem.clear()
            continue
        prev_sheet_row = sheet_row

        # If we already hit row_cap, count remaining physical rows up to the
        # next non-empty row (up to ROW_COUNT_SCAN_LIMIT).
        if row_cap is not None and len(data.data_rows) >= row_cap:
            has_any = _row_has_non_empty_cell(elem)
            elem.clear()
            if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
                sheet_data_elem.clear()
            if has_any and first_used_row is not None:
                phys_row = sheet_row - first_used_row + 1
                gap = max(phys_row - prev_nonempty_phys - 1, 0)
                delta = (
                    (gap + 1) if gap <= MAX_CONSECUTIVE_BLANK_ROWS else 2
                )
                prev_nonempty_phys = phys_row
                data.last_phys_row = phys_row
                data.total_rows += delta
                if stop_at_cap:
                    data.row_count_capped = True
                    break
                if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                    data.total_rows = ROW_COUNT_SCAN_LIMIT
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

        if first_used_row is None:
            first_used_row = sheet_row

        phys_row = sheet_row - first_used_row + 1
        data.last_phys_row = phys_row

        if headers > 0:
            if phys_row < headers:
                prev_nonempty_phys = phys_row
                continue
            if phys_row == headers:
                data.header_row = row_cells
                data.has_header = True
                if row_max_col > data.max_col_seen:
                    data.max_col_seen = row_max_col
                _record_kept_row(data, row_cells, needed_sst, sst_ref_counts)
                prev_nonempty_phys = phys_row
                continue
            # If the requested header row fell on an interior blank row,
            # mark the header as present (synthesized as column letters).
            if not data.has_header and prev_nonempty_phys < headers < phys_row:
                data.has_header = True
                data.header_row = {}

        if row_max_col > data.max_col_seen:
            data.max_col_seen = row_max_col

        # Preserve short interior blank runs (<= MAX_CONSECUTIVE_BLANK_ROWS)
        # verbatim, and collapse longer runs into a single gap marker row so
        # sparse sheets never materialize millions of empty rows.
        data_start = (headers + 1) if headers > 0 else 1
        gap_start = max(prev_nonempty_phys + 1, data_start)
        blank_gap = max(0, phys_row - gap_start)
        if blank_gap > 0:
            # Ensure column bounds reflect kept cells even if a blank gap fills
            # row_cap before this non-empty row can be appended (e.g. blank header
            # row with data beyond row_cap).
            if row_cells:
                kept_min = min(row_cells)
                kept_max = max(row_cells)
                if data.min_col_kept is None or kept_min < data.min_col_kept:
                    data.min_col_kept = kept_min
                if kept_max > data.max_col_kept:
                    data.max_col_kept = kept_max

            if blank_gap > MAX_CONSECUTIVE_BLANK_ROWS:
                if row_cap is None or len(data.data_rows) < row_cap:
                    data.data_rows.append(blank_gap)
                    data.total_rows += 1
                    cell_budget[0] -= 1
                    if cell_budget[0] <= 0:
                        data.cells_truncated = True
                        prev_nonempty_phys = phys_row
                        break
                    if (
                        stop_at_cap
                        and row_cap is not None
                        and len(data.data_rows) >= row_cap
                    ):
                        prev_nonempty_phys = phys_row
                        data.total_rows += 1
                        data.row_count_capped = True
                        break
                else:
                    prev_nonempty_phys = phys_row
                    data.total_rows += 2
                    if stop_at_cap or data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                        if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                            data.total_rows = ROW_COUNT_SCAN_LIMIT
                        data.row_count_capped = True
                        break
                    continue
            else:
                can_keep = blank_gap
                if row_cap is not None:
                    can_keep = min(
                        can_keep, max(0, row_cap - len(data.data_rows))
                    )
                can_keep = min(can_keep, max(0, cell_budget[0]))
                if can_keep > 0:
                    data.data_rows.extend({} for _ in range(can_keep))
                    data.total_rows += can_keep
                    cell_budget[0] -= can_keep
                overflow = blank_gap - can_keep
                if overflow > 0:
                    if row_cap is None or cell_budget[0] <= 0:
                        data.cells_truncated = True
                        prev_nonempty_phys = phys_row
                        break
                    prev_nonempty_phys = phys_row
                    if stop_at_cap:
                        data.total_rows += 1
                        data.row_count_capped = True
                        break
                    data.total_rows += overflow + 1
                    if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                        data.total_rows = ROW_COUNT_SCAN_LIMIT
                        data.row_count_capped = True
                        break
                    continue

        if row_cap is not None and len(data.data_rows) >= row_cap:
            data.total_rows += 1
            prev_nonempty_phys = phys_row
            if stop_at_cap:
                data.row_count_capped = True
                break
            if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                data.total_rows = ROW_COUNT_SCAN_LIMIT
                data.row_count_capped = True
                break
            continue

        _record_kept_row(data, row_cells, needed_sst, sst_ref_counts)
        data.total_rows += 1
        data.data_rows.append(row_cells)
        prev_nonempty_phys = phys_row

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
        return sst.get(tok[1], "")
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
            sst_ref_counts: dict[int, int] = {}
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
                    sst_ref_counts=sst_ref_counts,
                    cell_budget=cell_budget,
                )
                collected.append(sdata)
                if collected and len(collected) > 1:
                    est_lines += 3
                est_lines += 4 + len(sdata.data_rows)

                if cell_budget[0] <= 0:
                    break

            sst_map = _load_needed_shared_strings(pkg, wb_rels, needed_sst)

            sst_expanded_chars = sum(
                len(sst_map.get(idx, "")) * count
                for idx, count in sst_ref_counts.items()
            )
            if sst_expanded_chars > MAX_OUTPUT_CHARS:
                raise UnsafeArchiveError(
                    "Shared strings expansion exceeds safe limit."
                )

            sections: list[str] = []
            total_output_chars = 0
            for sdata in collected:
                safe_name = sanitize_inline(sdata.name)
                section_lines: list[str] = [f"## Sheet: {safe_name}", ""]

                if sdata.is_chart_sheet:
                    section_lines.append("*Chart sheet.*")
                    sections.append("\n".join(section_lines))
                    continue

                if not sdata.has_header and not sdata.data_rows:
                    if headers > 0 and sdata.last_phys_row > 0:
                        unit = "row" if sdata.last_phys_row == 1 else "rows"
                        section_lines.append(
                            f"*Header row {headers} is beyond the last row "
                            f"of data ({sdata.last_phys_row:,} {unit}).*"
                        )
                    else:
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

                header_line = "| " + " | ".join(header_cells) + " |"
                sep_line = "| " + " | ".join(["---"] * col_count) + " |"
                total_output_chars += len(header_line) + len(sep_line) + 2
                if total_output_chars > MAX_OUTPUT_CHARS:
                    raise UnsafeArchiveError(
                        "Spreadsheet output exceeds safe size limit."
                    )
                section_lines.append(header_line)
                section_lines.append(sep_line)

                max_render_rows = max(MAX_TOTAL_CELLS // max(col_count, 1), 1)
                rows_to_render = sdata.data_rows
                if len(rows_to_render) > max_render_rows:
                    rows_to_render = rows_to_render[:max_render_rows]
                    sdata.cells_truncated = True

                for row_entry in rows_to_render:
                    if isinstance(row_entry, int):
                        marker = f"*... ({row_entry:,} blank rows omitted) ...*"
                        cells = [marker] + [""] * (col_count - 1)
                    else:
                        cells = [
                            _resolve_token(row_entry.get(c), sst_map)
                            for c in range(min_col, col_end)
                        ]
                    row_line = "| " + " | ".join(cells) + " |"
                    total_output_chars += len(row_line) + 1
                    if total_output_chars > MAX_OUTPUT_CHARS:
                        raise UnsafeArchiveError(
                            "Spreadsheet output exceeds safe size limit."
                        )
                    section_lines.append(row_line)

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
