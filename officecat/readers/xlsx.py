"""Excel (.xlsx) to markdown reader using bounded streaming OOXML parsing."""

from __future__ import annotations

import codecs
import datetime
import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import NamedTuple

from officecat.readers import _ooxml
from officecat.readers._errors import fail_ooxml_error, safe_stderr
from officecat.readers._ooxml import (
    MAX_STREAM_PART_BYTES,
    MAX_XML_DEPTH,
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
MAX_ROW_XML_BYTES = 32 * 1024 * 1024
MAX_OUTPUT_CHARS = 256 * 1024 * 1024

_FAST_READ_CHUNK = 262_144
_PACKED_BLOCK_ROWS = 1024
_EAGER_SST_MAX_BYTES = 2 * 1024 * 1024
_EAGER_SST_MAX_ENTRIES = 100_000
_SCHEMA_MIN_DATA_ROWS = 16
_SCHEMA_MAX_COLS = 64
_SCHEMA_MAX_RECOMPILES = 4
_SCHEMA_MISS_THRESHOLD = 8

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

# Cell values collected during pass 1: already-escaped text or deferred SST index.
_CellToken = str | int


class _PackedBlock(NamedTuple):
    """Pre-formatted contiguous markdown lines for uniform col-0 rows."""

    ncols: int
    row_count: int
    text: str


# Fast-path XML regexes (UTF-8, double-quoted attrs, no entities/CDATA/comments).
_XML_ENCODING_RE = re.compile(
    r"""<\?xml\b[^>]*\bencoding\s*=\s*["']([^"']+)["']""", re.IGNORECASE
)
_XMLNS_DECL_RE = re.compile(
    r"""\s+(xmlns(?::[A-Za-z_][\w.-]*)?)\s*=\s*("[^"]*"|'[^']*')"""
)
_WORKSHEET_OPEN_RE = re.compile(
    r"""<worksheet(?:\s+(?:[^"'>]|"[^"]*"|'[^']*')*)?>"""
)
_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_SHEETDATA_OPEN_RE = re.compile(
    r"""<sheetData(?:[\s/](?:[^"'>]|"[^"]*"|'[^']*')*)?>"""
)
_SST_OPEN_RE = re.compile(r"<sst(?:\s+[^>]*)?>")
_WS_RE = re.compile(r"\s*")
_ATTRS_PAT = r'(?:\s+[A-Za-z_][\w.:-]*="[^"<&\r\n\t]*")*'
_F_TEXT_PAT = r"[^<&\r]*(?:&(?:amp|lt|gt|quot|apos);[^<&\r]*)*"
_SAFE_F_BODY_PAT = (
    r"[^<&\r\x00-\x08\x0b\x0c\x0e-\x1f\]]*"
    r"(?:(?:&(?:amp|lt|gt|quot|apos);|\](?!\]>))"
    r"[^<&\r\x00-\x08\x0b\x0c\x0e-\x1f\]]*)*"
)
_ROW_OPEN_RE = re.compile(rf"<row({_ATTRS_PAT})\s*(/?)>")
_ATTR_KV_RE = re.compile(r'([A-Za-z_][\w.:-]*)="([^"<&\r\n\t]*)"')
_BLANK_C_ROW_RE = re.compile(
    r'^(?:\s*<c\s+r="[A-Za-z]+\d+"(?:\s+s="\d+")?\s*/>)+\s*$'
)
_BLANK_C_ITEM_RE = re.compile(
    r'(\s*<c\s+r=")([A-Za-z]+)(\d+)("(?:\s+s="\d+")?\s*/>)'
)
_FIRST_C_REF_RE = re.compile(r'<c\s+r="([A-Za-z]+\d+)"')
_FAST_CELL_RE = re.compile(
    rf"\s*<c({_ATTRS_PAT})\s*"
    r"(?:/>|>\s*"
    rf"(?:<f({_ATTRS_PAT})\s*(?:(/>)|>({_F_TEXT_PAT})</f>)\s*)?"
    r"(?:"
    r"<v>([^<&\r]*)</v>"
    r"|<v\s*/>"
    r'|<is>\s*(?:<t(?:\s+xml:space="preserve")?>([^<&\r]*)</t>'
    r'|<t(?:\s+xml:space="preserve")?/>)\s*</is>'
    r")?\s*</c>)"
)
_FAST_SI_RE = re.compile(
    r'\s*<si>\s*(?:<t(?:\s+xml:space="preserve")?>([^<&\r]*)</t>'
    r'|<t(?:\s+xml:space="preserve")?/>)\s*</si>'
)
# Numbers whose Python str(float(v)) / int() formatting is exact via simple
# trailing-zero stripping (no scientific notation, no -0.0, <= 15 sig digits).
_SAFE_NUM_PAT = r"(?:0|-?[1-9]\d{0,11}(?:\.\d{1,3})?|0\.[1-9]\d{0,11})"
_TRAIL_ZERO_RE = re.compile(r"(\.\d*?[1-9])0+(?= \|)|\.0+(?= \|)")

# Precomputed A..ZZ column index cache for fast cell-ref parsing.
_COL_INDEX_CACHE: dict[str, int] = {col_letter(i): i for i in range(702)}
_REF_COL_SPLIT_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


class _FallbackToIterparse(Exception):
    """Signal that an XML stream needs the full ElementTree.iterparse path."""


@dataclass(slots=True)
class _RowSchema:
    """Compiled regex schema for homogeneous contiguous col-0 data rows."""

    pattern: re.Pattern[str]
    ncols: int
    pure_numeric: bool
    sst_indices: tuple[int, ...]
    num_indices: tuple[int, ...]
    inline_indices: tuple[int, ...]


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


def _row_index_from_r_attr(r_attr: str | None, prev_sheet_row: int) -> int | None:
    """Resolve sheet row index from <row r=...> alone, or None if > MAX_EXCEL_ROW."""
    if r_attr and r_attr.isascii() and r_attr.isdigit():
        r_val = int(r_attr)
        if r_val > MAX_EXCEL_ROW:
            return None
        if r_val > prev_sheet_row:
            return r_val
    nxt = prev_sheet_row + 1
    return nxt if nxt <= MAX_EXCEL_ROW else None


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


def _resolve_sst_path(
    pkg: OoxmlPackage, wb_rels: dict[str, tuple[str, str]]
) -> str | None:
    for rel_type, target in wb_rels.values():
        if rel_type.endswith("/sharedStrings"):
            return target if pkg.has_member(target) else None
    if pkg.has_member("xl/sharedStrings.xml"):
        return "xl/sharedStrings.xml"
    return None


def _check_utf8_stream_header(
    raw: bytes,
) -> tuple[codecs.IncrementalDecoder, str]:
    """Verify initial chunk is UTF-8/ASCII and return incremental decoder + text."""
    if not raw:
        raise _FallbackToIterparse
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw[:4]:
        raise _FallbackToIterparse
    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]
    decoder = codecs.getincrementaldecoder("utf-8")("strict")
    try:
        text = decoder.decode(raw, final=False)
    except UnicodeDecodeError as exc:
        raise _FallbackToIterparse from exc
    enc_m = _XML_ENCODING_RE.search(text[:256])
    if enc_m is not None:
        enc = enc_m.group(1).lower()
        if enc not in ("utf-8", "utf8", "ascii", "us-ascii"):
            raise _FallbackToIterparse
    return decoder, text


def _load_needed_shared_strings_fast(
    pkg: OoxmlPackage,
    sst_path: str,
    needed: set[int],
) -> dict[int, str]:
    """Fast UTF-8 streaming loader for xl/sharedStrings.xml."""
    max_needed = max(needed)
    found: dict[int, str] = {}
    si_index = 0

    with pkg.open_xml_stream(sst_path, max_bytes=MAX_STREAM_PART_BYTES) as stream:
        raw = stream.read(_FAST_READ_CHUNK)
        decoder, buf = _check_utf8_stream_header(raw)
        eof = False
        if not raw:
            raise _FallbackToIterparse

        m_open = _SST_OPEN_RE.search(buf)
        if m_open is None or "<!" in buf[: m_open.end()]:
            raise _FallbackToIterparse
        try:
            hdr_root = ET.fromstring(buf[: m_open.end()] + "</sst>")
        except ET.ParseError as exc:
            raise _FallbackToIterparse from exc
        if local_tag(hdr_root.tag) != "sst":
            raise _FallbackToIterparse

        pos = m_open.end()
        si_match = _FAST_SI_RE.match
        ws_match = _WS_RE.match
        illegal_search = _XML_ILLEGAL_CHAR_RE.search

        while True:
            blen = len(buf)
            while pos < blen:
                m = si_match(buf, pos)
                if m is not None:
                    pos = m.end()
                    if si_index in needed:
                        raw_t = m.group(1)
                        if raw_t is None or raw_t == "":
                            found[si_index] = ""
                        else:
                            if not raw_t.isascii() or not raw_t.isprintable():
                                if illegal_search(raw_t) is not None:
                                    raise _FallbackToIterparse
                            if "_x" in raw_t:
                                raw_t = decode_ooxml_escapes(raw_t)
                            found[si_index] = escape_cell(raw_t)
                    si_index += 1
                    if si_index > max_needed or len(found) == len(needed):
                        return found
                    if si_index >= MAX_SHARED_STRINGS:
                        raise UnsafeArchiveError(
                            "Shared strings table exceeds safe size limit."
                        )
                    continue

                wm = ws_match(buf, pos)
                if wm is not None:
                    pos = wm.end()
                if pos >= blen:
                    break
                if buf.startswith("</sst>", pos):
                    return found
                if buf.startswith("<si", pos):
                    end_si = buf.find("</si>", pos)
                    if end_si == -1:
                        if blen - pos > MAX_ROW_XML_BYTES:
                            raise _FallbackToIterparse
                        break
                    si_xml = buf[pos : end_si + 5]
                    if "<!" in si_xml or "<?" in si_xml or "<si" in si_xml[3:]:
                        raise _FallbackToIterparse
                    if si_xml.count("<") - si_xml.count("</") - 1 > MAX_SI_ELEMENTS:
                        raise UnsafeArchiveError(
                            "Shared string entry exceeds safe element count limit."
                        )
                    try:
                        si_elem = ET.fromstring(si_xml)
                    except ET.ParseError as exc:
                        raise _FallbackToIterparse from exc
                    if local_tag(si_elem.tag) != "si":
                        raise _FallbackToIterparse
                    pos = end_si + 5
                    if si_index in needed:
                        found[si_index] = escape_cell(_extract_si_text(si_elem))
                    si_index += 1
                    if si_index > max_needed or len(found) == len(needed):
                        return found
                    if si_index >= MAX_SHARED_STRINGS:
                        raise UnsafeArchiveError(
                            "Shared strings table exceeds safe size limit."
                        )
                    continue
                if not eof and blen - pos < 16 and buf[pos] == "<":
                    break
                raise _FallbackToIterparse

            if eof:
                raise _FallbackToIterparse
            buf = buf[pos:]
            pos = 0
            nxt_raw = stream.read(_FAST_READ_CHUNK)
            if not nxt_raw:
                eof = True
                try:
                    buf += decoder.decode(b"", final=True)
                except UnicodeDecodeError as exc:
                    raise _FallbackToIterparse from exc
            else:
                try:
                    buf += decoder.decode(nxt_raw, final=False)
                except UnicodeDecodeError as exc:
                    raise _FallbackToIterparse from exc
                if len(buf) > MAX_ROW_XML_BYTES:
                    raise _FallbackToIterparse


def _load_needed_shared_strings_iterparse(
    pkg: OoxmlPackage,
    sst_path: str,
    needed: set[int],
) -> dict[int, str]:
    max_needed = max(needed)
    found: dict[int, str] = {}
    si_index = 0
    sst_root: ET.Element | None = None
    ancestors: list[ET.Element] = []
    in_si = False
    si_elems = 0
    unknown_elems = 0
    unknown_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS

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
            else:
                unknown_elems += 1
                if unknown_elems > unknown_limit:
                    raise UnsafeArchiveError(
                        "XML part exceeds safe element count limit."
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


def _load_needed_shared_strings(
    pkg: OoxmlPackage,
    wb_rels: dict[str, tuple[str, str]],
    needed: set[int],
) -> dict[int, str]:
    """Stream xl/sharedStrings.xml keeping only pre-escaped indices in `needed`."""
    if not needed:
        return {}
    sst_path = _resolve_sst_path(pkg, wb_rels)
    if sst_path is None:
        return {}
    try:
        return _load_needed_shared_strings_fast(pkg, sst_path, needed)
    except _FallbackToIterparse:
        return _load_needed_shared_strings_iterparse(pkg, sst_path, needed)


class _EagerSstCache:
    """Lazy-loaded small shared-strings cache to avoid Pass-2 lookups on huge sheets."""

    def __init__(
        self, pkg: OoxmlPackage, wb_rels: dict[str, tuple[str, str]]
    ) -> None:
        self._pkg = pkg
        self._sst_path = _resolve_sst_path(pkg, wb_rels)
        self._attempted = False
        self.strings: list[str] | None = None
        self.by_str: dict[str, str] | None = None

    def ensure_loaded(self) -> tuple[list[str], dict[str, str]] | None:
        if self._attempted:
            if self.strings is not None and self.by_str is not None:
                return self.strings, self.by_str
            return None
        self._attempted = True
        if self._sst_path is None:
            return None
        info = self._pkg.get_info(self._sst_path)
        if info is None or info.file_size <= 0 or info.file_size > _EAGER_SST_MAX_BYTES:
            return None

        items: list[str] = []
        total_chars = 0
        sst_root: ET.Element | None = None
        ancestors: list[ET.Element] = []
        in_si = False
        si_elems = 0
        unknown_elems = 0
        unknown_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS
        try:
            for event, elem, depth in self._pkg.iterparse_xml(
                self._sst_path, max_bytes=MAX_STREAM_PART_BYTES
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
                    else:
                        unknown_elems += 1
                        if unknown_elems > unknown_limit:
                            raise UnsafeArchiveError(
                                "XML part exceeds safe element count limit."
                            )
                    continue

                ancestors.pop()
                parent = ancestors[-1] if ancestors else None
                if depth == 2 and tag == "si":
                    in_si = False
                    val = escape_cell(_extract_si_text(elem))
                    items.append(val)
                    total_chars += len(val)
                    elem.clear()
                    if sst_root is not None and len(sst_root) >= 512:
                        sst_root.clear()
                    if (
                        len(items) > _EAGER_SST_MAX_ENTRIES
                        or total_chars > _EAGER_SST_MAX_BYTES * 2
                    ):
                        # Larger than declared or too big for eager cache; defer.
                        return None
                elif not in_si and depth >= 2:
                    elem.clear()
                    if parent is not None and len(parent) >= 512:
                        parent.clear()
        except InvalidArchiveError:
            # Defer to per-index loader so partially corrupt SST matches iterparse.
            return None

        self.strings = items
        self.by_str = {str(i): s for i, s in enumerate(items)}
        return self.strings, self.by_str


@dataclass
class _SheetData:
    name: str
    header_row: dict[int, _CellToken] = field(default_factory=dict)
    has_header: bool = False
    # Entries: sparse cell dict, int count of omitted blank rows, or _PackedBlock.
    data_rows: list[dict[int, _CellToken] | int | _PackedBlock] = field(
        default_factory=list
    )
    kept_row_count: int = 0
    total_rows: int = 0
    last_phys_row: int = 0
    row_count_capped: bool = False
    stopped_on_blank_rows: bool = False
    min_col_kept: int | None = None
    max_col_kept: int = -1
    max_col_seen: int = -1
    cells_truncated: bool = False
    is_chart_sheet: bool = False
    dict_text_chars: int = 0
    dict_row_count: int = 0
    packed_chars: int = 0


def _format_cell_value_fast(
    cell_type: str,
    s_attr: str | None,
    v_text: str | None,
    inline_text: str | None,
    xf_date_kinds: list[_DateStyle | None],
    *,
    date1904: bool,
    eager_sst: list[str] | None,
) -> tuple[_CellToken | None, int]:
    """Parse a cell value and return (token, eager_sst_chars_added)."""
    if cell_type == "inlineStr":
        if inline_text is None or inline_text == "":
            return None, 0
        txt = (
            decode_ooxml_escapes(inline_text)
            if "_x" in inline_text
            else inline_text
        )
        if txt == "":
            return None, 0
        return escape_cell(txt), 0

    if v_text is None or v_text == "":
        return None, 0

    if cell_type == "s":
        try:
            idx = int(v_text)
        except ValueError:
            return None, 0
        if idx < 0:
            return None, 0
        if eager_sst is not None:
            resolved = eager_sst[idx] if idx < len(eager_sst) else ""
            return resolved, len(resolved)
        return idx, 0

    if cell_type == "b":
        return ("True" if v_text in ("1", "true", "True") else "False"), 0

    if cell_type == "str":
        txt = decode_ooxml_escapes(v_text) if "_x" in v_text else v_text
        if txt == "":
            return None, 0
        return escape_cell(txt), 0

    if cell_type in ("e", "d"):
        return escape_cell(v_text), 0

    # Numeric (default when t is omitted or "n").
    try:
        num = float(v_text)
    except ValueError:
        return escape_cell(v_text), 0

    if s_attr is not None:
        try:
            s_idx = int(s_attr)
        except ValueError:
            s_idx = -1
        if 0 <= s_idx < len(xf_date_kinds):
            date_style = xf_date_kinds[s_idx]
            if date_style is not None:
                date_kind, frac_secs = date_style
                return (
                    _format_excel_serial(
                        num,
                        date_kind,
                        date1904=date1904,
                        fractional_seconds=frac_secs,
                    ),
                    0,
                )

    return _format_cell(num), 0


def _parse_cell_token(
    cell_elem: ET.Element,
    xf_date_kinds: list[_DateStyle | None],
    *,
    date1904: bool,
    eager_sst: list[str] | None = None,
) -> tuple[_CellToken | None, int]:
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
            return None, 0
        txt = _extract_si_text(is_elem)
        if txt == "":
            return None, 0
        return escape_cell(txt), 0

    return _format_cell_value_fast(
        cell_type,
        cell_elem.get("s"),
        v_text,
        None,
        xf_date_kinds,
        date1904=date1904,
        eager_sst=eager_sst,
    )


def _record_kept_row(
    data: _SheetData,
    row_cells: dict[int, _CellToken],
    needed_sst: set[int],
    sst_ref_counts: dict[int, int],
    *,
    count_dict_row: bool = True,
) -> None:
    if not row_cells:
        return
    kept_min = min(row_cells)
    kept_max = max(row_cells)
    if data.min_col_kept is None or kept_min < data.min_col_kept:
        data.min_col_kept = kept_min
    if kept_max > data.max_col_kept:
        data.max_col_kept = kept_max
    if count_dict_row:
        data.dict_row_count += 1
    for tok in row_cells.values():
        if isinstance(tok, int):
            needed_sst.add(tok)
            sst_ref_counts[tok] = sst_ref_counts.get(tok, 0) + 1
        elif count_dict_row:
            data.dict_text_chars += len(tok)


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


def _extract_row_wrapper(
    header_prefix: str, sd_tag: str
) -> tuple[str, set[str]]:
    """Build a wrapper opening tag carrying <worksheet>/<sheetData> namespaces."""
    pos = 0
    hlen = len(header_prefix)
    while pos < hlen:
        while pos < hlen and header_prefix[pos] in " \t\r\n\ufeff":
            pos += 1
        if header_prefix.startswith("<?", pos):
            end_pi = header_prefix.find("?>", pos + 2)
            if end_pi == -1:
                raise _FallbackToIterparse
            pos = end_pi + 2
            continue
        break
    m_ws = _WORKSHEET_OPEN_RE.match(header_prefix, pos)
    if m_ws is None:
        raise _FallbackToIterparse
    xmlns_decls: dict[str, str] = {}
    for m in _XMLNS_DECL_RE.finditer(m_ws.group(0)):
        xmlns_decls[m.group(1)] = m.group(2)
    for m in _XMLNS_DECL_RE.finditer(sd_tag):
        xmlns_decls[m.group(1)] = m.group(2)
    declared_prefixes = {k.split(":", 1)[1] for k in xmlns_decls if ":" in k}
    declared_prefixes.add("xml")
    if xmlns_decls:
        decl_str = " ".join(f"{k}={v}" for k, v in xmlns_decls.items())
        wrap_open = f"<_w {decl_str}>"
    else:
        wrap_open = "<_w>"
    return wrap_open, declared_prefixes


def _parse_attrs_checked(
    attrs_str: str, declared_prefixes: set[str]
) -> dict[str, str]:
    """Parse XML attributes, rejecting duplicate names or undeclared prefixes."""
    if not attrs_str:
        return {}
    attrs: dict[str, str] = {}
    for m in _ATTR_KV_RE.finditer(attrs_str):
        k = m.group(1)
        if ":" in k:
            prefix = k.split(":", 1)[0]
            if prefix not in declared_prefixes:
                raise _FallbackToIterparse
        if k in attrs:
            raise _FallbackToIterparse
        attrs[k] = m.group(2)
    return attrs


def _build_blank_row_schema(
    row_attrs_str: str,
    r_str: str,
    row_body: str,
) -> re.Pattern[str] | None:
    """Compile a specialized regex matching repeated blank formatted rows."""
    if len(row_body) > 8192:
        return None
    r_token = f'r="{r_str}"'
    r_pos = row_attrs_str.find(r_token)
    if r_pos == -1:
        return None
    row_before_r = row_attrs_str[:r_pos]
    row_after_r = row_attrs_str[r_pos + len(r_token) :]

    parts: list[str] = [
        r"\s*<row",
        re.escape(row_before_r),
        r'r="([1-9]\d{0,6})"',
        re.escape(row_after_r),
        r">",
    ]
    pos = 0
    blen = len(row_body)
    count = 0
    while pos < blen:
        m = _BLANK_C_ITEM_RE.match(row_body, pos)
        if m is None:
            if not row_body[pos:].strip():
                parts.append(re.escape(row_body[pos:]))
                break
            return None
        if m.group(3) != r_str:
            return None
        parts.append(re.escape(m.group(1)))
        parts.append(re.escape(m.group(2)))
        parts.append(r"\1")
        parts.append(re.escape(m.group(4)))
        pos = m.end()
        count += 1
    if count == 0:
        return None
    parts.append(r"</row>")
    try:
        return re.compile("".join(parts))
    except re.error:
        return None


def _build_row_schema(
    row_attrs_str: str,
    r_str: str,
    row_body: str,
    col_cap: int,
    xf_date_kinds: list[_DateStyle | None],
    *,
    has_eager_sst: bool,
) -> _RowSchema | None:
    """Try to compile a specialized regex for homogeneous contiguous col-0 rows."""
    r_token = f'r="{r_str}"'
    r_pos = row_attrs_str.find(r_token)
    if r_pos == -1:
        return None
    row_before_r = row_attrs_str[:r_pos]
    row_after_r = row_attrs_str[r_pos + len(r_token) :]

    parts: list[str] = [
        r"\s*<row",
        re.escape(row_before_r),
        r'r="([1-9]\d{0,6})"',
        re.escape(row_after_r),
        r">",
    ]
    sst_indices: list[int] = []
    num_indices: list[int] = []
    inline_indices: list[int] = []

    pos = 0
    blen = len(row_body)
    col_idx = 0
    max_cols = min(_SCHEMA_MAX_COLS, col_cap)

    while pos < blen:
        m = _FAST_CELL_RE.match(row_body, pos)
        if m is None:
            return None
        if col_idx >= max_cols:
            return None
        # Only compile exact compact cells (no whitespace padding inside).
        c_raw = row_body[pos : m.end()]
        if c_raw[0] != "<":
            return None
        pos = m.end()

        c_attrs_str = m.group(1)
        f_attrs_str = m.group(2)
        f_self_close = m.group(3)
        v_text = m.group(5)
        inline_text = m.group(6)

        if f_attrs_str is not None:
            if f_self_close is not None:
                f_literal = f"<f{f_attrs_str}/>"
                if f_literal not in c_raw:
                    return None
                f_pat = re.escape(f_literal)
            else:
                f_open_literal = f"<f{f_attrs_str}>"
                if f_open_literal not in c_raw:
                    return None
                f_pat = f"{re.escape(f_open_literal)}{_SAFE_F_BODY_PAT}</f>"
        else:
            f_pat = ""

        expected_col = col_letter(col_idx)
        c_ref_token = f'r="{expected_col}{r_str}"'
        c_r_pos = c_attrs_str.find(c_ref_token)
        if c_r_pos == -1:
            return None
        c_before_r = c_attrs_str[:c_r_pos]
        c_after_r = c_attrs_str[c_r_pos + len(c_ref_token) :]

        attrs = dict(_ATTR_KV_RE.findall(c_attrs_str))
        cell_type = attrs.get("t", "")
        s_attr = attrs.get("s")

        if cell_type == "" or cell_type == "n":
            if v_text is None or v_text == "":
                return None
            if s_attr is not None:
                try:
                    s_idx = int(s_attr)
                except ValueError:
                    return None
                if 0 <= s_idx < len(xf_date_kinds) and xf_date_kinds[s_idx] is not None:
                    return None
            parts.append(
                f"<c{re.escape(c_before_r)}"
                f'r="{expected_col}\\1"'
                f"{re.escape(c_after_r)}>{f_pat}<v>({_SAFE_NUM_PAT})</v></c>"
            )
            num_indices.append(col_idx)
        elif cell_type == "s":
            if not has_eager_sst or v_text is None or v_text == "":
                return None
            parts.append(
                f"<c{re.escape(c_before_r)}"
                f'r="{expected_col}\\1"'
                f"{re.escape(c_after_r)}>{f_pat}<v>(0|[1-9]\\d*)</v></c>"
            )
            sst_indices.append(col_idx)
        elif cell_type == "str":
            if v_text is None or v_text == "":
                return None
            parts.append(
                f"<c{re.escape(c_before_r)}"
                f'r="{expected_col}\\1"'
                f"{re.escape(c_after_r)}>{f_pat}<v>([^<&\\r]+)</v></c>"
            )
            inline_indices.append(col_idx)
        elif cell_type == "inlineStr":
            if inline_text is None or inline_text == "":
                return None
            if 'xml:space="preserve"' in c_raw:
                t_open = '<t xml:space="preserve">'
            else:
                t_open = "<t>"
            parts.append(
                f"<c{re.escape(c_before_r)}"
                f'r="{expected_col}\\1"'
                f"{re.escape(c_after_r)}>{f_pat}<is>{t_open}([^<&\\r]+)</t></is></c>"
            )
            inline_indices.append(col_idx)
        else:
            return None

        col_idx += 1

    if col_idx == 0:
        return None
    parts.append(r"</row>")
    try:
        pat = re.compile("".join(parts))
    except re.error:
        return None

    return _RowSchema(
        pattern=pat,
        ncols=col_idx,
        pure_numeric=(not sst_indices and not inline_indices),
        sst_indices=tuple(sst_indices),
        num_indices=tuple(num_indices),
        inline_indices=tuple(inline_indices),
    )


def _read_sheet_fast(
    pkg: OoxmlPackage,
    sheet_name: str,
    sheet_path: str,
    *,
    headers: int,
    row_cap: int | None,
    col_cap: int,
    stop_at_cap: bool,
    stop_on_blanks: bool,
    xf_date_kinds: list[_DateStyle | None],
    date1904: bool,
    needed_sst: set[int],
    sst_ref_counts: dict[int, int],
    cell_budget: list[int],
    eager_sst_cache: _EagerSstCache,
    eager_sst_chars: list[int],
    running_output_chars: list[int],
) -> _SheetData:
    """Fast UTF-8 streaming worksheet parser with automatic iterparse fallback."""
    data = _SheetData(name=sheet_name)
    prev_sheet_row = 0
    first_used_row: int | None = None
    prev_nonempty_phys = 0
    consecutive_blank_xml_rows = 0
    unknown_elems = 0
    unknown_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS

    eager_sst_list: list[str] | None = None
    eager_sst_by_str: dict[str, str] | None = None
    eager_checked = False

    block_lines: list[str] = []
    block_ncols = 0

    schema: _RowSchema | None = None
    schema_recompiles = 0
    schema_misses = 0
    data_rows_seen_for_schema = 0
    blank_schema: re.Pattern[str] | None = None
    blank_schema_recompiles = 0

    def _flush_block() -> None:
        nonlocal block_ncols
        if block_lines:
            joined = "\n".join(block_lines)
            data.data_rows.append(
                _PackedBlock(block_ncols, len(block_lines), joined)
            )
            data.packed_chars += len(joined) + 1
            block_lines.clear()
            block_ncols = 0

    def _mark_stopped_on_blanks() -> None:
        data.stopped_on_blank_rows = True
        if data.total_rows > data.kept_row_count:
            data.row_count_capped = True

    def _ensure_eager_sst() -> None:
        nonlocal eager_sst_list, eager_sst_by_str, eager_checked
        if not eager_checked:
            eager_checked = True
            loaded = eager_sst_cache.ensure_loaded()
            if loaded is not None:
                eager_sst_list, eager_sst_by_str = loaded

    def _resolve_row_eager_sst(
        rcells: dict[int, _CellToken], cur_sst_chars: int
    ) -> int:
        if not eager_checked and any(
            isinstance(t, int) for t in rcells.values()
        ):
            _ensure_eager_sst()
            if eager_sst_list is not None:
                for c_k, c_v in list(rcells.items()):
                    if isinstance(c_v, int):
                        rv = (
                            eager_sst_list[c_v]
                            if c_v < len(eager_sst_list)
                            else ""
                        )
                        rcells[c_k] = rv
                        cur_sst_chars += len(rv)
        return cur_sst_chars

    with pkg.open_xml_stream(
        sheet_path, max_bytes=MAX_STREAM_PART_BYTES
    ) as stream:
        raw = stream.read(_FAST_READ_CHUNK)
        decoder, buf = _check_utf8_stream_header(raw)
        eof = False

        m_sd = _SHEETDATA_OPEN_RE.search(buf)
        if m_sd is None or "<!" in buf[: m_sd.end()]:
            raise _FallbackToIterparse

        header_prefix = buf[: m_sd.end()]
        sd_tag = m_sd.group(0)
        is_empty_sd = sd_tag.endswith("/>")
        try:
            hdr_root = ET.fromstring(
                header_prefix
                + ("</worksheet>" if is_empty_sd else "</sheetData></worksheet>")
            )
        except ET.ParseError as exc:
            raise _FallbackToIterparse from exc
        if local_tag(hdr_root.tag) != "worksheet":
            raise _FallbackToIterparse
        unknown_elems = max(sum(1 for _ in hdr_root.iter()) - 2, 0)
        if unknown_elems > unknown_limit:
            raise UnsafeArchiveError(
                "XML part exceeds safe element count limit."
            )
        if is_empty_sd:
            if not len(hdr_root) or local_tag(hdr_root[-1].tag) != "sheetData":
                raise _FallbackToIterparse
            return data

        row_wrap_open, declared_prefixes = _extract_row_wrapper(
            header_prefix, sd_tag
        )

        pos = m_sd.end()
        row_open_match = _ROW_OPEN_RE.match
        fast_cell_match = _FAST_CELL_RE.match
        blank_c_fullmatch = _BLANK_C_ROW_RE.fullmatch
        ws_match = _WS_RE.match
        illegal_search = _XML_ILLEGAL_CHAR_RE.search
        trail_zero_sub = _TRAIL_ZERO_RE.sub
        col_cache_get = _COL_INDEX_CACHE.get
        ref_split_match = _REF_COL_SPLIT_RE.match

        done = False
        while not done:
            blen = len(buf)
            while pos < blen:
                # ── Fast repeated blank-row schema inner loop ──
                if blank_schema is not None and consecutive_blank_xml_rows > 0:
                    b_match = blank_schema.match
                    b_matched = False
                    while pos < blen:
                        bm = b_match(buf, pos)
                        if bm is None:
                            break
                        b_matched = True
                        pos = bm.end()
                        r_val = int(bm.group(1))
                        if r_val <= MAX_EXCEL_ROW:
                            if r_val > prev_sheet_row:
                                prev_sheet_row = r_val
                                advanced = True
                            else:
                                nxt = prev_sheet_row + 1
                                if nxt <= MAX_EXCEL_ROW:
                                    prev_sheet_row = nxt
                                    advanced = True
                                else:
                                    advanced = False
                            if advanced:
                                consecutive_blank_xml_rows += 1
                                if (
                                    stop_on_blanks
                                    and consecutive_blank_xml_rows
                                    >= ROW_COUNT_SCAN_LIMIT
                                ):
                                    _mark_stopped_on_blanks()
                                    done = True
                                    break
                            else:
                                unknown_elems += 1
                                if unknown_elems > unknown_limit:
                                    raise UnsafeArchiveError(
                                        "XML part exceeds safe element count limit."
                                    )
                        else:
                            unknown_elems += 1
                            if unknown_elems > unknown_limit:
                                raise UnsafeArchiveError(
                                    "XML part exceeds safe element count limit."
                                )
                    if done or pos >= blen:
                        break
                    if not b_matched:
                        blank_schema = None

                # ── Fast homogeneous row-schema inner loop ──
                if (
                    schema is not None
                    and (row_cap is None or data.kept_row_count < row_cap)
                    and first_used_row is not None
                    and prev_nonempty_phys == prev_sheet_row - first_used_row + 1
                ):
                    s_match = schema.pattern.match
                    s_ncols = schema.ncols
                    s_pure = schema.pure_numeric
                    s_sst = schema.sst_indices
                    s_num = schema.num_indices
                    s_inline = schema.inline_indices
                    sst_get = (
                        eager_sst_by_str.get
                        if eager_sst_by_str is not None
                        else None
                    )
                    budget_rem = cell_budget[0]
                    out_chars = running_output_chars[0]
                    sst_exp = eager_sst_chars[0]
                    kept_cnt = data.kept_row_count
                    row_limit = row_cap
                    matched_any = False

                    while pos < blen:
                        sm = s_match(buf, pos)
                        if sm is None:
                            break
                        r_val = int(sm.group(1))
                        if r_val != prev_sheet_row + 1 or r_val > MAX_EXCEL_ROW:
                            break

                        pos = sm.end()
                        prev_sheet_row = r_val
                        matched_any = True

                        if s_pure:
                            line = "| " + " | ".join(sm.groups()[1:]) + " |"
                            if "0 |" in line:
                                line = trail_zero_sub(r"\1", line)
                        else:
                            vals = list(sm.groups()[1:])
                            if s_sst and sst_get is not None:
                                for si in s_sst:
                                    sv = sst_get(vals[si], "")
                                    vals[si] = sv
                                    sst_exp += len(sv)
                                if sst_exp > MAX_OUTPUT_CHARS:
                                    raise UnsafeArchiveError(
                                        "Shared strings expansion exceeds safe limit."
                                    )
                            if s_num:
                                for ni in s_num:
                                    nv = vals[ni]
                                    if nv[-1] == "0" and "." in nv:
                                        vals[ni] = nv.rstrip("0").rstrip(".")
                            if s_inline:
                                for ii in s_inline:
                                    iv = vals[ii]
                                    if "]]>" in iv:
                                        raise _FallbackToIterparse
                                    if (
                                        not iv.isascii()
                                        or not iv.isprintable()
                                        or "|" in iv
                                        or "_x" in iv
                                    ):
                                        if illegal_search(iv) is not None:
                                            raise _FallbackToIterparse
                                        if "_x" in iv:
                                            iv = decode_ooxml_escapes(iv)
                                        vals[ii] = escape_cell(iv)
                            line = "| " + " | ".join(vals) + " |"

                        out_chars += len(line) + 1
                        if out_chars > MAX_OUTPUT_CHARS:
                            raise UnsafeArchiveError(
                                "Spreadsheet output exceeds safe size limit."
                            )

                        if block_lines and block_ncols != s_ncols:
                            _flush_block()
                        block_ncols = s_ncols
                        block_lines.append(line)
                        if len(block_lines) >= _PACKED_BLOCK_ROWS:
                            _flush_block()

                        kept_cnt += 1
                        budget_rem -= s_ncols
                        if budget_rem <= 0:
                            data.cells_truncated = True
                            done = True
                            break
                        if row_limit is not None and kept_cnt >= row_limit:
                            if stop_at_cap:
                                done = True
                            break

                    if matched_any:
                        delta_rows = kept_cnt - data.kept_row_count
                        data.kept_row_count = kept_cnt
                        data.total_rows += delta_rows
                        prev_nonempty_phys += delta_rows
                        data.last_phys_row = prev_nonempty_phys
                        if s_ncols - 1 > data.max_col_kept:
                            data.max_col_kept = s_ncols - 1
                        if s_ncols - 1 > data.max_col_seen:
                            data.max_col_seen = s_ncols - 1
                        cell_budget[0] = budget_rem
                        running_output_chars[0] = out_chars
                        eager_sst_chars[0] = sst_exp
                        consecutive_blank_xml_rows = 0
                        schema_misses = 0
                        if done:
                            break
                        if pos >= blen:
                            break
                        # If we stopped because we hit row_cap, fall through cleanly.
                        if row_cap is not None and data.kept_row_count >= row_cap:
                            pass
                        else:
                            schema_misses += 1
                            if schema_misses >= _SCHEMA_MISS_THRESHOLD:
                                schema = None
                                schema_misses = 0
                    else:
                        schema_misses += 1
                        if schema_misses >= _SCHEMA_MISS_THRESHOLD:
                            schema = None
                            schema_misses = 0

                # ── Skip whitespace before next tag ──
                wm = ws_match(buf, pos)
                if wm is not None:
                    pos = wm.end()
                if pos >= blen:
                    break

                if buf.startswith("</sheetData>", pos):
                    done = True
                    break

                # ── Match <row ...> or <row .../> ──
                rm = row_open_match(buf, pos)
                if rm is None:
                    if not eof:
                        # Could be a tag split across chunk boundary.
                        gt = buf.find(">", pos)
                        if gt == -1:
                            if blen - pos > MAX_ROW_XML_BYTES:
                                raise _FallbackToIterparse
                            break
                    raise _FallbackToIterparse

                row_attrs_str = rm.group(1)
                is_self_closing = rm.group(2) == "/"
                tag_end = rm.end()

                if is_self_closing:
                    row_attrs = _parse_attrs_checked(
                        row_attrs_str, declared_prefixes
                    )
                    pos = tag_end
                    sheet_row = _row_index_from_r_attr(
                        row_attrs.get("r"), prev_sheet_row
                    )
                    if sheet_row is not None:
                        prev_sheet_row = sheet_row
                        consecutive_blank_xml_rows += 1
                        if (
                            stop_on_blanks
                            and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
                        ):
                            _mark_stopped_on_blanks()
                            done = True
                            break
                    else:
                        unknown_elems += 1
                        if unknown_elems > unknown_limit:
                            raise UnsafeArchiveError(
                                "XML part exceeds safe element count limit."
                            )
                    continue

                end_row = buf.find("</row>", tag_end)
                if end_row == -1:
                    if blen - pos > MAX_ROW_XML_BYTES:
                        raise _FallbackToIterparse
                    break

                row_start = pos
                row_body = buf[tag_end:end_row]
                next_pos = end_row + 6

                if "<row" in row_body:
                    raise _FallbackToIterparse
                if row_body.count("<") - row_body.count("</") > MAX_ROW_ELEMENTS:
                    raise UnsafeArchiveError(
                        "Worksheet row exceeds safe element count limit."
                    )

                row_attrs = _parse_attrs_checked(row_attrs_str, declared_prefixes)
                r_attr = row_attrs.get("r")

                # ── Ultra-fast skip for blank formatted rows (<c r="..." s="..."/>) ──
                if (
                    "<v" not in row_body
                    and "<is" not in row_body
                    and (
                        not row_body.strip()
                        or blank_c_fullmatch(row_body) is not None
                    )
                ):
                    if r_attr and r_attr.isascii() and r_attr.isdigit():
                        sheet_row = _row_index_from_r_attr(r_attr, prev_sheet_row)
                    else:
                        fc = _FIRST_C_REF_RE.search(row_body)
                        sheet_row = None
                        if fc is not None:
                            rv = _row_index_from_ref(fc.group(1))
                            if rv is not None:
                                if rv > MAX_EXCEL_ROW:
                                    sheet_row = None
                                elif rv > prev_sheet_row:
                                    sheet_row = rv
                                else:
                                    nxt = prev_sheet_row + 1
                                    sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None
                            else:
                                nxt = prev_sheet_row + 1
                                sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None
                        else:
                            nxt = prev_sheet_row + 1
                            sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None
                    pos = next_pos
                    if sheet_row is not None:
                        prev_sheet_row = sheet_row
                        consecutive_blank_xml_rows += 1
                        if (
                            blank_schema is None
                            and r_attr is not None
                            and consecutive_blank_xml_rows >= 4
                            and blank_schema_recompiles < _SCHEMA_MAX_RECOMPILES
                            and row_body.strip()
                        ):
                            cand_blank = _build_blank_row_schema(
                                row_attrs_str, r_attr, row_body
                            )
                            if cand_blank is not None:
                                blank_schema = cand_blank
                                blank_schema_recompiles += 1
                        if (
                            stop_on_blanks
                            and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
                        ):
                            _mark_stopped_on_blanks()
                            done = True
                            break
                    else:
                        unknown_elems += 1
                        if unknown_elems > unknown_limit:
                            raise UnsafeArchiveError(
                                "XML part exceeds safe element count limit."
                            )
                    continue

                # ── Parse cells in row_body (fast regex, else single-row ET) ──
                parsed_via_et = False
                row_elem: ET.Element | None = None
                row_cells: dict[int, _CellToken] = {}
                prev_col = -1
                row_max_col = -1
                row_sst_chars = 0
                first_cell_ref: str | None = None
                has_any_for_cap = False
                counting_only = (
                    row_cap is not None and data.kept_row_count >= row_cap
                )

                cpos = 0
                rblen = len(row_body)
                fast_ok = True
                while cpos < rblen:
                    cm = fast_cell_match(row_body, cpos)
                    if cm is None:
                        if not row_body[cpos:].strip():
                            cpos = rblen
                            break
                        fast_ok = False
                        break
                    cpos = cm.end()
                    c_attrs = _parse_attrs_checked(cm.group(1), declared_prefixes)
                    f_attrs_str = cm.group(2)
                    if f_attrs_str:
                        _parse_attrs_checked(f_attrs_str, declared_prefixes)
                    f_text = cm.group(4)
                    if f_text:
                        if (
                            not f_text.isascii() or not f_text.isprintable()
                        ) and illegal_search(f_text) is not None:
                            raise _FallbackToIterparse
                        if "]]>" in f_text:
                            raise _FallbackToIterparse
                    ref = c_attrs.get("r")
                    if first_cell_ref is None:
                        first_cell_ref = ref or ""

                    v_text = cm.group(5)
                    inline_text = cm.group(6)
                    if v_text:
                        if (
                            not v_text.isascii() or not v_text.isprintable()
                        ) and illegal_search(v_text) is not None:
                            raise _FallbackToIterparse
                        if "]]>" in v_text:
                            raise _FallbackToIterparse
                    if inline_text:
                        if (
                            not inline_text.isascii()
                            or not inline_text.isprintable()
                        ) and illegal_search(inline_text) is not None:
                            raise _FallbackToIterparse
                        if "]]>" in inline_text:
                            raise _FallbackToIterparse

                    if counting_only:
                        if (v_text is not None and v_text != "") or (
                            inline_text is not None and inline_text != ""
                        ):
                            has_any_for_cap = True
                        continue

                    if ref:
                        rm_ref = ref_split_match(ref)
                        if rm_ref is not None:
                            c_letters = rm_ref.group(1)
                            col_idx = col_cache_get(c_letters)
                            if col_idx is None:
                                col_idx = _col_index_from_ref(ref)
                        else:
                            col_idx = _col_index_from_ref(ref)
                    else:
                        col_idx = None
                    if col_idx is None:
                        col_idx = prev_col + 1
                    prev_col = col_idx

                    cell_type = c_attrs.get("t", "")

                    tok, add_sst = _format_cell_value_fast(
                        cell_type,
                        c_attrs.get("s"),
                        v_text,
                        inline_text,
                        xf_date_kinds,
                        date1904=date1904,
                        eager_sst=eager_sst_list,
                    )
                    if tok is None:
                        continue
                    if col_idx > row_max_col:
                        row_max_col = col_idx
                    if col_idx < col_cap:
                        row_cells[col_idx] = tok
                        row_sst_chars += add_sst

                if not fast_ok:
                    row_xml = buf[row_start:next_pos]
                    if "<!" in row_xml or "<?" in row_xml:
                        raise _FallbackToIterparse
                    try:
                        wrap_elem = ET.fromstring(
                            row_wrap_open + row_xml + "</_w>"
                        )
                    except ET.ParseError as exc:
                        raise _FallbackToIterparse from exc
                    if (
                        len(wrap_elem) != 1
                        or local_tag(wrap_elem[0].tag) != "row"
                    ):
                        raise _FallbackToIterparse
                    row_elem = wrap_elem[0]
                    depth_stack: list[tuple[ET.Element, int]] = [(row_elem, 3)]
                    while depth_stack:
                        node, d = depth_stack.pop()
                        if d > MAX_XML_DEPTH:
                            raise UnsafeArchiveError(
                                "XML nesting depth exceeds safe limit."
                            )
                        for ch in node:
                            depth_stack.append((ch, d + 1))
                    parsed_via_et = True

                pos = next_pos

                # Determine sheet_row identically to _row_index_from_elem.
                if parsed_via_et and row_elem is not None:
                    sheet_row = _row_index_from_elem(row_elem, prev_sheet_row)
                elif r_attr and r_attr.isascii() and r_attr.isdigit():
                    sheet_row = _row_index_from_r_attr(r_attr, prev_sheet_row)
                else:
                    if first_cell_ref:
                        rv = _row_index_from_ref(first_cell_ref)
                        if rv is not None:
                            if rv > MAX_EXCEL_ROW:
                                sheet_row = None
                            elif rv > prev_sheet_row:
                                sheet_row = rv
                            else:
                                nxt = prev_sheet_row + 1
                                sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None
                        else:
                            nxt = prev_sheet_row + 1
                            sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None
                    else:
                        nxt = prev_sheet_row + 1
                        sheet_row = nxt if nxt <= MAX_EXCEL_ROW else None

                if sheet_row is None:
                    unknown_elems += 1
                    if unknown_elems > unknown_limit:
                        raise UnsafeArchiveError(
                            "XML part exceeds safe element count limit."
                        )
                    continue
                prev_sheet_row = sheet_row

                if counting_only:
                    if parsed_via_et and row_elem is not None:
                        has_any_for_cap = _row_has_non_empty_cell(row_elem)
                    if has_any_for_cap and first_used_row is not None:
                        consecutive_blank_xml_rows = 0
                        phys_row = sheet_row - first_used_row + 1
                        gap = max(phys_row - prev_nonempty_phys - 1, 0)
                        delta = (
                            (gap + 1)
                            if gap <= MAX_CONSECUTIVE_BLANK_ROWS
                            else 2
                        )
                        prev_nonempty_phys = phys_row
                        data.last_phys_row = phys_row
                        data.total_rows += delta
                        if stop_at_cap:
                            data.row_count_capped = True
                            done = True
                            break
                        if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                            data.total_rows = ROW_COUNT_SCAN_LIMIT
                            data.row_count_capped = True
                            done = True
                            break
                    elif not has_any_for_cap:
                        consecutive_blank_xml_rows += 1
                        if (
                            stop_on_blanks
                            and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
                        ):
                            _mark_stopped_on_blanks()
                            done = True
                            break
                    continue

                if parsed_via_et and row_elem is not None:
                    row_cells = {}
                    prev_col = -1
                    row_max_col = -1
                    row_sst_chars = 0
                    for c_elem in row_elem:
                        if local_tag(c_elem.tag) != "c":
                            continue
                        ref = c_elem.get("r")
                        col_idx = _col_index_from_ref(ref) if ref else None
                        if col_idx is None:
                            col_idx = prev_col + 1
                        prev_col = col_idx

                        tok, add_sst = _parse_cell_token(
                            c_elem,
                            xf_date_kinds,
                            date1904=date1904,
                            eager_sst=eager_sst_list,
                        )
                        if tok is None:
                            continue
                        if col_idx > row_max_col:
                            row_max_col = col_idx
                        if col_idx < col_cap:
                            row_cells[col_idx] = tok
                            row_sst_chars += add_sst

                if row_max_col < 0:
                    consecutive_blank_xml_rows += 1
                    if (
                        stop_on_blanks
                        and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
                    ):
                        _mark_stopped_on_blanks()
                        done = True
                        break
                    continue

                consecutive_blank_xml_rows = 0

                if first_used_row is None:
                    first_used_row = sheet_row

                phys_row = sheet_row - first_used_row + 1
                data.last_phys_row = phys_row

                if headers > 0:
                    if phys_row < headers:
                        prev_nonempty_phys = phys_row
                        continue
                    if phys_row == headers:
                        row_sst_chars = _resolve_row_eager_sst(
                            row_cells, row_sst_chars
                        )
                        eager_sst_chars[0] += row_sst_chars
                        if eager_sst_chars[0] > MAX_OUTPUT_CHARS:
                            raise UnsafeArchiveError(
                                "Shared strings expansion exceeds safe limit."
                            )
                        data.header_row = row_cells
                        data.has_header = True
                        if row_max_col > data.max_col_seen:
                            data.max_col_seen = row_max_col
                        _record_kept_row(
                            data,
                            row_cells,
                            needed_sst,
                            sst_ref_counts,
                            count_dict_row=False,
                        )
                        prev_nonempty_phys = phys_row
                        continue
                    if not data.has_header and prev_nonempty_phys < headers < phys_row:
                        data.has_header = True
                        data.header_row = {}

                if row_max_col > data.max_col_seen:
                    data.max_col_seen = row_max_col

                data_start = (headers + 1) if headers > 0 else 1
                gap_start = max(prev_nonempty_phys + 1, data_start)
                blank_gap = max(0, phys_row - gap_start)
                if blank_gap > 0:
                    _flush_block()
                    if row_cells:
                        kept_min = min(row_cells)
                        kept_max = max(row_cells)
                        if data.min_col_kept is None or kept_min < data.min_col_kept:
                            data.min_col_kept = kept_min
                        if kept_max > data.max_col_kept:
                            data.max_col_kept = kept_max

                    if blank_gap > MAX_CONSECUTIVE_BLANK_ROWS:
                        if row_cap is None or data.kept_row_count < row_cap:
                            data.data_rows.append(blank_gap)
                            data.kept_row_count += 1
                            data.total_rows += 1
                            cell_budget[0] -= 1
                            if cell_budget[0] <= 0:
                                data.cells_truncated = True
                                prev_nonempty_phys = phys_row
                                done = True
                                break
                            if (
                                stop_at_cap
                                and row_cap is not None
                                and data.kept_row_count >= row_cap
                            ):
                                prev_nonempty_phys = phys_row
                                data.total_rows += 1
                                data.row_count_capped = True
                                done = True
                                break
                        else:
                            prev_nonempty_phys = phys_row
                            data.total_rows += 2
                            if stop_at_cap or data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                                if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                                    data.total_rows = ROW_COUNT_SCAN_LIMIT
                                data.row_count_capped = True
                                done = True
                                break
                            continue
                    else:
                        can_keep = blank_gap
                        if row_cap is not None:
                            can_keep = min(
                                can_keep, max(0, row_cap - data.kept_row_count)
                            )
                        can_keep = min(can_keep, max(0, cell_budget[0]))
                        if can_keep > 0:
                            data.data_rows.extend({} for _ in range(can_keep))
                            data.kept_row_count += can_keep
                            data.total_rows += can_keep
                            data.dict_row_count += can_keep
                            cell_budget[0] -= can_keep
                        overflow = blank_gap - can_keep
                        if overflow > 0:
                            if row_cap is None or cell_budget[0] <= 0:
                                data.cells_truncated = True
                                prev_nonempty_phys = phys_row
                                done = True
                                break
                            prev_nonempty_phys = phys_row
                            if stop_at_cap:
                                data.total_rows += 1
                                data.row_count_capped = True
                                done = True
                                break
                            data.total_rows += overflow + 1
                            if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                                data.total_rows = ROW_COUNT_SCAN_LIMIT
                                data.row_count_capped = True
                                done = True
                                break
                            continue

                if row_cap is not None and data.kept_row_count >= row_cap:
                    data.total_rows += 1
                    prev_nonempty_phys = phys_row
                    if stop_at_cap:
                        data.row_count_capped = True
                        done = True
                        break
                    if data.total_rows >= ROW_COUNT_SCAN_LIMIT:
                        data.total_rows = ROW_COUNT_SCAN_LIMIT
                        data.row_count_capped = True
                        done = True
                        break
                    continue

                row_sst_chars = _resolve_row_eager_sst(row_cells, row_sst_chars)
                eager_sst_chars[0] += row_sst_chars
                if eager_sst_chars[0] > MAX_OUTPUT_CHARS:
                    raise UnsafeArchiveError(
                        "Shared strings expansion exceeds safe limit."
                    )

                # Pack contiguous col-0 resolved rows into compact blocks.
                can_pack = False
                if row_cells:
                    kept_min = min(row_cells)
                    kept_max = max(row_cells)
                    if data.min_col_kept is None or kept_min < data.min_col_kept:
                        data.min_col_kept = kept_min
                    if kept_max > data.max_col_kept:
                        data.max_col_kept = kept_max
                    if (
                        data.min_col_kept == 0
                        and (kept_max + 1 <= 32 or len(row_cells) * 2 >= kept_max + 1)
                        and not any(isinstance(t, int) for t in row_cells.values())
                    ):
                        can_pack = True

                if can_pack:
                    ncols = max(row_cells) + 1
                    cells_list = [
                        str(row_cells.get(c, "")) for c in range(ncols)
                    ]
                    line = "| " + " | ".join(cells_list) + " |"
                    running_output_chars[0] += len(line) + 1
                    if running_output_chars[0] > MAX_OUTPUT_CHARS:
                        raise UnsafeArchiveError(
                            "Spreadsheet output exceeds safe size limit."
                        )
                    if block_lines and block_ncols != ncols:
                        _flush_block()
                    block_ncols = ncols
                    block_lines.append(line)
                    if len(block_lines) >= _PACKED_BLOCK_ROWS:
                        _flush_block()
                else:
                    _flush_block()
                    _record_kept_row(
                        data, row_cells, needed_sst, sst_ref_counts
                    )
                    data.data_rows.append(row_cells)

                data.total_rows += 1
                data.kept_row_count += 1
                prev_nonempty_phys = phys_row

                # Learn a homogeneous row schema once a sheet looks large.
                data_rows_seen_for_schema += 1
                if (
                    schema is None
                    and not parsed_via_et
                    and can_pack
                    and r_attr is not None
                    and data.min_col_kept == 0
                    and data_rows_seen_for_schema >= _SCHEMA_MIN_DATA_ROWS
                    and schema_recompiles < _SCHEMA_MAX_RECOMPILES
                ):
                    cand = _build_row_schema(
                        row_attrs_str,
                        r_attr,
                        row_body,
                        col_cap,
                        xf_date_kinds,
                        has_eager_sst=(eager_sst_by_str is not None),
                    )
                    if cand is not None:
                        schema = cand
                        schema_recompiles += 1
                        schema_misses = 0

                cell_budget[0] -= max(len(row_cells), 1)
                if cell_budget[0] <= 0:
                    data.cells_truncated = True
                    done = True
                    break

                if (
                    stop_at_cap
                    and row_cap is not None
                    and data.kept_row_count >= row_cap
                ):
                    done = True
                    break

            if done:
                break
            if eof:
                # Reached EOF before </sheetData>: let iterparse report malformed XML.
                raise _FallbackToIterparse

            buf = buf[pos:]
            pos = 0
            nxt_raw = stream.read(_FAST_READ_CHUNK)
            if not nxt_raw:
                eof = True
                try:
                    buf += decoder.decode(b"", final=True)
                except UnicodeDecodeError as exc:
                    raise _FallbackToIterparse from exc
            else:
                try:
                    buf += decoder.decode(nxt_raw, final=False)
                except UnicodeDecodeError as exc:
                    raise _FallbackToIterparse from exc
                if len(buf) > MAX_ROW_XML_BYTES:
                    raise _FallbackToIterparse

    _flush_block()
    return data


def _read_sheet_iterparse(
    pkg: OoxmlPackage,
    sheet_name: str,
    sheet_path: str,
    *,
    headers: int,
    row_cap: int | None,
    col_cap: int,
    stop_at_cap: bool,
    stop_on_blanks: bool,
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
    unknown_elems = 0
    unknown_limit = _ooxml.MAX_UNKNOWN_XML_ELEMENTS
    ancestors: list[ET.Element] = []
    prev_sheet_row = 0
    first_used_row: int | None = None
    prev_nonempty_phys = 0
    consecutive_blank_xml_rows = 0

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
                elif depth >= 2:
                    unknown_elems += 1
                    if unknown_elems > unknown_limit:
                        raise UnsafeArchiveError(
                            "XML part exceeds safe element count limit."
                        )
            elif not in_row:
                if depth == sheet_data_depth + 1 and tag == "row":
                    in_row = True
                    row_elems = 0
                else:
                    unknown_elems += 1
                    if unknown_elems > unknown_limit:
                        raise UnsafeArchiveError(
                            "XML part exceeds safe element count limit."
                        )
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
            unknown_elems += 1
            if unknown_elems > unknown_limit:
                raise UnsafeArchiveError(
                    "XML part exceeds safe element count limit."
                )
            continue
        prev_sheet_row = sheet_row

        if row_cap is not None and data.kept_row_count >= row_cap:
            has_any = _row_has_non_empty_cell(elem)
            elem.clear()
            if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
                sheet_data_elem.clear()
            if has_any and first_used_row is not None:
                consecutive_blank_xml_rows = 0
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
            elif not has_any:
                consecutive_blank_xml_rows += 1
                if (
                    stop_on_blanks
                    and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
                ):
                    data.stopped_on_blank_rows = True
                    if data.total_rows > data.kept_row_count:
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

            tok, _ = _parse_cell_token(
                c_elem,
                xf_date_kinds,
                date1904=date1904,
            )
            if tok is None:
                continue

            if col_idx > row_max_col:
                row_max_col = col_idx
            if col_idx < col_cap:
                row_cells[col_idx] = tok

        elem.clear()
        if sheet_data_elem is not None and len(sheet_data_elem) >= 512:
            sheet_data_elem.clear()

        if row_max_col < 0:
            consecutive_blank_xml_rows += 1
            if (
                stop_on_blanks
                and consecutive_blank_xml_rows >= ROW_COUNT_SCAN_LIMIT
            ):
                data.stopped_on_blank_rows = True
                if data.total_rows > data.kept_row_count:
                    data.row_count_capped = True
                break
            continue

        consecutive_blank_xml_rows = 0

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
                _record_kept_row(
                    data,
                    row_cells,
                    needed_sst,
                    sst_ref_counts,
                    count_dict_row=False,
                )
                prev_nonempty_phys = phys_row
                continue
            if not data.has_header and prev_nonempty_phys < headers < phys_row:
                data.has_header = True
                data.header_row = {}

        if row_max_col > data.max_col_seen:
            data.max_col_seen = row_max_col

        data_start = (headers + 1) if headers > 0 else 1
        gap_start = max(prev_nonempty_phys + 1, data_start)
        blank_gap = max(0, phys_row - gap_start)
        if blank_gap > 0:
            if row_cells:
                kept_min = min(row_cells)
                kept_max = max(row_cells)
                if data.min_col_kept is None or kept_min < data.min_col_kept:
                    data.min_col_kept = kept_min
                if kept_max > data.max_col_kept:
                    data.max_col_kept = kept_max

            if blank_gap > MAX_CONSECUTIVE_BLANK_ROWS:
                if row_cap is None or data.kept_row_count < row_cap:
                    data.data_rows.append(blank_gap)
                    data.kept_row_count += 1
                    data.total_rows += 1
                    cell_budget[0] -= 1
                    if cell_budget[0] <= 0:
                        data.cells_truncated = True
                        prev_nonempty_phys = phys_row
                        break
                    if (
                        stop_at_cap
                        and row_cap is not None
                        and data.kept_row_count >= row_cap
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
                        can_keep, max(0, row_cap - data.kept_row_count)
                    )
                can_keep = min(can_keep, max(0, cell_budget[0]))
                if can_keep > 0:
                    data.data_rows.extend({} for _ in range(can_keep))
                    data.kept_row_count += can_keep
                    data.total_rows += can_keep
                    data.dict_row_count += can_keep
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

        if row_cap is not None and data.kept_row_count >= row_cap:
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
        data.kept_row_count += 1
        data.data_rows.append(row_cells)
        prev_nonempty_phys = phys_row

        cell_budget[0] -= max(len(row_cells), 1)
        if cell_budget[0] <= 0:
            data.cells_truncated = True
            break

        if stop_at_cap and row_cap is not None and data.kept_row_count >= row_cap:
            break

    return data


def _read_sheet(
    pkg: OoxmlPackage,
    sheet_name: str,
    sheet_path: str,
    *,
    headers: int,
    row_cap: int | None,
    col_cap: int,
    stop_at_cap: bool,
    stop_on_blanks: bool,
    xf_date_kinds: list[_DateStyle | None],
    date1904: bool,
    needed_sst: set[int],
    sst_ref_counts: dict[int, int],
    cell_budget: list[int],
    eager_sst_cache: _EagerSstCache,
    eager_sst_chars: list[int],
    running_output_chars: list[int],
) -> _SheetData:
    sheet_needed: set[int] = set()
    sheet_sst_counts: dict[int, int] = {}
    sheet_budget = [cell_budget[0]]
    sheet_eager_chars = [eager_sst_chars[0]]
    sheet_out_chars = [running_output_chars[0]]
    try:
        sdata = _read_sheet_fast(
            pkg,
            sheet_name,
            sheet_path,
            headers=headers,
            row_cap=row_cap,
            col_cap=col_cap,
            stop_at_cap=stop_at_cap,
            stop_on_blanks=stop_on_blanks,
            xf_date_kinds=xf_date_kinds,
            date1904=date1904,
            needed_sst=sheet_needed,
            sst_ref_counts=sheet_sst_counts,
            cell_budget=sheet_budget,
            eager_sst_cache=eager_sst_cache,
            eager_sst_chars=sheet_eager_chars,
            running_output_chars=sheet_out_chars,
        )
    except _FallbackToIterparse:
        return _read_sheet_iterparse(
            pkg,
            sheet_name,
            sheet_path,
            headers=headers,
            row_cap=row_cap,
            col_cap=col_cap,
            stop_at_cap=stop_at_cap,
            stop_on_blanks=stop_on_blanks,
            xf_date_kinds=xf_date_kinds,
            date1904=date1904,
            needed_sst=needed_sst,
            sst_ref_counts=sst_ref_counts,
            cell_budget=cell_budget,
        )

    cell_budget[0] = sheet_budget[0]
    eager_sst_chars[0] = sheet_eager_chars[0]
    running_output_chars[0] = sheet_out_chars[0]
    if sheet_needed:
        needed_sst.update(sheet_needed)
        for idx, cnt in sheet_sst_counts.items():
            sst_ref_counts[idx] = sst_ref_counts.get(idx, 0) + cnt
    return sdata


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
    if isinstance(tok, int):
        return sst.get(tok, "")
    return tok


def _preflight_output_size(
    collected: list[_SheetData],
    sst_map: dict[int, str],
    deferred_sst_chars: int,
) -> None:
    """Reject > MAX_OUTPUT_CHARS workbooks before streaming any stdout chunks."""
    est = deferred_sst_chars
    for sdata in collected:
        if sdata.is_chart_sheet or (not sdata.has_header and sdata.kept_row_count == 0):
            continue
        min_col = sdata.min_col_kept if sdata.min_col_kept is not None else 0
        col_end = sdata.max_col_kept + 1
        col_count = col_end - min_col
        if col_count <= 0:
            continue
        est += sdata.packed_chars + sdata.dict_text_chars
        est += sdata.dict_row_count * (3 * col_count + 2)
        if est > MAX_OUTPUT_CHARS:
            raise UnsafeArchiveError(
                "Spreadsheet output exceeds safe size limit."
            )


def iter_markdown_chunks(
    path: Path,
    *,
    head: int | None = None,
    sheet: str | None = None,
    headers: int = 1,
    show_all: bool = False,
    **_kwargs,
) -> Iterator[str]:
    """Yield markdown chunks whose '\\n'.join equals to_markdown()."""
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
            eager_sst_cache = _EagerSstCache(pkg, wb_rels)
            col_cap = MAX_COL_CAP if show_all else DEFAULT_COL_CAP
            needed_sst: set[int] = set()
            sst_ref_counts: dict[int, int] = {}
            collected: list[_SheetData] = []
            cell_budget = [MAX_TOTAL_CELLS]
            eager_sst_chars = [0]
            running_output_chars = [0]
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
                    stop_on_blanks=not show_all,
                    xf_date_kinds=xf_date_kinds,
                    date1904=date1904,
                    needed_sst=needed_sst,
                    sst_ref_counts=sst_ref_counts,
                    cell_budget=cell_budget,
                    eager_sst_cache=eager_sst_cache,
                    eager_sst_chars=eager_sst_chars,
                    running_output_chars=running_output_chars,
                )
                collected.append(sdata)
                if len(collected) > 1:
                    est_lines += 3
                est_lines += (
                    4
                    + sdata.kept_row_count
                    + (2 if sdata.stopped_on_blank_rows else 0)
                )

                if cell_budget[0] <= 0:
                    break

            sst_map = _load_needed_shared_strings(pkg, wb_rels, needed_sst)

            deferred_sst_chars = sum(
                len(sst_map.get(idx, "")) * count
                for idx, count in sst_ref_counts.items()
            )
            if deferred_sst_chars + eager_sst_chars[0] > MAX_OUTPUT_CHARS:
                raise UnsafeArchiveError(
                    "Shared strings expansion exceeds safe limit."
                )

            _preflight_output_size(collected, sst_map, deferred_sst_chars)

            total_output_chars = 0
            emitted_sections = 0

            for sdata in collected:
                if emitted_sections > 0:
                    yield "\n---\n"
                emitted_sections += 1

                safe_name = sanitize_inline(sdata.name)
                blank_stop_notice = (
                    f"*Stopped after {ROW_COUNT_SCAN_LIMIT:,} consecutive "
                    "blank rows; use --all to see later rows.*"
                )

                if sdata.is_chart_sheet:
                    yield f"## Sheet: {safe_name}\n\n*Chart sheet.*"
                    continue

                if not sdata.has_header and sdata.kept_row_count == 0:
                    if headers > 0 and sdata.last_phys_row > 0:
                        unit = "row" if sdata.last_phys_row == 1 else "rows"
                        msg = (
                            f"## Sheet: {safe_name}\n\n"
                            f"*Header row {headers} is beyond the last row "
                            f"of data ({sdata.last_phys_row:,} {unit}).*"
                        )
                        if sdata.stopped_on_blank_rows:
                            msg += f"\n{blank_stop_notice}"
                        yield msg
                    elif sdata.stopped_on_blank_rows:
                        yield f"## Sheet: {safe_name}\n\n{blank_stop_notice}"
                    else:
                        yield f"## Sheet: {safe_name}\n\n*Empty sheet.*"
                    continue

                min_col = sdata.min_col_kept if sdata.min_col_kept is not None else 0
                col_end = sdata.max_col_kept + 1
                col_count = col_end - min_col
                if col_count <= 0:
                    if sdata.max_col_seen >= col_cap:
                        msg = (
                            f"## Sheet: {safe_name}\n\n"
                            f"*All data lies beyond column {col_cap:,} "
                            f"(sheet spans {sdata.max_col_seen + 1:,} columns). "
                            f"Use --all to view.*"
                        )
                        if sdata.stopped_on_blank_rows:
                            msg += f"\n{blank_stop_notice}"
                        yield msg
                    elif sdata.stopped_on_blank_rows:
                        yield f"## Sheet: {safe_name}\n\n{blank_stop_notice}"
                    else:
                        yield f"## Sheet: {safe_name}\n\n*Empty sheet.*"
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
                yield f"## Sheet: {safe_name}\n\n{header_line}\n{sep_line}"

                max_render_rows = max(MAX_TOTAL_CELLS // max(col_count, 1), 1)
                if sdata.kept_row_count > max_render_rows:
                    sdata.cells_truncated = True
                rows_remaining = max_render_rows

                line_batch: list[str] = []
                for row_entry in sdata.data_rows:
                    if rows_remaining <= 0:
                        break
                    if isinstance(row_entry, _PackedBlock):
                        if line_batch:
                            yield "\n".join(line_batch)
                            line_batch.clear()
                        b_ncols, b_rows, b_text = row_entry
                        if b_rows > rows_remaining:
                            b_text = "\n".join(b_text.split("\n")[:rows_remaining])
                            b_rows = rows_remaining
                        if b_ncols < col_end:
                            extra = "  |" * (col_end - b_ncols)
                            b_text = b_text.replace("\n", extra + "\n") + extra
                        total_output_chars += len(b_text) + 1
                        if total_output_chars > MAX_OUTPUT_CHARS:
                            raise UnsafeArchiveError(
                                "Spreadsheet output exceeds safe size limit."
                            )
                        yield b_text
                        rows_remaining -= b_rows
                        continue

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
                    line_batch.append(row_line)
                    rows_remaining -= 1
                    if len(line_batch) >= 256:
                        yield "\n".join(line_batch)
                        line_batch.clear()

                if line_batch:
                    yield "\n".join(line_batch)
                    line_batch.clear()

                # Release row buffers before moving to the next sheet.
                sdata.data_rows.clear()

                notices: list[str] = []
                if sdata.total_rows > sdata.kept_row_count:
                    if sdata.row_count_capped:
                        notices.append(
                            f"*Showing {sdata.kept_row_count} of "
                            f"{sdata.total_rows:,}+ rows.*"
                        )
                    else:
                        notices.append(
                            f"*Showing {sdata.kept_row_count} of "
                            f"{sdata.total_rows:,} rows.*"
                        )
                if sdata.stopped_on_blank_rows:
                    notices.append(blank_stop_notice)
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
                    yield "\n" + "\n".join(notices)
    except SystemExit:
        raise
    except Exception as exc:
        fail_ooxml_error(path, exc)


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
    return "\n".join(
        iter_markdown_chunks(
            path,
            head=head,
            sheet=sheet,
            headers=headers,
            show_all=show_all,
        )
    )
