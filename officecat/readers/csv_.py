"""CSV/TSV to markdown reader with binary detection and streaming support."""

from __future__ import annotations

import codecs
import csv
import re
from collections.abc import Iterator
from pathlib import Path
from typing import BinaryIO

from officecat.readers._errors import report_open_error, safe_stderr
from officecat.readers._sanitize import col_letter, escape_cell, sanitize_inline

DEFAULT_ROW_CAP = 500
DEFAULT_COL_CAP = 256
MAX_COL_CAP = 16_384
ROW_COUNT_SCAN_LIMIT = 10_000
_STREAM_LOOKAHEAD = 500
_PROBE_BYTES = 8192
_DECODE_CHUNK_BYTES = 65_536
_MAX_LINE_CHARS = 32 * 1024 * 1024
_LINE_BREAK_RE = re.compile(r"\r\n|\n|\r")
_BYTE_LINE_BREAK_RE = re.compile(rb"\r\n|\n|\r")

_CP1250_DISTINCT_CHARS = frozenset("šśťžźłąęŠŚŤŽŹŁĄĘ")
_CP1250_STRONG_CHARS = frozenset("šśťžźłąŠŚŤŽŹŁĄ")
_CP1250_CONTEXT_CHARS = frozenset("ŁĄłą")

_BINARY_MAGICS: tuple[bytes, ...] = (
    b"PK\x03\x04",
    b"PK\x05\x06",
    b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1",
    b"%PDF-",
    b"\x89PNG\r\n\x1a\n",
    b"\xff\xd8\xff",
    b"GIF87a",
    b"GIF89a",
    b"\x7fELF",
    b"\xfe\xed\xfa\xce",
    b"\xce\xfa\xed\xfe",
    b"\xfe\xed\xfa\xcf",
    b"\xcf\xfa\xed\xfe",
    b"\xca\xfe\xba\xbe",
    b"\x1f\x8b\x08",
    b"BZh",
    b"\xfd7zXZ\x00",
    b"SQLite format 3\x00",
    b"\x00asm",
)

class _BinaryFileError(Exception):
    """Raised when a file with a CSV/TSV extension contains binary data."""


def _decode_strict_prefix(
    sample: bytes, encoding: str, *, allow_tail_trim: bool
) -> str | None:
    """Return decoded string if `sample` decodes cleanly in `encoding`, else None."""
    max_trim = 4 if allow_tail_trim else 1
    n = len(sample)
    for trim in range(max_trim):
        end = n - trim
        if end <= 0:
            break
        try:
            return sample[:end].decode(encoding, errors="strict")
        except UnicodeDecodeError:
            continue
    return None


def _decodes_strict(
    sample: bytes, encoding: str, *, allow_tail_trim: bool
) -> bool:
    """Return True if `sample` decodes cleanly in `encoding`."""
    return (
        _decode_strict_prefix(sample, encoding, allow_tail_trim=allow_tail_trim)
        is not None
    )


def _is_mostly_utf8(sample: bytes, *, allow_tail_trim: bool) -> bool:
    """Return True if high bytes in `sample` overwhelmingly form valid UTF-8."""
    data = sample
    if allow_tail_trim and len(data) >= 4:
        # Ignore an incomplete UTF-8 sequence split at the probe boundary.
        trim = 0
        while trim < 3 and len(data) - trim > 0 and (data[-1 - trim] & 0xC0) == 0x80:
            trim += 1
        if len(data) - trim > 0 and data[-1 - trim] >= 0xC0:
            trim += 1
        if 0 < trim <= 3:
            data = data[:-trim]

    decoded = data.decode("utf-8", errors="surrogateescape")
    valid_seqs = 0
    valid_bytes = 0
    invalid_hi = 0
    for ch in decoded:
        cp = ord(ch)
        if cp < 0x80:
            continue
        if 0xDC80 <= cp <= 0xDCFF:
            invalid_hi += 1
        else:
            valid_seqs += 1
            if cp < 0x800:
                valid_bytes += 2
            elif cp < 0x10000:
                valid_bytes += 3
            else:
                valid_bytes += 4
    total_hi = valid_bytes + invalid_hi
    if valid_seqs < 2 or total_hi == 0:
        return False
    return (valid_bytes / total_hi) >= 0.80


def _is_cjk_codepoint(cp: int) -> bool:
    return (
        0x3000 <= cp <= 0x30FF
        or 0x3130 <= cp <= 0x318F
        or 0x3400 <= cp <= 0x4DBF
        or 0x4E00 <= cp <= 0x9FFF
        or 0xAC00 <= cp <= 0xD7AF
        or 0xF900 <= cp <= 0xFAFF
        or 0xFF00 <= cp <= 0xFFEF
    )


def _detect_cjk_encoding(sample: bytes, *, allow_tail_trim: bool) -> str | None:
    """Pick a CJK codec only when high bytes overwhelmingly form valid pairs."""
    hi_total = sum(1 for b in sample if b >= 0x80)
    if hi_total < 6:
        return None

    # 1. Shift-JIS (cp932): primary leads 0x81-0x9F (kana, punct, JIS level-1
    # kanji) distinguish real Japanese from Western Latin-1 (0xC0-0xFF).
    sjis = _decode_strict_prefix(sample, "cp932", allow_tail_trim=allow_tail_trim)
    if sjis is not None:
        mb_pairs = 0
        primary_leads = 0
        kana_count = 0
        hi_in_cjk = 0
        for ch in sjis:
            cp = ord(ch)
            if cp < 0x80:
                continue
            enc_b = ch.encode("cp932")
            if len(enc_b) == 2 and _is_cjk_codepoint(cp):
                mb_pairs += 1
                hi_in_cjk += 1 + (1 if enc_b[1] >= 0x80 else 0)
                if 0x81 <= enc_b[0] <= 0x9F:
                    primary_leads += 1
                if 0x3040 <= cp <= 0x30FF:
                    kana_count += 1
        if (
            mb_pairs >= 4
            and (hi_in_cjk / hi_total) >= 0.90
            and (kana_count >= 2 or (primary_leads / mb_pairs) >= 0.70)
        ):
            return "cp932"

    # 2. EUC-KR / CP949: standard KS X 1001 Hangul uses high+high pairs
    # (0xB0-0xC8 + 0xA1-0xFE), separating Korean from Western and Chinese.
    kr = _decode_strict_prefix(sample, "cp949", allow_tail_trim=allow_tail_trim)
    if kr is not None:
        hi_hi_pairs = 0
        hangul_pairs = 0
        hi_in_hi_hi = 0
        for ch in kr:
            cp = ord(ch)
            if cp < 0x80:
                continue
            enc_b = ch.encode("cp949")
            if len(enc_b) == 2 and enc_b[0] >= 0xA1 and enc_b[1] >= 0xA1:
                if _is_cjk_codepoint(cp):
                    hi_hi_pairs += 1
                    hi_in_hi_hi += 2
                    if 0xAC00 <= cp <= 0xD7AF and 0xB0 <= enc_b[0] <= 0xC8:
                        hangul_pairs += 1
        if (
            hi_hi_pairs >= 4
            and (hi_in_hi_hi / hi_total) >= 0.90
            and (hangul_pairs / hi_hi_pairs) >= 0.70
        ):
            return "cp949"

    # 3. GBK / GB18030: standard GB2312/GBK uses high+high pairs
    # (0xA1-0xF7 + 0xA1-0xFE), preventing Western accented + ASCII pairs from
    # being misread as CJK.
    gb = _decode_strict_prefix(sample, "gb18030", allow_tail_trim=allow_tail_trim)
    if gb is not None:
        hi_hi_pairs = 0
        hi_in_hi_hi = 0
        for ch in gb:
            cp = ord(ch)
            if cp < 0x80:
                continue
            enc_b = ch.encode("gb18030")
            if (
                len(enc_b) == 2
                and 0xA1 <= enc_b[0] <= 0xF7
                and enc_b[1] >= 0xA1
                and _is_cjk_codepoint(cp)
            ):
                hi_hi_pairs += 1
                hi_in_hi_hi += 2
        if hi_hi_pairs >= 4 and (hi_in_hi_hi / hi_total) >= 0.90:
            return "gb18030"

    return None


def _is_likely_cp1250(sample: bytes) -> bool:
    """Return True only when sample decodes cleanly as cp1250 and distinctive
    Central European letters (š ś ť ž ź ł ą ę) are frequent.
    """
    text = _decode_strict_prefix(sample, "cp1250", allow_tail_trim=False)
    if text is None:
        return False
    hi_total = sum(1 for b in sample if b >= 0x80)
    if hi_total < 4:
        return False

    distinct_count = 0
    strong_count = 0
    n = len(text)
    for idx, ch in enumerate(text):
        if ch not in _CP1250_DISTINCT_CHARS:
            continue
        # Exclude French 'œu' (0x9C/0x8C + u/U) from counting as Polish 'ś'/'Ś'.
        if ch in ("ś", "Ś") and idx + 1 < n and text[idx + 1] in ("u", "U"):
            continue
        # Currency/superscript bytes in cp1252 (£ ¥ ³ ¹) only count as cp1250
        # letters (Ł Ą ł ą) when embedded in alphabetic text, not before digits.
        if ch in _CP1250_CONTEXT_CHARS:
            prev_alpha = idx > 0 and text[idx - 1].isalpha()
            next_alpha = idx + 1 < n and text[idx + 1].isalpha()
            next_digit = idx + 1 < n and text[idx + 1].isdigit()
            if next_digit or not (prev_alpha or next_alpha):
                continue
        distinct_count += 1
        if ch in _CP1250_STRONG_CHARS:
            strong_count += 1

    return (
        distinct_count >= 3
        and strong_count >= 2
        and (distinct_count / hi_total) >= 0.25
    )


def _detect_encodings(path: Path) -> list[str] | None:
    """Inspect initial bytes to reject binary files and choose encodings.

    Returns None for an empty (0-byte) file, or [primary] / [primary, fallback].
    Raises _BinaryFileError if the file appears to be binary.
    """
    with path.open("rb") as f:
        sample = f.read(_PROBE_BYTES)

    if not sample:
        return None

    for magic in _BINARY_MAGICS:
        if sample.startswith(magic):
            raise _BinaryFileError("Binary file signature detected")

    if sample.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return ["utf-32"]
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return ["utf-16"]
    if sample.startswith(b"\xef\xbb\xbf"):
        # UTF-8 BOM: still reject NUL bytes and high control ratios.
        body = sample[3:]
        if not body:
            return None
        if b"\x00" in body:
            raise _BinaryFileError("NUL bytes detected")
        bad_ctrl = sum(
            1 for b in body if (b < 32 and b not in (9, 10, 13, 27)) or b == 127
        )
        if (bad_ctrl / len(body)) > 0.05:
            raise _BinaryFileError("Excessive control bytes")
        return ["utf-8-sig", "cp1252"]

    if b"\x00" in sample:
        raise _BinaryFileError("NUL bytes detected")

    n = len(sample)
    allow_trim = n == _PROBE_BYTES
    bad_ctrl = sum(
        1 for b in sample if (b < 32 and b not in (9, 10, 13, 27)) or b == 127
    )

    if _decodes_strict(sample, "utf-8", allow_tail_trim=allow_trim):
        if (bad_ctrl / n) > 0.05:
            raise _BinaryFileError("Excessive control bytes")
        return ["utf-8-sig", "cp1252"]

    # Non-UTF-8 text (mixed UTF-8/cp1252, cp1252, Shift-JIS, GBK, EUC-KR,
    # cp1250): reject genuine binary control noise.
    if (bad_ctrl / n) > 0.02:
        raise _BinaryFileError("Binary control bytes detected")

    # Mostly-UTF-8 file with stray cp1252 bytes: decode per-line as UTF-8 with
    # cp1252 fallback for offending lines only.
    if _is_mostly_utf8(sample, allow_tail_trim=allow_trim):
        return ["utf-8-sig", "cp1252"]

    cjk = _detect_cjk_encoding(sample, allow_tail_trim=allow_trim)
    if cjk is not None:
        return [cjk, "cp1252"]

    if _is_likely_cp1250(sample):
        return ["cp1250", "cp1252"]

    # Default to cp1252 (with errors="replace" on rare undefined bytes).
    return ["cp1252"]


class _FallbackLineReader:
    """Line-oriented reader with per-line fallback decoding for CSV streams.

    For ASCII-compatible encodings (UTF-8, cp1252, cp932, gb18030, cp949,
    cp1250), splits lines on raw bytes with `newline=""` semantics (preserving
    `\\r\\n`, `\\n`, `\\r` for `csv.reader`) and decodes each line independently
    with `primary`, falling back to `fallback` (with `errors="replace"`) for
    that line only. Leading UTF-8 BOMs are stripped before decoding so they
    never leak onto the fallback path. For UTF-16/UTF-32 (BOM-detected), uses
    incremental text decoding.
    """

    def __init__(
        self,
        raw: BinaryIO,
        *,
        primary: str,
        fallback: str | None,
    ) -> None:
        self._raw = raw
        self._primary = primary
        self._primary_lower = primary.lower()
        self._primary_enc = (
            "utf-8" if self._primary_lower == "utf-8-sig" else primary
        )
        self._strip_utf8_bom = self._primary_lower in ("utf-8-sig", "utf-8")
        self._is_wide_utf = self._primary_lower in ("utf-16", "utf-32")
        self._fallback = fallback
        self._reset_state()

    def _reset_state(self) -> None:
        self._eof = False
        self._at_start = True
        if self._is_wide_utf:
            self._decoder: codecs.IncrementalDecoder | None = (
                codecs.getincrementaldecoder(self._primary)("replace")
            )
            self._text_buf = ""
            self._text_pos = 0
            self._byte_buf = b""
            self._byte_pos = 0
        else:
            self._decoder = None
            self._text_buf = ""
            self._text_pos = 0
            self._byte_buf = b""
            self._byte_pos = 0

    def reset(self) -> None:
        self._raw.seek(0)
        self._reset_state()

    def _read_raw_chunk(self) -> bytes:
        if self._eof:
            return b""
        chunk = self._raw.read(_DECODE_CHUNK_BYTES)
        if not chunk:
            self._eof = True
            return b""
        if self._at_start:
            self._at_start = False
            if self._strip_utf8_bom and chunk.startswith(b"\xef\xbb\xbf"):
                chunk = chunk[3:]
        return chunk

    def _decode_raw_line(self, raw_line: bytes) -> str:
        try:
            return raw_line.decode(self._primary_enc, errors="strict")
        except UnicodeDecodeError:
            if self._fallback is not None:
                return raw_line.decode(self._fallback, errors="replace")
            return raw_line.decode(self._primary_enc, errors="replace")

    def _read_wide_chunk(self) -> str:
        if self._eof or self._decoder is None:
            return ""
        chunk = self._raw.read(_DECODE_CHUNK_BYTES)
        eof = len(chunk) == 0
        if eof:
            self._eof = True
        return self._decoder.decode(chunk, final=eof)

    def read_sample(self, max_chars: int = 4096) -> str:
        if self._is_wide_utf:
            parts: list[str] = []
            total = 0
            while total < max_chars and not self._eof:
                piece = self._read_wide_chunk()
                if piece:
                    parts.append(piece)
                    total += len(piece)
            return "".join(parts)[:max_chars]

        raw = self._raw.read(max_chars * 2)
        if self._strip_utf8_bom and raw.startswith(b"\xef\xbb\xbf"):
            raw = raw[3:]
        out: list[str] = []
        total = 0
        pos = 0
        n = len(raw)
        while pos < n and total < max_chars:
            match = _BYTE_LINE_BREAK_RE.search(raw, pos)
            if match is None:
                tail = raw[pos:]
                decoded_tail = _decode_strict_prefix(
                    tail, self._primary_enc, allow_tail_trim=True
                )
                if decoded_tail is None:
                    enc = self._fallback or self._primary_enc
                    decoded_tail = tail.decode(enc, errors="replace")
                out.append(decoded_tail)
                break
            end = match.end()
            line = self._decode_raw_line(raw[pos:end])
            out.append(line)
            total += len(line)
            pos = end
        return "".join(out)[:max_chars]

    def __iter__(self) -> _FallbackLineReader:
        return self

    def __next__(self) -> str:
        if self._is_wide_utf:
            while True:
                match = _LINE_BREAK_RE.search(self._text_buf, self._text_pos)
                if match is not None:
                    end = match.end()
                    if (
                        end == len(self._text_buf)
                        and match.group(0) == "\r"
                        and not self._eof
                    ):
                        self._text_buf = self._text_buf[self._text_pos :]
                        self._text_pos = 0
                        more = self._read_wide_chunk()
                        if more:
                            self._text_buf += more
                            continue
                        end = len(self._text_buf)
                    line = self._text_buf[self._text_pos : end]
                    self._text_pos = end
                    return line
                if self._eof:
                    if self._text_pos < len(self._text_buf):
                        line = self._text_buf[self._text_pos :]
                        self._text_buf = ""
                        self._text_pos = 0
                        return line
                    raise StopIteration
                if self._text_pos > 0:
                    self._text_buf = self._text_buf[self._text_pos :]
                    self._text_pos = 0
                more = self._read_wide_chunk()
                if more:
                    self._text_buf += more
                    if len(self._text_buf) > _MAX_LINE_CHARS:
                        raise csv.Error("line exceeds maximum supported length")

        while True:
            bmatch = _BYTE_LINE_BREAK_RE.search(self._byte_buf, self._byte_pos)
            if bmatch is not None:
                end = bmatch.end()
                if (
                    end == len(self._byte_buf)
                    and bmatch.group(0) == b"\r"
                    and not self._eof
                ):
                    self._byte_buf = self._byte_buf[self._byte_pos :]
                    self._byte_pos = 0
                    bmore = self._read_raw_chunk()
                    if bmore:
                        self._byte_buf += bmore
                        continue
                    end = len(self._byte_buf)
                raw_line = self._byte_buf[self._byte_pos : end]
                self._byte_pos = end
                return self._decode_raw_line(raw_line)

            if self._eof:
                if self._byte_pos < len(self._byte_buf):
                    raw_line = self._byte_buf[self._byte_pos :]
                    self._byte_buf = b""
                    self._byte_pos = 0
                    return self._decode_raw_line(raw_line)
                raise StopIteration

            if self._byte_pos > 0:
                self._byte_buf = self._byte_buf[self._byte_pos :]
                self._byte_pos = 0
            bmore = self._read_raw_chunk()
            if bmore:
                self._byte_buf += bmore
                if len(self._byte_buf) > _MAX_LINE_CHARS:
                    raise csv.Error("line exceeds maximum supported length")


def _detect_delimiter(reader_stream: _FallbackLineReader, is_tsv: bool) -> str:
    if is_tsv:
        return "\t"
    sample = reader_stream.read_sample(4096)
    reader_stream.reset()
    first_line = sample.splitlines()[0] if sample else ""
    # Only sniff if comma-split yields a single column
    if len(first_line.split(",")) <= 1:
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            return dialect.delimiter
        except csv.Error:
            return ","
    return ","


def _format_row(cells: list[str], col_count: int) -> str:
    if len(cells) < col_count:
        cells = cells + [""] * (col_count - len(cells))
    return "| " + " | ".join(cells) + " |"


def _iter_table_lines(
    stream: _FallbackLineReader,
    *,
    is_tsv: bool,
    head: int | None,
    headers: int,
    show_all: bool,
) -> Iterator[str]:
    delimiter = _detect_delimiter(stream, is_tsv)
    reader = csv.reader(stream, delimiter=delimiter)

    col_cap = MAX_COL_CAP if show_all else DEFAULT_COL_CAP
    streaming_all = show_all and head is None
    if head is not None:
        # Header + separator = 2 lines, so head data rows is always >= head lines.
        row_cap: int | None = head
        stop_at_cap = True
    elif show_all:
        row_cap = None
        stop_at_cap = False
    else:
        row_cap = DEFAULT_ROW_CAP
        stop_at_cap = False

    header_row: list[str] = []
    has_header = False
    preamble_rows = 0
    buffered_rows: list[list[str]] = []
    total_rows = 0
    row_count_capped = False
    max_cols_seen = 0
    buffer_limit = _STREAM_LOOKAHEAD if streaming_all else row_cap

    for i, raw_row in enumerate(reader, start=1):
        row_len = len(raw_row)
        if headers > 0:
            if i < headers:
                preamble_rows += 1
                continue
            if i == headers:
                if row_len > max_cols_seen:
                    max_cols_seen = row_len
                header_row = [escape_cell(c) for c in raw_row[:col_cap]]
                has_header = True
                continue

        total_rows += 1
        if buffer_limit is not None and len(buffered_rows) >= buffer_limit:
            if streaming_all:
                if row_len > max_cols_seen:
                    max_cols_seen = row_len
                cur_kept = [escape_cell(c) for c in raw_row[:col_cap]]
                col_count = max(
                    len(header_row),
                    max((len(r) for r in buffered_rows), default=0),
                    len(cur_kept),
                )
                if col_count == 0:
                    continue
                if not has_header:
                    padded_headers = [col_letter(c) for c in range(col_count)]
                else:
                    padded_headers = header_row + [
                        col_letter(c) for c in range(len(header_row), col_count)
                    ]
                yield "| " + " | ".join(padded_headers) + " |"
                yield "| " + " | ".join(["---"] * col_count) + " |"
                for row in buffered_rows:
                    yield _format_row(row, col_count)
                buffered_rows.clear()

                # Yield current row and stream the rest in O(1) memory without
                # silently dropping columns on wider later rows.
                max_streamed_cols = max(col_count, len(cur_kept))
                yield _format_row(cur_kept, col_count)
                for rem_row in reader:
                    rem_len = len(rem_row)
                    if rem_len > max_cols_seen:
                        max_cols_seen = rem_len
                    rem_kept = [escape_cell(c) for c in rem_row[:col_cap]]
                    if len(rem_kept) > max_streamed_cols:
                        max_streamed_cols = len(rem_kept)
                    yield _format_row(rem_kept, col_count)

                stream_notices: list[str] = []
                if max_streamed_cols > col_count:
                    stream_notices.append(
                        f"*Note: rows after row {_STREAM_LOOKAHEAD} had up to "
                        f"{max_streamed_cols:,} columns "
                        f"(header had {col_count:,}).*"
                    )
                if max_cols_seen > col_cap:
                    stream_notices.append(
                        f"*Columns beyond {col_cap:,} omitted "
                        f"(file has {max_cols_seen:,} columns).*"
                    )
                if stream_notices:
                    yield ""
                    yield from stream_notices
                return

            if stop_at_cap:
                row_count_capped = True
                break
            if total_rows >= ROW_COUNT_SCAN_LIMIT:
                row_count_capped = True
                break
            continue

        if row_len > max_cols_seen:
            max_cols_seen = row_len
        buffered_rows.append([escape_cell(c) for c in raw_row[:col_cap]])

        if stop_at_cap and row_cap is not None and len(buffered_rows) >= row_cap:
            break

    if not has_header and not buffered_rows:
        if headers > 0 and preamble_rows > 0:
            unit = "row" if preamble_rows == 1 else "rows"
            yield (
                f"*Header row {headers} is beyond the last row of data "
                f"({preamble_rows:,} {unit}).*"
            )
        return

    col_count = max(
        len(header_row),
        max((len(r) for r in buffered_rows), default=0),
    )
    if col_count == 0:
        return

    if not has_header:
        padded_headers = [col_letter(c) for c in range(col_count)]
    else:
        padded_headers = header_row + [
            col_letter(c) for c in range(len(header_row), col_count)
        ]

    yield "| " + " | ".join(padded_headers) + " |"
    yield "| " + " | ".join(["---"] * col_count) + " |"

    for row in buffered_rows:
        yield _format_row(row, col_count)

    notices: list[str] = []
    if total_rows > len(buffered_rows):
        if row_count_capped:
            notices.append(
                f"*Showing {len(buffered_rows)} of {total_rows:,}+ rows.*"
            )
        else:
            notices.append(
                f"*Showing {len(buffered_rows)} of {total_rows:,} rows.*"
            )
    if max_cols_seen > col_cap:
        notices.append(
            f"*Columns beyond {col_cap:,} omitted "
            f"(file has {max_cols_seen:,} columns).*"
        )
    if notices:
        yield ""
        yield from notices


def iter_markdown_lines(
    path: Path,
    *,
    head: int | None = None,
    headers: int = 1,
    show_all: bool = False,
    **_kwargs,
) -> Iterator[str]:
    """Stream markdown lines from a CSV/TSV file with bounded memory."""
    name = sanitize_inline(path.name)
    ext = path.suffix.lower()

    try:
        encodings = _detect_encodings(path)
    except _BinaryFileError:
        safe_stderr(
            f"Error: '{name}' appears to be a binary file, "
            f"not a valid {ext} text file."
        )
        raise SystemExit(3)
    except OSError:
        report_open_error(path)
        raise SystemExit(3)

    if encodings is None:
        return

    is_tsv = ext == ".tsv"

    primary = encodings[0]
    fallback = encodings[1] if len(encodings) > 1 else None
    try:
        with path.open("rb") as raw:
            stream = _FallbackLineReader(
                raw,
                primary=primary,
                fallback=fallback,
            )
            yield from _iter_table_lines(
                stream,
                is_tsv=is_tsv,
                head=head,
                headers=headers,
                show_all=show_all,
            )
    except UnicodeDecodeError:
        safe_stderr(
            f"Error: '{name}' contains invalid {primary} encoding."
        )
        raise SystemExit(3)
    except csv.Error as e:
        safe_stderr(
            f"Error: '{name}' could not be parsed as CSV: "
            f"{sanitize_inline(str(e))}"
        )
        raise SystemExit(3)
    except OSError:
        report_open_error(path)
        raise SystemExit(3)


def to_markdown(
    path: Path,
    *,
    head: int | None = None,
    headers: int = 1,
    show_all: bool = False,
    **_kwargs,
) -> str:
    """Convert a CSV/TSV file to a markdown table string."""
    return "\n".join(
        iter_markdown_lines(
            path,
            head=head,
            headers=headers,
            show_all=show_all,
        )
    )
