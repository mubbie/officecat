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
_DECODE_CHUNK_BYTES = 16_384
_MAX_LINE_CHARS = 32 * 1024 * 1024
_LINE_BREAK_RE = re.compile(r"\r\n|\n|\r")

_LEGACY_FALLBACK_ENCODINGS: tuple[str, ...] = (
    "cp932",
    "cp1250",
    "gb18030",
    "cp949",
)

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


def _decodes_strict(
    sample: bytes, encoding: str, *, allow_tail_trim: bool
) -> bool:
    """Return True if `sample` decodes cleanly in `encoding`."""
    max_trim = 4 if allow_tail_trim else 1
    n = len(sample)
    for trim in range(max_trim):
        end = n - trim
        if end <= 0:
            break
        try:
            sample[:end].decode(encoding, errors="strict")
            return True
        except UnicodeDecodeError:
            continue
    return False


def _detect_encodings(path: Path) -> list[str] | None:
    """Inspect initial bytes to reject binary files and choose encodings.

    Returns None for an empty (0-byte) file, or a list of candidate encodings.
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

    # Non-UTF-8 text (cp1252, Shift-JIS, cp1250, GBK, EUC-KR, ...):
    # reject genuine binary control noise, never undefined cp1252 high bytes.
    if (bad_ctrl / n) > 0.02:
        raise _BinaryFileError("Binary control bytes detected")

    if _decodes_strict(sample, "cp1252", allow_tail_trim=False):
        return ["cp1252"]

    for enc in _LEGACY_FALLBACK_ENCODINGS:
        if _decodes_strict(sample, enc, allow_tail_trim=allow_trim):
            return [enc, "cp1252"]

    return ["cp1252"]


class _FallbackLineReader:
    """Line-oriented reader with incremental fallback decoding for CSV streams.

    Reads raw bytes in chunks and splits lines with `newline=""` semantics
    (preserving `\\r\\n`, `\\n`, `\\r` for `csv.reader`). If `primary` hits a
    `UnicodeDecodeError` mid-stream, switches cleanly to `fallback` (with
    `errors="replace"`) once output has started or while all prior bytes were
    pure ASCII.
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
        self._primary_slice_enc = (
            "utf-8" if primary.lower() == "utf-8-sig" else primary
        )
        self._fallback = fallback
        self.allow_midstream_fallback = False
        self._reset_state()

    def _reset_state(self) -> None:
        mode = "strict" if self._fallback is not None else "replace"
        self._decoder = codecs.getincrementaldecoder(self._primary)(mode)
        self._using_fallback = False
        self._saw_non_ascii = False
        self._buf = ""
        self._eof = False

    def reset(self) -> None:
        self._raw.seek(0)
        self._reset_state()

    def _read_decoded_chunk(self) -> str:
        if self._eof:
            return ""
        chunk = self._raw.read(_DECODE_CHUNK_BYTES)
        eof = len(chunk) == 0
        if eof:
            self._eof = True
        if self._using_fallback or self._fallback is None:
            return self._decoder.decode(chunk, final=eof)
        try:
            text = self._decoder.decode(chunk, final=eof)
        except UnicodeDecodeError as exc:
            raw_bytes = exc.object
            prefix = raw_bytes[: exc.start].decode(
                self._primary_slice_enc, errors="strict"
            )
            has_non_ascii = self._saw_non_ascii or (
                bool(prefix) and not prefix.isascii()
            )
            if has_non_ascii and not self.allow_midstream_fallback:
                raise
            self._decoder = codecs.getincrementaldecoder(self._fallback)(
                "replace"
            )
            self._using_fallback = True
            suffix = self._decoder.decode(raw_bytes[exc.start :], final=eof)
            return prefix + suffix
        if text and not text.isascii():
            self._saw_non_ascii = True
        return text

    def read_sample(self, max_chars: int = 4096) -> str:
        parts: list[str] = []
        total = 0
        while total < max_chars and not self._eof:
            piece = self._read_decoded_chunk()
            if piece:
                parts.append(piece)
                total += len(piece)
        return "".join(parts)[:max_chars]

    def __iter__(self) -> _FallbackLineReader:
        return self

    def __next__(self) -> str:
        while True:
            match = _LINE_BREAK_RE.search(self._buf)
            if match is not None:
                end = match.end()
                # If a lone '\r' sits right at the end of the buffer and more
                # bytes remain, read ahead so '\r\n' is not split into two lines.
                if (
                    end == len(self._buf)
                    and match.group(0) == "\r"
                    and not self._eof
                ):
                    more = self._read_decoded_chunk()
                    if more:
                        self._buf += more
                        continue
                line = self._buf[:end]
                self._buf = self._buf[end:]
                return line

            if self._eof:
                if self._buf:
                    line = self._buf
                    self._buf = ""
                    return line
                raise StopIteration

            more = self._read_decoded_chunk()
            if more:
                self._buf += more
                if len(self._buf) > _MAX_LINE_CHARS:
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

    for idx, encoding in enumerate(encodings):
        fallback = encodings[idx + 1] if idx < len(encodings) - 1 else None
        emitted_any = False
        try:
            with path.open("rb") as raw:
                stream = _FallbackLineReader(
                    raw,
                    primary=encoding,
                    fallback=fallback,
                )
                for line in _iter_table_lines(
                    stream,
                    is_tsv=is_tsv,
                    head=head,
                    headers=headers,
                    show_all=show_all,
                ):
                    if not emitted_any:
                        emitted_any = True
                        stream.allow_midstream_fallback = True
                    yield line
                return
        except UnicodeDecodeError:
            if fallback is not None and not emitted_any:
                continue
            safe_stderr(
                f"Error: '{name}' contains invalid {encoding} encoding."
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
