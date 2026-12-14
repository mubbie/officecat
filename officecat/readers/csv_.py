"""CSV/TSV to markdown reader with binary detection and streaming support."""

from __future__ import annotations

import csv
from collections.abc import Iterator
from pathlib import Path
from typing import TextIO

from officecat.readers._errors import report_open_error, safe_stderr
from officecat.readers._sanitize import col_letter, escape_cell, sanitize_inline

DEFAULT_ROW_CAP = 500
DEFAULT_COL_CAP = 256
MAX_COL_CAP = 16_384
ROW_COUNT_SCAN_LIMIT = 10_000
_STREAM_LOOKAHEAD = 500
_PROBE_BYTES = 8192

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

# Byte values undefined in Windows-1252.
_CP1252_UNDEFINED = frozenset((0x81, 0x8D, 0x8F, 0x90, 0x9D))


class _BinaryFileError(Exception):
    """Raised when a file with a CSV/TSV extension contains binary data."""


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
    bad_ctrl = sum(
        1 for b in sample if (b < 32 and b not in (9, 10, 13, 27)) or b == 127
    )

    # Check if sample is valid UTF-8 (allowing a truncated multi-byte char at EOF).
    utf8_ok = False
    for trim in range(4):
        end = n - trim
        if end <= 0:
            break
        try:
            sample[:end].decode("utf-8")
            utf8_ok = True
            break
        except UnicodeDecodeError:
            continue

    if utf8_ok:
        if (bad_ctrl / n) > 0.05:
            raise _BinaryFileError("Excessive control bytes")
        return ["utf-8-sig", "cp1252"]

    # Non-UTF-8 fallback (e.g. cp1252): be strict about binary junk.
    if (bad_ctrl / n) > 0.02:
        raise _BinaryFileError("Binary control bytes detected")
    undef_count = sum(1 for b in sample if b in _CP1252_UNDEFINED)
    if undef_count > 0 and (undef_count / n) > 0.01:
        raise _BinaryFileError("Binary non-text bytes detected")

    return ["cp1252"]


def _detect_delimiter(f: TextIO, is_tsv: bool) -> str:
    if is_tsv:
        return "\t"
    sample = f.read(4096)
    f.seek(0)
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
        padded = cells + [""] * (col_count - len(cells))
        return "| " + " | ".join(padded) + " |"
    return "| " + " | ".join(cells[:col_count]) + " |"


def _iter_table_lines(
    f: TextIO,
    *,
    is_tsv: bool,
    head: int | None,
    headers: int,
    show_all: bool,
) -> Iterator[str]:
    delimiter = _detect_delimiter(f, is_tsv)
    reader = csv.reader(f, delimiter=delimiter)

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
    buffered_rows: list[list[str]] = []
    total_rows = 0
    row_count_capped = False
    max_cols_seen = 0
    buffer_limit = _STREAM_LOOKAHEAD if streaming_all else row_cap

    for i, raw_row in enumerate(reader, start=1):
        row_len = len(raw_row)
        if headers > 0:
            if i < headers:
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
                # Emit buffered header + rows, then stream this and remaining rows.
                col_count = max(
                    len(header_row),
                    max((len(r) for r in buffered_rows), default=0),
                )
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

                # Yield current row and stream the rest in O(1) memory.
                if row_len > max_cols_seen:
                    max_cols_seen = row_len
                yield _format_row(
                    [escape_cell(c) for c in raw_row[:col_cap]], col_count
                )
                for rem_row in reader:
                    if len(rem_row) > max_cols_seen:
                        max_cols_seen = len(rem_row)
                    yield _format_row(
                        [escape_cell(c) for c in rem_row[:col_cap]], col_count
                    )
                if max_cols_seen > col_cap:
                    yield ""
                    yield (
                        f"*Columns beyond {col_cap:,} omitted "
                        f"(file has {max_cols_seen:,} columns).*"
                    )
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
        has_fallback = idx < len(encodings) - 1
        errors_mode = "strict" if has_fallback else "replace"
        emitted_any = False
        try:
            with path.open(
                encoding=encoding, newline="", errors=errors_mode
            ) as stream:
                for line in _iter_table_lines(
                    stream,
                    is_tsv=is_tsv,
                    head=head,
                    headers=headers,
                    show_all=show_all,
                ):
                    emitted_any = True
                    yield line
                return
        except UnicodeDecodeError:
            if has_fallback and not emitted_any:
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
