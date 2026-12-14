"""Plain text renderer — raw markdown with safe encoding and streaming."""

from __future__ import annotations

import os
import sys
from collections.abc import Iterator

_STREAM_BATCH_SIZE = 128


def _prepare_stdout() -> None:
    """Enable UTF-8 output on Windows unless the user pinned PYTHONIOENCODING."""
    if (
        sys.platform == "win32"
        and "PYTHONIOENCODING" not in os.environ
        and hasattr(sys.stdout, "reconfigure")
    ):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _write_safe(text: str) -> None:
    try:
        sys.stdout.write(text)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        safe = text.encode(enc, errors="replace").decode(enc, errors="replace")
        sys.stdout.write(safe)


def render(markdown_text: str, head: int | None = None) -> None:
    """Print raw markdown text to stdout."""
    _prepare_stdout()
    text = markdown_text
    if head is not None:
        text = "\n".join(text.splitlines()[:head])
    if not text:
        return
    if not text.endswith("\n"):
        text += "\n"
    _write_safe(text)


def render_stream(lines: Iterator[str], head: int | None = None) -> bool:
    """Stream markdown lines directly to stdout in bounded memory.

    Returns True if any non-empty content was emitted, False if empty.
    """
    _prepare_stdout()
    emitted = 0
    saw_non_empty = False
    batch: list[str] = []

    for line in lines:
        if head is not None and emitted >= head:
            break
        if line.strip():
            saw_non_empty = True
        batch.append(line)
        emitted += 1
        if len(batch) >= _STREAM_BATCH_SIZE:
            _write_safe("\n".join(batch) + "\n")
            batch.clear()

    if batch:
        _write_safe("\n".join(batch) + "\n")

    return saw_non_empty


def render_chunks(chunks: Iterator[str]) -> bool:
    """Stream pre-joined markdown chunks directly to stdout.

    Each chunk is written followed by a newline, avoiding a full-document
    string copy for large spreadsheets. Returns True if any non-empty content
    was emitted, False if empty.
    """
    _prepare_stdout()
    saw_non_empty = False
    for chunk in chunks:
        if not saw_non_empty and chunk.strip():
            saw_non_empty = True
        _write_safe(chunk + "\n")
    return saw_non_empty
