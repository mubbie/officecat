"""Shared error reporting for readers."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import NoReturn

from officecat.readers._sanitize import sanitize_inline

_OOXML_EXTS = {".docx", ".xlsx", ".pptx"}


def safe_stderr(msg: str) -> None:
    """Write a message to stderr safely even on non-UTF-8 consoles."""
    try:
        print(msg, file=sys.stderr)
    except UnicodeEncodeError:
        enc = getattr(sys.stderr, "encoding", None) or "ascii"
        safe = msg.encode(enc, errors="replace").decode(enc, errors="replace")
        print(safe, file=sys.stderr)


def _is_cloud_only(path: Path) -> bool:
    """Check if a file is a OneDrive cloud-only placeholder (Windows)."""
    if sys.platform != "win32":
        return False
    try:
        import ctypes

        attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))
        if attrs == -1:
            return False
        # FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS or RECALL_ON_OPEN
        return bool(attrs & (0x00400000 | 0x00040000))
    except Exception:
        return False


def report_open_error(path: Path) -> None:
    """Print a helpful error depending on why the file can't be opened."""
    name = sanitize_inline(path.name)
    ext = path.suffix.lower()

    # Check cloud-only first
    if _is_cloud_only(path):
        safe_stderr(
            f"Error: '{name}' is a cloud-only file on OneDrive "
            f"and has not been downloaded yet.\n"
            f"Right-click the file and choose "
            f"'Always keep on this device', then try again."
        )
        return

    # Try reading raw bytes to distinguish locked vs corrupt
    try:
        with open(path, "rb") as f:
            f.read(4)
    except PermissionError:
        safe_stderr(
            f"Error: '{name}' is locked by another process.\n"
            f"Close the file in any other application "
            f"(e.g. Word, Excel) and try again."
        )
        return
    except OSError as e:
        safe_stderr(f"Error: '{name}' could not be read: {sanitize_inline(str(e))}")
        return

    if ext in _OOXML_EXTS:
        import zipfile

        # File is readable; check if it's a valid ZIP
        try:
            with zipfile.ZipFile(str(path)) as zf:
                zf.namelist()
        except zipfile.BadZipFile:
            on_onedrive = "onedrive" in str(path).lower()
            if on_onedrive:
                safe_stderr(
                    f"Error: '{name}' could not be opened.\n"
                    f"This file is on OneDrive and may not be fully "
                    f"synced. Try opening it in its application first."
                )
            else:
                safe_stderr(
                    f"Error: '{name}' appears to be corrupt "
                    f"or is not a valid {ext} file."
                )
            return
        except Exception:
            pass

    # Fallback
    safe_stderr(f"Error: '{name}' appears to be corrupt or invalid.")


def fail_ooxml_error(path: Path, exc: Exception) -> NoReturn:
    """Handle OOXML open/parse errors uniformly and exit with code 3."""
    from officecat.readers._ooxml import (
        EncryptedFileError,
        InvalidArchiveError,
        UnsafeArchiveError,
        WrongFormatError,
    )

    name = sanitize_inline(path.name)
    ext = path.suffix.lower()

    if isinstance(exc, EncryptedFileError):
        safe_stderr(
            f"Error: '{name}' is password-protected. "
            f"officecat cannot open encrypted files."
        )
        raise SystemExit(3)

    if isinstance(exc, WrongFormatError):
        if exc.is_legacy:
            safe_stderr(
                f"Error: '{name}' is a legacy binary {exc.detected_ext} file, "
                f"not a valid {ext} file."
            )
        else:
            safe_stderr(
                f"Error: '{name}' appears to be a {exc.detected_ext} file, "
                f"not a {ext} file."
            )
        raise SystemExit(3)

    if isinstance(exc, UnsafeArchiveError):
        safe_stderr(
            f"Error: '{name}' was rejected for safety: {sanitize_inline(str(exc))}"
        )
        raise SystemExit(3)

    if isinstance(exc, InvalidArchiveError):
        report_open_error(path)
        raise SystemExit(3)

    report_open_error(path)
    raise SystemExit(3)
