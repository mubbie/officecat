"""File type detection and validation."""

from __future__ import annotations

from enum import Enum
from pathlib import Path


class FileFormat(Enum):
    DOCX = "docx"
    PPTX = "pptx"
    XLSX = "xlsx"
    CSV = "csv"


EXTENSION_MAP: dict[str, FileFormat] = {
    ".docx": FileFormat.DOCX,
    ".pptx": FileFormat.PPTX,
    ".xlsx": FileFormat.XLSX,
    ".csv": FileFormat.CSV,
    ".tsv": FileFormat.CSV,
}

LEGACY_FORMATS: dict[str, str] = {
    ".doc": "docx",
    ".ppt": "pptx",
    ".xls": "xlsx",
}

SUPPORTED_EXTENSIONS = ", ".join(sorted(EXTENSION_MAP.keys()))


def detect_format(path: Path) -> FileFormat:
    """Detect file format from extension. Exits on error."""
    ext = path.suffix.lower()

    if ext in LEGACY_FORMATS:
        from officecat.readers._errors import safe_stderr
        from officecat.readers._sanitize import sanitize_inline

        target = LEGACY_FORMATS[ext]
        safe_name = sanitize_inline(path.name)
        safe_stderr(
            f"Error: Legacy binary format ({ext}) is not supported.\n"
            f"Convert to .{target} using LibreOffice: "
            f"libreoffice --headless --convert-to {target} {safe_name}\n"
            f"Or use specialized tools like antiword or catdoc."
        )
        raise SystemExit(2)

    fmt = EXTENSION_MAP.get(ext)
    if fmt is None:
        from officecat.readers._errors import safe_stderr
        from officecat.readers._sanitize import sanitize_inline

        safe_ext = sanitize_inline(ext)
        safe_stderr(
            f"Error: Unsupported file type '{safe_ext}'. "
            f"Supported: {SUPPORTED_EXTENSIONS}"
        )
        raise SystemExit(2)

    return fmt
