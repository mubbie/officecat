"""Terminal-safe text sanitization and shared markdown helpers."""

from __future__ import annotations

import re

# Linear-time regex matching terminal escape sequences and unsafe control chars:
# - 7-bit OSC: ESC ] ... (BEL | ST | 8-bit ST) (or unterminated to end of string)
# - 7-bit DCS/SOS/PM/APC: ESC [PX^_] ... (ST | 8-bit ST)
# - 8-bit OSC/DCS/SOS/PM/APC: 0x90/0x98/0x9d/0x9e/0x9f ... (BEL | ST | 8-bit ST)
# - 7-bit and 8-bit CSI: (ESC [ | 0x9b) <params> <intermediates> <final>
# - 2-byte / nF ESC sequences: ESC <intermediates> <final>
# - Stray ESC, C0 controls (except \t \n \r), DEL, C1 controls,
#   and Unicode bidi override/embedding/isolate spoofing controls.
_UNSAFE_TEXT_RE = re.compile(
    r"\x1b\][^\x07\x1b\x9c\r\n]*(?:\x07|\x1b\\|\x9c)?"
    r"|\x1b[PX^_][^\x1b\x9c\r\n]*(?:\x1b\\|\x9c)?"
    r"|[\x90\x98\x9d\x9e\x9f][^\x07\x1b\x9c\r\n]*(?:\x07|\x1b\\|\x9c)?"
    r"|(?:\x1b\[|\x9b)[0-?]*[ -/]*[@-~]"
    r"|\x1b[ -/]*[@-~]"
    r"|[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]"
)

# OOXML spreadsheet XML escapes control chars as _xHHHH_ (e.g. _x001B_ -> ESC).
_OOXML_ESCAPE_RE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def decode_ooxml_escapes(text: str) -> str:
    """Decode OOXML _xHHHH_ character escapes before sanitizing."""
    if "_x" not in text:
        return text
    decoded = _OOXML_ESCAPE_RE.sub(lambda m: chr(int(m.group(1), 16)), text)
    # Re-join UTF-16 surrogate pairs (e.g. _xD83D__xDE00_ -> 😀) and replace
    # any lone surrogates with U+FFFD so output is always valid UTF-8.
    if any(0xD800 <= ord(ch) <= 0xDFFF for ch in decoded):
        decoded = decoded.encode("utf-16-le", "surrogatepass").decode(
            "utf-16-le", "replace"
        )
    return decoded


def strip_ansi_and_controls(text: str, *, allow_newlines: bool = True) -> str:
    """Strip ANSI/VT escape sequences and unsafe control characters."""
    if not text:
        return text

    # Fast path for normal printable ASCII (very common in spreadsheet/CSV cells).
    if text.isascii() and text.isprintable():
        return text

    cleaned = _UNSAFE_TEXT_RE.sub("", text)
    if allow_newlines:
        if "\r" in cleaned:
            cleaned = cleaned.replace("\r\n", "\n").replace("\r", "\n")
    else:
        if "\r" in cleaned or "\n" in cleaned or "\t" in cleaned:
            cleaned = (
                cleaned.replace("\r\n", " ")
                .replace("\n", " ")
                .replace("\r", " ")
                .replace("\t", " ")
            )
    return cleaned


def sanitize_prose(text: str) -> str:
    """Sanitize multi-line prose for safe terminal markdown output."""
    return strip_ansi_and_controls(text, allow_newlines=True)


def sanitize_inline(text: str) -> str:
    """Sanitize single-line text (headings, titles, sheet names, filenames)."""
    return strip_ansi_and_controls(text, allow_newlines=False)


def escape_cell(text: str) -> str:
    """Sanitize and escape text for a markdown pipe table cell."""
    cleaned = strip_ansi_and_controls(text, allow_newlines=False)
    if "|" in cleaned:
        cleaned = cleaned.replace("|", "\\|")
    return cleaned


def col_letter(index: int) -> str:
    """Convert 0-based index to Excel-style column letter (A, B, ... Z, AA, ...)."""
    result = ""
    i = index
    while True:
        result = chr(65 + i % 26) + result
        i = i // 26 - 1
        if i < 0:
            break
    return result
