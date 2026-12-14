"""Tests for format detection."""

from __future__ import annotations

from pathlib import Path

import pytest

from officecat.detect import FileFormat, detect_format


@pytest.mark.parametrize(
    ("filename", "expected"),
    [
        ("report.docx", FileFormat.DOCX),
        ("REPORT.DOCX", FileFormat.DOCX),
        ("deck.pptx", FileFormat.PPTX),
        ("budget.xlsx", FileFormat.XLSX),
        ("data.csv", FileFormat.CSV),
        ("data.tsv", FileFormat.CSV),
    ],
)
def test_detect_supported_formats(filename: str, expected: FileFormat) -> None:
    assert detect_format(Path(filename)) == expected


@pytest.mark.parametrize(
    ("filename", "hint"),
    [
        ("old.doc", ".docx"),
        ("old.ppt", ".pptx"),
        ("old.xls", ".xlsx"),
    ],
)
def test_detect_legacy_formats_exits_with_hint(
    filename: str, hint: str, capsys: pytest.CaptureFixture[str]
) -> None:
    with pytest.raises(SystemExit) as exc:
        detect_format(Path(filename))
    assert exc.value.code == 2
    err = capsys.readouterr().err
    assert "Legacy binary format" in err
    assert hint in err


def test_detect_unsupported_extension_exits_2(
    capsys: pytest.CaptureFixture[str],
) -> None:
    with pytest.raises(SystemExit) as exc:
        detect_format(Path("notes.pdf"))
    assert exc.value.code == 2
    assert "Unsupported file type '.pdf'" in capsys.readouterr().err
