"""Tests for CSV/TSV, XLSX, DOCX, and PPTX readers."""

from __future__ import annotations

import zipfile
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
import xlsxwriter
from docx import Document
from pptx import Presentation

from officecat.readers import convert
from officecat.readers.xlsx import _format_cell

FIXTURES = Path(__file__).parent / "fixtures"


def test_csv_fixture_and_options() -> None:
    md = convert(FIXTURES / "sample.csv")
    assert "| Name | Age | City | Role | Salary |" in md
    assert "| Alice | 30 | New York | Engineer | 120000 |" in md

    no_hdr = convert(FIXTURES / "sample.csv", headers=0)
    assert "| A | B | C | D | E |" in no_hdr
    assert "| Name | Age | City | Role | Salary |" in no_hdr


def test_tsv_fixture() -> None:
    md = convert(FIXTURES / "sample.tsv")
    assert "| Name | Age | City | Role | Salary |" in md
    assert "| Charlie | 35 | Chicago | Manager | 140000 |" in md


def test_csv_semicolon_single_column_multiline_and_ragged(tmp_path: Path) -> None:
    semi = tmp_path / "semi.csv"
    semi.write_text("Name;Note\nAlice;a|b\nBob;line1\n", encoding="utf-8")
    md_semi = convert(semi)
    assert "| Name | Note |" in md_semi
    assert "| Alice | a\\|b |" in md_semi

    single = tmp_path / "single.csv"
    single.write_text("Full Name\nAlice Smith\nBob Jones\n", encoding="utf-8")
    md_single = convert(single)
    assert "| Full Name |" in md_single
    assert "| Alice Smith |" in md_single

    multiline = tmp_path / "multiline.csv"
    multiline.write_text('Col1,Col2\n"line1\nline2","a|b"\n', encoding="utf-8")
    md_multi = convert(multiline)
    assert "| line1 line2 | a\\|b |" in md_multi

    ragged = tmp_path / "ragged.csv"
    ragged.write_text("H1\nA,B,C\n", encoding="utf-8")
    md_ragged = convert(ragged)
    assert "| H1 | B | C |" in md_ragged
    assert "| A | B | C |" in md_ragged


def test_csv_cp1252_fallback(tmp_path: Path) -> None:
    p = tmp_path / "latin.csv"
    p.write_bytes("Name,Price\nCaf\xe9,\u20ac10\n".encode("cp1252"))
    md = convert(p)
    assert "Café" in md
    assert "€10" in md


def test_xlsx_fixture_and_sheet_selection() -> None:
    md_all = convert(FIXTURES / "sample.xlsx")
    assert "## Sheet: Sales" in md_all
    assert "## Sheet: Inventory" in md_all
    assert "## Sheet: Timeline" in md_all

    md_by_idx = convert(FIXTURES / "sample.xlsx", sheet="2")
    assert "## Sheet: Inventory" in md_by_idx
    assert "## Sheet: Sales" not in md_by_idx

    md_by_name = convert(FIXTURES / "sample.xlsx", sheet="Timeline")
    assert "## Sheet: Timeline" in md_by_name
    assert "2025-01-15" in md_by_name


def test_xlsx_numeric_sheet_name_multiline_and_ragged(tmp_path: Path) -> None:
    p = tmp_path / "numeric_sheet.xlsx"
    wb = xlsxwriter.Workbook(str(p))
    ws = wb.add_worksheet("2025")
    ws.write_row(0, 0, ["Col1"])
    ws.write_row(1, 0, ["line1\nline2", "extra|val"])
    wb.close()

    md = convert(p, sheet="2025")
    assert "## Sheet: 2025" in md
    assert "| Col1 |" in md
    assert "| line1 line2 | extra\\|val |" in md


def test_xlsx_format_cell_special_floats() -> None:
    assert _format_cell(None) == ""
    assert _format_cell(42.0) == "42"
    assert _format_cell(3.14) == "3.14"
    assert _format_cell(float("nan")) == "nan"
    assert _format_cell(float("inf")) == "inf"
    assert _format_cell(float("-inf")) == "-inf"


def test_xlsx_invalid_sheet_exits_1(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        convert(FIXTURES / "sample.xlsx", sheet="99")
    assert exc.value.code == 1
    assert "out of range" in capsys.readouterr().err

    with pytest.raises(SystemExit) as exc:
        convert(FIXTURES / "sample.xlsx", sheet="Missing")
    assert exc.value.code == 1
    assert "not found" in capsys.readouterr().err


def test_docx_fixture_and_multiline_table(tmp_path: Path) -> None:
    md = convert(FIXTURES / "sample.docx")
    assert "# Quarterly Report" in md
    assert "## Revenue" in md
    assert "| Category | Amount | Change |" in md

    assert convert(FIXTURES / "empty.docx") == ""

    p = tmp_path / "multiline_table.docx"
    doc = Document()
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Header A"
    tbl.cell(0, 1).text = "Header B"
    tbl.cell(1, 0).text = "first\nsecond"
    tbl.cell(1, 1).text = "x|y"
    doc.save(str(p))

    md_tbl = convert(p)
    assert "| first second | x\\|y |" in md_tbl


def test_pptx_fixture_slide_selection_and_notes_edge_cases(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md = convert(FIXTURES / "sample.pptx")
    assert "## Slide 1: Q4 Strategy Review" in md
    assert "> **Notes:** Emphasize the churn improvement" in md

    md_slide2 = convert(FIXTURES / "sample.pptx", slide=2)
    assert "## Slide 2: Key Metrics" in md_slide2
    assert "## Slide 1:" not in md_slide2

    assert convert(FIXTURES / "empty.pptx") == ""

    with pytest.raises(SystemExit) as exc:
        convert(FIXTURES / "sample.pptx", slide=99)
    assert exc.value.code == 1
    assert "Slide 99 not found" in capsys.readouterr().err

    # Multiline speaker notes
    p = tmp_path / "notes.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Demo"
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = "Line one\nLine two"
    prs.save(str(p))

    md_notes = convert(p)
    assert "> **Notes:** Line one\n> Line two" in md_notes

    # Notes slide where notes_text_frame is None should not crash
    fake_slide = MagicMock()
    fake_slide._element.get.return_value = None
    fake_slide.shapes.title = None
    fake_slide.shapes.__iter__.return_value = iter([])
    fake_slide.has_notes_slide = True
    fake_slide.notes_slide.notes_text_frame = None
    fake_prs = MagicMock()
    fake_prs.slides = [fake_slide]

    with patch("pptx.Presentation", return_value=fake_prs):
        md_none_tf = convert(p)
    assert "## Slide 1" in md_none_tf


@pytest.mark.parametrize("ext", [".xlsx", ".docx", ".pptx"])
def test_corrupt_and_invalid_ooxml_zip_exit_3(
    tmp_path: Path, ext: str, capsys: pytest.CaptureFixture[str]
) -> None:
    # Non-zip corrupt bytes
    corrupt = tmp_path / f"corrupt{ext}"
    corrupt.write_bytes(b"not a zip archive")
    with pytest.raises(SystemExit) as exc:
        convert(corrupt)
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    # Valid ZIP but missing OOXML structure
    bad_ooxml = tmp_path / f"bad_ooxml{ext}"
    with zipfile.ZipFile(bad_ooxml, "w") as zf:
        zf.writestr("hello.txt", "not ooxml")
    with pytest.raises(SystemExit) as exc:
        convert(bad_ooxml)
    assert exc.value.code == 3
    assert "corrupt or invalid" in capsys.readouterr().err.lower()
