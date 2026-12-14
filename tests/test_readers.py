"""Tests for CSV/TSV, XLSX, DOCX, and PPTX readers."""

from __future__ import annotations

import datetime
import zipfile
from pathlib import Path

import pytest
import xlsxwriter
from docx import Document
from pptx import Presentation

from officecat.readers import convert
from officecat.readers.csv_ import iter_markdown_lines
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


def test_csv_streaming_wide_late_row_preserves_columns(tmp_path: Path) -> None:
    p = tmp_path / "ragged_late.csv"
    lines = ["a,b"] + [f"{i},x" for i in range(600)]
    lines.append("600,y,EXTRA1,EXTRA2,EXTRA3")
    lines.append("601,z")
    p.write_text("\n".join(lines) + "\n", encoding="utf-8")

    streamed = "\n".join(iter_markdown_lines(p, show_all=True))
    assert "| 600 | y | EXTRA1 | EXTRA2 | EXTRA3 |" in streamed
    assert "| 601 | z |" in streamed
    assert "up to 5 columns (header had 2)" in streamed
    assert convert(p, show_all=True) == streamed


def test_csv_streaming_late_cp1252_byte_falls_back_cleanly(tmp_path: Path) -> None:
    p = tmp_path / "late_cp1252.csv"
    # Exceed both the 8 KiB probe window and the 500-row streaming lookahead
    # before introducing cp1252 bytes.
    chunks = [b"name,city\n"]
    for i in range(2000):
        chunks.append(f"row{i},{'plainascii' * 8}\n".encode("ascii"))
    chunks.append("Jos\xe9,M\xfcnchen \u20ac\n".encode("cp1252"))
    p.write_bytes(b"".join(chunks))

    streamed = "\n".join(iter_markdown_lines(p, show_all=True))
    assert "| row1999 |" in streamed
    assert "| José | München € |" in streamed

    full_md = convert(p, show_all=True)
    assert "| José | München € |" in full_md


def test_csv_legacy_encodings_not_rejected_as_binary(tmp_path: Path) -> None:
    # Shift-JIS (cp932) contains bytes undefined in cp1252 (e.g. 0x81, 0x8F)
    sjis = tmp_path / "ja_sjis.csv"
    sjis.write_bytes(
        "氏名,住所,金額\r\n山田太郎,東京都千代田区,1200\r\n".encode("cp932")
    )
    md_sjis = convert(sjis)
    assert "| 氏名 | 住所 | 金額 |" in md_sjis
    assert "| 山田太郎 | 東京都千代田区 | 1200 |" in md_sjis

    # Central European Windows-1250 uses 0x8D / 0x9D (undefined in cp1252)
    cp1250 = tmp_path / "cs_cp1250.csv"
    cp1250.write_bytes(
        "jméno,město,poznámka\r\nŠťastný,Ústí nad Labem,ťuk Ťukov\r\n".encode(
            "cp1250"
        )
    )
    md_1250 = convert(cp1250)
    assert "| jméno | město | poznámka |" in md_1250
    assert "| Šťastný | Ústí nad Labem | ťuk Ťukov |" in md_1250

    # Kana-only Shift-JIS (no bytes undefined in cp1252)
    kana = tmp_path / "ja_kana.csv"
    kana.write_bytes("こんにちは,ありがとう\r\nさようなら,おはよう\r\n".encode("cp932"))
    md_kana = convert(kana)
    assert "| こんにちは | ありがとう |" in md_kana
    assert "| さようなら | おはよう |" in md_kana

    # Simplified Chinese GBK / GB18030
    gbk = tmp_path / "zh_gbk.csv"
    gbk.write_bytes(
        "姓名,城市,金额\r\n张伟,北京,1000\r\n王芳,上海,2500\r\n".encode("gb18030")
    )
    md_gbk = convert(gbk)
    assert "| 姓名 | 城市 | 金额 |" in md_gbk
    assert "| 张伟 | 北京 | 1000 |" in md_gbk

    # Korean EUC-KR / CP949
    euckr = tmp_path / "ko_euckr.csv"
    euckr.write_bytes(
        "이름,도시,금액\r\n김민준,서울,1000\r\n이서연,부산,2500\r\n".encode("cp949")
    )
    md_kr = convert(euckr)
    assert "| 이름 | 도시 | 금액 |" in md_kr
    assert "| 김민준 | 서울 | 1000 |" in md_kr

    # Polish cp1250 with frequent distinctive letters (ł, ś, ź, ę)
    pl1250 = tmp_path / "pl_cp1250.csv"
    pl1250.write_bytes(
        (
            "Imię,Miasto,Kwota\r\n"
            "Łukasz Wiśniewski,Łódź,1000\r\n"
            "Małgorzata Żółć,Gdańsk,300\r\n"
        ).encode("cp1250")
    )
    md_pl = convert(pl1250)
    assert "| Imię | Miasto | Kwota |" in md_pl
    assert "| Łukasz Wiśniewski | Łódź | 1000 |" in md_pl


def test_csv_western_cp1252_stray_bytes_and_per_line_utf8_fallback(
    tmp_path: Path,
) -> None:
    # 1. Western European cp1252 / latin-1 + short ambiguous samples stay cp1252
    western_samples = [
        (
            "fr.csv",
            "Name;City;Amount;Note\r\nFrançois Dupré;Besançon;€50;“Premium”\r\n",
        ),
        (
            "de.csv",
            "Name;City;Amount;Note\r\nJürgen Größ;München;£20;Straße – ok\r\n",
        ),
        (
            "es.csv",
            "Name,City,Amount,Note\r\nJosé Núñez,Málaga,€10,Señor Niño\r\n",
        ),
        (
            "pt.csv",
            "Name,City,Amount,Note\r\nJoão Gonçalves,São Paulo,€15,Conceição\r\n",
        ),
        (
            "no.csv",
            "Name,City,Amount,Note\r\nSøren Kjærgaard,Århus,¥30,Øystein Ægir\r\n",
        ),
        ("oe.csv", "Word,Gloss\r\nCœur,être\r\nœuvre,fenêtre\r\nsœur,bœuf\r\n"),
        ("s0.csv", "Müller,Köln\n"),
        ("s1.csv", "Café,Crème\n"),
        ("s2.csv", "Señor,Niño\n"),
        ("s3.csv", "Ærø,Øl\n"),
        ("s4.csv", "naïve,façade\n"),
        ("s5.csv", "Straße,Größe\n"),
        ("s6.csv", "élève,école\n"),
        ("s7.csv", "Ü,Ö,Ä\n"),
        ("s8.csv", "Größe;Gewicht\r\n1;2\r\n"),
        ("s9.csv", "Éric,Noël\n"),
    ]
    for fname, text in western_samples:
        p = tmp_path / fname
        p.write_bytes(text.encode("cp1252"))
        md = convert(p)
        first_cell = text.splitlines()[0].split(";" if ";" in text else ",")[0]
        assert first_cell in md, f"misdecoded {fname}: {md!r}"

    # 2. Stray undefined cp1252 bytes (0x81, 0x8D, 0x9D) stay on cp1252 with
    # replacement rather than switching to cp1250 mojibake.
    for stray_hex, raw in (
        (
            "9d",
            b"Name,City,Note\r\nFran\xe7ois,Besan\xe7on,Cr\xe8me br\xfbl\xe9e\r\n"
            b"Quote\x9d,x,y\r\n",
        ),
        (
            "81",
            b"Name,City,Note\r\nFran\xe7ois,Besan\xe7on,Cr\xe8me br\xfbl\xe9e\r\n"
            b"Stray\x81,x,y\r\n",
        ),
        (
            "8d",
            b"Gr\xf6\xdfe,L\xe4nge\r\n\xfcber,\xc4rger\r\nWei\xdf\x8d,x\r\n",
        ),
    ):
        p = tmp_path / f"stray_{stray_hex}.csv"
        p.write_bytes(raw)
        md = convert(p)
        if stray_hex == "8d":
            assert "| Größe | Länge |" in md
            assert "| über | Ärger |" in md
            assert "| Weiß\ufffd | x |" in md
        else:
            assert "| François | Besançon | Crème brûlée |" in md
            assert "Crčme" not in md

    # 3. Mostly-UTF-8 CSV with an early cp1252 line decodes UTF-8 lines cleanly
    # and falls back to cp1252 only for the offending line.
    mixed = tmp_path / "mixed_early.csv"
    rows_utf8 = ["Name,Comment"] + [
        f"Row {i},\u201cGreat\u201d service \u2013 thanks" for i in range(20)
    ]
    raw_mixed = (
        ("\r\n".join(rows_utf8[:10]) + "\r\n").encode("utf-8")
        + b"Jos\xe9,caf\xe9\r\n"
        + ("\r\n".join(rows_utf8[10:]) + "\r\n").encode("utf-8")
    )
    mixed.write_bytes(raw_mixed)
    md_mixed = convert(mixed)
    assert "| Row 0 | \u201cGreat\u201d service \u2013 thanks |" in md_mixed
    assert "| José | café |" in md_mixed
    assert "| Row 19 | \u201cGreat\u201d service \u2013 thanks |" in md_mixed
    assert "â€" not in md_mixed

    # 4. Default view and --all agree on a mostly-UTF-8 CSV with a late cp1252
    # byte, and UTF-8 BOM is stripped even when line 1 or a later line falls back.
    late = tmp_path / "late_mixed.csv"
    pre_lines = ["name,city"] + [f"r{i},Köln" for i in range(600)]
    pre = ("\r\n".join(pre_lines) + "\r\n").encode("utf-8")
    post = (
        b"late,Z\xfcrich\r\n"
        + ("\r\n".join(f"s{i},München" for i in range(20)) + "\r\n").encode("utf-8")
    )
    late.write_bytes(b"\xef\xbb\xbf" + pre + post)
    md_def = convert(late)
    md_all = convert(late, show_all=True)
    def_rows = [ln for ln in md_def.splitlines() if ln.startswith("| ")]
    all_rows = [ln for ln in md_all.splitlines() if ln.startswith("| ")]
    assert def_rows == all_rows[: len(def_rows)]
    assert def_rows[0] == "| name | city |"
    assert "| late | Zürich |" in md_all
    assert "| s19 | München |" in md_all

    # UTF-8 BOM followed directly by cp1252 on line 1 must still strip the BOM.
    bom_fb = tmp_path / "bom_line1_cp1252.csv"
    bom_fb.write_bytes(b"\xef\xbb\xbfCaf\xe9,Price\r\n1,\x805\r\n")
    md_bom = convert(bom_fb)
    assert md_bom.splitlines()[0] == "| Café | Price |"
    assert "ï»¿" not in md_bom
    assert "| 1 | €5 |" in md_bom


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

    # Notes slide where notes placeholder has no <p:txBody> should not crash
    no_txbody = tmp_path / "notes_no_txbody.pptx"
    with zipfile.ZipFile(p, "r") as zin, zipfile.ZipFile(no_txbody, "w") as zout:
        for item in zin.infolist():
            is_notes = item.filename.startswith(
                "ppt/notesSlides/notesSlide"
            ) and item.filename.endswith(".xml")
            if is_notes:
                zout.writestr(
                    item.filename,
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<p:notes xmlns:p="'
                    'http://schemas.openxmlformats.org/presentationml/2006/main">'
                    '<p:cSld><p:spTree><p:sp><p:nvSpPr>'
                    '<p:cNvPr id="2" name="Notes"/>'
                    '<p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>'
                    "<p:spPr/></p:sp></p:spTree></p:cSld></p:notes>",
                )
            else:
                zout.writestr(item, zin.read(item.filename))
    md_none_tf = convert(no_txbody)
    assert "## Slide 1: Demo" in md_none_tf
    assert "> **Notes:**" not in md_none_tf


def test_pptx_video_audio_and_media_labels(tmp_path: Path) -> None:
    slide_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        ' xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
        "<p:cSld><p:spTree>"
        "<p:pic><p:nvPicPr>"
        '<p:cNvPr id="2" name="demo.mp4"/>'
        "<p:cNvPicPr/><p:nvPr><a:videoFile r:link=\"rId2\"/></p:nvPr>"
        "</p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"
        "<p:pic><p:nvPicPr>"
        '<p:cNvPr id="3" name="clip.mp3"/>'
        "<p:cNvPicPr/><p:nvPr><a:audioFile r:link=\"rId3\"/></p:nvPr>"
        "</p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"
        "<p:pic><p:nvPicPr>"
        '<p:cNvPr id="4" name="generic.bin"/>'
        "<p:cNvPicPr/><p:nvPr><p:extLst><p:ext uri=\"{0}\">"
        '<p14:media r:embed="rId4"/></p:ext></p:extLst></p:nvPr>'
        "</p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"
        "<p:pic><p:nvPicPr>"
        '<p:cNvPr id="5" name="photo.png"/>'
        "<p:cNvPicPr/><p:nvPr/>"
        "</p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"
        "</p:spTree></p:cSld></p:sld>"
    ).encode("utf-8")

    p = tmp_path / "media.pptx"
    with zipfile.ZipFile(FIXTURES / "sample.pptx", "r") as zin, zipfile.ZipFile(
        p, "w"
    ) as zout:
        for item in zin.infolist():
            if item.filename == "ppt/slides/slide1.xml":
                zout.writestr(item.filename, slide_xml)
            else:
                zout.writestr(item, zin.read(item.filename))

    md = convert(p, slide=1)
    assert "*[Video: demo.mp4]*" in md
    assert "*[Audio: clip.mp3]*" in md
    assert "*[Media: generic.bin]*" in md
    assert "*[Image: photo.png]*" in md


def test_csv_utf16_headers_skip_unclosed_quote_and_wide_cap(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    # UTF-16 LE with BOM (Excel Unicode Text export)
    u16 = tmp_path / "unicode_utf16.csv"
    u16.write_bytes("Name,City\nAlice,東京\n".encode("utf-16"))
    md_u16 = convert(u16)
    assert "| Name | City |" in md_u16
    assert "| Alice | 東京 |" in md_u16

    # --headers 3 skips rows 1 and 2 instead of placing them under row 3
    hdr3 = tmp_path / "hdr3.csv"
    hdr3.write_text("Banner,Meta\nSub,Info\nColA,ColB\n1,2\n3,4\n", encoding="utf-8")
    md_hdr3 = convert(hdr3, headers=3)
    assert md_hdr3.splitlines() == [
        "| ColA | ColB |",
        "| --- | --- |",
        "| 1 | 2 |",
        "| 3 | 4 |",
    ]

    # Streaming iterator matches to_markdown with show_all
    assert "\n".join(iter_markdown_lines(hdr3, headers=3, show_all=True)) == md_hdr3

    # Wide CSV capped at 256 columns by default
    wide = tmp_path / "wide.csv"
    wide.write_text(
        ",".join(f"C{i}" for i in range(300))
        + "\n"
        + ",".join(str(i) for i in range(300))
        + "\n",
        encoding="utf-8",
    )
    md_wide = convert(wide)
    assert "| C0 |" in md_wide
    assert "C255" in md_wide
    assert "C299" not in md_wide
    assert "Columns beyond 256 omitted (file has 300 columns)." in md_wide

    # Unclosed quote exceeding csv.field_size_limit fails cleanly with exit 3
    unclosed = tmp_path / "unclosed.csv"
    unclosed.write_text('a,b\n"unclosed,' + ("x" * 200_000) + "\n", encoding="utf-8")
    with pytest.raises(SystemExit) as exc:
        convert(unclosed)
    assert exc.value.code == 3
    assert "could not be parsed as CSV" in capsys.readouterr().err


def test_xlsx_types_dates_formulas_merged_sparse_and_phonetic(
    tmp_path: Path,
) -> None:
    p = tmp_path / "rich_types.xlsx"
    wb = xlsxwriter.Workbook(str(p))
    ws = wb.add_worksheet("Types")
    date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    dt_fmt = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
    time_fmt = wb.add_format({"num_format": "hh:mm:ss"})

    ws.write_row(0, 0, ["Kind", "Value", "Extra"])
    ws.write(1, 0, "Date")
    ws.write_datetime(1, 1, datetime.date(2026, 12, 14), date_fmt)
    ws.write(1, 2, "ok")
    ws.write(2, 0, "DateTime")
    ws.write_datetime(2, 1, datetime.datetime(2026, 12, 14, 9, 30, 0), dt_fmt)
    ws.write(3, 0, "Time")
    ws.write_datetime(3, 1, datetime.time(14, 45, 30), time_fmt)
    ws.write(4, 0, "BoolT")
    ws.write_boolean(4, 1, True)
    ws.write(5, 0, "BoolF")
    ws.write_boolean(5, 1, False)
    ws.write(6, 0, "Formula")
    ws.write_formula(6, 1, "=1+2", None, 3)
    ws.write(7, 0, "Error")
    ws.write_formula(7, 1, "=1/0", None, "#DIV/0!")
    ws.merge_range("A9:C9", "Merged Banner")
    wb.add_worksheet("Empty")
    wb.close()

    md = convert(p)
    assert "| Date | 2026-12-14 | ok |" in md
    assert "| DateTime | 2026-12-14T09:30:00 |  |" in md
    assert "| Time | 14:45:30 |  |" in md
    assert "| BoolT | True |  |" in md
    assert "| BoolF | False |  |" in md
    assert "| Formula | 3 |  |" in md
    assert "| Error | #DIV/0! |  |" in md
    assert "| Merged Banner |  |  |" in md
    assert "## Sheet: Empty\n\n*Empty sheet.*" in md

    # Sparse huge xlsx (A1 and XFD1048576) must not hang or OOM
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    sparse = tmp_path / "sparse.xlsx"
    with zipfile.ZipFile(sparse, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="Sparse" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{od_rel}/sharedStrings"'
            ' Target="sharedStrings.xml"/></Relationships>',
        )
        # Include phonetic <rPh> inside shared string to verify it is ignored
        zf.writestr(
            "xl/sharedStrings.xml",
            f'<sst xmlns="{xl_ns}">'
            '<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si>'
            "</sst>",
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}">'
            '<dimension ref="A1:XFD1048576"/>'
            "<sheetData>"
            '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
            '<row r="1048576"><c r="XFD1048576" t="inlineStr">'
            "<is><t>Far</t></is></c></row>"
            "</sheetData></worksheet>",
        )

    md_sparse = convert(sparse)
    assert "| 東京 |" in md_sparse
    assert "トウキョウ" not in md_sparse
    assert "Columns beyond 256 omitted (sheet spans 16,384 columns)." in md_sparse


def test_xlsx_physical_headers_blank_rows_and_beyond_data(tmp_path: Path) -> None:
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    p = tmp_path / "blankrows.xlsx"
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}"><sheetData>'
            '<row r="1"><c r="A1" t="inlineStr"><is><t>Title</t></is></c></row>'
            '<row r="3"><c r="A3" t="inlineStr"><is><t>h1</t></is></c>'
            '<c r="B3" t="inlineStr"><is><t>h2</t></is></c></row>'
            '<row r="4"><c r="A4"><v>1</v></c><c r="B4"><v>2</v></c></row>'
            '<row r="6"><c r="A6"><v>3</v></c><c r="B6"><v>4</v></c></row>'
            "</sheetData></worksheet>",
        )

    # Default --headers 1 keeps interior blank rows 2 and 5
    md1 = convert(p, headers=1)
    assert md1.splitlines() == [
        "## Sheet: S",
        "",
        "| Title | B |",
        "| --- | --- |",
        "|  |  |",
        "| h1 | h2 |",
        "| 1 | 2 |",
        "|  |  |",
        "| 3 | 4 |",
    ]

    # --headers 3 counts physical rows (skipping row 1 and blank row 2)
    md3 = convert(p, headers=3)
    assert md3.splitlines() == [
        "## Sheet: S",
        "",
        "| h1 | h2 |",
        "| --- | --- |",
        "| 1 | 2 |",
        "|  |  |",
        "| 3 | 4 |",
    ]

    # --headers 2 lands on blank row 2 -> synthetic A/B headers, rows 3..6 as data
    md2 = convert(p, headers=2)
    assert md2.splitlines() == [
        "## Sheet: S",
        "",
        "| A | B |",
        "| --- | --- |",
        "| h1 | h2 |",
        "| 1 | 2 |",
        "|  |  |",
        "| 3 | 4 |",
    ]

    # --headers beyond last row reports an informative notice instead of empty
    md20 = convert(p, headers=20)
    assert md20.splitlines() == [
        "## Sheet: S",
        "",
        "*Header row 20 is beyond the last row of data (6 rows).*",
    ]

    # CSV behaves identically when --headers N exceeds the row count
    csv_p = tmp_path / "short.csv"
    csv_p.write_text("a,b\n1,2\n", encoding="utf-8")
    assert (
        convert(csv_p, headers=10)
        == "*Header row 10 is beyond the last row of data (2 rows).*"
    )

    # --headers N landing on a blank row with data past row_cap (both short gap
    # truncated by --head and long gap collapsed to a gap marker) must never
    # misreport *Empty sheet.*
    gap_xlsx = tmp_path / "gap_headers.xlsx"
    with zipfile.ZipFile(gap_xlsx, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}"><sheetData>'
            '<row r="1"><c r="A1"><v>1</v></c></row>'
            '<row r="10"><c r="A10"><v>10</v></c><c r="B10"><v>20</v></c></row>'
            '<row r="1048576"><c r="A1048576"><v>99</v></c></row>'
            '<row r="99999999999999999999">'
            '<c r="A99999999999999999999"><v>777</v></c></row>'
            "</sheetData></worksheet>",
        )

    # Short blank gap filled up to head cap with blank header row 3
    md_short = convert(gap_xlsx, headers=3, head=4)
    assert "*Empty sheet.*" not in md_short
    assert "| A | B |" in md_short

    # Long blank gap collapsed to a marker row; out-of-range row > 1,048,576 ignored
    md_long = convert(gap_xlsx, headers=100, show_all=True)
    assert "*Empty sheet.*" not in md_long
    assert "| A |" in md_long
    assert "blank rows omitted" in md_long
    assert "| 99 |" in md_long
    assert "777" not in md_long

    # Full view under --all never materializes 1M blank rows
    md_all = convert(gap_xlsx, show_all=True)
    assert "*... (1,048,565 blank rows omitted) ...*" in md_all
    assert "| 99 |" in md_all
    assert "777" not in md_all
    assert len(md_all.splitlines()) < 30


def test_xlsx_dates_month_only_subday_ms_rounding_and_1900_leap_bug(
    tmp_path: Path,
) -> None:
    from officecat.readers.xlsx import _classify_format_code, _format_excel_serial

    # Month-only formats vs minutes adjacent to h/s and AM/PM
    assert _classify_format_code("mmm") == "date"
    assert _classify_format_code("mmmm") == "date"
    assert _classify_format_code("mm-yy") == "date"
    assert _classify_format_code("mm") == "date"
    assert _classify_format_code("h:mm") == "time"
    assert _classify_format_code("mm:ss") == "time"
    assert _classify_format_code("h:mm AM/PM") == "time"
    assert _classify_format_code("h AM/PM") == "time"
    assert _classify_format_code('0.00" m"') is None

    # Serial < 1 with date format prints time-of-day in 1900 workbooks,
    # while 1904 workbooks have 1904-01-01 as serial 0.
    assert _format_excel_serial(0.5, "date", date1904=False) == "12:00:00"
    assert _format_excel_serial(0.0, "date", date1904=False) == "00:00:00"
    assert _format_excel_serial(0.0, "date", date1904=True) == "1904-01-01"
    assert _format_excel_serial(0.5, "datetime", date1904=True) == "1904-01-01T12:00:00"
    assert _format_excel_serial(0.0, "time", date1904=True) == "00:00:00"
    assert _format_excel_serial(0.5, "time", date1904=True) == "12:00:00"

    # Whole-second rounding when format has no fractional seconds, exact
    # sub-second digit precision when the format requests .0 / .00 / .000,
    # and clean midnight carry across date/time boundaries.
    assert (
        _format_excel_serial(0.64604166, "time", date1904=False)
        == "15:30:18"
    )
    assert (
        _format_excel_serial(
            0.64604166, "time", date1904=False, fractional_digits=3
        )
        == "15:30:17.999"
    )
    assert (
        _format_excel_serial(
            44927.5000058, "time", date1904=False, fractional_digits=3
        )
        == "12:00:00.501"
    )
    assert (
        _format_excel_serial(
            44927.5000058, "time", date1904=False, fractional_digits=2
        )
        == "12:00:00.50"
    )
    assert (
        _format_excel_serial(
            44927.5000058, "time", date1904=False, fractional_digits=1
        )
        == "12:00:00.5"
    )
    assert (
        _format_excel_serial(
            0.5000058, "timedelta", date1904=False, fractional_digits=3
        )
        == "12:00:00.501"
    )
    assert (
        _format_excel_serial(0.999999999, "time", date1904=False)
        == "00:00:00"
    )
    assert (
        _format_excel_serial(
            0.999999999, "time", date1904=False, fractional_digits=3
        )
        == "00:00:00"
    )
    assert (
        _format_excel_serial(45306.999999999, "datetime", date1904=False)
        == "2024-01-16T00:00:00"
    )
    assert (
        _format_excel_serial(45306.999999999, "date", date1904=False)
        == "2024-01-16"
    )
    assert (
        _format_excel_serial(45306.123456789, "datetime", date1904=False)
        == "2024-01-15T02:57:47"
    )
    assert (
        _format_excel_serial(
            45306.123456789,
            "datetime",
            date1904=False,
            fractional_digits=3,
        )
        == "2024-01-15T02:57:46.667"
    )

    # Excel 1900 leap-year bug: serials 59, 60, 61 stay distinct
    assert _format_excel_serial(59, "date", date1904=False) == "1900-02-28"
    assert _format_excel_serial(60, "date", date1904=False) == "1900-02-29"
    assert (
        _format_excel_serial(60.5, "datetime", date1904=False)
        == "1900-02-29T12:00:00"
    )
    assert _format_excel_serial(61, "date", date1904=False) == "1900-03-01"

    # End-to-end check with month-only custom format and built-in override
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    p = tmp_path / "dates_edge.xlsx"
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="Dates" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{od_rel}/styles"'
            ' Target="styles.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/styles.xml",
            f'<styleSheet xmlns="{xl_ns}">'
            '<numFmts count="6">'
            '<numFmt numFmtId="166" formatCode="mmm"/>'
            '<numFmt numFmtId="27" formatCode="General"/>'
            '<numFmt numFmtId="167" formatCode="h:mm:ss\\ AM/PM"/>'
            '<numFmt numFmtId="168" formatCode="hh:mm:ss.000"/>'
            '<numFmt numFmtId="169" formatCode="hh:mm:ss.00"/>'
            '<numFmt numFmtId="170" formatCode="hh:mm:ss.0"/>'
            "</numFmts>"
            '<cellXfs count="9">'
            '<xf numFmtId="0"/>'
            '<xf numFmtId="166"/>'
            '<xf numFmtId="14"/>'
            '<xf numFmtId="27"/>'
            '<xf numFmtId="167"/>'
            '<xf numFmtId="168"/>'
            '<xf numFmtId="169"/>'
            '<xf numFmtId="170"/>'
            '<xf numFmtId="47"/>'
            "</cellXfs></styleSheet>",
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}"><sheetData>'
            '<row r="1">'
            '<c r="A1" t="inlineStr"><is><t>MonthOnly</t></is></c>'
            '<c r="B1" t="inlineStr"><is><t>SubDay</t></is></c>'
            '<c r="C1" t="inlineStr"><is><t>Leap60</t></is></c>'
            '<c r="D1" t="inlineStr"><is><t>Override</t></is></c>'
            '<c r="E1" t="inlineStr"><is><t>TimeSec</t></is></c>'
            '<c r="F1" t="inlineStr"><is><t>TimeMs</t></is></c>'
            '<c r="G1" t="inlineStr"><is><t>Carry</t></is></c>'
            '<c r="H1" t="inlineStr"><is><t>Time2</t></is></c>'
            '<c r="I1" t="inlineStr"><is><t>Time1</t></is></c>'
            '<c r="J1" t="inlineStr"><is><t>Builtin47</t></is></c>'
            "</row>"
            '<row r="2">'
            '<c r="A2" s="1"><v>45000</v></c>'
            '<c r="B2" s="2"><v>0.5</v></c>'
            '<c r="C2" s="2"><v>60</v></c>'
            '<c r="D2" s="3"><v>45000</v></c>'
            '<c r="E2" s="4"><v>0.64604166</v></c>'
            '<c r="F2" s="5"><v>44927.5000058</v></c>'
            '<c r="G2" s="4"><v>0.999999999</v></c>'
            '<c r="H2" s="6"><v>44927.5000058</v></c>'
            '<c r="I2" s="7"><v>44927.5000058</v></c>'
            '<c r="J2" s="8"><v>44927.5000058</v></c>'
            "</row></sheetData></worksheet>",
        )

    md = convert(p)
    assert (
        "| 2023-03-15 | 12:00:00 | 1900-02-29 | 45000 | 15:30:18 "
        "| 12:00:00.501 | 00:00:00 | 12:00:00.50 | 12:00:00.5 | 12:00:00.5 |" in md
    )


def test_xlsx_escaped_surrogate_pairs_and_lone_surrogates(tmp_path: Path) -> None:
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    p = tmp_path / "escapes.xlsx"
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{od_rel}/sharedStrings"'
            ' Target="sharedStrings.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/sharedStrings.xml",
            f'<sst xmlns="{xl_ns}" count="4" uniqueCount="4">'
            "<si><t>smile _xD83D__xDE00_ end</t></si>"
            "<si><t>lone _xD800_ x</t></si>"
            "<si><t>lit _x005F_x0041_ ok</t></si>"
            "<si><t>esc _x001B_[31mred</t></si>"
            "</sst>",
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}"><sheetData>'
            '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
            '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>'
            "</sheetData></worksheet>",
        )

    md = convert(p)
    md.encode("utf-8")  # must contain no raw surrogates
    assert "| smile 😀 end | lone \ufffd x |" in md
    assert "| lit _x0041_ ok | esc red |" in md


def test_docx_nested_table_and_head_truncation(tmp_path: Path) -> None:
    p = tmp_path / "nested.docx"
    doc = Document()
    outer = doc.add_table(rows=2, cols=2)
    outer.cell(0, 0).text = "H1"
    outer.cell(0, 1).text = "H2"
    outer.cell(1, 0).text = "Row1"
    inner = outer.cell(1, 1).add_table(rows=2, cols=2)
    inner.cell(0, 0).text = "InA"
    inner.cell(0, 1).text = "InB"
    inner.cell(1, 0).text = "In1"
    inner.cell(1, 1).text = "In2"
    doc.save(str(p))

    md = convert(p)
    assert "| Row1 | InA InB In1 In2 |" in md


def test_docx_textboxes_alternate_content_and_move_from(tmp_path: Path) -> None:
    xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document'
        ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
        ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
        ' xmlns:v="urn:schemas-microsoft-com:vml">'
        "<w:body>"
        # Paragraph with an anchored mc:AlternateContent text box (Choice + Fallback)
        "<w:p>"
        "<w:r><w:t>Before box.</w:t></w:r>"
        "<w:r><mc:AlternateContent>"
        '<mc:Choice Requires="wps">'
        "<w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:txbx>"
        "<w:txbxContent>"
        "<w:p><w:r><w:t>Box line 1</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Box line 2</w:t></w:r></w:p>"
        "</w:txbxContent>"
        "</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"
        "</mc:Choice>"
        "<mc:Fallback>"
        "<w:pict><v:shape><v:textbox><w:txbxContent>"
        "<w:p><w:r><w:t>Box line 1</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Box line 2</w:t></w:r></w:p>"
        "</w:txbxContent></v:textbox></v:shape></w:pict>"
        "</mc:Fallback>"
        "</mc:AlternateContent></w:r>"
        "<w:r><w:t> After box.</w:t></w:r>"
        "</w:p>"
        # Unknown Choice prefix should fall back to mc:Fallback once
        "<w:p><w:r><mc:AlternateContent>"
        '<mc:Choice Requires="futureExt">'
        "<w:r><w:t>Future only</w:t></w:r>"
        "</mc:Choice>"
        "<mc:Fallback>"
        "<w:r><w:t>Fallback text</w:t></w:r>"
        "</mc:Fallback>"
        "</mc:AlternateContent></w:r></w:p>"
        # Tracked move: w:moveFrom must be skipped while w:moveTo is kept
        "<w:p>"
        "<w:moveFrom><w:r><w:t>MOVED_TEXT</w:t></w:r></w:moveFrom>"
        "<w:r><w:t> kept </w:t></w:r>"
        "<w:moveTo><w:r><w:t>MOVED_TEXT</w:t></w:r></w:moveTo>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode("utf-8")

    p = tmp_path / "textboxes_and_moves.docx"
    with zipfile.ZipFile(FIXTURES / "sample.docx", "r") as zin, zipfile.ZipFile(
        p, "w"
    ) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                zout.writestr(item.filename, xml)
            else:
                zout.writestr(item, zin.read(item.filename))

    md = convert(p)
    blocks = md.split("\n\n")
    assert blocks == [
        "Before box. After box.",
        "Box line 1",
        "Box line 2",
        "Fallback text",
        "kept MOVED_TEXT",
    ]
    assert md.count("Box line 1") == 1
    assert md.count("MOVED_TEXT") == 1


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


def test_xlsx_fast_path_matches_iterparse_and_streams_identically(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import officecat.readers.xlsx as xlsx

    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    def _make_wb(
        fname: str,
        sheet_xml: str | bytes,
        sst_xml: str | bytes | None = None,
    ) -> Path:
        p = tmp_path / fname
        rels = (
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
            ' Target="worksheets/sheet1.xml"/>'
        )
        if sst_xml is not None:
            rels += (
                f'<Relationship Id="rId2" Type="{od_rel}/sharedStrings"'
                ' Target="sharedStrings.xml"/>'
            )
        rels += "</Relationships>"
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr(
                "_rels/.rels",
                f'<Relationships xmlns="{rel_ns}">'
                f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
                ' Target="xl/workbook.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
                "</sheets></workbook>",
            )
            zf.writestr("xl/_rels/workbook.xml.rels", rels)
            if sst_xml is not None:
                zf.writestr("xl/sharedStrings.xml", sst_xml)
            zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        return p

    # 1. Homogeneous >16-row table (hits _RowSchema + _PackedBlock), tricky
    # numbers (trailing zeros, 0.0, -0.0, 0.00001, 1e5), SST, inlineStr, and a
    # wider late row that triggers block padding.
    rows = [
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>'
        '<c r="C1" t="s"><v>2</v></c></row>'
    ]
    nums = ["12.50", "12.00", "0.0", "-0.0", "0.00001", "1e5", "100.050", "0.250"]
    for r in range(2, 42):
        nv = nums[(r - 25) % len(nums)] if r >= 25 else f"{r}.50"
        rows.append(
            f'<row r="{r}"><c r="A{r}"><v>{nv}</v></c>'
            f'<c r="B{r}" t="s"><v>{r % 3}</v></c>'
            f'<c r="C{r}" t="inlineStr"><is><t>item|{r}</t></is></c></row>'
        )
    # Wider late row to verify _PackedBlock padding to final col_end
    rows.append(
        '<row r="42"><c r="A42"><v>99</v></c><c r="B42" t="s"><v>0</v></c>'
        '<c r="C42" t="inlineStr"><is><t>end</t></is></c>'
        '<c r="D42"><v>42</v></c></row>'
    )
    sst = (
        f'<sst xmlns="{xl_ns}">'
        "<si><t>Val</t></si><si><t>Tag</t></si><si><t>Note</t></si></sst>"
    )
    p_schema = _make_wb(
        "schema.xlsx",
        f'<worksheet xmlns="{xl_ns}"><sheetData>{"".join(rows)}'
        "</sheetData></worksheet>",
        sst,
    )

    # 2. Fallback edge cases: UTF-16LE, entities, CDATA, namespace prefix,
    # single-quoted attributes, rich text + phonetic runs, formulas.
    p_u16 = _make_wb(
        "u16.xlsx",
        (
            f'<?xml version="1.0" encoding="UTF-16"?>'
            f'<worksheet xmlns="{xl_ns}"><sheetData>'
            '<row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>'
            '<row r="2"><c r="A2"><v>7</v></c></row>'
            "</sheetData></worksheet>"
        ).encode("utf-16"),
    )
    p_complex = _make_wb(
        "complex.xlsx",
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<x:worksheet xmlns:x="{xl_ns}"><x:sheetData>'
        "<x:row r='1'><x:c r='A1' t='inlineStr'><x:is><x:t>A &amp; B</x:t>"
        "</x:is></x:c></x:row>"
        '<x:row r="2"><x:c r="A2"><x:f>1+2</x:f><x:v>3</x:v></x:c></x:row>'
        '<x:row r="3"><x:c r="A3" t="inlineStr"><x:is><x:t><![CDATA[c<d>]]>'
        "</x:t></x:is></x:c></x:row>"
        "</x:sheetData></x:worksheet>",
    )

    for target in (p_schema, p_u16, p_complex):
        for kw in ({}, {"show_all": True}, {"headers": 0}, {"head": 5}):
            fast_out = xlsx.to_markdown(target, **kw)
            chunks_out = "\n".join(xlsx.iter_markdown_chunks(target, **kw))
            assert chunks_out == fast_out

            with monkeypatch.context() as mp:
                def _force_fb(*_a: object, **_k: object) -> object:
                    raise xlsx._FallbackToIterparse

                mp.setattr(xlsx, "_read_sheet_fast", _force_fb)
                mp.setattr(xlsx, "_load_needed_shared_strings_fast", _force_fb)
                mp.setattr(
                    xlsx._EagerSstCache, "ensure_loaded", lambda _self: None
                )
                iter_out = xlsx.to_markdown(target, **kw)
            assert fast_out == iter_out

    md_schema = xlsx.to_markdown(p_schema)
    assert "| 12.5 | Tag | item\\|25 |  |" in md_schema
    assert "| 12 | Note | item\\|26 |  |" in md_schema
    assert "| 0 | Val | item\\|27 |  |" in md_schema
    assert "| 1e-05 | Note | item\\|29 |  |" in md_schema
    assert "| 100000 | Val | item\\|30 |  |" in md_schema
    assert "| 99 | Val | end | 42 |" in md_schema


def test_xlsx_default_stops_early_on_blank_formatted_rows(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    import json
    import sys

    import officecat.readers.xlsx as xlsx
    from officecat.cli import cli_entry

    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    def _make_wb(name: str, rows_xml: list[str]) -> Path:
        p = tmp_path / name
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr(
                "_rels/.rels",
                f'<Relationships xmlns="{rel_ns}">'
                f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
                ' Target="xl/workbook.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
                "</sheets></workbook>",
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{rel_ns}">'
                f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
                ' Target="worksheets/sheet1.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                f'<worksheet xmlns="{xl_ns}"><sheetData>{"".join(rows_xml)}'
                "</sheetData></worksheet>",
            )
        return p

    # 1. Formatted blank rows (<c s="1"/>) before late data
    fmt_rows = [
        '<row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>',
        '<row r="2"><c r="A2"><v>1</v></c></row>',
    ] + [
        f'<row r="{r}"><c r="A{r}" s="1"/><c r="B{r}" s="1"/></row>'
        for r in range(3, 123)
    ] + ['<row r="123"><c r="A123"><v>999</v></c></row>']
    p_fmt = _make_wb("blank_fmt.xlsx", fmt_rows)

    # 2. Self-closing blank rows (<row r="..."/>) before late data
    sc_rows = [
        '<row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>',
        '<row r="2"><c r="A2"><v>1</v></c></row>',
    ] + [f'<row r="{r}"/>' for r in range(3, 123)] + [
        '<row r="123"><c r="A123"><v>999</v></c></row>'
    ]
    p_sc = _make_wb("blank_selfclose.xlsx", sc_rows)

    # 3. Rows with empty <v/> elements (row_max_col < 0 path) before late data
    emptyv_rows = [
        '<row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>',
        '<row r="2"><c r="A2"><v>1</v></c></row>',
    ] + [
        f'<row r="{r}"><c r="A{r}"><v></v></c></row>' for r in range(3, 123)
    ] + ['<row r="123"><c r="A123"><v>999</v></c></row>']
    p_emptyv = _make_wb("blank_emptyv.xlsx", emptyv_rows)

    # 4. Leading blank rows before any data
    lead_rows = [f'<row r="{r}"/>' for r in range(1, 121)] + [
        '<row r="121"><c r="A121" t="inlineStr"><is><t>H</t></is></c></row>',
        '<row r="122"><c r="A122"><v>999</v></c></row>',
    ]
    p_lead = _make_wb("blank_leading.xlsx", lead_rows)

    # 5. Blank rows after reaching DEFAULT_ROW_CAP (counting_only stop)
    cap_rows = ['<row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>']
    cap_rows += [f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(2, 12)]
    cap_rows += [
        f'<row r="{r}"><c r="A{r}"><v></v></c></row>' for r in range(12, 132)
    ]
    cap_rows.append('<row r="132"><c r="A132"><v>999</v></c></row>')
    p_cap = _make_wb("blank_after_cap.xlsx", cap_rows)

    monkeypatch.setattr(xlsx, "ROW_COUNT_SCAN_LIMIT", 50)
    notice = "*Stopped after 50 consecutive blank rows; use --all to see later rows.*"

    def _force_iter(target: Path, **kw: object) -> str:
        with monkeypatch.context() as mp:
            def _fb(*_a: object, **_k: object) -> object:
                raise xlsx._FallbackToIterparse

            mp.setattr(xlsx, "_read_sheet_fast", _fb)
            return xlsx.to_markdown(target, **kw)  # type: ignore[arg-type]

    for target in (p_fmt, p_sc, p_emptyv):
        md_default = convert(target)
        assert "| 1 |" in md_default
        assert "| 999 |" not in md_default
        assert notice in md_default
        assert _force_iter(target) == md_default

        md_head = convert(target, head=20)
        assert "| 1 |" in md_head
        assert "| 999 |" not in md_head
        assert notice in md_head
        assert _force_iter(target, head=20) == md_head

        md_all = convert(target, show_all=True)
        assert "| 1 |" in md_all
        assert "blank rows omitted" in md_all
        assert "| 999 |" in md_all
        assert notice not in md_all
        assert _force_iter(target, show_all=True) == md_all

        md_all_head = convert(target, show_all=True, head=20)
        assert "| 999 |" in md_all_head
        assert notice not in md_all_head

    # Leading blanks: must report stopped notice rather than *Empty sheet.*
    md_lead = convert(p_lead)
    assert notice in md_lead
    assert "*Empty sheet.*" not in md_lead
    assert _force_iter(p_lead) == md_lead
    assert "| 999 |" in convert(p_lead, show_all=True)

    # Counting-only stop after hitting DEFAULT_ROW_CAP
    with monkeypatch.context() as mp:
        mp.setattr(xlsx, "DEFAULT_ROW_CAP", 5)
        md_cap = convert(p_cap)
        assert "*Showing 5 of 10+ rows.*" in md_cap
        assert notice in md_cap
        assert _force_iter(p_cap) == md_cap

    # CLI plain, --head 20, and --json all include the notice
    for argv, is_json in (
        ([str(p_fmt), "--plain"], False),
        ([str(p_fmt), "--plain", "--head", "20"], False),
        ([str(p_fmt), "--json"], True),
        ([str(p_sc), "--plain"], False),
    ):
        monkeypatch.setattr(sys, "argv", ["officecat", *argv])
        cli_entry()
        out = capsys.readouterr().out
        text = json.loads(out)["markdown"] if is_json else out
        assert notice in text


def test_xlsx_fast_path_handles_formulas_and_namespaced_et_rows(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    import officecat.readers.xlsx as xlsx

    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    x14_ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

    def _make_wb(name: str, sheet_xml: str) -> Path:
        p = tmp_path / name
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr(
                "_rels/.rels",
                f'<Relationships xmlns="{rel_ns}">'
                f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
                ' Target="xl/workbook.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/workbook.xml",
                f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
                "</sheets></workbook>",
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                f'<Relationships xmlns="{rel_ns}">'
                f'<Relationship Id="rId1" Type="{od_rel}/worksheet"'
                ' Target="worksheets/sheet1.xml"/></Relationships>',
            )
            zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        return p

    # 1. Formula sheet with Excel spans="1:4" and x14ac:dyDescent="0.25",
    # shared formulas, entity-bearing formulas, empty cached values, rich text,
    # and <extLst> (uses per-row ET wrapper without bailing to iterparse).
    rows = [
        '<row r="1" spans="1:4" x14ac:dyDescent="0.25">'
        '<c r="A1" t="inlineStr"><is><t>A</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>B</t></is></c>'
        '<c r="C1" t="inlineStr"><is><t>Sum</t></is></c>'
        '<c r="D1" t="inlineStr"><is><t>Note</t></is></c></row>'
    ]
    for r in range(2, 30):
        f_cell = (
            f'<c r="C{r}"><f>SUM(A{r}:B{r})</f><v>{r * 3}</v></c>'
            if r < 25
            else f'<c r="C{r}"><f t="shared" si="0"/><v>{r * 3}</v></c>'
        )
        rows.append(
            f'<row r="{r}" spans="1:4" x14ac:dyDescent="0.25">'
            f'<c r="A{r}"><v>{r}</v></c>'
            f'<c r="B{r}"><v>{r * 2}</v></c>'
            f"{f_cell}"
            f'<c r="D{r}" t="str"><f>IF(A{r}&lt;10,"lo","hi")</f>'
            f"<v>{'lo' if r < 10 else 'hi'}</v></c></row>"
        )
    # Row with rich text + extLst + x14ac:dyDescent (hits per-row ET wrapper)
    rows.append(
        '<row r="30" spans="1:4" x14ac:dyDescent="0.25">'
        '<c r="A30" t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r>'
        '<r><t xml:space="preserve"> text</t></r></is></c>'
        '<c r="B30"><f>1/0</f><v/></c>'
        '<c r="C30"><f>A1+B1</f></c>'
        '<c r="D30" t="str"><f>A30&amp;B30</f><v>ok</v>'
        '<extLst><ext uri="http://example.com"/></extLst></c></row>'
    )
    p_formula = _make_wb(
        "formula_ns.xlsx",
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<worksheet xmlns="{xl_ns}" xmlns:r="{od_rel}" xmlns:x14ac="{x14_ns}">'
        f'<sheetData>{"".join(rows)}</sheetData></worksheet>',
    )

    p_empty_sd = _make_wb(
        "empty_sd.xlsx",
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<worksheet xmlns="{xl_ns}"><sheetData/></worksheet>',
    )

    # Assert fast path succeeds without ever calling _read_sheet_iterparse.
    def _forbid_iterparse(*_a: object, **_k: object) -> object:
        raise AssertionError("unexpected fallback to _read_sheet_iterparse")

    for target in (p_formula, p_empty_sd):
        with monkeypatch.context() as mp:
            mp.setattr(xlsx, "_read_sheet_iterparse", _forbid_iterparse)
            fast_md = xlsx.to_markdown(target, show_all=True)

        with monkeypatch.context() as mp:
            def _force_fb(*_a: object, **_k: object) -> object:
                raise xlsx._FallbackToIterparse

            mp.setattr(xlsx, "_read_sheet_fast", _force_fb)
            iter_md = xlsx.to_markdown(target, show_all=True)

        assert fast_md == iter_md

    assert "| Bold text |  |  | ok |" in xlsx.to_markdown(p_formula, show_all=True)
    assert "| 29 | 58 | 87 | hi |" in xlsx.to_markdown(p_formula, show_all=True)

    # Malformed formula / undeclared prefix on row or <f> must still exit 3.
    for bad_name, bad_row in (
        (
            "bad_f_dup.xlsx",
            '<row r="1"><c r="A1"><f t="a" t="b">1+1</f><v>2</v></c></row>',
        ),
        (
            "bad_f_ns.xlsx",
            '<row r="1"><c r="A1"><f zz:x="1">1+1</f><v>2</v></c></row>',
        ),
        (
            "bad_row_ns.xlsx",
            '<row r="1" zz:x="1"><c r="A1" t="inlineStr">'
            "<is><r><t>a</t></r></is></c></row>",
        ),
        (
            "bad_f_ctrl.xlsx",
            '<row r="1"><c r="A1"><f>1\x01+1</f><v>2</v></c></row>',
        ),
        (
            "bad_f_cdata_end.xlsx",
            '<row r="1"><c r="A1"><f>a]]>b</f><v>2</v></c></row>',
        ),
    ):
        p_bad = _make_wb(
            bad_name,
            f'<?xml version="1.0" encoding="UTF-8"?>'
            f'<worksheet xmlns="{xl_ns}"><sheetData>{bad_row}</sheetData></worksheet>',
        )
        with pytest.raises(SystemExit) as exc:
            convert(p_bad)
        assert exc.value.code == 3
        assert "corrupt" in capsys.readouterr().err.lower()
