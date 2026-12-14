"""Adversarial and security regression tests for hostile or malformed files."""

from __future__ import annotations

import io
import random
import string
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from pptx import Presentation

from officecat.readers import convert
from officecat.readers._ooxml import (
    MAX_ZIP_ENTRIES,
    BoundedXmlStream,
    UnsafeArchiveError,
)
from officecat.readers._sanitize import (
    decode_ooxml_escapes,
    escape_cell,
    sanitize_inline,
    sanitize_prose,
)

FIXTURES = Path(__file__).parent / "fixtures"


def _replace_zip_member(
    src: Path, dst: Path, member: str, payload: bytes
) -> None:
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w") as zout:
        for item in zin.infolist():
            if item.filename == member:
                zout.writestr(item.filename, payload)
            else:
                zout.writestr(item, zin.read(item.filename))


def test_zip_bomb_rejected_across_ooxml_formats(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    # 15 MiB of zeros compresses to ~15 KiB (~1000x ratio) -> triggers ratio guard
    chunk = b"A" * (1024 * 1024)

    for ext, base, inner, prefix, suffix in (
        (
            ".docx",
            FIXTURES / "sample.docx",
            "word/document.xml",
            b'<?xml version="1.0"?><w:document '
            b'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b"<w:body><w:p><w:r><w:t>",
            b"</w:t></w:r></w:p></w:body></w:document>",
        ),
        (
            ".xlsx",
            FIXTURES / "sample.xlsx",
            "xl/worksheets/sheet1.xml",
            b'<?xml version="1.0"?><worksheet '
            b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>',
            b"</t></is></c></row></sheetData></worksheet>",
        ),
        (
            ".pptx",
            FIXTURES / "sample.pptx",
            "ppt/slides/slide1.xml",
            b'<?xml version="1.0"?><p:sld '
            b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            b"<p:cSld><p:spTree><p:sp><p:txBody>"
            b'<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            b"<a:r><a:t>",
            b"</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>",
        ),
    ):
        bomb = tmp_path / f"bomb{ext}"
        with zipfile.ZipFile(base, "r") as zin, zipfile.ZipFile(
            bomb, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
        ) as zout:
            for item in zin.infolist():
                if item.filename == inner:
                    with zout.open(inner, "w") as out:
                        out.write(prefix)
                        for _ in range(15):
                            out.write(chunk)
                        out.write(suffix)
                else:
                    zout.writestr(item, zin.read(item.filename))

        with pytest.raises(SystemExit) as exc:
            convert(bomb)
        assert exc.value.code == 3
        err = capsys.readouterr().err.lower()
        assert "rejected for safety" in err
        assert "ratio" in err or "size limit" in err


def test_bounded_stream_catches_lying_zip_header_ratio() -> None:
    class _ExpandingStream(io.RawIOBase):
        def __init__(self, total: int) -> None:
            self._rem = total
            self._first = True

        def read(self, n: int = -1) -> bytes:
            if self._rem <= 0:
                return b""
            if self._first:
                self._first = False
                hdr = b'<?xml version="1.0"?><root>'
                self._rem -= len(hdr)
                return hdr
            k = min(n if n and n > 0 else 65536, self._rem)
            self._rem -= k
            unit = b"<a/>"
            return (unit * (k // len(unit) + 1))[:k]

    stream = BoundedXmlStream(
        _ExpandingStream(20 * 1024 * 1024),
        compress_size=20_000,
        max_bytes=100 * 1024 * 1024,
    )
    with pytest.raises(UnsafeArchiveError, match="ratio"):
        while stream.read(16384):
            pass


def test_bounded_stream_caps_giant_xml_text_whitespace_and_utf16() -> None:
    class _RunStream(io.RawIOBase):
        def __init__(self, prefix: bytes, unit: bytes, total: int) -> None:
            self._prefix = prefix
            self._unit = unit
            self._rem = total

        def read(self, n: int = -1) -> bytes:
            if self._prefix:
                out = self._prefix
                self._prefix = b""
                return out
            if self._rem <= 0:
                return b""
            k = min(n if n and n > 0 else 65536, self._rem)
            self._rem -= k
            return (self._unit * (k // len(self._unit) + 1))[:k]

    # UTF-8 giant text run (> 2 MiB between consecutive '<')
    s_text = BoundedXmlStream(
        _RunStream(b'<?xml version="1.0"?><t>', b"A", 5 * 1024 * 1024),
        compress_size=1024 * 1024,
        max_bytes=100 * 1024 * 1024,
    )
    with pytest.raises(UnsafeArchiveError, match="text or tag"):
        while s_text.read(16384):
            pass

    # UTF-16LE giant run containing 0x3C high bytes (U+3C41 = b"\x41\x3c")
    s_u16 = BoundedXmlStream(
        _RunStream(
            '<?xml version="1.0" encoding="UTF-16"?><t>'.encode("utf-16-le"),
            b"\x41\x3c",
            5 * 1024 * 1024,
        ),
        compress_size=1024 * 1024,
        max_bytes=100 * 1024 * 1024,
    )
    with pytest.raises(UnsafeArchiveError, match="text or tag"):
        while s_u16.read(16384):
            pass


def test_xlsx_giant_cell_whitespace_and_styles_bombs_rejected(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    import officecat.readers._ooxml as ooxml

    # 1. Giant inlineStr cell (> 2 MiB) rejected with low ratio
    inline_bomb = tmp_path / "giant_inline.xlsx"
    noise_chunk = (b"ABCDEFGH" * (512 * 1024))  # 4 MiB
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        inline_bomb, "w", compression=zipfile.ZIP_STORED
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    item.filename,
                    b'<?xml version="1.0"?><worksheet '
                    b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>'
                    + noise_chunk
                    + b"</t></is></c></row></sheetData></worksheet>",
                )
            else:
                zout.writestr(item, zin.read(item.filename))

    with pytest.raises(SystemExit) as exc:
        convert(inline_bomb, sheet="1")
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err
    assert "size limit" in err

    # 2. Giant whitespace inside sheetData rejected
    ws_space = tmp_path / "giant_space.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        ws_space, "w", compression=zipfile.ZIP_STORED
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    item.filename,
                    b'<?xml version="1.0"?><worksheet '
                    b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    b"<sheetData>"
                    + (b" " * (3 * 1024 * 1024))
                    + b"</sheetData></worksheet>",
                )
            else:
                zout.writestr(item, zin.read(item.filename))

    with pytest.raises(SystemExit) as exc:
        convert(ws_space, sheet="1")
    assert exc.value.code == 3
    assert "rejected for safety" in capsys.readouterr().err.lower()

    # 3. Non-streamed styles.xml with ratio > 100x rejected even below 1000x
    styles_ratio_bomb = tmp_path / "styles_ratio.xlsx"
    # ~12 MiB of repetitive <x/> compresses > 300:1 (below 1000x, above 100x)
    styles_xml = (
        b'<?xml version="1.0"?><styleSheet '
        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><extLst>'
        + (b"<x/>" * (3 * 1024 * 1024))
        + b'</extLst><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>'
    )
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        styles_ratio_bomb, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/styles.xml":
                zout.writestr(item.filename, styles_xml)
            else:
                zout.writestr(item, zin.read(item.filename))

    with pytest.raises(SystemExit) as exc:
        convert(styles_ratio_bomb)
    assert exc.value.code == 3
    assert "ratio" in capsys.readouterr().err.lower()

    # 4. Whole-tree parse_xml enforces element count cap even at low ratio
    monkeypatch.setattr(ooxml, "MAX_PARSE_XML_ELEMENTS", 200)
    styles_elem_bomb = tmp_path / "styles_elems.xlsx"
    small_styles = (
        b'<?xml version="1.0"?><styleSheet '
        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><extLst>'
        + (b"<x/>" * 500)
        + b'</extLst><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>'
    )
    _replace_zip_member(
        FIXTURES / "sample.xlsx", styles_elem_bomb, "xl/styles.xml", small_styles
    )
    with pytest.raises(SystemExit) as exc:
        convert(styles_elem_bomb)
    assert exc.value.code == 3
    assert "element count" in capsys.readouterr().err.lower()


def test_xlsx_unknown_sibling_elements_cleared_without_memory_growth(
    tmp_path: Path,
) -> None:
    # Many non-<row> / non-<si> elements before and inside sheetData and sst
    # must be cleared on the fly and still produce correct output.
    junk = "<x/>" * 5000
    p = tmp_path / "junk_siblings.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        p, "w"
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    item.filename,
                    '<?xml version="1.0"?><worksheet '
                    'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    f"{junk}<sheetData>{junk}"
                    '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
                    f"{junk}"
                    '<row r="2"><c r="A2"><v>42</v></c></row>'
                    "</sheetData></worksheet>",
                )
            elif item.filename != "xl/sharedStrings.xml":
                zout.writestr(item, zin.read(item.filename))
        zout.writestr(
            "xl/sharedStrings.xml",
            '<?xml version="1.0"?><sst '
            'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f"{junk}<si><t>Header</t></si>{junk}</sst>",
        )

    md = convert(p, sheet="1")
    assert "| Header |" in md
    assert "| 42 |" in md


def test_memory_bomb_subprocess_bounded_rss(tmp_path: Path) -> None:
    # Generate a 64 MiB deflated inlineStr bomb with low enough ratio (< 1000x)
    # to pass header ratio checks and verify the CLI rejects it in a fresh
    # subprocess with bounded RSS (< 200 MB).
    rng = random.Random(1)
    chunk_ba = bytearray(b"A" * (1024 * 1024))
    for i in range(0, len(chunk_ba), 4000):
        chunk_ba[i] = rng.choice(b"ABCDEFGHIJKLMNOPQRSTUVWXYZ")
    chunk = bytes(chunk_ba)

    bomb = tmp_path / "inline_64m.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        bomb, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                with zout.open(item.filename, "w") as out:
                    out.write(
                        b'<?xml version="1.0"?><worksheet '
                        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                        b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>'
                    )
                    for _ in range(64):
                        out.write(chunk)
                    out.write(b"</t></is></c></row></sheetData></worksheet>")
            else:
                zout.writestr(item, zin.read(item.filename))

    script = (
        "import subprocess, sys\n"
        "entry = 'from officecat.cli import cli_entry; cli_entry()'\n"
        "p = subprocess.run(\n"
        "    [sys.executable, '-c', entry, sys.argv[1], '--plain'],\n"
        "    capture_output=True, text=True,\n"
        ")\n"
        "rss_mb = 0.0\n"
        "try:\n"
        "    import resource\n"
        "    ru = resource.getrusage(resource.RUSAGE_CHILDREN)\n"
        "    div = (1024 * 1024) if sys.platform == 'darwin' else 1024\n"
        "    rss_mb = ru.ru_maxrss / div\n"
        "except ImportError:\n"
        "    pass\n"
        "print(f'{p.returncode}|{rss_mb:.1f}|{p.stderr.strip()}')\n"
    )
    res = subprocess.run(
        [sys.executable, "-c", script, str(bomb)],
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    rc_s, rss_s, err = res.stdout.strip().split("|", 2)
    assert int(rc_s) == 3
    assert "rejected for safety" in err.lower()
    assert "text or tag" in err.lower()
    if sys.platform != "win32":
        assert float(rss_s) < 200.0

    # Also verify a tiny xlsx with row r="99999999999999999999" under --all
    # stays bounded (< 200 MB RSS) instead of materializing millions of blank rows.
    huge_r = tmp_path / "huge_r.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        huge_r,
        "xl/worksheets/sheet1.xml",
        b'<?xml version="1.0"?><worksheet '
        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row>'
        b'<row r="99999999999999999999">'
        b'<c r="A99999999999999999999"><v>2</v></c></row>'
        b"</sheetData></worksheet>",
    )
    script_all = script.replace("'--plain'", "'--plain', '--all', '--sheet', '1'")
    res2 = subprocess.run(
        [sys.executable, "-c", script_all, str(huge_r)],
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    rc2, rss2, _err2 = res2.stdout.strip().split("|", 2)
    assert int(rc2) == 0
    if sys.platform != "win32":
        assert float(rss2) < 200.0


def test_legitimate_high_ratio_blank_form_docx_allowed(tmp_path: Path) -> None:
    # A ~160:1 blank-form docx (>10 MiB repetitive XML) must not trip the
    # zip-bomb ratio guard while real ~1000:1 bombs remain rejected.
    row_xml = (
        "<w:tr>"
        + "".join(
            "<w:tc><w:tcPr><w:tcW w:w=\"1800\" w:type=\"dxa\"/></w:tcPr>"
            "<w:p><w:r><w:t></w:t></w:r></w:p></w:tc>"
            for _ in range(5)
        )
        + "</w:tr>"
    )
    # ~13 MiB of repetitive empty table rows compresses ~150:1-250:1.
    body_rows = row_xml * 24_000
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        "<w:p><w:r><w:t>Inspection log</w:t></w:r></w:p>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>Col1</w:t></w:r></w:p></w:tc></w:tr>"
        + body_rows
        + "</w:tbl></w:body></w:document>"
    ).encode("utf-8")

    p = tmp_path / "blank_form.docx"
    with zipfile.ZipFile(FIXTURES / "sample.docx", "r") as zin, zipfile.ZipFile(
        p, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                zout.writestr(item.filename, doc_xml)
            else:
                zout.writestr(item, zin.read(item.filename))

    with zipfile.ZipFile(p, "r") as zf:
        info = zf.getinfo("word/document.xml")
        ratio = info.file_size / max(info.compress_size, 1)
        assert info.file_size > 10 * 1024 * 1024
        assert 100.0 < ratio < 1000.0

    md = convert(p, head=5)
    assert "Inspection log" in md


def test_large_streamable_xlsx_allowed_while_nonstream_xml_capped(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import officecat.readers._ooxml as ooxml

    # Verify open_ooxml allows a 600 MiB streamable worksheet (3.5:1 ratio)
    # while still rejecting a 150 MiB non-streamable XML part.
    p = FIXTURES / "sample.xlsx"
    orig_infolist = zipfile.ZipFile.infolist

    def _fake_large_sheet(self: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
        infos = orig_infolist(self)
        for info in infos:
            if info.filename == "xl/worksheets/sheet1.xml":
                info.file_size = 607 * 1024 * 1024
                info.compress_size = 172 * 1024 * 1024
        return infos

    orig_stat = Path.stat

    def _fake_stat(self: Path, *args: object, **kwargs: object):
        st = orig_stat(self, *args, **kwargs)
        if self == p:
            class _StatProxy:
                st_size = 173 * 1024 * 1024
            return _StatProxy()
        return st

    monkeypatch.setattr(zipfile.ZipFile, "infolist", _fake_large_sheet)
    monkeypatch.setattr(Path, "stat", _fake_stat)
    with ooxml.open_ooxml(p, ".xlsx") as pkg:
        assert pkg.has_member("xl/worksheets/sheet1.xml")

    def _fake_large_styles(self: zipfile.ZipFile) -> list[zipfile.ZipInfo]:
        infos = orig_infolist(self)
        for info in infos:
            if info.filename == "xl/styles.xml":
                info.file_size = 150 * 1024 * 1024
                info.compress_size = 50 * 1024 * 1024
        return infos

    monkeypatch.setattr(zipfile.ZipFile, "infolist", _fake_large_styles)
    with pytest.raises(UnsafeArchiveError, match="size limit"):
        ooxml.open_ooxml(p, ".xlsx")


def test_zip_local_header_filename_mismatch_tolerated_safely(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    # Real-world writers occasionally emit a local header filename that differs
    # from the central directory entry.
    src = FIXTURES / "sample.xlsx"
    raw = bytearray(src.read_bytes())
    target = b"xl/worksheets/sheet1.xml"
    pos = raw.find(target)
    assert pos != -1
    # Mutate ONLY the first occurrence (the local file header), keeping the
    # central directory filename intact.
    mutated = b"xl/worksheets/sheetX.xml"
    raw[pos : pos + len(target)] = mutated
    p = tmp_path / "mismatch.xlsx"
    p.write_bytes(bytes(raw))

    # Sanity check: standard zipfile.open rejects this file.
    with zipfile.ZipFile(p, "r") as zf:
        with pytest.raises(zipfile.BadZipFile, match="File name in directory"):
            zf.open("xl/worksheets/sheet1.xml")

    md = convert(p, sheet="1")
    assert "## Sheet: Sales" in md

    # Corrupting a payload byte inside the mismatched entry must still fail
    # CRC-32 verification cleanly with exit 3.
    bad_raw = bytearray(raw)
    # Flip a byte inside the deflated payload right after the local header.
    bad_raw[pos + len(target) + 5] ^= 0xFF
    p_bad = tmp_path / "mismatch_bad_crc.xlsx"
    p_bad.write_bytes(bytes(bad_raw))
    with pytest.raises(SystemExit) as exc:
        convert(p_bad, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    # Corrupting ONLY the central-directory CRC-32 of a valid deflated entry
    # must fail in the same read where deflate hits EOF (even on small sheets
    # where the parser breaks on </sheetData> before a trailing empty read).
    bad_cd_crc = bytearray(raw)
    cd_pos = bad_cd_crc.find(b"PK\x01\x02")
    patched = False
    while cd_pos != -1:
        nlen = struct.unpack_from("<H", bad_cd_crc, cd_pos + 28)[0]
        if bad_cd_crc[cd_pos + 46 : cd_pos + 46 + nlen] == target:
            orig_crc = struct.unpack_from("<I", bad_cd_crc, cd_pos + 16)[0]
            struct.pack_into("<I", bad_cd_crc, cd_pos + 16, orig_crc ^ 0xDEADBEEF)
            patched = True
            break
        cd_pos = bad_cd_crc.find(b"PK\x01\x02", cd_pos + 4)
    assert patched
    p_bad_cd = tmp_path / "mismatch_bad_cd_crc.xlsx"
    p_bad_cd.write_bytes(bytes(bad_cd_crc))
    with pytest.raises(SystemExit) as exc:
        convert(p_bad_cd, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()


def test_zip_mismatch_fallback_enforces_file_size_and_total_budget(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    import officecat.readers._ooxml as ooxml

    src = FIXTURES / "sample.xlsx"
    target = b"xl/styles.xml"
    raw = bytearray(src.read_bytes())
    pos = raw.find(target)
    assert pos != -1
    # Flip local header filename to force mismatch fallback on xl/styles.xml
    raw[pos + len(target) - 1] = ord("L")

    def _find_cd(buf: bytearray, name: bytes) -> int:
        c = buf.find(b"PK\x01\x02")
        while c != -1:
            nlen = struct.unpack_from("<H", buf, c + 28)[0]
            if buf[c + 46 : c + 46 + nlen] == name:
                return c
            c = buf.find(b"PK\x01\x02", c + 4)
        raise AssertionError(f"CD entry not found: {name!r}")

    cd_pos = _find_cd(raw, target)
    real_usize = struct.unpack_from("<I", raw, cd_pos + 24)[0]
    assert real_usize > 100

    # 1. Declared file_size smaller than actual output -> rejected immediately
    small_buf = bytearray(raw)
    struct.pack_into("<I", small_buf, cd_pos + 24, 64)
    p_small = tmp_path / "mm_lie_small.xlsx"
    p_small.write_bytes(bytes(small_buf))
    with pytest.raises(SystemExit) as exc:
        convert(p_small, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    # 2. Declared file_size larger than actual output -> rejected at EOF
    large_buf = bytearray(raw)
    struct.pack_into("<I", large_buf, cd_pos + 24, real_usize + 50)
    p_large = tmp_path / "mm_lie_large.xlsx"
    p_large.write_bytes(bytes(large_buf))
    with pytest.raises(SystemExit) as exc:
        convert(p_large, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    # 3. Runtime cumulative non-streamed XML budget accounts fallback bytes
    p_ok_mm = tmp_path / "mm_styles_ok.xlsx"
    p_ok_mm.write_bytes(bytes(raw))
    with ooxml.open_ooxml(p_ok_mm, ".xlsx") as pkg:
        monkeypatch.setattr(ooxml, "MAX_TOTAL_XML_BYTES", real_usize // 2)
        with pytest.raises(UnsafeArchiveError, match="total XML size"):
            pkg.parse_xml("xl/styles.xml")


def test_zip_mismatch_fallback_rejects_reads_into_central_directory(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    import zlib

    # Place xl/worksheets/sheet1.xml LAST (stored), flip local header name,
    # and extend central-dir compress_size/file_size into the central directory
    # with a forged CRC covering those CD bytes.
    sheet_name = "xl/worksheets/sheet1.xml"
    p_base = tmp_path / "ordered.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        p_base, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        sheet_bytes = zin.read(sheet_name)
        for item in zin.infolist():
            if item.filename != sheet_name:
                zout.writestr(item, zin.read(item.filename))
        zi = zipfile.ZipInfo(sheet_name)
        zi.compress_type = zipfile.ZIP_STORED
        zout.writestr(zi, sheet_bytes)

    blob = bytearray(p_base.read_bytes())
    with zipfile.ZipFile(p_base, "r") as zf:
        info = zf.getinfo(sheet_name)
    off = info.header_offset
    nlen = struct.unpack_from("<H", blob, off + 26)[0]
    elen = struct.unpack_from("<H", blob, off + 28)[0]
    # Mismatch local filename
    blob[off + 30 + nlen - 1] = ord("L")
    data_off = off + 30 + nlen + elen
    extra = 64

    cd_pos = blob.find(b"PK\x01\x02")
    found = False
    while cd_pos != -1:
        cnlen = struct.unpack_from("<H", blob, cd_pos + 28)[0]
        if blob[cd_pos + 46 : cd_pos + 46 + cnlen] == sheet_name.encode():
            new_sz = info.compress_size + extra
            struct.pack_into("<I", blob, cd_pos + 20, new_sz)
            struct.pack_into("<I", blob, cd_pos + 24, new_sz)
            forged_crc = zlib.crc32(bytes(blob[data_off : data_off + new_sz]))
            struct.pack_into("<I", blob, cd_pos + 16, forged_crc)
            found = True
            break
        cd_pos = blob.find(b"PK\x01\x02", cd_pos + 4)
    assert found

    p_cd = tmp_path / "mm_stored_reads_cd.xlsx"
    p_cd.write_bytes(bytes(blob))
    with pytest.raises(SystemExit) as exc:
        convert(p_cd, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()


def test_xlsx_shared_string_amplification_bomb_rejected_fast(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    od_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    # One 1 MiB shared string referenced 300 times -> ~300 MiB expansion
    # (> 256 MiB MAX_OUTPUT_CHARS) from a tiny compressed archive.
    rows = "".join(
        f'<row r="{r}"><c r="A{r}" t="s"><v>0</v></c>'
        f'<c r="B{r}" t="s"><v>0</v></c></row>'
        for r in range(1, 151)
    )
    p = tmp_path / "sst_bomb.xlsx"
    with zipfile.ZipFile(
        p, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="Bomb" sheetId="1" r:id="rId1"/>'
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
            f'<sst xmlns="{xl_ns}" count="1" uniqueCount="1">'
            f"<si><t>{'X' * (1024 * 1024)}</t></si></sst>",
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}"><sheetData>{rows}</sheetData></worksheet>',
        )

    with pytest.raises(SystemExit) as exc:
        convert(p)
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err
    assert "shared strings expansion" in err

    # Legitimate compact sheet reusing 20 x 3,000-char strings across 8,000 rows
    # (~24 MiB output from ~100 KiB file) must succeed under --all and --head.
    legit = tmp_path / "repeat_3k_8000.xlsx"
    sst_items = "".join(
        f"<si><t>{(f'desc-{i}-' * 400)[:3000]}</t></si>" for i in range(20)
    )
    legit_rows = "".join(
        f'<row r="{r}"><c r="A{r}"><v>{r}</v></c>'
        f'<c r="B{r}" t="s"><v>{(r - 1) % 20}</v></c></row>'
        for r in range(1, 8001)
    )
    with zipfile.ZipFile(
        legit, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zf:
        zf.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{rel_ns}">'
            f'<Relationship Id="rId1" Type="{od_rel}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{xl_ns}" xmlns:r="{od_rel}">'
            '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/>'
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
            f'<sst xmlns="{xl_ns}" count="20" uniqueCount="20">{sst_items}</sst>',
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{xl_ns}">'
            f"<sheetData>{legit_rows}</sheetData></worksheet>",
        )

    md_all = convert(legit, show_all=True)
    assert "| 8000 | desc-19-" in md_all
    md_head = convert(legit, head=6000)
    assert "| 5990 | desc-" in md_head


def test_zip_entry_count_bomb_rejected(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    import officecat.readers._ooxml as ooxml

    monkeypatch.setattr(ooxml, "MAX_ZIP_ENTRIES", 50)
    assert MAX_ZIP_ENTRIES > 50  # sanity check default remains generous
    p = tmp_path / "many.docx"
    with zipfile.ZipFile(p, "w") as zf:
        for i in range(60):
            zf.writestr(f"junk/{i}.txt", "x")

    with pytest.raises(SystemExit) as exc:
        convert(p)
    assert exc.value.code == 3
    assert "too many entries" in capsys.readouterr().err.lower()


@pytest.mark.parametrize(
    ("ext", "base", "member", "body"),
    [
        (
            ".docx",
            FIXTURES / "sample.docx",
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>",
        ),
        (
            ".xlsx",
            FIXTURES / "sample.xlsx",
            "xl/worksheets/sheet1.xml",
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="1"><c r="A1" t="inlineStr">'
            "<is><t>&xxe;</t></is></c></row></sheetData></worksheet>",
        ),
        (
            ".pptx",
            FIXTURES / "sample.pptx",
            "ppt/slides/slide1.xml",
            '<p:sld xmlns:p="'
            'http://schemas.openxmlformats.org/presentationml/2006/main">'
            "<p:cSld><p:spTree><p:sp><p:txBody>"
            '<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            "<a:r><a:t>&xxe;</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>"
            "</p:cSld></p:sld>",
        ),
    ],
)
def test_xxe_and_billion_laughs_rejected(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    ext: str,
    base: Path,
    member: str,
    body: str,
) -> None:
    # UTF-8 XXE + entity expansion
    xxe_payload = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<!DOCTYPE foo [ <!ENTITY xxe SYSTEM "file:///etc/hosts"> ]>'
        + body
    ).encode("utf-8")
    p_xxe = tmp_path / f"xxe{ext}"
    _replace_zip_member(base, p_xxe, member, xxe_payload)
    with pytest.raises(SystemExit) as exc:
        convert(p_xxe)
    assert exc.value.code == 3
    assert "dtd" in capsys.readouterr().err.lower()

    # UTF-16LE DTD payload
    u16_payload = (
        '<?xml version="1.0" encoding="UTF-16"?>'
        '<!DOCTYPE lolz [ <!ENTITY xxe "lol"> ]>'
        + body
    ).encode("utf-16")
    p_u16 = tmp_path / f"u16_dtd{ext}"
    _replace_zip_member(base, p_u16, member, u16_payload)
    with pytest.raises(SystemExit) as exc:
        convert(p_u16)
    assert exc.value.code == 3
    assert "dtd" in capsys.readouterr().err.lower()


def test_deeply_nested_docx_tables_and_xml_rejected(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    # 30 nested tables exceeds MAX_TABLE_NESTING (16)
    depth = 30
    tbl_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        + ("<w:tbl><w:tr><w:tc>" * depth)
        + "<w:p><w:r><w:t>DEEP</w:t></w:r></w:p>"
        + ("</w:tc></w:tr></w:tbl>" * depth)
        + "</w:body></w:document>"
    ).encode("utf-8")
    p_tbl = tmp_path / "deep_tables.docx"
    _replace_zip_member(FIXTURES / "sample.docx", p_tbl, "word/document.xml", tbl_xml)
    with pytest.raises(SystemExit) as exc:
        convert(p_tbl)
    assert exc.value.code == 3
    assert "nesting depth" in capsys.readouterr().err.lower()

    # 200 nested non-table XML elements exceeds MAX_XML_DEPTH (128)
    deep_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        + ("<w:ins>" * 200)
        + "<w:p><w:r><w:t>X</w:t></w:r></w:p>"
        + ("</w:ins>" * 200)
        + "</w:body></w:document>"
    ).encode("utf-8")
    p_xml = tmp_path / "deep_xml.docx"
    _replace_zip_member(FIXTURES / "sample.docx", p_xml, "word/document.xml", deep_xml)
    with pytest.raises(SystemExit) as exc:
        convert(p_xml)
    assert exc.value.code == 3
    assert "nesting depth" in capsys.readouterr().err.lower()


@pytest.mark.parametrize("ext", [".docx", ".xlsx", ".pptx"])
def test_encrypted_ole2_and_zip_files_report_password_protected(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], ext: str
) -> None:
    # Encrypted Office files are OLE2 containers with EncryptionInfo/EncryptedPackage
    ole2 = tmp_path / f"encrypted{ext}"
    header = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 504
    markers = (
        "EncryptionInfo".encode("utf-16-le")
        + b"\x00" * 32
        + "EncryptedPackage".encode("utf-16-le")
    )
    ole2.write_bytes(header + markers)

    with pytest.raises(SystemExit) as exc:
        convert(ole2)
    assert exc.value.code == 3
    assert "password-protected" in capsys.readouterr().err.lower()

    # ZIP entry with encryption bit (0x1) set in central & local headers
    entry_map = {
        ".docx": "word/document.xml",
        ".xlsx": "xl/workbook.xml",
        ".pptx": "ppt/presentation.xml",
    }
    zenc = tmp_path / f"zip_enc{ext}"
    with zipfile.ZipFile(zenc, "w") as zf:
        zf.writestr(entry_map[ext], b"<root/>")
    raw = bytearray(zenc.read_bytes())
    # Set bit 0 (encrypted) in local file header (+6) and central dir (+8)
    lh = raw.find(b"PK\x03\x04")
    cd = raw.find(b"PK\x01\x02")
    raw[lh + 6] |= 0x01
    raw[cd + 8] |= 0x01
    zenc.write_bytes(bytes(raw))
    with pytest.raises(SystemExit) as exc:
        convert(zenc)
    assert exc.value.code == 3
    assert "password-protected" in capsys.readouterr().err.lower()


def test_wrong_extension_and_legacy_ole2_renamed_files(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    docx_as_xlsx = tmp_path / "misnamed.xlsx"
    docx_as_xlsx.write_bytes((FIXTURES / "sample.docx").read_bytes())
    with pytest.raises(SystemExit) as exc:
        convert(docx_as_xlsx)
    assert exc.value.code == 3
    err = capsys.readouterr().err
    assert ".docx" in err and ".xlsx" in err

    xlsx_as_docx = tmp_path / "misnamed.docx"
    xlsx_as_docx.write_bytes((FIXTURES / "sample.xlsx").read_bytes())
    with pytest.raises(SystemExit) as exc:
        convert(xlsx_as_docx)
    assert exc.value.code == 3
    err = capsys.readouterr().err
    assert ".xlsx" in err and ".docx" in err

    legacy_doc_as_docx = tmp_path / "legacy.docx"
    legacy_doc_as_docx.write_bytes(
        b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        + b"\x00" * 504
        + "WordDocument".encode("utf-16-le")
    )
    with pytest.raises(SystemExit) as exc:
        convert(legacy_doc_as_docx)
    assert exc.value.code == 3
    assert "legacy binary .doc" in capsys.readouterr().err.lower()


@pytest.mark.parametrize(
    ("name", "payload"),
    [
        ("png.csv", b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR" + bytes(range(256)) * 20),
        ("pdf.csv", b"%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n"),
        ("zip.csv", b"PK\x03\x04" + b"\x00" * 100),
        ("raw_ctrl.csv", bytes(range(1, 256)) * 20),
    ],
)
def test_binary_junk_renamed_to_csv_rejected(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    name: str,
    payload: bytes,
) -> None:
    p = tmp_path / name
    p.write_bytes(payload)
    with pytest.raises(SystemExit) as exc:
        convert(p)
    assert exc.value.code == 3
    assert "binary file" in capsys.readouterr().err.lower()


def test_ansi_and_control_injection_stripped_across_all_readers(
    tmp_path: Path,
) -> None:
    # CSV: CSI, OSC 52 clipboard hijack, OSC 0 title, 8-bit CSI, BEL, BS, RLO
    csv_p = tmp_path / "ansi.csv"
    csv_p.write_text(
        "Name,Note\n"
        "Alice,\x1b[31mRED\x1b[0m\x1b]52;c;cHduZWQ=\x07\x1b]0;TITLE\x07\u202eevil\n"
        "Bob,ok\x08\x07\x9b31m8bit\n",
        encoding="utf-8",
    )
    md_csv = convert(csv_p)
    assert "\x1b" not in md_csv
    assert "\x9b" not in md_csv
    assert "\x07" not in md_csv
    assert "\x08" not in md_csv
    assert "\u202e" not in md_csv
    assert "RED" in md_csv
    assert "cHduZWQ" not in md_csv
    assert "TITLE" not in md_csv

    # DOCX: 8-bit CSI + CR overwrite + bidi override
    docx_p = tmp_path / "ansi.docx"
    doc = Document()
    doc.add_paragraph("Safe \x9b31mINJ\x9b0m line\rNEXT \u202eR")
    doc.save(str(docx_p))
    md_docx = convert(docx_p)
    assert "\x9b" not in md_docx
    assert "\r" not in md_docx
    assert "\u202e" not in md_docx
    assert "Safe INJ line\nNEXT R" in md_docx

    # XLSX: OOXML _x001B_ escape decoded and stripped
    xlsx_p = tmp_path / "ansi.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        xlsx_p, "w"
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    item.filename,
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    "<sheetData>"
                    '<row r="1"><c r="A1" t="inlineStr"><is><t>Col</t></is></c></row>'
                    '<row r="2"><c r="A2" t="inlineStr"><is><t>'
                    "_x001B_[31mRED_x001B_[0m_x001B_]0;PWN_x0007_"
                    "</t></is></c></row>"
                    "</sheetData></worksheet>",
                )
            else:
                zout.writestr(item, zin.read(item.filename))
    md_xlsx = convert(xlsx_p, sheet="1")
    assert "\x1b" not in md_xlsx
    assert "PWN" not in md_xlsx
    assert "| RED |" in md_xlsx

    # PPTX: 8-bit CSI in slide title and speaker notes
    pptx_p = tmp_path / "ansi.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Deck \x9b31mTitle\x9b0m"
    s.notes_slide.notes_text_frame.text = "Note \x9b2J\u202ehidden"
    prs.save(str(pptx_p))
    md_pptx = convert(pptx_p)
    assert "\x9b" not in md_pptx
    assert "\u202e" not in md_pptx
    assert "## Slide 1: Deck Title" in md_pptx


def test_sanitizer_property_invariants_and_unterminated_osc() -> None:
    # Unterminated OSC must not swallow the next line of prose
    out = sanitize_prose("line1\x1b]0;evil\nline2")
    assert out == "line1\nline2"

    # Preserves CJK, RTL (Arabic/Hebrew), and ZWJ/flag emoji
    uni = "日本語 中文 한국어 مرحبا שלום 🐱🚀👨‍👩‍👧‍👦🇳🇬"
    assert sanitize_prose(uni) == uni
    assert sanitize_inline(uni) == uni
    assert escape_cell(uni) == uni

    # Randomized property test: no terminal control sequences ever survive
    rng = random.Random(42)
    tokens = list(string.printable) + [
        "\x00", "\x07", "\x08", "\x1b", "\x1b[31m", "\x1b]52;c;x\x07",
        "\x1bPfoo\x1b\\", "\x9b31m", "\x9d0;t\x9c", "\x7f", "\x85",
        "\r", "\n", "\u202e", "\u2066", "日", "مرحبا", "🐱", "|", "_x001B_",
    ]
    for _ in range(300):
        raw = decode_ooxml_escapes(
            "".join(rng.choices(tokens, k=rng.randint(1, 50)))
        )
        for fn, allow_nl in (
            (sanitize_prose, True),
            (sanitize_inline, False),
            (escape_cell, False),
        ):
            cleaned = fn(raw)
            assert "\x1b" not in cleaned
            assert "\r" not in cleaned
            assert "\x00" not in cleaned
            assert "\x9b" not in cleaned
            assert "\u202e" not in cleaned
            if not allow_nl:
                assert "\n" not in cleaned
            for ch in cleaned:
                cp = ord(ch)
                if cp < 32:
                    assert allow_nl and ch in ("\n", "\t")
                assert not (0x7F <= cp <= 0x9F)


def test_xlsx_fast_path_rejects_malformed_xml_and_row_element_bombs(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import officecat.readers.xlsx as xlsx

    # 1. Duplicate attributes and illegal XML control chars must still exit 3.
    dup_attr = tmp_path / "dup_attr.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        dup_attr,
        "xl/worksheets/sheet1.xml",
        b'<?xml version="1.0"?><worksheet '
        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1" r="B1"><v>1</v></c></row>'
        b"</sheetData></worksheet>",
    )
    with pytest.raises(SystemExit) as exc:
        convert(dup_attr, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    ctrl_xml = tmp_path / "ctrl_char.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        ctrl_xml,
        "xl/worksheets/sheet1.xml",
        b'<?xml version="1.0"?><worksheet '
        b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>bad\x01</t>'
        b"</is></c></row></sheetData></worksheet>",
    )
    with pytest.raises(SystemExit) as exc:
        convert(ctrl_xml, sheet="1")
    assert exc.value.code == 3
    assert "corrupt" in capsys.readouterr().err.lower()

    # 2. Row element bomb exceeding MAX_ROW_ELEMENTS is rejected safely.
    monkeypatch.setattr(xlsx, "MAX_ROW_ELEMENTS", 50)
    many_cells = '<c r="A1" s="1"/>' * 80
    row_bomb = tmp_path / "row_elems.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        row_bomb,
        "xl/worksheets/sheet1.xml",
        (
            '<?xml version="1.0"?><worksheet '
            'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData><row r="1">{many_cells}</row></sheetData></worksheet>'
        ).encode("utf-8"),
    )
    with pytest.raises(SystemExit) as exc:
        convert(row_bomb, sheet="1")
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err
    assert "element count" in err


def test_streamed_xml_unknown_element_bombs_rejected(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import officecat.readers._ooxml as ooxml

    monkeypatch.setattr(ooxml, "MAX_UNKNOWN_XML_ELEMENTS", 200)
    junk = "<x/>" * 400
    xl_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    # 1. Unknown elements before <sheetData>
    p_before = tmp_path / "elem_before_sd.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        p_before,
        "xl/worksheets/sheet1.xml",
        f'<?xml version="1.0"?><worksheet xmlns="{xl_ns}">'
        f"{junk}<sheetData/></worksheet>".encode(),
    )
    with pytest.raises(SystemExit) as exc:
        convert(p_before, sheet="1")
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err and "element count" in err

    # 2. Unknown non-<row> children inside <sheetData>
    p_in_sd = tmp_path / "elem_in_sd.xlsx"
    _replace_zip_member(
        FIXTURES / "sample.xlsx",
        p_in_sd,
        "xl/worksheets/sheet1.xml",
        f'<?xml version="1.0"?><worksheet xmlns="{xl_ns}">'
        f"<sheetData>{junk}</sheetData></worksheet>".encode(),
    )
    with pytest.raises(SystemExit) as exc:
        convert(p_in_sd, sheet="1")
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err and "element count" in err

    # 3. Unknown non-<si> children inside <sst> (both eager and deferred SST loaders)
    import officecat.readers.xlsx as xlsx

    p_sst = tmp_path / "elem_in_sst.xlsx"
    with zipfile.ZipFile(FIXTURES / "sample.xlsx", "r") as zin, zipfile.ZipFile(
        p_sst, "w"
    ) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(
                    item.filename,
                    f'<?xml version="1.0"?><worksheet xmlns="{xl_ns}">'
                    '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c>'
                    "</row></sheetData></worksheet>",
                )
            elif item.filename != "xl/sharedStrings.xml":
                zout.writestr(item, zin.read(item.filename))
        zout.writestr(
            "xl/sharedStrings.xml",
            f'<?xml version="1.0"?><sst xmlns="{xl_ns}">'
            f"{junk}<si><t>a</t></si></sst>",
        )
    # Eager SST cache path
    with pytest.raises(SystemExit) as exc:
        convert(p_sst, sheet="1")
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err and "element count" in err

    # Deferred _load_needed_shared_strings_iterparse path
    with monkeypatch.context() as mp:
        mp.setattr(xlsx, "_EAGER_SST_MAX_BYTES", 0)
        with pytest.raises(SystemExit) as exc:
            convert(p_sst, sheet="1")
        assert exc.value.code == 3
        err = capsys.readouterr().err.lower()
        assert "rejected for safety" in err and "element count" in err

    # 4. Unknown elements in streamed word/document.xml (before and inside body)
    for name, body_xml in (
        (
            "docx_before_body.docx",
            f'<?xml version="1.0"?><w:document xmlns:w="{w_ns}">'
            f"{junk}<w:body><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:body>"
            "</w:document>",
        ),
        (
            "docx_in_body.docx",
            f'<?xml version="1.0"?><w:document xmlns:w="{w_ns}">'
            f"<w:body>{junk}<w:p><w:r><w:t>hi</w:t></w:r></w:p></w:body>"
            "</w:document>",
        ),
    ):
        p_doc = tmp_path / name
        _replace_zip_member(
            FIXTURES / "sample.docx", p_doc, "word/document.xml", body_xml.encode()
        )
        with pytest.raises(SystemExit) as exc:
            convert(p_doc)
        assert exc.value.code == 3
        err = capsys.readouterr().err.lower()
        assert "rejected for safety" in err and "element count" in err

    # 5. Unknown elements in streamed word/styles.xml
    p_styles = tmp_path / "docx_styles_elems.docx"
    _replace_zip_member(
        FIXTURES / "sample.docx",
        p_styles,
        "word/styles.xml",
        f'<?xml version="1.0"?><w:styles xmlns:w="{w_ns}">'
        f"{junk}</w:styles>".encode(),
    )
    with pytest.raises(SystemExit) as exc:
        convert(p_styles)
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err and "element count" in err


def test_docx_table_cap_allows_big_tables_and_rejects_bombs(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import officecat.readers._ooxml as ooxml

    # A table is held in memory until it ends, so it has its own cap, well
    # above the cap for skipped elements.
    # The fixture's styles.xml alone has about 9,000 elements.
    monkeypatch.setattr(ooxml, "MAX_UNKNOWN_XML_ELEMENTS", 10_000)
    monkeypatch.setattr(ooxml, "MAX_DOCX_TABLE_ELEMENTS", 50_000)
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def table(rows: int) -> str:
        cell = "<w:tc><w:p><w:r><w:t>{}</w:t></w:r></w:p></w:tc>"
        return "<w:tbl>" + "".join(
            "<w:tr>" + "".join(cell.format(r * 6 + c) for c in range(6)) + "</w:tr>"
            for r in range(rows)
        ) + "</w:tbl>"

    def docx(name: str, body: str) -> Path:
        path = tmp_path / name
        _replace_zip_member(
            FIXTURES / "sample.docx",
            path,
            "word/document.xml",
            f'<?xml version="1.0"?><w:document xmlns:w="{w_ns}">'
            f"<w:body>{body}</w:body></w:document>".encode(),
        )
        return path

    # 1000 rows of 6 cells is 25,001 elements: over twice the skipped-element cap,
    # under the table cap. Two such tables in a row are fine too, since the
    # count starts again at each top-level table.
    md = convert(docx("two_tables.docx", table(1000) + table(1000)))
    assert md.count("| 5999 |") == 2

    # 2100 rows is 52,501 elements, over the table cap.
    with pytest.raises(SystemExit) as exc:
        convert(docx("big_table.docx", table(2100)))
    assert exc.value.code == 3
    err = capsys.readouterr().err.lower()
    assert "rejected for safety" in err and "element count" in err

    # Tiny junk elements inside a table count the same way.
    with pytest.raises(SystemExit) as exc:
        convert(docx("junk_table.docx", "<w:tbl>" + "<x/>" * 50_100 + "</w:tbl>"))
    assert exc.value.code == 3


def test_pptx_element_cap_is_per_part_not_per_deck(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from pptx.util import Inches

    import officecat.readers._ooxml as ooxml

    prs = Presentation()
    for s in range(40):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for b in range(10):
            box = slide.shapes.add_textbox(Inches(0), Inches(b), Inches(4), Inches(1))
            box.text_frame.text = f"slide {s} box {b}"
    deck = tmp_path / "big_deck.pptx"
    prs.save(str(deck))

    def elements(data: bytes) -> int:
        return data.count(b"<") - data.count(b"</") - data.count(b"<?")

    with zipfile.ZipFile(deck) as z:
        counts = {
            n: elements(z.read(n)) for n in z.namelist() if n.endswith(".xml")
        }
    per_part = max(counts.values())
    slides = sum(v for n, v in counts.items() if n.startswith("ppt/slides/slide"))
    # Every part fits under the cap, but the deck as a whole is far over it.
    assert slides > 5 * per_part
    monkeypatch.setattr(ooxml, "MAX_PARSE_XML_ELEMENTS", per_part)

    md = convert(deck)
    assert "slide 39 box 9" in md
