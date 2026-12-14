"""Seeded differential tests: XLSX fast path vs forced ET.iterparse."""

from __future__ import annotations

import contextlib
import io
import random
import traceback
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest

from officecat.readers import xlsx
from officecat.readers._sanitize import col_letter

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_X14NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

_CT = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" '
    'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/worksheets/sheet2.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/sharedStrings.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.sharedStrings+xml"/>'
    '<Override PartName="/xl/styles.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.styles+xml"/>'
    "</Types>"
)
_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<Relationships xmlns='
    '"http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    f'Type="{_RNS}/officeDocument" Target="xl/workbook.xml"/>'
    "</Relationships>"
)
_WB_RELS = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<Relationships xmlns='
    '"http://schemas.openxmlformats.org/package/2006/relationships">'
    f'<Relationship Id="rId1" Type="{_RNS}/worksheet" '
    'Target="worksheets/sheet1.xml"/>'
    f'<Relationship Id="rId2" Type="{_RNS}/worksheet" '
    'Target="worksheets/sheet2.xml"/>'
    f'<Relationship Id="rId3" Type="{_RNS}/sharedStrings" '
    'Target="sharedStrings.xml"/>'
    f'<Relationship Id="rId4" Type="{_RNS}/styles" Target="styles.xml"/>'
    "</Relationships>"
)
_STYLES = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    f'<styleSheet xmlns="{_NS}">'
    '<numFmts count="2"><numFmt numFmtId="164" formatCode="0.00"/>'
    '<numFmt numFmtId="165" formatCode="hh:mm:ss.000"/></numFmts>'
    '<cellXfs count="6"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="22"/>'
    '<xf numFmtId="20"/><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs>'
    "</styleSheet>"
)

_TEXTS = [
    "a", "hello", "x y", "  lead", "trail  ", "pipe|bar", "uni \u00e9 \u00fc",
    "\u4e2d\u6587\u5b57\u7b26", "emoji \U0001f600\U0001f44d\U0001f3fd", "a>b",
    'q"uote', "it's", "_x000D_", "x_x0041_y", "_x00", "multi\nline",
    "tab\tin", "", " ", "1", "0.50", "TRUE", "#DIV/0!", "a/b",
    "\u200b", "\u202e", "\ufeff", "\u2135", "\U0001d518",
]
_ENT_TEXTS = [
    "a&amp;b", "&lt;tag&gt;", "&#x41;&#66;", "&quot;q&apos;",
    "x&#10;y", "&#x1F600;",
]
_NUMS = [
    "0", "1", "-1", "10", "1.5", "1.50", "100.00", "0.1", "0.10", "0.05",
    "-0.5", "-0", "+5", " 5", "5 ", "1e5", "1E-5", "1.0E+20", "123456789012",
    "1234567890123", "123456789012.125", "0.123456789012", "12.0", "007",
    "3.14159265358979", "NaN", "inf", "-1.5e-300", "44927", "44927.5", "60",
    "0.999999999", "1.000", "abc", "", "  ", "1\n", "99999999999999999999",
]
_SERIALS = [
    "0", "1", "59", "60", "61", "44927.25", "44927.5000058",
    "0.5", "2958465", "2958466", "-1", "1e308",
]
_FLAGS: list[dict[str, Any]] = [
    {},
    {"show_all": True},
    {"head": 5},
    {"headers": 0},
    {"headers": 3, "show_all": True},
]


def _workbook_xml(date1904: bool) -> str:
    pr = '<workbookPr date1904="1"/>' if date1904 else ""
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<workbook xmlns="{_NS}" xmlns:r="{_RNS}">{pr}<sheets>'
        '<sheet name="S1" sheetId="1" r:id="rId1"/>'
        '<sheet name="S2" sheetId="2" r:id="rId2"/>'
        "</sheets></workbook>"
    )


class _SheetGen:
    def __init__(self, rnd: random.Random) -> None:
        self.r = rnd
        self.x14 = rnd.random() < 0.6
        self.ws = rnd.choice(["", "", "", "\n", "\r\n", " ", "\n  ", "\t"])

    def sp(self) -> str:
        if self.r.random() < 0.7:
            return self.ws
        return self.r.choice(["", " ", "\n", "\r\n"])

    def attr(self, k: str, v: str) -> str:
        r = self.r.random()
        if r < 0.9:
            return f' {k}="{v}"'
        if r < 0.95:
            return f" {k}='{v}'"
        return self.r.choice([f' {k} = "{v}"', f'\n{k}="{v}"', f'\t{k}="{v}"'])

    def text(self) -> str:
        r = self.r.random()
        if r < 0.1:
            return self.r.choice(_ENT_TEXTS)
        if r < 0.102:
            return "ok]]>no"
        t = self.r.choice(_TEXTS)
        t = t.replace("&", "&amp;").replace("<", "&lt;")
        if self.r.random() < 0.05:
            t = t.replace(">", "&gt;")
        return t

    def tval(self) -> str:
        sp = ' xml:space="preserve"' if self.r.random() < 0.3 else ""
        txt = self.text()
        if txt == "" and self.r.random() < 0.5:
            return f"<t{sp}/>"
        return f"<t{sp}>{txt}</t>"

    def is_elem(self) -> str:
        r = self.r.random()
        if r < 0.6:
            return f"<is>{self.tval()}</is>"
        if r < 0.8:
            runs = "".join(
                f"<r>{'<rPr><b/></rPr>' if self.r.random() < 0.5 else ''}"
                f"{self.tval()}</r>"
                for _ in range(self.r.randint(1, 3))
            )
            return f"<is>{runs}</is>"
        if r < 0.9:
            return f'<is>{self.tval()}<rPh sb="0" eb="1"><t>\u3075\u308a</t></rPh></is>'
        return f"<is>{self.sp()}{self.tval()}{self.sp()}</is>"

    def cell(
        self,
        ref: str | None,
        homog: tuple[str, str | None, str | None] | None = None,
    ) -> str:
        r = self.r
        if homog is not None:
            t, s, fkind = homog
        else:
            t = r.choice(
                ["", "", "", "n", "s", "s", "str", "inlineStr", "b", "e", "d", "bogus"]
            )
            s = r.choice([None, None, None, "0", "1", "2", "3", "4", "5", "99", "x"])
            fkind = None
        attrs = ""
        parts: list[tuple[str, str]] = []
        if ref is not None:
            parts.append(("r", ref))
        if s is not None:
            parts.append(("s", s))
        if t:
            parts.append(("t", t))
        if homog is None:
            r.shuffle(parts)
            if r.random() < 0.002 and self.x14:
                parts.append(("x14ac:foo", "1"))
            if r.random() < 0.0005:
                parts.append(("zz:foo", "1"))
            if r.random() < 0.0005 and parts:
                parts.append(parts[0])
        for k, v in parts:
            attrs += self.attr(k, v) if homog is None else f' {k}="{v}"'
        if homog is not None:
            if t == "s":
                v = str(r.randint(0, 12))
            elif t == "inlineStr":
                txt = r.choice(["a", "bb", "x y", "pipe|z", "\u00e9"])
                return f"<c{attrs}><is><t>{txt}</t></is></c>"
            elif t == "str":
                v = r.choice(["a", "bb", "pipe|z"])
            else:
                v = r.choice(
                    ["0", "1", "15", "1.5", "2.50", "100.00", "-3", "0.10", "1e3"]
                )
            fpart = ""
            if fkind == "expr":
                fpart = "<f>SUM(A1:B1)</f>"
            elif fkind == "shared":
                fpart = '<f t="shared" si="0"/>'
            return f"<c{attrs}>{fpart}<v>{v}</v></c>"

        body = ""
        rr = r.random()
        if t == "inlineStr" and rr < 0.8:
            body = self.is_elem()
            if r.random() < 0.1:
                body += "<v>7</v>"
        else:
            if t == "s":
                v = r.choice([str(r.randint(0, 14)), "-1", "999", "x", "", " 2 "])
            elif t in ("str", "e", "d"):
                v = (
                    self.text()
                    if t != "d"
                    else r.choice(["2024-01-02", "2024-01-02T03:04:05", "x"])
                )
            elif t == "b":
                v = r.choice(["0", "1", "true", "false", "2", ""])
            elif s in ("1", "2", "3", "5"):
                v = r.choice(_SERIALS + _NUMS)
            else:
                v = r.choice(_NUMS)
            vr = r.random()
            if vr < 0.05:
                body = "<v/>"
            elif vr < 0.1:
                body = f"<v>{self.sp()}{v}{self.sp()}</v>"
            else:
                body = f"<v>{v}</v>"
            fr = r.random()
            if fr < 0.1:
                body = f"<f>SUM(A1:B2)</f>{body}"
            elif fr < 0.13:
                body = f'<f t="shared" si="0"/>{body}'
            elif fr < 0.15:
                body = "<f>A1&amp;B1</f>"
        if r.random() < 0.03:
            body += '<extLst><ext uri="x"/></extLst>'
        if r.random() < 0.1 and not body:
            return f"<c{attrs}/>"
        if r.random() < 0.05:
            return f"<c{attrs}{self.sp()}/>"
        return f"<c{attrs}>{body}</c>"

    def row(
        self,
        rnum: int,
        ncols: int,
        mode: str,
        homog: list[tuple[str, str | None, str | None]] | None,
    ) -> str:
        r = self.r
        rattrs: list[tuple[str, str]] = []
        rr = r.random()
        if mode != "nor":
            if rr < 0.9:
                rattrs.append(("r", str(rnum)))
            elif rr < 0.93:
                rattrs.append(
                    ("r", str(r.choice([1, rnum - 1, rnum + 5, 1048577, 99999999999])))
                )
            elif rr < 0.95:
                rattrs.append(("r", "x"))
        if r.random() < 0.3:
            rattrs.append(("spans", f"1:{ncols}"))
        if r.random() < 0.1:
            rattrs.append(("hidden", "1"))
        if r.random() < 0.2 and self.x14:
            rattrs.append(("x14ac:dyDescent", "0.25"))
        if r.random() < 0.1:
            rattrs.extend([("ht", "20"), ("customHeight", "1")])
        if homog is None:
            r.shuffle(rattrs)
        a = "".join(
            self.attr(k, v) if homog is None else f' {k}="{v}"' for k, v in rattrs
        )
        if r.random() < 0.03 and homog is None:
            return f"<row{a}/>"
        cells: list[str] = []
        if homog is not None:
            for ci, h in enumerate(homog):
                cells.append(self.cell(f"{col_letter(ci)}{rnum}", h))
        else:
            cols = list(range(ncols))
            if r.random() < 0.3:
                pool = max(ncols * 3, 1)
                cols = sorted(r.sample(range(pool), min(ncols, pool)))
            if r.random() < 0.05:
                r.shuffle(cols)
            refmode = r.random()
            for ci in cols:
                if refmode < 0.8:
                    ref: str | None = f"{col_letter(ci)}{rnum}"
                elif refmode < 0.88:
                    ref = None
                elif refmode < 0.92:
                    ref = f"{col_letter(ci).lower()}{rnum}"
                elif refmode < 0.96:
                    ref = f"{col_letter(ci)}{r.choice([rnum, rnum + 1, 1])}"
                else:
                    ref = r.choice(["A", "1", "", "$A$1", "XFE1", "AAAAAAA1"])
                cells.append(self.cell(ref))
        sep = self.ws if homog is not None else ""
        inner = "".join(sep + c if homog is not None else self.sp() + c for c in cells)
        if r.random() < 0.003 and homog is None:
            inner += "<!-- c -->"
        if r.random() < 0.002 and homog is None:
            inner += "<?pi x?>"
        return f"<row{a}>{inner}{self.sp()}</row>"

    def blank_row(self, rnum: int, ncols: int) -> str:
        cells = "".join(f'<c r="{col_letter(i)}{rnum}" s="1"/>' for i in range(ncols))
        return f'<row r="{rnum}" spans="1:{ncols}">{cells}</row>'

    def sheet(self) -> str:
        r = self.r
        rows: list[str] = []
        rnum = 0
        for _ in range(r.randint(1, 5)):
            kind = r.random()
            if kind < 0.35:
                ncols = r.randint(1, 7)
                homog: list[tuple[str, str | None, str | None]] = []
                for _c in range(ncols):
                    t = r.choice(["", "n", "s", "str", "inlineStr", ""])
                    s = r.choice([None, None, "0", "4", "1"])
                    fk = (
                        r.choice([None, None, "expr", "shared"])
                        if t in ("", "n", "str")
                        else None
                    )
                    homog.append((t, s, fk))
                for _i in range(r.randint(10, 45)):
                    rnum += 1
                    if r.random() < 0.03:
                        rows.append(self.row(rnum, ncols + r.randint(0, 2), "r", None))
                    else:
                        rows.append(self.row(rnum, ncols, "r", homog))
            elif kind < 0.5:
                ncols = r.randint(1, 4)
                for _i in range(r.choice([3, 5, 11, 12, 25])):
                    rnum += 1
                    rows.append(self.blank_row(rnum, ncols))
            elif kind < 0.55:
                rnum += r.choice([5, 11, 50, 1000])
            else:
                for _i in range(r.randint(1, 10)):
                    rnum += 1
                    rows.append(
                        self.row(
                            rnum,
                            r.randint(0, 8),
                            r.choice(["r", "r", "r", "nor"]),
                            None,
                        )
                    )
        pre = ""
        if r.random() < 0.1:
            pre += '<dimension ref="A1:C3"/>'
        if r.random() < 0.05:
            pre += '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
        if r.random() < 0.03:
            pre += "<!-- hi -->"
        xmldecl = r.choice(
            [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n',
                "",
                "<?xml version='1.0' encoding='utf-8'?>",
            ]
        )
        nsdecl = f' xmlns="{_NS}" xmlns:r="{_RNS}"'
        if self.x14:
            nsdecl += f' xmlns:x14ac="{_X14NS}"'
        body = self.ws.join(rows)
        post = (
            '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>'
            if r.random() < 0.1
            else ""
        )
        return (
            f"{xmldecl}<worksheet{nsdecl}>{pre}<sheetData>{self.ws}{body}{self.ws}"
            f"</sheetData>{post}</worksheet>"
        )

    def sst(self) -> str:
        items: list[str] = []
        for _ in range(self.r.randint(0, 14)):
            rr = self.r.random()
            if rr < 0.6:
                items.append(f"<si>{self.tval()}</si>")
            elif rr < 0.8:
                items.append(
                    f"<si><r><t>{self.text()}</t></r>"
                    f'<r><rPr/><t xml:space="preserve"> {self.text()}</t></r></si>'
                )
            elif rr < 0.9:
                items.append(f"<si>{self.tval()}<rPh><t>ph</t></rPh></si>")
            else:
                items.append(f"<si>{self.sp()}{self.tval()}{self.sp()}</si>")
        return (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<sst xmlns="{_NS}" count="{len(items)}" uniqueCount="{len(items)}">'
            f"{self.ws.join(items)}</sst>"
        )


def _mutate(rnd: random.Random, s: str) -> str:
    b = list(s)
    for _ in range(rnd.randint(1, 3)):
        if not b:
            break
        i = rnd.randrange(len(b))
        op = rnd.random()
        if op < 0.3:
            del b[i]
        elif op < 0.6:
            b.insert(
                i,
                rnd.choice(
                    [
                        "<", ">", "&", '"', "'", "/",
                        "</c>", "<v>", "<row>", "\x01", "]]>",
                    ]
                ),
            )
        else:
            b[i] = rnd.choice(["<", ">", '"', " ", "x", "=", "/"])
    return "".join(b)


def _build_xlsx(
    path: Path,
    sheet1: str,
    sheet2: str,
    sst: str,
    date1904: bool,
    bom: bool,
) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _CT)
        z.writestr("_rels/.rels", _ROOT_RELS)
        z.writestr("xl/workbook.xml", _workbook_xml(date1904))
        z.writestr("xl/_rels/workbook.xml.rels", _WB_RELS)
        z.writestr("xl/styles.xml", _STYLES)
        z.writestr("xl/sharedStrings.xml", sst.encode("utf-8"))
        prefix = b"\xef\xbb\xbf" if bom else b""
        z.writestr(
            "xl/worksheets/sheet1.xml",
            prefix + sheet1.encode("utf-8", "surrogatepass"),
        )
        z.writestr(
            "xl/worksheets/sheet2.xml",
            sheet2.encode("utf-8", "surrogatepass"),
        )


def _expat_ok(s: str) -> bool:
    try:
        ET.fromstring(s.encode("utf-8", "surrogatepass"))
        return True
    except ET.ParseError:
        return False


def _run_mode(
    path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *,
    force_iterparse: bool,
    chunk: int | None,
    flags: dict[str, Any],
) -> str:
    def _force_fb(*_a: object, **_k: object) -> object:
        raise xlsx._FallbackToIterparse

    err = io.StringIO()
    with monkeypatch.context() as mp:
        if force_iterparse:
            mp.setattr(xlsx, "_read_sheet_fast", _force_fb)
            mp.setattr(xlsx, "_load_needed_shared_strings_fast", _force_fb)
        if chunk is not None:
            mp.setattr(xlsx, "_FAST_READ_CHUNK", chunk)
        try:
            with contextlib.redirect_stderr(err):
                out = xlsx.to_markdown(path, **flags)
            return "OK\n" + out
        except SystemExit as e:
            return f"EXIT{e.code}:" + err.getvalue().strip()
        except Exception as e:  # noqa: BLE001
            return "EXC:" + "".join(traceback.format_exception_only(type(e), e))


def test_xlsx_fast_path_differential_seeded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Compare fast path vs forced iterparse across seeded sheets and chunk splits."""
    target = tmp_path / "diff_case.xlsx"
    valid_checked = 0

    for seed in range(80):
        rnd = random.Random(seed)
        gen = _SheetGen(rnd)
        s1 = gen.sheet()
        s2 = _SheetGen(rnd).sheet() if rnd.random() < 0.3 else gen.sheet()
        sst = gen.sst()
        if rnd.random() < 0.2:
            s1 = _mutate(rnd, s1)
        _build_xlsx(
            target,
            s1,
            s2,
            sst,
            date1904=(rnd.random() < 0.2),
            bom=(rnd.random() < 0.1),
        )
        good = _expat_ok(s1) and _expat_ok(s2) and _expat_ok(sst)
        hdr = s1.find("<sheetData")
        chunks: list[int | None] = [None]
        if hdr > 0:
            chunks.append(hdr + 20 + rnd.randint(0, 400))
            chunks.append(hdr + 20 + rnd.randint(0, 40))

        for flags in _FLAGS:
            ref = _run_mode(
                target,
                monkeypatch,
                force_iterparse=True,
                chunk=None,
                flags=flags,
            )
            assert not ref.startswith("EXC:"), f"seed={seed} flags={flags}: {ref}"
            for ch in chunks:
                got = _run_mode(
                    target,
                    monkeypatch,
                    force_iterparse=False,
                    chunk=ch,
                    flags=flags,
                )
                assert not got.startswith("EXC:"), (
                    f"seed={seed} flags={flags} chunk={ch}: {got}"
                )
                if good:
                    assert got == ref, (
                        f"Mismatch on valid XML: seed={seed} flags={flags} chunk={ch}"
                    )
                    valid_checked += 1

    assert valid_checked > 500
