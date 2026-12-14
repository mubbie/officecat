"""Tests for the officecat CLI entry point and options."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch

import pytest

from officecat import __version__
from officecat.cli import cli_entry

FIXTURES = Path(__file__).parent / "fixtures"


def _run_cli(
    argv: list[str],
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> tuple[int, str, str]:
    monkeypatch.setattr(sys, "argv", ["officecat", *argv])
    exit_code = 0
    try:
        cli_entry()
    except SystemExit as exc:
        exit_code = int(exc.code) if isinstance(exc.code, int) else 1
    captured = capsys.readouterr()
    return exit_code, captured.out, captured.err


def test_cli_version(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    code, out, _ = _run_cli(["--version"], monkeypatch, capsys)
    assert code == 0
    assert f"officecat {__version__}" in out


def test_cli_routing_variants(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    sample = str(FIXTURES / "sample.csv")

    # Bare file arg
    code1, out1, _ = _run_cli([sample, "--plain"], monkeypatch, capsys)
    assert code1 == 0
    assert "| Alice |" in out1

    # Option before file arg
    code2, out2, _ = _run_cli(["--plain", sample], monkeypatch, capsys)
    assert code2 == 0
    assert out2 == out1

    # Explicit `view` subcommand
    code3, out3, _ = _run_cli(["view", sample, "--plain"], monkeypatch, capsys)
    assert code3 == 0
    assert out3 == out1


def test_cli_head_consistent_in_plain_and_json(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    sample = str(FIXTURES / "sample.csv")

    code_p, out_p, _ = _run_cli([sample, "--plain", "--head", "3"], monkeypatch, capsys)
    assert code_p == 0
    assert len(out_p.splitlines()) == 3

    code_j, out_j, _ = _run_cli([sample, "--json", "--head", "3"], monkeypatch, capsys)
    assert code_j == 0
    payload = json.loads(out_j)
    assert payload["source"] == sample
    assert len(payload["markdown"].splitlines()) == 3


def test_cli_empty_document_json_is_valid_json(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    empty_docx = str(FIXTURES / "empty.docx")

    code, out, _ = _run_cli([empty_docx, "--json"], monkeypatch, capsys)
    assert code == 0
    payload = json.loads(out)
    assert payload == {"source": empty_docx, "markdown": ""}


def test_cli_validation_errors(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    sample_csv = str(FIXTURES / "sample.csv")

    # Mutually exclusive flags
    code, _, err = _run_cli([sample_csv, "--plain", "--json"], monkeypatch, capsys)
    assert code == 1
    assert "mutually exclusive" in err

    # Missing file
    code, _, err = _run_cli([str(tmp_path / "missing.csv")], monkeypatch, capsys)
    assert code == 1
    assert "not found" in err

    # Directory path
    dir_path = tmp_path / "folder.csv"
    dir_path.mkdir()
    code, _, err = _run_cli([str(dir_path), "--plain"], monkeypatch, capsys)
    assert code == 1
    assert "not a file" in err

    # --sheet rejected on CSV
    code, _, err = _run_cli(
        [sample_csv, "--sheet", "Sheet1", "--plain"], monkeypatch, capsys
    )
    assert code == 1
    assert "--sheet is only valid for xlsx files" in err

    # Invalid --head
    code, _, err = _run_cli([sample_csv, "--head", "0", "--plain"], monkeypatch, capsys)
    assert code == 1
    assert "--head must be a positive integer" in err

    # Invalid --headers
    code, _, err = _run_cli(
        [sample_csv, "--headers", "-1", "--plain"], monkeypatch, capsys
    )
    assert code == 1
    assert "--headers must be 0 or greater" in err


def test_cli_update_distinguishes_upgraded_vs_up_to_date(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    # Upgraded even though dependencies say "Requirement already satisfied"
    pip_upgraded = subprocess.CompletedProcess(
        args=[],
        returncode=0,
        stdout=(
            "Requirement already satisfied: typer>=0.9\n"
            "Successfully installed officecat-9.9.9\n"
        ),
        stderr="",
    )
    ver_check = subprocess.CompletedProcess(
        args=[], returncode=0, stdout="9.9.9\n", stderr=""
    )
    with patch("subprocess.run", side_effect=[pip_upgraded, ver_check]):
        code, _, err = _run_cli(["update"], monkeypatch, capsys)
    assert code == 0
    assert f"Updated: {__version__} -> 9.9.9" in err

    # Already up to date
    pip_noop = subprocess.CompletedProcess(
        args=[],
        returncode=0,
        stdout="Requirement already satisfied: officecat\n",
        stderr="",
    )
    with patch("subprocess.run", return_value=pip_noop):
        code, _, err = _run_cli(["update"], monkeypatch, capsys)
    assert code == 0
    assert f"Already up to date ({__version__})." in err


def test_cli_update_timeout_missing_pip_and_rich_brackets(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    # Timeout should exit cleanly with code 1
    with patch(
        "subprocess.run",
        side_effect=subprocess.TimeoutExpired(cmd=["pip"], timeout=120),
    ):
        code, _, err = _run_cli(["update"], monkeypatch, capsys)
    assert code == 1
    assert "timed out" in err.lower()

    # Missing pip + Rich brackets in stderr should not crash and should print hint
    pip_missing = subprocess.CompletedProcess(
        args=[],
        returncode=1,
        stdout="",
        stderr="[notice] /usr/bin/python: No module named pip [/]",
    )
    with patch("subprocess.run", return_value=pip_missing):
        code, _, err = _run_cli(["update"], monkeypatch, capsys)
    assert code == 1
    assert "No module named pip" in err
    assert "uv tool upgrade" in err


def test_cli_json_valid_for_every_supported_format(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    for name in (
        "sample.csv",
        "sample.tsv",
        "sample.xlsx",
        "sample.docx",
        "sample.pptx",
        "empty.docx",
        "empty.pptx",
        "empty.xlsx",
    ):
        target = str(FIXTURES / name)
        code, out, _ = _run_cli([target, "--json"], monkeypatch, capsys)
        assert code == 0, f"{name} failed"
        payload = json.loads(out)
        assert payload["source"] == target
        assert isinstance(payload["markdown"], str)


def test_non_utf8_stdout_never_crashes_plain_rich_or_json(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import io

    from officecat.renderers import json_ as _json
    from officecat.renderers import plain as _plain
    from officecat.renderers import rich as _rich

    uni_md = "# 日本語 مرحبا 🐱\n\n| Col | Val |\n| --- | --- |\n| CJK | 中文 |\n"

    for enc in ("ascii", "cp1252"):
        for fn in (
            lambda: _plain.render(uni_md),
            lambda: _plain.render_stream(iter(uni_md.splitlines())),
            lambda: _rich.render(uni_md),
            lambda: _json.render("demo.docx", uni_md),
        ):
            raw = io.BytesIO()
            wrapper = io.TextIOWrapper(raw, encoding=enc, errors="strict")
            monkeypatch.setattr(sys, "stdout", wrapper)
            fn()
            wrapper.flush()
            assert len(raw.getvalue()) > 0


def test_cli_broken_pipe_exits_zero_cleanly(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sample = str(FIXTURES / "sample.csv")
    monkeypatch.setattr(sys, "argv", ["officecat", sample, "--plain"])
    with patch(
        "officecat.renderers.plain.render_stream", side_effect=BrokenPipeError
    ):
        with pytest.raises(SystemExit) as exc:
            cli_entry()
    assert exc.value.code == 0


def test_cli_tui_guardrail_caps_large_csv_without_loading_all(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    big_csv = tmp_path / "big.csv"
    lines = ["id,val"] + [f"{i},row{i}" for i in range(2500)]
    big_csv.write_text("\n".join(lines) + "\n", encoding="utf-8")

    captured: dict[str, str] = {}

    def _fake_run(self) -> None:
        captured["markdown"] = self._markdown

    monkeypatch.setattr(sys, "argv", ["officecat", str(big_csv), "--tui", "--all"])
    with patch("officecat.tui.app.OfficeCatApp.run", _fake_run):
        cli_entry()

    md = captured["markdown"]
    assert "TUI limited to first 1000 lines." in md
    assert len(md.splitlines()) <= 1005


def test_cli_double_dash_and_equals_flags(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    dash_file = tmp_path / "-weird.csv"
    dash_file.write_text("A,B\n1,2\n3,4\n", encoding="utf-8")
    code, out, _ = _run_cli(
        ["--plain", "--head=3", "--", str(dash_file)], monkeypatch, capsys
    )
    assert code == 0
    assert len(out.splitlines()) == 3
    assert "| 1 | 2 |" in out


def test_cli_fast_path_rejects_non_ascii_digits_like_typer(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    from officecat.cli import _try_fast_view

    sample = str(FIXTURES / "sample.csv")
    # Arabic-Indic '٥' and fullwidth '５' must not be accepted on the fast path
    for digit in ("\u0665", "\uff15"):
        assert _try_fast_view([sample, "--plain", "--head", digit]) is False
        code, _, _ = _run_cli(
            [sample, "--plain", "--head", digit], monkeypatch, capsys
        )
        assert code == 2
