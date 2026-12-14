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
