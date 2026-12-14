"""CLI entry point — read and render pipeline."""

from __future__ import annotations

import os
import re
import sys
from pathlib import Path
from typing import Annotated, Any, Optional

from officecat import __version__

TUI_TABLE_LINE_CAP = 1000
TUI_DOC_LINE_CAP = 2000
UPDATE_TIMEOUT_SECONDS = 120
VERSION_CHECK_TIMEOUT_SECONDS = 15

_ASCII_INT_RE = re.compile(r"[+-]?[0-9]+")

_APP: Any = None
typer: Any = None


def _get_app() -> Any:
    """Lazily construct the Typer CLI app to keep startup fast."""
    global _APP, typer
    if _APP is not None:
        return _APP

    import typer as _typer

    typer = _typer

    app = typer.Typer(
        add_completion=False,
        invoke_without_command=True,
        no_args_is_help=True,
        epilog=(
            "Examples: officecat report.docx | officecat data.xlsx --sheet 2 | "
            "officecat deck.pptx --slide 1. "
            "Run 'officecat view --help' for all viewing flags."
        ),
    )

    @app.callback()
    def main(
        ctx: typer.Context,
        version: Annotated[
            Optional[bool],
            typer.Option("--version", "-v", help="Show version."),
        ] = None,
    ) -> None:
        """View Office files in the terminal."""
        if version:
            print(f"officecat {__version__}")
            raise typer.Exit()

    @app.command(hidden=True)
    def view(
        file: Annotated[Path, typer.Argument(help="File to view.")],
        tui: Annotated[
            bool, typer.Option("--tui", "-t", help="Interactive viewer.")
        ] = False,
        plain: Annotated[
            bool, typer.Option("--plain", "-p", help="Raw markdown, no colors.")
        ] = False,
        json: Annotated[
            bool, typer.Option("--json", "-j", help="JSON output.")
        ] = False,
        head: Annotated[
            Optional[int],
            typer.Option("--head", "-n", help="Show first N lines."),
        ] = None,
        sheet: Annotated[
            Optional[str],
            typer.Option(
                "--sheet", "-s", help="Sheet by name or index (xlsx)."
            ),
        ] = None,
        slide: Annotated[
            Optional[int],
            typer.Option("--slide", help="Show only slide N (pptx)."),
        ] = None,
        headers: Annotated[
            int,
            typer.Option(
                "--headers", "-h", help="Row N as headers (default: 1)."
            ),
        ] = 1,
        show_all: Annotated[
            bool, typer.Option("--all", "-a", help="Disable the row cap.")
        ] = False,
    ) -> None:
        """View an Office file."""
        _view_file(
            file,
            tui=tui,
            plain=plain,
            json=json,
            head=head,
            sheet=sheet,
            slide=slide,
            headers=headers,
            show_all=show_all,
        )

    @app.command()
    def update() -> None:
        """Update officecat to the latest version."""
        _run_update()

    _APP = app
    return _APP


def __getattr__(name: str) -> Any:
    if name == "app":
        return _get_app()
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")


def _run_update() -> None:
    """Upgrade officecat via pip with timeouts and safe stderr output."""
    import subprocess

    import typer
    from rich.console import Console
    from rich.markup import escape

    console = Console(stderr=True)

    console.print(f"[dim]Current version: {__version__}[/dim]")
    console.print("[dim]Checking for updates...[/dim]")

    try:
        result = subprocess.run(
            [
                sys.executable,
                "-m",
                "pip",
                "install",
                "--upgrade",
                "officecat",
            ],
            capture_output=True,
            text=True,
            timeout=UPDATE_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired:
        console.print(
            f"[red]Update timed out after {UPDATE_TIMEOUT_SECONDS}s.[/red]"
        )
        raise typer.Exit(1)
    except Exception as e:
        console.print(f"[red]Update failed: {escape(str(e))}[/red]")
        raise typer.Exit(1)

    if result.returncode != 0:
        console.print("[red]Update failed:[/red]")
        if result.stderr:
            console.print(result.stderr.rstrip(), markup=False)
        if "no module named pip" in (result.stderr or "").lower():
            console.print(
                "[dim]pip is not available in this Python environment. "
                "If installed via uv or pipx, run 'uv tool upgrade officecat' "
                "or 'pipx upgrade officecat'.[/dim]"
            )
        raise typer.Exit(1)

    stdout_lower = (result.stdout or "").lower()
    if (
        "successfully installed" not in stdout_lower
        and "already satisfied" in stdout_lower
    ):
        console.print(f"[green]Already up to date ({__version__}).[/green]")
    else:
        try:
            ver_result = subprocess.run(
                [
                    sys.executable,
                    "-c",
                    "from officecat import __version__; print(__version__)",
                ],
                capture_output=True,
                text=True,
                timeout=VERSION_CHECK_TIMEOUT_SECONDS,
            )
            new_ver = (
                ver_result.stdout.strip()
                if ver_result.returncode == 0 and ver_result.stdout.strip()
                else "unknown"
            )
        except Exception:
            new_ver = "unknown"
        if new_ver == __version__:
            console.print(f"[green]Already up to date ({__version__}).[/green]")
        else:
            console.print(f"[green]Updated: {__version__} -> {new_ver}[/green]")


def _view_file(
    file: Path,
    *,
    tui: bool,
    plain: bool,
    json: bool,
    head: int | None,
    sheet: str | None,
    slide: int | None,
    headers: int,
    show_all: bool,
) -> None:
    """Core file viewing logic."""
    from officecat.readers._sanitize import sanitize_inline

    # ── Validate output flags ──
    output_flags = sum([tui, plain, json])
    if output_flags > 1:
        _error("--tui, --plain, and --json are mutually exclusive.")

    safe_file = sanitize_inline(str(file))
    if not file.exists():
        _error(f"File '{safe_file}' not found.")
    if not file.is_file():
        _error(f"'{safe_file}' is not a file.")

    if head is not None and head < 1:
        _error("--head must be a positive integer.")
    if headers < 0:
        _error("--headers must be 0 or greater.")

    # ── Validate format ──
    from officecat.detect import detect_format

    fmt = detect_format(file)

    # ── Validate format-specific flags ──
    fmt_name = fmt.value
    if sheet is not None and fmt_name != "xlsx":
        _error("--sheet is only valid for xlsx files.")
    if slide is not None and fmt_name != "pptx":
        _error("--slide is only valid for pptx files.")
    if headers != 1 and fmt_name not in ("xlsx", "csv"):
        _error("--headers is only valid for xlsx, csv, and tsv files.")

    # ── Mode resolution ──
    if json:
        mode = "json"
    elif plain:
        mode = "plain"
    elif tui:
        mode = "tui"
    elif sys.stdout.isatty():
        mode = "rich"
    else:
        mode = "plain"

    # ── Streaming plain path for CSV/TSV (O(1) memory even with --all) ──
    if mode == "plain" and fmt_name == "csv":
        from officecat.readers import csv_ as _csv
        from officecat.renderers import plain as _plain

        lines_iter = _csv.iter_markdown_lines(
            file,
            head=head,
            headers=headers,
            show_all=show_all,
        )
        if not _plain.render_stream(lines_iter, head=head):
            print("Document is empty.")
        return

    # ── Streaming plain path for XLSX (avoids full-output copy on --all) ──
    if mode == "plain" and fmt_name == "xlsx" and head is None:
        from officecat.readers import xlsx as _xlsx
        from officecat.renderers import plain as _plain

        chunks_iter = _xlsx.iter_markdown_chunks(
            file,
            sheet=sheet,
            headers=headers,
            show_all=show_all,
        )
        if not _plain.render_chunks(chunks_iter):
            print("Document is empty.")
        return

    # ── TUI line guardrail pushed down to readers so huge files stay bounded ──
    effective_head = head
    tui_cap: int | None = None
    tui_cap_notice: str | None = None
    if mode == "tui":
        if show_all and fmt_name in ("xlsx", "csv"):
            if head is None or head > TUI_TABLE_LINE_CAP:
                tui_cap = TUI_TABLE_LINE_CAP
                effective_head = TUI_TABLE_LINE_CAP + 1
                tui_cap_notice = (
                    "\n\n*TUI limited to first 1000 lines."
                    " Use --plain with --all to view everything.*"
                )
        elif fmt_name in ("docx", "pptx"):
            if head is None or head > TUI_DOC_LINE_CAP:
                tui_cap = TUI_DOC_LINE_CAP
                effective_head = TUI_DOC_LINE_CAP + 1
                tui_cap_notice = (
                    f"\n\n*TUI limited to first {TUI_DOC_LINE_CAP} lines."
                    " Use --plain to view everything.*"
                )

    # ── Build reader options ──
    reader_opts: dict[str, Any] = {}
    if fmt_name in ("xlsx", "csv"):
        reader_opts["headers"] = headers
        reader_opts["show_all"] = show_all
        if sheet is not None:
            reader_opts["sheet"] = sheet
    if fmt_name == "pptx" and slide is not None:
        reader_opts["slide"] = slide
    if effective_head is not None:
        reader_opts["head"] = effective_head

    # ── Convert (with spinner for TTY) ──
    from officecat.readers import convert

    if sys.stderr.isatty() and mode != "tui":
        from rich.console import Console
        from rich.markup import escape

        console = Console(stderr=True)
        safe_name = escape(sanitize_inline(file.name))
        with console.status(f"Reading {safe_name}...", spinner="dots"):
            markdown = convert(file, **reader_opts)
    else:
        markdown = convert(file, **reader_opts)

    if not markdown or not markdown.strip():
        if mode == "json":
            from officecat.renderers import json_ as _json

            _json.render(str(file), "")
        else:
            print("Document is empty.")
        return

    if head is not None:
        markdown = "\n".join(markdown.splitlines()[:head])

    # ── TUI guardrail truncation & notice ──
    if mode == "tui" and tui_cap is not None and tui_cap_notice is not None:
        lines = markdown.splitlines()
        if len(lines) > tui_cap:
            markdown = "\n".join(lines[:tui_cap]) + tui_cap_notice

    # ── Render ──
    if mode == "tui":
        from officecat.tui.app import OfficeCatApp

        tui_app = OfficeCatApp(source=str(file), markdown=markdown)
        tui_app.run()
    elif mode == "rich":
        from officecat.renderers import rich as _rich

        _rich.render(markdown)
    elif mode == "json":
        from officecat.renderers import json_ as _json

        _json.render(str(file), markdown)
    else:
        from officecat.renderers import plain as _plain

        _plain.render(markdown)


def _error(msg: str) -> None:
    from officecat.readers._errors import safe_stderr

    safe_stderr(f"Error: {msg}")
    raise SystemExit(1)


def _silence_stdout_on_broken_pipe() -> None:
    """Redirect stdout to os.devnull so interpreter shutdown stays quiet."""
    try:
        devnull = os.open(os.devnull, os.O_WRONLY)
        try:
            os.dup2(devnull, sys.stdout.fileno())
        finally:
            os.close(devnull)
    except (OSError, ValueError):
        pass


def _try_fast_view(args: list[str]) -> bool:
    """Parse common `view` invocations without importing typer/pydantic.

    Returns True if handled, or False to fall back to Typer for help/errors
    or unusual flag syntax.
    """
    if not args or "--help" in args:
        return False

    idx = 1 if args[0] == "view" else 0
    tui = False
    plain = False
    json_out = False
    show_all = False
    head: int | None = None
    sheet: str | None = None
    slide: int | None = None
    headers = 1
    positionals: list[str] = []
    after_double_dash = False

    n = len(args)
    while idx < n:
        tok = args[idx]
        if after_double_dash:
            positionals.append(tok)
            idx += 1
            continue
        if tok == "--":
            after_double_dash = True
            idx += 1
            continue
        if tok in ("--tui", "-t"):
            tui = True
            idx += 1
            continue
        if tok in ("--plain", "-p"):
            plain = True
            idx += 1
            continue
        if tok in ("--json", "-j"):
            json_out = True
            idx += 1
            continue
        if tok in ("--all", "-a"):
            show_all = True
            idx += 1
            continue

        # Value-taking options: --opt VAL or --opt=VAL
        opt = tok
        val: str | None = None
        if tok.startswith("--") and "=" in tok:
            opt, val = tok.split("=", 1)

        if opt in ("--head", "-n", "--sheet", "-s", "--slide", "--headers", "-h"):
            if val is None:
                if idx + 1 >= n:
                    return False
                val = args[idx + 1]
                idx += 2
            else:
                idx += 1

            if opt in ("--sheet", "-s"):
                sheet = val
            else:
                if not _ASCII_INT_RE.fullmatch(val):
                    return False
                parsed = int(val)
                if opt in ("--head", "-n"):
                    head = parsed
                elif opt == "--slide":
                    slide = parsed
                else:
                    headers = parsed
            continue

        if tok.startswith("-") and tok != "-":
            return False

        positionals.append(tok)
        idx += 1

    if len(positionals) != 1:
        return False

    _view_file(
        Path(positionals[0]),
        tui=tui,
        plain=plain,
        json=json_out,
        head=head,
        sheet=sheet,
        slide=slide,
        headers=headers,
        show_all=show_all,
    )
    return True


def cli_entry() -> None:
    """Entry point — route bare file args to view command."""
    args = sys.argv[1:]

    # Fast-path version flag without paying typer/pydantic import overhead.
    if len(args) == 1 and args[0] in ("--version", "-v"):
        print(f"officecat {__version__}")
        return

    try:
        if args and args[0] not in ("update", "--help", "--version", "-v"):
            if _try_fast_view(args):
                return

        # If the first arg looks like a file or view flag (not a root command),
        # inject "view" so typer routes it correctly.
        if len(sys.argv) > 1:
            first = sys.argv[1]
            if first not in ("update", "view", "--help", "--version", "-v"):
                sys.argv.insert(1, "view")

        _get_app()()
    except BrokenPipeError:
        _silence_stdout_on_broken_pipe()
        raise SystemExit(0)
    except KeyboardInterrupt:
        raise SystemExit(130)
