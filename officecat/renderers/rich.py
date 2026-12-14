"""Rich colored markdown renderer."""

from __future__ import annotations

import io
import os
import sys


def render(markdown_text: str, head: int | None = None) -> None:
    """Print colored markdown to stdout safely across terminal encodings."""
    if (
        sys.platform == "win32"
        and "PYTHONIOENCODING" not in os.environ
        and hasattr(sys.stdout, "reconfigure")
    ):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    from rich.console import Console
    from rich.markdown import Markdown

    text = markdown_text
    if head is not None:
        text = "\n".join(text.splitlines()[:head])

    console = Console()
    try:
        console.print(Markdown(text))
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        buf = io.StringIO()
        fallback_console = Console(
            file=buf,
            force_terminal=sys.stdout.isatty(),
            width=console.width,
            safe_box=True,
        )
        fallback_console.print(Markdown(text))
        rendered = buf.getvalue()
        safe = rendered.encode(enc, errors="replace").decode(
            enc, errors="replace"
        )
        sys.stdout.write(safe)
