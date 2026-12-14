"""Tests for the Textual TUI app."""

from __future__ import annotations

import asyncio

from officecat.tui.app import OfficeCatApp


def test_tui_scroll_and_quit() -> None:
    async def _run() -> None:
        md = "\n\n".join(f"Paragraph {i}" for i in range(60))
        app = OfficeCatApp(source="demo.docx", markdown=md)
        async with app.run_test() as pilot:
            assert app.title == "officecat — demo.docx"
            scroll = app.query_one("#md-scroll")
            # Markdown is mounted in batches. Wait for layout on slower runners.
            async def wait_for_layout() -> None:
                while scroll.max_scroll_y == 0:
                    await pilot.pause()

            await asyncio.wait_for(wait_for_layout(), timeout=5)
            assert scroll.scroll_y == 0
            await pilot.press("pagedown")
            await pilot.wait_for_scheduled_animations()
            assert scroll.scroll_y > 0
            await pilot.press("end")
            await pilot.wait_for_scheduled_animations()
            assert scroll.scroll_y == scroll.max_scroll_y
            await pilot.press("home")
            await pilot.wait_for_scheduled_animations()
            assert scroll.scroll_y == 0
            await pilot.press("q")

    asyncio.run(_run())


def test_tui_sanitizes_ansi_in_source_title() -> None:
    app = OfficeCatApp(source="evil\x1b]0;PWN\x07\rname.docx", markdown="Hello")
    assert "\x1b" not in app.title
    assert "\r" not in app.title
    assert "PWN" not in app.title
    assert "evil name.docx" in app.title
