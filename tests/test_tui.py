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
            assert scroll.scroll_y == 0
            await pilot.press("pagedown")
            assert scroll.scroll_y > 0
            await pilot.press("end")
            assert scroll.scroll_y == scroll.max_scroll_y
            await pilot.press("home")
            assert scroll.scroll_y == 0
            await pilot.press("q")

    asyncio.run(_run())
