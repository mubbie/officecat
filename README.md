# officecat 🐱

[![PyPI](https://img.shields.io/pypi/v/officecat)](https://pypi.org/project/officecat/)
[![CI](https://github.com/mubbie/officecat/actions/workflows/ci.yml/badge.svg)](https://github.com/mubbie/officecat/actions/workflows/ci.yml)
[![Python](https://img.shields.io/pypi/pyversions/officecat)](https://pypi.org/project/officecat/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/mubbie/officecat/blob/main/LICENSE)

A CLI tool to view Office files in the terminal. Think `cat` but for `.docx`, `.pptx`, `.xlsx`, `.csv`, and `.tsv` files.

Every supported format is converted to markdown internally, then rendered through a single unified pipeline.

## Installation

```bash
pip install officecat
```

Or install from source:

```bash
git clone https://github.com/mubbie/officecat.git
cd officecat
pip install -e .
```

## Usage

```bash
officecat report.docx              # colored formatted output (default)
officecat budget.xlsx              # spreadsheet as markdown table
officecat slides.pptx              # presentation content
officecat data.csv                 # CSV and TSV
officecat report.docx --tui        # interactive full-screen viewer
officecat budget.xlsx | head       # plain text (auto-detected pipe)
officecat slides.pptx --json       # JSON output
officecat --version                # show version
officecat update                   # update to latest version
```

`ocat` is available as a shorter alias:

```bash
ocat report.docx
```

Files must be local. OneDrive/SharePoint files that are "cloud-only" (not synced) will fail to open. Right-click the file and choose "Always keep on this device" to sync it first.

### Output Modes

- **Rich** (default): Colored, formatted output to stdout. Works with `less -R`.
- **TUI** (`--tui`): Full-screen interactive viewer with scrolling.
- **Plain** (auto when piped, or `--plain`): Raw markdown for piping to `grep`, `head`, `awk`.
- **JSON** (`--json`): `{"source": "...", "markdown": "..."}` for scripting.

### Options

| Flag | Short | Description |
|---|---|---|
| `--tui` | `-t` | Interactive full-screen viewer |
| `--plain` | `-p` | Raw markdown text, no colors |
| `--json` | `-j` | JSON output |
| `--head N` | `-n N` | Show first N lines |
| `--sheet S` | `-s S` | Select sheet by name or 1-based index (xlsx only) |
| `--slide N` | | Show only slide N (pptx only) |
| `--headers N` | `-h N` | Use physical row N as headers and skip rows above N as preamble (xlsx/csv, default: 1, 0 to disable) |
| `--all` | `-a` | Disable the default 500-row cap and raise the column cap to 16,384 |
| `--version` | `-v` | Show version |

### TUI Key Bindings

| Key | Action |
|---|---|
| `q` | Quit |
| `Up` / `Down` | Scroll |
| `PgUp` / `PgDn` | Page scroll |
| `Home` / `End` | Jump to top/bottom |

### Examples

```bash
# Quick view of a document
officecat report.docx

# Browse interactively
officecat report.docx --tui

# Specific sheet
officecat budget.xlsx --sheet "Q4 Summary"

# Specific slide
officecat deck.pptx --slide 3

# First 10 lines
officecat budget.xlsx --head 10

# JSON output
officecat report.docx --json | jq '.markdown'

# Pipe to grep
officecat data.xlsx --plain | grep "revenue"

# Self-update
officecat update
```

## Supported Formats

- Word (.docx): headings, paragraphs, lists, tables in document order
- PowerPoint (.pptx): slides, shapes, images, speaker notes, hidden slides
- Excel (.xlsx): all sheets, row cap, header promotion
- CSV (.csv): auto-delimited
- TSV (.tsv): tab-delimited

Legacy binary formats (`.doc`, `.ppt`, `.xls`) show a conversion hint.

## Known Limitations

- Files must be local. Remote/cloud-only files (OneDrive, SharePoint) need to be synced first.
- All content is rendered as markdown. Spreadsheet tables are markdown tables, not interactive grids.
- DOCX list detection is style-name-based and may miss custom list styles.
- PPTX grouped shapes and embedded tables show as placeholders.
- PPTX charts and SmartArt are not extracted.
- XLSX formulas show cached/computed values, not formula strings.
- Large spreadsheets and CSV/TSV files are capped at 500 rows and 256 columns by default; total row counting stops at 10,000 rows (shown as `10,000+` when more data rows exist), and XLSX default previews stop after 10,000 consecutive blank XML rows with a notice to keep previews fast. Use `--all` to stream all rows (column cap rises to 16,384; XLSX output is bounded at 10,000,000 cells and 256 MiB of rendered output or shared-string expansion).
- In XLSX sheets, rows past Excel's 1,048,576-row limit are ignored, and interior runs of more than 10 consecutive blank rows are collapsed into a single `*... (N blank rows omitted) ...*` marker row.
- TUI enforces a 1000-line cap on spreadsheets with `--all` (and 2000 lines on large documents) for performance. Use `--plain` for full output.
- No decryption of password-protected files.
- Legacy binary formats (.doc, .ppt, .xls) are not supported.

## Changes in the next release

- `--headers N` now skips rows `1..N-1` as preamble (counting physical rows from the first used row in both XLSX and CSV/TSV) rather than placing them below the header, and prints an explicit notice when `N` is beyond the last row of data.
- Default tabular previews cap width at 256 columns (16,384 with `--all`), stop counting rows past 10,000 rows (`10,000+` when more data rows exist), and stop scanning XLSX sheets after 10,000 consecutive blank XML rows with a `*Stopped after 10,000 consecutive blank rows; use --all to see later rows.*` notice; `--plain --all` streams CSV/TSV in constant memory without dropping wider later rows and streams XLSX output in bounded memory.
- XLSX reader clamps rows at Excel's 1,048,576-row limit, collapses interior blank runs longer than 10 rows into `*... (N blank rows omitted) ...*`, formats 1904 serial 0 dates as `1904-01-01` (keeping time-only formats time-only), rounds times to whole seconds unless the number format requests fractional seconds (matching the format's fractional-second digit count), renders formula error cells (e.g. `#DIV/0!`), and drops the shared-string ratio heuristic in favor of an absolute 256 MiB output/expansion budget.
- CSV/TSV encoding detection handles UTF-32/UTF-16/UTF-8 BOMs, decodes UTF-8 and mostly-UTF-8 files with per-line `cp1252` fallback (leaving valid UTF-8 lines intact and stripping UTF-8 BOMs even on fallback), and tightens Shift-JIS/GBK/EUC-KR/`cp1250` detection so Western European `cp1252` files with stray bytes are not misdecoded.
- OOXML archive safety guards bound ZIP entries (25,000), XML part sizes (100 MiB non-streamed / 4 GiB streamed XLSX / 512 MiB total non-streamed), decompression ratios above 10 MiB (100x non-streamed XML, 350x `word/document.xml`, 1,000x streamed XLSX XML), XML token spans (2 MiB between `<`), whole-tree element counts (500,000 per part), streamed unknown/skipped element counts (1,000,000), row/shared-string element counts (500,000 / 100,000), Word element counts (4,000,000 per top-level table / 500,000 per paragraph), and nesting depth (128 XML / 16 Word tables), while tolerating ZIP local/central filename mismatches with strict local-flag, central-directory-bound, declared-size, total-budget, and deflate-EOF CRC-32 checks.
- Terminal escape sequences and unsafe control characters are stripped before rendering; unreadable/corrupt files, binary files misnamed as `.csv`/`.tsv`, misnamed archives, encrypted files, and safety-rejected archives (DTDs/XXE, zip/ratio/size/element/nesting bombs, output-size bombs) exit with code `3`.
- DOCX text boxes and content controls are extracted as separate blocks, and PPTX embedded videos, audio, and generic media show `[Video: ...]`, `[Audio: ...]`, or `[Media: ...]` placeholders.

## License

[MIT](LICENSE)
