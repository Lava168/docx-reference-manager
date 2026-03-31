# docx-reference-manager

[中文说明](README_zh.md)

Automatically reorder `[N]`-style citations in `.docx` documents by their order of first appearance in the body text, and rearrange the reference list accordingly. Works with **WPS Office** and **Microsoft Word**.

## Features

- **Analyze** — Scan a document and report citation statistics: total counts, uncited references, ordering violations
- **Reorder** — Renumber all `[N]` citations sequentially by first appearance and reorder the reference list to match
- **Multiple interfaces** — CLI, GUI (Tkinter), and WPS Office add-in
- **Bilingual support** — UI and reference heading detection for both Chinese (参考文献) and English (References)
- **Format-preserving** — Retains all original formatting (fonts, styles, colors, images)

## Quick Start

### Install

```bash
pip install -e .
```

Or install from requirements:

```bash
pip install -r requirements.txt
```

### CLI Usage

```bash
# Analyze citation status
docx-ref analyze paper.docx

# Reorder references (saves as paper_reordered.docx)
docx-ref reorder paper.docx

# Specify output path
docx-ref reorder paper.docx -o paper_final.docx

# Show detailed mapping
docx-ref reorder paper.docx -v

# Custom reference heading
docx-ref reorder paper.docx --ref-heading "Bibliography"
```

### GUI Usage

```bash
docx-ref gui
```

Or run directly:

```bash
python -m ref_manager.gui
```

### Python API

```python
from ref_manager import CitationAnalyzer, ReferenceReorderer

# Analyze
analyzer = CitationAnalyzer()
report = analyzer.analyze_file("paper.docx")
print(report.to_text())

# Reorder
reorderer = ReferenceReorderer()
result = reorderer.reorder("paper.docx", "paper_reordered.docx")
print(f"Updated {result.citations_updated} citations")
print(f"Mapping: {result.old_to_new}")
```

## WPS Office Plugin

See [wps_plugin/README.md](wps_plugin/README.md) for WPS Office integration instructions.

### Quick Setup

1. Install the Python package: `pip install -e .`
2. Start the local server: `python wps_plugin/server.py`
3. Load the add-in in WPS: Developer → Add-ins → Load from folder → select `wps_plugin/`
4. Use the "参考文献" tab in the ribbon

## How It Works

1. **Scan**: Finds all `[N]` citation patterns in the document body (paragraphs before the reference section heading)
2. **Order**: Records the first appearance position of each unique citation number
3. **Map**: Creates an `old → new` number mapping based on appearance order
4. **Replace**: Updates all `[N]` occurrences in the body text with new numbers
5. **Reorder**: Rearranges the reference list paragraphs to match the new sequential numbering

### Example

**Before:**
```
Body:  "... finding [3] ... method [1] ... result [2] ..."
Refs:  [1] Smith et al.  [2] Jones et al.  [3] Lee et al.
```

**After:**
```
Body:  "... finding [1] ... method [2] ... result [3] ..."
Refs:  [1] Lee et al.  [2] Smith et al.  [3] Jones et al.
```

## Supported Citation Formats

- `[1]`, `[2]`, `[3]` — Standard numbered citations
- `[1][2][3]` — Consecutive citations
- Mixed with surrounding text

## Supported Reference List Formats

- `[1] Author. Title. Journal. Year.`
- `1. Author. Title. Journal. Year.`
- `1  Author. Title. Journal. Year.`

## Project Structure

```
docx-reference-manager/
├── ref_manager/          # Core Python library
│   ├── scanner.py        # Citation scanning and extraction
│   ├── reorder.py        # Reordering engine
│   ├── analyzer.py       # Analysis and reporting
│   ├── cli.py            # Command-line interface
│   └── gui.py            # Tkinter GUI
├── wps_plugin/           # WPS Office add-in
│   ├── plugin.json       # Add-in manifest
│   ├── ribbon.xml        # Ribbon tab configuration
│   ├── index.html        # Taskpane UI
│   ├── js/main.js        # Add-in logic
│   ├── css/style.css     # Styles
│   └── server.py         # HTTP bridge server
├── tests/                # Unit tests
├── pyproject.toml        # Python packaging config
└── requirements.txt      # Dependencies
```

## Development

```bash
# Install dev dependencies
pip install -e ".[dev]"

# Run tests
pytest

# Run tests with coverage
pytest --cov=ref_manager
```

## Requirements

- Python ≥ 3.8
- python-docx ≥ 0.8.11
- lxml ≥ 4.9.0

## License

MIT
