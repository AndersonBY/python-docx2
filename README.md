# python-docx2

English | [简体中文](https://github.com/AndersonBY/python-docx2/blob/master/README.zh-CN.md)

`python-docx2` is an actively maintained fork of `python-docx` for reading, creating, and updating Microsoft Word 2007+ (`.docx`) documents on Python 3.12+.

The package preserves the `docx` import namespace while fixing upstream defects, adding Open XML capabilities, and reducing overhead on large documents and merged tables.

- **Documentation**: https://andersonby.github.io/python-docx2/
- **PyPI**: https://pypi.org/project/python-docx2/
- **Source & Issues**: https://github.com/AndersonBY/python-docx2

## Installation

Requires Python 3.12 or newer (tested on Python 3.12, 3.13, and 3.14).

```console
pip install python-docx2
```

Or with `uv`:

```console
uv add python-docx2
```

> Do not install `python-docx` and `python-docx2` into the same virtual environment because both provide the `docx` module namespace.

## Quick Start

```python
from docx import Document
from docx.shared import Inches

document = Document()
document.add_heading("Quarterly Report", level=1)

paragraph = document.add_paragraph("Project portal: ")
paragraph.add_hyperlink("https://andersonby.github.io/python-docx2/", "Documentation")

section = document.sections[0]
section.column_count = 2
section.column_spacing = Inches(0.4)

document.save("report.docx")
```

For large generated documents with tens of thousands of plain-text paragraphs, `BulkDocumentBuilder` constructs paragraph and run XML without per-paragraph proxy allocations (omit `style` when using the default paragraph style):

```python
from docx.bulk import BulkDocumentBuilder

builder = BulkDocumentBuilder.new()
builder.add_paragraphs(
    (f"Clause {i}: Standard terms apply." for i in range(1, 50_001)),
    style="Body Text",
)
builder.document.save("large-contract.docx")
```

## Key Improvements over Upstream `python-docx`

- **Python 3.12+ & Static Typing**: Targets Python 3.12–3.14 and `lxml >= 6.2.1` with static type checking (`ty`) and linting (`ruff`) across `src/docx` and `tests`.
- **Open XML Features**:
  - Create external or bookmark hyperlinks via `Paragraph.add_hyperlink()`, update hyperlink targets and runs via `Hyperlink.address`, `Hyperlink.text`, and `Hyperlink.add_run()`, and inspect `Hyperlink.fragment` and `Hyperlink.url`.
  - Configure multi-column section layouts (`Section.column_count`, `Section.column_spacing`, `Section.column_separator`).
  - Extract symbol characters stored in `w:sym` elements during run, paragraph, and cell text reads.
  - Batch-build large plain-text documents via `docx.bulk.BulkDocumentBuilder`.
- **Large-Document & Merged-Table Performance**:
  - Unified single-pass `lxml` text scanner shared across runs, hyperlinks, paragraphs, and table cells.
  - Iterative vertical-merge (`w:vMerge`) resolution eliminating `RecursionError` on deep vertical merges and caching origin lookups across row, column, and table cell iteration.
  - Fast tail body insertion (`CT_Body._insert_p` / `_insert_tbl`) inspecting the trailing body child directly instead of scanning all preceding body elements.
  - Weakref-indexed OXML style lookup (`CT_Styles`) with mutation invalidation for repeated `paragraph.style` reads and styled insertions.
- **Correctness & Diagnostics**:
  - Raises `FileNotFoundError` for missing file paths while reserving `PackageNotFoundError` for existing non-ZIP files (note: callers catching `PackageNotFoundError` for missing paths should also catch `FileNotFoundError`).
  - Consistent ECMA-376 default paragraph style resolution when `w:style/@w:type` is omitted.
  - `bytes` filesystem path support when reading ZIP or extracted-directory OPC packages and writing ZIP packages.

## Development

```console
uv sync --group dev
uv run pytest -q
uv run behave --format progress --stop --tags=-wip
uv run ruff check src tests
uv run ty check src/docx tests
uv run sphinx-build -W -b html docs docs/_build/html
```

## License

MIT License. Originally created by Steve Canny; maintained in this fork by AndersonBY and contributors.
