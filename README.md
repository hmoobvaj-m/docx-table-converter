# DOCX Table Converter

An accessibility-focused Python application for converting Microsoft Word table structures into accessible lists while preserving original document content, formatting, images, symbols, and logical reading order.

## Objectives

- Convert table-based layouts into accessible Word lists.
- Preserve original text and character formatting.
- Preserve embedded images, symbols, hyperlinks, and existing alt text.
- Follow approved accessibility formatting references.
- Validate document integrity before and after conversion.
- Support automated batch document processing.

## Technology Stack

| Technology | Purpose |
|---|---|
| Python 3.12 | Application development |
| uv | Dependency and environment management |
| lxml | OOXML parsing and transformation |
| zipfile | DOCX package handling |
| hashlib | Content integrity verification |
| pytest | Automated regression testing |
| python-docx | Synthetic test document generation |

## Setup

```bash
uv sync
```

## Desktop Application

Install the GUI dependencies:

```bash
uv sync --extra gui
```

Launch the application:

```bash
uv run docx-table-converter gui
```

## Usage

Analyze a Word document:

```bash
uv run docx-table-converter "input/document.docx"
```

Generate a JSON inventory:

```bash
uv run docx-table-converter \
    "input/document.docx" \
    --json > reports/document_analysis.json
```

Run automated tests:

```bash
uv run pytest -v
```

## Architecture

```text
src/docx_table_converter/
├── __init__.py
├── __main__.py
├── analyzer.py
├── cli.py
├── constants.py
└── package.py
```

## Development Status

- [x] Project initialization
- [x] DOCX package handler
- [x] Document analyzer
- [x] Table classification engine
- [x] Numbering and formatting engine
- [x] Table conversion engine
- [x] Content preservation validator
- [x] Batch processing
- [x] Graphical user interface

The application supports document analysis, table-to-list conversion, batch processing, independent content validation, and a PySide6 desktop interface. The SAP conversion profile currently includes additional reference-based formatting transformations.

## Document Privacy

Original documents, reference documents, generated documents, and analysis reports are excluded from version control. Automated tests use synthetic documents rather than proprietary training materials.