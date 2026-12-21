# Aspose.Words MCP

![Python Version](https://img.shields.io/badge/python-3.11%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## Overview
**Aspose.Words MCP** is a FastMCP-based MCP server built on top of [Aspose.Words for Python via .NET](https://products.aspose.com/words/python-net/). It automates Microsoft Word document creation and editing and exposes operations as MCP tools that any MCP-compatible client can call. The server is aligned with Aspose.Words for Python via .NET `26.12.0`. Supported transports: `stdio`, `streamable-http`, `sse`.

## Features

- Import HWP, WordPerfect, ODT, and Word-generated HTML files as editable DOCX copies
- Create documents; read/write text, headings, and paragraphs
- Text replacement workflows, including optional run joining when needed
- Text formatting (font, size, style, color, underline)
- Page and section breaks; page setup (margins, orientation, paper size, columns)
- Lists (bulleted/numbered)
- Tables: create, auto-fit, merge cells, alignment, shading, paddings, column widths, header styling
- Charts: create column and waterfall charts, list charts, format plot-area fills and lines, inspect waterfall totals
- Footnotes and endnotes: add, convert, anchor-based operations, validation
- Comments: get by author, by paragraph, all comments
- Document properties: read/write (title, author, subject, keywords)
- Document cleanup for symbolic fonts, styles, lists, and sensitive information
- Document statistics and readability scores
- Shape formatting with tiled texture fills
- Document comparison with revision output
- Protection: protect/unprotect, partial editing restrictions
- Digital signatures: sign documents with optional timestamp settings and inspect signature metadata
- Bookmarks, hyperlinks
- Watermarks (text/image)
- Export as Base64 (DOCX, signed PDF, XPS, etc.)
- Render page to image (PNG, etc.)
- In-memory document management: copy, save as, list, delete, merge

## Requirements

- Python 3.11+
- [Aspose.Words for Python via .Net](https://products.aspose.com/words/python-net/). This library is a [commercial product](https://purchase.aspose.com/buy/words/python).  
You'll need to obtain a valid license for Aspose.Words. The package will install this dependency, but you're responsible for complying with Aspose's licensing terms.

## Installation

```bash
pip install aspose-words-mcp
```

From source (download repo and install requirements):

```bash
git clone https://github.com/aspose-words/Aspose.Words-MCP
cd Aspose.Words-MCP
pip install -r requirements.txt
```

## Command Line Interface

After installation, the CLI command is available:

```bash
aspose-words-mcp
```

By default, the server runs with the `stdio` transport.

Run without installation:

```bash
python mcp_server.py
```

## Transports and Configuration

Supported MCP transports: `stdio`, `streamable-http`, `sse`.

### Environment Variables

- `MCP_TRANSPORT` — `stdio` | `streamable-http` | `sse` (default `stdio`)
- `MCP_HOST` — host address (default `0.0.0.0`)
- `MCP_PORT` — port (default `8080`)
- `MCP_PATH` — HTTP path for `streamable-http` (default `/mcp`)
- `MCP_SSE_PATH` — events path for `sse` (default `/sse`)
- `LOG_LEVEL` — logging level (`INFO`, `DEBUG`, ...)

### Aspose.Words License

The Aspose.Words license is applied when the server starts. The effective path to the license file is resolved with the following precedence:

1) The `license_path` argument of `run_server(..., license_path=None)`
2) The `ASPOSE_WORDS_LICENSE_PATH` environment variable

If no license is provided or the file is not accessible, the server runs in Evaluation mode.

Example of setting the environment variable:

```bash
export ASPOSE_WORDS_LICENSE_PATH='/path/to/aspose.words.lic'
```

### HTTP/SSE Run Example

```bash
export MCP_TRANSPORT=streamable-http   # or sse
export MCP_HOST=0.0.0.0
export MCP_PORT=8080
export MCP_PATH=/mcp                   # for streamable-http
export MCP_SSE_PATH=/sse               # for sse
aspose-words-mcp
```

On start, the server prints the listening address.

## Development Validation

Install development dependencies with `python -m pip install -e '.[dev]'`, then run:

```bash
python -m pytest -q
python -m ruff check .
python -m ruff format . --check
python -m pyright --pythonpath .venv/bin/python
```

All four checks are required before merging a server update.

## Tools

See full list and signatures in `mcp_server.py` (function `register_tools`) and tests in `tests/features/*`.

Main tool categories:

- import and cleanup: `import_document`, `cleanup_document`
- content/reading: create document, insert/delete/read text, headings, lists, HTML/Markdown
- layout: pages, breaks, columns, headers/footers, page numbering
- tables: create and format tables
- shapes: `set_shape_texture`, `get_shape_texture`
- charts: `add_chart_end`, `list_charts`, `format_chart_plot_area`, `get_chart_plot_area_texture`, `get_waterfall_totals`
- watermarks: watermarks
- links/bookmarks: hyperlinks and bookmarks
- properties: document properties
- comparison: compare documents and save revisions
- protection: protection and restrictions
- signatures: signing and signature metadata
- comments/notes: comments, footnotes/endnotes
- export/render: export (including Docling, signed PDF, and XPS advanced export), page rendering

Use `import_document` with a file inside `DOCS_DATA_DIR` (default `./data`) to create a managed DOCX copy without changing the source. Relative paths start in that directory. Omit `load_format` for automatic detection or specify `"hwp"` for HWP 5.0 binary files, `"word_perfect"` for WordPerfect 6.x or later, or `"odt"` for OpenDocument Text. Supply `password` for encrypted ODT files. For Word-generated HTML, use automatic detection to preserve section borders, lists, indentation, and tab stops. Use the returned `docId` for editing and export.

Use `cleanup_document` with `symbolic_fonts=true` to convert Symbol and Wingdings text to Unicode. The `unused_styles`, `unused_builtin_styles`, `duplicate_style`, and `unused_lists` flags control style and list cleanup independently. All flags default to false.

Pass `remove_information` to `cleanup_document` to combine categories such as `["COMMENTS", "HIDDEN_TEXT", "REMOVE_PERSONAL_INFORMATION"]`. Other categories include `DOCUMENT_PROPERTIES`, `CUSTOM_XML_DATA`, `HEADERS_FOOTERS_AND_WATERMARKS`, `HIDDEN_SHAPES`, and `REVISIONS`. Both `REVISIONS` and `ALL` accept tracked edits and stop tracking. Use `NONE` alone for no removal.

Call `stats` with `include_readability=true` to add Flesch Reading Ease and Flesch–Kincaid Grade Level scores under `readability` alongside the word, paragraph, and page counts.

Use `add_chart_end` with `chart_type="column"` or `"waterfall"`, a shared `categories` list, and series objects containing `name` and numeric `values` matching the categories. Waterfall series also require a matching `is_subtotal` boolean array. Use the zero-based `chartIndex` and `seriesIndex` values from `list_charts` to select charts and series. `format_chart_plot_area` accepts one of `fill_color`, a one-color `gradient` object, or a `texture` object, plus optional `line_color` and `line_width_points`; colors use six-digit RGB hex, and omitted formatting fields retain their values. `get_waterfall_totals` inspects all points in the selected waterfall series, or a single zero-based `point_index`.

Use `preset_texture` (e.g., `"canvas"`) with `set_shape_texture` or inside the chart's `texture` object. To resize an existing tiled fill, set `texture_horizontal_scale`, `texture_vertical_scale`, or both. Each scale must be a positive number.

For SVG output with `export_base64_advanced` or `render_page_base64`, set `text_output_mode="use_web_fonts"` in `options`. Choose `font_format="woff"` (default) or `"ttf"`. Set `export_embedded_fonts=true` to embed fonts in the SVG. Otherwise, decode each returned `resources` entry’s `base64` data and save it at its `name` path relative to the SVG.

For PDF output with `export_base64_advanced`, set `comment_color` to `"by_author"` in `options` to display comment balloons colored by author. For signed PDFs, set `digital_signature.hash_algorithm` to `"auto"` or omit it for automatic hash selection.

## Example Workflow via an MCP Client

Sequence of tool calls (names match the server):

1. `create_document` → get `doc_id`
2. `add_heading` (e.g., levels 1–3)
3. `add_paragraph` / `insert_text_end`
4. `add_table_end` or `add_table_at_paragraph`
5. `add_watermark_text` or `add_watermark_image_base64`
6. `export_base64` (e.g., `fmt="pdf"`) — get file as Base64

## Integration with MCP Clients

- Claude Desktop MCP: add this server with `streamable-http` or `sse` transport and the URL printed by the server at startup.
- Any MCP (JSON) clients — configure the matching transport and path.

## License

This package is licensed under the MIT License. However, it depends on Aspose.Words for Python via .Net library, which is proprietary, closed-source library.

⚠️ You must obtain valid license for Aspose.Words for Python via .Net library. This repository does not include or distribute any proprietary components.

## Trademarks

This project may contain trademarks or logos for projects, products, or services. Use of third-party trademarks or logos is subject to those third-party policies.
