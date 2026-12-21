# Changelog

All notable changes to this project will be documented in this file.

The format is based on "Keep a Changelog", and versioning adheres to Semantic Versioning (SemVer).

## [26.12.0] - 2026-12-21
### Added
- Added ODT import with automatic or explicit format selection, including password-protected files and content from signed files.
- Added `remove_information` to `cleanup_document` for selective removal of comments, revisions, metadata, custom XML, headers, footers, watermarks, hidden text, and hidden shapes.
- Added optional Flesch Reading Ease and Flesch–Kincaid Grade Level scores to `stats`.
- Added embedded or external WOFF and TTF web fonts to advanced SVG export and single-page SVG rendering.

### Changed
- Improved preservation of section borders, list numbering, indentation, and tab stops when importing Word-generated HTML.
- Improved PDF export of EMF+ path gradients with vector shading.
- Improved page rendering of justified text, line breaks, tabs, underlines, and Roman numeral fonts.
- Aligned server versioning and Aspose.Words dependencies with 26.12.0.

## [26.11.0] - 2026-12-17
### Added
- Exposed HWP and WordPerfect import as managed DOCX copies with automatic or explicit format selection.
- Added `cleanup_document` to convert symbolic text to Unicode and selectively remove unused styles, duplicate styles, and unused lists.
- Added tools to apply and inspect tiled texture fills on shapes and chart plot areas with independent horizontal and vertical scaling.
- Added `"auto"` hash selection for PDF digital signatures and `"by_author"` coloring for comment balloons in advanced PDF export.

### Changed
- Aligned server versioning and Aspose.Words dependencies with 26.11.0.

## [26.10.0] - 2026-10-20
### Added
- Exposed column and waterfall chart creation and chart listing with series metadata through MCP.
- Exposed chart plot-area solid and one-color gradient fills and line color and width formatting.
- Exposed waterfall total inspection for all series points or a selected point, with total flags from both series and data-point APIs.

### Changed
- Aligned server versioning and Aspose.Words dependencies with 26.10.0.

## [26.9.0] - 2026-10-08
### Added
- Exposed document comparison through MCP with opt-in list-definition comparison control.
- Exposed timestamped digital signing through optional `timestamp_settings` for document signatures.

### Changed
- Aligned server versioning with Aspose.Words 26.9.0.

## [26.8.0] - 2026-10-08
### Added
- Exposed XPS export through the advanced export MCP surface with `compression_level` control.
- Exposed PDF digital signature details and timestamp settings through advanced PDF export options.

### Changed
- Aligned server versioning with Aspose.Words 26.8.0.

## [26.7.0] - 2026-08-06
### Added
- Exposed `ListLevel.remove_tab_stop` through the existing list insertion MCP surface.

### Changed
- Aligned server versioning with Aspose.Words 26.7.0.

## [26.6.0] - 2026-06-22
### Added
- Exposed `Document.remove_customizations` through the MCP protection surface for removing document toolbar and keyboard command customizations.
- Exposed `PdfSaveOptions.generate_form_field_scripts` through advanced PDF export options.

### Changed
- Aligned server versioning with Aspose.Words 26.6.0.

## [26.5.0] - 2026-06-05
### Added
- Exposed the `DocumentBase.import_node` overload with `ImportFormatOptions`, including `ImportFormatOptions.resolve_theme_colors`.
- Exposed digital signing metadata controls for `SignOptions`: `application_version`, `color_depth`, `horizontal_resolution`, `office_version`, `vertical_resolution`, and `windows_version`.
- Exposed digital signature metadata fields: `application_version`, `color_depth`, `horizontal_resolution`, `office_version`, `vertical_resolution`, and `windows_version`.

### Changed
- Aligned server versioning with Aspose.Words 26.5.0.

## [26.4.0] - 2026-04-30
### Changed
- Aligned server versioning with Aspose.Words 26.4.0.

### Skipped
- No new or changed public API was documented in the 26.4.0 release notes "Public API and Backward Incompatible Changes" section. All 55 items in the release are internal bug fixes and rendering improvements (PDF logical structure, funnel chart data labels, leader line rendering, axis title locale IDs) that do not introduce new public API surface for the MCP server to expose.

## [26.3.0] - 2026-04-04
### Added
- Exposed opt-in run joining through the existing text replacement MCP surface.

### Changed
- Aligned server versioning with Aspose.Words 26.3.0.

### Skipped
- `OpenAiModel(name)` / `OpenAiModel(name, api_key)` were not exposed because this MCP server has no AI tool surface, and exposing them would require new secret/configuration infrastructure.
- `TableStyle.bidi` removal has no server-visible impact because this API is not used in this repository and is not exposed through MCP tools.

## [26.2.0] - 2026-04-02
### Added
- Exposed text-shaping control for advanced PDF export through the existing export MCP surface.

### Changed
- Aligned server versioning with Aspose.Words 26.2.0.

## [26.1.0] - 2026-04-02
### Added
- Exposed Docling export through the advanced export MCP surface.
- Added merge control for preserving only the first imported section.

### Changed
- Aligned server versioning with Aspose.Words 26.1.0.

## [25.12.0] - 2026-04-01
### Added
- Exposed regex-aware replacement through the existing text replacement MCP surface.

### Changed
- Aligned server versioning with Aspose.Words 25.12.0.

## [25.11.0] - 2025-12-02
### Added
- Initial version of the MCP server for Aspose.Words automation (based on FastMCP).
- Integration with Aspose.Words 25.11.0.
- Core capabilities: content creation and editing, tables, styles, comments and footnotes, watermarks, links, layout/formatting, export, and file read/write.
- Server startup via the `aspose-words-mcp` script.
- Configuration via environment variables (`.env`).
