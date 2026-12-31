# Changelog

## 0.0.3

- Fix page images not reaching the model (test report D2):
  - `docx_render_page` is now registered as a direct tool (`codemode: false`) instead of a
    Code Mode tool, because in OpenCode V2 a tool invoked inside Code Mode `execute` only
    relays its text projection to the model. Direct tool calls pass the returned image
    attachments through to the model.
  - Image file parts now use base64 `data:image/png;base64,...` URIs instead of `file://`
    URIs (Code Mode drops non-`data:` URIs).
  - The tool summary and description tell the model to fall back to the built-in `read`
    tool on the saved PNG paths (`saved`) if the attachments are not visible.
- Tests updated for the direct-tool registration, base64 file parts, and read-tool note.

## 0.0.2

Fixes from the first manual test round.

- `headless-html` renderer: fix vertically merged table cells (`w:vMerge`) being
  shifted into the wrong column; rowspans are now computed over the whole table
  before emitting HTML, and `colspan` is no longer emitted as a CSS style.
- `docx_add_image` / `insert_image`: base64 data URLs are now decoded correctly
  (`Buffer.from(..., "base64")`, whitespace stripped, MIME parameters supported,
  extension resolved from image bytes or MIME subtype).
- Tool errors now include the `Hint:` remediation text in the error message
  (for example the `sofficePath` / `DOCX_SOFFICE_PATH` hint on PDF export failures),
  since only the message is shown to the model.
- Tests: added regression coverage for merged-cell HTML rendering, data URL image
  insertion (core + tool) and hint text in tool errors (29 tests total).

## 0.0.1

Initial implementation.

- OpenCode V2 plugin (`opencode-docx-editor`) registering the `docx` tool namespace:
  `docx_create`, `docx_read`, `docx_edit`, `docx_rewrite`, `docx_append_markdown`,
  `docx_add_table`, `docx_add_image`, `docx_export_pdf`, `docx_render_page`.
- Blank `.docx` template with built-in Word styles and numbering definitions.
- Markdown → OOXML generation (headings, inline formatting, links, images, lists, tables,
  blockquotes, code blocks, LaTeX-subset math, TOC field, page breaks, page number fields).
- Formatting-preserving OOXML edit operations (text replace/format, paragraphs, tables,
  images, sections, page setup, headers/footers/page numbers, TOC, bookmarks, comments,
  footnotes, formulas, watermarks, tracked changes for text replacement).
- Legacy `.doc` plain-text reading (read-only).
- `.bak` backup before overwriting an existing file; atomic writes.
- Pluggable page-rendering chain: Word COM (Windows) → LibreOffice → headless HTML
  (docx → HTML/CSS → Paged.js → headless Chromium), returning PNG page images to the model.
- PDF export through Word COM or LibreOffice.
