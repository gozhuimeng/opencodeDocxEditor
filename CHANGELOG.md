# Changelog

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
