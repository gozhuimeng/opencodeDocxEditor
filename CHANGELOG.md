# Changelog

## 0.1.1

Next-phase editing capabilities (temporary test version; to be released as 0.2.0 after testing).

- `update_style` operation: upsert style definitions in `word/styles.xml` (create or incrementally
  update), matching existing styles by `styleId` or `name` (case-insensitive, including localised
  built-in styles such as `styleId="2"`, `name="heading 2"`). Supports paragraph properties
  (spacing, indent, alignment, keepNext/keepLines/pageBreakBefore, border, shading, outlineLevel),
  character properties (bold/italic/underline/strike/color/size/font/highlight/vertAlign),
  `basedOn`/`next`/`link`, `qFormat`/`customStyle`/`builtIn`/`default`/`uiPriority`, and
  `removeParagraphProps`/`removeRunProps`. Linked character styles (e.g. `标题 2 Char`) are
  synchronised with run changes. Creates `word/styles.xml` if missing.
- Section page numbering:
  - new `set_page_numbering` operation (`section`, `start`, `format`, `clear`; `null` removes
    the attribute) writing `w:pgNumType`;
  - `insert_section` accepts `pageNumberStart`/`pageNumberFormat` and no longer inherits the
    previous section's page-number restart/format by default (`inheritPageNumbering: true` keeps it);
  - `readPageSetup` / `docx_read` sections show break type and `page numbering start=… fmt=…`.
- Direct formatting cleanup: `set_paragraph_style` and `update_paragraph` accept
  `clearDirectFormatting` (`true` or an array of property names), `clearRunFormatting`,
  `keepParagraphProps`, `keepRunProps`. Paragraph `pStyle`/`sectPr` and run `rStyle` (plus
  hyperlinks/images/fields) are preserved. `spacing`, `indent`, `align`, `outlineLevel` and nested
  attributes accept `null` to remove the element/attribute. `outlineLevel` is now supported on
  paragraph operations (`insert_paragraph`, `update_paragraph`, `set_paragraph_style`).
- New `remove_page_breaks` operation: removes run-level `<w:br w:type="page"/>` breaks
  (`scope: "all"` or `"start"`), cleans up empty runs and keeps the paragraph.
- `docx_read` enhancements:
  - `include: ["styles"]` now prints paragraph/character style definitions with explicit size,
    bold/italic/underline/colour/font, outline level, spacing/indent, basedOn/next/link;
  - section-break paragraphs are labelled `[section break: nextPage]` (or continuous/evenPage/oddPage).
- `insert_toc` scans headings before inserting, returns `headingCounts` and `headingsInRange`, and
  returns a `warning` when no headings match the requested level range (`requireHeadings: true`
  turns it into an error).
- Tests: 37 total.

## 0.1.0

First stable release: the 0.0.x line (including the verified 0.0.4 fixes) is promoted to `main`.

- Includes all 0.0.4 fixes: Word COM probe timeout/caching, PDF export directory creation and
  renderer hints, strict base64/data URL image validation, and Windows console-hide mitigation.
- `docx_read`: merged-table text preview now keeps the visual grid aligned — `gridSpan` columns
  and `vMerge` continuation cells are emitted as empty placeholder cells, and `colCount`
  reflects the rendered column count instead of the raw `w:tc` count.
- Renderer unavailable/failure messages no longer end with a double period (for example
  `Configured browser executable not found ... Hint: ... auto-detect.`).
- Tests: 32 total.

## 0.0.4

Fixes from the Windows test round (issues 1-4 + cmd-window observation).

- Word COM availability probe (issue 1):
  - probe timeout is now 120s by default (config `timeoutMs` is honoured with a 60s floor) so a
    cold-started Microsoft Word no longer times out at 45s;
  - the probe prints `OK <version>` before calling `Quit`, and `OK` output counts as available
    even when the PowerShell process exits slowly;
  - timeouts and silent failures are never cached permanently (definite "Word not installed"
    failures are cached for 60s only), so the auto chain recovers as soon as Word is ready;
  - timeout results report a clear "Word COM probe timed out" reason instead of echoing `OK 16.0`.
- `docx_export_pdf` (issues 2 and 3):
  - missing output parent directories are created automatically before conversion;
  - forced-but-unavailable renderers include the same `Hint:` text as `docx_render_page`
    (`sofficePath` / `DOCX_SOFFICE_PATH`);
  - the Word COM PowerShell script forces UTF-8 console output so localised errors are no longer
    mojibake when surfaced.
- `docx_add_image` / `insert_image` (issue 4): base64 data URLs are validated strictly
  (base64 charset/length) and must decode to a real png/jpeg/gif/bmp/webp image; malformed data
  URLs are rejected without touching the document.
- Hint formatting: a single period before the `Hint:` line.
- Windows console window flash mitigation: external processes are spawned with explicit
  `windowsHide: true`, `detached: false`, `shell: false`; PowerShell probes/exports use
  `-WindowStyle Hidden`. (Still to be verified on Windows.)
- `headless-html`: skip `addStyleTag` when the margin override CSS is empty.
- Tests: 31 total (Word probe interpretation, export directory creation + hint, strict data URL validation).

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
