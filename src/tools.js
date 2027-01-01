import fs from "node:fs/promises"
import path from "node:path"
import { DocxError, errorMessage } from "./errors.js"
import { displayPath, resolveUserPath, writeDocxWithBackup, atomicWrite, fileExists } from "./core/backup.js"
import { DocumentModel } from "./core/document.js"
import { DocxPackage } from "./core/package.js"
import { createBlankPackage } from "./core/template.js"
import { applyPageSetupToSectPr, parseLengthToCm } from "./core/page.js"
import { parseMarkdown } from "./core/markdown.js"
import { renderBlocks } from "./core/ooxml/convert.js"
import { getContentWidthTwips } from "./core/page.js"
import { setUpdateFields } from "./core/ooxml/parts.js"
import { applyEditOps, EDIT_OP_NAMES } from "./core/ops.js"
import { describeDocx, readLegacyDoc } from "./core/read.js"
import { normalizeRenderConfig, renderDocumentPages, exportDocumentPdf } from "./core/render/index.js"
import { firstChild } from "./core/xml.js"
import { PLUGIN_ID, PLUGIN_VERSION } from "./constants.js"

const PAGE_OPTION_SCHEMA = {
  type: "object",
  description: "Page setup. size: A4|A3|A5|B4|B5|Letter|Legal or {width,height} (cm). orientation: portrait|landscape. margins: {top,right,bottom,left,header,footer,gutter} in cm (numbers) or strings like \"1in\".",
  properties: {
    size: { oneOf: [{ type: "string" }, { type: "object", properties: { width: { type: ["number", "string"] }, height: { type: ["number", "string"] } }, required: ["width", "height"] }] },
    orientation: { type: "string", enum: ["portrait", "landscape"] },
    margins: {
      type: "object",
      properties: {
        top: { type: ["number", "string"] },
        right: { type: ["number", "string"] },
        bottom: { type: ["number", "string"] },
        left: { type: ["number", "string"] },
        header: { type: ["number", "string"] },
        footer: { type: ["number", "string"] },
        gutter: { type: ["number", "string"] },
      },
      additionalProperties: false,
    },
  },
  additionalProperties: false,
}

export const RUN_SCHEMA = {
  type: "object",
  description: "A text run with optional character formatting. Use href/anchor for links, type:\"field\" with instr \"PAGE\"|\"NUMPAGES\" for fields, or type:\"break\" for a line break.",
  properties: {
    text: { type: "string" },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    underline: { type: "boolean" },
    strike: { type: "boolean" },
    color: { type: "string", description: "Hex color RRGGBB" },
    size: { type: "number", description: "Font size in pt" },
    font: { oneOf: [{ type: "string" }, { type: "object" }] },
    highlight: { type: "string" },
    superscript: { type: "boolean" },
    subscript: { type: "boolean" },
    code: { type: "boolean", description: "Monospace code formatting" },
    href: { type: "string" },
    anchor: { type: "string" },
    type: { type: "string", enum: ["text", "break", "field"] },
    instr: { type: "string" },
  },
  additionalProperties: true,
}

const EDIT_OPS_DOC = `ops: ordered array of operations (each index is a 1-based block number from docx_read; paragraphs and tables are counted together; omit index/"end" appends at the end; each op sees the result of previous ops):
- insert_markdown {index?, markdown, style?}: parse markdown (headings #, bold/italic/strike/code, links, images ![alt](path){width=8cm height=5cm}, nested lists, GFM tables, blockquotes, fenced code, $$math$$ / $math$, [TOC], a line "\\pagebreak" for a page break) and insert blocks.
- insert_heading {index?, level 1-6, text (inline markdown)}
- insert_paragraph {index?, text | markdown | runs:[Run], style?, align? left|center|right|justify, spacing?{before,after (pt),line (multiplier)}, indent?{left,right,firstLine,hanging (cm)}, outlineLevel? 0-8 (0=Heading1), bold?, italic?, underline?, strike?, color?, size? (pt), font?, highlight?, bullet?, numbered?}
- update_paragraph {index, text | markdown | runs?, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? {sz,color} | null, shading? hex | null, clearDirectFormatting? true | string[], clearRunFormatting? (default true with true), keepParagraphProps? string[], keepRunProps? string[]} (replaces content when text/markdown/runs given, keeps paragraph properties; null removes a property/element, e.g. indent:null, spacing:null, align:null, indent:{firstLine:null})
- delete_block {index, count? (default 1)}
- replace_text {find | regex, replace, matchCase? (default true), all? (default true), index? (limit to one paragraph), occurrence?, trackChanges? false, author?} (regex replace supports $1..$9)
- format_text {index?, find | regex?, occurrence?, all?, formatting:{bold?,italic?,underline?,strike?,color?,size?,font?,highlight?,superscript?,subscript?,clear?}} (no find/regex = whole paragraph(s); booleans false remove formatting)
- set_paragraph_style {index, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? | null, shading? | null, clearDirectFormatting? true | string[], clearRunFormatting? (default true with true), keepParagraphProps? string[], keepRunProps? string[]} (clearDirectFormatting:true removes direct paragraph props except pStyle/sectPr and direct run formatting except rStyle (nested options to keep listed props); a string array like ["indent","spacing","bold"] clears only those; null values remove elements/attributes)
- update_style {styleId? | name?, type? paragraph|character|table|numbering, name?, basedOn? | null, next? | null, link? | null, uiPriority?, qFormat?, customStyle?, builtIn?, default?, outlineLevel? 0-8, paragraph?{align/alignment, spacing, indent, keepNext, keepLines, pageBreakBefore, borderBottom, shading, outlineLevel}, run?{bold, italic, underline, strike, color, size/fontSize (pt), font, highlight, superscript, subscript, vertAlign, shading, style}, removeParagraphProps? string[], removeRunProps? string[], updateLinkedStyle? (default true)} (upsert: creates the style when no existing style matches styleId or style name, case-insensitive; incremental update keeps untouched properties; when the style has a w:link character style like "标题 2 Char", run changes are mirrored to it; updating by name can match localised built-in styles such as styleId="2" name="heading 2")
- insert_table {index?, rows: string[][], header? true, style? "TableGrid", columnWidths? cm[], alignments? ("left"|"center"|"right")[], align?}
- update_table_cell {index (table block), row (1-based), col (1-based), markdown | text}
- add_table_row {index, values: string[], position? (1-based row to insert before; default append)}
- delete_table_row {index, row}
- merge_table_cells {index, row, col, rowSpan? (default 1), colSpan? (default 1)} (content of merged cells is appended to the top-left cell)
- insert_image {index?, image (local path relative to project, absolute path, URL, or data: URL), width?/height? (cm or "12pt"), align? center|left|right, alt?}
- insert_page_break {index?}
- remove_page_breaks {index, scope? "all"|"start" (default "all")} (deletes run-level <w:br w:type="page"/> page breaks in the paragraph; "start" only leading breaks before visible text; removes runs left empty, keeps the paragraph)
- insert_section {index, type? nextPage|continuous|evenPage|oddPage, page? {size?, orientation?, margins?}, pageNumberStart?, pageNumberFormat?, inheritPageNumbering? false} (starts a new section at block index; page settings apply to the new section; the new section does NOT inherit the previous section's page-number restart/format unless inheritPageNumbering=true; pageNumberStart/pageNumberFormat set w:pgNumType on the new section)
- set_page_setup {section? "all"|"last"|n (default "all"), size?, orientation?, margins?}
- set_page_numbering {section? "all"|"last"|n (default "all"), start? integer 0-32767 | null, format? decimal|lowerRoman|upperRoman|lowerLetter|upperLetter|chineseCounting|chineseCountingThousand|... | null, clear? true} (sets w:pgNumType start/fmt on the section; null removes that attribute; clear:true removes w:pgNumType entirely)
- set_header {content (markdown; use {{page}} and {{pages}} for page numbers; "" removes it), type? default|first|even, section? "all"|"last"|n}
- set_footer {content, type?, section?} (same as set_header)
- insert_toc {index?, minLevel? 1, maxLevel? 3, placeholder?, requireHeadings? false} (updates fields on open; Word/WPS fills entries when updating the field; returns headingCounts and headingsInRange; if no headings exist in minLevel..maxLevel it still inserts the field but returns warning; requireHeadings:true makes that an error)
- add_bookmark {index, name (letters/digits/_/-, no spaces), find? | regex?} (wraps matched text or the whole paragraph)
- add_comment {index, find? | regex?, comment (markdown), author?, initials?}
- add_footnote {index, find? | regex?, footnote (markdown)} (reference is placed after the match or at paragraph end)
- insert_formula {index?, latex? | omml? (raw <m:oMath> XML), display? true} (LaTeX subset: \\frac, \\sqrt, ^, _, _, \\sum/\\int/\\prod with limits, greek letters, \\left( \\right), matrix/pmatrix/bmatrix/cases/aligned, \\text, \\mathbf)
- set_watermark {text, color? "BFBFBF", opacity? 0.35, rotation? -45, fontSize?, font?, section?}
Sizes: spacing before/after in points, line as multiple; indent, margins and image width/height in cm (numbers) or unit strings ("12pt","1in","10mm"); colors "RRGGBB".
Available operations: ${EDIT_OP_NAMES.join(", ")}.`

export function createDocxTools({ baseDir, config } = {}) {
  if (typeof baseDir !== "string" || !baseDir) throw new Error("opencode-docx-editor: baseDir is required")
  const renderConfig = normalizeRenderConfig(config || {})

  const resolvePath = (input) => resolveUserPath(baseDir, input)
  const rel = (abs) => displayPath(baseDir, abs)

  async function sniffKind(abs) {
    let handle
    try {
      handle = await fs.open(abs, "r")
      const buf = Buffer.alloc(8)
      const { bytesRead } = await handle.read(buf, 0, 8, 0)
      if (bytesRead >= 4 && buf[0] === 0x50 && buf[1] === 0x4b) return "docx"
      if (bytesRead >= 8 && buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0) return "doc"
      return "unknown"
    } catch {
      return "missing"
    } finally {
      await handle?.close().catch(() => {})
    }
  }

  async function requireFile(input) {
    const abs = resolvePath(input)
    const kind = await sniffKind(abs)
    if (kind === "missing") throw new DocxError(`File not found: ${rel(abs)} (resolved to ${abs})`, { code: "ENOENT" })
    return { abs, kind }
  }

  const tools = []

  // ---------------------------------------------------------------------------
  // docx_create
  // ---------------------------------------------------------------------------
  tools.push({
    name: "create",
    description:
      "Create a new blank .docx file (with built-in Word styles: Heading1-6, Title, Subtitle, Quote, ListParagraph, TableGrid, FootnoteText, Header/Footer, TOC1-3...) and optional page setup. Fails if the file already exists unless overwrite=true (then the old file is backed up as <file>.bak). After creating, add content with docx_append_markdown, docx_edit, docx_add_table or docx_add_image. Legacy .doc cannot be created.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: 'Output path relative to the project (e.g. "docs/report.docx") or absolute. ".docx" is appended when no extension is given.' },
        overwrite: { type: "boolean", description: "Allow replacing an existing file (default false)." },
        page: PAGE_OPTION_SCHEMA,
        title: { type: "string", description: "Optional document title stored in core properties." },
        author: { type: "string", description: "Optional author stored in core properties." },
      },
      required: ["path"],
      additionalProperties: false,
    },
    execute: async (input) => {
      let abs = resolvePath(input.path)
      const ext = path.extname(abs).toLowerCase()
      if (!ext) abs += ".docx"
      else if (ext === ".doc") {
        throw new DocxError("Cannot create legacy binary .doc files; create a .docx instead.", { code: "EFORMAT" })
      } else if (ext !== ".docx") {
        throw new DocxError(`Unsupported output extension "${ext}". Use .docx.`, { code: "EARGS" })
      }
      const exists = await fileExists(abs)
      if (exists && input.overwrite !== true) {
        throw new DocxError(`File already exists: ${rel(abs)}. Pass overwrite=true to replace it (a .bak backup is kept), or choose another path.`, {
          code: "EEXISTS",
        })
      }
      const pkg = await createBlankPackage({ page: input.page, title: input.title, author: input.author })
      const buffer = await pkg.toBuffer()
      let backupPath = null
      if (exists) backupPath = (await writeDocxWithBackup(abs, buffer)).backupPath
      else await atomicWrite(abs, buffer)
      return {
        content: JSON.stringify(
          {
            path: rel(abs),
            created: true,
            blocks: 0,
            backup: backupPath ? rel(backupPath) : null,
            next: 'Add content with docx_append_markdown {path, markdown} or docx_edit {path, ops:[...]}, then verify with docx_read / docx_render_page.',
          },
          null,
          2,
        ),
        metadata: { path: rel(abs) },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_read
  // ---------------------------------------------------------------------------
  tools.push({
    name: "read",
    description:
      "Read a Word document. For .docx returns a structured outline: each body block with its 1-based block number (used by docx_edit), style label (H1..H6, P, List, Quote, Title), paragraph text (fields shown as {{PAGE}}), tables as markdown-like grids, plus sections (page size/margins, break type, page numbering), headers/footers, comments, footnotes and metadata. Section-break paragraphs are marked like '[section break: nextPage]'. detail='runs' also lists run-level formatting; detail='outline' lists only headings and tables. include:['styles'] lists paragraph/character styles with explicit properties (font size, bold/italic, colour, font, outline level, spacing, indent, basedOn/link). Legacy binary .doc returns extracted plain text only (read-only; cannot be edited).",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Document path (.docx or legacy .doc)." },
        detail: { type: "string", enum: ["text", "runs", "outline"], description: "Level of detail (default text)." },
        from: { type: "integer", minimum: 1, description: "First block number to show (1-based)." },
        to: { type: "integer", minimum: 1, description: "Last block number to show (1-based)." },
        include: {
          type: "array",
          items: { type: "string", enum: ["metadata", "sections", "headers", "footers", "comments", "footnotes", "styles"] },
          description: "Extra sections to include. Default: all except styles.",
        },
      },
      required: ["path"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind === "doc") {
        const text = await readLegacyDoc(abs)
        return { content: text, metadata: { path: rel(abs), format: "doc", readonly: true } }
      }
      if (kind !== "docx") {
        throw new DocxError(`Unsupported file format: ${rel(abs)} is neither .docx (ZIP) nor legacy .doc (OLE).`, { code: "EFORMAT" })
      }
      const model = await DocumentModel.load(abs)
      const text = await describeDocx(model, {
        detail: input.detail || "text",
        from: input.from,
        to: input.to,
        include: Array.isArray(input.include) ? input.include : undefined,
      })
      return { content: text, metadata: { path: rel(abs), format: "docx", blocks: model.blockCount(), sections: model.sections().length } }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_edit
  // ---------------------------------------------------------------------------
  tools.push({
    name: "edit",
    description:
      "Apply a batch of formatting-preserving edits to an existing .docx (operates directly on OOXML; untouched parts keep their original XML). Operations run sequentially and all-or-nothing (if any op fails, nothing is written). Before saving, the previous file is copied to <file>.bak. " +
      EDIT_OPS_DOC +
      " Returns per-operation results (e.g. firstIndex of inserted blocks, replaced counts) and the new block count. Verify with docx_read and visually with docx_render_page.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path (legacy .doc is read-only)." },
        ops: {
          type: "array",
          minItems: 1,
          description: "Ordered edit operations. Each item is an object with an \"op\" field and op-specific parameters.",
          items: {
            type: "object",
            properties: {
              op: { type: "string", enum: EDIT_OP_NAMES },
            },
            required: ["op"],
            additionalProperties: true,
          },
        },
      },
      required: ["path", "ops"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx") {
        throw new DocxError(`${rel(abs)} is not an OOXML .docx file; editing legacy .doc is not supported (read-only). Convert it to .docx first.`, {
          code: "EFORMAT",
        })
      }
      const model = await DocumentModel.load(abs)
      const results = await applyEditOps(model, input.ops, { baseDir })
      setUpdateFields(model.pkg, true)
      const buffer = await model.pkg.toBuffer()
      const { backupPath } = await writeDocxWithBackup(abs, buffer)
      return {
        content: JSON.stringify(
          {
            path: rel(abs),
            backup: backupPath ? rel(backupPath) : null,
            blocks: model.blockCount(),
            results,
            hint: "Run docx_read to verify content/indices, and docx_render_page to check the visual layout.",
          },
          null,
          2,
        ),
        metadata: { path: rel(abs), blocks: model.blockCount() },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_rewrite
  // ---------------------------------------------------------------------------
  tools.push({
    name: "rewrite",
    description:
      "Rewrite mode: rebuild a .docx from markdown with fresh layout (like creating a new document), replacing the original body. Page setup (size/orientation/margins/columns) is copied from the existing document unless keepPageSetup=false. Existing headers/footers/comments/footnotes and custom styles are NOT preserved (use docx_edit for fidelity-preserving changes). The target file is backed up as <file>.bak before overwriting (unless outputPath points to a new file).",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Existing .docx whose page setup is reused and which is overwritten by default." },
        markdown: { type: "string", description: "Full new content in markdown (see docx_append_markdown for supported syntax)." },
        outputPath: { type: "string", description: "Optional different output path; the source file is left untouched." },
        keepPageSetup: { type: "boolean", description: "Copy page size/margins/orientation from the source document (default true)." },
      },
      required: ["path", "markdown"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file.`, { code: "EFORMAT" })
      const source = await DocumentModel.load(abs)
      const pkg = await createBlankPackage()
      const model = await DocumentModel.fromPackage(pkg, abs)
      if (input.keepPageSetup !== false) {
        const srcSectPr = source.bodySectPr()
        const dstSectPr = model.ensureBodySectPr()
        if (srcSectPr) {
          for (const tag of ["w:pgSz", "w:pgMar", "w:cols", "w:docGrid", "w:pgNumType"]) {
            const srcNode = firstChild(srcSectPr, tag)
            if (!srcNode) continue
            const old = firstChild(dstSectPr, tag)
            const clone = model.doc.importNode(srcNode, true)
            if (old) dstSectPr.replaceChild(clone, old)
            else dstSectPr.appendChild(clone)
          }
        }
      }
      const blocks = parseMarkdown(String(input.markdown ?? ""))
      const ctx = {
        pkg,
        doc: model.doc,
        partPath: "word/document.xml",
        baseDir,
        maxWidthTwips: getContentWidthTwips(model.bodySectPr()),
      }
      const elements = await renderBlocks(blocks, ctx)
      model.insertElements(elements, null)
      setUpdateFields(pkg, true)
      const outAbs = input.outputPath ? resolvePath(input.outputPath) : abs
      if (path.extname(outAbs).toLowerCase() !== ".docx") {
        throw new DocxError(`Output path must end with .docx: ${rel(outAbs)}`, { code: "EARGS" })
      }
      const buffer = await pkg.toBuffer()
      let backupPath = null
      if (await fileExists(outAbs)) backupPath = (await writeDocxWithBackup(outAbs, buffer)).backupPath
      else await atomicWrite(outAbs, buffer)
      return {
        content: JSON.stringify(
          {
            path: rel(outAbs),
            source: rel(abs),
            blocks: model.blockCount(),
            backup: backupPath ? rel(backupPath) : null,
            mode: "rewrite",
          },
          null,
          2,
        ),
        metadata: { path: rel(outAbs), blocks: model.blockCount() },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_append_markdown
  // ---------------------------------------------------------------------------
  tools.push({
    name: "append_markdown",
    description:
      "Shortcut: append (or insert before block `index`) a markdown fragment into an existing .docx, preserving everything already in the document. Supported markdown: ATX headings (#..######) -> Heading1-6; paragraphs with **bold**, *italic*, ***bold italic***, ~~strike~~, `code`, [links](url), ![images](path){width=8cm height=5cm}, autolinks, hard breaks; nested ordered/unordered lists and task lists; GFM pipe tables (first row = header); > blockquotes; ``` fenced code blocks; --- horizontal rule; $$display math$$ / $inline math$ (LaTeX subset); [TOC] table of contents field; a line containing \\pagebreak for a page break; {{page}} / {{pages}} page-number fields. Relative image paths resolve against the project directory. Previous file is backed up to <file>.bak.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        markdown: { type: "string", description: "Markdown content to insert." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: "Insert before this 1-based block number; omit or \"end\" to append." },
        style: { type: "string", description: "Optional paragraph style ID applied to inserted paragraphs that have no style of their own." },
      },
      required: ["path", "markdown"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" })
      const model = await DocumentModel.load(abs)
      const results = await applyEditOps(
        model,
        [{ op: "insert_markdown", index: input.index, markdown: input.markdown, style: input.style }],
        { baseDir },
      )
      setUpdateFields(model.pkg, true)
      const buffer = await model.pkg.toBuffer()
      const { backupPath } = await writeDocxWithBackup(abs, buffer)
      return {
        content: JSON.stringify(
          { path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] },
          null,
          2,
        ),
        metadata: { path: rel(abs), blocks: model.blockCount() },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_add_table
  // ---------------------------------------------------------------------------
  tools.push({
    name: "add_table",
    description:
      "Shortcut: insert a table into a .docx. rows is a 2D array of cell strings (inline markdown allowed). When header=true (default) the first row is styled as a header row (bold, shaded, repeats on page breaks). Use columnWidths (cm) or alignments to control layout, or docx_edit ops (update_table_cell, add_table_row, merge_table_cells...) to change it later.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        rows: { type: "array", items: { type: "array", items: { type: "string" } }, description: "Table cells row by row." },
        header: { type: "boolean", description: "Treat the first row as a header row (default true)." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: "Insert before this block number; omit to append." },
        style: { type: "string", description: "Table style ID (default TableGrid)." },
        columnWidths: { type: "array", items: { type: ["number", "string"] }, description: "Column widths in cm (numbers) or unit strings." },
        alignments: { type: "array", items: { type: "string", enum: ["left", "center", "right"] }, description: "Per-column cell alignment." },
        align: { type: "string", enum: ["left", "center", "right"], description: "Table alignment." },
      },
      required: ["path", "rows"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" })
      const model = await DocumentModel.load(abs)
      const op = {
        op: "insert_table",
        index: input.index,
        rows: input.rows,
        header: input.header,
        style: input.style,
        columnWidths: input.columnWidths,
        alignments: input.alignments,
        align: input.align,
      }
      const results = await applyEditOps(model, [op], { baseDir })
      const buffer = await model.pkg.toBuffer()
      const { backupPath } = await writeDocxWithBackup(abs, buffer)
      return {
        content: JSON.stringify({ path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] }, null, 2),
        metadata: { path: rel(abs), blocks: model.blockCount() },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_add_image
  // ---------------------------------------------------------------------------
  tools.push({
    name: "add_image",
    description:
      "Shortcut: insert an image (png/jpeg/gif/bmp/webp) as its own centered paragraph. image may be a path relative to the project directory, an absolute path, an http(s) URL, or a data:image/...;base64,... URL. width/height are in cm (numbers) or unit strings; when only one is given the aspect ratio is kept; defaults to natural size fitted to the page text width.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        image: { type: "string", description: "Image path, URL or data URL." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: "Insert before this block number; omit to append." },
        width: { type: ["number", "string"], description: "Width (cm number or unit string like \"8cm\", \"300px\")." },
        height: { type: ["number", "string"], description: "Height (cm number or unit string)." },
        align: { type: "string", enum: ["left", "center", "right"] },
        alt: { type: "string", description: "Alternative text." },
      },
      required: ["path", "image"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" })
      const model = await DocumentModel.load(abs)
      const results = await applyEditOps(
        model,
        [{ op: "insert_image", index: input.index, image: input.image, width: input.width, height: input.height, align: input.align, alt: input.alt }],
        { baseDir },
      )
      const buffer = await model.pkg.toBuffer()
      const { backupPath } = await writeDocxWithBackup(abs, buffer)
      return {
        content: JSON.stringify({ path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] }, null, 2),
        metadata: { path: rel(abs), blocks: model.blockCount() },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_export_pdf
  // ---------------------------------------------------------------------------
  tools.push({
    name: "export_pdf",
    description:
      "Export a .docx (or .doc) to PDF with high fidelity. Uses Microsoft Word COM automation on Windows when Word is installed, otherwise LibreOffice (soffice --headless) on Windows/Linux/macOS. Requires one of them to be installed (plugin options: sofficePath, disableWordCom). The PDF is written next to the source as <name>.pdf unless outputPath is given.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Source .docx (or .doc) path." },
        outputPath: { type: "string", description: "Optional output .pdf path." },
        renderer: { type: "string", enum: ["auto", "word-com", "libreoffice"], description: "Force a specific exporter (default auto)." },
      },
      required: ["path"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx" && kind !== "doc") throw new DocxError(`${rel(abs)} is not a Word document.`, { code: "EFORMAT" })
      let outAbs = input.outputPath ? resolvePath(input.outputPath) : abs.replace(/\.[^.\\/]+$/, "") + ".pdf"
      if (path.extname(outAbs).toLowerCase() !== ".pdf") outAbs += ".pdf"
      const res = await exportDocumentPdf({ filePath: abs, outputPath: outAbs, renderer: input.renderer || "auto", config: renderConfig })
      return {
        content: JSON.stringify({ pdf: rel(outAbs), renderer: res.renderer, bytes: res.bytes ?? null }, null, 2),
        metadata: { pdf: rel(outAbs), renderer: res.renderer },
      }
    },
  })

  // ---------------------------------------------------------------------------
  // docx_render_page
  // ---------------------------------------------------------------------------
  tools.push({
    name: "render_page",
    description:
      "Render selected pages of a Word document to PNG images so you can visually judge layout, styles, alignment, spacing and page breaks. This is a direct tool (not routed through Code Mode execute) and returns the PNGs as image attachments, so you can see them directly. The PNGs are also saved under .docx-preview/<name>/page-N.png next to the document by default; if an image is not visible in your context, call the read tool on its saved path (e.g. read {path: \"demo/.docx-preview/report/page-1.png\"}) to view it. Renderer chain (auto): word-com (Windows + Microsoft Word, highest fidelity) -> libreoffice (soffice, high fidelity) -> headless-html (docx -> HTML -> Paged.js -> headless Chromium from the Playwright cache; medium fidelity, approximate layout for complex elements, watermarks not drawn, TOC shown as placeholder). Pagination of the renderer is authoritative for page numbers; the document text itself is not modified.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Source .docx path." },
        pages: { type: ["string", "integer"], description: 'Pages to render: "1", "2-4", "1,3,5" or "all" (default "1").' },
        dpi: { type: "integer", minimum: 72, maximum: 300, description: "Resolution in DPI (default 150)." },
        maxPages: { type: "integer", minimum: 1, maximum: 30, description: "Maximum images returned per call (default 5; extra requested pages are truncated with a note)." },
        outputDir: { type: "string", description: "Directory for saved PNGs (default: .docx-preview/<name>/ next to the document)." },
        renderer: { type: "string", enum: ["auto", "word-com", "libreoffice", "headless-html"], description: "Force a specific renderer (default auto)." },
      },
      required: ["path"],
      additionalProperties: false,
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path)
      if (kind !== "docx" && kind !== "doc") throw new DocxError(`${rel(abs)} is not a Word document.`, { code: "EFORMAT" })
      const res = await renderDocumentPages({
        filePath: abs,
        pages: input.pages === undefined || input.pages === null ? "1" : String(input.pages),
        dpi: input.dpi,
        maxPages: input.maxPages,
        renderer: input.renderer || "auto",
        config: renderConfig,
      })
      const name = path.basename(abs).replace(/\.[^.]+$/, "")
      const outDir = input.outputDir ? resolvePath(input.outputDir) : path.join(path.dirname(abs), ".docx-preview", name)
      await fs.mkdir(outDir, { recursive: true })
      const files = []
      for (const image of res.images) {
        const file = path.join(outDir, `page-${image.page}.png`)
        await atomicWrite(file, image.buffer)
        files.push({ page: image.page, file, buffer: image.buffer })
      }
      const summary = {
        path: rel(abs),
        renderer: res.renderer,
        pageCount: res.pageCount,
        pages: res.pages,
        dpi: res.dpi,
        saved: files.map((f) => rel(f.file)),
        truncated: res.truncated,
        ...(res.truncated ? { truncationNote: `Requested ${res.requestedPages} pages but maxPages=${res.maxPages}; only the first ${res.pages.length} were rendered. Call again with 1-based pages to see the rest.` } : {}),
        warnings: res.warnings?.length ? res.warnings : undefined,
        note:
          "PNG images are attached to this tool result (base64 image/png file parts). If you cannot see them in your context, " +
          "call the read tool on each path in `saved` to view the page images, then edit and render again after changes.",
      }
      // Image file parts use base64 data URLs: OpenCode keeps data: parts in Code Mode's
      // outer files array (file:// URIs are dropped there) and relays them as attachments
      // for direct tool calls such as this one.
      const content = [
        { type: "text", text: JSON.stringify(summary, null, 2) },
        ...files.map((f) => ({
          type: "file",
          uri: `data:image/png;base64,${f.buffer.toString("base64")}`,
          mime: "image/png",
          name: `page-${f.page}.png`,
        })),
      ]
      return {
        content,
        metadata: { renderer: res.renderer, pageCount: res.pageCount, pages: res.pages, files: files.map((f) => rel(f.file)) },
      }
    },
  })

  return withErrorHints(tools)
}

/**
 * OpenCode surfaces only error.message from a failing tool, so fold DocxError.hint
 * into the message to make remediation advice (e.g. sofficePath) visible to the model.
 */
function withErrorHints(tools) {
  return tools.map((tool) => ({
    ...tool,
    execute: async (input, context) => {
      try {
        return await tool.execute(input, context)
      } catch (error) {
        if (error instanceof DocxError && error.hint && !String(error.message).includes("Hint:")) {
          const base = String(error.message).replace(/[.\s]+$/, "")
          throw new DocxError(`${base}.\nHint: ${error.hint}`, { code: error.code, cause: error })
        }
        throw error
      }
    },
  }))
}

export { PLUGIN_ID, PLUGIN_VERSION, errorMessage, DocxPackage, parseLengthToCm, applyPageSetupToSectPr, withErrorHints }
