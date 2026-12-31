import fs from "node:fs/promises"
import path from "node:path"
import { DocxError } from "../../errors.js"
import { allocateListNum } from "./numbering.js"
import {
  appendRunContent,
  applyParagraphProps,
  applyRunFormat,
  makeCellParagraph,
  makeFieldRuns,
  makeHyperlink,
  makeImageRun,
  makePageBreakRun,
  makeParagraph,
  makeRun,
  makeTable,
  parseXmlFragment,
} from "./builder.js"
import { latexToOmmlXml } from "./formula.js"
import { parseLengthToCm } from "../page.js"
import { ensureChild, firstChild, insertOrdered } from "../xml.js"
import { ORDER } from "../../constants.js"
import { setUpdateFields } from "./parts.js"

const HEADING_DIRECT_FORMATS = {
  1: { bold: true, color: "1F3864", size: 16 },
  2: { bold: true, color: "2F5496", size: 14 },
  3: { bold: true, color: "2F5496", size: 13 },
  4: { bold: true, color: "2F5496", size: 12 },
  5: { bold: true, color: "2F5496", size: 11 },
  6: { bold: true, italic: true, color: "595959", size: 11 },
}

export function sniffImageExt(buffer) {
  if (!buffer || buffer.length < 12) return null
  if (buffer[0] === 0x89 && buffer[1] === 0x50 && buffer[2] === 0x4e && buffer[3] === 0x47) return "png"
  if (buffer[0] === 0xff && buffer[1] === 0xd8) return "jpeg"
  if (buffer[0] === 0x47 && buffer[1] === 0x49 && buffer[2] === 0x46) return "gif"
  if (buffer[0] === 0x42 && buffer[1] === 0x4d) return "bmp"
  if (buffer.toString("ascii", 0, 4) === "RIFF" && buffer.toString("ascii", 8, 12) === "WEBP") return "webp"
  return null
}

const SUPPORTED_IMAGE_EXTS = new Set(["png", "jpeg", "gif", "bmp", "webp"])

function normalizeImageExt(ext) {
  const value = String(ext || "").toLowerCase()
  if (value === "jpg" || value === "pjpeg") return "jpeg"
  return SUPPORTED_IMAGE_EXTS.has(value) ? value : null
}

function extFromName(name) {
  const m = /\.([a-zA-Z0-9]+)$/.exec(name || "")
  if (!m) return null
  return normalizeImageExt(m[1])
}

function extFromMime(mime) {
  const subtype = String(mime || "").toLowerCase().replace(/^image\//, "").split("+")[0]
  return normalizeImageExt(subtype)
}

/**
 * Load image bytes from a local path, data URL, or http(s) URL.
 * @returns {Promise<{ buffer: Buffer, ext: string, name: string }>}
 */
export async function loadImage(src, baseDir) {
  const value = String(src ?? "").trim()
  if (!value) throw new DocxError("Empty image source.", { code: "EIMAGE" })
  if (/^data:/i.test(value)) {
    const dataUrl = /^data:(image\/[a-zA-Z0-9.+-]+)(?:;[^,;]*)*;base64,([\s\S]+)$/i.exec(value)
    if (!dataUrl) {
      throw new DocxError('Unsupported data URL image. Use "data:image/png;base64,<base64 data>" (png, jpeg, gif, bmp or webp).', {
        code: "EIMAGE",
      })
    }
    const mime = dataUrl[1].toLowerCase()
    const base64 = dataUrl[2].replace(/\s+/g, "")
    const buffer = Buffer.from(base64, "base64")
    if (!buffer || buffer.length === 0) {
      throw new DocxError(`Inline image data URL is empty or not valid base64 (${mime}).`, { code: "EIMAGE" })
    }
    const ext = sniffImageExt(buffer) ?? extFromMime(mime)
    if (!ext) throw new DocxError(`Unsupported inline image type "${mime}". Supported: png, jpeg, gif, bmp, webp.`, { code: "EIMAGE" })
    return { buffer, ext, name: `image.${ext}` }
  }
  if (/^https?:\/\//i.test(value)) {
    let response
    try {
      response = await fetch(value, { signal: AbortSignal.timeout(30_000) })
    } catch (error) {
      throw new DocxError(`Failed to download image ${value}: ${error instanceof Error ? error.message : String(error)}`, {
        code: "EIMAGE",
      })
    }
    if (!response.ok) throw new DocxError(`Failed to download image ${value}: HTTP ${response.status}`, { code: "EIMAGE" })
    const buffer = Buffer.from(await response.arrayBuffer())
    if (buffer.length > 30 * 1024 * 1024) throw new DocxError(`Image ${value} is larger than 30MB.`, { code: "EIMAGE" })
    const ext = sniffImageExt(buffer) ?? extFromName(new URL(value).pathname)
    if (!ext) throw new DocxError(`Unsupported image format at ${value}. Supported: png, jpeg, gif, bmp, webp.`, { code: "EIMAGE" })
    return { buffer, ext, name: path.basename(new URL(value).pathname) || `image.${ext}` }
  }
  const filePath = path.isAbsolute(value) ? value : path.resolve(baseDir || process.cwd(), value)
  let buffer
  try {
    buffer = await fs.readFile(filePath)
  } catch (error) {
    throw new DocxError(`Image not found: "${value}" (resolved to ${filePath}): ${error instanceof Error ? error.message : String(error)}`, {
      code: "EIMAGE",
    })
  }
  const ext = sniffImageExt(buffer) ?? extFromName(filePath)
  if (!ext) {
    throw new DocxError(`Unsupported image format "${value}". Supported: png, jpeg, gif, bmp, webp.`, { code: "EIMAGE" })
  }
  return { buffer, ext, name: path.basename(filePath) }
}

function marksToFormat(marks = {}, extra = {}) {
  const fmt = { ...extra }
  if (marks.bold) fmt.bold = true
  if (marks.italic) fmt.italic = true
  if (marks.underline) fmt.underline = true
  if (marks.strike) fmt.strike = true
  if (marks.code) {
    fmt.font = "Consolas"
    fmt.size = 10
    fmt.shading = "F2F2F2"
    fmt.color = "1F3864"
  }
  if (marks.color) fmt.color = marks.color
  if (marks.size) fmt.size = marks.size
  if (marks.font) fmt.font = marks.font
  if (marks.highlight) fmt.highlight = marks.highlight
  if (marks.superscript) fmt.superscript = true
  if (marks.subscript) fmt.subscript = true
  if (marks.style) fmt.style = marks.style
  return fmt
}

/**
 * Convert inline tokens into OOXML nodes (runs, hyperlinks, math).
 * @param {Array<object>} tokens
 * @param {{ pkg: any, doc: Document, partPath: string, baseDir: string, extraMarks?: object, maxWidthTwips?: number }} ctx
 */
export async function tokensToNodes(tokens, ctx) {
  const nodes = []
  const extra = ctx.extraMarks || {}
  for (const token of tokens ?? []) {
    if (!token) continue
    if (token.type === "text") {
      const text = token.text
      if (!text) continue
      nodes.push(makeRun(ctx.doc, text, marksToFormat(token.marks, extra)))
    } else if (token.type === "break") {
      nodes.push(makeRun(ctx.doc, "\n", extra))
    } else if (token.type === "field") {
      const fmt = marksToFormat(token.marks, extra)
      nodes.push(...makeFieldRuns(ctx.doc, token.instr, token.placeholder || "1", fmt))
    } else if (token.type === "link") {
      const childCtx = { ...ctx, extraMarks: extra }
      const children = await tokensToNodes(token.children, childCtx)
      // Apply Hyperlink character style to text runs without their own style unless they already have formatting.
      for (const child of children) {
        if (child.tagName !== "w:r") continue
        const rPr = firstChild(child, "w:rPr") ?? insertOrdered(child, ctx.doc.createElement("w:rPr"), [])
        if (!firstChild(rPr, "w:rStyle")) applyRunFormat(ctx.doc, rPr, { style: "Hyperlink" })
      }
      nodes.push(makeHyperlink(ctx.doc, ctx.pkg, ctx.partPath, { href: token.href, anchor: token.anchor }, children))
    } else if (token.type === "image") {
      const loaded = await loadImage(token.src, ctx.baseDir)
      const widthCm = token.width !== undefined ? parseLengthToCm(token.width, "cm") : undefined
      const heightCm = token.height !== undefined ? parseLengthToCm(token.height, "cm") : undefined
      nodes.push(
        makeImageRun(ctx.pkg, ctx.doc, ctx.partPath, {
          buffer: loaded.buffer,
          ext: loaded.ext,
          widthCm,
          heightCm,
          alt: token.alt || loaded.name,
          name: loaded.name,
          maxWidthTwips: ctx.maxWidthTwips,
        }),
      )
    } else if (token.type === "math") {
      const frag = parseXmlFragment(ctx.doc, latexToOmmlXml(token.latex, false))
      for (const child of Array.from(frag.childNodes)) nodes.push(child)
    } else if (token.type === "text") {
      nodes.push(makeRun(ctx.doc, token.text, marksToFormat(token.marks, extra)))
    }
  }
  return nodes
}

/**
 * Create a TOC field paragraph.
 * @param {Document} doc
 * @param {{ minLevel?: number, maxLevel?: number, hyperlinks?: boolean, placeholder?: string }} [opts]
 */
export function makeTocParagraph(doc, opts = {}) {
  const minLevel = Math.min(6, Math.max(1, Number(opts.minLevel ?? 1)))
  const maxLevel = Math.min(6, Math.max(minLevel, Number(opts.maxLevel ?? 3)))
  const instr = `TOC \\o "${minLevel}-${maxLevel}"${opts.hyperlinks === false ? "" : " \\h"} \\z \\u`
  const placeholder = opts.placeholder || "Table of Contents (right-click and choose Update Field in Word)"
  return makeParagraph(doc, { spacing: { before: 6, after: 6 } }, makeFieldRuns(doc, instr, placeholder))
}

/**
 * Convert markdown blocks to OOXML block elements (w:p / w:tbl).
 * Async because images may need to be read / downloaded.
 * @param {Array<object>} blocks
 * @param {{ pkg: any, doc: Document, partPath: string, baseDir?: string, maxWidthTwips?: number, quote?: boolean }} ctx
 * @returns {Promise<Element[]>}
 */
export async function renderBlocks(blocks, ctx) {
  const doc = ctx.doc
  const out = []
  for (const block of blocks ?? []) {
    const elements = await renderBlock(block, ctx)
    for (const el of elements) out.push(el)
  }
  return out
}

async function renderBlock(block, ctx) {
  const doc = ctx.doc
  const baseCtx = {
    pkg: ctx.pkg,
    doc,
    partPath: ctx.partPath,
    baseDir: ctx.baseDir || process.cwd(),
    maxWidthTwips: ctx.maxWidthTwips,
  }
  switch (block.type) {
    case "heading": {
      const level = Math.min(6, Math.max(1, Number(block.level) || 1))
      const runs = await tokensToNodes(block.tokens, baseCtx)
      return [
        makeParagraph(
          doc,
          {
            style: `Heading${level}`,
            outlineLevel: level - 1,
            keepNext: true,
            keepLines: true,
            spacing: { before: [17, 13, 12, 11, 10, 9][level - 1], after: [8, 6, 5, 4, 3, 3][level - 1] },
          },
          runs,
        ),
      ]
    }
    case "paragraph": {
      const runs = await tokensToNodes(block.tokens, baseCtx)
      const meaningful = (block.tokens ?? []).filter((t) => !(t.type === "text" && !t.text.trim()))
      const imagesOnly = meaningful.length > 0 && meaningful.every((t) => t.type === "image")
      return [makeParagraph(doc, imagesOnly ? { align: "center", spacing: { before: 4, after: 4 } } : {}, runs)]
    }
    case "code": {
      const lines = String(block.text ?? "").split("\n")
      const paragraph = makeParagraph(
        doc,
        { shading: "F2F2F2", spacing: { before: 4, after: 4, line: 1.15 }, indent: { left: 0.25, right: 0.25 } },
        [makeRun(doc, lines.join("\n"), { font: "Consolas", size: 10, color: "1F1F1F" })],
      )
      return [paragraph]
    }
    case "quote": {
      const inner = await renderBlocks(block.blocks, ctx)
      for (const el of inner) {
        if (el.tagName !== "w:p") continue
        const pPr = firstChild(el, "w:pPr") ?? insertOrdered(el, doc.createElement("w:pPr"), [])
        const pStyle = firstChild(pPr, "w:pStyle")
        if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "Quote")
        else if (pStyle.getAttribute("w:val") === "Normal") pStyle.setAttribute("w:val", "Quote")
      }
      return inner
    }
    case "hr":
      return [makeParagraph(doc, { borderBottom: { val: "single", sz: 6, space: 1, color: "999999" } }, [])]
    case "pagebreak":
      return [makeParagraph(doc, {}, [makePageBreakRun(doc)])]
    case "toc": {
      setUpdateFields(ctx.pkg, true)
      return [makeTocParagraph(doc, { minLevel: 1, maxLevel: 3 })]
    }
    case "math": {
      const p = makeParagraph(doc, {})
      const frag = parseXmlFragment(doc, latexToOmmlXml(block.latex, true))
      for (const child of Array.from(frag.childNodes)) p.appendChild(child)
      return [p]
    }
    case "list": {
      const elements = []
      const levelState = []
      for (const item of block.items) {
        let state = levelState[item.level]
        if (!state || state.ordered !== item.ordered) {
          state = {
            ordered: item.ordered,
            numId: allocateListNum(ctx.pkg, {
              ordered: item.ordered,
              start: item.ordered ? Math.max(1, Number(item.number) || 1) : 1,
            }),
          }
          levelState[item.level] = state
          for (let l = item.level + 1; l < levelState.length; l += 1) levelState[l] = undefined
        }
        const runs = await tokensToNodes(item.tokens, baseCtx)
        elements.push(
          makeParagraph(
            doc,
            {
              style: "ListParagraph",
              numPr: { numId: state.numId, level: item.level },
              spacing: { after: 3 },
            },
            runs,
          ),
        )
      }
      return elements
    }
    case "table": {
      const colCount = Math.max(1, ...block.rows.map((r) => r.length))
      const totalWidth = ctx.maxWidthTwips || 9000
      const colWidths = Array.from({ length: colCount }, () => Math.floor(totalWidth / colCount))
      const rows = []
      for (let r = 0; r < block.rows.length; r += 1) {
        const isHeader = block.header && r === 0
        const cells = []
        for (let c = 0; c < colCount; c += 1) {
          const tokens = block.rows[r][c] ?? []
          const runs = await tokensToNodes(tokens, { ...baseCtx, extraMarks: isHeader ? { bold: true } : {} })
          cells.push({
            paragraphs: [makeCellParagraph(doc, runs, { align: block.aligns?.[c] ?? "left", header: isHeader })],
          })
        }
        rows.push(cells)
      }
      return [makeTable(doc, { rows, header: Boolean(block.header), style: "TableGrid", colWidthsTwips: colWidths, totalWidthTwips: totalWidth })]
    }
    default: {
      if (typeof block.text === "string") return [makeParagraph(doc, {}, [makeRun(doc, block.text)])]
      return []
    }
  }
}

export { applyParagraphProps, applyRunFormat, appendRunContent }
