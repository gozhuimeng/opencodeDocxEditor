import { ORDER, NS, REL } from "../../constants.js"
import { DocxError } from "../../errors.js"
import { cmToEmu, cmToTwips, parseLengthToCm, parseLengthToTwips, getContentWidthTwips } from "../page.js"
import {
  attr,
  childElements,
  el,
  ensureChild,
  firstChild,
  firstDescendant,
  insertOrdered,
  descendants,
  parseXml,
} from "../xml.js"

// -----------------------------------------------------------------------------
// Run properties
// -----------------------------------------------------------------------------

const HIGHLIGHT_COLORS = new Set([
  "yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen",
  "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black", "white",
])

function normalizeColor(value) {
  if (typeof value !== "string") return null
  const c = value.trim().replace(/^#/, "")
  if (/^[0-9a-fA-F]{6}$/.test(c)) return c.toUpperCase()
  if (/^[0-9a-fA-F]{3}$/.test(c)) return c.split("").map((ch) => ch + ch).join("").toUpperCase()
  return null
}

function removeIfEmpty(parent, node) {
  if (!node || node.parentNode !== parent) return
  if ((node.attributes?.length ?? 0) === 0 && childElements(node).length === 0) parent.removeChild(node)
}

function removeChildTag(parent, qname) {
  const node = firstChild(parent, qname)
  if (node) parent.removeChild(node)
}

/**
 * Apply character formatting to a w:rPr element.
 * @param {Document} doc
 * @param {Element} rPr
 * @param {object} fmt
 */
export function applyRunFormat(doc, rPr, fmt = {}) {
  const setToggle = (name, value) => {
    if (value === undefined) return
    const existing = firstChild(rPr, `w:${name}`)
    if (value === null) {
      if (existing) rPr.removeChild(existing)
      return
    }
    if (value === true) {
      ensureChild(rPr, `w:${name}`, ORDER.rPr)
    } else if (value === false) {
      if (existing) rPr.removeChild(existing)
      else {
        // Explicitly disable inherited formatting.
        insertOrdered(rPr, el(doc, `w:${name}`, { "w:val": "0" }), ORDER.rPr)
      }
    }
  }
  setToggle("b", fmt.bold)
  setToggle("i", fmt.italic)
  setToggle("strike", fmt.strike)
  if (fmt.underline !== undefined) {
    if (fmt.underline === null) removeChildTag(rPr, "w:u")
    else {
      const node = ensureChild(rPr, "w:u", ORDER.rPr)
      if (fmt.underline === false) node.setAttribute("w:val", "none")
      else if (typeof fmt.underline === "string") node.setAttribute("w:val", fmt.underline)
      else node.setAttribute("w:val", "single")
    }
  }
  if (fmt.color !== undefined) {
    if (fmt.color === null) removeChildTag(rPr, "w:color")
    else {
      const color = normalizeColor(fmt.color)
      if (!color) throw new DocxError(`Invalid color "${fmt.color}". Use a hex value like "FF0000".`, { code: "ECOLOR" })
      ensureChild(rPr, "w:color", ORDER.rPr).setAttribute("w:val", color)
    }
  }
  if (fmt.highlight !== undefined) {
    if (fmt.highlight === null) removeChildTag(rPr, "w:highlight")
    else {
      const node = ensureChild(rPr, "w:highlight", ORDER.rPr)
      if (!HIGHLIGHT_COLORS.has(fmt.highlight)) {
        throw new DocxError(`Invalid highlight color "${fmt.highlight}".`, { code: "ECOLOR" })
      }
      node.setAttribute("w:val", fmt.highlight)
    }
  }
  if (fmt.size !== undefined) {
    if (fmt.size === null) {
      removeChildTag(rPr, "w:sz")
      removeChildTag(rPr, "w:szCs")
    } else {
      const halfPoints = Math.round(Number(fmt.size) * 2)
      if (!Number.isFinite(halfPoints) || halfPoints <= 0) throw new DocxError(`Invalid font size "${fmt.size}".`, { code: "EFONT" })
      ensureChild(rPr, "w:sz", ORDER.rPr).setAttribute("w:val", String(halfPoints))
      ensureChild(rPr, "w:szCs", ORDER.rPr).setAttribute("w:val", String(halfPoints))
    }
  }
  if (fmt.font !== undefined) {
    if (fmt.font === null) {
      removeChildTag(rPr, "w:rFonts")
    } else {
      const rFonts = ensureChild(rPr, "w:rFonts", ORDER.rPr)
      if (typeof fmt.font === "string") {
        rFonts.setAttribute("w:ascii", fmt.font)
        rFonts.setAttribute("w:hAnsi", fmt.font)
        rFonts.setAttribute("w:eastAsia", fmt.font)
        rFonts.setAttribute("w:cs", fmt.font)
      } else if (fmt.font && typeof fmt.font === "object") {
        for (const key of ["ascii", "hAnsi", "eastAsia", "cs"]) {
          if (fmt.font[key] === undefined) continue
          if (fmt.font[key] === null) rFonts.removeAttribute(`w:${key}`)
          else rFonts.setAttribute(`w:${key}`, fmt.font[key])
        }
      }
      removeIfEmpty(rPr, rFonts)
    }
  }
  if (fmt.superscript === null) removeChildTag(rPr, "w:vertAlign")
  else if (fmt.superscript === true) ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", "superscript")
  if (fmt.subscript === null) removeChildTag(rPr, "w:vertAlign")
  else if (fmt.subscript === true) ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", "subscript")
  if (fmt.vertAlign !== undefined) {
    if (fmt.vertAlign === null || fmt.vertAlign === false) {
      removeChildTag(rPr, "w:vertAlign")
    } else {
      ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", String(fmt.vertAlign))
    }
  }
  if (fmt.shading !== undefined) {
    if (fmt.shading === null || fmt.shading === false) removeChildTag(rPr, "w:shd")
    else if (fmt.shading) {
      const shd = ensureChild(rPr, "w:shd", ORDER.rPr)
      shd.setAttribute("w:val", "clear")
      shd.setAttribute("w:color", "auto")
      shd.setAttribute("w:fill", normalizeColor(fmt.shading) ?? "F2F2F2")
    }
  }
  if (fmt.style !== undefined) {
    if (fmt.style === null) removeChildTag(rPr, "w:rStyle")
    else ensureChild(rPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", fmt.style)
  }
  return rPr
}

/**
 * Create a w:r with formatted text (handles \n and \t).
 * @param {Document} doc
 * @param {string} text
 * @param {object} [fmt]
 * @param {{ preserve?: boolean }} [opts]
 */
export function makeRun(doc, text, fmt = {}, opts = {}) {
  const r = doc.createElement("w:r")
  const fmtEntries = Object.entries(fmt).filter(([, v]) => v !== undefined && v !== null)
  if (fmtEntries.length > 0) {
    const rPr = insertOrdered(r, doc.createElement("w:rPr"), [])
    applyRunFormat(doc, rPr, fmt)
  }
  appendRunContent(doc, r, String(text))
  return r
}

/** Append text (with \n -> w:br, \t -> w:tab) to a w:r. */
export function appendRunContent(doc, r, text) {
  const parts = String(text).split(/(\n|\t)/)
  for (const part of parts) {
    if (part === "\n") r.appendChild(doc.createElement("w:br"))
    else if (part === "\t") r.appendChild(doc.createElement("w:tab"))
    else if (part.length > 0) {
      const t = doc.createElement("w:t")
      if (/^\s|\s$/.test(part) || part.includes("  ")) t.setAttribute("xml:space", "preserve")
      t.appendChild(doc.createTextNode(part))
      r.appendChild(t)
    }
  }
}

/** Plain text-only run without rPr. */
export function textRun(doc, text) {
  return makeRun(doc, text)
}

/** Complex field runs (PAGE, NUMPAGES, TOC, ...). */
export function makeFieldRuns(doc, instr, placeholder = "1", fmt = {}) {
  const runs = []
  const runWith = (build) => {
    const r = doc.createElement("w:r")
    if (Object.keys(fmt).length > 0) {
      const rPr = insertOrdered(r, doc.createElement("w:rPr"), [])
      applyRunFormat(doc, rPr, fmt)
    }
    build(r)
    runs.push(r)
  }
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "begin" })))
  runWith((r) => {
    const instrText = el(doc, "w:instrText", { "xml:space": "preserve" })
    instrText.appendChild(doc.createTextNode(` ${instr} `))
    r.appendChild(instrText)
  })
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "separate" })))
  runWith((r) => appendRunContent(doc, r, placeholder))
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "end" })))
  return runs
}

export function makePageBreakRun(doc) {
  return el(doc, "w:r", null, el(doc, "w:br", { "w:type": "page" }))
}

// -----------------------------------------------------------------------------
// Paragraph properties
// -----------------------------------------------------------------------------

const ALIGN_MAP = {
  left: "left",
  center: "center",
  right: "right",
  justify: "both",
  both: "both",
  distribute: "distribute",
}

/**
 * Apply paragraph formatting to a w:pPr element.
 * @param {Document} doc
 * @param {Element} pPr
 * @param {object} opts
 */
export function applyParagraphProps(doc, pPr, opts = {}) {
  if (opts.style !== undefined) {
    if (opts.style === null || opts.style === false) removeChildTag(pPr, "w:pStyle")
    else ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", String(opts.style))
  }
  const setParagraphToggle = (tag, value) => {
    if (value === undefined) return
    const existing = firstChild(pPr, tag)
    if (value === null || value === false) {
      if (existing) pPr.removeChild(existing)
    } else if (value) {
      ensureChild(pPr, tag, ORDER.pPr)
    }
  }
  setParagraphToggle("w:keepNext", opts.keepNext)
  setParagraphToggle("w:keepLines", opts.keepLines)
  setParagraphToggle("w:pageBreakBefore", opts.pageBreakBefore)
  if (opts.numPr !== undefined) {
    if (opts.numPr === null || opts.numPr === false) removeChildTag(pPr, "w:numPr")
    else if (opts.numPr && typeof opts.numPr === "object") {
      const numPr = ensureChild(pPr, "w:numPr", ORDER.pPr)
      for (const c of childElements(numPr)) numPr.removeChild(c)
      numPr.appendChild(el(doc, "w:ilvl", { "w:val": String(opts.numPr.level ?? 0) }))
      numPr.appendChild(el(doc, "w:numId", { "w:val": String(opts.numPr.numId) }))
    }
  }
  if (opts.borderBottom !== undefined) {
    if (opts.borderBottom === null || opts.borderBottom === false) {
      const pBdr = firstChild(pPr, "w:pBdr")
      const bottom = pBdr ? firstChild(pBdr, "w:bottom") : null
      if (bottom) pBdr.removeChild(bottom)
      if (pBdr) removeIfEmpty(pPr, pBdr)
    } else if (opts.borderBottom) {
      const pBdr = ensureChild(pPr, "w:pBdr", ORDER.pPr)
      const old = firstChild(pBdr, "w:bottom")
      if (old) pBdr.removeChild(old)
      const b = opts.borderBottom
      pBdr.appendChild(
        el(doc, "w:bottom", {
          "w:val": b.val ?? "single",
          "w:sz": String(b.sz ?? 6),
          "w:space": String(b.space ?? 1),
          "w:color": b.color ?? "auto",
        }),
      )
      // pBdr children order: top, left, bottom, right
      const top = firstChild(pBdr, "w:top")
      if (top) pBdr.insertBefore(top, firstChild(pBdr, "w:left") ?? pBdr.firstChild)
    }
  }
  if (opts.shading !== undefined) {
    if (opts.shading === null || opts.shading === false) removeChildTag(pPr, "w:shd")
    else if (opts.shading) {
      const shd = ensureChild(pPr, "w:shd", ORDER.pPr)
      shd.setAttribute("w:val", "clear")
      shd.setAttribute("w:color", "auto")
      shd.setAttribute("w:fill", String(opts.shading).replace(/^#/, "").toUpperCase())
    }
  }
  if (opts.spacing !== undefined) {
    if (opts.spacing === null || opts.spacing === false) {
      removeChildTag(pPr, "w:spacing")
    } else if (opts.spacing && typeof opts.spacing === "object") {
      const spacing = ensureChild(pPr, "w:spacing", ORDER.pPr)
      const s = opts.spacing
      const setAttr = (name, value, transform) => {
        if (value === undefined) return
        if (value === null) spacing.removeAttribute(`w:${name}`)
        else spacing.setAttribute(`w:${name}`, transform(value))
      }
      setAttr("before", s.before, (v) => String(Math.round(Number(v) * 20)))
      setAttr("after", s.after, (v) => String(Math.round(Number(v) * 20)))
      setAttr("beforeLines", s.beforeLines, (v) => String(Math.round(Number(v) * 100)))
      setAttr("afterLines", s.afterLines, (v) => String(Math.round(Number(v) * 100)))
      if (s.line !== undefined) {
        if (s.line === null) {
          spacing.removeAttribute("w:line")
          spacing.removeAttribute("w:lineRule")
        } else {
          spacing.setAttribute("w:line", String(Math.round(Number(s.line) * 240)))
          if (s.lineRule === null) spacing.removeAttribute("w:lineRule")
          else spacing.setAttribute("w:lineRule", s.lineRule ?? "auto")
        }
      } else if (s.lineRule !== undefined) {
        if (s.lineRule === null) spacing.removeAttribute("w:lineRule")
        else spacing.setAttribute("w:lineRule", String(s.lineRule))
      }
      if (s.linePt !== undefined) {
        if (s.linePt === null) {
          spacing.removeAttribute("w:line")
          spacing.removeAttribute("w:lineRule")
        } else {
          spacing.setAttribute("w:line", String(Math.round(Number(s.linePt) * 20)))
          spacing.setAttribute("w:lineRule", "exact")
        }
      }
      removeIfEmpty(pPr, spacing)
    }
  }
  if (opts.indent !== undefined) {
    if (opts.indent === null || opts.indent === false) {
      removeChildTag(pPr, "w:ind")
    } else if (opts.indent && typeof opts.indent === "object") {
      const ind = ensureChild(pPr, "w:ind", ORDER.pPr)
      const i = opts.indent
      const setLen = (key, value) => {
        if (value === undefined) return
        if (value === null) {
          ind.removeAttribute(`w:${key}`)
          return
        }
        ind.setAttribute(`w:${key}`, String(parseLengthToTwips(value, "cm")))
      }
      setLen("left", i.left)
      setLen("right", i.right)
      if (i.firstLine !== undefined) {
        if (i.firstLine === null) ind.removeAttribute("w:firstLine")
        else {
          setLen("firstLine", i.firstLine)
          ind.removeAttribute("w:hanging")
        }
      }
      if (i.hanging !== undefined) {
        if (i.hanging === null) ind.removeAttribute("w:hanging")
        else {
          setLen("hanging", i.hanging)
          ind.removeAttribute("w:firstLine")
        }
      }
      removeIfEmpty(pPr, ind)
    }
  }
  if (opts.align !== undefined) {
    if (opts.align === null || opts.align === false) {
      removeChildTag(pPr, "w:jc")
    } else {
      const mapped = ALIGN_MAP[String(opts.align).toLowerCase()]
      if (!mapped) throw new DocxError(`Invalid alignment "${opts.align}". Use left, center, right, justify.`, { code: "EALIGN" })
      ensureChild(pPr, "w:jc", ORDER.pPr).setAttribute("w:val", mapped)
    }
  }
  if (opts.outlineLevel !== undefined) {
    if (opts.outlineLevel === null) {
      removeChildTag(pPr, "w:outlineLvl")
    } else {
      const level = Number(opts.outlineLevel)
      if (!Number.isInteger(level) || level < 0 || level > 8) {
        throw new DocxError(`Invalid outlineLevel "${opts.outlineLevel}". Use an integer 0-8 (0 = Heading 1).`, { code: "EARGS" })
      }
      ensureChild(pPr, "w:outlineLvl", ORDER.pPr).setAttribute("w:val", String(level))
    }
  }
  return pPr
}

/**
 * Create a w:p element from options + runs.
 * @param {Document} doc
 * @param {object} opts
 * @param {Array<Node>} [runs]
 */
export function makeParagraph(doc, opts = {}, runs = []) {
  const p = doc.createElement("w:p")
  const hasProps =
    opts.style ||
    opts.align ||
    opts.spacing ||
    opts.indent ||
    opts.numPr ||
    opts.pageBreakBefore !== undefined ||
    opts.keepNext !== undefined ||
    opts.keepLines !== undefined ||
    opts.borderBottom ||
    opts.shading ||
    opts.outlineLevel !== undefined ||
    opts.sectPr ||
    opts.paragraphMarkFormat
  if (hasProps) {
    const pPr = insertOrdered(p, doc.createElement("w:pPr"), [])
    if (opts.paragraphMarkFormat) {
      const rPr = ensureChild(pPr, "w:rPr", ORDER.pPr)
      applyRunFormat(doc, rPr, opts.paragraphMarkFormat)
    }
    applyParagraphProps(doc, pPr, opts)
    if (opts.sectPr) {
      // sectPr must be inserted in schema order inside pPr.
      insertOrdered(pPr, opts.sectPr, ORDER.pPr)
    }
  }
  for (const run of runs) {
    if (run) p.appendChild(run)
  }
  return p
}

/** Create an empty paragraph carrying only a section break (sectPr). */
export function makeSectionBreakParagraph(doc, sectPr) {
  const p = doc.createElement("w:p")
  const pPr = insertOrdered(p, doc.createElement("w:pPr"), [])
  insertOrdered(pPr, sectPr, ORDER.pPr)
  return p
}

// -----------------------------------------------------------------------------
// Hyperlinks
// -----------------------------------------------------------------------------

/**
 * Create a w:hyperlink element with runs.
 * @param {Document} doc
 * @param {import("../package.js").DocxPackage} pkg
 * @param {string} partPath Owning part of the paragraph (document.xml / header / footer)
 * @param {{ href?: string, anchor?: string }} target
 * @param {Node[]} runs
 */
export function makeHyperlink(doc, pkg, partPath, target, runs) {
  if (target.anchor) {
    const link = el(doc, "w:hyperlink", { "w:anchor": target.anchor, "w:history": "1" })
    for (const r of runs) link.appendChild(r)
    return link
  }
  const href = target.href || ""
  const rId = pkg.ensureRelSync(partPath, { type: REL.hyperlink, target: href, targetMode: "External" })
  const link = el(doc, "w:hyperlink", { "r:id": rId, "w:history": "1" })
  for (const r of runs) link.appendChild(r)
  return link
}

// -----------------------------------------------------------------------------
// Images
// -----------------------------------------------------------------------------

/** Read pixel dimensions of common image formats. */
export function readImageDimensions(buffer) {
  if (!buffer || buffer.length < 16) return null
  try {
    // PNG
    if (buffer.length > 24 && buffer[0] === 0x89 && buffer[1] === 0x50 && buffer[2] === 0x4e && buffer[3] === 0x47) {
      return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) }
    }
    // GIF
    if (buffer[0] === 0x47 && buffer[1] === 0x49 && buffer[2] === 0x46) {
      return { width: buffer.readUInt16LE(6), height: buffer.readUInt16LE(8) }
    }
    // BMP
    if (buffer[0] === 0x42 && buffer[1] === 0x4d) {
      return { width: Math.abs(buffer.readInt32LE(18)), height: Math.abs(buffer.readInt32LE(22)) }
    }
    // JPEG
    if (buffer[0] === 0xff && buffer[1] === 0xd8) {
      let offset = 2
      while (offset + 9 < buffer.length) {
        if (buffer[offset] !== 0xff) {
          offset += 1
          continue
        }
        const marker = buffer[offset + 1]
        if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
          offset += 2
          continue
        }
        const len = buffer.readUInt16BE(offset + 2)
        const isSOF = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc
        if (isSOF) {
          return { width: buffer.readUInt16BE(offset + 7), height: buffer.readUInt16BE(offset + 5) }
        }
        offset += 2 + len
      }
    }
    // WebP (VP8X / VP8 / VP8L)
    if (buffer.toString("ascii", 0, 4) === "RIFF" && buffer.toString("ascii", 8, 12) === "WEBP") {
      const chunk = buffer.toString("ascii", 12, 16)
      if (chunk === "VP8X") {
        const w = 1 + (buffer[24] | (buffer[25] << 8) | (buffer[26] << 16))
        const h = 1 + (buffer[27] | (buffer[28] << 8) | (buffer[29] << 16))
        return { width: w, height: h }
      }
      if (chunk === "VP8 ") {
        return { width: buffer.readUInt16LE(26) & 0x3fff, height: buffer.readUInt16LE(28) & 0x3fff }
      }
      if (chunk === "VP8L") {
        const b = buffer.readUInt32LE(21)
        return { width: (b & 0x3fff) + 1, height: ((b >> 14) & 0x3fff) + 1 }
      }
    }
  } catch {
    return null
  }
  return null
}

export function nextDocPrId(doc) {
  let max = 0
  for (const node of descendants(doc.documentElement, "wp:docPr")) {
    const id = Number(attr(node, "id") ?? 0)
    if (Number.isFinite(id)) max = Math.max(max, id)
  }
  return max + 1
}

/**
 * Create an inline image run. Registers media and relationship in the package.
 * @param {import("../package.js").DocxPackage} pkg
 * @param {Document} doc Owning part document
 * @param {string} partPath Owning part path
 * @param {{ buffer: Buffer, ext: string, widthCm?: number, heightCm?: number, alt?: string, name?: string, maxWidthTwips?: number }} options
 */
export function makeImageRun(pkg, doc, partPath, options) {
  const media = pkg.addMedia(options.buffer, options.ext)
  const dims = readImageDimensions(options.buffer)
  const naturalW = dims?.width ?? 300
  const naturalH = dims?.height ?? 200
  const maxWidthCm = options.maxWidthTwips ? Number((options.maxWidthTwips / (1440 / 2.54)).toFixed(2)) : 14
  let widthCm = options.widthCm
  let heightCm = options.heightCm
  if (widthCm === undefined && heightCm === undefined) {
    widthCm = Math.min((naturalW / 96) * 2.54, maxWidthCm)
    heightCm = (widthCm * naturalH) / naturalW
  } else if (widthCm !== undefined && heightCm === undefined) {
    heightCm = (widthCm * naturalH) / naturalW
  } else if (heightCm === undefined && widthCm !== undefined) {
    heightCm = (widthCm * naturalH) / naturalW
  } else if (widthCm === undefined && heightCm !== undefined) {
    widthCm = (heightCm * naturalW) / naturalH
  }
  const cx = cmToEmu(widthCm)
  const cy = cmToEmu(heightCm)
  const target = `media/${media.path.split("/").pop()}`
  const rId = pkg.ensureRelSync(partPath, { type: REL.image, target })
  const docPrId = nextDocPrId(doc)
  const name = options.name || `Picture ${docPrId}`
  const descr = options.alt ? String(options.alt) : ""
  const drawingXml =
    `<w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${docPrId}" name="${escapeXmlAttr(name)}" descr="${escapeXmlAttr(descr)}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXmlAttr(name)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic>` +
    `</wp:inline></w:drawing>`
  const parsed = parseXmlFragment(doc, drawingXml)
  // Mark the drawing run as non-proofable text to keep Word quiet.
  const r = doc.createElement("w:r")
  const rPr = insertOrdered(r, doc.createElement("w:rPr"), [])
  rPr.appendChild(doc.createElement("w:noProof"))
  for (const child of childElements(parsed)) r.appendChild(child)
  return r
}

function escapeXmlAttr(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
}

/** Parse an XML fragment in the context of `doc` (namespaces must be declared in the fragment usage) and import it. */
export function parseXmlFragment(doc, fragmentXml) {
  const wrapped =
    `<root xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}" ` +
    `xmlns:m="${NS.m}" xmlns:v="${NS.v}" xmlns:o="${NS.o}" xmlns:w10="${NS.w10}" xmlns:mc="${NS.mc}" ` +
    `xmlns:w14="${NS.w14}" xmlns:w15="${NS.w15}">${fragmentXml}</root>`
  const parsed = parseXmlString(wrapped)
  const root = parsed.documentElement
  const frag = doc.createDocumentFragment()
  for (const child of childElements(root)) frag.appendChild(doc.importNode(child, true))
  return frag
}

function parseXmlString(xml) {
  return parseXml(xml, "fragment")
}

// -----------------------------------------------------------------------------
// Tables
// -----------------------------------------------------------------------------

/**
 * Create a w:tbl.
 * @param {Document} doc
 * @param {object} opts
 */
export function makeTable(doc, opts) {
  const rows = opts.rows ?? []
  const colCount = opts.columns ?? Math.max(0, ...rows.map((r) => r.length))
  const totalWidth = opts.totalWidthTwips ?? 9000
  const colWidths =
    opts.colWidthsTwips && opts.colWidthsTwips.length
      ? opts.colWidthsTwips
      : Array.from({ length: colCount }, () => Math.floor(totalWidth / Math.max(1, colCount)))

  const tbl = doc.createElement("w:tbl")
  const tblPr = insertOrdered(tbl, doc.createElement("w:tblPr"), [])
  ensureChild(tblPr, "w:tblStyle", ORDER.tblPr).setAttribute("w:val", opts.style || "TableGrid")
  const tblW = ensureChild(tblPr, "w:tblW", ORDER.tblPr)
  tblW.setAttribute("w:w", "0")
  tblW.setAttribute("w:type", "auto")
  if (opts.align) {
    const mapped = ALIGN_MAP[String(opts.align).toLowerCase()]
    if (mapped) ensureChild(tblPr, "w:jc", ORDER.tblPr).setAttribute("w:val", mapped)
  }
  if (opts.borders !== false) {
    const borders = ensureChild(tblPr, "w:tblBorders", ORDER.tblPr)
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      borders.appendChild(
        el(doc, `w:${side}`, {
          "w:val": "single",
          "w:sz": String(opts.borderSize ?? 4),
          "w:space": "0",
          "w:color": opts.borderColor ?? "auto",
        }),
      )
    }
  }
  ensureChild(tblPr, "w:tblLayout", ORDER.tblPr).setAttribute("w:type", "fixed")
  const mar = ensureChild(tblPr, "w:tblCellMar", ORDER.tblPr)
  for (const [side, w] of [
    ["top", 40], ["left", 100], ["bottom", 40], ["right", 100],
  ]) {
    mar.appendChild(el(doc, `w:${side}`, { "w:w": String(w), "w:type": "dxa" }))
  }
  ensureChild(tblPr, "w:tblLook", ORDER.tblPr).setAttribute("w:val", "04A0")

  const grid = doc.createElement("w:tblGrid")
  for (const w of colWidths) grid.appendChild(el(doc, "w:gridCol", { "w:w": String(w) }))
  tbl.appendChild(grid)

  rows.forEach((row, rowIndex) => {
    const tr = doc.createElement("w:tr")
    const trPr = insertOrdered(tr, doc.createElement("w:trPr"), [])
    if (rowIndex === 0 && opts.header) trPr.appendChild(doc.createElement("w:tblHeader"))
    row.forEach((cell, colIndex) => {
      const tc = doc.createElement("w:tc")
      const tcPr = insertOrdered(tc, doc.createElement("w:tcPr"), [])
      const width = colWidths[colIndex] ?? colWidths[colWidths.length - 1] ?? 2000
      const tcW = ensureChild(tcPr, "w:tcW", ORDER.tcPr)
      tcW.setAttribute("w:w", String(width))
      tcW.setAttribute("w:type", "dxa")
      if (rowIndex === 0 && opts.header && opts.headerShading !== false) {
        const shd = ensureChild(tcPr, "w:shd", ORDER.tcPr)
        shd.setAttribute("w:val", "clear")
        shd.setAttribute("w:color", "auto")
        shd.setAttribute("w:fill", "E8EDF5")
      }
      if (cell && cell.gridSpan > 1) {
        ensureChild(tcPr, "w:gridSpan", ORDER.tcPr).setAttribute("w:val", String(cell.gridSpan))
      }
      if (cell && cell.vMerge) {
        const vMerge = ensureChild(tcPr, "w:vMerge", ORDER.tcPr)
        if (cell.vMerge === "restart") vMerge.setAttribute("w:val", "restart")
        else vMerge.removeAttribute("w:val")
      }
      ensureChild(tcPr, "w:vAlign", ORDER.tcPr).setAttribute("w:val", "center")
      const paragraphs =
        cell && Array.isArray(cell.paragraphs) && cell.paragraphs.length
          ? cell.paragraphs
          : [makeParagraph(doc, { spacing: { before: 0, after: 0, line: 1.15 } }, [makeRun(doc, "")])]
      for (const p of paragraphs) tc.appendChild(p)
      tr.appendChild(tc)
    })
    tbl.appendChild(tr)
  })
  return tbl
}

/** Build the default cell paragraph list from cell tokens. */
export function makeCellParagraph(doc, runs, opts = {}) {
  return makeParagraph(
    doc,
    {
      spacing: { before: 1, after: 1, line: 1.15 },
      align: opts.align,
      paragraphMarkFormat: opts.header ? { bold: true } : undefined,
    },
    runs,
  )
}

export { getContentWidthTwips, cmToTwips, parseLengthToCm, parseLengthToTwips, firstDescendant }
