import { CT, REL } from "../constants.js"
import { DocxError } from "../errors.js"
import { readPageSetup, twipsToCm } from "./page.js"
import { readNumberingMap } from "./ooxml/numbering.js"
import { ommlToText } from "./ooxml/formula.js"
import { collectTextRuns, paragraphStyleId, readStyles, styleChain, visibleText } from "./textmap.js"
import { attr, childElements, firstChild, firstDescendant } from "./xml.js"

/** Visible text of a paragraph where complex fields are rendered as {{INSTR}}. */
export function visibleTextWithFields(p) {
  let out = ""
  let field = null
  let inResult = false
  const visit = (node) => {
    for (const child of childElements(node)) {
      const tag = child.tagName
      if (tag === "w:pPr" || tag === "w:rPr" || tag === "w:del" || tag === "w:moveFrom") continue
      if (tag === "w:fldChar") {
        const type = attr(child, "w:fldCharType")
        if (type === "begin") {
          field = ""
          inResult = false
        } else if (type === "separate") {
          if (field !== null) out += `{{${field.trim()}}}`
          inResult = true
        } else if (type === "end") {
          if (field !== null && !inResult) out += `{{${field.trim()}}}`
          field = null
          inResult = false
        }
        continue
      }
      if (tag === "w:instrText") {
        if (field !== null) field += child.textContent ?? ""
        continue
      }
      if (tag === "w:t") {
        if (inResult) continue
        out += child.textContent ?? ""
        continue
      }
      if (tag === "w:tab") {
        out += "\t"
        continue
      }
      if (tag === "w:br" || tag === "w:cr") {
        out += "\n"
        continue
      }
      if (tag === "w:noBreakHyphen") {
        out += "-"
        continue
      }
      if (tag === "w:drawing") {
        const docPr = firstDescendant(child, "wp:docPr")
        const descr = docPr ? attr(docPr, "descr") : null
        out += `[image${descr ? `:${descr}` : ""}]`
        continue
      }
      if (tag === "w:pict" || tag === "w:object") continue
      if (tag === "m:oMath" || tag === "m:oMathPara") {
        out += ommlToText(child)
        continue
      }
      visit(child)
    }
  }
  visit(p)
  return out
}

export function headingLevelOf(p, styles) {
  const pPr = firstChild(p, "w:pPr")
  if (pPr) {
    const outline = firstChild(pPr, "w:outlineLvl")
    if (outline) {
      const v = Number(attr(outline, "w:val"))
      if (Number.isFinite(v) && v >= 0 && v < 9) {
        // Only trust direct outlineLvl 0..5 as headings; 9 = body text.
        if (v <= 5) return v + 1
      }
    }
  }
  const styleId = paragraphStyleId(p)
  if (styleId) {
    for (const s of styleChain(styles, styleId)) {
      const m = /^heading\s*(\d)$/i.exec(s.name || "") || /^Heading(\d)$/i.exec(s.id || "")
      if (m) return Math.min(6, Number(m[1]))
      const el = s.element
      const spPr = firstChild(el, "w:pPr")
      const outline = spPr ? firstChild(spPr, "w:outlineLvl") : null
      if (outline) {
        const v = Number(attr(outline, "w:val"))
        if (Number.isFinite(v) && v >= 0 && v <= 5) return v + 1
      }
    }
  }
  return 0
}

function describeRunFormat(r) {
  const rPr = firstChild(r, "w:rPr")
  if (!rPr) return {}
  const out = {}
  const toggle = (tag, key) => {
    const node = firstChild(rPr, tag)
    if (!node) return
    const v = attr(node, "w:val")
    if (v === null || !["0", "false", "off"].includes(v.toLowerCase())) out[key] = true
  }
  toggle("w:b", "b")
  toggle("w:i", "i")
  const u = firstChild(rPr, "w:u")
  if (u && attr(u, "w:val") !== "none") out.u = true
  toggle("w:strike", "s")
  const color = firstChild(rPr, "w:color")
  if (color && attr(color, "w:val") && attr(color, "w:val") !== "auto") out.color = attr(color, "w:val")
  const sz = firstChild(rPr, "w:sz")
  if (sz) out.size = Number(attr(sz, "w:val")) / 2
  const fonts = firstChild(rPr, "w:rFonts")
  if (fonts) {
    const f = attr(fonts, "w:eastAsia") || attr(fonts, "w:ascii") || attr(fonts, "w:hAnsi")
    if (f) out.font = f
  }
  const hl = firstChild(rPr, "w:highlight")
  if (hl) out.hl = attr(hl, "w:val")
  const va = firstChild(rPr, "w:vertAlign")
  if (va) out.va = attr(va, "w:val")
  const rStyle = firstChild(rPr, "w:rStyle")
  if (rStyle) out.rStyle = attr(rStyle, "w:val")
  const shd = firstChild(rPr, "w:shd")
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.fill = attr(shd, "w:fill")
  return out
}

function runLinkTarget(run, p, relById, pkg) {
  let cur = run.parentNode
  while (cur && cur !== p) {
    if (cur.tagName === "w:hyperlink") {
      const anchor = attr(cur, "w:anchor")
      if (anchor) return `#${anchor}`
      const rId = attr(cur, "r:id")
      const rel = rId ? relById.get(rId) : null
      if (rel) return rel.target
      return "(link)"
    }
    cur = cur.parentNode
  }
  return null
}

function formatRunLine(p, relById, pkg) {
  const { runs } = collectTextRuns(p)
  const out = []
  for (const r of runs) {
    if (!r.text) continue
    const fmt = describeRunFormat(r.node)
    const link = runLinkTarget(r.node, p, relById, pkg)
    if (link) fmt.link = link
    if (r.special) fmt.special = true
    out.push({ t: r.text, ...fmt })
  }
  return JSON.stringify(out)
}

function tableCellText(tc) {
  const paras = childElements(tc).filter((c) => c.tagName === "w:p")
  return paras
    .map((p) => visibleTextWithFields(p).replace(/\n/g, "<br>").replace(/\|/g, "\\|").trim())
    .join("<br>")
}

function tableCellMerge(tc) {
  const tcPr = childElements(tc).find((c) => c.tagName === "w:tcPr")
  const gsEl = tcPr ? childElements(tcPr).find((c) => c.tagName === "w:gridSpan") : null
  const gridSpan = Math.max(1, Number(gsEl ? attr(gsEl, "w:val") : 1) || 1)
  const vmEl = tcPr ? childElements(tcPr).find((c) => c.tagName === "w:vMerge") : null
  const vMerge = vmEl ? attr(vmEl, "w:val") || "continue" : null
  return { gridSpan, vMerge }
}

function describeTable(tbl) {
  const rows = childElements(tbl).filter((c) => c.tagName === "w:tr")
  const grid = []
  let colCount = 0
  for (const tr of rows) {
    const cells = childElements(tr).filter((c) => c.tagName === "w:tc")
    const row = []
    for (const tc of cells) {
      const { gridSpan, vMerge } = tableCellMerge(tc)
      const text = vMerge === "continue" ? "" : tableCellText(tc)
      row.push(text)
      // Keep the grid aligned: merged columns and vertical-merge continuations become empty cells.
      for (let i = 1; i < gridSpan; i += 1) row.push("")
    }
    colCount = Math.max(colCount, row.length)
    grid.push(row)
  }
  const lines = []
  for (const [rowIndex, row] of grid.entries()) {
    const padded = [...row]
    while (padded.length < colCount) padded.push("")
    lines.push(`  | ${padded.join(" | ")} |`)
    if (rowIndex === 0) lines.push(`  | ${padded.map(() => "---").join(" | ")} |`)
  }
  return { rowCount: rows.length, colCount, lines }
}

function headerFooterRefs(doc, relById, pkg, kind) {
  const relType = kind === "header" ? REL.header : REL.footer
  const out = []
  for (const ref of Array.from(doc.documentElement.getElementsByTagName(kind === "header" ? "w:headerReference" : "w:footerReference"))) {
    const rId = attr(ref, "r:id")
    const rel = rId ? relById.get(rId) : null
    const type = attr(ref, "w:type") || "default"
    if (!rel) continue
    const part = pkg.resolveRelTarget("word/document.xml", rel)
    out.push({ type, part, rId })
  }
  return out
}

export function describePartText(pkg, part) {
  if (!part || !pkg.has(part)) return ""
  const doc = pkg.xml(part)
  const root = doc.documentElement
  const paras = Array.from(root.getElementsByTagName("w:p"))
  return paras
    .map((p) => visibleTextWithFields(p))
    .filter((t) => t.trim().length > 0)
    .join("\n")
    .trim()
}

function readCoreMetadata(pkg) {
  if (!pkg.has("docProps/core.xml")) return null
  const doc = pkg.xml("docProps/core.xml")
  const text = (tag) => firstDescendant(doc.documentElement, tag)?.textContent?.trim() || null
  return {
    title: text("dc:title"),
    creator: text("dc:creator"),
    lastModifiedBy: text("cp:lastModifiedBy"),
    created: text("dcterms:created"),
    modified: text("dcterms:modified"),
  }
}

function describeStyleSummary(style) {
  const parts = []
  const r = style.rPr
  if (r) {
    if (r.sizePt !== undefined) parts.push(`${r.sizePt}pt`)
    if (r.bold === true) parts.push("bold")
    if (r.italic === true) parts.push("italic")
    if (r.underline === true) parts.push("underline")
    if (r.strike === true) parts.push("strike")
    if (r.color) parts.push(`color=${r.color}`)
    if (r.font) parts.push(`font=${r.font}`)
    if (r.highlight) parts.push(`highlight=${r.highlight}`)
    if (r.vertAlign) parts.push(`vertAlign=${r.vertAlign}`)
    if (r.shading) parts.push(`shading=${r.shading}`)
    if (r.style) parts.push(`rStyle=${r.style}`)
  }
  const p = style.pPr
  if (p) {
    if (p.outlineLevel !== undefined) parts.push(`outline=${p.outlineLevel}`)
    if (p.align) parts.push(`align=${p.align}`)
    if (p.keepNext) parts.push("keepNext")
    if (p.keepLines) parts.push("keepLines")
    if (p.pageBreakBefore) parts.push("pageBreakBefore")
    if (p.spacing) {
      const s = p.spacing
      const bits = []
      if (s.beforePt !== undefined) bits.push(`before=${s.beforePt}pt`)
      if (s.afterPt !== undefined) bits.push(`after=${s.afterPt}pt`)
      if (s.beforeLines !== undefined) bits.push(`beforeLines=${s.beforeLines}`)
      if (s.afterLines !== undefined) bits.push(`afterLines=${s.afterLines}`)
      if (s.linePt !== undefined) bits.push(`line=${s.linePt}pt(${s.lineRule})`)
      else if (s.line !== undefined) bits.push(`line=${s.line}`)
      if (bits.length) parts.push(`spacing ${bits.join(" ")}`)
    }
    if (p.indent) {
      const i = p.indent
      const bits = []
      if (i.leftCm !== undefined) bits.push(`left=${i.leftCm}cm`)
      if (i.rightCm !== undefined) bits.push(`right=${i.rightCm}cm`)
      if (i.firstLineCm !== undefined) bits.push(`firstLine=${i.firstLineCm}cm`)
      if (i.hangingCm !== undefined) bits.push(`hanging=${i.hangingCm}cm`)
      if (bits.length) parts.push(`indent ${bits.join(" ")}`)
    }
  }
  if (style.basedOn) parts.push(`basedOn=${style.basedOn}`)
  if (style.next) parts.push(`next=${style.next}`)
  if (style.link) parts.push(`link=${style.link}`)
  if (style.customStyle) parts.push("custom")
  return parts.join(", ") || "(no explicit properties)"
}

/**
 * Human/model readable description of a .docx document.
 * @param {import("./document.js").DocumentModel} model
 * @param {{ detail?: "text"|"runs"|"outline", from?: number, to?: number, include?: string[] }} [opts]
 */
export async function describeDocx(model, opts = {}) {
  const pkg = model.pkg
  const doc = model.doc
  const detail = opts.detail || "text"
  const styles = readStyles(pkg)
  const numbering = readNumberingMap(pkg)
  const rels = await pkg.getRels("word/document.xml")
  const relById = new Map(rels.map((r) => [r.id, r]))
  const blocks = model.blocks()
  const paragraphs = blocks.filter((b) => b.tagName === "w:p").length
  const tables = blocks.filter((b) => b.tagName === "w:tbl").length
  const images = Array.from(doc.documentElement.getElementsByTagName("w:drawing")).length
  const sections = model.sections()
  const from = Math.max(1, Number(opts.from) || 1)
  const to = Math.min(blocks.length, Number(opts.to) || blocks.length)
  const lines = []
  const parts = [pkg.filePath ? pkg.filePath.replace(/\\/g, "/").split("/").pop() : "document.docx"]
  lines.push(`File: ${parts[0]} (.docx)`)
  lines.push(`Blocks: ${blocks.length} (${paragraphs} paragraph(s), ${tables} table(s)), images: ${images}, sections: ${sections.length}`)
  lines.push("")

  let printed = 0
  for (let i = 0; i < blocks.length; i += 1) {
    const index = i + 1
    if (index < from || index > to) continue
    const block = blocks[i]
    if (block.tagName === "w:p") {
      const styleId = paragraphStyleId(block)
      const heading = headingLevelOf(block, styles)
      if (detail === "outline" && !heading) continue
      let label = "P"
      let styleName = styleId || "Normal"
      if (heading) {
        label = `H${heading}`
        styleName = styleId || `Heading${heading}`
      } else if (styleId) {
        const s = styles.get(styleId) || [...styles.values()].find((x) => x.name === styleId)
        styleName = s ? s.name : styleId
        if (/^(Title|Subtitle|Quote|IntenseQuote|Caption|TOC\d?)$/i.test(styleName)) label = styleName
        else if (/^ListParagraph$/i.test(styleName) || /list/i.test(styleName)) label = "List"
        else label = `P[${styleName}]`
      }
      const pPr = firstChild(block, "w:pPr")
      const breakSectPr = pPr ? firstChild(pPr, "w:sectPr") : null
      let breakType = null
      if (breakSectPr) {
        // w:type lives on the following section's sectPr and describes the break between sections.
        const endingSection = sections.find((sec) => sec.endBlock === index && sec.paragraph === block)
        const nextSection = endingSection ? sections[endingSection.index] : null
        const typeSource = nextSection?.sectPr ?? breakSectPr
        breakType = readPageSetup(typeSource)?.breakType ?? "nextPage"
      }
      const numPr = pPr ? firstChild(pPr, "w:numPr") : null
      let listInfo = ""
      if (numPr) {
        const ilvl = Number(attr(firstChild(numPr, "w:ilvl") ?? numPr, "w:val") ?? 0)
        const numId = Number(attr(firstChild(numPr, "w:numId") ?? numPr, "w:val") ?? 0)
        const def = numbering.get(numId)
        const lvl = def?.levels?.[ilvl]
        const prefix = lvl ? (lvl.numFmt === "bullet" ? "bullet" : `${lvl.numFmt}${lvl.lvlText ? ` ${lvl.lvlText}` : ""}`) : "list"
        listInfo = ` [list level=${ilvl + 1} ${prefix}]`
      }
      let text = visibleTextWithFields(block)
      const trimmed = text.replace(/\s+$/, "")
      let displayText
      if (trimmed.length) {
        displayText = trimmed.replace(/\n/g, "\\n")
        if (breakType) displayText += ` [section break: ${breakType}]`
      } else if (breakType) {
        displayText = `[section break: ${breakType}]`
      } else {
        displayText = "(empty)"
      }
      let line = `[${index}] ${label}${listInfo}: ${displayText}`
      if (detail === "runs") line += `\n    runs=${formatRunLine(block, relById, pkg)}`
      lines.push(line)
      printed += 1
    } else if (block.tagName === "w:tbl") {
      const info = describeTable(block)
      lines.push(`[${index}] TABLE ${info.rowCount}x${info.colCount}:`)
      if (detail !== "outline") lines.push(...info.lines)
      printed += 1
    } else {
      const text = visibleText(block)
      lines.push(`[${index}] SDT: ${text.trim() || "(empty)"}`)
      printed += 1
    }
  }
  if (printed === 0) lines.push(detail === "outline" ? "(no headings in range)" : "(no blocks in range)")
  lines.push("")

  const include = Array.isArray(opts.include) ? new Set(opts.include) : null
  const wants = (key) => (include ? include.has(key) : key !== "styles")

  if (wants("sections")) {
    lines.push("Sections:")
    for (const sec of sections) {
      const info = readPageSetup(sec.sectPr)
      const size = info?.size
      const sizeStr = size ? `${size.name ? size.name + " " : ""}${size.widthCm}×${size.heightCm}cm ${size.orientation}` : "unknown size"
      const m = info?.margins
      const mStr = m ? `margins T${m.top} R${m.right} B${m.bottom} L${m.left}cm (header ${m.header}, footer ${m.footer}, gutter ${m.gutter})` : "margins unknown"
      const pn = info?.pageNumbering
      let pnStr = "page numbering default"
      if (pn?.explicit) {
        const bits = []
        if (pn.start !== null) bits.push(`start=${pn.start}`)
        bits.push(`fmt=${pn.format}`)
        pnStr = `page numbering ${bits.join(" ")}`
      }
      lines.push(`- Section ${sec.index}: ${sizeStr}, ${mStr}, blocks ${sec.startBlock}..${sec.endBlock}, break=${info?.breakType}${info?.titlePage ? ", different first page" : ""}, ${pnStr}`)
    }
  }

  if (wants("headers")) {
    const refs = headerFooterRefs(doc, relById, pkg, "header")
    const seen = new Set()
    const unique = refs.filter((r) => {
      const key = `${r.type}|${r.part}`
      if (seen.has(key)) return false
      seen.add(key)
      return true
    })
    if (unique.length) {
      lines.push("Headers:")
      for (const ref of unique) {
        const text = describePartText(pkg, ref.part)
        lines.push(`- ${ref.type} (${ref.part}): ${text ? text.replace(/\n/g, " / ") : "(empty)"}`)
      }
    }
  }
  if (wants("footers")) {
    const refs = headerFooterRefs(doc, relById, pkg, "footer")
    const seen = new Set()
    const unique = refs.filter((r) => {
      const key = `${r.type}|${r.part}`
      if (seen.has(key)) return false
      seen.add(key)
      return true
    })
    if (unique.length) {
      lines.push("Footers:")
      for (const ref of unique) {
        const text = describePartText(pkg, ref.part)
        lines.push(`- ${ref.type} (${ref.part}): ${text ? text.replace(/\n/g, " / ") : "(empty)"}`)
      }
    }
  }

  if (wants("comments")) {
    const rel = rels.find((r) => r.type === REL.comments)
    const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null
    if (part && pkg.has(part)) {
      const cdoc = pkg.xml(part)
      const comments = Array.from(cdoc.documentElement.getElementsByTagName("w:comment"))
      if (comments.length) {
        lines.push(`Comments (${comments.length}):`)
        for (const c of comments) {
          const paras = childElements(c).filter((x) => x.tagName === "w:p")
          const text = paras.map((p) => visibleText(p)).join(" / ")
          lines.push(`- #${attr(c, "w:id")} [${attr(c, "w:author") || "unknown"}${attr(c, "w:date") ? `, ${attr(c, "w:date")}` : ""}]: ${text}`)
        }
      }
    }
  }

  if (wants("footnotes")) {
    const rel = rels.find((r) => r.type === REL.footnotes)
    const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null
    if (part && pkg.has(part)) {
      const fdoc = pkg.xml(part)
      const notes = Array.from(fdoc.documentElement.getElementsByTagName("w:footnote")).filter((n) => Number(attr(n, "w:id") ?? 0) > 0)
      if (notes.length) {
        lines.push(`Footnotes (${notes.length}):`)
        for (const n of notes) {
          const paras = childElements(n).filter((x) => x.tagName === "w:p")
          const text = paras.map((p) => visibleText(p)).join(" / ")
          lines.push(`- [^${attr(n, "w:id")}]: ${text}`)
        }
      }
    }
  }

  if (wants("metadata")) {
    const meta = readCoreMetadata(pkg)
    if (meta) {
      const entries = Object.entries(meta).filter(([, v]) => v)
      if (entries.length) lines.push("Metadata: " + entries.map(([k, v]) => `${k}=${v}`).join(", "))
    }
  }

  if (include && include.has("styles")) {
    const allStyles = [...styles.values()]
    const paraStyles = allStyles.filter((s) => s.type === "paragraph")
    if (paraStyles.length) {
      lines.push(`Paragraph styles (${paraStyles.length}):`)
      for (const style of paraStyles) {
        const tag = style.default ? ", default" : ""
        lines.push(`- ${style.name} (${style.id}${tag}): ${describeStyleSummary(style)}`)
      }
    }
    const charStyles = allStyles.filter((s) => s.type === "character" && !s.default)
    if (charStyles.length) {
      lines.push(`Character styles (${charStyles.length}):`)
      for (const style of charStyles) {
        lines.push(`- ${style.name} (${style.id}): ${describeStyleSummary(style)}`)
      }
    }
    const tableStyles = allStyles.filter((s) => s.type === "table").map((s) => s.id)
    if (tableStyles.length) lines.push(`Table styles: ${tableStyles.join(", ")}`)
  }

  return lines.join("\n")
}

/** Read legacy binary .doc files (text extraction only, pure JS). */
export async function readLegacyDoc(filePath) {
  let WordExtractor
  try {
    const mod = await import("word-extractor")
    WordExtractor = mod.default ?? mod
  } catch (error) {
    throw new DocxError(`word-extractor is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" })
  }
  const extractor = new WordExtractor()
  let doc
  try {
    doc = await extractor.extract(filePath)
  } catch (error) {
    throw new DocxError(`Failed to read legacy .doc file: ${error instanceof Error ? error.message : String(error)}`, {
      code: "EFORMAT",
    })
  }
  const section = (label, value) => {
    if (value === undefined || value === null) return []
    let text = ""
    if (typeof value === "string") text = value
    else if (typeof value === "object") {
      const vals = Object.values(value).filter((v) => typeof v === "string" && v.trim())
      text = vals.join("\n")
    }
    if (!text.trim()) return []
    return [`--- ${label} ---`, text.trim().replace(/\r\n?/g, "\n"), ""]
  }
  const lines = [
    `File: ${filePath.replace(/\\/g, "/").split("/").pop()} (legacy binary .doc — read-only)`,
    "Note: legacy .doc only supports plain-text extraction here. Convert it to .docx (Microsoft Word / WPS / LibreOffice) to edit it.",
    "",
    ...section("Body", doc.getBody()),
    ...section("Headers", doc.getHeaders?.()),
    ...section("Footers", doc.getFooters?.()),
    ...section("Footnotes", doc.getFootnotes?.()),
    ...section("Endnotes", doc.getEndnotes?.()),
    ...section("Text boxes", doc.getTextboxes?.()),
  ]
  return lines.join("\n")
}
