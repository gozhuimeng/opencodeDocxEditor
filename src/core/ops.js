import { ORDER, REL } from "../constants.js"
import { DocxError } from "../errors.js"
import { createDefaultSectPr, BLOCK_TAGS } from "./document.js"
import { parseInline, parseMarkdown } from "./markdown.js"
import {
  applyPageNumberingToSectPr,
  applyPageSetupToSectPr,
  cmToTwips,
  getContentHeightTwips,
  getContentWidthTwips,
  parseLengthToCm,
  parseLengthToTwips,
  readPageSetup,
} from "./page.js"
import { allocateListNum } from "./ooxml/numbering.js"
import { setUpdateFields } from "./ooxml/parts.js"
import {
  applyParagraphProps,
  applyRunFormat,
  makeCellParagraph,
  makeFieldRuns,
  makeHyperlink,
  makeImageRun,
  makePageBreakRun,
  makeParagraph,
  makeRun,
  makeSectionBreakParagraph,
  makeTable,
  parseXmlFragment,
} from "./ooxml/builder.js"
import { makeTocParagraph, loadImage, renderBlocks, tokensToNodes } from "./ooxml/convert.js"
import { latexToOmmlXml } from "./ooxml/formula.js"
import {
  ensureCommentsPart,
  ensureFootnotesPart,
  ensureStylesPart,
  setHeaderFooter,
  setWatermark,
} from "./ooxml/extras.js"
import { headingLevelOf } from "./read.js"
import { readStyles } from "./textmap.js"
import {
  collectTextRuns,
  findMatchRanges,
  formatRangeInParagraph,
  isolateRange,
  replaceRangeInParagraph,
} from "./textmap.js"
import {
  attr,
  childElements,
  el,
  ensureChild,
  firstChild,
  firstDescendant,
  insertOrdered,
} from "./xml.js"

const RUN_FORMAT_KEYS = ["bold", "italic", "underline", "strike", "color", "size", "font", "highlight", "superscript", "subscript", "clear"]

function pickRunFormat(input) {
  const out = {}
  if (!input || typeof input !== "object") return out
  for (const key of RUN_FORMAT_KEYS) {
    if (input[key] !== undefined) out[key] = input[key]
  }
  if (input.underlineStyle !== undefined) out.underline = input.underlineStyle
  return out
}

function runFormatFromRun(run) {
  const fmt = pickRunFormat(run)
  if (run.code) {
    fmt.font = "Consolas"
    fmt.size = 10
    fmt.shading = "F2F2F2"
    fmt.color = "1F3864"
  }
  if (run.style) fmt.style = run.style
  return fmt
}

function ensurePPr(p) {
  const doc = p.ownerDocument
  let pPr = firstChild(p, "w:pPr")
  if (!pPr) {
    pPr = doc.createElement("w:pPr")
    p.insertBefore(pPr, p.firstChild)
  }
  return pPr
}

function resolveParagraph(model, index) {
  const block = model.blockAt(index)
  if (block.tagName !== "w:p") {
    const kind = block.tagName === "w:tbl" ? "a table" : "not a paragraph"
    throw new DocxError(`Block ${index} is ${kind}; this operation requires a paragraph block.`, {
      code: "EINDEX",
      hint: "Use docx_read to find paragraph block numbers (labels starting with P, H1..H6, List, Title, Quote).",
    })
  }
  return block
}

function bodyParagraphs(model) {
  return Array.from(model.doc.documentElement.getElementsByTagName("w:p"))
}

function blockContext(model, baseDir) {
  return {
    pkg: model.pkg,
    doc: model.doc,
    partPath: "word/document.xml",
    baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(model.doc)),
  }
}

function buildContext(model, baseDir) {
  // Does not create a sectPr as a side effect.
  const sectPr = model.bodySectPr()
  return {
    pkg: model.pkg,
    doc: model.doc,
    partPath: "word/document.xml",
    baseDir,
    maxWidthTwips: getContentWidthTwips(sectPr ?? ({ tagName: "w:sectPr" })),
  }
}

async function structuredRunsToNodes(runs, ctx, baseFmt = {}) {
  const doc = ctx.doc
  const nodes = []
  for (const raw of runs ?? []) {
    if (raw === null || raw === undefined) continue
    if (typeof raw === "string") {
      nodes.push(makeRun(doc, raw, baseFmt))
      continue
    }
    if (typeof raw !== "object") continue
    if (raw.type === "break") {
      nodes.push(makeRun(doc, "\n", baseFmt))
      continue
    }
    if (raw.type === "field") {
      nodes.push(...makeFieldRuns(doc, String(raw.instr ?? "PAGE"), String(raw.placeholder ?? "1"), { ...baseFmt, ...runFormatFromRun(raw) }))
      continue
    }
    const fmt = { ...baseFmt, ...runFormatFromRun(raw) }
    const text = String(raw.text ?? raw.t ?? "")
    const run = makeRun(doc, text, fmt)
    if (raw.href !== undefined || raw.anchor !== undefined) {
      const rPr = firstChild(run, "w:rPr") ?? insertOrdered(run, doc.createElement("w:rPr"), [])
      if (!firstChild(rPr, "w:rStyle") && !raw.style) {
        applyRunFormat(doc, rPr, { style: "Hyperlink" })
      }
      nodes.push(makeHyperlink(doc, ctx.pkg, ctx.partPath, { href: raw.href, anchor: raw.anchor }, [run]))
    } else {
      nodes.push(run)
    }
  }
  return nodes
}

function paragraphPropOptions(op) {
  const props = {}
  if (op.style !== undefined) props.style = op.style
  if (op.align !== undefined) props.align = op.align
  if (op.spacing !== undefined) props.spacing = op.spacing
  if (op.indent !== undefined) props.indent = op.indent
  if (op.outlineLevel !== undefined) props.outlineLevel = op.outlineLevel
  if (op.pageBreakBefore !== undefined) props.pageBreakBefore = op.pageBreakBefore === null ? null : Boolean(op.pageBreakBefore)
  if (op.keepNext !== undefined) props.keepNext = op.keepNext === null ? null : Boolean(op.keepNext)
  if (op.keepLines !== undefined) props.keepLines = op.keepLines === null ? null : Boolean(op.keepLines)
  if (op.borderBottom !== undefined) props.borderBottom = op.borderBottom
  if (op.shading !== undefined) props.shading = op.shading
  return props
}

function applyParagraphPropRemovals(doc, pPr, op) {
  if (op.borderBottom === null || op.borderBottom === false) {
    const pBdr = firstChild(pPr, "w:pBdr")
    const bottom = pBdr ? firstChild(pBdr, "w:bottom") : null
    if (bottom) pBdr.removeChild(bottom)
    if (pBdr && childElements(pBdr).length === 0) pPr.removeChild(pBdr)
  }
  if (op.shading === null || op.shading === false) {
    const shd = firstChild(pPr, "w:shd")
    if (shd) pPr.removeChild(shd)
  }
}

const PARAGRAPH_PROP_ALIASES = {
  indent: ["w:ind"],
  spacing: ["w:spacing"],
  jc: ["w:jc"],
  align: ["w:jc"],
  alignment: ["w:jc"],
  keepnext: ["w:keepNext"],
  keeplines: ["w:keepLines"],
  pagebreakbefore: ["w:pageBreakBefore"],
  numpr: ["w:numPr"],
  list: ["w:numPr"],
  borderbottom: ["w:pBdr"],
  borders: ["w:pBdr"],
  pbdr: ["w:pBdr"],
  shading: ["w:shd"],
  shd: ["w:shd"],
  outlinelevel: ["w:outlineLvl"],
  outlinelvl: ["w:outlineLvl"],
  tabs: ["w:tabs"],
  widowcontrol: ["w:widowControl"],
  contextualspacing: ["w:contextualSpacing"],
  suppresslinenumbers: ["w:suppressLineNumbers"],
  suppressautohyphens: ["w:suppressAutoHyphens"],
  kinsoku: ["w:kinsoku"],
  wordwrap: ["w:wordWrap"],
  overflowpunct: ["w:overflowPunct"],
  toplinepunct: ["w:topLinePunct"],
  autospacede: ["w:autoSpaceDE"],
  autospacedn: ["w:autoSpaceDN"],
  bidi: ["w:bidi"],
  adjustrightind: ["w:adjustRightInd"],
  snaptogrid: ["w:snapToGrid"],
  framepr: ["w:framePr"],
  frame: ["w:framePr"],
  textdirection: ["w:textDirection"],
  textalignment: ["w:textAlignment"],
  mirrorindents: ["w:mirrorIndents"],
}

const RUN_PROP_ALIASES = {
  bold: ["w:b", "w:bCs"],
  b: ["w:b", "w:bCs"],
  italic: ["w:i", "w:iCs"],
  i: ["w:i", "w:iCs"],
  underline: ["w:u"],
  u: ["w:u"],
  strike: ["w:strike"],
  strikethrough: ["w:strike"],
  dstrike: ["w:dstrike"],
  color: ["w:color"],
  size: ["w:sz", "w:szCs"],
  fontsize: ["w:sz", "w:szCs"],
  sz: ["w:sz", "w:szCs"],
  font: ["w:rFonts"],
  rfonts: ["w:rFonts"],
  rfont: ["w:rFonts"],
  highlight: ["w:highlight"],
  superscript: ["w:vertAlign"],
  subscript: ["w:vertAlign"],
  vertalign: ["w:vertAlign"],
  shading: ["w:shd"],
  fill: ["w:shd"],
  shd: ["w:shd"],
  style: ["w:rStyle"],
  rstyle: ["w:rStyle"],
  caps: ["w:caps"],
  smallcaps: ["w:smallCaps"],
  outline: ["w:outline"],
  shadow: ["w:shadow"],
  emboss: ["w:emboss"],
  imprint: ["w:imprint"],
  noproof: ["w:noProof"],
  vanish: ["w:vanish"],
  webhidden: ["w:webHidden"],
  spacing: ["w:spacing"],
  kern: ["w:kern"],
  position: ["w:position"],
  rtl: ["w:rtl"],
  cs: ["w:cs"],
  em: ["w:em"],
  lang: ["w:lang"],
  effect: ["w:effect"],
  bdr: ["w:bdr"],
  fittext: ["w:fitText"],
  eastasianlayout: ["w:eastAsianLayout"],
}

function lookupPropAliases(map, name) {
  const raw = String(name ?? "").trim()
  if (!raw) return null
  if (raw.startsWith("w:")) return [raw]
  return map[raw.toLowerCase()] ?? null
}

function resolvePropTags(map, name, kind) {
  const tags = lookupPropAliases(map, name)
  if (!tags) {
    const examples =
      kind === "paragraph"
        ? "indent, spacing, align, keepNext, keepLines, pageBreakBefore, numPr, borderBottom, shading, outlineLevel"
        : "bold, italic, underline, strike, color, size, font, highlight, superscript, subscript, style"
    throw new DocxError(`Unknown ${kind} property "${name}". Examples: ${examples}.`, { code: "EARGS" })
  }
  return tags
}

function asNameList(value) {
  if (value === undefined || value === null) return []
  return Array.isArray(value) ? value : [value]
}

function resolveClearFormattingSpec(op) {
  const mode = op.clearDirectFormatting
  if (mode === undefined || mode === null || mode === false) return null
  if (mode === true) {
    const keepPara = new Set(["w:pStyle", "w:sectPr"])
    for (const name of asNameList(op.keepParagraphProps)) {
      for (const tag of resolvePropTags(PARAGRAPH_PROP_ALIASES, name, "paragraph")) keepPara.add(tag)
    }
    const keepRun = new Set(["w:rStyle"])
    for (const name of asNameList(op.keepRunProps)) {
      for (const tag of resolvePropTags(RUN_PROP_ALIASES, name, "run")) keepRun.add(tag)
    }
    const clearRun = op.clearRunFormatting !== false
    return { allParagraph: true, allRun: clearRun, keepPara, keepRun, paraTags: [], runTags: [] }
  }
  if (Array.isArray(mode)) {
    const paraTags = new Set()
    const runTags = new Set()
    for (const name of mode) {
      const p = lookupPropAliases(PARAGRAPH_PROP_ALIASES, name)
      const r = lookupPropAliases(RUN_PROP_ALIASES, name)
      if (!p && !r) {
        throw new DocxError(
          `Unknown property "${name}" in clearDirectFormatting. Use paragraph properties (indent, spacing, align, keepNext, ...) or run properties (bold, italic, color, size, font, ...).`,
          { code: "EARGS" },
        )
      }
      if (p) for (const tag of p) paraTags.add(tag)
      if (r) for (const tag of r) runTags.add(tag)
    }
    return { allParagraph: false, allRun: false, keepPara: new Set(), keepRun: new Set(), paraTags: [...paraTags], runTags: [...runTags] }
  }
  throw new DocxError('clearDirectFormatting must be true, false or an array of property names (e.g. ["indent","spacing","bold"]).', {
    code: "EARGS",
  })
}

function collectParagraphRuns(p) {
  const runs = []
  const visit = (node) => {
    for (const child of childElements(node)) {
      if (child.tagName === "w:r") runs.push(child)
      else if (
        child.tagName === "w:p" ||
        child.tagName === "w:pPr" ||
        child.tagName === "w:rPr" ||
        child.tagName === "w:del" ||
        child.tagName === "w:moveFrom"
      ) {
        continue
      } else {
        visit(child)
      }
    }
  }
  visit(p)
  return runs
}

function applyClearDirectFormatting(doc, p, op) {
  const spec = resolveClearFormattingSpec(op)
  if (!spec) return null
  const cleared = { paragraphProps: [], runs: 0 }
  const pPr = firstChild(p, "w:pPr")
  if (pPr) {
    const removed = new Set()
    if (spec.allParagraph) {
      for (const child of childElements(pPr)) {
        if (spec.keepPara.has(child.tagName)) continue
        removed.add(child.tagName.replace(/^w:/, ""))
        pPr.removeChild(child)
      }
    } else {
      for (const tag of spec.paraTags) {
        for (const child of childElements(pPr).filter((c) => c.tagName === tag)) {
          removed.add(tag.replace(/^w:/, ""))
          pPr.removeChild(child)
        }
      }
    }
    if (removed.size) cleared.paragraphProps = [...removed]
    if ((pPr.attributes?.length ?? 0) === 0 && childElements(pPr).length === 0) p.removeChild(pPr)
  }
  if (spec.allRun || spec.runTags.length) {
    let touched = 0
    for (const run of collectParagraphRuns(p)) {
      const rPr = firstChild(run, "w:rPr")
      if (!rPr) continue
      let removedAny = false
      if (spec.allRun) {
        for (const child of childElements(rPr)) {
          if (spec.keepRun.has(child.tagName)) continue
          rPr.removeChild(child)
          removedAny = true
        }
      } else {
        for (const tag of spec.runTags) {
          for (const child of childElements(rPr).filter((c) => c.tagName === tag)) {
            rPr.removeChild(child)
            removedAny = true
          }
        }
      }
      if (!removedAny) continue
      touched += 1
      if ((rPr.attributes?.length ?? 0) === 0 && childElements(rPr).length === 0) run.removeChild(rPr)
    }
    cleared.runs = touched
  }
  return cleared
}

async function inlineContentToRuns(op, ctx, baseFmt) {
  const doc = ctx.doc
  if (Array.isArray(op.runs)) {
    return structuredRunsToNodes(op.runs, ctx, baseFmt)
  }
  if (typeof op.markdown === "string") {
    if (op.markdown.trim() === "") return []
    const tokens = parseInline(op.markdown.replace(/\r\n?/g, "\n"))
    return tokensToNodes(tokens, { ...ctx, extraMarks: baseFmt })
  }
  if (typeof op.text === "string") {
    if (op.text === "") return []
    return [makeRun(doc, op.text, baseFmt)]
  }
  return null
}

function insertElements(model, elements, index) {
  const firstIndex = model.insertElements(elements, index)
  return { firstIndex, inserted: elements.length }
}

function setSectPrType(doc, sectPr, type) {
  const allowed = new Set(["nextPage", "continuous", "evenPage", "oddPage", "nextColumn"])
  if (!allowed.has(type)) {
    throw new DocxError(`Invalid section break type "${type}". Use nextPage, continuous, evenPage, oddPage or nextColumn.`, {
      code: "EARGS",
    })
  }
  const existing = firstChild(sectPr, "w:type")
  if (existing) existing.setAttribute("w:val", type)
  else insertOrdered(sectPr, el(doc, "w:type", { "w:val": type }), ORDER.sectPr)
}

function cellParagraphsFromMarkdown(tokens, ctx, extraMarks, align) {
  return tokensToNodes(tokens, { ...ctx, extraMarks }).then((runs) => [makeCellParagraph(ctx.doc, runs, { align })])
}

function tableRows(tbl) {
  return childElements(tbl).filter((c) => c.tagName === "w:tr")
}

function rowCells(tr) {
  return childElements(tr).filter((c) => c.tagName === "w:tc")
}

function tableColWidths(tbl) {
  const grid = firstChild(tbl, "w:tblGrid")
  if (grid) {
    const widths = childElements(grid)
      .filter((c) => c.tagName === "w:gridCol")
      .map((c) => Number(attr(c, "w:w") ?? 0))
      .filter((n) => n > 0)
    if (widths.length) return widths
  }
  const firstRow = tableRows(tbl)[0]
  if (!firstRow) return []
  return rowCells(firstRow).map((tc) => {
    const tcPr = firstChild(tc, "w:tcPr")
    const tcW = tcPr ? firstChild(tcPr, "w:tcW") : null
    return Number(tcW ? attr(tcW, "w:w") : 0) || 2000
  })
}

async function buildTableRow(doc, values, { colWidths, header, aligns }, ctx) {
  const tr = doc.createElement("w:tr")
  insertOrdered(tr, doc.createElement("w:trPr"), [])
  for (let colIndex = 0; colIndex < values.length; colIndex += 1) {
    const raw = values[colIndex]
    const tc = doc.createElement("w:tc")
    const tcPr = insertOrdered(tc, doc.createElement("w:tcPr"), [])
    const tcW = ensureChild(tcPr, "w:tcW", ORDER.tcPr)
    tcW.setAttribute("w:w", String(colWidths[colIndex] ?? colWidths[colWidths.length - 1] ?? 2000))
    tcW.setAttribute("w:type", "dxa")
    if (header) {
      const shd = ensureChild(tcPr, "w:shd", ORDER.tcPr)
      shd.setAttribute("w:val", "clear")
      shd.setAttribute("w:color", "auto")
      shd.setAttribute("w:fill", "E8EDF5")
    }
    ensureChild(tcPr, "w:vAlign", ORDER.tcPr).setAttribute("w:val", "center")
    const content =
      raw && typeof raw === "object" ? (raw.markdown ?? raw.text ?? "") : String(raw ?? "")
    const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"))
    const runs = await tokensToNodes(tokens, { ...ctx, extraMarks: header ? { bold: true } : {} })
    const align = (raw && typeof raw === "object" && raw.align) || aligns?.[colIndex] || "left"
    tc.appendChild(makeCellParagraph(doc, runs, { align, header }))
    tr.appendChild(tc)
  }
  return tr
}

// -----------------------------------------------------------------------------
// Individual operations
// -----------------------------------------------------------------------------

async function opInsertMarkdown(model, op, env) {
  const markdown = String(op.markdown ?? "")
  if (!markdown.trim()) throw new DocxError("insert_markdown requires non-empty markdown.", { code: "EARGS" })
  const ctx = blockContext(model, env.baseDir)
  const blocks = parseMarkdown(markdown)
  const elements = await renderBlocks(blocks, ctx)
  if (op.style) {
    for (const node of elements) {
      if (node.tagName !== "w:p") continue
      const pPr = ensurePPr(node)
      const pStyle = firstChild(pPr, "w:pStyle")
      if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", String(op.style))
    }
  }
  const info = insertElements(model, elements, op.index)
  return { ...info, firstIndex: info.firstIndex }
}

async function opInsertHeading(model, op, env) {
  const level = Number(op.level)
  if (!Number.isInteger(level) || level < 1 || level > 6) {
    throw new DocxError(`insert_heading requires level 1..6 (got ${JSON.stringify(op.level)}).`, { code: "EARGS" })
  }
  const ctx = blockContext(model, env.baseDir)
  const tokens = parseInline(String(op.text ?? ""))
  const elements = await renderBlocks([{ type: "heading", level, tokens }], ctx)
  return insertElements(model, elements, op.index)
}

async function opInsertParagraph(model, op, env) {
  const doc = model.doc
  const ctx = blockContext(model, env.baseDir)
  const baseFmt = pickRunFormat(op)
  let runs = await inlineContentToRuns(op, ctx, baseFmt)
  if (runs === null) runs = []
  const props = { style: op.style, align: op.align, spacing: op.spacing, indent: op.indent, outlineLevel: op.outlineLevel }
  if (op.bullet === true) {
    if (!props.style) props.style = "ListParagraph"
    props.numPr = { numId: allocateListNum(model.pkg, { ordered: false }), level: Number(op.level ?? 0) }
  } else if (op.numbered === true) {
    if (!props.style) props.style = "ListParagraph"
    props.numPr = { numId: allocateListNum(model.pkg, { ordered: true, start: Number(op.start ?? 1) }), level: Number(op.level ?? 0) }
  }
  const p = makeParagraph(doc, props, runs)
  return insertElements(model, [p], op.index)
}

async function opUpdateParagraph(model, op, env) {
  const p = resolveParagraph(model, op.index)
  const doc = model.doc
  const ctx = blockContext(model, env.baseDir)
  const baseFmt = pickRunFormat(op)
  // Clear existing direct formatting before applying new content/properties from this op.
  const cleared = applyClearDirectFormatting(doc, p, op)
  const hasContent = op.text !== undefined || op.markdown !== undefined || Array.isArray(op.runs)
  if (hasContent) {
    const runs = (await inlineContentToRuns(op, ctx, baseFmt)) ?? []
    for (const c of childElements(p)) {
      if (c.tagName !== "w:pPr") p.removeChild(c)
    }
    for (const r of runs) p.appendChild(r)
  }
  const props = paragraphPropOptions(op)
  if (Object.keys(props).length > 0 || op.borderBottom === null || op.shading === null) {
    const pPr = ensurePPr(p)
    const { borderBottom, ...rest } = props
    applyParagraphProps(doc, pPr, rest)
    if (borderBottom) applyParagraphProps(doc, pPr, { borderBottom })
    applyParagraphPropRemovals(doc, pPr, op)
  }
  return cleared ? { index: op.index, cleared } : { index: op.index }
}

async function opDeleteBlock(model, op) {
  const count = op.count === undefined ? 1 : Math.max(1, Math.floor(Number(op.count)))
  const removed = model.removeBlocks(op.index, count)
  return { removed, firstIndex: op.index }
}

async function opReplaceText(model, op, env) {
  if (op.find === undefined && op.regex === undefined) {
    throw new DocxError("replace_text requires 'find' (plain text) or 'regex'.", { code: "EARGS" })
  }
  if (op.replace === undefined || op.replace === null) {
    throw new DocxError("replace_text requires 'replace' (use an empty string to delete the match).", { code: "EARGS" })
  }
  const targets = op.index !== undefined && op.index !== null ? [resolveParagraph(model, op.index)] : bodyParagraphs(model)
  let replaced = 0
  let tracked = 0
  for (const p of targets) {
    const { text } = collectTextRuns(p)
    if (!text) continue
    let ranges = findMatchRanges(text, {
      find: op.find,
      regex: op.regex,
      matchCase: op.matchCase !== false,
      all: op.all !== false,
    })
    if (op.occurrence !== undefined && op.occurrence !== null) {
      const idx = Math.max(1, Math.floor(Number(op.occurrence)))
      ranges = ranges.slice(idx - 1, idx)
    }
    if (!ranges.length) continue
    for (const range of [...ranges].reverse()) {
      const replacement = expandReplacement(op, range)
      const res = replaceRangeInParagraph(p, range.start, range.end, replacement, {
        trackChanges: op.trackChanges === true,
        author: op.author,
        date: op.date,
        nextId: env.nextRevId,
      })
      replaced += res.changed
      if (res.tracked) tracked += 1
    }
  }
  return { replaced, tracked, message: replaced === 0 ? "No match found; nothing changed." : undefined }
}

function expandReplacement(op, range) {
  const template = String(op.replace ?? "")
  if (op.regex === undefined) return template
  return template.replace(/\$(\$|\d{1,2})/g, (m, g) => {
    if (g === "$") return "$"
    const value = range.groups?.[Number(g)]
    return value === undefined ? "" : value
  })
}

async function opFormatText(model, op, env) {
  const formatting = pickRunFormat(op.formatting ?? {})
  if (Object.keys(formatting).length === 0) {
    throw new DocxError("format_text requires a non-empty 'formatting' object (e.g. {bold:true,color:\"FF0000\"}).", {
      code: "EARGS",
    })
  }
  const targets = op.index !== undefined && op.index !== null ? [resolveParagraph(model, op.index)] : bodyParagraphs(model)
  const hasQuery = op.find !== undefined || op.regex !== undefined
  let touched = 0
  for (const p of targets) {
    if (!hasQuery) {
      touched += formatRangeInParagraph(p, 0, 0, formatting, { whole: true })
      continue
    }
    const { text } = collectTextRuns(p)
    if (!text) continue
    let ranges = findMatchRanges(text, {
      find: op.find,
      regex: op.regex,
      matchCase: op.matchCase !== false,
      all: op.all !== false,
    })
    if (op.occurrence !== undefined && op.occurrence !== null) {
      const idx = Math.max(1, Math.floor(Number(op.occurrence)))
      ranges = ranges.slice(idx - 1, idx)
    }
    for (const range of [...ranges].reverse()) {
      touched += formatRangeInParagraph(p, range.start, range.end, formatting)
    }
  }
  return { paragraphsTouched: touched, message: touched === 0 ? "No matching text found; nothing changed." : undefined }
}

const STYLE_TYPES = new Set(["paragraph", "character", "table", "numbering"])
const STYLE_PARA_KEY_MAP = {
  align: "align",
  alignment: "align",
  jc: "align",
  spacing: "spacing",
  indent: "indent",
  keepNext: "keepNext",
  keepLines: "keepLines",
  pageBreakBefore: "pageBreakBefore",
  borderBottom: "borderBottom",
  shading: "shading",
  outlineLevel: "outlineLevel",
  outlineLvl: "outlineLevel",
}
const STYLE_RUN_KEY_MAP = {
  bold: "bold",
  italic: "italic",
  underline: "underline",
  strike: "strike",
  color: "color",
  size: "size",
  fontSize: "size",
  font: "font",
  highlight: "highlight",
  superscript: "superscript",
  subscript: "subscript",
  vertAlign: "vertAlign",
  shading: "shading",
  style: "style",
}

function validateStyleId(value, label = "styleId") {
  const id = String(value ?? "").trim()
  if (!/^[A-Za-z0-9_\u4e00-\u9fff-]{1,120}$/.test(id)) {
    throw new DocxError(`Invalid ${label} "${value}". Use 1-120 characters: letters, digits, underscore, hyphen or CJK, without spaces.`, {
      code: "EARGS",
    })
  }
  return id
}

function styleElements(doc) {
  return childElements(doc.documentElement).filter((c) => c.tagName === "w:style")
}

function styleNameOf(styleEl) {
  const nameEl = firstChild(styleEl, "w:name")
  return nameEl ? attr(nameEl, "w:val") : null
}

function ensureStyleChild(doc, styleEl, qname) {
  const existing = firstChild(styleEl, qname)
  if (existing) return existing
  return insertOrdered(styleEl, doc.createElement(qname), ORDER.style)
}

function removeStyleChild(styleEl, qname) {
  const node = firstChild(styleEl, qname)
  if (node) styleEl.removeChild(node)
}

function cleanupEmptyProp(styleEl, propEl) {
  if (!propEl) return
  if ((propEl.attributes?.length ?? 0) === 0 && childElements(propEl).length === 0) styleEl.removeChild(propEl)
}

function removeStylePropTags(propEl, tags) {
  if (!propEl) return []
  const removed = []
  for (const tag of tags) {
    for (const child of childElements(propEl).filter((c) => c.tagName === tag)) {
      removed.push(tag.replace(/^w:/, ""))
      propEl.removeChild(child)
    }
  }
  return removed
}

async function opUpdateStyle(model, op) {
  const pkg = model.pkg
  const { doc: stylesDoc } = ensureStylesPart(pkg)
  const root = stylesDoc.documentElement
  const requestedType = op.type !== undefined && op.type !== null ? String(op.type) : null
  if (requestedType !== null && !STYLE_TYPES.has(requestedType)) {
    throw new DocxError(`Invalid style type "${requestedType}". Use paragraph, character, table or numbering.`, { code: "EARGS" })
  }
  const createType = requestedType ?? "paragraph"
  const wantIdRaw = op.styleId !== undefined && op.styleId !== null ? String(op.styleId).trim() : ""
  const wantName = op.name !== undefined && op.name !== null ? String(op.name).trim() : ""
  let target = wantIdRaw ? styleElements(stylesDoc).find((el) => attr(el, "w:styleId") === wantIdRaw) ?? null : null
  if (!target && wantName) {
    const matches = styleElements(stylesDoc).filter((el) => {
      const n = styleNameOf(el)
      return n && n.toLowerCase() === wantName.toLowerCase()
    })
    const preferred = requestedType ? matches.find((el) => (attr(el, "w:type") || "paragraph") === requestedType) : null
    target = preferred ?? matches.find((el) => (attr(el, "w:type") || "paragraph") === "paragraph") ?? matches[0] ?? null
  }
  const created = !target
  if (created) {
    if (!wantIdRaw) {
      throw new DocxError(
        "update_style requires styleId when creating a new style (no existing style was found by styleId or name).",
        { code: "EARGS" },
      )
    }
    const id = validateStyleId(wantIdRaw)
    target = stylesDoc.createElement("w:style")
    target.setAttribute("w:type", createType)
    target.setAttribute("w:styleId", id)
    root.appendChild(target)
  }
  const styleId = attr(target, "w:styleId")
  if (!created && requestedType !== null) target.setAttribute("w:type", requestedType)

  const updated = []
  // Name (required for a usable style; default to styleId on creation).
  if (op.name !== undefined || created) {
    const nameValue = op.name === null ? styleId : wantName || styleId
    ensureStyleChild(stylesDoc, target, "w:name").setAttribute("w:val", nameValue)
    updated.push("name")
  }

  // Style-level references and flags.
  const previousLinkEl = firstChild(target, "w:link")
  const previousLinkId = previousLinkEl ? attr(previousLinkEl, "w:val") : null
  const setStyleRef = (qname, value, key) => {
    if (value === undefined) return
    if (value === null) removeStyleChild(target, qname)
    else ensureStyleChild(stylesDoc, target, qname).setAttribute("w:val", String(value))
    updated.push(key)
  }
  setStyleRef("w:basedOn", op.basedOn, "basedOn")
  setStyleRef("w:next", op.next, "next")
  setStyleRef("w:link", op.link, "link")
  if (op.basedOn === undefined && created) {
    const defaultBase = createType === "paragraph" ? "Normal" : createType === "character" ? "DefaultParagraphFont" : null
    if (defaultBase && styleElements(stylesDoc).some((el) => attr(el, "w:styleId") === defaultBase)) {
      ensureStyleChild(stylesDoc, target, "w:basedOn").setAttribute("w:val", defaultBase)
    }
  }
  if (op.uiPriority !== undefined) {
    if (op.uiPriority === null) removeStyleChild(target, "w:uiPriority")
    else {
      const n = Number(op.uiPriority)
      if (!Number.isFinite(n)) throw new DocxError(`Invalid uiPriority "${op.uiPriority}".`, { code: "EARGS" })
      ensureStyleChild(stylesDoc, target, "w:uiPriority").setAttribute("w:val", String(Math.round(n)))
    }
    updated.push("uiPriority")
  }
  if (op.qFormat !== undefined || (created && op.qFormat === undefined)) {
    const on = op.qFormat === undefined ? true : Boolean(op.qFormat)
    if (on) ensureStyleChild(stylesDoc, target, "w:qFormat")
    else removeStyleChild(target, "w:qFormat")
    updated.push("qFormat")
  }
  if (op.customStyle !== undefined || op.builtIn !== undefined) {
    let custom = op.customStyle === undefined ? null : Boolean(op.customStyle)
    if (custom === null && op.builtIn !== undefined) custom = !op.builtIn
    if (custom) ensureStyleChild(stylesDoc, target, "w:customStyle")
    else removeStyleChild(target, "w:customStyle")
    updated.push("customStyle")
  }
  if (op.default !== undefined) {
    if (op.default) target.setAttribute("w:default", "1")
    else target.removeAttribute("w:default")
    updated.push("default")
  }

  // Paragraph properties.
  const paraOpts = {}
  if (op.paragraph !== undefined && op.paragraph !== null) {
    if (typeof op.paragraph !== "object" || Array.isArray(op.paragraph)) {
      throw new DocxError("update_style paragraph must be an object of paragraph properties.", { code: "EARGS" })
    }
    for (const [key, value] of Object.entries(op.paragraph)) {
      const mapped = STYLE_PARA_KEY_MAP[key]
      if (!mapped) {
        throw new DocxError(
          `Unknown update_style paragraph property "${key}". Supported: ${Object.keys(STYLE_PARA_KEY_MAP).join(", ")}.`,
          { code: "EARGS" },
        )
      }
      if (value !== undefined) paraOpts[mapped] = value
    }
  }
  if (op.outlineLevel !== undefined && paraOpts.outlineLevel === undefined) paraOpts.outlineLevel = op.outlineLevel
  let pPr = firstChild(target, "w:pPr")
  if (Object.keys(paraOpts).length > 0) {
    if (!pPr) pPr = insertOrdered(target, stylesDoc.createElement("w:pPr"), ORDER.style)
    applyParagraphProps(stylesDoc, pPr, paraOpts)
    updated.push("paragraph")
  }
  if (op.removeParagraphProps !== undefined) {
    const tags = []
    for (const name of asNameList(op.removeParagraphProps)) {
      for (const tag of resolvePropTags(PARAGRAPH_PROP_ALIASES, name, "paragraph")) tags.push(tag)
    }
    if (tags.length) {
      if (!pPr) pPr = firstChild(target, "w:pPr")
      const removed = removeStylePropTags(pPr, tags)
      if (removed.length) updated.push("removeParagraphProps")
      cleanupEmptyProp(target, pPr)
    }
  }
  cleanupEmptyProp(target, pPr)

  // Character properties.
  const runFmt = {}
  if (op.run !== undefined && op.run !== null) {
    if (typeof op.run !== "object" || Array.isArray(op.run)) {
      throw new DocxError("update_style run must be an object of character properties.", { code: "EARGS" })
    }
    for (const [key, value] of Object.entries(op.run)) {
      const mapped = STYLE_RUN_KEY_MAP[key]
      if (!mapped) {
        throw new DocxError(`Unknown update_style run property "${key}". Supported: ${Object.keys(STYLE_RUN_KEY_MAP).join(", ")}.`, {
          code: "EARGS",
        })
      }
      if (value !== undefined) runFmt[mapped] = value
    }
  }
  let rPr = firstChild(target, "w:rPr")
  const hasRunFmt = Object.keys(runFmt).length > 0
  if (hasRunFmt) {
    if (!rPr) rPr = insertOrdered(target, stylesDoc.createElement("w:rPr"), ORDER.style)
    applyRunFormat(stylesDoc, rPr, runFmt)
    updated.push("run")
  }
  let runRemoved = []
  if (op.removeRunProps !== undefined) {
    const tags = []
    for (const name of asNameList(op.removeRunProps)) {
      for (const tag of resolvePropTags(RUN_PROP_ALIASES, name, "run")) tags.push(tag)
    }
    if (tags.length) {
      if (!rPr) rPr = firstChild(target, "w:rPr")
      runRemoved = removeStylePropTags(rPr, tags)
      if (runRemoved.length) updated.push("removeRunProps")
      cleanupEmptyProp(target, rPr)
    }
  }
  cleanupEmptyProp(target, rPr)

  // Synchronise the linked character style (e.g. "Heading 1 Char" / "标题 2 Char").
  let linkId = null
  if (op.link === null) linkId = null
  else if (op.link !== undefined) linkId = String(op.link)
  else {
    const linkEl = firstChild(target, "w:link")
    linkId = linkEl ? attr(linkEl, "w:val") : null
  }
  let linkedStyle
  const hasRunChanges = hasRunFmt || runRemoved.length > 0
  if (linkId && linkId !== styleId && op.updateLinkedStyle !== false) {
    let linked = styleElements(stylesDoc).find((el) => attr(el, "w:styleId") === linkId) ?? null
    let linkedCreated = false
    if (!linked && (op.link !== undefined || hasRunChanges)) {
      const id = validateStyleId(linkId, "link")
      linked = stylesDoc.createElement("w:style")
      linked.setAttribute("w:type", "character")
      linked.setAttribute("w:styleId", id)
      const baseName = styleNameOf(target) || styleId
      const nameEl = insertOrdered(linked, stylesDoc.createElement("w:name"), ORDER.style)
      nameEl.setAttribute("w:val", `${baseName} Char`)
      if (styleElements(stylesDoc).some((el) => attr(el, "w:styleId") === "DefaultParagraphFont")) {
        const baseEl = insertOrdered(linked, stylesDoc.createElement("w:basedOn"), ORDER.style)
        baseEl.setAttribute("w:val", "DefaultParagraphFont")
      }
      const backEl = insertOrdered(linked, stylesDoc.createElement("w:link"), ORDER.style)
      backEl.setAttribute("w:val", styleId)
      root.appendChild(linked)
      linkedCreated = true
    }
    if (linked) {
      const backEl = ensureStyleChild(stylesDoc, linked, "w:link")
      backEl.setAttribute("w:val", styleId)
      const linkedUpdated = []
      if (hasRunChanges) {
        let lrPr = firstChild(linked, "w:rPr")
        if (hasRunFmt) {
          if (!lrPr) lrPr = insertOrdered(linked, stylesDoc.createElement("w:rPr"), ORDER.style)
          applyRunFormat(stylesDoc, lrPr, runFmt)
          linkedUpdated.push("run")
        }
        if (runRemoved.length) {
          if (!lrPr) lrPr = firstChild(linked, "w:rPr")
          removeStylePropTags(lrPr, runRemoved.map((n) => `w:${n}`))
          cleanupEmptyProp(linked, lrPr)
        }
      }
      if (linkedCreated) linkedUpdated.push("created")
      linkedStyle = { styleId: linkId, created: linkedCreated, updated: linkedUpdated }
    }
  }

  if (op.link === null && previousLinkId && previousLinkId !== styleId) {
    const oldLinked = styleElements(stylesDoc).find((el) => attr(el, "w:styleId") === previousLinkId)
    const backEl = oldLinked ? firstChild(oldLinked, "w:link") : null
    if (backEl && attr(backEl, "w:val") === styleId) oldLinked.removeChild(backEl)
  }

  return {
    styleId,
    name: styleNameOf(target) || styleId,
    created,
    updated,
    ...(linkedStyle ? { linkedStyle } : {}),
  }
}

async function opSetParagraphStyle(model, op, env) {
  const p = resolveParagraph(model, op.index)
  // Clear existing direct formatting first, then apply the requested style/properties.
  const cleared = applyClearDirectFormatting(model.doc, p, op)
  const pPr = ensurePPr(p)
  const props = paragraphPropOptions(op)
  const { borderBottom, ...rest } = props
  applyParagraphProps(model.doc, pPr, rest)
  if (borderBottom) applyParagraphProps(model.doc, pPr, { borderBottom })
  applyParagraphPropRemovals(model.doc, pPr, op)
  return cleared ? { index: op.index, cleared } : { index: op.index }
}

async function opInsertTable(model, op, env) {
  const rows = op.rows
  if (!Array.isArray(rows) || rows.length === 0 || !rows.every((r) => Array.isArray(r))) {
    throw new DocxError("insert_table requires 'rows' as a 2D array of cell strings (rows[0] is the header when header is true).", {
      code: "EARGS",
    })
  }
  const colCount = Math.max(1, ...rows.map((r) => r.length))
  const ctx = blockContext(model, env.baseDir)
  const totalWidth = ctx.maxWidthTwips
  let colWidthsTwips
  if (Array.isArray(op.columnWidths) && op.columnWidths.length === colCount) {
    colWidthsTwips = op.columnWidths.map((w) => parseLengthToTwips(w, "cm"))
  } else {
    colWidthsTwips = Array.from({ length: colCount }, () => Math.floor(totalWidth / colCount))
  }
  const header = op.header !== false
  const colAligns = Array.isArray(op.alignments) ? op.alignments : null
  const tableRowsData = []
  for (let r = 0; r < rows.length; r += 1) {
    const isHeader = header && r === 0
    const cells = []
    for (let c = 0; c < colCount; c += 1) {
      const raw = rows[r][c]
      let content = ""
      let align = colAligns?.[c] ?? op.align ?? "left"
      if (typeof raw === "string") content = raw
      else if (raw && typeof raw === "object") {
        content = raw.markdown ?? raw.text ?? ""
        if (raw.align) align = raw.align
      }
      const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"))
      const runs = await tokensToNodes(tokens, { ...ctx, extraMarks: isHeader ? { bold: true } : {} })
      cells.push({ paragraphs: [makeCellParagraph(ctx.doc, runs, { align, header: isHeader })] })
    }
    tableRowsData.push(cells)
  }
  const tbl = makeTable(ctx.doc, {
    rows: tableRowsData,
    header,
    style: op.style || "TableGrid",
    colWidthsTwips,
    totalWidthTwips: totalWidth,
    align: op.align === "center" || op.align === "right" ? op.align : undefined,
    headerShading: op.headerShading !== false,
  })
  return insertElements(model, [tbl], op.index)
}

async function opUpdateTableCell(model, op, env) {
  const tbl = model.blockAt(op.index)
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" })
  const rows = tableRows(tbl)
  const row = Number(op.row)
  const col = Number(op.col)
  if (!Number.isInteger(row) || row < 1 || row > rows.length) {
    throw new DocxError(`Row ${op.row} is out of range (table has ${rows.length} rows, 1-based).`, { code: "EINDEX" })
  }
  const cells = rowCells(rows[row - 1])
  if (!Number.isInteger(col) || col < 1 || col > cells.length) {
    throw new DocxError(`Column ${op.col} is out of range (row ${row} has ${cells.length} cells, 1-based).`, { code: "EINDEX" })
  }
  const tc = cells[col - 1]
  const ctx = blockContext(model, env.baseDir)
  const content = op.markdown ?? op.text ?? ""
  const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"))
  const runs = await tokensToNodes(tokens, ctx)
  for (const c of childElements(tc)) if (c.tagName !== "w:tcPr") tc.removeChild(c)
  tc.appendChild(makeCellParagraph(ctx.doc, runs, {}))
  return { index: op.index, row, col }
}

async function opAddTableRow(model, op, env) {
  const tbl = model.blockAt(op.index)
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" })
  if (!Array.isArray(op.values)) throw new DocxError("add_table_row requires 'values' (array of cell strings).", { code: "EARGS" })
  const ctx = blockContext(model, env.baseDir)
  const rows = tableRows(tbl)
  const colWidths = tableColWidths(tbl)
  const aligns = Array.isArray(op.alignments) ? op.alignments : null
  const tr = await buildTableRow(ctx.doc, op.values, { colWidths, header: false, aligns }, ctx)
  if (op.position !== undefined && op.position !== null) {
    const pos = Number(op.position)
    if (!Number.isInteger(pos) || pos < 1 || pos > rows.length) {
      throw new DocxError(`Row position ${op.position} is out of range (table has ${rows.length} rows).`, { code: "EINDEX" })
    }
    tbl.insertBefore(tr, rows[pos - 1])
    return { index: op.index, addedAtRow: pos }
  }
  tbl.appendChild(tr)
  return { index: op.index, addedAtRow: rows.length + 1 }
}

async function opDeleteTableRow(model, op) {
  const tbl = model.blockAt(op.index)
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" })
  const rows = tableRows(tbl)
  const row = Number(op.row)
  if (!Number.isInteger(row) || row < 1 || row > rows.length) {
    throw new DocxError(`Row ${op.row} is out of range (table has ${rows.length} rows, 1-based).`, { code: "EINDEX" })
  }
  if (rows.length === 1) {
    model.removeBlocks(op.index, 1)
    return { index: op.index, removedTable: true, message: "Removed the whole table because its last row was deleted." }
  }
  tbl.removeChild(rows[row - 1])
  return { index: op.index, removedRow: row }
}

async function opMergeTableCells(model, op) {
  const doc = model.doc
  const tbl = model.blockAt(op.index)
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" })
  const rows = tableRows(tbl)
  const rowSpan = op.rowSpan === undefined ? 1 : Math.floor(Number(op.rowSpan))
  const colSpan = op.colSpan === undefined ? 1 : Math.floor(Number(op.colSpan))
  const r0 = Number(op.row) - 1
  const c0 = Number(op.col) - 1
  if (!Number.isInteger(r0) || r0 < 0 || r0 >= rows.length) throw new DocxError(`Row ${op.row} is out of range.`, { code: "EINDEX" })
  if (!Number.isInteger(c0) || c0 < 0) throw new DocxError(`Column ${op.col} is invalid.`, { code: "EINDEX" })
  if (rowSpan < 1 || colSpan < 1 || r0 + rowSpan > rows.length) {
    throw new DocxError(`Merge range row=${op.row}, rowSpan=${rowSpan} exceeds the table.`, { code: "EINDEX" })
  }
  const topCells = rowCells(rows[r0])
  if (c0 + colSpan > topCells.length) throw new DocxError(`Merge range col=${op.col}, colSpan=${colSpan} exceeds the row width.`, { code: "EINDEX" })
  if (rowSpan === 1 && colSpan === 1) return { index: op.index, message: "Nothing to merge." }

  const topLeft = topCells[c0]
  const topLeftTcPr = firstChild(topLeft, "w:tcPr") ?? insertOrdered(topLeft, doc.createElement("w:tcPr"), [])
  const absorbParagraphs = (tc) => {
    const paras = childElements(tc).filter((c) => c.tagName === "w:p")
    for (const p of paras) {
      const hasContent = childElements(p).some((c) => c.tagName !== "w:pPr")
      if (hasContent) topLeft.appendChild(p)
    }
  }

  // Remove horizontally merged cells (top row) and merge their content into top-left.
  for (let c = c0 + 1; c < c0 + colSpan; c += 1) {
    absorbParagraphs(topCells[c])
    topCells[c].parentNode.removeChild(topCells[c])
  }
  if (colSpan > 1) {
    ensureChild(topLeftTcPr, "w:gridSpan", ORDER.tcPr).setAttribute("w:val", String(colSpan))
  }
  if (rowSpan > 1) {
    const vMerge = ensureChild(topLeftTcPr, "w:vMerge", ORDER.tcPr)
    vMerge.setAttribute("w:val", "restart")
    for (let r = r0 + 1; r < r0 + rowSpan; r += 1) {
      const cells = rowCells(rows[r])
      if (c0 + colSpan > cells.length) {
        throw new DocxError(`Merge range col=${op.col}, colSpan=${colSpan} exceeds row ${r + 1} width.`, { code: "EINDEX" })
      }
      const cell = cells[c0]
      const tcPr = firstChild(cell, "w:tcPr") ?? insertOrdered(cell, doc.createElement("w:tcPr"), [])
      absorbParagraphs(cell)
      for (const c of childElements(cell)) if (c.tagName !== "w:tcPr") cell.removeChild(c)
      cell.appendChild(doc.createElement("w:p"))
      const gs = ensureChild(tcPr, "w:gridSpan", ORDER.tcPr)
      gs.setAttribute("w:val", String(colSpan))
      const vm = ensureChild(tcPr, "w:vMerge", ORDER.tcPr)
      vm.removeAttribute("w:val")
      for (let c = c0 + 1; c < c0 + colSpan; c += 1) {
        absorbParagraphs(cells[c])
        cells[c].parentNode.removeChild(cells[c])
      }
    }
  }
  // Ensure top-left cell ends with at least one paragraph.
  if (!firstChild(topLeft, "w:p")) topLeft.appendChild(doc.createElement("w:p"))
  return { index: op.index, merged: { row: op.row, col: op.col, rowSpan, colSpan } }
}

async function opInsertImage(model, op, env) {
  const ctx = blockContext(model, env.baseDir)
  const loaded = await loadImage(op.image ?? op.path, env.baseDir)
  const widthCm = op.width !== undefined ? parseLengthToCm(op.width, "cm") : undefined
  const heightCm = op.height !== undefined ? parseLengthToCm(op.height, "cm") : undefined
  const run = makeImageRun(model.pkg, model.doc, "word/document.xml", {
    buffer: loaded.buffer,
    ext: loaded.ext,
    widthCm,
    heightCm,
    alt: op.alt || loaded.name,
    name: loaded.name,
    maxWidthTwips: ctx.maxWidthTwips,
  })
  const p = makeParagraph(model.doc, { align: op.align || "center", spacing: { before: 4, after: 4 } }, [run])
  return insertElements(model, [p], op.index)
}

async function opInsertPageBreak(model, op) {
  const p = makeParagraph(model.doc, {}, [makePageBreakRun(model.doc)])
  return insertElements(model, [p], op.index)
}

function isPageBreakElement(node) {
  return node && node.tagName === "w:br" && attr(node, "w:type") === "page"
}

function runHasMeaningfulContent(run) {
  for (const child of childElements(run)) {
    if (child.tagName === "w:rPr") continue
    if (child.tagName === "w:t") {
      if ((child.textContent ?? "").length > 0) return true
      continue
    }
    return true
  }
  return false
}

async function opRemovePageBreaks(model, op) {
  const p = resolveParagraph(model, op.index)
  const scope = op.scope === undefined || op.scope === null ? "all" : String(op.scope)
  if (scope !== "all" && scope !== "start") {
    throw new DocxError(`Invalid scope "${scope}" for remove_page_breaks. Use "all" (default) or "start".`, { code: "EARGS" })
  }
  let seenContent = false
  let removed = 0
  const touchedRuns = new Set()
  for (const run of collectParagraphRuns(p)) {
    for (const child of childElements(run)) {
      if (child.tagName === "w:rPr") continue
      if (isPageBreakElement(child)) {
        if (scope === "all" || !seenContent) {
          run.removeChild(child)
          removed += 1
          touchedRuns.add(run)
        }
        continue
      }
      if (child.tagName === "w:t") {
        if ((child.textContent ?? "").trim().length > 0) seenContent = true
        continue
      }
      if (child.tagName === "w:tab" || child.tagName === "w:softHyphen" || child.tagName === "w:lastRenderedPageBreak") continue
      seenContent = true
    }
  }
  let removedRuns = 0
  for (const run of touchedRuns) {
    if (!runHasMeaningfulContent(run)) {
      run.parentNode?.removeChild(run)
      removedRuns += 1
    }
  }
  return { index: op.index, removed, removedRuns }
}

async function opInsertSection(model, op, env) {
  const doc = model.doc
  if (op.index === undefined || op.index === null || op.index === "end") {
    throw new DocxError("insert_section requires 'index' (the block where the new section starts).", { code: "EARGS" })
  }
  model.blockAt(op.index)
  const originalSectPr = model.ensureBodySectPr()
  const newSectPr = originalSectPr.cloneNode(true)
  const prevSectPr = originalSectPr.cloneNode(true)
  // Remove type on previous section copy? It keeps how it starts; fine.
  setSectPrType(doc, newSectPr, op.type || "nextPage")
  if (op.page) applyPageSetupToSectPr(doc, newSectPr, op.page)
  // Do not silently inherit the previous section's page-number restart/format.
  if (op.inheritPageNumbering !== true) {
    const inherited = firstChild(newSectPr, "w:pgNumType")
    if (inherited) newSectPr.removeChild(inherited)
  }
  if (op.pageNumberStart !== undefined || op.pageNumberFormat !== undefined) {
    const pn = {}
    if (op.pageNumberStart !== undefined) pn.start = op.pageNumberStart
    if (op.pageNumberFormat !== undefined) pn.format = op.pageNumberFormat
    applyPageNumberingToSectPr(doc, newSectPr, pn)
  }
  const breakParagraph = makeSectionBreakParagraph(doc, prevSectPr)
  model.insertElements([breakParagraph], op.index)
  model.body.replaceChild(newSectPr, originalSectPr)
  const sections = model.sections()
  return { sections: sections.length, newSection: sections.length, breakParagraphIndex: op.index }
}

async function opSetPageSetup(model, op) {
  const sections = model.resolveSections(op.section, { defaultAll: true })
  const page = {}
  if (op.size !== undefined) page.size = op.size
  if (op.orientation !== undefined) page.orientation = op.orientation
  if (op.margins !== undefined) page.margins = op.margins
  if (Object.keys(page).length === 0) throw new DocxError("set_page_setup requires size, orientation or margins.", { code: "EARGS" })
  for (const sec of sections) applyPageSetupToSectPr(model.doc, sec.sectPr, page)
  return { sectionsUpdated: sections.map((s) => s.index) }
}

async function opSetPageNumbering(model, op) {
  if (op.clear !== true && op.start === undefined && op.format === undefined) {
    throw new DocxError("set_page_numbering requires start, format or clear=true.", { code: "EARGS" })
  }
  const sections = model.resolveSections(op.section, { defaultAll: true })
  const opts = { clear: op.clear === true }
  if (op.start !== undefined) opts.start = op.start
  if (op.format !== undefined) opts.format = op.format
  for (const sec of sections) applyPageNumberingToSectPr(model.doc, sec.sectPr, opts)
  const settings = sections.map((sec) => {
    const pn = readPageSetup(sec.sectPr).pageNumbering
    return { section: sec.index, explicit: pn.explicit, start: pn.start, format: pn.format }
  })
  return {
    sectionsUpdated: sections.map((s) => s.index),
    pageNumbering: settings.length === 1 ? settings[0] : settings,
  }
}

async function opSetHeaderFooter(model, op, env, kind) {
  const res = await setHeaderFooter(model, {
    kind,
    content: op.content ?? "",
    type: op.type,
    section: op.section,
    baseDir: env.baseDir,
  })
  return { kind, part: res.part, cleared: res.cleared }
}

async function opInsertToc(model, op, env) {
  const styles = readStyles(model.pkg)
  const headingCounts = {}
  let totalHeadings = 0
  for (const block of model.blocks()) {
    if (block.tagName !== "w:p") continue
    const level = headingLevelOf(block, styles)
    if (level >= 1 && level <= 6) {
      const key = String(level)
      headingCounts[key] = (headingCounts[key] ?? 0) + 1
      totalHeadings += 1
    }
  }
  const minLevel = Math.min(6, Math.max(1, Number(op.minLevel ?? 1)))
  const maxLevel = Math.min(6, Math.max(minLevel, Number(op.maxLevel ?? 3)))
  let headingsInRange = 0
  for (const [level, count] of Object.entries(headingCounts)) {
    const n = Number(level)
    if (n >= minLevel && n <= maxLevel) headingsInRange += count
  }
  let warning
  if (headingsInRange === 0) {
    warning =
      `No headings found in levels ${minLevel}-${maxLevel} (document has ${totalHeadings} heading(s)). ` +
      "The TOC field was inserted but will have no entries until headings exist and the field is updated in Word."
    if (op.requireHeadings === true) throw new DocxError(warning, { code: "ENOHEADINGS" })
  }
  setUpdateFields(model.pkg, true)
  const p = makeTocParagraph(model.doc, {
    minLevel: op.minLevel,
    maxLevel: op.maxLevel,
    hyperlinks: op.hyperlinks,
    placeholder: op.placeholder,
  })
  const info = insertElements(model, [p], op.index)
  return {
    ...info,
    headingCounts,
    headingsInRange,
    ...(warning ? { warning } : {}),
  }
}

async function opAddBookmark(model, op, env) {
  const p = resolveParagraph(model, op.index)
  const doc = model.doc
  const name = String(op.name ?? "").trim()
  if (!/^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff-]{0,39}$/.test(name)) {
    throw new DocxError(
      `Invalid bookmark name "${name}". Use 1-40 characters: letters, digits, underscore, hyphen, CJK; must not start with a digit or contain spaces.`,
      { code: "EARGS" },
    )
  }
  for (const node of Array.from(doc.documentElement.getElementsByTagName("w:bookmarkStart"))) {
    if (attr(node, "w:name") === name) throw new DocxError(`Bookmark "${name}" already exists.`, { code: "EARGS" })
  }
  const id = model.nextBookmarkId()
  const start = el(doc, "w:bookmarkStart", { "w:id": String(id), "w:name": name })
  const end = el(doc, "w:bookmarkEnd", { "w:id": String(id) })
  const hasQuery = op.find !== undefined || op.regex !== undefined
  if (hasQuery) {
    const { text } = collectTextRuns(p)
    const ranges = findMatchRanges(text, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false })
    if (!ranges.length) throw new DocxError(`Bookmark anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" })
    const iso = isolateRange(p, ranges[0].start, ranges[0].end)
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const parent = iso.runs[0].parent
      parent.insertBefore(start, iso.runs[0].node)
      parent.insertBefore(end, iso.runs[iso.runs.length - 1].node.nextSibling)
      return { index: op.index, bookmark: name, id, anchored: "text" }
    }
  }
  const pPr = firstChild(p, "w:pPr")
  if (pPr) p.insertBefore(start, pPr.nextSibling)
  else p.insertBefore(start, p.firstChild)
  p.appendChild(end)
  return { index: op.index, bookmark: name, id, anchored: hasQuery ? "paragraph (fallback)" : "paragraph" }
}

async function opAddComment(model, op, env) {
  const p = resolveParagraph(model, op.index)
  const doc = model.doc
  const text = String(op.comment ?? "").trim()
  if (!text) throw new DocxError("add_comment requires non-empty 'comment' text.", { code: "EARGS" })
  const pkg = model.pkg
  const { part, doc: cdoc } = ensureCommentsPart(pkg)
  let maxId = -1
  for (const c of Array.from(cdoc.documentElement.getElementsByTagName("w:comment"))) {
    maxId = Math.max(maxId, Number(attr(c, "w:id") ?? -1))
  }
  const id = maxId + 1
  const author = String(op.author || "opencode-docx-editor")
  const date = op.date || new Date().toISOString().replace(/\.\d{3}Z$/, "Z")
  const commentEl = cdoc.createElement("w:comment")
  commentEl.setAttribute("w:id", String(id))
  commentEl.setAttribute("w:author", author)
  commentEl.setAttribute("w:date", date)
  commentEl.setAttribute("w:initials", String(op.initials || author.slice(0, 2).toUpperCase()))
  const ctx = {
    pkg,
    doc: cdoc,
    partPath: part,
    baseDir: env.baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(doc)),
  }
  const blocks = parseMarkdown(text)
  const paras = blocks.length ? await renderBlocks(blocks, ctx) : []
  const pNodes = paras.filter((n) => n.tagName === "w:p")
  if (!pNodes.length) pNodes.push(cdoc.createElement("w:p"))
  for (const cp of pNodes) {
    const pPr = ensurePPr(cp)
    const pStyle = firstChild(pPr, "w:pStyle")
    if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "CommentText")
    commentEl.appendChild(cp)
  }
  cdoc.documentElement.appendChild(commentEl)

  const rangeStart = el(doc, "w:commentRangeStart", { "w:id": String(id) })
  const rangeEnd = el(doc, "w:commentRangeEnd", { "w:id": String(id) })
  const refRun = doc.createElement("w:r")
  const refPr = insertOrdered(refRun, doc.createElement("w:rPr"), [])
  ensureChild(refPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "CommentReference")
  refRun.appendChild(el(doc, "w:commentReference", { "w:id": String(id) }))
  const hasQuery = op.find !== undefined || op.regex !== undefined
  let anchored = "paragraph"
  if (hasQuery) {
    const { text: ptext } = collectTextRuns(p)
    const ranges = findMatchRanges(ptext, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false })
    if (!ranges.length) throw new DocxError(`Comment anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" })
    const iso = isolateRange(p, ranges[0].start, ranges[0].end)
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const parent = iso.runs[0].parent
      parent.insertBefore(rangeStart, iso.runs[0].node)
      const after = iso.runs[iso.runs.length - 1].node.nextSibling
      parent.insertBefore(rangeEnd, after)
      parent.insertBefore(refRun, rangeEnd.nextSibling)
      anchored = "text"
    }
  }
  if (anchored === "paragraph") {
    const pPr = firstChild(p, "w:pPr")
    if (pPr) p.insertBefore(rangeStart, pPr.nextSibling)
    else p.insertBefore(rangeStart, p.firstChild)
    p.appendChild(rangeEnd)
    p.appendChild(refRun)
  }
  return { index: op.index, commentId: id, anchored }
}

async function opAddFootnote(model, op, env) {
  const p = resolveParagraph(model, op.index)
  const doc = model.doc
  const text = String(op.footnote ?? op.text ?? "").trim()
  if (!text) throw new DocxError("add_footnote requires non-empty 'footnote' text.", { code: "EARGS" })
  const pkg = model.pkg
  const { part, doc: fdoc } = ensureFootnotesPart(pkg)
  let maxId = 0
  for (const f of Array.from(fdoc.documentElement.getElementsByTagName("w:footnote"))) {
    maxId = Math.max(maxId, Number(attr(f, "w:id") ?? 0))
  }
  const id = maxId + 1
  const footnoteEl = fdoc.createElement("w:footnote")
  footnoteEl.setAttribute("w:id", String(id))
  const ctx = {
    pkg,
    doc: fdoc,
    partPath: part,
    baseDir: env.baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(doc)),
  }
  const blocks = parseMarkdown(text)
  const rendered = blocks.length ? await renderBlocks(blocks, ctx) : []
  const paras = rendered.filter((n) => n.tagName === "w:p")
  // Prepend the footnote reference mark run.
  const startP = paras[0] ?? fdoc.createElement("w:p")
  const markRun = fdoc.createElement("w:r")
  const markPr = insertOrdered(markRun, fdoc.createElement("w:rPr"), [])
  ensureChild(markPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "FootnoteReference")
  markRun.appendChild(fdoc.createElement("w:footnoteRef"))
  const startPPr = firstChild(startP, "w:pPr")
  if (startPPr) startP.insertBefore(markRun, startPPr.nextSibling)
  else startP.insertBefore(markRun, startP.firstChild)
  startP.insertBefore(fdoc.createTextNode(" "), markRun.nextSibling)
  if (!paras.length) paras.push(startP)
  for (const fp of paras) {
    const pPr = ensurePPr(fp)
    const pStyle = firstChild(pPr, "w:pStyle")
    if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "FootnoteText")
    footnoteEl.appendChild(fp)
  }
  fdoc.documentElement.appendChild(footnoteEl)

  const refRun = doc.createElement("w:r")
  const refPr = insertOrdered(refRun, doc.createElement("w:rPr"), [])
  ensureChild(refPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "FootnoteReference")
  refRun.appendChild(el(doc, "w:footnoteReference", { "w:id": String(id) }))
  const hasQuery = op.find !== undefined || op.regex !== undefined
  let anchored = "end of paragraph"
  if (hasQuery) {
    const { text: ptext } = collectTextRuns(p)
    const ranges = findMatchRanges(ptext, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false })
    if (!ranges.length) throw new DocxError(`Footnote anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" })
    const iso = isolateRange(p, ranges[0].start, ranges[0].end)
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const last = iso.runs[iso.runs.length - 1]
      last.parent.insertBefore(refRun, last.node.nextSibling)
      anchored = "after text"
    }
  }
  if (anchored === "end of paragraph") p.appendChild(refRun)
  return { index: op.index, footnoteId: id, anchored }
}

async function opInsertFormula(model, op, env) {
  const doc = model.doc
  const display = op.display !== false
  let xml
  if (op.latex !== undefined && op.latex !== null) {
    xml = latexToOmmlXml(String(op.latex), display)
  } else if (op.omml !== undefined && op.omml !== null) {
    const raw = String(op.omml).trim()
    if (raw.startsWith("<m:oMathPara")) xml = raw
    else if (raw.startsWith("<m:oMath")) xml = display ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>${raw}</m:oMathPara>` : raw
    else xml = display
      ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${raw}</m:oMath></m:oMathPara>`
      : `<m:oMath>${raw}</m:oMath>`
  } else {
    throw new DocxError("insert_formula requires 'latex' (subset) or raw 'omml'.", { code: "EARGS" })
  }
  const p = makeParagraph(doc, {})
  const frag = parseXmlFragment(doc, xml)
  for (const child of Array.from(frag.childNodes)) p.appendChild(child)
  return { ...insertElements(model, [p], op.index), format: "omml" }
}

async function opSetWatermark(model, op, env) {
  const res = await setWatermark(model, { ...op, baseDir: env.baseDir })
  return { watermark: res.text, part: res.part }
}

const HANDLERS = {
  insert_markdown: opInsertMarkdown,
  insert_heading: opInsertHeading,
  insert_paragraph: opInsertParagraph,
  update_paragraph: opUpdateParagraph,
  delete_block: opDeleteBlock,
  replace_text: opReplaceText,
  format_text: opFormatText,
  set_paragraph_style: opSetParagraphStyle,
  update_style: opUpdateStyle,
  insert_table: opInsertTable,
  update_table_cell: opUpdateTableCell,
  add_table_row: opAddTableRow,
  delete_table_row: opDeleteTableRow,
  merge_table_cells: opMergeTableCells,
  insert_image: opInsertImage,
  insert_page_break: opInsertPageBreak,
  remove_page_breaks: opRemovePageBreaks,
  insert_section: opInsertSection,
  set_page_setup: opSetPageSetup,
  set_page_numbering: opSetPageNumbering,
  set_header: (model, op, env) => opSetHeaderFooter(model, op, env, "header"),
  set_footer: (model, op, env) => opSetHeaderFooter(model, op, env, "footer"),
  insert_toc: opInsertToc,
  add_bookmark: opAddBookmark,
  add_comment: opAddComment,
  add_footnote: opAddFootnote,
  insert_formula: opInsertFormula,
  set_watermark: opSetWatermark,
}

export const EDIT_OP_NAMES = Object.keys(HANDLERS)

/**
 * Apply a batch of edit operations to a document model (in memory).
 * @param {import("./document.js").DocumentModel} model
 * @param {Array<{op: string}>} ops
 * @param {{ baseDir?: string }} [options]
 */
export async function applyEditOps(model, ops, options = {}) {
  if (!Array.isArray(ops) || ops.length === 0) {
    throw new DocxError("ops must be a non-empty array of edit operations.", { code: "EARGS" })
  }
  const env = { baseDir: options.baseDir || process.cwd(), nextRevId: null }
  let nextRev = model.nextRevisionId()
  env.nextRevId = () => {
    const id = nextRev
    nextRev += 1
    return id
  }
  const results = []
  for (let i = 0; i < ops.length; i += 1) {
    const op = ops[i]
    if (!op || typeof op !== "object" || typeof op.op !== "string") {
      throw new DocxError(`Operation ${i + 1}: each operation must be an object with a string "op" field.`, { code: "EARGS" })
    }
    const handler = HANDLERS[op.op]
    if (!handler) {
      throw new DocxError(`Operation ${i + 1}: unknown op "${op.op}". Supported: ${EDIT_OP_NAMES.join(", ")}.`, {
        code: "EARGS",
      })
    }
    try {
      const result = await handler(model, op, env)
      results.push({ op: op.op, ...result })
    } catch (error) {
      if (error instanceof DocxError) {
        throw new DocxError(`Operation ${i + 1} (${op.op}) failed: ${error.message}`, { code: error.code, hint: error.hint })
      }
      throw new DocxError(`Operation ${i + 1} (${op.op}) failed: ${error instanceof Error ? error.message : String(error)}`)
    }
  }
  return results
}

export { cmToTwips, getContentHeightTwips }
