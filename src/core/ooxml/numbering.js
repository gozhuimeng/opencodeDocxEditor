import { CT, ORDER, REL } from "../../constants.js"
import { attr, childElements, createXmlDocument, el, firstChild, firstDescendant, parseXml } from "../xml.js"

const W_ONLY = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" }

function bulletLevel(level) {
  const bullets = ["•", "○", "▪"]
  const char = bullets[level % bullets.length]
  const left = 720 * (level + 1)
  return (
    `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${char}"/>` +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`
  )
}

function decimalLevel(level) {
  const left = 720 * (level + 1)
  return (
    `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${level + 1}."/>` +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
    `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:hint="default"/></w:rPr></w:lvl>`
  )
}

function buildLevels(doc, kind) {
  const xml = Array.from({ length: 9 }, (_, i) => (kind === "decimal" ? decimalLevel(i) : bulletLevel(i))).join("")
  const tmp = parseXml(`<w:numbering xmlns:w="${W_ONLY["xmlns:w"]}">${xml}</w:numbering>`, "numbering levels")
  return childElements(tmp.documentElement).map((lvl) => doc.importNode(lvl, true))
}

/** Ensure word/numbering.xml exists and return its document. */
export function ensureNumberingPart(pkg) {
  const part = "word/numbering.xml"
  if (pkg.has(part)) return pkg.xml(part)
  const doc = createXmlDocument("w:numbering", {}, W_ONLY)
  pkg.setXml(part, doc)
  pkg.ensureRelSync("word/document.xml", { type: REL.numbering, target: "numbering.xml" })
  pkg.ensureOverride("/word/numbering.xml", CT.numbering)
  return doc
}

function ensureAbstractNum(doc, kind) {
  const abstracts = Array.from(doc.documentElement.getElementsByTagName("w:abstractNum"))
  for (const abs of abstracts) {
    const lvl = firstChild(abs, "w:lvl")
    const fmt = lvl ? firstChild(lvl, "w:numFmt") : null
    const val = fmt ? attr(fmt, "w:val") : null
    if (val === kind) {
      const id = attr(abs, "w:abstractNumId")
      if (id !== null) return id
    }
  }
  let maxId = -1
  for (const abs of abstracts) maxId = Math.max(maxId, Number(attr(abs, "w:abstractNumId") ?? -1))
  const newId = maxId + 1
  const abs = el(doc, "w:abstractNum", { "w:abstractNumId": String(newId) })
  const nsid = (0x10000000 + newId * 7919 + (kind === "decimal" ? 0x20000000 : 0)).toString(16).toUpperCase().padStart(8, "0").slice(-8)
  abs.appendChild(el(doc, "w:nsid", { "w:val": nsid }))
  abs.appendChild(el(doc, "w:multiLevelType", { "w:val": "hybridMultilevel" }))
  abs.appendChild(el(doc, "w:tmpl", { "w:val": nsid }))
  for (const lvl of buildLevels(doc, kind)) abs.appendChild(lvl)
  // abstractNum elements must precede num elements.
  const firstNum = firstDescendant(doc.documentElement, "w:num")
  if (firstNum && firstNum.parentNode === doc.documentElement) doc.documentElement.insertBefore(abs, firstNum)
  else doc.documentElement.appendChild(abs)
  return String(newId)
}

/**
 * Create a fresh list numbering instance (restarts ordered lists at `start`).
 * @param {import("../package.js").DocxPackage} pkg
 * @param {{ ordered?: boolean, start?: number }} options
 * @returns {number} numId
 */
export function allocateListNum(pkg, { ordered = false, start = 1 } = {}) {
  const doc = ensureNumberingPart(pkg)
  const abstractId = ensureAbstractNum(doc, ordered ? "decimal" : "bullet")
  let maxNumId = 0
  for (const num of Array.from(doc.documentElement.getElementsByTagName("w:num"))) {
    maxNumId = Math.max(maxNumId, Number(attr(num, "w:numId") ?? 0))
  }
  const numId = maxNumId + 1
  const num = el(doc, "w:num", { "w:numId": String(numId) })
  num.appendChild(el(doc, "w:abstractNumId", { "w:val": abstractId }))
  if (ordered && Number(start) !== 1) {
    const override = el(doc, "w:lvlOverride", { "w:ilvl": "0" })
    override.appendChild(el(doc, "w:startOverride", { "w:val": String(Math.max(1, Math.round(Number(start) || 1))) }))
    num.appendChild(override)
  }
  doc.documentElement.appendChild(num)
  return numId
}

/**
 * Read numbering definitions for rendering / inspection.
 * @returns {Map<number, { abstractId: number, levels: Array<{numFmt: string, lvlText: string, start: number}> }>}
 */
export function readNumberingMap(pkg) {
  const map = new Map()
  if (!pkg.has("word/numbering.xml")) return map
  const doc = pkg.xml("word/numbering.xml")
  const abstracts = new Map()
  for (const abs of Array.from(doc.documentElement.getElementsByTagName("w:abstractNum"))) {
    const id = Number(attr(abs, "w:abstractNumId"))
    const levels = []
    for (const lvl of Array.from(abs.getElementsByTagName("w:lvl"))) {
      const ilvl = Number(attr(lvl, "w:ilvl") ?? 0)
      const fmtEl = firstChild(lvl, "w:numFmt")
      const textEl = firstChild(lvl, "w:lvlText")
      const startEl = firstChild(lvl, "w:start")
      const lvlPPr = firstChild(lvl, "w:pPr")
      const lvlInd = lvlPPr ? firstChild(lvlPPr, "w:ind") : null
      levels[ilvl] = {
        numFmt: fmtEl ? attr(fmtEl, "w:val") : "decimal",
        lvlText: textEl ? attr(textEl, "w:val") : `%${ilvl + 1}.`,
        start: startEl ? Number(attr(startEl, "w:val") ?? 1) : 1,
        left: lvlInd ? Number(attr(lvlInd, "w:left") ?? attr(lvlInd, "w:start") ?? 720 * (ilvl + 1)) : undefined,
        hanging: lvlInd ? Number(attr(lvlInd, "w:hanging") ?? 360) : undefined,
      }
    }
    abstracts.set(id, levels)
  }
  for (const num of Array.from(doc.documentElement.getElementsByTagName("w:num"))) {
    const numId = Number(attr(num, "w:numId"))
    const absEl = firstChild(num, "w:abstractNumId")
    const abstractId = absEl ? Number(attr(absEl, "w:val")) : -1
    const levels = JSON.parse(JSON.stringify(abstracts.get(abstractId) ?? []))
    for (const ov of Array.from(num.getElementsByTagName("w:lvlOverride"))) {
      const ilvl = Number(attr(ov, "w:ilvl") ?? 0)
      const so = firstChild(ov, "w:startOverride")
      if (so && levels[ilvl]) levels[ilvl].start = Number(attr(so, "w:val") ?? 1)
      const lvl = firstChild(ov, "w:lvl")
      if (lvl) {
        const fmtEl = firstChild(lvl, "w:numFmt")
        const textEl = firstChild(lvl, "w:lvlText")
        if (!levels[ilvl]) levels[ilvl] = { numFmt: "decimal", lvlText: `%${ilvl + 1}.`, start: 1 }
        if (fmtEl) levels[ilvl].numFmt = attr(fmtEl, "w:val")
        if (textEl) levels[ilvl].lvlText = attr(textEl, "w:val")
      }
    }
    map.set(numId, { abstractId, levels })
  }
  return map
}

export { ORDER }
