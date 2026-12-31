import { REL } from "../../constants.js"
import { readPageSetup } from "../page.js"
import { readNumberingMap } from "../ooxml/numbering.js"
import { ommlToText } from "../ooxml/formula.js"
import { headingLevelOf } from "../read.js"
import { readStyles, styleChain, paragraphStyleId, visibleText } from "../textmap.js"
import { attr, childElements, firstChild, firstDescendant } from "../xml.js"

// -----------------------------------------------------------------------------
// Small helpers
// -----------------------------------------------------------------------------

const twToPt = (tw) => Math.round((Number(tw) / 20) * 100) / 100
const twToMm = (tw) => Math.round((Number(tw) / 1440) * 25.4 * 100) / 100

function escHtml(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
}
function escAttr(text) {
  return escHtml(text).replace(/"/g, "&quot;")
}

const FONT_ALIASES = {
  宋体: "SimSun",
  SimSun: "SimSun",
  黑体: "SimHei",
  SimHei: "SimHei",
  微软雅黑: "Microsoft YaHei",
  楷体: "KaiTi",
  KaiTi: "KaiTi",
  仿宋: "FangSong",
  FangSong: "FangSong",
  等线: "DengXian",
}

function fontStack(ascii, hAnsi, eastAsia) {
  const names = []
  for (const raw of [ascii, hAnsi, eastAsia]) {
    if (!raw) continue
    const alias = FONT_ALIASES[raw] || raw
    names.push(`"${alias}"`)
    if (alias !== raw) names.push(`"${raw}"`)
  }
  const fallback = ['"Microsoft YaHei"', '"Noto Sans CJK SC"', '"Noto Serif CJK SC"', '"WenQuanYi Micro Hei"', "sans-serif"]
  return [...new Set([...names, ...fallback])].join(",")
}

const HIGHLIGHT_CSS = {
  yellow: "#ffff00", green: "#00ff00", cyan: "#00ffff", magenta: "#ff00ff", blue: "#0000ff",
  red: "#ff0000", darkBlue: "#000080", darkCyan: "#008080", darkGreen: "#008000", darkMagenta: "#800080",
  darkRed: "#800000", darkYellow: "#808000", darkGray: "#808080", lightGray: "#c0c0c0", black: "#000000",
  white: "#ffffff",
}

function toggleOn(node) {
  const v = attr(node, "w:val")
  if (v === null) return true
  return !["0", "false", "off"].includes(String(v).toLowerCase())
}

function mapAlign(value) {
  if (!value) return null
  if (["center", "right", "both", "justify", "distribute", "left", "start", "end"].includes(value)) {
    if (value === "both" || value === "justify") return "justify"
    if (value === "start") return "left"
    if (value === "end") return "right"
    if (value === "distribute") return "justify"
    return value
  }
  return null
}

// -----------------------------------------------------------------------------
// Style/format extraction
// -----------------------------------------------------------------------------

function extractPPr(pPr) {
  const out = {}
  if (!pPr) return out
  const jc = firstChild(pPr, "w:jc")
  if (jc) out.align = attr(jc, "w:val")
  const spacing = firstChild(pPr, "w:spacing")
  if (spacing) {
    for (const key of ["before", "after", "line", "beforeLines", "afterLines"]) {
      const v = attr(spacing, `w:${key}`)
      if (v !== null && v !== "auto") out[`space_${key}`] = Number(v)
    }
    const rule = attr(spacing, "w:lineRule")
    if (rule) out.lineRule = rule
  }
  const ind = firstChild(pPr, "w:ind")
  if (ind) {
    for (const key of ["left", "start", "right", "end", "firstLine", "hanging"]) {
      const v = attr(ind, `w:${key}`)
      if (v !== null) out[`ind_${key}`] = Number(v)
    }
  }
  const outline = firstChild(pPr, "w:outlineLvl")
  if (outline) out.outlineLvl = Number(attr(outline, "w:val"))
  const numPr = firstChild(pPr, "w:numPr")
  if (numPr) {
    const ilvl = firstChild(numPr, "w:ilvl")
    const numId = firstChild(numPr, "w:numId")
    if (ilvl) out.ilvl = Number(attr(ilvl, "w:val"))
    if (numId) out.numId = Number(attr(numId, "w:val"))
  }
  for (const tag of ["keepNext", "pageBreakBefore", "keepLines"]) {
    const n = firstChild(pPr, `w:${tag}`)
    if (n) out[tag] = toggleOn(n)
  }
  const shd = firstChild(pPr, "w:shd")
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.fill = attr(shd, "w:fill")
  const pBdr = firstChild(pPr, "w:pBdr")
  if (pBdr) {
    for (const [side, key] of [["bottom", "borderBottom"], ["left", "borderLeft"], ["top", "borderTop"], ["right", "borderRight"]]) {
      const b = firstChild(pBdr, `w:${side}`)
      if (b && attr(b, "w:val") && attr(b, "w:val") !== "none" && attr(b, "w:val") !== "nil") {
        out[key] = { sz: Number(attr(b, "w:sz") ?? 4), color: attr(b, "w:color") || "auto", space: Number(attr(b, "w:space") ?? 0) }
      }
    }
  }
  return out
}

function extractRPr(rPr) {
  const out = {}
  if (!rPr) return out
  for (const [tag, key] of [["b", "bold"], ["i", "italic"], ["strike", "strike"], ["caps", "caps"]]) {
    const n = firstChild(rPr, `w:${tag}`)
    if (n) out[key] = toggleOn(n)
  }
  const u = firstChild(rPr, "w:u")
  if (u) out.underline = attr(u, "w:val") !== "none"
  const color = firstChild(rPr, "w:color")
  if (color && attr(color, "w:val")) out.color = attr(color, "w:val")
  const sz = firstChild(rPr, "w:sz")
  if (sz) out.size = Number(attr(sz, "w:val"))
  const fonts = firstChild(rPr, "w:rFonts")
  if (fonts) {
    out.fontAscii = attr(fonts, "w:ascii")
    out.fontHAnsi = attr(fonts, "w:hAnsi")
    out.fontEastAsia = attr(fonts, "w:eastAsia")
  }
  const hl = firstChild(rPr, "w:highlight")
  if (hl) out.highlight = attr(hl, "w:val")
  const shd = firstChild(rPr, "w:shd")
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.shading = attr(shd, "w:fill")
  const va = firstChild(rPr, "w:vertAlign")
  if (va) out.vertAlign = attr(va, "w:val")
  const rStyle = firstChild(rPr, "w:rStyle")
  if (rStyle) out.rStyle = attr(rStyle, "w:val")
  return out
}

function normalizeP(p) {
  if (p.ind_left === undefined && p.ind_start !== undefined) p.ind_left = p.ind_start
  if (p.ind_right === undefined && p.ind_end !== undefined) p.ind_right = p.ind_end
  return p
}

function parseDocDefaults(stylesDoc) {
  const p = {}
  const r = {}
  if (!stylesDoc) return { p: { space_after: 160, space_line: 259, lineRule: "auto" }, r }
  const root = stylesDoc.documentElement
  const defaults = firstChild(root, "w:docDefaults")
  if (defaults) {
    const pPrDef = firstChild(defaults, "w:pPrDefault")
    const rPrDef = firstChild(defaults, "w:rPrDefault")
    Object.assign(p, extractPPr(firstChild(pPrDef, "w:pPr")))
    Object.assign(r, extractRPr(firstChild(rPrDef, "w:rPr")))
  }
  if (p.space_after === undefined) p.space_after = 160
  if (p.space_line === undefined) {
    p.space_line = 259
    p.lineRule = "auto"
  }
  return { p, r }
}

function resolveParagraph(styles, defaults, p) {
  const styleId = paragraphStyleId(p)
  const chain = styleChain(styles, styleId)
  let pAcc = { ...defaults.p }
  let rAcc = { ...defaults.r }
  for (const s of [...chain].reverse()) {
    pAcc = { ...pAcc, ...extractPPr(firstChild(s.element, "w:pPr")) }
    rAcc = { ...rAcc, ...extractRPr(firstChild(s.element, "w:rPr")) }
  }
  const directPPr = firstChild(p, "w:pPr")
  pAcc = { ...pAcc, ...extractPPr(directPPr) }
  return { p: normalizeP(pAcc), paraR: rAcc, styleId, chain }
}

function resolveRunFormat(styles, paraR, r) {
  const rPr = firstChild(r, "w:rPr")
  const direct = extractRPr(rPr)
  let acc = { ...paraR }
  if (direct.rStyle) {
    const chain = styleChain(styles, direct.rStyle)
    for (const s of [...chain].reverse()) acc = { ...acc, ...extractRPr(firstChild(s.element, "w:rPr")) }
  }
  acc = { ...acc, ...direct }
  return acc
}

function runStyleCss(r) {
  const parts = []
  const font = fontStack(r.fontAscii || r.fontHAnsi, r.fontHAnsi, r.fontEastAsia)
  parts.push(`font-family:${font}`)
  if (r.size) parts.push(`font-size:${r.size / 2}pt`)
  if (r.bold) parts.push("font-weight:700")
  if (r.italic) parts.push("font-style:italic")
  const deco = []
  if (r.underline) deco.push("underline")
  if (r.strike) deco.push("line-through")
  if (deco.length) parts.push(`text-decoration-line:${deco.join(" ")}`)
  if (r.color && r.color !== "auto") parts.push(`color:#${r.color}`)
  if (r.highlight && HIGHLIGHT_CSS[r.highlight]) parts.push(`background-color:${HIGHLIGHT_CSS[r.highlight]}`)
  else if (r.shading) parts.push(`background-color:#${r.shading}`)
  if (r.vertAlign === "superscript") parts.push("vertical-align:super;font-size:70%")
  else if (r.vertAlign === "subscript") parts.push("vertical-align:sub;font-size:70%")
  if (r.caps) parts.push("text-transform:uppercase")
  return parts.join(";")
}

function paragraphStyleCss(p, opts = {}) {
  const parts = []
  const align = mapAlign(p.align)
  if (align) parts.push(`text-align:${align}`)
  const fontSizePt = opts.fontSizePt ?? 11
  if (p.space_before !== undefined) parts.push(`margin-top:${twToPt(p.space_before)}pt`)
  if (p.space_after !== undefined) parts.push(`margin-bottom:${twToPt(p.space_after)}pt`)
  if (p.space_beforeLines !== undefined) parts.push(`margin-top:${(p.space_beforeLines / 100) * fontSizePt}pt`)
  if (p.space_afterLines !== undefined) parts.push(`margin-bottom:${(p.space_afterLines / 100) * fontSizePt}pt`)
  if (p.space_line !== undefined) {
    if (p.lineRule === "exact" || p.lineRule === "atLeast") parts.push(`line-height:${twToPt(p.space_line)}pt`)
    else parts.push(`line-height:${Math.round((p.space_line / 240) * 1000) / 1000}`)
  }
  if (p.ind_left !== undefined) parts.push(`margin-left:${twToPt(p.ind_left)}pt`)
  if (p.ind_right !== undefined) parts.push(`margin-right:${twToPt(p.ind_right)}pt`)
  if (p.ind_firstLine !== undefined) parts.push(`text-indent:${twToPt(p.ind_firstLine)}pt`)
  if (p.ind_hanging !== undefined) parts.push(`text-indent:-${twToPt(p.ind_hanging)}pt`)
  if (p.fill) parts.push(`background-color:#${p.fill}`)
  for (const [key, prop] of [["borderBottom", "border-bottom"], ["borderTop", "border-top"], ["borderLeft", "border-left"], ["borderRight", "border-right"]]) {
    if (p[key]) {
      const color = p[key].color === "auto" ? "#444" : `#${p[key].color}`
      parts.push(`${prop}:${Math.max(0.5, p[key].sz / 8)}pt solid ${color}`)
      if (p[key].space) parts.push(`${prop === "border-left" ? "padding-left" : prop === "border-top" ? "padding-top" : prop === "border-bottom" ? "padding-bottom" : "padding-right"}:${twToPt(p[key].space * 20)}pt`)
    }
  }
  if (opts.extra) parts.push(opts.extra)
  parts.push("white-space:pre-wrap;overflow-wrap:break-word;orphans:2;widows:2")
  return parts.join(";")
}

// -----------------------------------------------------------------------------
// Numbering
// -----------------------------------------------------------------------------

function toRoman(n) {
  const map = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]]
  let out = ""
  let v = Math.max(1, n)
  for (const [num, sym] of map) while (v >= num) { out += sym; v -= num }
  return out
}

function toLetters(n) {
  let out = ""
  let v = Math.max(1, n)
  while (v > 0) {
    v -= 1
    out = String.fromCharCode(97 + (v % 26)) + out
    v = Math.floor(v / 26)
  }
  return out
}

function formatListNumber(n, fmt) {
  switch (fmt) {
    case "lowerLetter": return toLetters(n)
    case "upperLetter": return toLetters(n).toUpperCase()
    case "lowerRoman": return toRoman(n)
    case "upperRoman": return toRoman(n).toUpperCase()
    case "decimalZero": return String(n).padStart(2, "0")
    case "none": return ""
    default: return String(n)
  }
}

function createListState(numbering) {
  const counters = new Map() // numId -> array
  return function marker(numId, ilvl) {
    const def = numbering.get(numId)
    if (!def) return null
    const lvl = def.levels?.[ilvl]
    if (!lvl) return null
    if (lvl.numFmt === "bullet") return { text: lvl.lvlText || "•", left: lvl.left, hanging: lvl.hanging }
    if (lvl.numFmt === "none") return { text: "", left: lvl.left, hanging: lvl.hanging }
    let arr = counters.get(numId)
    if (!arr) {
      arr = []
      counters.set(numId, arr)
    }
    if (arr[ilvl] === undefined) arr[ilvl] = (Number(lvl.start ?? 1) || 1) - 1
    arr[ilvl] += 1
    for (let l = ilvl + 1; l < 9; l += 1) arr[l] = undefined
    const text = String(lvl.lvlText || `%${ilvl + 1}.`).replace(/%(\d)/g, (_, d) => {
      const idx = Number(d) - 1
      const l = def.levels?.[idx]
      const val = arr[idx] ?? (Number(l?.start ?? 1) || 1)
      return formatListNumber(val, l?.numFmt ?? "decimal")
    })
    return { text, left: lvl.left, hanging: lvl.hanging }
  }
}

// -----------------------------------------------------------------------------
// Main builder
// -----------------------------------------------------------------------------

/**
 * Convert a DocumentModel into an HTML document body + paginated CSS suitable for Paged.js.
 * @param {import("../document.js").DocumentModel} model
 * @returns {Promise<{ bodyHtml: string, css: string, sectionCount: number, warnings: string[] }>}
 */
export async function buildDocxHtml(model) {
  const pkg = model.pkg
  const doc = model.doc
  const styles = readStyles(pkg)
  const defaults = parseDocDefaults(pkg.has("word/styles.xml") ? pkg.xml("word/styles.xml") : null)
  const numbering = readNumberingMap(pkg)
  const listMarker = createListState(numbering)
  const docRels = await pkg.getRels("word/document.xml")
  const relById = new Map(docRels.map((r) => [r.id, r]))
  const mediaCache = new Map()
  const imageMissing = new Set()
  const footnotes = readFootnoteTexts(pkg, docRels)
  const warnings = []

  async function mediaDataUri(partPath) {
    if (mediaCache.has(partPath)) return mediaCache.get(partPath)
    let uri = null
    try {
      const buf = await pkg.readBuffer(partPath)
      const ext = (partPath.split(".").pop() || "").toLowerCase()
      const mime =
        ext === "png" ? "image/png" : ext === "jpeg" || ext === "jpg" ? "image/jpeg" : ext === "gif" ? "image/gif" : ext === "bmp" ? "image/bmp" : ext === "webp" ? "image/webp" : "application/octet-stream"
      uri = `data:${mime};base64,${buf.toString("base64")}`
    } catch {
      uri = null
    }
    mediaCache.set(partPath, uri)
    return uri
  }

  async function renderRun(r, paraR) {
    const fmt = resolveRunFormat(styles, paraR, r)
    const parts = []
    for (const child of childElements(r)) {
      const tag = child.tagName
      if (tag === "w:t") {
        parts.push(escHtml(child.textContent ?? ""))
      } else if (tag === "w:tab") {
        parts.push(`<span style="display:inline-block;width:2em"></span>`)
      } else if (tag === "w:br") {
        if (attr(child, "w:type") === "page") parts.push(`<span class="docx-pagebreak"></span>`)
        else parts.push("<br/>")
      } else if (tag === "w:cr") {
        parts.push("<br/>")
      } else if (tag === "w:noBreakHyphen") {
        parts.push("-")
      } else if (tag === "w:drawing") {
        const blip = firstDescendant(child, "a:blip")
        const rId = blip ? attr(blip, "r:embed") : null
        const rel = rId ? relById.get(rId) : null
        const target = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null
        const extent = firstDescendant(child, "wp:extent")
        const cx = extent ? Number(attr(extent, "cx") ?? 0) : 0
        const cy = extent ? Number(attr(extent, "cy") ?? 0) : 0
        const uri = target ? await mediaDataUri(target) : null
        if (uri) {
          const size = cx && cy ? `width:${Math.round((cx / 12700) * 100) / 100}pt;height:${Math.round((cy / 12700) * 100) / 100}pt` : "max-width:100%"
          parts.push(`<img src="${uri}" style="${size};vertical-align:bottom" alt=""/>`)
        } else if (target) {
          if (!imageMissing.has(target)) {
            imageMissing.add(target)
            warnings.push(`image part not found: ${target}`)
          }
        }
      } else if (tag === "w:footnoteReference") {
        const id = Number(attr(child, "w:id") ?? 0)
        const text = footnotes.get(id)
        if (text) parts.push(`<span class="docx-footnote">${escHtml(text)}</span>`)
        else parts.push(`<sup>[${id}]</sup>`)
      } else if (tag === "w:pict" || tag === "w:object") {
        // watermarks / OLE objects are not drawn in the HTML approximation
      } else if (tag === "w:instrText" || tag === "w:fldChar" || tag === "w:commentReference" || tag === "w:footnoteRef" || tag === "w:endnoteReference") {
        // skipped
      } else if (tag === "w:sym") {
        const ch = attr(child, "w:char")
        if (ch) parts.push(escHtml(String.fromCharCode(parseInt(ch, 16))))
      }
    }
    const content = parts.join("")
    if (!content) return ""
    return `<span style="${escAttr(runStyleCss(fmt))}">${content}</span>`
  }

  async function renderInlineChild(child, paraR, linkHref) {
    const tag = child.tagName
    if (tag === "w:r") {
      return renderRun(child, paraR)
    }
    if (tag === "w:hyperlink") {
      const rId = attr(child, "r:id")
      const anchor = attr(child, "w:anchor")
      let href = anchor ? `#${anchor}` : "#"
      if (rId) {
        const rel = relById.get(rId)
        if (rel) href = rel.target
      }
      return `<a href="${escAttr(href)}" style="color:#0563c1;text-decoration:underline">${await renderInlineChildren(child, paraR, href)}</a>`
    }
    if (tag === "w:ins" || tag === "w:smartTag" || tag === "w:moveTo" || tag === "w:sdtContent") {
      return renderInlineChildren(child, paraR, linkHref)
    }
    if (tag === "w:sdt") {
      const content = firstChild(child, "w:sdtContent")
      return content ? renderInlineChildren(content, paraR, linkHref) : ""
    }
    if (tag === "w:fldSimple") {
      const instr = attr(child, "w:instr") || ""
      if (/^\s*TOC\b/i.test(instr)) {
        return `<span style="background:#eef2f7;border:1px dashed #9aa7b8;padding:1pt 4pt;color:#44546a">[TOC]</span>`
      }
      return renderInlineChildren(child, paraR, linkHref)
    }
    if (tag === "m:oMath" || tag === "m:oMathPara" || tag === "w:oMath" || tag === "w:oMathPara") {
      return `<span style="font-family:'Cambria Math','Times New Roman',serif;font-style:italic">${escHtml(ommlToText(child))}</span>`
    }
    // w:del, w:moveFrom, bookmarks, comment ranges, proofErr: ignored
    return ""
  }

  async function renderInlineChildren(node, paraR, linkHref) {
    let out = ""
    for (const child of childElements(node)) {
      out += await renderInlineChild(child, paraR, linkHref)
    }
    return out
  }

  function isPurePageBreakRun(r) {
    const kids = childElements(r).filter((c) => c.tagName !== "w:rPr")
    return kids.length === 1 && kids[0].tagName === "w:br" && attr(kids[0], "w:type") === "page"
  }

  async function renderParagraph(p, opts = {}) {
    const resolved = resolveParagraph(styles, defaults, p)
    const pProps = resolved.p
    let markerHtml = ""
    let listExtraCss = ""
    if (pProps.numId && pProps.numId > 0 && !opts.noListMarker) {
      const ilvl = pProps.ilvl ?? 0
      const marker = listMarker(pProps.numId, ilvl)
      if (marker) {
        const left = pProps.ind_left ?? marker.left ?? 720 * (ilvl + 1)
        const hanging = pProps.ind_hanging ?? marker.hanging ?? 360
        if (pProps.ind_left === undefined) listExtraCss += `margin-left:${twToPt(left)}pt;`
        if (pProps.ind_firstLine === undefined && pProps.ind_hanging === undefined) listExtraCss += `text-indent:-${twToPt(hanging)}pt;`
        markerHtml = `<span style="display:inline-block;min-width:${twToPt(hanging)}pt;text-indent:0;white-space:nowrap">${escHtml(marker.text)}</span>`
      }
    }
    const segments = [markerHtml]
    let field = null
    for (const child of childElements(p)) {
      if (child.tagName === "w:r") {
        const fldChar = firstChild(child, "w:fldChar")
        if (fldChar) {
          const ftype = attr(fldChar, "w:fldCharType")
          if (ftype === "begin") {
            field = { instr: "", phase: "instr", result: "" }
            continue
          }
          if (ftype === "separate") {
            if (field) field.phase = "result"
            continue
          }
          if (ftype === "end") {
            if (field) {
              const upper = field.instr.trim().toUpperCase()
              let piece
              if (/^PAGE\b/.test(upper)) piece = `<span class="docx-field-page"></span>`
              else if (/^(NUMPAGES|SECTIONPAGES)\b/.test(upper)) piece = `<span class="docx-field-pages"></span>`
              else if (/^TOC\b/.test(upper) && !field.result) {
                piece = `<span style="background:#eef2f7;border:1px dashed #9aa7b8;padding:1pt 4pt;color:#44546a">[TOC]</span>`
              } else piece = field.result
              segments[segments.length - 1] += piece
            }
            field = null
            continue
          }
        }
        if (field) {
          const instrEl = firstChild(child, "w:instrText")
          if (instrEl) {
            field.instr += instrEl.textContent ?? ""
            continue
          }
          if (field.phase === "result") {
            field.result += await renderInlineChild(child, resolved.paraR, null)
            continue
          }
        }
        if (isPurePageBreakRun(child)) {
          segments.push("")
          continue
        }
      }
      segments[segments.length - 1] += await renderInlineChild(child, resolved.paraR, null)
    }
    const heading = headingLevelOf(p, styles)
    const classes = ["docx-p"]
    if (heading) classes.push(`docx-h${heading}`)
    if (pProps.pageBreakBefore) classes.push("docx-pb-before")
    if (pProps.keepNext) classes.push("docx-keep-next")
    const style = paragraphStyleCss(pProps, { extra: listExtraCss || undefined })

    if (segments.length === 1) {
      const inner = segments[0] || "<br/>"
      return `<p class="${classes.join(" ")}" style="${escAttr(style)}">${inner}</p>`
    }
    let out = ""
    for (let i = 0; i < segments.length; i += 1) {
      const isLast = i === segments.length - 1
      const seg = segments[i]
      if (!seg) {
        if (!isLast) out += `<div class="docx-pb-after"></div>`
        continue
      }
      out += `<p class="${classes.join(" ")}${isLast ? "" : " docx-pb-after"}" style="${escAttr(style)}">${seg}</p>`
    }
    return out
  }

  async function renderParagraphsInContainer(container, opts = {}) {
    let html = ""
    for (const child of childElements(container)) {
      if (child.tagName === "w:p") html += await renderParagraph(child, opts)
      else if (child.tagName === "w:tbl") html += await renderTable(child)
      else if (child.tagName === "w:sdt") {
        const content = firstChild(child, "w:sdtContent")
        if (content) html += await renderParagraphsInContainer(content, opts)
      }
    }
    return html
  }

  function tableBordersCss(tbl, tblPr) {
    let bordersEl = tblPr ? firstChild(tblPr, "w:tblBorders") : null
    if (!bordersEl) {
      const styleId = tblPr ? attr(firstChild(tblPr, "w:tblStyle") ?? tblPr, "w:val") : null
      for (const s of styleChain(styles, styleId)) {
        const sp = firstChild(s.element, "w:tblPr")
        const b = sp ? firstChild(sp, "w:tblBorders") : null
        if (b) {
          bordersEl = b
          break
        }
      }
    }
    const pick = (side) => {
      if (!bordersEl) return null
      const b = firstChild(bordersEl, `w:${side}`)
      if (!b) return null
      const val = attr(b, "w:val") || "single"
      if (["none", "nil"].includes(val)) return "none"
      const color = attr(b, "w:color")
      return `${Math.max(0.5, Number(attr(b, "w:sz") ?? 4) / 8)}pt solid ${!color || color === "auto" ? "#555" : `#${color}`}`
    }
    return { top: pick("top"), left: pick("left"), bottom: pick("bottom"), right: pick("right"), insideH: pick("insideH"), insideV: pick("insideV") }
  }

  async function renderTable(tbl) {
    const tblPr = firstChild(tbl, "w:tblPr")
    const borders = tableBordersCss(tbl, tblPr)
    const gridEl = firstChild(tbl, "w:tblGrid")
    const gridCols = gridEl
      ? childElements(gridEl).filter((c) => c.tagName === "w:gridCol").map((c) => Number(attr(c, "w:w") ?? 0))
      : []
    const totalW = gridCols.reduce((a, b) => a + (b || 0), 0) || 9000
    let colgroup = ""
    if (gridCols.length) {
      colgroup = `<colgroup>${gridCols.map((w) => `<col style="width:${w ? Math.round((w / totalW) * 10000) / 100 : 0}%"/>`).join("")}</colgroup>`
    }
    const rows = childElements(tbl).filter((c) => c.tagName === "w:tr")
    // Pass 1: map each row's cells onto grid columns and accumulate vertical
    // merge rowspans before any HTML is emitted (a restart cell is rendered in
    // an earlier row than the continuation cells that increase its rowSpan).
    const active = new Map() // grid column -> entry (vertical merge in progress)
    const rowEntries = []
    for (const tr of rows) {
      const cells = childElements(tr).filter((c) => c.tagName === "w:tc")
      const entries = []
      let col = 0
      const incremented = new Set()
      for (const tc of cells) {
        const tcPr = firstChild(tc, "w:tcPr")
        const gsEl = tcPr ? firstChild(tcPr, "w:gridSpan") : null
        const gridSpan = Math.max(1, Number(gsEl ? attr(gsEl, "w:val") : 1) || 1)
        const vmEl = tcPr ? firstChild(tcPr, "w:vMerge") : null
        const vMerge = vmEl ? attr(vmEl, "w:val") || "continue" : null
        if (vMerge === "continue" && active.has(col)) {
          const entry = active.get(col)
          if (!incremented.has(entry)) {
            entry.rowSpan += 1
            incremented.add(entry)
          }
          entries.push({ coveredBy: entry })
          col += gridSpan
          continue
        }
        for (let c = col; c < col + gridSpan; c += 1) active.delete(c)
        const entry = { tc, col, colSpan: gridSpan, rowSpan: 1, tcPr, vMerge }
        entries.push(entry)
        if (vMerge === "restart") for (let c = col; c < col + gridSpan; c += 1) active.set(c, entry)
        col += gridSpan
      }
      rowEntries.push(entries)
    }
    // Pass 2: emit HTML using the final rowspan/colspan values.
    let rowsHtml = ""
    for (const entries of rowEntries) {
      let cellsHtml = ""
      for (const entry of entries) {
        if (entry.coveredBy) continue
        const { tc, tcPr } = entry
        const cellCss = []
        const spanAttr = entry.rowSpan > 1 ? ` rowspan="${entry.rowSpan}"` : ""
        const colspanAttr = entry.colSpan > 1 ? ` colspan="${entry.colSpan}"` : ""
        if (borders.top) cellCss.push(`border-top:${borders.top};`)
        if (borders.bottom) cellCss.push(`border-bottom:${borders.bottom};`)
        if (borders.left) cellCss.push(`border-left:${borders.left};`)
        if (borders.right) cellCss.push(`border-right:${borders.right};`)
        const shd = tcPr ? firstChild(tcPr, "w:shd") : null
        if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") cellCss.push(`background-color:#${attr(shd, "w:fill")};`)
        const vAlign = tcPr ? firstChild(tcPr, "w:vAlign") : null
        if (vAlign) {
          const va = attr(vAlign, "w:val")
          cellCss.push(`vertical-align:${va === "center" ? "middle" : va === "bottom" ? "bottom" : "top"};`)
        }
        const inner = await renderParagraphsInContainer(tc, {})
        cellsHtml += `<td${colspanAttr}${spanAttr} style="${escAttr(cellCss.join(""))}">${inner || "<p class=\"docx-p\"><br/></p>"}</td>`
      }
      rowsHtml += `<tr>${cellsHtml}</tr>`
    }
    const tableCss = ["width:100%", "border-collapse:collapse", "table-layout:fixed", "margin:4pt 0"]
    if (borders.insideH && borders.insideH !== "none") tableCss.push(`--docx-inside-h:${borders.insideH}`)
    return `<table class="docx-table" style="${escAttr(tableCss.join(";"))}">${colgroup}<tbody>${rowsHtml}</tbody></table>`
  }

  async function renderBlock(block) {
    if (block.tagName === "w:p") return renderParagraph(block)
    if (block.tagName === "w:tbl") return renderTable(block)
    if (block.tagName === "w:sdt") {
      const content = firstChild(block, "w:sdtContent")
      return content ? renderParagraphsInContainer(content) : ""
    }
    return ""
  }

  // --- Sections / page rules ------------------------------------------------
  const sections = model.sections()
  const blocks = model.blocks()
  const settingsDoc = pkg.has("word/settings.xml") ? pkg.xml("word/settings.xml") : null
  const evenAndOdd = settingsDoc ? Boolean(firstChild(settingsDoc.documentElement, "w:evenAndOddHeaders")) : false
  const inherited = { header: {}, footer: {} }

  const refsForSection = (sectPr, kind) => {
    const out = { ...inherited[kind] }
    const qname = kind === "header" ? "w:headerReference" : "w:footerReference"
    for (const ref of childElements(sectPr)) {
      if (ref.tagName !== qname) continue
      const type = attr(ref, "w:type") || "default"
      const rId = attr(ref, "r:id")
      const rel = rId ? relById.get(rId) : null
      if (rel) out[type] = pkg.resolveRelTarget("word/document.xml", rel)
    }
    inherited[kind] = out
    return out
  }

  const boxFor = (kind, align) => {
    const pos = kind === "header" ? "top" : "bottom"
    if (align === "center") return `${pos}-center`
    if (align === "right" || align === "end") return `${pos}-right`
    return `${pos}-left`
  }

  function marginBoxes(part, kind) {
    const boxes = {}
    if (!part || !pkg.has(part)) return boxes
    let pdoc
    try {
      pdoc = pkg.xml(part)
    } catch {
      return boxes
    }
    for (const p of Array.from(pdoc.documentElement.getElementsByTagName("w:p"))) {
      const pieces = fieldPieces(p)
      if (!pieces.length) continue
      const pPr = firstChild(p, "w:pPr")
      const jc = pPr ? firstChild(pPr, "w:jc") : null
      const align = jc ? attr(jc, "w:val") : "left"
      const box = boxFor(kind, align)
      if (!boxes[box]) boxes[box] = []
      if (boxes[box].length) boxes[box].push({ type: "text", text: " " })
      for (const pc of pieces) boxes[box].push(pc)
    }
    return boxes
  }

  const outSections = []
  for (let idx = 0; idx < sections.length; idx += 1) {
    const sec = sections[idx]
    const n = idx + 1
    const info = readPageSetup(sec.sectPr) || {}
    const size = info.size || { widthCm: 21, heightCm: 29.7, orientation: "portrait" }
    const m = info.margins || { top: 2.54, right: 3.17, bottom: 2.54, left: 3.17 }
    const headers = refsForSection(sec.sectPr, "header")
    const footers = refsForSection(sec.sectPr, "footer")
    const secBlocks = blocks.slice(sec.startBlock - 1, sec.endBlock)
    let secHtml = ""
    for (const block of secBlocks) secHtml += await renderBlock(block)
    const breakType = info.breakType || "nextPage"
    let breakBefore = "page"
    if (idx === 0 || breakType === "continuous") breakBefore = "auto"
    else if (breakType === "evenPage") breakBefore = "right"
    else if (breakType === "oddPage") breakBefore = "left"
    outSections.push({
      index: n,
      bodyHtml: secHtml,
      page: {
        widthCm: size.widthCm,
        heightCm: size.heightCm,
        margins: m,
        titlePage: Boolean(info.titlePage),
        evenAndOdd,
        boxes: {
          default: { ...marginBoxes(headers.default, "header"), ...marginBoxes(footers.default, "footer") },
          first: { ...marginBoxes(headers.first, "header"), ...marginBoxes(footers.first, "footer") },
          even: { ...marginBoxes(headers.even, "header"), ...marginBoxes(footers.even, "footer") },
        },
        breakBefore,
      },
    })
  }

  const baseCss = `html, body { margin: 0; padding: 0; }
body { color: #000; }
.docx-p { margin: 0; }
.docx-pb-before { break-before: page; }
.docx-keep-next { break-after: avoid; }
.docx-pagebreak { break-after: page; }
.docx-pb-after { break-after: page; }
.docx-field-page::after, .docx-field-pages::after { content: "1"; }
.docx-table { border-collapse: collapse; }
.docx-table td { padding: 2pt 5pt; vertical-align: middle; }
.docx-table td > .docx-p:first-child { margin-top: 0; }
.docx-table td > .docx-p:last-child { margin-bottom: 0; }
.docx-footnote { float: footnote; font-size: 9pt; }
::footnote-call { content: counter(footnote); vertical-align: super; font-size: 70%; }
::footnote-marker { content: counter(footnote) ". "; }
`
  return { baseCss, sections: outSections, sectionCount: sections.length, warnings }
}

function fieldPieces(p) {
  const pieces = []
  let field = null
  let inResult = false
  const pushText = (text) => {
    if (!text) return
    const last = pieces[pieces.length - 1]
    if (last && last.type === "text") last.text += text
    else pieces.push({ type: "text", text })
  }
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
          if (field !== null) emitField(field, pieces, pushText)
          inResult = true
        } else if (type === "end") {
          if (field !== null && !inResult) emitField(field, pieces, pushText)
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
        if (inResult && field !== null) continue
        pushText(child.textContent ?? "")
        continue
      }
      if (tag === "w:tab") {
        pushText(" ")
        continue
      }
      if (tag === "w:br" || tag === "w:cr") {
        pushText(" ")
        continue
      }
      if (tag === "w:drawing" || tag === "w:pict" || tag === "w:object" || tag === "w:footnoteReference") continue
      visit(child)
    }
  }
  visit(p)
  // trim empty pieces
  return pieces.filter((pc) => pc.type === "counter" || pc.text.length > 0)
}

function emitField(instr, pieces, pushText) {
  const clean = instr.trim().toUpperCase()
  if (clean.startsWith("PAGE")) pieces.push({ type: "counter", name: "page" })
  else if (clean.startsWith("NUMPAGES") || clean.startsWith("SECTIONPAGES")) pieces.push({ type: "counter", name: "pages" })
  else if (clean.startsWith("TOC")) pushText("[TOC]")
  else pushText("")
}

function readFootnoteTexts(pkg, docRels) {
  const out = new Map()
  const rel = docRels.find((r) => r.type === REL.footnotes)
  const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null
  if (!part || !pkg.has(part)) return out
  try {
    const fdoc = pkg.xml(part)
    for (const fn of Array.from(fdoc.documentElement.getElementsByTagName("w:footnote"))) {
      const id = Number(attr(fn, "w:id") ?? 0)
      if (id <= 0) continue
      const paras = childElements(fn).filter((c) => c.tagName === "w:p")
      const text = paras.map((p) => visibleText(p).trim()).filter(Boolean).join(" ")
      out.set(id, text)
    }
  } catch {
    // ignore malformed footnotes part
  }
  return out
}
