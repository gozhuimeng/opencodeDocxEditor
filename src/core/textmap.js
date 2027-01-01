import { appendRunContent, applyRunFormat } from "./ooxml/builder.js"
import { ommlToText } from "./ooxml/formula.js"
import { twipsToCm } from "./page.js"
import { attr, childElements, firstChild, insertOrdered } from "./xml.js"

const INLINE_CONTAINERS = new Set(["w:hyperlink", "w:ins", "w:moveTo", "w:smartTag", "w:sdtContent", "w:fldSimple"])
const SPECIAL_RUN_CHILDREN = new Set([
  "w:tab", "w:br", "w:cr", "w:drawing", "w:fldChar", "w:instrText", "w:footnoteReference",
  "w:endnoteReference", "w:commentReference", "w:sym", "w:noBreakHyphen", "w:softHyphen", "w:object",
  "w:pict", "w:ptab",
])

function hasSpecialContent(run) {
  return childElements(run).some((c) => SPECIAL_RUN_CHILDREN.has(c.tagName))
}

/**
 * Collect text runs of a paragraph in document order (excluding deleted text).
 * @param {Element} p
 * @returns {{ runs: Array<{node: Element, parent: Element, text: string, tNodes: Element[], special: boolean, start: number, end: number}>, text: string }}
 */
export function collectTextRuns(p) {
  const runs = []
  let offset = 0
  const visit = (container) => {
    for (const child of childElements(container)) {
      if (child.tagName === "w:r") {
        const tNodes = childElements(child).filter((c) => c.tagName === "w:t")
        const text = tNodes.map((t) => t.textContent ?? "").join("")
        const special = hasSpecialContent(child)
        if (!text && !special) continue
        const start = offset
        offset += text.length
        runs.push({ node: child, parent: container, text, tNodes, special, start, end: offset })
      } else if (INLINE_CONTAINERS.has(child.tagName)) {
        visit(child)
      } else if (child.tagName === "w:sdt") {
        const content = firstChild(child, "w:sdtContent")
        if (content) visit(content)
      }
    }
  }
  visit(p)
  return { runs, text: runs.map((r) => r.text).join("") }
}

/** Full visible text of a paragraph (includes tabs and line breaks, excludes deletions). */
export function visibleText(p) {
  let out = ""
  const visit = (node) => {
    for (const child of childElements(node)) {
      const tag = child.tagName
      if (tag === "w:pPr" || tag === "w:rPr" || tag === "w:del" || tag === "w:moveFrom") continue
      if (tag === "w:t") out += child.textContent ?? ""
      else if (tag === "w:tab") out += "\t"
      else if (tag === "w:br" || tag === "w:cr") out += "\n"
      else if (tag === "w:noBreakHyphen") out += "-"
      else if (tag === "w:instrText" || tag === "w:delText" || tag === "w:instrText") continue
      else if (tag === "w:drawing" || tag === "w:pict" || tag === "w:object") continue
      else if (tag === "m:oMath" || tag === "m:oMathPara") out += ommlToText(child)
      else visit(child)
    }
  }
  visit(p)
  return out
}

/** Replace the content of a run with new text, keeping its w:rPr. */
export function setRunText(run, text) {
  const doc = run.ownerDocument
  for (const child of childElements(run)) {
    if (child.tagName !== "w:rPr") run.removeChild(child)
  }
  appendRunContent(doc, run, String(text))
}

/** Update only w:t children (keeps tabs/breaks/drawings in place). */
export function setRunTextPreservingSpecials(run, text) {
  const doc = run.ownerDocument
  const tNodes = childElements(run).filter((c) => c.tagName === "w:t")
  if (tNodes.length === 0) {
    if (String(text).length > 0) appendRunContent(doc, run, String(text))
    return
  }
  const first = tNodes[0]
  const pieces = String(text).split(/(\n|\t)/)
  // For runs with special children we only support plain text replacement.
  first.textContent = String(text)
  if (/^\s|\s$|\s{2}/.test(String(text))) first.setAttribute("xml:space", "preserve")
  else first.removeAttribute("xml:space")
  for (let i = 1; i < tNodes.length; i += 1) tNodes[i].parentNode.removeChild(tNodes[i])
  void pieces
}

/**
 * Split the run containing `offset` so that a run boundary exists at offset.
 * Returns false when the offset falls inside a run that cannot be split safely.
 */
export function splitRunAtOffset(p, offset) {
  const { runs } = collectTextRuns(p)
  const hit = runs.find((r) => r.start < offset && offset < r.end)
  if (!hit) return true
  if (hit.special) return false
  const local = offset - hit.start
  const leftText = hit.text.slice(0, local)
  const rightText = hit.text.slice(local)
  const right = hit.node.cloneNode(true)
  setRunText(hit.node, leftText)
  setRunText(right, rightText)
  hit.parent.insertBefore(right, hit.node.nextSibling)
  return true
}

/**
 * Isolate the text range [start, end) into whole runs.
 * @returns {{ ok: boolean, runs: Array<ReturnType<typeof collectTextRuns>["runs"][number]> }}
 */
export function isolateRange(p, start, end) {
  if (start === end) {
    // Pure insertion point: split at offset so the boundary is a run boundary.
    const ok = splitRunAtOffset(p, start)
    return { ok, runs: [] }
  }
  const endOk = splitRunAtOffset(p, end)
  const startOk = splitRunAtOffset(p, start)
  if (!startOk || !endOk) return { ok: false, runs: [] }
  const { runs } = collectTextRuns(p)
  const covered = runs.filter((r) => r.text.length > 0 && r.start >= start && r.end <= end)
  const total = covered.reduce((sum, r) => sum + r.text.length, 0)
  return { ok: total === end - start, runs: covered }
}

/**
 * Compute regex/string match ranges.
 * @param {string} text
 * @param {{ find?: string, regex?: string, matchCase?: boolean, all?: boolean }} opts
 * @returns {Array<{ start: number, end: number, match: string }>}
 */
export function findMatchRanges(text, opts) {
  const all = opts.all !== false
  const ranges = []
  if (opts.regex !== undefined && opts.regex !== null) {
    let flags = "g"
    if (!opts.matchCase) flags += "i"
    let re
    try {
      re = new RegExp(opts.regex, flags)
    } catch (error) {
      throw new Error(`Invalid regular expression "${opts.regex}": ${error instanceof Error ? error.message : String(error)}`)
    }
    let m
    let guard = 0
    while ((m = re.exec(text)) !== null && guard++ < 5000) {
      if (m[0].length === 0) {
        re.lastIndex += 1
        if (re.lastIndex > text.length) break
        continue
      }
      ranges.push({ start: m.index, end: m.index + m[0].length, match: m[0], groups: m })
      if (!all) break
    }
    return ranges
  }
  const find = opts.find
  if (typeof find !== "string" || find.length === 0) return []
  const haystack = opts.matchCase === false ? text.toLowerCase() : text
  const needle = opts.matchCase === false ? find.toLowerCase() : find
  let from = 0
  while (from <= haystack.length) {
    const idx = haystack.indexOf(needle, from)
    if (idx === -1) break
    ranges.push({ start: idx, end: idx + find.length, match: text.slice(idx, idx + find.length) })
    if (!all) break
    from = idx + Math.max(1, needle.length)
  }
  return ranges
}

/**
 * Replace a range inside a paragraph using run splitting when possible.
 * Falls back to per-run text editing across nested containers.
 * @returns {{ changed: number, tracked: boolean }}
 */
export function replaceRangeInParagraph(p, start, end, replacement, opts = {}) {
  const doc = p.ownerDocument
  const isolated = isolateRange(p, start, end)
  const replacementText = String(replacement ?? "")
  if (isolated.ok && end > start) {
    const runs = isolated.runs
    const sameParent = runs.every((r) => r.parent === runs[0].parent)
    if (sameParent) {
      const parent = runs[0].parent
      const first = runs[0]
      const firstRPr = firstChild(first.node, "w:rPr")?.cloneNode(true) ?? null
      const stamp = () => opts.date || new Date().toISOString().replace(/\.\d{3}Z$/, "Z")
      if (opts.trackChanges) {
        let lastDel = null
        for (const r of runs) {
          const del = doc.createElement("w:del")
          del.setAttribute("w:id", String(opts.nextId ? opts.nextId() : 1))
          del.setAttribute("w:author", opts.author || "opencode-docx-editor")
          del.setAttribute("w:date", stamp())
          const runNode = r.node
          for (const t of childElements(runNode).filter((c) => c.tagName === "w:t")) {
            const delText = doc.createElement("w:delText")
            delText.setAttribute("xml:space", "preserve")
            delText.textContent = t.textContent ?? ""
            runNode.replaceChild(delText, t)
          }
          r.parent.replaceChild(del, runNode)
          del.appendChild(runNode)
          lastDel = del
        }
        if (replacementText.length > 0) {
          const ins = doc.createElement("w:ins")
          ins.setAttribute("w:id", String(opts.nextId ? opts.nextId() : 1))
          ins.setAttribute("w:author", opts.author || "opencode-docx-editor")
          ins.setAttribute("w:date", stamp())
          const newRun = doc.createElement("w:r")
          if (firstRPr) newRun.appendChild(firstRPr)
          appendRunContent(doc, newRun, replacementText)
          ins.appendChild(newRun)
          parent.insertBefore(ins, lastDel.nextSibling)
        }
        return { changed: 1, tracked: true }
      }
      // Plain replacement: reuse the first run (keeps its formatting), drop the rest.
      setRunText(first.node, replacementText)
      for (let i = 1; i < runs.length; i += 1) runs[i].parent.removeChild(runs[i].node)
      return { changed: 1, tracked: false }
    }
  }

  if (isolated.ok && end === start) {
    // Pure insertion: create a run at the boundary using the previous run's formatting.
    const all = collectTextRuns(p).runs
    const prev = all.filter((r) => r.end <= start && r.text.length > 0).pop()
    const newRun = doc.createElement("w:r")
    const rPr = prev ? firstChild(prev.node, "w:rPr")?.cloneNode(true) : null
    if (rPr) newRun.appendChild(rPr)
    appendRunContent(doc, newRun, replacementText)
    if (prev) prev.parent.insertBefore(newRun, prev.node.nextSibling)
    else p.appendChild(newRun)
    return { changed: 1, tracked: false }
  }

  // Fallback: edit text run by run.
  const { runs } = collectTextRuns(p)
  let inserted = false
  for (const r of runs) {
    if (r.text.length === 0 || r.end <= start || r.start >= end) continue
    const localStart = Math.max(0, start - r.start)
    const localEnd = Math.min(r.text.length, end - r.start)
    const before = r.text.slice(0, localStart)
    const after = r.text.slice(localEnd)
    const insert = inserted ? "" : replacementText
    inserted = true
    const newText = before + insert + after
    if (r.special) setRunTextPreservingSpecials(r.node, newText)
    else setRunText(r.node, newText)
  }
  if (!inserted && replacementText.length > 0) {
    const before = runs.filter((r) => r.start <= start).pop()
    const newRun = doc.createElement("w:r")
    appendRunContent(doc, newRun, replacementText)
    if (before) before.parent.insertBefore(newRun, before.node.nextSibling)
    else p.appendChild(newRun)
  }
  return { changed: inserted ? 1 : 0, tracked: false }
}

/**
 * Apply character formatting to a text range (or the whole paragraph when whole=true).
 * @returns {number} number of runs touched
 */
export function formatRangeInParagraph(p, start, end, formatting, { whole = false } = {}) {
  const doc = p.ownerDocument
  const wholePara = whole || end <= start
  if (!wholePara) {
    splitRunAtOffset(p, end)
    splitRunAtOffset(p, start)
  }
  const { runs } = collectTextRuns(p)
  let touched = 0
  for (const r of runs) {
    if (!wholePara) {
      const fullyInside = r.start >= start && r.end <= end
      const overlaps = r.start < end && r.end > start
      if (!fullyInside && !(overlaps && r.special)) continue
    }
    if (r.text.length === 0 && !!firstChild(r.node, "w:drawing")) continue
    const rPr = firstChild(r.node, "w:rPr") ?? insertOrdered(r.node, doc.createElement("w:rPr"), [])
    if (formatting.clear) {
      for (const c of childElements(rPr)) rPr.removeChild(c)
    }
    applyRunFormat(doc, rPr, formatting)
    touched += 1
  }
  return touched
}

/** Remove the paragraph-mark formatting helper (keeps read-only). */
export function paragraphStyleId(p) {
  const pPr = firstChild(p, "w:pPr")
  const pStyle = pPr ? firstChild(pPr, "w:pStyle") : null
  return pStyle ? pStyle.getAttribute("w:val") : null
}

function toggleOn(node) {
  if (!node) return false
  const v = attr(node, "w:val")
  return v === null || !["0", "false", "off"].includes(String(v).toLowerCase())
}

function round2(n) {
  return Math.round(n * 100) / 100
}

/** Read explicitly-set paragraph properties from a style's w:pPr. */
export function readStyleParagraphProps(pPr) {
  if (!pPr) return null
  const out = {}
  const jc = firstChild(pPr, "w:jc")
  if (jc) out.align = attr(jc, "w:val")
  const outline = firstChild(pPr, "w:outlineLvl")
  if (outline) {
    const v = Number(attr(outline, "w:val"))
    if (Number.isFinite(v)) out.outlineLevel = v
  }
  for (const [tag, key] of [["w:keepNext", "keepNext"], ["w:keepLines", "keepLines"], ["w:pageBreakBefore", "pageBreakBefore"]]) {
    const el = firstChild(pPr, tag)
    if (el) out[key] = toggleOn(el)
  }
  const spacingEl = firstChild(pPr, "w:spacing")
  if (spacingEl) {
    const spacing = {}
    const before = attr(spacingEl, "w:before")
    if (before !== null) spacing.beforePt = round2(Number(before) / 20)
    const after = attr(spacingEl, "w:after")
    if (after !== null) spacing.afterPt = round2(Number(after) / 20)
    const beforeLines = attr(spacingEl, "w:beforeLines")
    if (beforeLines !== null) spacing.beforeLines = round2(Number(beforeLines) / 100)
    const afterLines = attr(spacingEl, "w:afterLines")
    if (afterLines !== null) spacing.afterLines = round2(Number(afterLines) / 100)
    const line = attr(spacingEl, "w:line")
    const lineRule = attr(spacingEl, "w:lineRule")
    if (line !== null) {
      if (lineRule && lineRule !== "auto") {
        spacing.linePt = round2(Number(line) / 20)
        spacing.lineRule = lineRule
      } else {
        spacing.line = round2(Number(line) / 240)
        spacing.lineRule = "auto"
      }
    } else if (lineRule !== null) {
      spacing.lineRule = lineRule
    }
    if (Object.keys(spacing).length) out.spacing = spacing
  }
  const indEl = firstChild(pPr, "w:ind")
  if (indEl) {
    const indent = {}
    for (const [key, outKey] of [["left", "leftCm"], ["right", "rightCm"], ["firstLine", "firstLineCm"], ["hanging", "hangingCm"]]) {
      const raw = attr(indEl, `w:${key}`)
      if (raw !== null) indent[outKey] = twipsToCm(Number(raw))
    }
    if (Object.keys(indent).length) out.indent = indent
  }
  return Object.keys(out).length ? out : null
}

/** Read explicitly-set character properties from a style's w:rPr. */
export function readStyleRunProps(rPr) {
  if (!rPr) return null
  const out = {}
  for (const [tag, key] of [
    ["w:b", "bold"], ["w:i", "italic"], ["w:strike", "strike"], ["w:caps", "caps"], ["w:smallCaps", "smallCaps"],
  ]) {
    const el = firstChild(rPr, tag)
    if (el) out[key] = toggleOn(el)
  }
  const u = firstChild(rPr, "w:u")
  if (u) out.underline = attr(u, "w:val") !== "none"
  const color = firstChild(rPr, "w:color")
  if (color && attr(color, "w:val") && attr(color, "w:val") !== "auto") out.color = String(attr(color, "w:val")).toUpperCase()
  const sz = firstChild(rPr, "w:sz") ?? firstChild(rPr, "w:szCs")
  if (sz && attr(sz, "w:val") !== null) out.sizePt = round2(Number(attr(sz, "w:val")) / 2)
  const rFonts = firstChild(rPr, "w:rFonts")
  if (rFonts) {
    const font = attr(rFonts, "w:eastAsia") || attr(rFonts, "w:ascii") || attr(rFonts, "w:hAnsi")
    if (font) out.font = font
  }
  const hl = firstChild(rPr, "w:highlight")
  if (hl && attr(hl, "w:val")) out.highlight = attr(hl, "w:val")
  const va = firstChild(rPr, "w:vertAlign")
  if (va && attr(va, "w:val")) out.vertAlign = attr(va, "w:val")
  const shd = firstChild(rPr, "w:shd")
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.shading = String(attr(shd, "w:fill")).toUpperCase()
  const rStyle = firstChild(rPr, "w:rStyle")
  if (rStyle && attr(rStyle, "w:val")) out.style = attr(rStyle, "w:val")
  return Object.keys(out).length ? out : null
}

/** Map of styleId -> style info (name, type, basedOn, link, parsed pPr/rPr, ...) from word/styles.xml. */
export function readStyles(pkg) {
  const map = new Map()
  if (!pkg.has("word/styles.xml")) return map
  const doc = pkg.xml("word/styles.xml")
  for (const style of Array.from(doc.documentElement.getElementsByTagName("w:style"))) {
    const id = style.getAttribute("w:styleId")
    if (!id) continue
    const nameEl = firstChild(style, "w:name")
    const basedEl = firstChild(style, "w:basedOn")
    const nextEl = firstChild(style, "w:next")
    const linkEl = firstChild(style, "w:link")
    const uiPriorityEl = firstChild(style, "w:uiPriority")
    const customStyle = Boolean(firstChild(style, "w:customStyle"))
    const defaultAttr = style.getAttribute("w:default")
    map.set(id, {
      id,
      type: style.getAttribute("w:type") || "paragraph",
      name: nameEl ? nameEl.getAttribute("w:val") : id,
      basedOn: basedEl ? basedEl.getAttribute("w:val") : null,
      next: nextEl ? nextEl.getAttribute("w:val") : null,
      link: linkEl ? linkEl.getAttribute("w:val") : null,
      default: defaultAttr === "1" || defaultAttr === "true",
      customStyle,
      builtIn: !customStyle,
      uiPriority: uiPriorityEl ? Number(uiPriorityEl.getAttribute("w:val")) : null,
      qFormat: Boolean(firstChild(style, "w:qFormat")),
      pPr: readStyleParagraphProps(firstChild(style, "w:pPr")),
      rPr: readStyleRunProps(firstChild(style, "w:rPr")),
      element: style,
    })
  }
  return map
}

/** Resolve effective style info following basedOn chain. */
export function styleChain(styles, styleId) {
  const chain = []
  let cur = styleId
  let guard = 0
  while (cur && styles.has(cur) && guard++ < 16) {
    const s = styles.get(cur)
    chain.push(s)
    cur = s.basedOn
  }
  return chain
}
