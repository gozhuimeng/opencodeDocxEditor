/**
 * Lightweight Markdown parser tailored for Word generation.
 * Supports: ATX headings, paragraphs, emphasis/strong/strike/code, links, images
 * (with optional {width=.. height=..}), autolinks, fenced code, blockquotes,
 * nested ordered/unordered lists, GFM tables, horizontal rules, inline/block
 * math ($..$, $$..$$), page breaks (\pagebreak), TOC markers ([TOC]) and
 * page-number fields ({{page}}, {{pages}}).
 */

const CJK_RE = /[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]/
const ESCAPABLE = new Set(Array.from("\\`*_{}[]()#+-.!~>|$<"))
const PAGE_BREAK_MARKERS = new Set(["\\pagebreak", "\\newpage", "<!-- pagebreak -->", "<!--pagebreak-->", "<<<pagebreak>>>"])
const TOC_MARKERS = new Set(["[toc]", "[[toc]]", "{{toc}}", "[目录]", "[[目录]]"])

function isCjk(ch) {
  return !!ch && CJK_RE.test(ch)
}

function joinLines(lines) {
  let out = ""
  let prevHard = false
  lines.forEach((raw, index) => {
    let line = raw
    let hard = false
    if (/ {2,}$/.test(line)) {
      hard = true
      line = line.replace(/ {2,}$/, "")
    } else if (/\\$/.test(line) && !/\\\\$/.test(line)) {
      hard = true
      line = line.slice(0, -1)
    }
    if (index === 0) {
      out = line
    } else if (prevHard) {
      out += "\u0000" + line
    } else {
      const a = out.slice(-1)
      const b = line.charAt(0)
      out += isCjk(a) && isCjk(b) ? line : ` ${line}`
    }
    prevHard = hard
  })
  return out
}

function pushText(nodes, text, marks) {
  if (!text) return
  const last = nodes[nodes.length - 1]
  if (last && last.type === "text" && sameMarks(last.marks, marks)) last.text += text
  else nodes.push({ type: "text", text, marks: { ...marks } })
}

function sameMarks(a, b) {
  const keys = new Set([...Object.keys(a || {}), ...Object.keys(b || {})])
  for (const key of keys) if (Boolean(a?.[key]) !== Boolean(b?.[key])) return false
  return true
}

function decodeEntities(text) {
  return text
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&copy;/g, "©")
    .replace(/&reg;/g, "®")
    .replace(/&trade;/g, "™")
    .replace(/&hellip;/g, "…")
    .replace(/&mdash;/g, "—")
    .replace(/&ndash;/g, "–")
    .replace(/&#(\d+);/g, (_, code) => String.fromCodePoint(Number(code)))
    .replace(/&amp;/g, "&")
}

function findClosing(text, marker, from) {
  let idx = from
  while ((idx = text.indexOf(marker, idx)) !== -1) {
    if (text[idx - 1] === "\\") {
      idx += marker.length
      continue
    }
    return idx
  }
  return -1
}

function parseAttrs(source, start) {
  if (source[start] !== "{") return { attrs: null, next: start }
  const end = source.indexOf("}", start)
  if (end === -1) return { attrs: null, next: start }
  const body = source.slice(start + 1, end).trim()
  if (!/^[a-zA-Z-]+=/.test(body)) return { attrs: null, next: start }
  const attrs = {}
  const re = /([a-zA-Z-]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s}]+))/g
  let m
  while ((m = re.exec(body))) attrs[m[1].toLowerCase()] = m[2] ?? m[3] ?? m[4] ?? ""
  return { attrs, next: end + 1 }
}

/**
 * Parse inline markdown into tokens.
 * @param {string} text
 * @param {object} [marks]
 * @param {number} [depth]
 */
export function parseInline(text, marks = {}, depth = 0) {
  const nodes = []
  let i = 0
  const src = String(text ?? "")
  while (i < src.length) {
    const ch = src[i]

    // Hard/soft break produced by joinLines()
    if (ch === "\u0000" || ch === "\n") {
      nodes.push({ type: "break" })
      i += 1
      continue
    }

    // Backslash escape
    if (ch === "\\" && i + 1 < src.length) {
      const next = src[i + 1]
      if (next === "\\") {
        pushText(nodes, "\\", marks)
        i += 2
        continue
      }
      if (ESCAPABLE.has(next)) {
        pushText(nodes, next, marks)
        i += 2
        continue
      }
    }

    // Inline code
    if (ch === "`") {
      let run = 1
      while (src[i + run] === "`") run += 1
      const fence = "`".repeat(run)
      const end = src.indexOf(fence, i + run)
      if (end !== -1) {
        let code = src.slice(i + run, end).replace(/\n/g, " ")
        if (code.length > 2 && code.startsWith(" ") && code.endsWith(" ") && code.trim().length > 0) code = code.slice(1, -1)
        pushText(nodes, code, { ...marks, code: true })
        i = end + run
        continue
      }
    }

    // Image ![alt](src){attrs}
    if (ch === "!" && src[i + 1] === "[") {
      const closeBracket = findClosing(src, "]", i + 2)
      if (closeBracket !== -1 && src[closeBracket + 1] === "(") {
        const closeParen = findClosing(src, ")", closeBracket + 2)
        if (closeParen !== -1) {
          const alt = src.slice(i + 2, closeBracket)
          let dest = src.slice(closeBracket + 2, closeParen).trim()
          const titled = /^(\S+)\s+["'(].*["')]$/.exec(dest)
          if (titled) dest = titled[1]
          if (dest.startsWith("<") && dest.endsWith(">")) dest = dest.slice(1, -1)
          const { attrs, next } = parseAttrs(src, closeParen + 1)
          const token = { type: "image", src: dest, alt, width: attrs?.width, height: attrs?.height }
          nodes.push(token)
          i = next
          continue
        }
      }
    }

    // Link [label](dest) or autolink
    if (ch === "[") {
      const closeBracket = findClosing(src, "]", i + 1)
      if (closeBracket !== -1 && src[closeBracket + 1] === "(") {
        const closeParen = findClosing(src, ")", closeBracket + 2)
        if (closeParen !== -1) {
          const label = src.slice(i + 1, closeBracket)
          let dest = src.slice(closeBracket + 2, closeParen).trim()
          const titled = /^(\S+)\s+["'(].*["')]$/.exec(dest)
          if (titled) dest = titled[1]
          if (dest.startsWith("<") && dest.endsWith(">")) dest = dest.slice(1, -1)
          const children = depth < 8 ? parseInline(label, marks, depth + 1) : [{ type: "text", text: label, marks: { ...marks } }]
          if (dest.startsWith("#") && dest.length > 1) {
            nodes.push({ type: "link", anchor: decodeURIComponent(dest.slice(1)), children })
          } else {
            nodes.push({ type: "link", href: dest, children })
          }
          i = closeParen + 1
          continue
        }
      }
    }

    if (ch === "<") {
      const m = /^<((?:https?:\/\/|mailto:)[^>\s]+|[^>\s<>@]+@[^>\s<>@]+\.[^>\s<>@]+)>/.exec(src.slice(i))
      if (m) {
        const dest = m[1].includes("@") && !m[1].startsWith("mailto:") ? `mailto:${m[1]}` : m[1]
        nodes.push({ type: "link", href: dest, children: [{ type: "text", text: m[1].replace(/^mailto:/, ""), marks: { ...marks } }] })
        i += m[0].length
        continue
      }
      if (/^<br\s*\/?>/i.test(src.slice(i))) {
        nodes.push({ type: "break" })
        i += /^<br\s*\/?>/i.exec(src.slice(i))[0].length
        continue
      }
    }

    // Entities
    if (ch === "&") {
      const m = /^&(?:#\d+|#x[0-9a-fA-F]+|[a-zA-Z]+);/.exec(src.slice(i))
      if (m) {
        pushText(nodes, decodeEntities(m[0]), marks)
        i += m[0].length
        continue
      }
    }

    // Page-number style fields
    if (ch === "{" && src[i + 1] === "{") {
      const m = /^\{\{\s*(page|pages|sectionpages)\s*\}\}/i.exec(src.slice(i))
      if (m) {
        const kind = m[1].toLowerCase()
        const instr = kind === "page" ? "PAGE" : kind === "pages" ? "NUMPAGES" : "SECTIONPAGES"
        nodes.push({ type: "field", instr, placeholder: kind === "pages" ? "1" : "1" })
        i += m[0].length
        continue
      }
    }

    // Math: $...$ (inline)
    if (ch === "$") {
      if (src[i + 1] === "$") {
        const end = src.indexOf("$$", i + 2)
        if (end !== -1 && end > i + 3) {
          nodes.push({ type: "math", latex: src.slice(i + 2, end).trim() })
          i = end + 2
          continue
        }
      } else {
        const m = /^\$([^$\n]+?)\$/.exec(src.slice(i))
        if (m && !/^\s/.test(m[1]) && !/\s$/.test(m[1])) {
          nodes.push({ type: "math", latex: m[1].trim() })
          i += m[0].length
          continue
        }
      }
    }

    // Emphasis family: ***, **, *, __, _, ~~
    if (depth < 8 && (ch === "*" || ch === "_" || ch === "~")) {
      const tryDelim = (delim, patch) => {
        if (!src.startsWith(delim, i)) return false
        if (delim[0] === "_" && i > 0 && /[A-Za-z0-9]/.test(src[i - 1])) return false
        const after = src[i + delim.length]
        if (after === undefined || /\s/.test(after)) return false
        const end = findClosing(src, delim, i + delim.length)
        if (end === -1 || end === i + delim.length) return false
        if (delim[0] === "_" && end + delim.length < src.length && /[A-Za-z0-9]/.test(src[end + delim.length])) return false
        const inner = src.slice(i + delim.length, end)
        const innerNodes = parseInline(inner, { ...marks, ...patch }, depth + 1)
        for (const node of innerNodes) nodes.push(node)
        i = end + delim.length
        return true
      }
      if (ch === "~") {
        if (tryDelim("~~", { strike: true })) continue
      } else if (src.startsWith(ch.repeat(3), i)) {
        if (tryDelim(ch.repeat(3), { bold: true, italic: true })) continue
      }
      if (src.startsWith(ch.repeat(2), i)) {
        if (tryDelim(ch.repeat(2), { bold: true })) continue
        // "__" not bold; fall through to single emphasis attempt
      }
      if (src[i + 1] !== ch) {
        if (tryDelim(ch, { italic: true })) continue
      }
    }

    // Plain text run: consume until a special character.
    let j = i + 1
    while (j < src.length) {
      const c = src[j]
      if ("\\`*_{}[]!$<&\n\u0000~".includes(c) && c !== "~") break
      if (c === "~" && src[j + 1] === "~") break
      if (c === "{" && src[j + 1] === "{") break
      j += 1
    }
    pushText(nodes, src.slice(i, j), marks)
    i = j
  }
  return nodes
}

// -----------------------------------------------------------------------------
// Blocks
// -----------------------------------------------------------------------------

const FENCE_RE = /^(\s{0,3})(`{3,}|~{3,})(.*)$/
const HEADING_RE = /^ {0,3}(#{1,6})(?:[ \t]+(.*?))?[ \t]*#*[ \t]*$/
const HR_RE = /^ {0,3}(?:(?:\*[ \t]*){3,}|(?:-[ \t]*){3,}|(?:_[ \t]*){3,})$/
const QUOTE_RE = /^ {0,3}> ?(.*)$/
const LIST_RE = /^(\s*)([-*+]|\d{1,9}[.)])(?:[ \t]+(.*))?$/

function isTableSeparator(line) {
  if (!line.includes("-")) return false
  const cells = splitTableRow(line)
  return cells.length >= 1 && cells.every((c) => /^:?-{1,}:?$/.test(c.trim()))
}

function splitTableRow(line) {
  let s = line.trim()
  if (s.startsWith("|")) s = s.slice(1)
  if (s.endsWith("|") && !s.endsWith("\\|")) s = s.slice(0, -1)
  const cells = []
  let cur = ""
  for (let i = 0; i < s.length; i += 1) {
    const c = s[i]
    if (c === "\\" && s[i + 1] === "|") {
      cur += "|"
      i += 1
    } else if (c === "|") {
      cells.push(cur.trim())
      cur = ""
    } else {
      cur += c
    }
  }
  cells.push(cur.trim())
  return cells
}

function startsBlock(lines, i) {
  const line = lines[i]
  if (!line || !line.trim()) return true
  if (FENCE_RE.test(line)) return true
  if (HEADING_RE.test(line) && /^ {0,3}#{1,6}(?:\s|$)/.test(line)) return true
  if (HR_RE.test(line)) return true
  if (QUOTE_RE.test(line)) return true
  if (PAGE_BREAK_MARKERS.has(line.trim().toLowerCase())) return true
  if (TOC_MARKERS.has(line.trim().toLowerCase())) return true
  if (line.trim().startsWith("$$")) return true
  const list = LIST_RE.exec(line)
  if (list && (list[3] !== undefined || /^\s*[-*+]\s*$/.test(line) || /^\s*\d{1,9}[.)]\s*$/.test(line))) {
    if (list[3] !== undefined) return true
  }
  if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) return true
  return false
}

/**
 * Parse markdown into block objects.
 * @param {string} source
 * @returns {Array<object>}
 */
export function parseMarkdown(source) {
  const lines = String(source ?? "").replace(/\r\n?/g, "\n").split("\n")
  const blocks = []
  let i = 0

  while (i < lines.length) {
    const line = lines[i]

    if (!line.trim()) {
      i += 1
      continue
    }

    const trimmedLower = line.trim().toLowerCase()
    if (PAGE_BREAK_MARKERS.has(trimmedLower)) {
      blocks.push({ type: "pagebreak" })
      i += 1
      continue
    }
    if (TOC_MARKERS.has(trimmedLower)) {
      blocks.push({ type: "toc" })
      i += 1
      continue
    }

    // Fenced code block
    const fence = FENCE_RE.exec(line)
    if (fence) {
      const marker = fence[2]
      const lang = fence[3].trim().split(/\s+/)[0] || ""
      const indent = fence[1].length
      const body = []
      i += 1
      const closeRe = new RegExp(`^\\s{0,3}${marker[0] === "`" ? "`" : "~"}{${marker.length},}\\s*$`)
      while (i < lines.length && !closeRe.test(lines[i])) {
        body.push(lines[i].slice(0, indent).trim() === "" ? lines[i].slice(indent) : lines[i])
        i += 1
      }
      if (i < lines.length) i += 1
      blocks.push({ type: "code", lang, text: body.join("\n") })
      continue
    }

    // ATX heading
    if (/^ {0,3}#{1,6}(?:\s|$)/.test(line)) {
      const m = HEADING_RE.exec(line)
      if (m) {
        const content = (m[2] ?? "").replace(/[ \t]+#+[ \t]*$/, "")
        blocks.push({ type: "heading", level: m[1].length, tokens: parseInline(content) })
        i += 1
        continue
      }
    }

    // Horizontal rule
    if (HR_RE.test(line)) {
      blocks.push({ type: "hr" })
      i += 1
      continue
    }

    // Block math $$...$$ (block form)
    if (line.trim().startsWith("$$")) {
      const rest = line.trim().slice(2)
      if (rest.endsWith("$$") && rest.length >= 2) {
        blocks.push({ type: "math", latex: rest.slice(0, -2).trim() })
        i += 1
        continue
      }
      if (rest.trim().endsWith("$$")) {
        blocks.push({ type: "math", latex: rest.trim().slice(0, -2).trim() })
        i += 1
        continue
      }
      const body = [rest]
      i += 1
      let closed = false
      while (i < lines.length) {
        const cur = lines[i]
        const idx = cur.indexOf("$$")
        if (idx !== -1) {
          body.push(cur.slice(0, idx))
          i += 1
          closed = true
          break
        }
        body.push(cur)
        i += 1
      }
      const latex = body.join("\n").trim()
      if (latex) blocks.push({ type: "math", latex })
      continue
    }

    // Blockquote
    const quote = QUOTE_RE.exec(line)
    if (quote) {
      const body = []
      while (i < lines.length) {
        const m = QUOTE_RE.exec(lines[i])
        if (!m) break
        body.push(m[1])
        i += 1
      }
      const inner = parseMarkdown(body.join("\n"))
      blocks.push({ type: "quote", blocks: inner.length ? inner : [{ type: "paragraph", tokens: [] }] })
      continue
    }

    // GFM table
    if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
      const headerCells = splitTableRow(line)
      let aligns = splitTableRow(lines[i + 1]).map((c) => {
        const t = c.trim()
        const left = t.startsWith(":")
        const right = t.endsWith(":")
        if (left && right) return "center"
        if (right) return "right"
        return "left"
      })
      const colCount = Math.max(headerCells.length, aligns.length)
      aligns = Array.from({ length: colCount }, (_, idx) => aligns[idx] ?? "left")
      const rows = [
        Array.from({ length: colCount }, (_, idx) => parseInline(headerCells[idx] ?? "")),
      ]
      i += 2
      while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
        if (startsBlock(lines, i) && !lines[i].trim().startsWith("|") && !/^\s*[^|]+\|[^|]+/.test(lines[i])) break
        const cells = splitTableRow(lines[i])
        if (cells.length === 1 && !lines[i].includes("|")) break
        rows.push(Array.from({ length: colCount }, (_, idx) => parseInline(cells[idx] ?? "")))
        i += 1
      }
      blocks.push({ type: "table", header: true, aligns, rows })
      continue
    }

    // Lists
    if (LIST_RE.test(line) && !HR_RE.test(line)) {
      const result = parseList(lines, i)
      if (result) {
        blocks.push(result.block)
        i = result.next
        continue
      }
    }

    // Paragraph
    const paraLines = [line]
    i += 1
    while (i < lines.length && lines[i].trim() && !startsBlock(lines, i)) {
      paraLines.push(lines[i])
      i += 1
    }
    blocks.push({ type: "paragraph", tokens: parseInline(joinLines(paraLines)) })
  }
  return blocks
}

function parseList(lines, start) {
  const items = []
  const stack = []
  let i = start

  while (i < lines.length) {
    const line = lines[i]
    if (!line.trim()) {
      // Blank line: continue only when the next non-blank line is another list item.
      let j = i + 1
      while (j < lines.length && !lines[j].trim()) j += 1
      if (j < lines.length && LIST_RE.test(lines[j]) && !HR_RE.test(lines[j])) {
        const indentNext = /^(\s*)/.exec(lines[j])[1].replace(/\t/g, "    ").length
        const baseIndent = stack.length ? stack[0] : 0
        if (indentNext >= baseIndent) {
          i = j
          continue
        }
      }
      break
    }
    const m = LIST_RE.exec(line)
    if (!m || HR_RE.test(line)) {
      // continuation line for the previous item (lazy continuation / indented text)
      if (items.length && /^\s+/.test(line) && line.trim()) {
        items[items.length - 1].text = joinLines([items[items.length - 1].text, line.trim()])
        i += 1
        continue
      }
      break
    }
    const indent = m[1].replace(/\t/g, "    ").length
    const marker = m[2]
    const ordered = /\d/.test(marker)
    const number = ordered ? Number(marker.replace(/[.)]/, "")) : null
    if (stack.length === 0) stack.push(indent)
    else if (indent > stack[stack.length - 1]) stack.push(indent)
    else if (indent < stack[stack.length - 1]) {
      while (stack.length > 1 && indent < stack[stack.length - 1]) stack.pop()
      if (indent > stack[stack.length - 1]) stack.push(indent)
    }
    const level = stack.length - 1
    let text = m[3] ?? ""
    let task = null
    const taskMatch = /^\[([ xX])\]\s+(.*)$/.exec(text)
    if (taskMatch) {
      task = taskMatch[1].toLowerCase() === "x" ? "[x]" : "[ ]"
      text = taskMatch[2]
    }
    items.push({ level, ordered, number, text, task })
    i += 1
  }

  if (!items.length) return null
  for (const item of items) {
    const prefix = item.task === "[x]" ? "☑ " : item.task === "[ ]" ? "☐ " : ""
    item.tokens = parseInline(prefix + item.text)
  }
  return { block: { type: "list", items }, next: i }
}

/** Plain text of inline tokens (debug / utility). */
export function tokensToText(tokens) {
  let out = ""
  for (const t of tokens ?? []) {
    if (t.type === "text") out += t.text
    else if (t.type === "link") out += tokensToText(t.children)
    else if (t.type === "break") out += "\n"
    else if (t.type === "image") out += `[image:${t.alt || t.src}]`
    else if (t.type === "field") out += `{{${t.instr.toLowerCase()}}}`
    else if (t.type === "math") out += `$${t.latex}$`
  }
  return out
}
