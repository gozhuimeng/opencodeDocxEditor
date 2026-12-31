import { childElements, firstChild, attr } from "../xml.js"

const SYMBOLS = {
  times: "×", div: "÷", pm: "±", mp: "∓", cdot: "·", ast: "∗", star: "⋆", circ: "∘", bullet: "•",
  leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠", approx: "≈", equiv: "≡", sim: "∼", simeq: "≃",
  cong: "≅", propto: "∝", ll: "≪", gg: "≫", prec: "≺", succ: "≻", subset: "⊂", supset: "⊃", subseteq: "⊆",
  supseteq: "⊇", in: "∈", notin: "∉", ni: "∋", cup: "∪", cap: "∩", setminus: "∖", emptyset: "∅", varnothing: "∅",
  forall: "∀", exists: "∃", nexists: "∄", neg: "¬", lnot: "¬", land: "∧", wedge: "∧", lor: "∨", vee: "∨",
  infty: "∞", partial: "∂", nabla: "∇", to: "→", rightarrow: "→", leftarrow: "←", leftrightarrow: "↔",
  Rightarrow: "⇒", Leftarrow: "⇐", Leftrightarrow: "⇔", mapsto: "↦", implies: "⇒", iff: "⇔", uparrow: "↑",
  downarrow: "↓", ldots: "…", dots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱", prime: "′", angle: "∠",
  degree: "°", perp: "⊥", parallel: "∥", bot: "⊥", top: "⊤", therefore: "∴", because: "∵", hbar: "ℏ",
  ell: "ℓ", Re: "ℜ", Im: "ℑ", aleph: "ℵ", wp: "℘", langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋",
  lceil: "⌈", rceil: "⌉", vert: "|", lVert: "‖", rVert: "‖", triangle: "△", square: "□", diamond: "⋄",
  checkmark: "✓", dagger: "†", ddagger: "‡", S: "§", P: "¶", copyright: "©", pounds: "£", euro: "€",
  quad: "\u2003", qquad: "\u2003\u2003", thinspace: "\u2009", enspace: "\u2002",
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ϵ", varepsilon: "ε", zeta: "ζ", eta: "η",
  theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", omicron: "ο",
  pi: "π", varpi: "ϖ", rho: "ρ", varrho: "ϱ", sigma: "σ", varsigma: "ς", tau: "τ", upsilon: "υ", phi: "ϕ",
  varphi: "φ", chi: "χ", psi: "ψ", omega: "ω",
  Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Upsilon: "Υ", Phi: "Φ",
  Psi: "Ψ", Omega: "Ω",
}

const NARY = {
  sum: "∑", prod: "∏", coprod: "∐", int: "∫", iint: "∬", iiint: "∭", oint: "∮", bigcup: "⋃", bigcap: "⋂",
  bigoplus: "⨁", bigotimes: "⨂", bigvee: "⋁", bigwedge: "⋀",
}

const FUNCTIONS = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "log",
  "ln", "lg", "exp", "lim", "max", "min", "sup", "inf", "det", "dim", "ker", "deg", "gcd", "arg", "Pr", "mod",
])

const BLACKBOARD = { R: "ℝ", N: "ℕ", Z: "ℤ", Q: "ℚ", C: "ℂ", P: "ℙ", H: "ℍ", E: "𝔼" }

function esc(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
}

function mr(text, style = "") {
  if (!text) return ""
  const rPr =
    style === "p"
      ? '<m:rPr><m:sty m:val="p"/></m:rPr>'
      : style === "b"
        ? '<m:rPr><m:sty m:val="b"/></m:rPr>'
        : style === "bi"
          ? '<m:rPr><m:sty m:val="bi"/></m:rPr>'
          : ""
  return `<m:r>${rPr}<m:t xml:space="preserve">${esc(text)}</m:t></m:r>`
}

class LatexParser {
  constructor(src) {
    this.src = String(src ?? "")
    this.pos = 0
  }

  peek() {
    return this.src[this.pos]
  }

  skipSpaces() {
    while (this.pos < this.src.length && /\s/.test(this.src[this.pos])) this.pos += 1
  }

  readCommand() {
    // assumes current char is backslash
    this.pos += 1
    if (this.pos >= this.src.length) return ""
    const ch = this.src[this.pos]
    if (/[a-zA-Z]/.test(ch)) {
      let start = this.pos
      while (this.pos < this.src.length && /[a-zA-Z]/.test(this.src[this.pos])) this.pos += 1
      return { name: this.src.slice(start, this.pos), single: false }
    }
    this.pos += 1
    return { name: ch, single: true }
  }

  readGroupRaw() {
    // expects '{' at current position and returns raw text inside matching braces
    this.skipSpaces()
    if (this.peek() !== "{") {
      // single token argument
      if (this.pos < this.src.length) {
        if (this.peek() === "\\") {
          const start = this.pos
          this.readCommand()
          return this.src.slice(start, this.pos)
        }
        const ch = this.src[this.pos]
        this.pos += 1
        return ch
      }
      return ""
    }
    let depth = 0
    const start = this.pos + 1
    while (this.pos < this.src.length) {
      const c = this.src[this.pos]
      if (c === "\\") {
        this.pos += 2
        continue
      }
      if (c === "{") depth += 1
      else if (c === "}") {
        depth -= 1
        if (depth === 0) {
          const content = this.src.slice(start, this.pos)
          this.pos += 1
          return content
        }
      }
      this.pos += 1
    }
    return this.src.slice(start)
  }

  /** Parse arguments as OMML content (in math mode). */
  readGroupMath() {
    const raw = this.readGroupRaw()
    return new LatexParser(raw).parseSequence(() => false)
  }

  parseSequence(stopFn) {
    const out = []
    let guard = 0
    this.skipSpaces()
    while (this.pos < this.src.length) {
      if (guard++ > 20000) break
      if (stopFn(this)) break
      const c = this.peek()
      if (c === "}") break
      if (c === "&") break
      if (c === "\\" && this.src.startsWith("\\\\", this.pos)) break
      if (c === "\\" && /^\\right(?![a-zA-Z])/.test(this.src.slice(this.pos))) break
      const startPos = this.pos
      const atom = this.parseAtom()
      if (this.pos === startPos) {
        this.pos += 1
        continue
      }
      if (!atom) continue
      const scripts = this.parseScripts()
      if (atom.kind === "nary") {
        let body = ""
        this.skipSpaces()
        if (this.pos < this.src.length && !stopFn(this)) {
          const nextC = this.peek()
          if (nextC !== "}" && nextC !== "&" && !(nextC === "\\" && /^\\right|^\\\\/.test(this.src.slice(this.pos, this.pos + 6)))) {
            const bodyAtom = this.parseAtom()
            const bodyScripts = this.parseScripts()
            body = bodyAtom && bodyAtom.kind !== "nary" ? applyScripts(bodyAtom.xml, bodyScripts) : (bodyAtom?.xml ?? "")
          }
        }
        out.push(renderNary(atom.chr, scripts, body, atom.limits))
      } else {
        out.push(applyScripts(atom.xml, scripts))
      }
      this.skipSpaces()
    }
    return out.join("")
  }

  parseScripts() {
    const scripts = { sub: null, sup: null }
    let guard = 0
    while (guard++ < 8) {
      this.skipSpaces()
      const c = this.peek()
      if (c === "^") {
        this.pos += 1
        scripts.sup = this.readGroupMath()
      } else if (c === "_") {
        this.pos += 1
        scripts.sub = this.readGroupMath()
      } else if (c === "'") {
        // prime -> superscript prime
        this.pos += 1
        scripts.sup = (scripts.sup ?? "") + mr("′", "p")
      } else {
        break
      }
    }
    return scripts
  }

  parseAtom() {
    this.skipSpaces()
    const c = this.peek()
    if (c === undefined) return null
    if (c === "{") {
      const xml = this.readGroupMath()
      return { kind: "group", xml }
    }
    if (c === "\\") {
      return this.parseCommand()
    }
    if (/[0-9]/.test(c)) {
      let start = this.pos
      while (this.pos < this.src.length && /[0-9.]/.test(this.src[this.pos])) this.pos += 1
      return { kind: "run", xml: mr(this.src.slice(start, this.pos)) }
    }
    if (/[a-zA-Z]/.test(c)) {
      this.pos += 1
      return { kind: "run", xml: mr(c) }
    }
    this.pos += 1
    if (c === "-") return { kind: "run", xml: mr("−") }
    if (c === "*") return { kind: "run", xml: mr("∗") }
    if (c === "~") return { kind: "run", xml: mr("\u00a0") }
    if (c === "'") return { kind: "run", xml: mr("′", "p") }
    if (c === "&" || c === "#" || c === "$" || c === "%") return { kind: "run", xml: mr(c, "p") }
    return { kind: "run", xml: mr(c) }
  }

  parseCommand() {
    const cmd = this.readCommand()
    if (typeof cmd === "string") return { kind: "run", xml: mr(cmd, "p") }
    const { name, single } = cmd

    if (name === "frac" || name === "dfrac" || name === "tfrac") {
      const num = this.readGroupMath()
      const den = this.readGroupMath()
      return { kind: "run", xml: `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>` }
    }
    if (name === "binom") {
      const n = this.readGroupMath()
      const k = this.readGroupMath()
      return {
        kind: "run",
        xml: `<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${n}</m:num><m:den>${k}</m:den></m:f></m:e></m:d>`,
      }
    }
    if (name === "sqrt") {
      this.skipSpaces()
      let deg = ""
      if (this.peek() === "[") {
        this.pos += 1
        const start = this.pos
        while (this.pos < this.src.length && this.src[this.pos] !== "]") this.pos += 1
        deg = new LatexParser(this.src.slice(start, this.pos)).parseSequence(() => false)
        if (this.peek() === "]") this.pos += 1
      }
      const e = this.readGroupMath()
      if (deg) {
        return { kind: "run", xml: `<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg>${deg}</m:deg><m:e>${e}</m:e></m:rad>` }
      }
      return { kind: "run", xml: `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${e}</m:e></m:rad>` }
    }
    if (name === "text" || name === "textrm" || name === "mbox" || name === "operatorname") {
      const raw = this.readGroupRaw()
      return { kind: "run", xml: mr(raw, "p") }
    }
    if (name === "mathrm" || name === "mathit" || name === "mathbf" || name === "mathcal" || name === "mathbb" || name === "mathsf" || name === "mathtt") {
      const raw = this.readGroupRaw()
      if (name === "mathbb") {
        const converted = raw.replace(/[A-Z]/g, (ch) => BLACKBOARD[ch] ?? ch)
        return { kind: "run", xml: mr(converted, "p") }
      }
      const inner = new LatexParser(raw).parseSequence(() => false)
      if (name === "mathbf") return { kind: "run", xml: `<m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t xml:space="preserve">${esc(raw)}</m:t></m:r>` }
      if (name === "mathit") return { kind: "run", xml: inner }
      if (name === "mathcal" || name === "mathsf" || name === "mathtt") return { kind: "run", xml: mr(raw, "p") }
      return { kind: "run", xml: mr(raw, "p") }
    }
    if (name === "left") {
      const beg = this.readDelimiter()
      const inner = this.parseSequence((p) => /^\\right(?![a-zA-Z])/.test(p.src.slice(p.pos)))
      let end = ""
      if (/^\\right(?![a-zA-Z])/.test(this.src.slice(this.pos))) {
        this.readCommand()
        end = this.readDelimiter()
      }
      const b = beg === "." ? "" : beg
      const e = end === "." ? "" : end
      const pr = []
      if (b !== "(") pr.push(`<m:begChr m:val="${esc(b)}"/>`)
      if (e !== ")") pr.push(`<m:endChr m:val="${esc(e)}"/>`)
      return {
        kind: "run",
        xml: `<m:d>${pr.length ? `<m:dPr>${pr.join("")}</m:dPr>` : ""}<m:e>${inner}</m:e></m:d>`,
      }
    }
    if (name === "begin") {
      const env = this.readGroupRaw()
      const endMarker = `\\end{${env}}`
      const endIdx = this.src.indexOf(endMarker, this.pos)
      const body = endIdx === -1 ? this.src.slice(this.pos) : this.src.slice(this.pos, endIdx)
      this.pos = endIdx === -1 ? this.src.length : endIdx + endMarker.length
      const rows = body.split(/\\\\/)
        .map((r) => r.trim())
        .filter((r, i, arr) => r.length > 0 || i < arr.length - 1)
      const matrixRows = rows.map((row) => row.split("&").map((cell) => new LatexParser(cell.trim()).parseSequence(() => false)))
      const cols = Math.max(1, ...matrixRows.map((r) => r.length))
      const align = env === "aligned" || env === "align" || env === "align*" ? "left" : "center"
      const mrows = matrixRows
        .map((row) => `<m:mr>${row.map((cell) => `<m:e>${cell}</m:e>`).join("")}</m:mr>`)
        .join("")
      const matrix =
        `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="${align}"/></m:mcPr></m:mc></m:mcs></m:mPr>${mrows}</m:m>`
      const delims = {
        pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"], Vmatrix: ["‖", "‖"],
        cases: ["{", ""],
      }[env]
      if (delims) {
        return {
          kind: "run",
          xml: `<m:d><m:dPr>${delims[0] !== "(" ? `<m:begChr m:val="${esc(delims[0])}"/>` : ""}${delims[1] !== ")" ? `<m:endChr m:val="${esc(delims[1])}"/>` : ""}</m:dPr><m:e>${matrix}</m:e></m:d>`,
        }
      }
      return { kind: "run", xml: matrix }
    }
    if (name === "right") {
      // stray \right
      this.readDelimiter()
      return null
    }
    if (NARY[name]) {
      return { kind: "nary", chr: NARY[name], limits: name !== "int" && !name.startsWith("i") && name !== "oint" }
    }
    if (FUNCTIONS.has(name)) {
      return { kind: "run", xml: mr(name, "p") }
    }
    if (name === "\\" || name === "quad" || name === "qquad" || name === "," || name === ":" || name === ";" || name === "!" || name === " ") {
      const spaces = { "\\": "", quad: "\u2003", qquad: "\u2003\u2003", ",": "\u2009", ":": "\u205f", ";": "\u2004", "!": "", " ": " " }
      return { kind: "run", xml: mr(spaces[name] ?? " ", "p") }
    }
    if (name === "{" || name === "}" || name === "%" || name === "$" || name === "#" || name === "&" || name === "_") {
      return { kind: "run", xml: mr(name, "p") }
    }
    if (name === "|") return { kind: "run", xml: mr("‖", "p") }
    if (single && SYMBOLS[name]) return { kind: "run", xml: mr(SYMBOLS[name], "p") }
    if (SYMBOLS[name]) {
      // Greek letters and operators render upright in Word's math font as symbols.
      const isGreekLower = /^[a-z]+$/.test(name) && name.length > 1 && !FUNCTIONS.has(name)
      return { kind: "run", xml: mr(SYMBOLS[name], isGreekLower ? "" : "p") }
    }
    // Unknown command: render its name upright.
    return { kind: "run", xml: mr(name, "p") }
  }

  readDelimiter() {
    this.skipSpaces()
    const c = this.peek()
    if (c === undefined) return ""
    if (c === "\\") {
      const cmd = this.readCommand()
      const map = { "{": "{", "}": "}", "|": "‖", langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉", vert: "|", lVert: "‖", rVert: "‖" }
      return map[cmd.name] ?? cmd.name
    }
    this.pos += 1
    return c
  }
}

function applyScripts(baseXml, scripts) {
  const { sub, sup } = scripts
  if (sub && sup) return `<m:sSubSup><m:e>${baseXml}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`
  if (sup) return `<m:sSup><m:e>${baseXml}</m:e><m:sup>${sup}</m:sup></m:sSup>`
  if (sub) return `<m:sSub><m:e>${baseXml}</m:e><m:sub>${sub}</m:sub></m:sSub>`
  return baseXml
}

function renderNary(chr, scripts, body, limits) {
  const loc = limits ? "undOvr" : "subSup"
  return (
    `<m:nary><m:naryPr><m:chr m:val="${chr}"/><m:limLoc m:val="${loc}"/><m:subHide m:val="${scripts.sub ? "0" : "1"}"/>` +
    `<m:supHide m:val="${scripts.sup ? "0" : "1"}"/></m:naryPr>` +
    `<m:sub>${scripts.sub ?? ""}</m:sub><m:sup>${scripts.sup ?? ""}</m:sup><m:e>${body || ""}</m:e></m:nary>`
  )
}

/**
 * Convert a LaTeX subset to OMML XML.
 * @param {string} latex
 * @param {boolean} [display]
 * @returns {string} `<m:oMath>…</m:oMath>` or `<m:oMathPara>…</m:oMathPara>`
 */
export function latexToOmmlXml(latex, display = false) {
  const parser = new LatexParser(latex)
  let inner
  try {
    inner = parser.parseSequence(() => false)
  } catch {
    inner = mr(String(latex), "p")
  }
  if (!inner) inner = mr("", "p")
  if (display) {
    return `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${inner}</m:oMath></m:oMathPara>`
  }
  return `<m:oMath>${inner}</m:oMath>`
}

/** Best-effort plain-text rendering of OMML for text extraction / HTML preview. */
export function ommlToText(node) {
  if (!node) return ""
  if (node.nodeType === 3) return node.nodeValue ?? ""
  if (node.nodeType !== 1) {
    let out = ""
    for (let c = node.firstChild; c; c = c.nextSibling) out += ommlToText(c)
    return out
  }
  const tag = node.tagName
  if (tag === "m:t") return node.textContent ?? ""
  const kids = childElements(node)
  const child = (name) => kids.find((k) => k.tagName === name)
  const textOf = (name) => (child(name) ? childElements(child(name)).map(ommlToText).join("") : "")
  switch (tag) {
    case "m:f":
      return `(${textOf("m:num")})/(${textOf("m:den")})`
    case "m:sSup":
      return `${textOf("m:e")}^${textOf("m:sup")}`
    case "m:sSub":
      return `${textOf("m:e")}_${textOf("m:sub")}`
    case "m:sSubSup":
      return `${textOf("m:e")}_${textOf("m:sub")}^${textOf("m:sup")}`
    case "m:rad": {
      const deg = textOf("m:deg")
      return `${deg ? `${deg}√` : "√"}(${textOf("m:e")})`
    }
    case "m:nary": {
      const chr = attr(child("m:naryPr") ? firstChild(child("m:naryPr"), "m:chr") : null, "m:val") ?? "∑"
      return `${chr}_${textOf("m:sub")}^${textOf("m:sup")} ${textOf("m:e")}`
    }
    case "m:d": {
      const pr = child("m:dPr")
      const beg = attr(pr ? firstChild(pr, "m:begChr") : null, "m:val") ?? "("
      const end = attr(pr ? firstChild(pr, "m:endChr") : null, "m:val") ?? ")"
      return `${beg}${kids.filter((k) => k.tagName === "m:e").map(ommlToText).join(", ")}${end}`
    }
    case "m:m":
      return kids
        .filter((k) => k.tagName === "m:mr")
        .map((mr) => childElements(mr).map(ommlToText).join(" , "))
        .join(" ; ")
    default: {
      let out = ""
      for (const k of kids) out += ommlToText(k)
      return out
    }
  }
}
