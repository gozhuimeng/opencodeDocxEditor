import { ORDER } from "../constants.js"
import { DocxError } from "../errors.js"
import { DocxPackage } from "./package.js"
import { childElements, el, firstChild } from "./xml.js"
import { parseXmlFragment } from "./ooxml/builder.js"

export const BLOCK_TAGS = new Set(["w:p", "w:tbl", "w:sdt"])

export function createDefaultSectPr(doc) {
  const frag = parseXmlFragment(
    doc,
    `<w:sectPr>` +
      `<w:pgSz w:w="11906" w:h="16838"/>` +
      `<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>` +
      `<w:cols w:space="425"/>` +
      `<w:docGrid w:type="lines" w:linePitch="312"/>` +
      `</w:sectPr>`,
  )
  return frag.firstChild
}

export class DocumentModel {
  /**
   * @param {DocxPackage} pkg
   * @param {string | null} filePath
   */
  constructor(pkg, filePath = null) {
    this.pkg = pkg
    this.filePath = filePath
  }

  static async load(filePath) {
    const pkg = await DocxPackage.load(filePath)
    return new DocumentModel(pkg, filePath)
  }

  static async fromPackage(pkg, filePath = null) {
    return new DocumentModel(pkg, filePath)
  }

  get doc() {
    return this.pkg.xml("word/document.xml")
  }

  get body() {
    return firstChild(this.doc.documentElement, "w:body")
  }

  /** Body-level blocks in document order (paragraphs, tables, sdt). */
  blocks() {
    return childElements(this.body).filter((c) => BLOCK_TAGS.has(c.tagName))
  }

  blockCount() {
    return this.blocks().length
  }

  bodySectPr() {
    return firstChild(this.body, "w:sectPr")
  }

  ensureBodySectPr() {
    let sectPr = this.bodySectPr()
    if (!sectPr) {
      sectPr = createDefaultSectPr(this.doc)
      this.body.appendChild(sectPr)
    }
    return sectPr
  }

  /**
   * Resolve a 1-based block index or "end"/undefined.
   * @returns {Element | null} reference element to insert before (null = append before sectPr)
   */
  resolveInsertRef(index) {
    if (index === undefined || index === null || index === "end" || index === -1) return null
    return this.blockAt(index)
  }

  blockAt(index) {
    if (typeof index === "string" && /^\d+$/.test(index)) index = Number(index)
    if (!Number.isInteger(index)) throw new DocxError(`Block index must be a positive integer (got ${JSON.stringify(index)}).`, { code: "EINDEX" })
    const blocks = this.blocks()
    if (index < 1 || index > blocks.length) {
      throw new DocxError(`Block index ${index} is out of range (document has ${blocks.length} blocks, 1-based).`, {
        code: "EINDEX",
        hint: blocks.length ? `Use docx_read to list block numbers 1..${blocks.length}.` : "The document body is empty; omit index to append.",
      })
    }
    return blocks[index - 1]
  }

  /**
   * Insert block elements before block `index` (1-based), or append at the end.
   * @param {Element[]} elements
   * @param {number | "end" | null | undefined} [index]
   * @returns {number} 1-based index of the first inserted block
   */
  insertElements(elements, index) {
    const blocks = this.blocks()
    const atEnd = index === undefined || index === null || index === "end" || index === -1
    let ref
    let position
    if (atEnd) {
      ref = this.bodySectPr()
      position = blocks.length
    } else {
      const target = this.blockAt(index)
      ref = target
      position = blocks.indexOf(target)
    }
    for (const node of elements) {
      if (ref) this.body.insertBefore(node, ref)
      else this.body.appendChild(node)
    }
    return position + 1
  }

  /** Remove `count` blocks starting at 1-based `index`. Returns removed count. */
  removeBlocks(index, count = 1) {
    const blocks = this.blocks()
    if (!Number.isInteger(index) || index < 1 || index > blocks.length) {
      throw new DocxError(`Block index ${index} is out of range (document has ${blocks.length} blocks).`, { code: "EINDEX" })
    }
    const n = Math.max(1, Math.floor(Number(count) || 1))
    const targets = blocks.slice(index - 1, index - 1 + n)
    for (const t of targets) this.body.removeChild(t)
    return targets.length
  }

  /**
   * Sections in document order. Each entry has the sectPr, the paragraph that
   * ends the section (null for the final body-level section) and block ranges.
   */
  sections() {
    const result = []
    const blocks = this.blocks()
    let start = 1
    blocks.forEach((block, i) => {
      if (block.tagName === "w:p") {
        const pPr = firstChild(block, "w:pPr")
        const sectPr = pPr ? firstChild(pPr, "w:sectPr") : null
        if (sectPr) {
          result.push({ index: result.length + 1, sectPr, paragraph: block, startBlock: start, endBlock: i + 1, isFinal: false })
          start = i + 2
        }
      }
    })
    const finalSectPr = this.bodySectPr()
    if (finalSectPr || result.length === 0) {
      const sp = finalSectPr ?? this.ensureBodySectPr()
      result.push({ index: result.length + 1, sectPr: sp, paragraph: null, startBlock: start, endBlock: blocks.length, isFinal: true })
    }
    return result
  }

  /** Resolve section selector ("all" | 1-based index | undefined → last section). */
  resolveSections(selector, { defaultAll = true } = {}) {
    const sections = this.sections()
    if (selector === undefined || selector === null || selector === "all") {
      return defaultAll ? sections : [sections[sections.length - 1]]
    }
    if (selector === "last") return [sections[sections.length - 1]]
    const idx = Number(selector)
    if (!Number.isInteger(idx) || idx < 1 || idx > sections.length) {
      throw new DocxError(`Section ${JSON.stringify(selector)} is out of range (document has ${sections.length} section(s)).`, {
        code: "EINDEX",
      })
    }
    return [sections[idx - 1]]
  }

  nextBookmarkId() {
    let max = 0
    for (const node of Array.from(this.doc.documentElement.getElementsByTagName("w:bookmarkStart"))) {
      max = Math.max(max, Number(node.getAttribute("w:id") ?? 0))
    }
    return max + 1
  }

  nextRevisionId() {
    let max = 0
    for (const tag of ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange", "w:tblPrChange", "w:tcPrChange", "w:trPrChange", "w:sectPrChange"]) {
      for (const node of Array.from(this.doc.documentElement.getElementsByTagName(tag))) {
        max = Math.max(max, Number(node.getAttribute("w:id") ?? 0))
      }
    }
    return max + 1
  }

  nextDocPrId() {
    let max = 0
    for (const node of Array.from(this.doc.documentElement.getElementsByTagName("wp:docPr"))) {
      max = Math.max(max, Number(node.getAttribute("id") ?? 0))
    }
    return max + 1
  }
}

export { el, ORDER }
