import fs from "node:fs/promises"
import path from "node:path"
import JSZip from "jszip"
import { IMAGE_TYPES, NS, REL, CT } from "../constants.js"
import { DocxError } from "../errors.js"
import { createXmlDocument, parseXml, serializeXml, attr } from "./xml.js"

const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

export class DocxPackage {
  /**
   * @param {JSZip} zip
   * @param {string | null} filePath
   */
  constructor(zip, filePath = null) {
    this.zip = zip
    this.filePath = filePath
    /** @type {Map<string, Document>} parsed/mutated XML docs to serialize on save */
    this.xmlCache = new Map()
    /** @type {Map<string, string>} raw text of XML parts loaded from the zip */
    this.rawText = new Map()
  }

  /**
   * @param {Buffer} buffer
   * @param {string | null} [filePath]
   */
  static async fromBuffer(buffer, filePath = null) {
    if (!buffer || buffer.length < 4 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
      throw new DocxError("File is not an OOXML (.docx) package (not a ZIP archive).", {
        code: "EFORMAT",
        hint: "Legacy binary .doc files are read-only: use docx_read for text extraction, or convert the file to .docx first.",
      })
    }
    let zip
    try {
      zip = await JSZip.loadAsync(buffer)
    } catch (error) {
      throw new DocxError(`Failed to open .docx package: ${error instanceof Error ? error.message : String(error)}`, {
        code: "EFORMAT",
      })
    }
    if (!zip.file("word/document.xml")) {
      throw new DocxError("Invalid .docx package: missing word/document.xml", { code: "EFORMAT" })
    }
    const pkg = new DocxPackage(zip, filePath)
    await pkg.preloadAllXml()
    return pkg
  }

  /** @param {string} filePath */
  static async load(filePath) {
    let buffer
    try {
      buffer = await fs.readFile(filePath)
    } catch (error) {
      throw new DocxError(`Cannot read file "${filePath}": ${error instanceof Error ? error.message : String(error)}`, {
        code: "ENOENT",
      })
    }
    return DocxPackage.fromBuffer(buffer, filePath)
  }

  /**
   * Build a package from a map of part path -> string | Buffer | Uint8Array.
   * @param {Record<string, string | Buffer | Uint8Array>} parts
   */
  static fromParts(parts) {
    const zip = new JSZip()
    const pkg = new DocxPackage(zip, null)
    for (const [part, content] of Object.entries(parts)) {
      if (typeof content === "string") {
        zip.file(part, content)
        pkg.rawText.set(part, content)
      } else {
        zip.file(part, content)
      }
    }
    return pkg
  }

  async preloadAllXml() {
    for (const part of this.parts()) {
      if (part.endsWith(".xml") || part.endsWith(".rels")) {
        const file = this.zip.file(part)
        if (file) this.rawText.set(part, await file.async("string"))
      }
    }
  }

  /** All file parts (no directory entries). */
  parts() {
    return Object.values(this.zip.files)
      .filter((entry) => !entry.dir)
      .map((entry) => entry.name)
  }

  has(part) {
    return this.zip.file(part) != null
  }

  /**
   * @param {string} part
   * @returns {Promise<Buffer>}
   */
  async readBuffer(part) {
    const file = this.zip.file(part)
    if (!file) throw new DocxError(`Missing part "${part}" in package.`, { code: "EPART" })
    return file.async("nodebuffer")
  }

  async readText(part) {
    const file = this.zip.file(part)
    if (!file) throw new DocxError(`Missing part "${part}" in package.`, { code: "EPART" })
    return file.async("string")
  }

  writeBuffer(part, data) {
    this.xmlCache.delete(part)
    this.rawText.delete(part)
    this.zip.file(part, data)
  }

  writeText(part, text) {
    this.xmlCache.delete(part)
    this.rawText.set(part, text)
    this.zip.file(part, text)
  }

  /**
   * Parse (and cache) an XML part. Mutations to the returned document are
   * serialized when the package is saved.
   * @param {string} part
   * @param {string} [label]
   * @returns {Document}
   */
  xml(part, label = part) {
    const cached = this.xmlCache.get(part)
    if (cached) return cached
    const text = this.rawText.get(part)
    if (text === undefined) {
      throw new DocxError(`Missing XML part "${part}" in package.`, { code: "EPART" })
    }
    const doc = parseXml(text, label)
    this.xmlCache.set(part, doc)
    return doc
  }

  /** Register an already-parsed XML document for a part. */
  setXml(part, doc) {
    this.xmlCache.set(part, doc)
    this.rawText.delete(part)
    if (!this.zip.file(part)) this.zip.file(part, "")
  }

  /**
   * Ensure an XML part exists and return its parsed document.
   * @param {string} part
   * @param {string} rootQName
   * @param {Record<string, string>} xmlns
   * @param {Record<string, string | number>} [attrs]
   */
  ensureXml(part, rootQName, xmlns, attrs = {}) {
    if (this.has(part) && this.xmlCache.has(part)) return this.xmlCache.get(part)
    if (this.has(part) && this.rawText.has(part)) return this.xml(part)
    const doc = createXmlDocument(rootQName, attrs, xmlns)
    this.setXml(part, doc)
    return doc
  }

  remove(part) {
    this.xmlCache.delete(part)
    this.rawText.delete(part)
    this.zip.remove(part)
  }

  /** Forget a cached part so the next xml() call reparses the raw text. */
  dropCache(part) {
    this.xmlCache.delete(part)
  }

  // ---------------------------------------------------------------------------
  // Relationships
  // ---------------------------------------------------------------------------

  relsPathFor(part) {
    if (!part) return "_rels/.rels"
    const dir = path.posix.dirname(part)
    const base = path.posix.basename(part)
    return (dir === "." ? "" : `${dir}/`) + `_rels/${base}.rels`
  }

  async getRels(part) {
    const relsPath = this.relsPathFor(part)
    if (!this.has(relsPath)) return []
    const doc = this.xml(relsPath, relsPath)
    return Array.from(doc.getElementsByTagName("Relationship")).map((node) => ({
      id: attr(node, "Id"),
      type: attr(node, "Type"),
      target: attr(node, "Target"),
      targetMode: attr(node, "TargetMode") || "Internal",
      element: node,
    }))
  }

  getRelsDoc(part, create = false) {
    const relsPath = this.relsPathFor(part)
    if (this.has(relsPath)) return this.xml(relsPath, relsPath)
    if (!create) return null
    const doc = createXmlDocument("Relationships", {}, { xmlns: RELS_NS })
    this.setXml(relsPath, doc)
    return doc
  }

  /**
   * Add a relationship to an owning part. Content types for .rels are ensured by callers.
   * @param {string} part Owning part ("word/document.xml", or "" for package rels)
   * @param {{ type: string, target: string, targetMode?: "External" | "Internal" }} rel
   * @returns {string} relationship id
   */
  addRelSync(part, rel) {
    const doc = this.getRelsDoc(part, true)
    const used = new Set(Array.from(doc.getElementsByTagName("Relationship")).map((n) => n.getAttribute("Id")))
    let n = 1
    while (used.has(`rId${n}`)) n += 1
    const id = `rId${n}`
    const node = doc.createElement("Relationship")
    node.setAttribute("Id", id)
    node.setAttribute("Type", rel.type)
    node.setAttribute("Target", rel.target)
    if (rel.targetMode === "External") node.setAttribute("TargetMode", "External")
    doc.documentElement.appendChild(node)
    return id
  }

  findRelSync(part, predicate) {
    const relsPath = this.relsPathFor(part)
    if (!this.has(relsPath)) return null
    const doc = this.xml(relsPath, relsPath)
    for (const node of Array.from(doc.getElementsByTagName("Relationship"))) {
      const rel = {
        id: attr(node, "Id"),
        type: attr(node, "Type"),
        target: attr(node, "Target"),
        targetMode: attr(node, "TargetMode") || "Internal",
        element: node,
      }
      if (predicate(rel)) return rel
    }
    return null
  }

  ensureRelSync(part, { type, target, targetMode }) {
    const existing = this.findRelSync(
      part,
      (r) => r.type === type && r.target === target && r.targetMode === (targetMode || "Internal"),
    )
    if (existing) return existing.id
    return this.addRelSync(part, { type, target, targetMode })
  }

  /** Resolve a relationship target to an absolute part path inside the package. */
  resolveRelTarget(part, rel) {
    if (!rel || rel.targetMode === "External") return null
    const target = rel.target
    if (target.startsWith("/")) return target.slice(1)
    const dir = part ? path.posix.dirname(part) : ""
    return path.posix.normalize(path.posix.join(dir === "." ? "" : dir, target))
  }

  // ---------------------------------------------------------------------------
  // Content types
  // ---------------------------------------------------------------------------

  contentTypesDoc() {
    return this.xml("[Content_Types].xml", "[Content_Types].xml")
  }

  ensureDefault(extension, contentType) {
    const doc = this.contentTypesDoc()
    const ext = extension.replace(/^\./, "").toLowerCase()
    const defaults = Array.from(doc.getElementsByTagName("Default"))
    const existing = defaults.find((n) => (n.getAttribute("Extension") || "").toLowerCase() === ext)
    if (existing) {
      if (existing.getAttribute("ContentType") !== contentType) existing.setAttribute("ContentType", contentType)
      return
    }
    const node = doc.createElement("Default")
    node.setAttribute("Extension", ext)
    node.setAttribute("ContentType", contentType)
    // Defaults must precede Overrides in [Content_Types].xml.
    const firstOverride = doc.getElementsByTagName("Override")[0] ?? null
    if (firstOverride) doc.documentElement.insertBefore(node, firstOverride)
    else doc.documentElement.appendChild(node)
  }

  ensureOverride(partName, contentType) {
    const doc = this.contentTypesDoc()
    const name = partName.startsWith("/") ? partName : `/${partName}`
    const overrides = Array.from(doc.getElementsByTagName("Override"))
    const existing = overrides.find((n) => n.getAttribute("PartName") === name)
    if (existing) {
      if (existing.getAttribute("ContentType") !== contentType) existing.setAttribute("ContentType", contentType)
      return
    }
    const node = doc.createElement("Override")
    node.setAttribute("PartName", name)
    node.setAttribute("ContentType", contentType)
    doc.documentElement.appendChild(node)
  }

  removeOverride(partName) {
    const doc = this.contentTypesDoc()
    const name = partName.startsWith("/") ? partName : `/${partName}`
    for (const node of Array.from(doc.getElementsByTagName("Override"))) {
      if (node.getAttribute("PartName") === name) node.parentNode?.removeChild(node)
    }
  }

  // ---------------------------------------------------------------------------
  // Naming and media
  // ---------------------------------------------------------------------------

  nextPartPath(dir, prefix, ext) {
    const re = new RegExp(`^${dir}/${prefix}(\\d+)\\.${ext}$`)
    let max = 0
    for (const part of this.parts()) {
      const m = re.exec(part)
      if (m) max = Math.max(max, Number(m[1]))
    }
    return `${dir}/${prefix}${max + 1}.${ext}`
  }

  /**
   * Store an image in word/media and register its content type.
   * @param {Buffer} buffer
   * @param {string} ext lowercase extension ("png", "jpeg", ...)
   */
  addMedia(buffer, ext) {
    let normalized = ext.toLowerCase()
    if (normalized === "jpg") normalized = "jpeg"
    const contentType = IMAGE_TYPES[normalized]
    if (!contentType) {
      throw new DocxError(`Unsupported image type ".${ext}". Supported: png, jpeg, gif, bmp, webp.`, {
        code: "EIMAGE",
      })
    }
    const part = this.nextPartPath("word", "media/image", normalized)
    this.writeBuffer(part, buffer)
    this.ensureDefault(normalized, contentType)
    return { path: part, ext: normalized, contentType }
  }

  // ---------------------------------------------------------------------------
  // Saving
  // ---------------------------------------------------------------------------

  async toBuffer() {
    for (const [part, doc] of this.xmlCache) {
      this.zip.file(part, serializeXml(doc))
    }
    return this.zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 } })
  }
}

export { NS }
