import { CT, ORDER, REL } from "../../constants.js"
import { createXmlDocument, el, ensureChild, firstChild, insertOrdered } from "../xml.js"

const W_XMLNS = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" }

/** Ensure word/settings.xml exists and return its document. */
export function ensureSettingsPart(pkg) {
  const part = "word/settings.xml"
  if (pkg.has(part)) return pkg.xml(part)
  const doc = createXmlDocument("w:settings", {}, W_XMLNS)
  doc.documentElement.appendChild(el(doc, "w:zoom", { "w:percent": "100" }))
  doc.documentElement.appendChild(el(doc, "w:defaultTabStop", { "w:val": "420" }))
  pkg.setXml(part, doc)
  pkg.ensureRelSync("word/document.xml", { type: REL.settings, target: "settings.xml" })
  pkg.ensureOverride("/word/settings.xml", CT.settings)
  return doc
}

/** Ask Word to refresh fields (TOC, page numbers) when the document is opened. */
export function setUpdateFields(pkg, enabled = true) {
  const doc = ensureSettingsPart(pkg)
  const existing = firstChild(doc.documentElement, "w:updateFields")
  if (!enabled) {
    if (existing) doc.documentElement.removeChild(existing)
    return
  }
  if (existing) {
    existing.setAttribute("w:val", "true")
    return
  }
  insertOrdered(doc.documentElement, el(doc, "w:updateFields", { "w:val": "true" }), ORDER.settings)
}

export function setEvenAndOddHeaders(pkg, enabled = true) {
  const doc = ensureSettingsPart(pkg)
  const existing = firstChild(doc.documentElement, "w:evenAndOddHeaders")
  if (!enabled) {
    if (existing) doc.documentElement.removeChild(existing)
    return
  }
  if (!existing) insertOrdered(doc.documentElement, doc.createElement("w:evenAndOddHeaders"), ORDER.settings)
}

export function ensureFontTablePart(pkg) {
  const part = "word/fontTable.xml"
  if (pkg.has(part)) return pkg.xml(part)
  const doc = createXmlDocument("w:fonts", {}, W_XMLNS)
  pkg.setXml(part, doc)
  pkg.ensureRelSync("word/document.xml", { type: REL.fontTable, target: "fontTable.xml" })
  pkg.ensureOverride("/word/fontTable.xml", CT.fontTable)
  return doc
}

/** Ensure a part relationship exists from document.xml to a part with a given type/target. */
export function ensureDocumentRel(pkg, type, target) {
  return pkg.ensureRelSync("word/document.xml", { type, target })
}

export { ensureChild }
