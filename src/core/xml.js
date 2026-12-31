import { DOMParser, XMLSerializer } from "@xmldom/xmldom"
import { NS, ORDER } from "../constants.js"
import { DocxError } from "../errors.js"

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

/** Namespace declarations used on generated roots (headers, footers, comments...). */
export const COMMON_XMLNS = {
  "xmlns:w": NS.w,
  "xmlns:r": NS.r,
  "xmlns:wp": NS.wp,
  "xmlns:a": NS.a,
  "xmlns:pic": NS.pic,
  "xmlns:m": NS.m,
  "xmlns:v": NS.v,
  "xmlns:o": NS.o,
  "xmlns:w10": NS.w10,
  "xmlns:mc": NS.mc,
  "xmlns:w14": NS.w14,
  "xmlns:w15": NS.w15,
}

/**
 * Parse an XML string, turning parser errors into DocxError.
 * @param {string} xml
 * @param {string} [label]
 * @returns {Document}
 */
export function parseXml(xml, label = "xml") {
  let failure = null
  const parser = new DOMParser({
    onError(level, message) {
      if (level !== "warning") failure = `${level}: ${message}`
    },
  })
  let doc
  try {
    doc = parser.parseFromString(xml, "text/xml")
  } catch (error) {
    throw new DocxError(`Failed to parse ${label}: ${error instanceof Error ? error.message : String(error)}`, {
      code: "EXML",
    })
  }
  if (failure) {
    throw new DocxError(`Failed to parse ${label}: ${failure}`, { code: "EXML" })
  }
  if (!doc || !doc.documentElement) {
    throw new DocxError(`Failed to parse ${label}: empty document`, { code: "EXML" })
  }
  return doc
}

/**
 * Serialize an XML document (or element) with the standard OOXML declaration.
 * @param {Document} doc
 * @returns {string}
 */
export function serializeXml(doc) {
  const body = new XMLSerializer().serializeToString(doc)
  return body.startsWith("<?xml") ? body : XML_DECLARATION + body
}

/**
 * Create an empty XML document rooted at `<prefix:localName>` with common namespaces declared.
 * @param {string} rootQName e.g. "w:hdr"
 * @param {Record<string, string | number>} [attrs]
 * @param {Record<string, string>} [xmlns]
 * @returns {Document}
 */
export function createXmlDocument(rootQName, attrs = {}, xmlns = COMMON_XMLNS) {
  const doc = parseXml(
    `<${rootQName} ${Object.entries(xmlns)
      .map(([k, v]) => `${k}="${v}"`)
      .join(" ")}/>`,
    `${rootQName} skeleton`,
  )
  for (const [key, value] of Object.entries(attrs)) {
    doc.documentElement.setAttribute(key, String(value))
  }
  return doc
}

/**
 * Create an element.
 * @param {Document} doc
 * @param {string} qname e.g. "w:p"
 * @param {Record<string, string | number | null | undefined>} [attrs]
 * @param {...(Node | string | null | undefined | Array<Node | string | null | undefined>)} children
 * @returns {Element}
 */
export function el(doc, qname, attrs, ...children) {
  const node = doc.createElement(qname)
  if (attrs) {
    for (const [key, value] of Object.entries(attrs)) {
      if (value === null || value === undefined) continue
      node.setAttribute(key, String(value))
    }
  }
  appendAll(doc, node, children)
  return node
}

/** @param {Document} doc @param {Node} parent @param {unknown[]} children */
function appendAll(doc, parent, children) {
  for (const child of children) {
    if (child === null || child === undefined || child === false) continue
    if (Array.isArray(child)) {
      appendAll(doc, parent, child)
    } else if (typeof child === "string" || typeof child === "number") {
      parent.appendChild(doc.createTextNode(String(child)))
    } else {
      parent.appendChild(child)
    }
  }
}

/** @param {Node} node @returns {Element[]} */
export function childElements(node) {
  const out = []
  if (!node) return out
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) out.push(/** @type {Element} */ (c))
  }
  return out
}

/** @param {Element | Node} node @param {string} qname @returns {Element | null} */
export function firstChild(node, qname) {
  if (!node) return null
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && /** @type {Element} */ (c).tagName === qname) return /** @type {Element} */ (c)
  }
  return null
}

/** @param {Element | Node} node @param {string} qname @returns {Element[]} */
export function childByName(node, qname) {
  const out = []
  if (!node) return out
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && /** @type {Element} */ (c).tagName === qname) out.push(/** @type {Element} */ (c))
  }
  return out
}

/** All descendant elements with the given qualified name (document order). */
export function descendants(node, qname) {
  if (!node) return []
  return Array.from(node.getElementsByTagName(qname))
}

/** First descendant element with the given qualified name. */
export function firstDescendant(node, qname) {
  if (!node) return null
  const list = node.getElementsByTagName(qname)
  return list.length ? list[0] : null
}

/** Attribute value or null. */
export function attr(node, name) {
  if (!node) return null
  return node.hasAttribute(name) ? node.getAttribute(name) : null
}

/** w:val / m:val shortcut. */
export function val(node) {
  if (!node) return null
  if (node.hasAttribute("w:val")) return node.getAttribute("w:val")
  if (node.hasAttribute("m:val")) return node.getAttribute("m:val")
  return null
}

/** Remove all direct children matching qname (or all children when qname omitted). */
export function clearChildren(node, qname) {
  if (!node) return
  for (const c of childElements(node)) {
    if (!qname || c.tagName === qname) node.removeChild(c)
  }
}

export function localName(qname) {
  const i = qname.indexOf(":")
  return i >= 0 ? qname.slice(i + 1) : qname
}

/**
 * Insert `node` into `parent` respecting the WordprocessingML child order list.
 * Unknown names are appended.
 * @param {Element} parent
 * @param {Element} node
 * @param {string[]} order
 * @returns {Element}
 */
export function insertOrdered(parent, node, order) {
  const name = localName(node.tagName)
  const index = order.indexOf(name)
  if (index < 0) {
    parent.appendChild(node)
    return node
  }
  for (const c of childElements(parent)) {
    const ci = order.indexOf(localName(c.tagName))
    if (ci > index) {
      parent.insertBefore(node, c)
      return node
    }
  }
  parent.appendChild(node)
  return node
}

/**
 * Get or create a direct child in schema order.
 * @param {Element} parent
 * @param {string} qname
 * @param {string[]} order
 * @returns {Element}
 */
export function ensureChild(parent, qname, order) {
  const existing = firstChild(parent, qname)
  if (existing) return existing
  const doc = parent.ownerDocument
  const node = doc.createElement(qname)
  return insertOrdered(parent, node, order)
}

/** Get or create a child container (pPr, rPr, ...). */
export function ensureProp(parent, propName, order) {
  const doc = parent.ownerDocument
  const qname = `w:${propName}`
  const existing = firstChild(parent, qname)
  if (existing) return existing
  return insertOrdered(parent, doc.createElement(qname), order)
}

/** Deep-clone a node into another document. */
export function cloneInto(doc, node) {
  return doc.importNode(node, true)
}

/** Text content of a node including descendants. */
export function textContent(node) {
  return node ? node.textContent ?? "" : ""
}

/** Convert a qualified name list to a Set-friendly lookup. */
export function orderSet(list) {
  return new Set(list)
}

export { ORDER }
