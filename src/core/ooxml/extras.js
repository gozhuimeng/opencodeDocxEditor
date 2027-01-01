import { CT, ORDER, REL } from "../../constants.js"
import { DocxError } from "../../errors.js"
import { parseMarkdown } from "../markdown.js"
import { getContentWidthTwips } from "../page.js"
import { renderBlocks } from "./convert.js"
import { makeParagraph, makeRun, parseXmlFragment } from "./builder.js"
import { el, ensureChild, firstChild, createXmlDocument, attr, insertOrdered, descendants, COMMON_XMLNS } from "../xml.js"
import { setEvenAndOddHeaders, setUpdateFields } from "./parts.js"

/** Ensure the styles part exists and return { part, doc }. */
export function ensureStylesPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.styles)
  let part = "word/styles.xml"
  if (existingRel) {
    const resolved = pkg.resolveRelTarget("word/document.xml", existingRel)
    if (resolved) part = resolved
  }
  if (pkg.has(part)) return { part, doc: pkg.xml(part) }
  const doc = pkg.ensureXml(part, "w:styles", COMMON_XMLNS)
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.styles, target: part.replace(/^word\//, "") })
  pkg.ensureOverride(`/${part}`, CT.styles)
  return { part, doc }
}

/** Ensure word/comments.xml exists and return { part, doc }. */
export function ensureCommentsPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.comments)
  if (existingRel) {
    const part = pkg.resolveRelTarget("word/document.xml", existingRel)
    if (part && pkg.has(part)) {
      const doc = pkg.xml(part)
      return { part, doc }
    }
  }
  let part = "word/comments.xml"
  if (existingRel) {
    const p = pkg.resolveRelTarget("word/document.xml", existingRel)
    if (p) part = p
  }
  const doc = pkg.ensureXml(part, "w:comments", COMMON_XMLNS)
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.comments, target: part.replace(/^word\//, "") })
  pkg.ensureOverride(`/${part}`, CT.comments)
  return { part, doc }
}

/** Ensure word/footnotes.xml exists and return { part, doc }. */
export function ensureFootnotesPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.footnotes)
  if (existingRel) {
    const part = pkg.resolveRelTarget("word/document.xml", existingRel)
    if (part && pkg.has(part)) return { part, doc: pkg.xml(part) }
  }
  let part = "word/footnotes.xml"
  if (existingRel) {
    const p = pkg.resolveRelTarget("word/document.xml", existingRel)
    if (p) part = p
  }
  const doc = pkg.ensureXml(part, "w:footnotes", COMMON_XMLNS)
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.footnotes, target: part.replace(/^word\//, "") })
  pkg.ensureOverride(`/${part}`, CT.footnotes)
  // Required separator footnotes (ids -1 and 0).
  if (!descendants(doc.documentElement, "w:footnote").length) {
    const sep = parseXmlFragment(
      doc,
      `<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>` +
        `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>`,
    )
    for (const node of Array.from(sep.childNodes)) doc.documentElement.appendChild(node)
  }
  return { part, doc }
}

/** Find the header/footer part referenced by a section, resolving through relationships. */
export function referencedHeaderFooterPart(pkg, sectPr, kind, type) {
  const qname = kind === "header" ? "w:headerReference" : "w:footerReference"
  for (const ref of Array.from(sectPr.getElementsByTagName(qname))) {
    if ((attr(ref, "w:type") || "default") !== type) continue
    const rId = attr(ref, "r:id")
    const rel = pkg.findRelSync("word/document.xml", (r) => r.id === rId)
    if (rel) return pkg.resolveRelTarget("word/document.xml", rel)
  }
  return null
}

/** Create a new header/footer part with the given kind. */
export function createHeaderFooterPart(model, kind) {
  const pkg = model.pkg
  const prefix = kind === "header" ? "header" : "footer"
  const part = pkg.nextPartPath("word", prefix, "xml")
  const doc = pkg.ensureXml(part, kind === "header" ? "w:hdr" : "w:ftr", COMMON_XMLNS)
  const rId = pkg.addRelSync("word/document.xml", {
    type: kind === "header" ? REL.header : REL.footer,
    target: part.replace(/^word\//, ""),
  })
  pkg.ensureOverride(`/${part}`, kind === "header" ? CT.header : CT.footer)
  return { part, doc, rId }
}

export function setHeaderFooterRef(doc, sectPr, kind, type, rId) {
  const qname = kind === "header" ? "w:headerReference" : "w:footerReference"
  for (const ref of Array.from(sectPr.getElementsByTagName(qname))) {
    if ((attr(ref, "w:type") || "default") === type) sectPr.removeChild(ref)
  }
  const ref = el(doc, qname, { "w:type": type, "r:id": rId })
  insertOrdered(sectPr, ref, ORDER.sectPr)
}

/** Remove a header/footer reference of a given type from a sectPr. */
export function clearHeaderFooterRef(sectPr, kind, type) {
  const qname = kind === "header" ? "w:headerReference" : "w:footerReference"
  for (const ref of Array.from(sectPr.getElementsByTagName(qname))) {
    if ((attr(ref, "w:type") || "default") === type) sectPr.removeChild(ref)
  }
}

/**
 * Replace the content of a header/footer part with markdown-rendered blocks.
 * @param {import("../document.js").DocumentModel} model
 * @param {string} part
 * @param {Document} partDoc
 * @param {string} markdown
 * @param {{ baseDir?: string, paragraphStyle: string }} opts
 */
export async function fillHeaderFooterPart(model, part, partDoc, markdown, opts) {
  const root = partDoc.documentElement
  for (const c of Array.from(root.childNodes)) root.removeChild(c)
  const content = String(markdown ?? "").trim()
  if (!content) {
    root.appendChild(partDoc.createElement("w:p"))
    return 0
  }
  const blocks = parseMarkdown(content)
  const maxWidthTwips = getContentWidthTwips(model.ensureBodySectPr())
  const elements = await renderBlocks(blocks, {
    pkg: model.pkg,
    doc: partDoc,
    partPath: part,
    baseDir: opts.baseDir || process.cwd(),
    maxWidthTwips,
  })
  for (const node of elements) {
    if (node.tagName === "w:p") {
      const pPr = firstChild(node, "w:pPr") ?? insertOrdered(node, partDoc.createElement("w:pPr"), [])
      const pStyle = firstChild(pPr, "w:pStyle")
      if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", opts.paragraphStyle)
      else if (pStyle.getAttribute("w:val") === "Normal") pStyle.setAttribute("w:val", opts.paragraphStyle)
    }
    root.appendChild(node)
  }
  return elements.length
}

/**
 * Set or clear a header/footer for the selected sections.
 * @param {import("../document.js").DocumentModel} model
 * @param {{ kind: "header"|"footer", content: string, type?: "default"|"first"|"even", section?: number|"all"|"last", baseDir?: string }} options
 */
export async function setHeaderFooter(model, options) {
  const pkg = model.pkg
  const kind = options.kind
  const type = options.type || "default"
  if (!["default", "first", "even"].includes(type)) {
    throw new DocxError(`Header/footer type "${type}" is invalid. Use "default", "first" or "even".`, { code: "EARGS" })
  }
  const sections = model.resolveSections(options.section, { defaultAll: true })
  const content = String(options.content ?? "")

  // Reuse an existing part only when every section that references it is a target
  // (so editing a section-specific header never mutates another section's header).
  const parts = sections.map((s) => referencedHeaderFooterPart(pkg, s.sectPr, kind, type))
  const allSections = model.sections()
  let part = null
  let rId = null
  if (parts.every((p) => p && p === parts[0]) && parts[0]) {
    const candidate = parts[0]
    const referencing = allSections.filter((s) => referencedHeaderFooterPart(pkg, s.sectPr, kind, type) === candidate)
    const selected = new Set(sections.map((s) => s.index))
    if (referencing.every((s) => selected.has(s.index))) {
      part = candidate
      const rel = pkg.findRelSync("word/document.xml", (r) => r.type === (kind === "header" ? REL.header : REL.footer) && pkg.resolveRelTarget("word/document.xml", r) === part)
      rId = rel ? rel.id : null
    }
  }
  if (!part || !rId) {
    const created = createHeaderFooterPart(model, kind)
    part = created.part
    rId = created.rId
  }
  for (const sec of sections) {
    setHeaderFooterRef(model.doc, sec.sectPr, kind, type, rId)
    if (type === "first" && !firstChild(sec.sectPr, "w:titlePg")) {
      insertOrdered(sec.sectPr, model.doc.createElement("w:titlePg"), ORDER.sectPr)
    }
  }
  if (type === "even") setEvenAndOddHeaders(pkg, true)

  // Empty content produces a blank header/footer part (visually no header/footer).
  await fillHeaderFooterPart(model, part, pkg.xml(part), content, {
    baseDir: options.baseDir,
    paragraphStyle: kind === "header" ? "Header" : "Footer",
  })
  return { part, cleared: content.trim() === "" }
}

/**
 * Insert or replace a VML text watermark in the default header(s) of the selected sections.
 * Existing header content is preserved; sections sharing a header share one watermark.
 * @param {import("../document.js").DocumentModel} model
 * @param {{ text: string, color?: string, opacity?: number, fontSize?: number, rotation?: number, section?: any, baseDir?: string }} options
 */
export async function setWatermark(model, options) {
  const pkg = model.pkg
  const text = String(options.text ?? "").trim()
  if (!text) throw new DocxError("Watermark text must not be empty.", { code: "EARGS" })
  const sections = model.resolveSections(options.section, { defaultAll: true })

  // Group target sections by their current default header part.
  const partToSections = new Map()
  const sectionsWithout = []
  for (const sec of sections) {
    const part = referencedHeaderFooterPart(pkg, sec.sectPr, "header", "default")
    if (part && pkg.has(part)) {
      if (!partToSections.has(part)) partToSections.set(part, [])
      partToSections.get(part).push(sec)
    } else {
      sectionsWithout.push(sec)
    }
  }
  // Sections without a header get a shared new header part.
  if (sectionsWithout.length) {
    const created = createHeaderFooterPart(model, "header")
    partToSections.set(created.part, sectionsWithout)
    for (const sec of sectionsWithout) setHeaderFooterRef(model.doc, sec.sectPr, "header", "default", created.rId)
  }

  const widthPt = options.widthPt || 415
  const heightPt = options.heightPt || 207
  const rotation = options.rotation ?? -45
  const opacity = options.opacity ?? 0.35
  const color = (options.color || "BFBFBF").replace(/^#/, "").toUpperCase()
  const fontSize = options.fontSize ?? 1
  const font = options.font || "宋体"
  const wmXml =
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict>` +
    `<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">` +
    `<v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/>` +
    `<v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/>` +
    `<v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/>` +
    `<v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas>` +
    `<v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>` +
    `<v:textpath on="t" fitshape="t"/></v:shapetype>` +
    `<v:shape id="docxWatermark" o:spid="_x0000_s2049" type="#_x0000_t136" ` +
    `style="position:absolute;margin-left:0;margin-top:0;width:${widthPt}pt;height:${heightPt}pt;rotation:${rotation};z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" ` +
    `o:allowincell="f" fillcolor="${color}" stroked="f">` +
    `<v:fill opacity="${opacity}"/>` +
    `<v:textpath style="font-family:&quot;${escapeAttr(font)}&quot;;font-size:${fontSize}pt" string="${escapeAttr(text)}"/>` +
    `</v:shape></w:pict></w:r></w:p>`

  const parts = []
  for (const [part, targetSections] of partToSections) {
    const hdr = pkg.xml(part)
    // Remove previous watermarks created by this plugin in this part.
    for (const drawing of Array.from(hdr.documentElement.getElementsByTagName("w:pict"))) {
      const shape = firstChild(drawing, "v:shape")
      if (shape && (attr(shape, "id") || "").startsWith("docxWatermark")) {
        const p = drawing.parentNode?.parentNode?.parentNode
        if (p && p.tagName === "w:p" && p.parentNode) p.parentNode.removeChild(p)
      }
    }
    const frag = parseXmlFragment(hdr, wmXml)
    for (const node of Array.from(frag.childNodes)) hdr.documentElement.appendChild(node)
    parts.push(part)
    void targetSections
  }
  return { part: parts[0], parts, text }
}

function escapeAttr(value) {
  return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
}

export { setUpdateFields, makeParagraph, makeRun }
