// src/plugin.js
import { Plugin } from "@opencode/plugin";

// src/constants.js
var PLUGIN_ID = "opencode-docx-editor";
var PLUGIN_VERSION = "0.1.1";
var NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
  w10: "urn:schemas-microsoft-com:office:word",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  xml: "http://www.w3.org/XML/1998/namespace"
};
var REL = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  core: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
  app: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
  styles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  numbering: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
  settings: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
  fontTable: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
  header: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
  footer: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  hyperlink: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  comments: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  footnotes: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  endnotes: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
};
var CT = {
  document: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
  template: "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
  styles: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
  numbering: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
  settings: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
  fontTable: "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
  header: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
  footer: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
  comments: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
  footnotes: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  rels: "application/vnd.openxmlformats-package.relationships+xml",
  xml: "application/xml",
  core: "application/vnd.openxmlformats-package.core-properties+xml",
  app: "application/vnd.openxmlformats-officedocument.extended-properties+xml"
};
var IMAGE_TYPES = {
  png: "image/png",
  jpeg: "image/jpeg",
  jpg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
  svg: "image/svg+xml"
};
var PAGE_SIZES = {
  A3: [16838, 23811],
  A4: [11906, 16838],
  A5: [8391, 11906],
  B4: [13974, 19843],
  B5: [9979, 14175],
  Letter: [12240, 15840],
  Legal: [12240, 20160]
};
var ORDER = {
  pPr: [
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange"
  ],
  rPr: [
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange"
  ],
  sectPr: [
    "headerReference",
    "footerReference",
    "footnotePr",
    "endnotePr",
    "type",
    "pgSz",
    "pgMar",
    "paperSrc",
    "pgBorders",
    "lnNumType",
    "pgNumType",
    "cols",
    "formProt",
    "vAlign",
    "noEndnote",
    "titlePg",
    "textDirection",
    "bidi",
    "rtlGutter",
    "docGrid",
    "printerSettings",
    "sectPrChange"
  ],
  tblPr: [
    "tblStyle",
    "tblpPr",
    "tblOverlap",
    "bidiVisual",
    "tblStyleRowBandSize",
    "tblStyleColBandSize",
    "tblW",
    "jc",
    "tblCellSpacing",
    "tblInd",
    "tblBorders",
    "shd",
    "tblLayout",
    "tblCellMar",
    "tblLook",
    "tblCaption",
    "tblDescription"
  ],
  tcPr: [
    "cnfStyle",
    "tcW",
    "gridSpan",
    "hMerge",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "tcFitText",
    "vAlign",
    "hideMark"
  ],
  settings: [
    "writeProtection",
    "view",
    "zoom",
    "removePersonalInformation",
    "doNotDisplayPageBoundaries",
    "displayBackgroundShape",
    "printPostScriptOverText",
    "printFractionalCharacterWidth",
    "printFormsData",
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "saveFormsData",
    "mirrorMargins",
    "alignBordersAndEdges",
    "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter",
    "gutterAtTop",
    "hideSpellingErrors",
    "hideGrammaticalErrors",
    "activeWritingStyle",
    "proofState",
    "formsDesign",
    "attachedTemplate",
    "linkStyles",
    "stylePaneFormatFilter",
    "stylePaneSortMethod",
    "documentType",
    "mailMerge",
    "revisionView",
    "trackChanges",
    "doNotTrackMoves",
    "doNotTrackFormatting",
    "documentProtection",
    "autoFormatOverride",
    "styleLockTheme",
    "styleLockQFSet",
    "defaultTabStop",
    "autoHyphenation",
    "consecutiveHyphenLimit",
    "hyphenationZone",
    "doNotHyphenateCaps",
    "showEnvelope",
    "summaryLength",
    "clickAndTypeStyle",
    "defaultTableStyle",
    "evenAndOddHeaders",
    "bookFoldRevPrinting",
    "bookFoldPrinting",
    "bookFoldPrintingSheets",
    "drawingGridHorizontalSpacing",
    "drawingGridVerticalSpacing",
    "displayHorizontalDrawingGridEvery",
    "displayVerticalDrawingGridEvery",
    "doNotUseMarginsForDrawingGridOrigin",
    "drawingGridHorizontalOrigin",
    "drawingGridVerticalOrigin",
    "doNotShadeFormData",
    "noPunctuationKerning",
    "characterSpacingControl",
    "printTwoOnOne",
    "strictFirstAndLastChars",
    "noLineBreaksAfter",
    "noLineBreaksBefore",
    "savePreviewPicture",
    "doNotValidateAgainstSchema",
    "saveInvalidXml",
    "ignoreMixedContent",
    "alwaysShowPlaceholderText",
    "doNotDemarcateInvalidXml",
    "saveXmlDataOnly",
    "useXSLTWhenSaving",
    "saveThroughXslt",
    "showXMLTags",
    "alwaysMergeEmptyNamespace",
    "updateFields",
    "hdrShapeDefaults",
    "footnotePr",
    "endnotePr",
    "compat",
    "docVars",
    "rsids",
    "mathPr",
    "attachedSchema",
    "themeFontLang",
    "clrSchemeMapping",
    "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures",
    "forceUpgrade",
    "captions",
    "readModeInkLockDown",
    "smartTagType",
    "schemaLibrary",
    "shapeDefaults",
    "doNotEmbedSmartTags",
    "decimalSymbol",
    "listSeparator"
  ],
  pBdr: ["top", "left", "bottom", "right", "between", "bar"],
  tblBorders: ["top", "left", "bottom", "right", "insideH", "insideV"],
  tcBorders: ["top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl"],
  lvl: [
    "start",
    "numFmt",
    "lvlRestart",
    "pStyle",
    "isLgl",
    "suff",
    "lvlText",
    "lvlPicBulletId",
    "legacy",
    "lvlJc",
    "pPr",
    "rPr"
  ],
  style: [
    "name",
    "aliases",
    "basedOn",
    "next",
    "link",
    "autoRedefine",
    "hidden",
    "uiPriority",
    "semiHidden",
    "unhideWhenUsed",
    "qFormat",
    "locked",
    "personal",
    "personalCompose",
    "personalReply",
    "rsid",
    "pPr",
    "rPr",
    "tblPr",
    "trPr",
    "tcPr",
    "tblStylePr"
  ]
};
var DEFAULT_CONTENT_WIDTH_TWIPS = 11906 - 1800 * 2;

// src/tools.js
import fs9 from "node:fs/promises";
import path10 from "node:path";

// src/errors.js
var DocxError = class extends Error {
  /**
   * @param {string} message
   * @param {{ code?: string, hint?: string, cause?: unknown }} [options]
   */
  constructor(message, options = {}) {
    super(message);
    this.name = "DocxError";
    this.code = options.code ?? "EDOCX";
    if (options.hint) this.hint = options.hint;
    if (options.cause) this.cause = options.cause;
  }
};
function errorMessage(error) {
  if (error instanceof DocxError) {
    return error.hint ? `${error.message}
Hint: ${error.hint}` : error.message;
  }
  return error instanceof Error ? error.message : String(error);
}

// src/core/backup.js
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
function resolveUserPath(baseDir, input) {
  if (typeof input !== "string" || !input.trim()) throw new Error("A non-empty file path is required.");
  let value = input.trim();
  if (value === "~") value = os.homedir();
  else if (value.startsWith("~/") || value.startsWith("~\\")) value = path.join(os.homedir(), value.slice(2));
  return path.isAbsolute(value) ? path.normalize(value) : path.resolve(baseDir, value);
}
function displayPath(baseDir, absolutePath) {
  if (!baseDir) return absolutePath;
  const rel = path.relative(baseDir, absolutePath);
  if (!rel || rel.startsWith("..") || path.isAbsolute(rel)) return absolutePath;
  return rel.split(path.sep).join("/");
}
async function atomicWrite(filePath, data) {
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  const tmp = path.join(
    path.dirname(filePath),
    `.${path.basename(filePath)}.tmp-${process.pid}-${crypto.randomBytes(4).toString("hex")}`
  );
  try {
    await fs.writeFile(tmp, data);
    await fs.rename(tmp, filePath);
  } catch (error) {
    await fs.rm(tmp, { force: true }).catch(() => {
    });
    throw error;
  }
}
async function writeDocxWithBackup(filePath, buffer) {
  let backupPath = null;
  try {
    await fs.access(filePath);
    backupPath = `${filePath}.bak`;
    await fs.copyFile(filePath, backupPath);
  } catch {
    backupPath = null;
  }
  await atomicWrite(filePath, buffer);
  return { backupPath };
}
async function fileExists(filePath) {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
}

// src/core/package.js
import fs2 from "node:fs/promises";
import path2 from "node:path";
import JSZip from "jszip";

// src/core/xml.js
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
var XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
var COMMON_XMLNS = {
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
  "xmlns:w15": NS.w15
};
function parseXml(xml, label = "xml") {
  let failure = null;
  const parser = new DOMParser({
    onError(level, message) {
      if (level !== "warning") failure = `${level}: ${message}`;
    }
  });
  let doc;
  try {
    doc = parser.parseFromString(xml, "text/xml");
  } catch (error) {
    throw new DocxError(`Failed to parse ${label}: ${error instanceof Error ? error.message : String(error)}`, {
      code: "EXML"
    });
  }
  if (failure) {
    throw new DocxError(`Failed to parse ${label}: ${failure}`, { code: "EXML" });
  }
  if (!doc || !doc.documentElement) {
    throw new DocxError(`Failed to parse ${label}: empty document`, { code: "EXML" });
  }
  return doc;
}
function serializeXml(doc) {
  const body = new XMLSerializer().serializeToString(doc);
  return body.startsWith("<?xml") ? body : XML_DECLARATION + body;
}
function createXmlDocument(rootQName, attrs = {}, xmlns = COMMON_XMLNS) {
  const doc = parseXml(
    `<${rootQName} ${Object.entries(xmlns).map(([k, v]) => `${k}="${v}"`).join(" ")}/>`,
    `${rootQName} skeleton`
  );
  for (const [key, value] of Object.entries(attrs)) {
    doc.documentElement.setAttribute(key, String(value));
  }
  return doc;
}
function el(doc, qname, attrs, ...children) {
  const node = doc.createElement(qname);
  if (attrs) {
    for (const [key, value] of Object.entries(attrs)) {
      if (value === null || value === void 0) continue;
      node.setAttribute(key, String(value));
    }
  }
  appendAll(doc, node, children);
  return node;
}
function appendAll(doc, parent, children) {
  for (const child of children) {
    if (child === null || child === void 0 || child === false) continue;
    if (Array.isArray(child)) {
      appendAll(doc, parent, child);
    } else if (typeof child === "string" || typeof child === "number") {
      parent.appendChild(doc.createTextNode(String(child)));
    } else {
      parent.appendChild(child);
    }
  }
}
function childElements(node) {
  const out = [];
  if (!node) return out;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) out.push(
      /** @type {Element} */
      c
    );
  }
  return out;
}
function firstChild(node, qname) {
  if (!node) return null;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && /** @type {Element} */
    c.tagName === qname) return (
      /** @type {Element} */
      c
    );
  }
  return null;
}
function descendants(node, qname) {
  if (!node) return [];
  return Array.from(node.getElementsByTagName(qname));
}
function firstDescendant(node, qname) {
  if (!node) return null;
  const list = node.getElementsByTagName(qname);
  return list.length ? list[0] : null;
}
function attr(node, name) {
  if (!node) return null;
  return node.hasAttribute(name) ? node.getAttribute(name) : null;
}
function localName(qname) {
  const i = qname.indexOf(":");
  return i >= 0 ? qname.slice(i + 1) : qname;
}
function insertOrdered(parent, node, order) {
  const name = localName(node.tagName);
  const index = order.indexOf(name);
  if (index < 0) {
    parent.appendChild(node);
    return node;
  }
  for (const c of childElements(parent)) {
    const ci = order.indexOf(localName(c.tagName));
    if (ci > index) {
      parent.insertBefore(node, c);
      return node;
    }
  }
  parent.appendChild(node);
  return node;
}
function ensureChild(parent, qname, order) {
  const existing = firstChild(parent, qname);
  if (existing) return existing;
  const doc = parent.ownerDocument;
  const node = doc.createElement(qname);
  return insertOrdered(parent, node, order);
}

// src/core/package.js
var RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
var DocxPackage = class _DocxPackage {
  /**
   * @param {JSZip} zip
   * @param {string | null} filePath
   */
  constructor(zip, filePath = null) {
    this.zip = zip;
    this.filePath = filePath;
    this.xmlCache = /* @__PURE__ */ new Map();
    this.rawText = /* @__PURE__ */ new Map();
  }
  /**
   * @param {Buffer} buffer
   * @param {string | null} [filePath]
   */
  static async fromBuffer(buffer, filePath = null) {
    if (!buffer || buffer.length < 4 || buffer[0] !== 80 || buffer[1] !== 75) {
      throw new DocxError("File is not an OOXML (.docx) package (not a ZIP archive).", {
        code: "EFORMAT",
        hint: "Legacy binary .doc files are read-only: use docx_read for text extraction, or convert the file to .docx first."
      });
    }
    let zip;
    try {
      zip = await JSZip.loadAsync(buffer);
    } catch (error) {
      throw new DocxError(`Failed to open .docx package: ${error instanceof Error ? error.message : String(error)}`, {
        code: "EFORMAT"
      });
    }
    if (!zip.file("word/document.xml")) {
      throw new DocxError("Invalid .docx package: missing word/document.xml", { code: "EFORMAT" });
    }
    const pkg = new _DocxPackage(zip, filePath);
    await pkg.preloadAllXml();
    return pkg;
  }
  /** @param {string} filePath */
  static async load(filePath) {
    let buffer;
    try {
      buffer = await fs2.readFile(filePath);
    } catch (error) {
      throw new DocxError(`Cannot read file "${filePath}": ${error instanceof Error ? error.message : String(error)}`, {
        code: "ENOENT"
      });
    }
    return _DocxPackage.fromBuffer(buffer, filePath);
  }
  /**
   * Build a package from a map of part path -> string | Buffer | Uint8Array.
   * @param {Record<string, string | Buffer | Uint8Array>} parts
   */
  static fromParts(parts) {
    const zip = new JSZip();
    const pkg = new _DocxPackage(zip, null);
    for (const [part, content] of Object.entries(parts)) {
      if (typeof content === "string") {
        zip.file(part, content);
        pkg.rawText.set(part, content);
      } else {
        zip.file(part, content);
      }
    }
    return pkg;
  }
  async preloadAllXml() {
    for (const part of this.parts()) {
      if (part.endsWith(".xml") || part.endsWith(".rels")) {
        const file = this.zip.file(part);
        if (file) this.rawText.set(part, await file.async("string"));
      }
    }
  }
  /** All file parts (no directory entries). */
  parts() {
    return Object.values(this.zip.files).filter((entry) => !entry.dir).map((entry) => entry.name);
  }
  has(part) {
    return this.zip.file(part) != null;
  }
  /**
   * @param {string} part
   * @returns {Promise<Buffer>}
   */
  async readBuffer(part) {
    const file = this.zip.file(part);
    if (!file) throw new DocxError(`Missing part "${part}" in package.`, { code: "EPART" });
    return file.async("nodebuffer");
  }
  async readText(part) {
    const file = this.zip.file(part);
    if (!file) throw new DocxError(`Missing part "${part}" in package.`, { code: "EPART" });
    return file.async("string");
  }
  writeBuffer(part, data) {
    this.xmlCache.delete(part);
    this.rawText.delete(part);
    this.zip.file(part, data);
  }
  writeText(part, text) {
    this.xmlCache.delete(part);
    this.rawText.set(part, text);
    this.zip.file(part, text);
  }
  /**
   * Parse (and cache) an XML part. Mutations to the returned document are
   * serialized when the package is saved.
   * @param {string} part
   * @param {string} [label]
   * @returns {Document}
   */
  xml(part, label = part) {
    const cached = this.xmlCache.get(part);
    if (cached) return cached;
    const text = this.rawText.get(part);
    if (text === void 0) {
      throw new DocxError(`Missing XML part "${part}" in package.`, { code: "EPART" });
    }
    const doc = parseXml(text, label);
    this.xmlCache.set(part, doc);
    return doc;
  }
  /** Register an already-parsed XML document for a part. */
  setXml(part, doc) {
    this.xmlCache.set(part, doc);
    this.rawText.delete(part);
    if (!this.zip.file(part)) this.zip.file(part, "");
  }
  /**
   * Ensure an XML part exists and return its parsed document.
   * @param {string} part
   * @param {string} rootQName
   * @param {Record<string, string>} xmlns
   * @param {Record<string, string | number>} [attrs]
   */
  ensureXml(part, rootQName, xmlns, attrs = {}) {
    if (this.has(part) && this.xmlCache.has(part)) return this.xmlCache.get(part);
    if (this.has(part) && this.rawText.has(part)) return this.xml(part);
    const doc = createXmlDocument(rootQName, attrs, xmlns);
    this.setXml(part, doc);
    return doc;
  }
  remove(part) {
    this.xmlCache.delete(part);
    this.rawText.delete(part);
    this.zip.remove(part);
  }
  /** Forget a cached part so the next xml() call reparses the raw text. */
  dropCache(part) {
    this.xmlCache.delete(part);
  }
  // ---------------------------------------------------------------------------
  // Relationships
  // ---------------------------------------------------------------------------
  relsPathFor(part) {
    if (!part) return "_rels/.rels";
    const dir = path2.posix.dirname(part);
    const base = path2.posix.basename(part);
    return (dir === "." ? "" : `${dir}/`) + `_rels/${base}.rels`;
  }
  async getRels(part) {
    const relsPath = this.relsPathFor(part);
    if (!this.has(relsPath)) return [];
    const doc = this.xml(relsPath, relsPath);
    return Array.from(doc.getElementsByTagName("Relationship")).map((node) => ({
      id: attr(node, "Id"),
      type: attr(node, "Type"),
      target: attr(node, "Target"),
      targetMode: attr(node, "TargetMode") || "Internal",
      element: node
    }));
  }
  getRelsDoc(part, create = false) {
    const relsPath = this.relsPathFor(part);
    if (this.has(relsPath)) return this.xml(relsPath, relsPath);
    if (!create) return null;
    const doc = createXmlDocument("Relationships", {}, { xmlns: RELS_NS });
    this.setXml(relsPath, doc);
    return doc;
  }
  /**
   * Add a relationship to an owning part. Content types for .rels are ensured by callers.
   * @param {string} part Owning part ("word/document.xml", or "" for package rels)
   * @param {{ type: string, target: string, targetMode?: "External" | "Internal" }} rel
   * @returns {string} relationship id
   */
  addRelSync(part, rel) {
    const doc = this.getRelsDoc(part, true);
    const used = new Set(Array.from(doc.getElementsByTagName("Relationship")).map((n2) => n2.getAttribute("Id")));
    let n = 1;
    while (used.has(`rId${n}`)) n += 1;
    const id = `rId${n}`;
    const node = doc.createElement("Relationship");
    node.setAttribute("Id", id);
    node.setAttribute("Type", rel.type);
    node.setAttribute("Target", rel.target);
    if (rel.targetMode === "External") node.setAttribute("TargetMode", "External");
    doc.documentElement.appendChild(node);
    return id;
  }
  findRelSync(part, predicate) {
    const relsPath = this.relsPathFor(part);
    if (!this.has(relsPath)) return null;
    const doc = this.xml(relsPath, relsPath);
    for (const node of Array.from(doc.getElementsByTagName("Relationship"))) {
      const rel = {
        id: attr(node, "Id"),
        type: attr(node, "Type"),
        target: attr(node, "Target"),
        targetMode: attr(node, "TargetMode") || "Internal",
        element: node
      };
      if (predicate(rel)) return rel;
    }
    return null;
  }
  ensureRelSync(part, { type, target, targetMode }) {
    const existing = this.findRelSync(
      part,
      (r) => r.type === type && r.target === target && r.targetMode === (targetMode || "Internal")
    );
    if (existing) return existing.id;
    return this.addRelSync(part, { type, target, targetMode });
  }
  /** Resolve a relationship target to an absolute part path inside the package. */
  resolveRelTarget(part, rel) {
    if (!rel || rel.targetMode === "External") return null;
    const target = rel.target;
    if (target.startsWith("/")) return target.slice(1);
    const dir = part ? path2.posix.dirname(part) : "";
    return path2.posix.normalize(path2.posix.join(dir === "." ? "" : dir, target));
  }
  // ---------------------------------------------------------------------------
  // Content types
  // ---------------------------------------------------------------------------
  contentTypesDoc() {
    return this.xml("[Content_Types].xml", "[Content_Types].xml");
  }
  ensureDefault(extension, contentType) {
    const doc = this.contentTypesDoc();
    const ext = extension.replace(/^\./, "").toLowerCase();
    const defaults = Array.from(doc.getElementsByTagName("Default"));
    const existing = defaults.find((n) => (n.getAttribute("Extension") || "").toLowerCase() === ext);
    if (existing) {
      if (existing.getAttribute("ContentType") !== contentType) existing.setAttribute("ContentType", contentType);
      return;
    }
    const node = doc.createElement("Default");
    node.setAttribute("Extension", ext);
    node.setAttribute("ContentType", contentType);
    const firstOverride = doc.getElementsByTagName("Override")[0] ?? null;
    if (firstOverride) doc.documentElement.insertBefore(node, firstOverride);
    else doc.documentElement.appendChild(node);
  }
  ensureOverride(partName, contentType) {
    const doc = this.contentTypesDoc();
    const name = partName.startsWith("/") ? partName : `/${partName}`;
    const overrides = Array.from(doc.getElementsByTagName("Override"));
    const existing = overrides.find((n) => n.getAttribute("PartName") === name);
    if (existing) {
      if (existing.getAttribute("ContentType") !== contentType) existing.setAttribute("ContentType", contentType);
      return;
    }
    const node = doc.createElement("Override");
    node.setAttribute("PartName", name);
    node.setAttribute("ContentType", contentType);
    doc.documentElement.appendChild(node);
  }
  removeOverride(partName) {
    const doc = this.contentTypesDoc();
    const name = partName.startsWith("/") ? partName : `/${partName}`;
    for (const node of Array.from(doc.getElementsByTagName("Override"))) {
      if (node.getAttribute("PartName") === name) node.parentNode?.removeChild(node);
    }
  }
  // ---------------------------------------------------------------------------
  // Naming and media
  // ---------------------------------------------------------------------------
  nextPartPath(dir, prefix, ext) {
    const re = new RegExp(`^${dir}/${prefix}(\\d+)\\.${ext}$`);
    let max = 0;
    for (const part of this.parts()) {
      const m = re.exec(part);
      if (m) max = Math.max(max, Number(m[1]));
    }
    return `${dir}/${prefix}${max + 1}.${ext}`;
  }
  /**
   * Store an image in word/media and register its content type.
   * @param {Buffer} buffer
   * @param {string} ext lowercase extension ("png", "jpeg", ...)
   */
  addMedia(buffer, ext) {
    let normalized = ext.toLowerCase();
    if (normalized === "jpg") normalized = "jpeg";
    const contentType = IMAGE_TYPES[normalized];
    if (!contentType) {
      throw new DocxError(`Unsupported image type ".${ext}". Supported: png, jpeg, gif, bmp, webp.`, {
        code: "EIMAGE"
      });
    }
    const part = this.nextPartPath("word", "media/image", normalized);
    this.writeBuffer(part, buffer);
    this.ensureDefault(normalized, contentType);
    return { path: part, ext: normalized, contentType };
  }
  // ---------------------------------------------------------------------------
  // Saving
  // ---------------------------------------------------------------------------
  async toBuffer() {
    for (const [part, doc] of this.xmlCache) {
      this.zip.file(part, serializeXml(doc));
    }
    return this.zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 } });
  }
};

// src/core/page.js
var TWIPS_PER_CM = 1440 / 2.54;
var EMU_PER_CM = 36e4;
var EMU_PER_TWIP = 635;
function twipsToCm(twips) {
  return Math.round(twips / TWIPS_PER_CM * 100) / 100;
}
function cmToEmu(cm) {
  return Math.round(cm * EMU_PER_CM);
}
function parseLengthToTwips(value, defaultUnit = "cm") {
  if (typeof value === "number" && Number.isFinite(value)) {
    return convertToTwips(value, defaultUnit);
  }
  if (typeof value !== "string") {
    throw new DocxError(`Invalid length: ${String(value)}`, { code: "EUNIT" });
  }
  const m = /^(-?\d+(?:\.\d+)?)\s*(cm|mm|in|inch|pt|px|emu|twips?|twip)?$/i.exec(value.trim());
  if (!m) throw new DocxError(`Invalid length "${value}". Use a number (cm) or strings like "2.5cm", "1in", "12pt".`, { code: "EUNIT" });
  const unit = (m[2] || defaultUnit).toLowerCase();
  const normalized = unit === "inch" ? "in" : unit === "twip" ? "twips" : unit;
  return convertToTwips(Number(m[1]), normalized);
}
function convertToTwips(value, unit) {
  switch (unit) {
    case "cm":
      return Math.round(value * TWIPS_PER_CM);
    case "mm":
      return Math.round(value / 10 * TWIPS_PER_CM);
    case "in":
      return Math.round(value * 1440);
    case "pt":
      return Math.round(value * 20);
    case "px":
      return Math.round(value * 15);
    case "twips":
      return Math.round(value);
    case "emu":
      return Math.round(value / EMU_PER_TWIP);
    default:
      throw new DocxError(`Unknown unit "${unit}"`, { code: "EUNIT" });
  }
}
function parseLengthToCm(value, defaultUnit = "cm") {
  return twipsToCm(parseLengthToTwips(value, defaultUnit));
}
function resolvePageSize(size) {
  if (typeof size === "string") {
    const key = Object.keys(PAGE_SIZES).find((k) => k.toLowerCase() === size.toLowerCase());
    if (!key) {
      throw new DocxError(`Unknown page size "${size}". Supported: ${Object.keys(PAGE_SIZES).join(", ")} or {width,height}.`, {
        code: "EPAGE"
      });
    }
    return { name: key, width: PAGE_SIZES[key][0], height: PAGE_SIZES[key][1] };
  }
  if (size && typeof size === "object") {
    if (size.width === void 0 || size.height === void 0) {
      throw new DocxError("Custom page size needs both width and height (e.g. {width: 21, height: 29.7} in cm).", {
        code: "EPAGE"
      });
    }
    return {
      name: null,
      width: parseLengthToTwips(size.width, "cm"),
      height: parseLengthToTwips(size.height, "cm")
    };
  }
  throw new DocxError("page.size must be a size name (A4, A3, A5, B4, B5, Letter, Legal) or {width,height}.", {
    code: "EPAGE"
  });
}
function getPageSizeTwips(sectPr) {
  const pgSz = firstChild(sectPr, "w:pgSz");
  if (!pgSz) return null;
  const w = Number(attr(pgSz, "w:w") ?? 0);
  const h = Number(attr(pgSz, "w:h") ?? 0);
  if (!w || !h) return null;
  return { w, h, orient: attr(pgSz, "w:orient") || (w > h ? "landscape" : "portrait") };
}
function matchPageSizeName(w, h) {
  const min = Math.min(w, h);
  const max = Math.max(w, h);
  for (const [name, [pw, ph]] of Object.entries(PAGE_SIZES)) {
    if (Math.abs(pw - min) <= 30 && Math.abs(ph - max) <= 30) return name;
  }
  return null;
}
function applyPageSetupToSectPr(doc, sectPr, opts = {}) {
  const current = getPageSizeTwips(sectPr);
  const hasSize = opts.size !== void 0 && opts.size !== null;
  let baseW = current?.w ?? PAGE_SIZES.A4[0];
  let baseH = current?.h ?? PAGE_SIZES.A4[1];
  let currentOrient = current?.orient ?? "portrait";
  if (current && currentOrient === "landscape") {
    const tmp = baseW;
    baseW = baseH;
    baseH = tmp;
  }
  let orient = opts.orientation ?? null;
  if (hasSize) {
    const resolved = resolvePageSize(opts.size);
    baseW = resolved.width;
    baseH = resolved.height;
    if (!orient && typeof opts.size === "object") {
      orient = baseW > baseH ? "landscape" : "portrait";
      if (orient === "landscape") {
        const tmp = baseW;
        baseW = baseH;
        baseH = tmp;
      }
    }
  }
  if (!orient) orient = hasSize ? "portrait" : currentOrient;
  const pgSz = ensureChild(sectPr, "w:pgSz", ORDER.sectPr);
  const finalW = orient === "landscape" ? baseH : baseW;
  const finalH = orient === "landscape" ? baseW : baseH;
  pgSz.setAttribute("w:w", String(finalW));
  pgSz.setAttribute("w:h", String(finalH));
  if (orient === "landscape") pgSz.setAttribute("w:orient", "landscape");
  else pgSz.removeAttribute("w:orient");
  if (opts.margins && typeof opts.margins === "object") {
    const pgMar = ensureChild(sectPr, "w:pgMar", ORDER.sectPr);
    const defaults = { top: 1440, right: 1800, bottom: 1440, left: 1800, header: 851, footer: 992, gutter: 0 };
    for (const key of Object.keys(defaults)) {
      if (pgMar.hasAttribute(`w:${key}`)) defaults[key] = Number(pgMar.getAttribute(`w:${key}`));
    }
    for (const [key, raw] of Object.entries(opts.margins)) {
      if (!(key in defaults) || raw === void 0 || raw === null) continue;
      defaults[key] = key === "gutter" ? parseLengthToTwips(raw, "cm") : parseLengthToTwips(raw, "cm");
    }
    for (const [key, value] of Object.entries(defaults)) {
      pgMar.setAttribute(`w:${key}`, String(Math.round(value)));
    }
  }
  let cols = firstChild(sectPr, "w:cols");
  if (!cols) {
    cols = doc.createElement("w:cols");
    insertOrdered(sectPr, cols, ORDER.sectPr);
  }
  if (!cols.hasAttribute("w:space")) cols.setAttribute("w:space", "425");
  return sectPr;
}
function readPageSetup(sectPr) {
  if (!sectPr) return null;
  const size = getPageSizeTwips(sectPr);
  const pgMar = firstChild(sectPr, "w:pgMar");
  const margins = pgMar ? {
    top: twipsToCm(Number(attr(pgMar, "w:top") ?? 1440)),
    right: twipsToCm(Number(attr(pgMar, "w:right") ?? 1800)),
    bottom: twipsToCm(Number(attr(pgMar, "w:bottom") ?? 1440)),
    left: twipsToCm(Number(attr(pgMar, "w:left") ?? 1800)),
    header: twipsToCm(Number(attr(pgMar, "w:header") ?? 851)),
    footer: twipsToCm(Number(attr(pgMar, "w:footer") ?? 992)),
    gutter: twipsToCm(Number(attr(pgMar, "w:gutter") ?? 0))
  } : null;
  const cols = firstChild(sectPr, "w:cols");
  const typeEl = firstChild(sectPr, "w:type");
  const pgNumType = firstChild(sectPr, "w:pgNumType");
  const startAttr = pgNumType ? attr(pgNumType, "w:start") : null;
  return {
    size: size ? {
      name: matchPageSizeName(size.w, size.h),
      widthCm: twipsToCm(size.w),
      heightCm: twipsToCm(size.h),
      orientation: size.orient
    } : null,
    margins,
    columns: cols ? Number(attr(cols, "w:num") ?? 1) : 1,
    breakType: attr(typeEl, "w:val") ?? "nextPage",
    titlePage: Boolean(firstChild(sectPr, "w:titlePg")),
    pageNumbering: {
      explicit: Boolean(pgNumType),
      format: pgNumType ? attr(pgNumType, "w:fmt") ?? "decimal" : "decimal",
      start: startAttr !== null && startAttr !== void 0 && startAttr !== "" ? Number(startAttr) : null
    }
  };
}
var PAGE_NUMBER_FORMATS = [
  "decimal",
  "decimalZero",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
  "ordinal",
  "cardinalText",
  "ordinalText",
  "hex",
  "chicago",
  "ideographDigital",
  "japaneseCounting",
  "aiueo",
  "iroha",
  "decimalFullWidth",
  "decimalHalfWidth",
  "japaneseLegal",
  "japaneseDigitalTenThousand",
  "decimalEnclosedCircle",
  "decimalFullWidth2",
  "aiueoFullWidth",
  "irohaFullWidth",
  "bullet",
  "ganada",
  "chosung",
  "decimalEnclosedFullstop",
  "decimalEnclosedParen",
  "decimalEnclosedCircleChinese",
  "ideographEnclosedCircle",
  "ideographTraditional",
  "ideographZodiac",
  "ideographZodiacTraditional",
  "taiwaneseCounting",
  "ideographLegalTraditional",
  "taiwaneseCountingThousand",
  "taiwaneseDigital",
  "chineseCounting",
  "chineseLegalSimplified",
  "chineseCountingThousand",
  "koreanDigital",
  "koreanCounting",
  "koreanLegal",
  "koreanDigital2",
  "vietnameseCounting",
  "russianLower",
  "russianUpper",
  "none",
  "numberInDash",
  "hebrew1",
  "hebrew2",
  "arabicAlpha",
  "arabicAbjad",
  "hindiVowels",
  "hindiConsonants",
  "hindiNumbers",
  "hindiCounting",
  "thaiLetters",
  "thaiNumbers",
  "thaiCounting",
  "bahtText",
  "dollarText"
];
var PAGE_NUMBER_FORMAT_SET = new Set(PAGE_NUMBER_FORMATS);
function applyPageNumberingToSectPr(doc, sectPr, opts = {}) {
  const existing = firstChild(sectPr, "w:pgNumType");
  if (opts.clear === true) {
    if (existing) sectPr.removeChild(existing);
    return sectPr;
  }
  const hasStart = opts.start !== void 0;
  const hasFormat = opts.format !== void 0;
  if (!hasStart && !hasFormat) {
    throw new DocxError("Page numbering options need start, format or clear=true.", { code: "EARGS" });
  }
  let start = null;
  if (hasStart && opts.start !== null) {
    const n = Number(opts.start);
    if (!Number.isInteger(n) || n < 0 || n > 32767) {
      throw new DocxError(`Invalid page number start "${opts.start}". Use an integer between 0 and 32767 (or null to remove it).`, {
        code: "EARGS"
      });
    }
    start = n;
  }
  let format = null;
  if (hasFormat && opts.format !== null) {
    const fmt = String(opts.format);
    if (!PAGE_NUMBER_FORMAT_SET.has(fmt)) {
      throw new DocxError(
        `Invalid page number format "${fmt}". Common values: decimal, lowerRoman, upperRoman, lowerLetter, upperLetter, chineseCounting, chineseCountingThousand.`,
        { code: "EARGS" }
      );
    }
    format = fmt;
  }
  if (!existing && start === null && format === null) return sectPr;
  const pgNumType = existing ?? insertOrdered(sectPr, doc.createElement("w:pgNumType"), ORDER.sectPr);
  if (hasStart) {
    if (start === null) pgNumType.removeAttribute("w:start");
    else pgNumType.setAttribute("w:start", String(start));
  }
  if (hasFormat) {
    if (format === null) pgNumType.removeAttribute("w:fmt");
    else pgNumType.setAttribute("w:fmt", format);
  }
  if (pgNumType.attributes.length === 0) sectPr.removeChild(pgNumType);
  return sectPr;
}
function getContentWidthTwips(sectPr) {
  const size = getPageSizeTwips(sectPr);
  const pgMar = sectPr ? firstChild(sectPr, "w:pgMar") : null;
  const width = size?.w ?? PAGE_SIZES.A4[0];
  const left = Number(attr(pgMar, "w:left") ?? 1800);
  const right = Number(attr(pgMar, "w:right") ?? 1800);
  const gutter = Number(attr(pgMar, "w:gutter") ?? 0);
  return Math.max(2e3, width - left - right - gutter);
}

// src/core/ooxml/builder.js
var HIGHLIGHT_COLORS = /* @__PURE__ */ new Set([
  "yellow",
  "green",
  "cyan",
  "magenta",
  "blue",
  "red",
  "darkBlue",
  "darkCyan",
  "darkGreen",
  "darkMagenta",
  "darkRed",
  "darkYellow",
  "darkGray",
  "lightGray",
  "black",
  "white"
]);
function normalizeColor(value) {
  if (typeof value !== "string") return null;
  const c = value.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{6}$/.test(c)) return c.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(c)) return c.split("").map((ch) => ch + ch).join("").toUpperCase();
  return null;
}
function removeIfEmpty(parent, node) {
  if (!node || node.parentNode !== parent) return;
  if ((node.attributes?.length ?? 0) === 0 && childElements(node).length === 0) parent.removeChild(node);
}
function removeChildTag(parent, qname) {
  const node = firstChild(parent, qname);
  if (node) parent.removeChild(node);
}
function applyRunFormat(doc, rPr, fmt = {}) {
  const setToggle = (name, value) => {
    if (value === void 0) return;
    const existing = firstChild(rPr, `w:${name}`);
    if (value === null) {
      if (existing) rPr.removeChild(existing);
      return;
    }
    if (value === true) {
      ensureChild(rPr, `w:${name}`, ORDER.rPr);
    } else if (value === false) {
      if (existing) rPr.removeChild(existing);
      else {
        insertOrdered(rPr, el(doc, `w:${name}`, { "w:val": "0" }), ORDER.rPr);
      }
    }
  };
  setToggle("b", fmt.bold);
  setToggle("i", fmt.italic);
  setToggle("strike", fmt.strike);
  if (fmt.underline !== void 0) {
    if (fmt.underline === null) removeChildTag(rPr, "w:u");
    else {
      const node = ensureChild(rPr, "w:u", ORDER.rPr);
      if (fmt.underline === false) node.setAttribute("w:val", "none");
      else if (typeof fmt.underline === "string") node.setAttribute("w:val", fmt.underline);
      else node.setAttribute("w:val", "single");
    }
  }
  if (fmt.color !== void 0) {
    if (fmt.color === null) removeChildTag(rPr, "w:color");
    else {
      const color = normalizeColor(fmt.color);
      if (!color) throw new DocxError(`Invalid color "${fmt.color}". Use a hex value like "FF0000".`, { code: "ECOLOR" });
      ensureChild(rPr, "w:color", ORDER.rPr).setAttribute("w:val", color);
    }
  }
  if (fmt.highlight !== void 0) {
    if (fmt.highlight === null) removeChildTag(rPr, "w:highlight");
    else {
      const node = ensureChild(rPr, "w:highlight", ORDER.rPr);
      if (!HIGHLIGHT_COLORS.has(fmt.highlight)) {
        throw new DocxError(`Invalid highlight color "${fmt.highlight}".`, { code: "ECOLOR" });
      }
      node.setAttribute("w:val", fmt.highlight);
    }
  }
  if (fmt.size !== void 0) {
    if (fmt.size === null) {
      removeChildTag(rPr, "w:sz");
      removeChildTag(rPr, "w:szCs");
    } else {
      const halfPoints = Math.round(Number(fmt.size) * 2);
      if (!Number.isFinite(halfPoints) || halfPoints <= 0) throw new DocxError(`Invalid font size "${fmt.size}".`, { code: "EFONT" });
      ensureChild(rPr, "w:sz", ORDER.rPr).setAttribute("w:val", String(halfPoints));
      ensureChild(rPr, "w:szCs", ORDER.rPr).setAttribute("w:val", String(halfPoints));
    }
  }
  if (fmt.font !== void 0) {
    if (fmt.font === null) {
      removeChildTag(rPr, "w:rFonts");
    } else {
      const rFonts = ensureChild(rPr, "w:rFonts", ORDER.rPr);
      if (typeof fmt.font === "string") {
        rFonts.setAttribute("w:ascii", fmt.font);
        rFonts.setAttribute("w:hAnsi", fmt.font);
        rFonts.setAttribute("w:eastAsia", fmt.font);
        rFonts.setAttribute("w:cs", fmt.font);
      } else if (fmt.font && typeof fmt.font === "object") {
        for (const key of ["ascii", "hAnsi", "eastAsia", "cs"]) {
          if (fmt.font[key] === void 0) continue;
          if (fmt.font[key] === null) rFonts.removeAttribute(`w:${key}`);
          else rFonts.setAttribute(`w:${key}`, fmt.font[key]);
        }
      }
      removeIfEmpty(rPr, rFonts);
    }
  }
  if (fmt.superscript === null) removeChildTag(rPr, "w:vertAlign");
  else if (fmt.superscript === true) ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", "superscript");
  if (fmt.subscript === null) removeChildTag(rPr, "w:vertAlign");
  else if (fmt.subscript === true) ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", "subscript");
  if (fmt.vertAlign !== void 0) {
    if (fmt.vertAlign === null || fmt.vertAlign === false) {
      removeChildTag(rPr, "w:vertAlign");
    } else {
      ensureChild(rPr, "w:vertAlign", ORDER.rPr).setAttribute("w:val", String(fmt.vertAlign));
    }
  }
  if (fmt.shading !== void 0) {
    if (fmt.shading === null || fmt.shading === false) removeChildTag(rPr, "w:shd");
    else if (fmt.shading) {
      const shd = ensureChild(rPr, "w:shd", ORDER.rPr);
      shd.setAttribute("w:val", "clear");
      shd.setAttribute("w:color", "auto");
      shd.setAttribute("w:fill", normalizeColor(fmt.shading) ?? "F2F2F2");
    }
  }
  if (fmt.style !== void 0) {
    if (fmt.style === null) removeChildTag(rPr, "w:rStyle");
    else ensureChild(rPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", fmt.style);
  }
  return rPr;
}
function makeRun(doc, text, fmt = {}, opts = {}) {
  const r = doc.createElement("w:r");
  const fmtEntries = Object.entries(fmt).filter(([, v]) => v !== void 0 && v !== null);
  if (fmtEntries.length > 0) {
    const rPr = insertOrdered(r, doc.createElement("w:rPr"), []);
    applyRunFormat(doc, rPr, fmt);
  }
  appendRunContent(doc, r, String(text));
  return r;
}
function appendRunContent(doc, r, text) {
  const parts = String(text).split(/(\n|\t)/);
  for (const part of parts) {
    if (part === "\n") r.appendChild(doc.createElement("w:br"));
    else if (part === "	") r.appendChild(doc.createElement("w:tab"));
    else if (part.length > 0) {
      const t = doc.createElement("w:t");
      if (/^\s|\s$/.test(part) || part.includes("  ")) t.setAttribute("xml:space", "preserve");
      t.appendChild(doc.createTextNode(part));
      r.appendChild(t);
    }
  }
}
function makeFieldRuns(doc, instr, placeholder = "1", fmt = {}) {
  const runs = [];
  const runWith = (build) => {
    const r = doc.createElement("w:r");
    if (Object.keys(fmt).length > 0) {
      const rPr = insertOrdered(r, doc.createElement("w:rPr"), []);
      applyRunFormat(doc, rPr, fmt);
    }
    build(r);
    runs.push(r);
  };
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "begin" })));
  runWith((r) => {
    const instrText = el(doc, "w:instrText", { "xml:space": "preserve" });
    instrText.appendChild(doc.createTextNode(` ${instr} `));
    r.appendChild(instrText);
  });
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "separate" })));
  runWith((r) => appendRunContent(doc, r, placeholder));
  runWith((r) => r.appendChild(el(doc, "w:fldChar", { "w:fldCharType": "end" })));
  return runs;
}
function makePageBreakRun(doc) {
  return el(doc, "w:r", null, el(doc, "w:br", { "w:type": "page" }));
}
var ALIGN_MAP = {
  left: "left",
  center: "center",
  right: "right",
  justify: "both",
  both: "both",
  distribute: "distribute"
};
function applyParagraphProps(doc, pPr, opts = {}) {
  if (opts.style !== void 0) {
    if (opts.style === null || opts.style === false) removeChildTag(pPr, "w:pStyle");
    else ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", String(opts.style));
  }
  const setParagraphToggle = (tag, value) => {
    if (value === void 0) return;
    const existing = firstChild(pPr, tag);
    if (value === null || value === false) {
      if (existing) pPr.removeChild(existing);
    } else if (value) {
      ensureChild(pPr, tag, ORDER.pPr);
    }
  };
  setParagraphToggle("w:keepNext", opts.keepNext);
  setParagraphToggle("w:keepLines", opts.keepLines);
  setParagraphToggle("w:pageBreakBefore", opts.pageBreakBefore);
  if (opts.numPr !== void 0) {
    if (opts.numPr === null || opts.numPr === false) removeChildTag(pPr, "w:numPr");
    else if (opts.numPr && typeof opts.numPr === "object") {
      const numPr = ensureChild(pPr, "w:numPr", ORDER.pPr);
      for (const c of childElements(numPr)) numPr.removeChild(c);
      numPr.appendChild(el(doc, "w:ilvl", { "w:val": String(opts.numPr.level ?? 0) }));
      numPr.appendChild(el(doc, "w:numId", { "w:val": String(opts.numPr.numId) }));
    }
  }
  if (opts.borderBottom !== void 0) {
    if (opts.borderBottom === null || opts.borderBottom === false) {
      const pBdr = firstChild(pPr, "w:pBdr");
      const bottom = pBdr ? firstChild(pBdr, "w:bottom") : null;
      if (bottom) pBdr.removeChild(bottom);
      if (pBdr) removeIfEmpty(pPr, pBdr);
    } else if (opts.borderBottom) {
      const pBdr = ensureChild(pPr, "w:pBdr", ORDER.pPr);
      const old = firstChild(pBdr, "w:bottom");
      if (old) pBdr.removeChild(old);
      const b = opts.borderBottom;
      pBdr.appendChild(
        el(doc, "w:bottom", {
          "w:val": b.val ?? "single",
          "w:sz": String(b.sz ?? 6),
          "w:space": String(b.space ?? 1),
          "w:color": b.color ?? "auto"
        })
      );
      const top = firstChild(pBdr, "w:top");
      if (top) pBdr.insertBefore(top, firstChild(pBdr, "w:left") ?? pBdr.firstChild);
    }
  }
  if (opts.shading !== void 0) {
    if (opts.shading === null || opts.shading === false) removeChildTag(pPr, "w:shd");
    else if (opts.shading) {
      const shd = ensureChild(pPr, "w:shd", ORDER.pPr);
      shd.setAttribute("w:val", "clear");
      shd.setAttribute("w:color", "auto");
      shd.setAttribute("w:fill", String(opts.shading).replace(/^#/, "").toUpperCase());
    }
  }
  if (opts.spacing !== void 0) {
    if (opts.spacing === null || opts.spacing === false) {
      removeChildTag(pPr, "w:spacing");
    } else if (opts.spacing && typeof opts.spacing === "object") {
      const spacing = ensureChild(pPr, "w:spacing", ORDER.pPr);
      const s = opts.spacing;
      const setAttr = (name, value, transform) => {
        if (value === void 0) return;
        if (value === null) spacing.removeAttribute(`w:${name}`);
        else spacing.setAttribute(`w:${name}`, transform(value));
      };
      setAttr("before", s.before, (v) => String(Math.round(Number(v) * 20)));
      setAttr("after", s.after, (v) => String(Math.round(Number(v) * 20)));
      setAttr("beforeLines", s.beforeLines, (v) => String(Math.round(Number(v) * 100)));
      setAttr("afterLines", s.afterLines, (v) => String(Math.round(Number(v) * 100)));
      if (s.line !== void 0) {
        if (s.line === null) {
          spacing.removeAttribute("w:line");
          spacing.removeAttribute("w:lineRule");
        } else {
          spacing.setAttribute("w:line", String(Math.round(Number(s.line) * 240)));
          if (s.lineRule === null) spacing.removeAttribute("w:lineRule");
          else spacing.setAttribute("w:lineRule", s.lineRule ?? "auto");
        }
      } else if (s.lineRule !== void 0) {
        if (s.lineRule === null) spacing.removeAttribute("w:lineRule");
        else spacing.setAttribute("w:lineRule", String(s.lineRule));
      }
      if (s.linePt !== void 0) {
        if (s.linePt === null) {
          spacing.removeAttribute("w:line");
          spacing.removeAttribute("w:lineRule");
        } else {
          spacing.setAttribute("w:line", String(Math.round(Number(s.linePt) * 20)));
          spacing.setAttribute("w:lineRule", "exact");
        }
      }
      removeIfEmpty(pPr, spacing);
    }
  }
  if (opts.indent !== void 0) {
    if (opts.indent === null || opts.indent === false) {
      removeChildTag(pPr, "w:ind");
    } else if (opts.indent && typeof opts.indent === "object") {
      const ind = ensureChild(pPr, "w:ind", ORDER.pPr);
      const i = opts.indent;
      const setLen = (key, value) => {
        if (value === void 0) return;
        if (value === null) {
          ind.removeAttribute(`w:${key}`);
          return;
        }
        ind.setAttribute(`w:${key}`, String(parseLengthToTwips(value, "cm")));
      };
      setLen("left", i.left);
      setLen("right", i.right);
      if (i.firstLine !== void 0) {
        if (i.firstLine === null) ind.removeAttribute("w:firstLine");
        else {
          setLen("firstLine", i.firstLine);
          ind.removeAttribute("w:hanging");
        }
      }
      if (i.hanging !== void 0) {
        if (i.hanging === null) ind.removeAttribute("w:hanging");
        else {
          setLen("hanging", i.hanging);
          ind.removeAttribute("w:firstLine");
        }
      }
      removeIfEmpty(pPr, ind);
    }
  }
  if (opts.align !== void 0) {
    if (opts.align === null || opts.align === false) {
      removeChildTag(pPr, "w:jc");
    } else {
      const mapped = ALIGN_MAP[String(opts.align).toLowerCase()];
      if (!mapped) throw new DocxError(`Invalid alignment "${opts.align}". Use left, center, right, justify.`, { code: "EALIGN" });
      ensureChild(pPr, "w:jc", ORDER.pPr).setAttribute("w:val", mapped);
    }
  }
  if (opts.outlineLevel !== void 0) {
    if (opts.outlineLevel === null) {
      removeChildTag(pPr, "w:outlineLvl");
    } else {
      const level = Number(opts.outlineLevel);
      if (!Number.isInteger(level) || level < 0 || level > 8) {
        throw new DocxError(`Invalid outlineLevel "${opts.outlineLevel}". Use an integer 0-8 (0 = Heading 1).`, { code: "EARGS" });
      }
      ensureChild(pPr, "w:outlineLvl", ORDER.pPr).setAttribute("w:val", String(level));
    }
  }
  return pPr;
}
function makeParagraph(doc, opts = {}, runs = []) {
  const p = doc.createElement("w:p");
  const hasProps = opts.style || opts.align || opts.spacing || opts.indent || opts.numPr || opts.pageBreakBefore !== void 0 || opts.keepNext !== void 0 || opts.keepLines !== void 0 || opts.borderBottom || opts.shading || opts.outlineLevel !== void 0 || opts.sectPr || opts.paragraphMarkFormat;
  if (hasProps) {
    const pPr = insertOrdered(p, doc.createElement("w:pPr"), []);
    if (opts.paragraphMarkFormat) {
      const rPr = ensureChild(pPr, "w:rPr", ORDER.pPr);
      applyRunFormat(doc, rPr, opts.paragraphMarkFormat);
    }
    applyParagraphProps(doc, pPr, opts);
    if (opts.sectPr) {
      insertOrdered(pPr, opts.sectPr, ORDER.pPr);
    }
  }
  for (const run of runs) {
    if (run) p.appendChild(run);
  }
  return p;
}
function makeSectionBreakParagraph(doc, sectPr) {
  const p = doc.createElement("w:p");
  const pPr = insertOrdered(p, doc.createElement("w:pPr"), []);
  insertOrdered(pPr, sectPr, ORDER.pPr);
  return p;
}
function makeHyperlink(doc, pkg, partPath, target, runs) {
  if (target.anchor) {
    const link2 = el(doc, "w:hyperlink", { "w:anchor": target.anchor, "w:history": "1" });
    for (const r of runs) link2.appendChild(r);
    return link2;
  }
  const href = target.href || "";
  const rId = pkg.ensureRelSync(partPath, { type: REL.hyperlink, target: href, targetMode: "External" });
  const link = el(doc, "w:hyperlink", { "r:id": rId, "w:history": "1" });
  for (const r of runs) link.appendChild(r);
  return link;
}
function readImageDimensions(buffer) {
  if (!buffer || buffer.length < 16) return null;
  try {
    if (buffer.length > 24 && buffer[0] === 137 && buffer[1] === 80 && buffer[2] === 78 && buffer[3] === 71) {
      return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
    }
    if (buffer[0] === 71 && buffer[1] === 73 && buffer[2] === 70) {
      return { width: buffer.readUInt16LE(6), height: buffer.readUInt16LE(8) };
    }
    if (buffer[0] === 66 && buffer[1] === 77) {
      return { width: Math.abs(buffer.readInt32LE(18)), height: Math.abs(buffer.readInt32LE(22)) };
    }
    if (buffer[0] === 255 && buffer[1] === 216) {
      let offset = 2;
      while (offset + 9 < buffer.length) {
        if (buffer[offset] !== 255) {
          offset += 1;
          continue;
        }
        const marker = buffer[offset + 1];
        if (marker === 216 || marker === 1 || marker >= 208 && marker <= 215) {
          offset += 2;
          continue;
        }
        const len = buffer.readUInt16BE(offset + 2);
        const isSOF = marker >= 192 && marker <= 207 && marker !== 196 && marker !== 200 && marker !== 204;
        if (isSOF) {
          return { width: buffer.readUInt16BE(offset + 7), height: buffer.readUInt16BE(offset + 5) };
        }
        offset += 2 + len;
      }
    }
    if (buffer.toString("ascii", 0, 4) === "RIFF" && buffer.toString("ascii", 8, 12) === "WEBP") {
      const chunk = buffer.toString("ascii", 12, 16);
      if (chunk === "VP8X") {
        const w = 1 + (buffer[24] | buffer[25] << 8 | buffer[26] << 16);
        const h = 1 + (buffer[27] | buffer[28] << 8 | buffer[29] << 16);
        return { width: w, height: h };
      }
      if (chunk === "VP8 ") {
        return { width: buffer.readUInt16LE(26) & 16383, height: buffer.readUInt16LE(28) & 16383 };
      }
      if (chunk === "VP8L") {
        const b = buffer.readUInt32LE(21);
        return { width: (b & 16383) + 1, height: (b >> 14 & 16383) + 1 };
      }
    }
  } catch {
    return null;
  }
  return null;
}
function nextDocPrId(doc) {
  let max = 0;
  for (const node of descendants(doc.documentElement, "wp:docPr")) {
    const id = Number(attr(node, "id") ?? 0);
    if (Number.isFinite(id)) max = Math.max(max, id);
  }
  return max + 1;
}
function makeImageRun(pkg, doc, partPath, options) {
  const media = pkg.addMedia(options.buffer, options.ext);
  const dims = readImageDimensions(options.buffer);
  const naturalW = dims?.width ?? 300;
  const naturalH = dims?.height ?? 200;
  const maxWidthCm = options.maxWidthTwips ? Number((options.maxWidthTwips / (1440 / 2.54)).toFixed(2)) : 14;
  let widthCm = options.widthCm;
  let heightCm = options.heightCm;
  if (widthCm === void 0 && heightCm === void 0) {
    widthCm = Math.min(naturalW / 96 * 2.54, maxWidthCm);
    heightCm = widthCm * naturalH / naturalW;
  } else if (widthCm !== void 0 && heightCm === void 0) {
    heightCm = widthCm * naturalH / naturalW;
  } else if (heightCm === void 0 && widthCm !== void 0) {
    heightCm = widthCm * naturalH / naturalW;
  } else if (widthCm === void 0 && heightCm !== void 0) {
    widthCm = heightCm * naturalW / naturalH;
  }
  const cx = cmToEmu(widthCm);
  const cy = cmToEmu(heightCm);
  const target = `media/${media.path.split("/").pop()}`;
  const rId = pkg.ensureRelSync(partPath, { type: REL.image, target });
  const docPrId = nextDocPrId(doc);
  const name = options.name || `Picture ${docPrId}`;
  const descr = options.alt ? String(options.alt) : "";
  const drawingXml = `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${docPrId}" name="${escapeXmlAttr(name)}" descr="${escapeXmlAttr(descr)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXmlAttr(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  const parsed = parseXmlFragment(doc, drawingXml);
  const r = doc.createElement("w:r");
  const rPr = insertOrdered(r, doc.createElement("w:rPr"), []);
  rPr.appendChild(doc.createElement("w:noProof"));
  for (const child of childElements(parsed)) r.appendChild(child);
  return r;
}
function escapeXmlAttr(value) {
  return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function parseXmlFragment(doc, fragmentXml) {
  const wrapped = `<root xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}" xmlns:m="${NS.m}" xmlns:v="${NS.v}" xmlns:o="${NS.o}" xmlns:w10="${NS.w10}" xmlns:mc="${NS.mc}" xmlns:w14="${NS.w14}" xmlns:w15="${NS.w15}">${fragmentXml}</root>`;
  const parsed = parseXmlString(wrapped);
  const root = parsed.documentElement;
  const frag = doc.createDocumentFragment();
  for (const child of childElements(root)) frag.appendChild(doc.importNode(child, true));
  return frag;
}
function parseXmlString(xml) {
  return parseXml(xml, "fragment");
}
function makeTable(doc, opts) {
  const rows = opts.rows ?? [];
  const colCount = opts.columns ?? Math.max(0, ...rows.map((r) => r.length));
  const totalWidth = opts.totalWidthTwips ?? 9e3;
  const colWidths = opts.colWidthsTwips && opts.colWidthsTwips.length ? opts.colWidthsTwips : Array.from({ length: colCount }, () => Math.floor(totalWidth / Math.max(1, colCount)));
  const tbl = doc.createElement("w:tbl");
  const tblPr = insertOrdered(tbl, doc.createElement("w:tblPr"), []);
  ensureChild(tblPr, "w:tblStyle", ORDER.tblPr).setAttribute("w:val", opts.style || "TableGrid");
  const tblW = ensureChild(tblPr, "w:tblW", ORDER.tblPr);
  tblW.setAttribute("w:w", "0");
  tblW.setAttribute("w:type", "auto");
  if (opts.align) {
    const mapped = ALIGN_MAP[String(opts.align).toLowerCase()];
    if (mapped) ensureChild(tblPr, "w:jc", ORDER.tblPr).setAttribute("w:val", mapped);
  }
  if (opts.borders !== false) {
    const borders = ensureChild(tblPr, "w:tblBorders", ORDER.tblPr);
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      borders.appendChild(
        el(doc, `w:${side}`, {
          "w:val": "single",
          "w:sz": String(opts.borderSize ?? 4),
          "w:space": "0",
          "w:color": opts.borderColor ?? "auto"
        })
      );
    }
  }
  ensureChild(tblPr, "w:tblLayout", ORDER.tblPr).setAttribute("w:type", "fixed");
  const mar = ensureChild(tblPr, "w:tblCellMar", ORDER.tblPr);
  for (const [side, w] of [
    ["top", 40],
    ["left", 100],
    ["bottom", 40],
    ["right", 100]
  ]) {
    mar.appendChild(el(doc, `w:${side}`, { "w:w": String(w), "w:type": "dxa" }));
  }
  ensureChild(tblPr, "w:tblLook", ORDER.tblPr).setAttribute("w:val", "04A0");
  const grid = doc.createElement("w:tblGrid");
  for (const w of colWidths) grid.appendChild(el(doc, "w:gridCol", { "w:w": String(w) }));
  tbl.appendChild(grid);
  rows.forEach((row, rowIndex) => {
    const tr = doc.createElement("w:tr");
    const trPr = insertOrdered(tr, doc.createElement("w:trPr"), []);
    if (rowIndex === 0 && opts.header) trPr.appendChild(doc.createElement("w:tblHeader"));
    row.forEach((cell, colIndex) => {
      const tc = doc.createElement("w:tc");
      const tcPr = insertOrdered(tc, doc.createElement("w:tcPr"), []);
      const width = colWidths[colIndex] ?? colWidths[colWidths.length - 1] ?? 2e3;
      const tcW = ensureChild(tcPr, "w:tcW", ORDER.tcPr);
      tcW.setAttribute("w:w", String(width));
      tcW.setAttribute("w:type", "dxa");
      if (rowIndex === 0 && opts.header && opts.headerShading !== false) {
        const shd = ensureChild(tcPr, "w:shd", ORDER.tcPr);
        shd.setAttribute("w:val", "clear");
        shd.setAttribute("w:color", "auto");
        shd.setAttribute("w:fill", "E8EDF5");
      }
      if (cell && cell.gridSpan > 1) {
        ensureChild(tcPr, "w:gridSpan", ORDER.tcPr).setAttribute("w:val", String(cell.gridSpan));
      }
      if (cell && cell.vMerge) {
        const vMerge = ensureChild(tcPr, "w:vMerge", ORDER.tcPr);
        if (cell.vMerge === "restart") vMerge.setAttribute("w:val", "restart");
        else vMerge.removeAttribute("w:val");
      }
      ensureChild(tcPr, "w:vAlign", ORDER.tcPr).setAttribute("w:val", "center");
      const paragraphs = cell && Array.isArray(cell.paragraphs) && cell.paragraphs.length ? cell.paragraphs : [makeParagraph(doc, { spacing: { before: 0, after: 0, line: 1.15 } }, [makeRun(doc, "")])];
      for (const p of paragraphs) tc.appendChild(p);
      tr.appendChild(tc);
    });
    tbl.appendChild(tr);
  });
  return tbl;
}
function makeCellParagraph(doc, runs, opts = {}) {
  return makeParagraph(
    doc,
    {
      spacing: { before: 1, after: 1, line: 1.15 },
      align: opts.align,
      paragraphMarkFormat: opts.header ? { bold: true } : void 0
    },
    runs
  );
}

// src/core/document.js
var BLOCK_TAGS = /* @__PURE__ */ new Set(["w:p", "w:tbl", "w:sdt"]);
function createDefaultSectPr(doc) {
  const frag = parseXmlFragment(
    doc,
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>`
  );
  return frag.firstChild;
}
var DocumentModel = class _DocumentModel {
  /**
   * @param {DocxPackage} pkg
   * @param {string | null} filePath
   */
  constructor(pkg, filePath = null) {
    this.pkg = pkg;
    this.filePath = filePath;
  }
  static async load(filePath) {
    const pkg = await DocxPackage.load(filePath);
    return new _DocumentModel(pkg, filePath);
  }
  static async fromPackage(pkg, filePath = null) {
    return new _DocumentModel(pkg, filePath);
  }
  get doc() {
    return this.pkg.xml("word/document.xml");
  }
  get body() {
    return firstChild(this.doc.documentElement, "w:body");
  }
  /** Body-level blocks in document order (paragraphs, tables, sdt). */
  blocks() {
    return childElements(this.body).filter((c) => BLOCK_TAGS.has(c.tagName));
  }
  blockCount() {
    return this.blocks().length;
  }
  bodySectPr() {
    return firstChild(this.body, "w:sectPr");
  }
  ensureBodySectPr() {
    let sectPr = this.bodySectPr();
    if (!sectPr) {
      sectPr = createDefaultSectPr(this.doc);
      this.body.appendChild(sectPr);
    }
    return sectPr;
  }
  /**
   * Resolve a 1-based block index or "end"/undefined.
   * @returns {Element | null} reference element to insert before (null = append before sectPr)
   */
  resolveInsertRef(index) {
    if (index === void 0 || index === null || index === "end" || index === -1) return null;
    return this.blockAt(index);
  }
  blockAt(index) {
    if (typeof index === "string" && /^\d+$/.test(index)) index = Number(index);
    if (!Number.isInteger(index)) throw new DocxError(`Block index must be a positive integer (got ${JSON.stringify(index)}).`, { code: "EINDEX" });
    const blocks = this.blocks();
    if (index < 1 || index > blocks.length) {
      throw new DocxError(`Block index ${index} is out of range (document has ${blocks.length} blocks, 1-based).`, {
        code: "EINDEX",
        hint: blocks.length ? `Use docx_read to list block numbers 1..${blocks.length}.` : "The document body is empty; omit index to append."
      });
    }
    return blocks[index - 1];
  }
  /**
   * Insert block elements before block `index` (1-based), or append at the end.
   * @param {Element[]} elements
   * @param {number | "end" | null | undefined} [index]
   * @returns {number} 1-based index of the first inserted block
   */
  insertElements(elements, index) {
    const blocks = this.blocks();
    const atEnd = index === void 0 || index === null || index === "end" || index === -1;
    let ref;
    let position;
    if (atEnd) {
      ref = this.bodySectPr();
      position = blocks.length;
    } else {
      const target = this.blockAt(index);
      ref = target;
      position = blocks.indexOf(target);
    }
    for (const node of elements) {
      if (ref) this.body.insertBefore(node, ref);
      else this.body.appendChild(node);
    }
    return position + 1;
  }
  /** Remove `count` blocks starting at 1-based `index`. Returns removed count. */
  removeBlocks(index, count = 1) {
    const blocks = this.blocks();
    if (!Number.isInteger(index) || index < 1 || index > blocks.length) {
      throw new DocxError(`Block index ${index} is out of range (document has ${blocks.length} blocks).`, { code: "EINDEX" });
    }
    const n = Math.max(1, Math.floor(Number(count) || 1));
    const targets = blocks.slice(index - 1, index - 1 + n);
    for (const t of targets) this.body.removeChild(t);
    return targets.length;
  }
  /**
   * Sections in document order. Each entry has the sectPr, the paragraph that
   * ends the section (null for the final body-level section) and block ranges.
   */
  sections() {
    const result = [];
    const blocks = this.blocks();
    let start = 1;
    blocks.forEach((block, i) => {
      if (block.tagName === "w:p") {
        const pPr = firstChild(block, "w:pPr");
        const sectPr = pPr ? firstChild(pPr, "w:sectPr") : null;
        if (sectPr) {
          result.push({ index: result.length + 1, sectPr, paragraph: block, startBlock: start, endBlock: i + 1, isFinal: false });
          start = i + 2;
        }
      }
    });
    const finalSectPr = this.bodySectPr();
    if (finalSectPr || result.length === 0) {
      const sp = finalSectPr ?? this.ensureBodySectPr();
      result.push({ index: result.length + 1, sectPr: sp, paragraph: null, startBlock: start, endBlock: blocks.length, isFinal: true });
    }
    return result;
  }
  /** Resolve section selector ("all" | 1-based index | undefined → last section). */
  resolveSections(selector, { defaultAll = true } = {}) {
    const sections = this.sections();
    if (selector === void 0 || selector === null || selector === "all") {
      return defaultAll ? sections : [sections[sections.length - 1]];
    }
    if (selector === "last") return [sections[sections.length - 1]];
    const idx = Number(selector);
    if (!Number.isInteger(idx) || idx < 1 || idx > sections.length) {
      throw new DocxError(`Section ${JSON.stringify(selector)} is out of range (document has ${sections.length} section(s)).`, {
        code: "EINDEX"
      });
    }
    return [sections[idx - 1]];
  }
  nextBookmarkId() {
    let max = 0;
    for (const node of Array.from(this.doc.documentElement.getElementsByTagName("w:bookmarkStart"))) {
      max = Math.max(max, Number(node.getAttribute("w:id") ?? 0));
    }
    return max + 1;
  }
  nextRevisionId() {
    let max = 0;
    for (const tag of ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange", "w:tblPrChange", "w:tcPrChange", "w:trPrChange", "w:sectPrChange"]) {
      for (const node of Array.from(this.doc.documentElement.getElementsByTagName(tag))) {
        max = Math.max(max, Number(node.getAttribute("w:id") ?? 0));
      }
    }
    return max + 1;
  }
  nextDocPrId() {
    let max = 0;
    for (const node of Array.from(this.doc.documentElement.getElementsByTagName("wp:docPr"))) {
      max = Math.max(max, Number(node.getAttribute("id") ?? 0));
    }
    return max + 1;
  }
};

// src/core/template.js
var XMLNS_W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`;
var XMLNS_WR = `${XMLNS_W} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
var XMLNS_EXTRA = `${XMLNS_WR} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"`;
var DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
function contentTypesXml() {
  return DECL + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="${CT.rels}"/><Default Extension="xml" ContentType="${CT.xml}"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="webp" ContentType="image/webp"/><Override PartName="/word/document.xml" ContentType="${CT.document}"/><Override PartName="/word/styles.xml" ContentType="${CT.styles}"/><Override PartName="/word/settings.xml" ContentType="${CT.settings}"/><Override PartName="/word/numbering.xml" ContentType="${CT.numbering}"/><Override PartName="/word/fontTable.xml" ContentType="${CT.fontTable}"/><Override PartName="/docProps/core.xml" ContentType="${CT.core}"/><Override PartName="/docProps/app.xml" ContentType="${CT.app}"/></Types>`;
}
function rootRelsXml() {
  return DECL + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`;
}
function documentRelsXml() {
  return DECL + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>`;
}
function coreXml(date) {
  return DECL + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title></dc:title><dc:creator>opencode-docx-editor</dc:creator><cp:lastModifiedBy>opencode-docx-editor</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${date}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${date}</dcterms:modified></cp:coreProperties>`;
}
function appXml() {
  return DECL + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>opencode-docx-editor</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>1.0</AppVersion></Properties>`;
}
function documentXml() {
  return DECL + `<w:document ${XMLNS_EXTRA}><w:body><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr></w:body></w:document>`;
}
function settingsXml() {
  return DECL + `<w:settings ${XMLNS_W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/><w:characterSpacingControl w:val="compressPunctuation"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/><w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat><w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/><w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>`;
}
function fontTableXml() {
  const fonts = [
    ["Calibri", "swiss", "variable", "00"],
    ["\u5B8B\u4F53", "auto", "variable", "86", "SimSun"],
    ["\u9ED1\u4F53", "modern", "fixed", "86", "SimHei"],
    ["\u5FAE\u8F6F\u96C5\u9ED1", "swiss", "variable", "86", "Microsoft YaHei"],
    ["\u6977\u4F53", "modern", "fixed", "86", "KaiTi"],
    ["\u4EFF\u5B8B", "modern", "fixed", "86", "FangSong"],
    ["Times New Roman", "roman", "variable", "00"],
    ["Consolas", "modern", "fixed", "00"],
    ["Arial", "swiss", "variable", "00"],
    ["Cambria Math", "roman", "variable", "00"]
  ].map(([name, family, pitch, charset, alt]) => {
    const altEl = alt ? `<w:altName w:val="${alt}"/>` : "";
    return `<w:font w:name="${name}">${altEl}<w:charset w:val="${charset}"/><w:family w:val="${family}"/><w:pitch w:val="${pitch}"/></w:font>`;
  }).join("");
  return `${DECL}<w:fonts ${XMLNS_W}>${fonts}</w:fonts>`;
}
function headingStyle(level, { size, color, before, after, italic = false }) {
  const id = `Heading${level}`;
  const rpr = `<w:rPr><w:b/><w:bCs/>${italic ? "<w:i/><w:iCs/>" : ""}<w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`;
  return `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>${rpr}</w:style>`;
}
function stylesXml() {
  const headings = [
    [1, { size: 32, color: "1F3864", before: 340, after: 160 }],
    [2, { size: 28, color: "2F5496", before: 260, after: 120 }],
    [3, { size: 26, color: "2F5496", before: 240, after: 100 }],
    [4, { size: 24, color: "2F5496", before: 220, after: 80 }],
    [5, { size: 22, color: "2F5496", before: 200, after: 60 }],
    [6, { size: 22, color: "595959", before: 180, after: 60, italic: true }]
  ].map(([level, opts]) => headingStyle(level, opts)).join("");
  return DECL + `<w:styles ${XMLNS_W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="\u5B8B\u4F53" w:hAnsi="Calibri" w:cs="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:style><w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style><w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` + headings + `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:before="240" w:after="160"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="11"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="200"/><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="44546A"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="A5B4CB"/></w:pBdr><w:spacing w:before="120" w:after="120"/><w:ind w:left="420" w:right="420"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="60"/></w:pPr></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style><w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="35"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="44546A"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="60"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="60"/><w:ind w:left="220"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="60"/><w:ind w:left="440"/></w:pPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style></w:styles>`;
}
function bulletLevel(level) {
  const bullets = ["\u2022", "\u25CB", "\u25AA"];
  const char = bullets[level % bullets.length];
  const left = 720 * (level + 1);
  return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${char}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`;
}
function decimalLevel(level) {
  const left = 720 * (level + 1);
  const text = `%${level + 1}.`;
  return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:hint="default"/></w:rPr></w:lvl>`;
}
function numberingXml() {
  const bullets = Array.from({ length: 9 }, (_, i) => bulletLevel(i)).join("");
  const decimals = Array.from({ length: 9 }, (_, i) => decimalLevel(i)).join("");
  return DECL + `<w:numbering ${XMLNS_W}><w:abstractNum w:abstractNumId="0"><w:nsid w:val="1A2B3C4D"/><w:multiLevelType w:val="hybridMultilevel"/><w:tmpl w:val="6F1A2B3C"/>${bullets}</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:nsid w:val="2B3C4D5E"/><w:multiLevelType w:val="hybridMultilevel"/><w:tmpl w:val="7A2B3C4D"/>${decimals}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
}
async function createBlankPackage({ page, title, author } = {}) {
  const now = (/* @__PURE__ */ new Date()).toISOString().replace(/\.\d{3}Z$/, "Z");
  const pkg = DocxPackage.fromParts({
    "[Content_Types].xml": contentTypesXml(),
    "_rels/.rels": rootRelsXml(),
    "docProps/core.xml": coreXml(now),
    "docProps/app.xml": appXml(),
    "word/document.xml": documentXml(),
    "word/_rels/document.xml.rels": documentRelsXml(),
    "word/styles.xml": stylesXml(),
    "word/settings.xml": settingsXml(),
    "word/numbering.xml": numberingXml(),
    "word/fontTable.xml": fontTableXml()
  });
  if (page && typeof page === "object") {
    const doc = pkg.xml("word/document.xml");
    const sectPr = firstDescendant(doc.documentElement, "w:sectPr");
    if (sectPr) applyPageSetupToSectPr(doc, sectPr, page);
  }
  if (typeof title === "string" || typeof author === "string") {
    const core = pkg.xml("docProps/core.xml");
    const setText = (qname, value) => {
      if (typeof value !== "string") return;
      const node = core.getElementsByTagName(qname)[0];
      if (node) node.textContent = value;
    };
    setText("dc:title", title);
    setText("dc:creator", author);
    setText("cp:lastModifiedBy", author);
  }
  return pkg;
}

// src/core/markdown.js
var CJK_RE = /[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]/;
var ESCAPABLE = new Set(Array.from("\\`*_{}[]()#+-.!~>|$<"));
var PAGE_BREAK_MARKERS = /* @__PURE__ */ new Set(["\\pagebreak", "\\newpage", "<!-- pagebreak -->", "<!--pagebreak-->", "<<<pagebreak>>>"]);
var TOC_MARKERS = /* @__PURE__ */ new Set(["[toc]", "[[toc]]", "{{toc}}", "[\u76EE\u5F55]", "[[\u76EE\u5F55]]"]);
function isCjk(ch) {
  return !!ch && CJK_RE.test(ch);
}
function joinLines(lines) {
  let out = "";
  let prevHard = false;
  lines.forEach((raw, index) => {
    let line = raw;
    let hard = false;
    if (/ {2,}$/.test(line)) {
      hard = true;
      line = line.replace(/ {2,}$/, "");
    } else if (/\\$/.test(line) && !/\\\\$/.test(line)) {
      hard = true;
      line = line.slice(0, -1);
    }
    if (index === 0) {
      out = line;
    } else if (prevHard) {
      out += "\0" + line;
    } else {
      const a = out.slice(-1);
      const b = line.charAt(0);
      out += isCjk(a) && isCjk(b) ? line : ` ${line}`;
    }
    prevHard = hard;
  });
  return out;
}
function pushText(nodes, text, marks) {
  if (!text) return;
  const last = nodes[nodes.length - 1];
  if (last && last.type === "text" && sameMarks(last.marks, marks)) last.text += text;
  else nodes.push({ type: "text", text, marks: { ...marks } });
}
function sameMarks(a, b) {
  const keys = /* @__PURE__ */ new Set([...Object.keys(a || {}), ...Object.keys(b || {})]);
  for (const key of keys) if (Boolean(a?.[key]) !== Boolean(b?.[key])) return false;
  return true;
}
function decodeEntities(text) {
  return text.replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&copy;/g, "\xA9").replace(/&reg;/g, "\xAE").replace(/&trade;/g, "\u2122").replace(/&hellip;/g, "\u2026").replace(/&mdash;/g, "\u2014").replace(/&ndash;/g, "\u2013").replace(/&#(\d+);/g, (_, code) => String.fromCodePoint(Number(code))).replace(/&amp;/g, "&");
}
function findClosing(text, marker, from) {
  let idx = from;
  while ((idx = text.indexOf(marker, idx)) !== -1) {
    if (text[idx - 1] === "\\") {
      idx += marker.length;
      continue;
    }
    return idx;
  }
  return -1;
}
function parseAttrs(source, start) {
  if (source[start] !== "{") return { attrs: null, next: start };
  const end = source.indexOf("}", start);
  if (end === -1) return { attrs: null, next: start };
  const body = source.slice(start + 1, end).trim();
  if (!/^[a-zA-Z-]+=/.test(body)) return { attrs: null, next: start };
  const attrs = {};
  const re = /([a-zA-Z-]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s}]+))/g;
  let m;
  while (m = re.exec(body)) attrs[m[1].toLowerCase()] = m[2] ?? m[3] ?? m[4] ?? "";
  return { attrs, next: end + 1 };
}
function parseInline(text, marks = {}, depth = 0) {
  const nodes = [];
  let i = 0;
  const src = String(text ?? "");
  while (i < src.length) {
    const ch = src[i];
    if (ch === "\0" || ch === "\n") {
      nodes.push({ type: "break" });
      i += 1;
      continue;
    }
    if (ch === "\\" && i + 1 < src.length) {
      const next = src[i + 1];
      if (next === "\\") {
        pushText(nodes, "\\", marks);
        i += 2;
        continue;
      }
      if (ESCAPABLE.has(next)) {
        pushText(nodes, next, marks);
        i += 2;
        continue;
      }
    }
    if (ch === "`") {
      let run = 1;
      while (src[i + run] === "`") run += 1;
      const fence = "`".repeat(run);
      const end = src.indexOf(fence, i + run);
      if (end !== -1) {
        let code = src.slice(i + run, end).replace(/\n/g, " ");
        if (code.length > 2 && code.startsWith(" ") && code.endsWith(" ") && code.trim().length > 0) code = code.slice(1, -1);
        pushText(nodes, code, { ...marks, code: true });
        i = end + run;
        continue;
      }
    }
    if (ch === "!" && src[i + 1] === "[") {
      const closeBracket = findClosing(src, "]", i + 2);
      if (closeBracket !== -1 && src[closeBracket + 1] === "(") {
        const closeParen = findClosing(src, ")", closeBracket + 2);
        if (closeParen !== -1) {
          const alt = src.slice(i + 2, closeBracket);
          let dest = src.slice(closeBracket + 2, closeParen).trim();
          const titled = /^(\S+)\s+["'(].*["')]$/.exec(dest);
          if (titled) dest = titled[1];
          if (dest.startsWith("<") && dest.endsWith(">")) dest = dest.slice(1, -1);
          const { attrs, next } = parseAttrs(src, closeParen + 1);
          const token = { type: "image", src: dest, alt, width: attrs?.width, height: attrs?.height };
          nodes.push(token);
          i = next;
          continue;
        }
      }
    }
    if (ch === "[") {
      const closeBracket = findClosing(src, "]", i + 1);
      if (closeBracket !== -1 && src[closeBracket + 1] === "(") {
        const closeParen = findClosing(src, ")", closeBracket + 2);
        if (closeParen !== -1) {
          const label = src.slice(i + 1, closeBracket);
          let dest = src.slice(closeBracket + 2, closeParen).trim();
          const titled = /^(\S+)\s+["'(].*["')]$/.exec(dest);
          if (titled) dest = titled[1];
          if (dest.startsWith("<") && dest.endsWith(">")) dest = dest.slice(1, -1);
          const children = depth < 8 ? parseInline(label, marks, depth + 1) : [{ type: "text", text: label, marks: { ...marks } }];
          if (dest.startsWith("#") && dest.length > 1) {
            nodes.push({ type: "link", anchor: decodeURIComponent(dest.slice(1)), children });
          } else {
            nodes.push({ type: "link", href: dest, children });
          }
          i = closeParen + 1;
          continue;
        }
      }
    }
    if (ch === "<") {
      const m = /^<((?:https?:\/\/|mailto:)[^>\s]+|[^>\s<>@]+@[^>\s<>@]+\.[^>\s<>@]+)>/.exec(src.slice(i));
      if (m) {
        const dest = m[1].includes("@") && !m[1].startsWith("mailto:") ? `mailto:${m[1]}` : m[1];
        nodes.push({ type: "link", href: dest, children: [{ type: "text", text: m[1].replace(/^mailto:/, ""), marks: { ...marks } }] });
        i += m[0].length;
        continue;
      }
      if (/^<br\s*\/?>/i.test(src.slice(i))) {
        nodes.push({ type: "break" });
        i += /^<br\s*\/?>/i.exec(src.slice(i))[0].length;
        continue;
      }
    }
    if (ch === "&") {
      const m = /^&(?:#\d+|#x[0-9a-fA-F]+|[a-zA-Z]+);/.exec(src.slice(i));
      if (m) {
        pushText(nodes, decodeEntities(m[0]), marks);
        i += m[0].length;
        continue;
      }
    }
    if (ch === "{" && src[i + 1] === "{") {
      const m = /^\{\{\s*(page|pages|sectionpages)\s*\}\}/i.exec(src.slice(i));
      if (m) {
        const kind = m[1].toLowerCase();
        const instr = kind === "page" ? "PAGE" : kind === "pages" ? "NUMPAGES" : "SECTIONPAGES";
        nodes.push({ type: "field", instr, placeholder: kind === "pages" ? "1" : "1" });
        i += m[0].length;
        continue;
      }
    }
    if (ch === "$") {
      if (src[i + 1] === "$") {
        const end = src.indexOf("$$", i + 2);
        if (end !== -1 && end > i + 3) {
          nodes.push({ type: "math", latex: src.slice(i + 2, end).trim() });
          i = end + 2;
          continue;
        }
      } else {
        const m = /^\$([^$\n]+?)\$/.exec(src.slice(i));
        if (m && !/^\s/.test(m[1]) && !/\s$/.test(m[1])) {
          nodes.push({ type: "math", latex: m[1].trim() });
          i += m[0].length;
          continue;
        }
      }
    }
    if (depth < 8 && (ch === "*" || ch === "_" || ch === "~")) {
      const tryDelim = (delim, patch) => {
        if (!src.startsWith(delim, i)) return false;
        if (delim[0] === "_" && i > 0 && /[A-Za-z0-9]/.test(src[i - 1])) return false;
        const after = src[i + delim.length];
        if (after === void 0 || /\s/.test(after)) return false;
        const end = findClosing(src, delim, i + delim.length);
        if (end === -1 || end === i + delim.length) return false;
        if (delim[0] === "_" && end + delim.length < src.length && /[A-Za-z0-9]/.test(src[end + delim.length])) return false;
        const inner = src.slice(i + delim.length, end);
        const innerNodes = parseInline(inner, { ...marks, ...patch }, depth + 1);
        for (const node of innerNodes) nodes.push(node);
        i = end + delim.length;
        return true;
      };
      if (ch === "~") {
        if (tryDelim("~~", { strike: true })) continue;
      } else if (src.startsWith(ch.repeat(3), i)) {
        if (tryDelim(ch.repeat(3), { bold: true, italic: true })) continue;
      }
      if (src.startsWith(ch.repeat(2), i)) {
        if (tryDelim(ch.repeat(2), { bold: true })) continue;
      }
      if (src[i + 1] !== ch) {
        if (tryDelim(ch, { italic: true })) continue;
      }
    }
    let j = i + 1;
    while (j < src.length) {
      const c = src[j];
      if ("\\`*_{}[]!$<&\n\0~".includes(c) && c !== "~") break;
      if (c === "~" && src[j + 1] === "~") break;
      if (c === "{" && src[j + 1] === "{") break;
      j += 1;
    }
    pushText(nodes, src.slice(i, j), marks);
    i = j;
  }
  return nodes;
}
var FENCE_RE = /^(\s{0,3})(`{3,}|~{3,})(.*)$/;
var HEADING_RE = /^ {0,3}(#{1,6})(?:[ \t]+(.*?))?[ \t]*#*[ \t]*$/;
var HR_RE = /^ {0,3}(?:(?:\*[ \t]*){3,}|(?:-[ \t]*){3,}|(?:_[ \t]*){3,})$/;
var QUOTE_RE = /^ {0,3}> ?(.*)$/;
var LIST_RE = /^(\s*)([-*+]|\d{1,9}[.)])(?:[ \t]+(.*))?$/;
function isTableSeparator(line) {
  if (!line.includes("-")) return false;
  const cells = splitTableRow(line);
  return cells.length >= 1 && cells.every((c) => /^:?-{1,}:?$/.test(c.trim()));
}
function splitTableRow(line) {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);
  if (s.endsWith("|") && !s.endsWith("\\|")) s = s.slice(0, -1);
  const cells = [];
  let cur = "";
  for (let i = 0; i < s.length; i += 1) {
    const c = s[i];
    if (c === "\\" && s[i + 1] === "|") {
      cur += "|";
      i += 1;
    } else if (c === "|") {
      cells.push(cur.trim());
      cur = "";
    } else {
      cur += c;
    }
  }
  cells.push(cur.trim());
  return cells;
}
function startsBlock(lines, i) {
  const line = lines[i];
  if (!line || !line.trim()) return true;
  if (FENCE_RE.test(line)) return true;
  if (HEADING_RE.test(line) && /^ {0,3}#{1,6}(?:\s|$)/.test(line)) return true;
  if (HR_RE.test(line)) return true;
  if (QUOTE_RE.test(line)) return true;
  if (PAGE_BREAK_MARKERS.has(line.trim().toLowerCase())) return true;
  if (TOC_MARKERS.has(line.trim().toLowerCase())) return true;
  if (line.trim().startsWith("$$")) return true;
  const list = LIST_RE.exec(line);
  if (list && (list[3] !== void 0 || /^\s*[-*+]\s*$/.test(line) || /^\s*\d{1,9}[.)]\s*$/.test(line))) {
    if (list[3] !== void 0) return true;
  }
  if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) return true;
  return false;
}
function parseMarkdown(source) {
  const lines = String(source ?? "").replace(/\r\n?/g, "\n").split("\n");
  const blocks = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (!line.trim()) {
      i += 1;
      continue;
    }
    const trimmedLower = line.trim().toLowerCase();
    if (PAGE_BREAK_MARKERS.has(trimmedLower)) {
      blocks.push({ type: "pagebreak" });
      i += 1;
      continue;
    }
    if (TOC_MARKERS.has(trimmedLower)) {
      blocks.push({ type: "toc" });
      i += 1;
      continue;
    }
    const fence = FENCE_RE.exec(line);
    if (fence) {
      const marker = fence[2];
      const lang = fence[3].trim().split(/\s+/)[0] || "";
      const indent = fence[1].length;
      const body = [];
      i += 1;
      const closeRe = new RegExp(`^\\s{0,3}${marker[0] === "`" ? "`" : "~"}{${marker.length},}\\s*$`);
      while (i < lines.length && !closeRe.test(lines[i])) {
        body.push(lines[i].slice(0, indent).trim() === "" ? lines[i].slice(indent) : lines[i]);
        i += 1;
      }
      if (i < lines.length) i += 1;
      blocks.push({ type: "code", lang, text: body.join("\n") });
      continue;
    }
    if (/^ {0,3}#{1,6}(?:\s|$)/.test(line)) {
      const m = HEADING_RE.exec(line);
      if (m) {
        const content = (m[2] ?? "").replace(/[ \t]+#+[ \t]*$/, "");
        blocks.push({ type: "heading", level: m[1].length, tokens: parseInline(content) });
        i += 1;
        continue;
      }
    }
    if (HR_RE.test(line)) {
      blocks.push({ type: "hr" });
      i += 1;
      continue;
    }
    if (line.trim().startsWith("$$")) {
      const rest = line.trim().slice(2);
      if (rest.endsWith("$$") && rest.length >= 2) {
        blocks.push({ type: "math", latex: rest.slice(0, -2).trim() });
        i += 1;
        continue;
      }
      if (rest.trim().endsWith("$$")) {
        blocks.push({ type: "math", latex: rest.trim().slice(0, -2).trim() });
        i += 1;
        continue;
      }
      const body = [rest];
      i += 1;
      let closed = false;
      while (i < lines.length) {
        const cur = lines[i];
        const idx = cur.indexOf("$$");
        if (idx !== -1) {
          body.push(cur.slice(0, idx));
          i += 1;
          closed = true;
          break;
        }
        body.push(cur);
        i += 1;
      }
      const latex = body.join("\n").trim();
      if (latex) blocks.push({ type: "math", latex });
      continue;
    }
    const quote = QUOTE_RE.exec(line);
    if (quote) {
      const body = [];
      while (i < lines.length) {
        const m = QUOTE_RE.exec(lines[i]);
        if (!m) break;
        body.push(m[1]);
        i += 1;
      }
      const inner = parseMarkdown(body.join("\n"));
      blocks.push({ type: "quote", blocks: inner.length ? inner : [{ type: "paragraph", tokens: [] }] });
      continue;
    }
    if (line.includes("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
      const headerCells = splitTableRow(line);
      let aligns = splitTableRow(lines[i + 1]).map((c) => {
        const t = c.trim();
        const left = t.startsWith(":");
        const right = t.endsWith(":");
        if (left && right) return "center";
        if (right) return "right";
        return "left";
      });
      const colCount = Math.max(headerCells.length, aligns.length);
      aligns = Array.from({ length: colCount }, (_, idx) => aligns[idx] ?? "left");
      const rows = [
        Array.from({ length: colCount }, (_, idx) => parseInline(headerCells[idx] ?? ""))
      ];
      i += 2;
      while (i < lines.length && lines[i].trim() && lines[i].includes("|")) {
        if (startsBlock(lines, i) && !lines[i].trim().startsWith("|") && !/^\s*[^|]+\|[^|]+/.test(lines[i])) break;
        const cells = splitTableRow(lines[i]);
        if (cells.length === 1 && !lines[i].includes("|")) break;
        rows.push(Array.from({ length: colCount }, (_, idx) => parseInline(cells[idx] ?? "")));
        i += 1;
      }
      blocks.push({ type: "table", header: true, aligns, rows });
      continue;
    }
    if (LIST_RE.test(line) && !HR_RE.test(line)) {
      const result = parseList(lines, i);
      if (result) {
        blocks.push(result.block);
        i = result.next;
        continue;
      }
    }
    const paraLines = [line];
    i += 1;
    while (i < lines.length && lines[i].trim() && !startsBlock(lines, i)) {
      paraLines.push(lines[i]);
      i += 1;
    }
    blocks.push({ type: "paragraph", tokens: parseInline(joinLines(paraLines)) });
  }
  return blocks;
}
function parseList(lines, start) {
  const items = [];
  const stack = [];
  let i = start;
  while (i < lines.length) {
    const line = lines[i];
    if (!line.trim()) {
      let j = i + 1;
      while (j < lines.length && !lines[j].trim()) j += 1;
      if (j < lines.length && LIST_RE.test(lines[j]) && !HR_RE.test(lines[j])) {
        const indentNext = /^(\s*)/.exec(lines[j])[1].replace(/\t/g, "    ").length;
        const baseIndent = stack.length ? stack[0] : 0;
        if (indentNext >= baseIndent) {
          i = j;
          continue;
        }
      }
      break;
    }
    const m = LIST_RE.exec(line);
    if (!m || HR_RE.test(line)) {
      if (items.length && /^\s+/.test(line) && line.trim()) {
        items[items.length - 1].text = joinLines([items[items.length - 1].text, line.trim()]);
        i += 1;
        continue;
      }
      break;
    }
    const indent = m[1].replace(/\t/g, "    ").length;
    const marker = m[2];
    const ordered = /\d/.test(marker);
    const number = ordered ? Number(marker.replace(/[.)]/, "")) : null;
    if (stack.length === 0) stack.push(indent);
    else if (indent > stack[stack.length - 1]) stack.push(indent);
    else if (indent < stack[stack.length - 1]) {
      while (stack.length > 1 && indent < stack[stack.length - 1]) stack.pop();
      if (indent > stack[stack.length - 1]) stack.push(indent);
    }
    const level = stack.length - 1;
    let text = m[3] ?? "";
    let task = null;
    const taskMatch = /^\[([ xX])\]\s+(.*)$/.exec(text);
    if (taskMatch) {
      task = taskMatch[1].toLowerCase() === "x" ? "[x]" : "[ ]";
      text = taskMatch[2];
    }
    items.push({ level, ordered, number, text, task });
    i += 1;
  }
  if (!items.length) return null;
  for (const item of items) {
    const prefix = item.task === "[x]" ? "\u2611 " : item.task === "[ ]" ? "\u2610 " : "";
    item.tokens = parseInline(prefix + item.text);
  }
  return { block: { type: "list", items }, next: i };
}

// src/core/ooxml/convert.js
import fs3 from "node:fs/promises";
import path3 from "node:path";

// src/core/ooxml/numbering.js
var W_ONLY = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" };
function bulletLevel2(level) {
  const bullets = ["\u2022", "\u25CB", "\u25AA"];
  const char = bullets[level % bullets.length];
  const left = 720 * (level + 1);
  return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${char}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`;
}
function decimalLevel2(level) {
  const left = 720 * (level + 1);
  return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${level + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:hint="default"/></w:rPr></w:lvl>`;
}
function buildLevels(doc, kind) {
  const xml = Array.from({ length: 9 }, (_, i) => kind === "decimal" ? decimalLevel2(i) : bulletLevel2(i)).join("");
  const tmp = parseXml(`<w:numbering xmlns:w="${W_ONLY["xmlns:w"]}">${xml}</w:numbering>`, "numbering levels");
  return childElements(tmp.documentElement).map((lvl) => doc.importNode(lvl, true));
}
function ensureNumberingPart(pkg) {
  const part = "word/numbering.xml";
  if (pkg.has(part)) return pkg.xml(part);
  const doc = createXmlDocument("w:numbering", {}, W_ONLY);
  pkg.setXml(part, doc);
  pkg.ensureRelSync("word/document.xml", { type: REL.numbering, target: "numbering.xml" });
  pkg.ensureOverride("/word/numbering.xml", CT.numbering);
  return doc;
}
function ensureAbstractNum(doc, kind) {
  const abstracts = Array.from(doc.documentElement.getElementsByTagName("w:abstractNum"));
  for (const abs2 of abstracts) {
    const lvl = firstChild(abs2, "w:lvl");
    const fmt = lvl ? firstChild(lvl, "w:numFmt") : null;
    const val = fmt ? attr(fmt, "w:val") : null;
    if (val === kind) {
      const id = attr(abs2, "w:abstractNumId");
      if (id !== null) return id;
    }
  }
  let maxId = -1;
  for (const abs2 of abstracts) maxId = Math.max(maxId, Number(attr(abs2, "w:abstractNumId") ?? -1));
  const newId = maxId + 1;
  const abs = el(doc, "w:abstractNum", { "w:abstractNumId": String(newId) });
  const nsid = (268435456 + newId * 7919 + (kind === "decimal" ? 536870912 : 0)).toString(16).toUpperCase().padStart(8, "0").slice(-8);
  abs.appendChild(el(doc, "w:nsid", { "w:val": nsid }));
  abs.appendChild(el(doc, "w:multiLevelType", { "w:val": "hybridMultilevel" }));
  abs.appendChild(el(doc, "w:tmpl", { "w:val": nsid }));
  for (const lvl of buildLevels(doc, kind)) abs.appendChild(lvl);
  const firstNum = firstDescendant(doc.documentElement, "w:num");
  if (firstNum && firstNum.parentNode === doc.documentElement) doc.documentElement.insertBefore(abs, firstNum);
  else doc.documentElement.appendChild(abs);
  return String(newId);
}
function allocateListNum(pkg, { ordered = false, start = 1 } = {}) {
  const doc = ensureNumberingPart(pkg);
  const abstractId = ensureAbstractNum(doc, ordered ? "decimal" : "bullet");
  let maxNumId = 0;
  for (const num2 of Array.from(doc.documentElement.getElementsByTagName("w:num"))) {
    maxNumId = Math.max(maxNumId, Number(attr(num2, "w:numId") ?? 0));
  }
  const numId = maxNumId + 1;
  const num = el(doc, "w:num", { "w:numId": String(numId) });
  num.appendChild(el(doc, "w:abstractNumId", { "w:val": abstractId }));
  if (ordered && Number(start) !== 1) {
    const override = el(doc, "w:lvlOverride", { "w:ilvl": "0" });
    override.appendChild(el(doc, "w:startOverride", { "w:val": String(Math.max(1, Math.round(Number(start) || 1))) }));
    num.appendChild(override);
  }
  doc.documentElement.appendChild(num);
  return numId;
}
function readNumberingMap(pkg) {
  const map = /* @__PURE__ */ new Map();
  if (!pkg.has("word/numbering.xml")) return map;
  const doc = pkg.xml("word/numbering.xml");
  const abstracts = /* @__PURE__ */ new Map();
  for (const abs of Array.from(doc.documentElement.getElementsByTagName("w:abstractNum"))) {
    const id = Number(attr(abs, "w:abstractNumId"));
    const levels = [];
    for (const lvl of Array.from(abs.getElementsByTagName("w:lvl"))) {
      const ilvl = Number(attr(lvl, "w:ilvl") ?? 0);
      const fmtEl = firstChild(lvl, "w:numFmt");
      const textEl = firstChild(lvl, "w:lvlText");
      const startEl = firstChild(lvl, "w:start");
      const lvlPPr = firstChild(lvl, "w:pPr");
      const lvlInd = lvlPPr ? firstChild(lvlPPr, "w:ind") : null;
      levels[ilvl] = {
        numFmt: fmtEl ? attr(fmtEl, "w:val") : "decimal",
        lvlText: textEl ? attr(textEl, "w:val") : `%${ilvl + 1}.`,
        start: startEl ? Number(attr(startEl, "w:val") ?? 1) : 1,
        left: lvlInd ? Number(attr(lvlInd, "w:left") ?? attr(lvlInd, "w:start") ?? 720 * (ilvl + 1)) : void 0,
        hanging: lvlInd ? Number(attr(lvlInd, "w:hanging") ?? 360) : void 0
      };
    }
    abstracts.set(id, levels);
  }
  for (const num of Array.from(doc.documentElement.getElementsByTagName("w:num"))) {
    const numId = Number(attr(num, "w:numId"));
    const absEl = firstChild(num, "w:abstractNumId");
    const abstractId = absEl ? Number(attr(absEl, "w:val")) : -1;
    const levels = JSON.parse(JSON.stringify(abstracts.get(abstractId) ?? []));
    for (const ov of Array.from(num.getElementsByTagName("w:lvlOverride"))) {
      const ilvl = Number(attr(ov, "w:ilvl") ?? 0);
      const so = firstChild(ov, "w:startOverride");
      if (so && levels[ilvl]) levels[ilvl].start = Number(attr(so, "w:val") ?? 1);
      const lvl = firstChild(ov, "w:lvl");
      if (lvl) {
        const fmtEl = firstChild(lvl, "w:numFmt");
        const textEl = firstChild(lvl, "w:lvlText");
        if (!levels[ilvl]) levels[ilvl] = { numFmt: "decimal", lvlText: `%${ilvl + 1}.`, start: 1 };
        if (fmtEl) levels[ilvl].numFmt = attr(fmtEl, "w:val");
        if (textEl) levels[ilvl].lvlText = attr(textEl, "w:val");
      }
    }
    map.set(numId, { abstractId, levels });
  }
  return map;
}

// src/core/ooxml/formula.js
var SYMBOLS = {
  times: "\xD7",
  div: "\xF7",
  pm: "\xB1",
  mp: "\u2213",
  cdot: "\xB7",
  ast: "\u2217",
  star: "\u22C6",
  circ: "\u2218",
  bullet: "\u2022",
  leq: "\u2264",
  le: "\u2264",
  geq: "\u2265",
  ge: "\u2265",
  neq: "\u2260",
  ne: "\u2260",
  approx: "\u2248",
  equiv: "\u2261",
  sim: "\u223C",
  simeq: "\u2243",
  cong: "\u2245",
  propto: "\u221D",
  ll: "\u226A",
  gg: "\u226B",
  prec: "\u227A",
  succ: "\u227B",
  subset: "\u2282",
  supset: "\u2283",
  subseteq: "\u2286",
  supseteq: "\u2287",
  in: "\u2208",
  notin: "\u2209",
  ni: "\u220B",
  cup: "\u222A",
  cap: "\u2229",
  setminus: "\u2216",
  emptyset: "\u2205",
  varnothing: "\u2205",
  forall: "\u2200",
  exists: "\u2203",
  nexists: "\u2204",
  neg: "\xAC",
  lnot: "\xAC",
  land: "\u2227",
  wedge: "\u2227",
  lor: "\u2228",
  vee: "\u2228",
  infty: "\u221E",
  partial: "\u2202",
  nabla: "\u2207",
  to: "\u2192",
  rightarrow: "\u2192",
  leftarrow: "\u2190",
  leftrightarrow: "\u2194",
  Rightarrow: "\u21D2",
  Leftarrow: "\u21D0",
  Leftrightarrow: "\u21D4",
  mapsto: "\u21A6",
  implies: "\u21D2",
  iff: "\u21D4",
  uparrow: "\u2191",
  downarrow: "\u2193",
  ldots: "\u2026",
  dots: "\u2026",
  cdots: "\u22EF",
  vdots: "\u22EE",
  ddots: "\u22F1",
  prime: "\u2032",
  angle: "\u2220",
  degree: "\xB0",
  perp: "\u22A5",
  parallel: "\u2225",
  bot: "\u22A5",
  top: "\u22A4",
  therefore: "\u2234",
  because: "\u2235",
  hbar: "\u210F",
  ell: "\u2113",
  Re: "\u211C",
  Im: "\u2111",
  aleph: "\u2135",
  wp: "\u2118",
  langle: "\u27E8",
  rangle: "\u27E9",
  lfloor: "\u230A",
  rfloor: "\u230B",
  lceil: "\u2308",
  rceil: "\u2309",
  vert: "|",
  lVert: "\u2016",
  rVert: "\u2016",
  triangle: "\u25B3",
  square: "\u25A1",
  diamond: "\u22C4",
  checkmark: "\u2713",
  dagger: "\u2020",
  ddagger: "\u2021",
  S: "\xA7",
  P: "\xB6",
  copyright: "\xA9",
  pounds: "\xA3",
  euro: "\u20AC",
  quad: "\u2003",
  qquad: "\u2003\u2003",
  thinspace: "\u2009",
  enspace: "\u2002",
  alpha: "\u03B1",
  beta: "\u03B2",
  gamma: "\u03B3",
  delta: "\u03B4",
  epsilon: "\u03F5",
  varepsilon: "\u03B5",
  zeta: "\u03B6",
  eta: "\u03B7",
  theta: "\u03B8",
  vartheta: "\u03D1",
  iota: "\u03B9",
  kappa: "\u03BA",
  lambda: "\u03BB",
  mu: "\u03BC",
  nu: "\u03BD",
  xi: "\u03BE",
  omicron: "\u03BF",
  pi: "\u03C0",
  varpi: "\u03D6",
  rho: "\u03C1",
  varrho: "\u03F1",
  sigma: "\u03C3",
  varsigma: "\u03C2",
  tau: "\u03C4",
  upsilon: "\u03C5",
  phi: "\u03D5",
  varphi: "\u03C6",
  chi: "\u03C7",
  psi: "\u03C8",
  omega: "\u03C9",
  Gamma: "\u0393",
  Delta: "\u0394",
  Theta: "\u0398",
  Lambda: "\u039B",
  Xi: "\u039E",
  Pi: "\u03A0",
  Sigma: "\u03A3",
  Upsilon: "\u03A5",
  Phi: "\u03A6",
  Psi: "\u03A8",
  Omega: "\u03A9"
};
var NARY = {
  sum: "\u2211",
  prod: "\u220F",
  coprod: "\u2210",
  int: "\u222B",
  iint: "\u222C",
  iiint: "\u222D",
  oint: "\u222E",
  bigcup: "\u22C3",
  bigcap: "\u22C2",
  bigoplus: "\u2A01",
  bigotimes: "\u2A02",
  bigvee: "\u22C1",
  bigwedge: "\u22C0"
};
var FUNCTIONS = /* @__PURE__ */ new Set([
  "sin",
  "cos",
  "tan",
  "cot",
  "sec",
  "csc",
  "arcsin",
  "arccos",
  "arctan",
  "sinh",
  "cosh",
  "tanh",
  "log",
  "ln",
  "lg",
  "exp",
  "lim",
  "max",
  "min",
  "sup",
  "inf",
  "det",
  "dim",
  "ker",
  "deg",
  "gcd",
  "arg",
  "Pr",
  "mod"
]);
var BLACKBOARD = { R: "\u211D", N: "\u2115", Z: "\u2124", Q: "\u211A", C: "\u2102", P: "\u2119", H: "\u210D", E: "\u{1D53C}" };
function esc(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function mr(text, style = "") {
  if (!text) return "";
  const rPr = style === "p" ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : style === "b" ? '<m:rPr><m:sty m:val="b"/></m:rPr>' : style === "bi" ? '<m:rPr><m:sty m:val="bi"/></m:rPr>' : "";
  return `<m:r>${rPr}<m:t xml:space="preserve">${esc(text)}</m:t></m:r>`;
}
var LatexParser = class _LatexParser {
  constructor(src) {
    this.src = String(src ?? "");
    this.pos = 0;
  }
  peek() {
    return this.src[this.pos];
  }
  skipSpaces() {
    while (this.pos < this.src.length && /\s/.test(this.src[this.pos])) this.pos += 1;
  }
  readCommand() {
    this.pos += 1;
    if (this.pos >= this.src.length) return "";
    const ch = this.src[this.pos];
    if (/[a-zA-Z]/.test(ch)) {
      let start = this.pos;
      while (this.pos < this.src.length && /[a-zA-Z]/.test(this.src[this.pos])) this.pos += 1;
      return { name: this.src.slice(start, this.pos), single: false };
    }
    this.pos += 1;
    return { name: ch, single: true };
  }
  readGroupRaw() {
    this.skipSpaces();
    if (this.peek() !== "{") {
      if (this.pos < this.src.length) {
        if (this.peek() === "\\") {
          const start2 = this.pos;
          this.readCommand();
          return this.src.slice(start2, this.pos);
        }
        const ch = this.src[this.pos];
        this.pos += 1;
        return ch;
      }
      return "";
    }
    let depth = 0;
    const start = this.pos + 1;
    while (this.pos < this.src.length) {
      const c = this.src[this.pos];
      if (c === "\\") {
        this.pos += 2;
        continue;
      }
      if (c === "{") depth += 1;
      else if (c === "}") {
        depth -= 1;
        if (depth === 0) {
          const content = this.src.slice(start, this.pos);
          this.pos += 1;
          return content;
        }
      }
      this.pos += 1;
    }
    return this.src.slice(start);
  }
  /** Parse arguments as OMML content (in math mode). */
  readGroupMath() {
    const raw = this.readGroupRaw();
    return new _LatexParser(raw).parseSequence(() => false);
  }
  parseSequence(stopFn) {
    const out = [];
    let guard = 0;
    this.skipSpaces();
    while (this.pos < this.src.length) {
      if (guard++ > 2e4) break;
      if (stopFn(this)) break;
      const c = this.peek();
      if (c === "}") break;
      if (c === "&") break;
      if (c === "\\" && this.src.startsWith("\\\\", this.pos)) break;
      if (c === "\\" && /^\\right(?![a-zA-Z])/.test(this.src.slice(this.pos))) break;
      const startPos = this.pos;
      const atom = this.parseAtom();
      if (this.pos === startPos) {
        this.pos += 1;
        continue;
      }
      if (!atom) continue;
      const scripts = this.parseScripts();
      if (atom.kind === "nary") {
        let body = "";
        this.skipSpaces();
        if (this.pos < this.src.length && !stopFn(this)) {
          const nextC = this.peek();
          if (nextC !== "}" && nextC !== "&" && !(nextC === "\\" && /^\\right|^\\\\/.test(this.src.slice(this.pos, this.pos + 6)))) {
            const bodyAtom = this.parseAtom();
            const bodyScripts = this.parseScripts();
            body = bodyAtom && bodyAtom.kind !== "nary" ? applyScripts(bodyAtom.xml, bodyScripts) : bodyAtom?.xml ?? "";
          }
        }
        out.push(renderNary(atom.chr, scripts, body, atom.limits));
      } else {
        out.push(applyScripts(atom.xml, scripts));
      }
      this.skipSpaces();
    }
    return out.join("");
  }
  parseScripts() {
    const scripts = { sub: null, sup: null };
    let guard = 0;
    while (guard++ < 8) {
      this.skipSpaces();
      const c = this.peek();
      if (c === "^") {
        this.pos += 1;
        scripts.sup = this.readGroupMath();
      } else if (c === "_") {
        this.pos += 1;
        scripts.sub = this.readGroupMath();
      } else if (c === "'") {
        this.pos += 1;
        scripts.sup = (scripts.sup ?? "") + mr("\u2032", "p");
      } else {
        break;
      }
    }
    return scripts;
  }
  parseAtom() {
    this.skipSpaces();
    const c = this.peek();
    if (c === void 0) return null;
    if (c === "{") {
      const xml = this.readGroupMath();
      return { kind: "group", xml };
    }
    if (c === "\\") {
      return this.parseCommand();
    }
    if (/[0-9]/.test(c)) {
      let start = this.pos;
      while (this.pos < this.src.length && /[0-9.]/.test(this.src[this.pos])) this.pos += 1;
      return { kind: "run", xml: mr(this.src.slice(start, this.pos)) };
    }
    if (/[a-zA-Z]/.test(c)) {
      this.pos += 1;
      return { kind: "run", xml: mr(c) };
    }
    this.pos += 1;
    if (c === "-") return { kind: "run", xml: mr("\u2212") };
    if (c === "*") return { kind: "run", xml: mr("\u2217") };
    if (c === "~") return { kind: "run", xml: mr("\xA0") };
    if (c === "'") return { kind: "run", xml: mr("\u2032", "p") };
    if (c === "&" || c === "#" || c === "$" || c === "%") return { kind: "run", xml: mr(c, "p") };
    return { kind: "run", xml: mr(c) };
  }
  parseCommand() {
    const cmd = this.readCommand();
    if (typeof cmd === "string") return { kind: "run", xml: mr(cmd, "p") };
    const { name, single } = cmd;
    if (name === "frac" || name === "dfrac" || name === "tfrac") {
      const num = this.readGroupMath();
      const den = this.readGroupMath();
      return { kind: "run", xml: `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>` };
    }
    if (name === "binom") {
      const n = this.readGroupMath();
      const k = this.readGroupMath();
      return {
        kind: "run",
        xml: `<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${n}</m:num><m:den>${k}</m:den></m:f></m:e></m:d>`
      };
    }
    if (name === "sqrt") {
      this.skipSpaces();
      let deg = "";
      if (this.peek() === "[") {
        this.pos += 1;
        const start = this.pos;
        while (this.pos < this.src.length && this.src[this.pos] !== "]") this.pos += 1;
        deg = new _LatexParser(this.src.slice(start, this.pos)).parseSequence(() => false);
        if (this.peek() === "]") this.pos += 1;
      }
      const e = this.readGroupMath();
      if (deg) {
        return { kind: "run", xml: `<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg>${deg}</m:deg><m:e>${e}</m:e></m:rad>` };
      }
      return { kind: "run", xml: `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${e}</m:e></m:rad>` };
    }
    if (name === "text" || name === "textrm" || name === "mbox" || name === "operatorname") {
      const raw = this.readGroupRaw();
      return { kind: "run", xml: mr(raw, "p") };
    }
    if (name === "mathrm" || name === "mathit" || name === "mathbf" || name === "mathcal" || name === "mathbb" || name === "mathsf" || name === "mathtt") {
      const raw = this.readGroupRaw();
      if (name === "mathbb") {
        const converted = raw.replace(/[A-Z]/g, (ch) => BLACKBOARD[ch] ?? ch);
        return { kind: "run", xml: mr(converted, "p") };
      }
      const inner = new _LatexParser(raw).parseSequence(() => false);
      if (name === "mathbf") return { kind: "run", xml: `<m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t xml:space="preserve">${esc(raw)}</m:t></m:r>` };
      if (name === "mathit") return { kind: "run", xml: inner };
      if (name === "mathcal" || name === "mathsf" || name === "mathtt") return { kind: "run", xml: mr(raw, "p") };
      return { kind: "run", xml: mr(raw, "p") };
    }
    if (name === "left") {
      const beg = this.readDelimiter();
      const inner = this.parseSequence((p) => /^\\right(?![a-zA-Z])/.test(p.src.slice(p.pos)));
      let end = "";
      if (/^\\right(?![a-zA-Z])/.test(this.src.slice(this.pos))) {
        this.readCommand();
        end = this.readDelimiter();
      }
      const b = beg === "." ? "" : beg;
      const e = end === "." ? "" : end;
      const pr = [];
      if (b !== "(") pr.push(`<m:begChr m:val="${esc(b)}"/>`);
      if (e !== ")") pr.push(`<m:endChr m:val="${esc(e)}"/>`);
      return {
        kind: "run",
        xml: `<m:d>${pr.length ? `<m:dPr>${pr.join("")}</m:dPr>` : ""}<m:e>${inner}</m:e></m:d>`
      };
    }
    if (name === "begin") {
      const env = this.readGroupRaw();
      const endMarker = `\\end{${env}}`;
      const endIdx = this.src.indexOf(endMarker, this.pos);
      const body = endIdx === -1 ? this.src.slice(this.pos) : this.src.slice(this.pos, endIdx);
      this.pos = endIdx === -1 ? this.src.length : endIdx + endMarker.length;
      const rows = body.split(/\\\\/).map((r) => r.trim()).filter((r, i, arr) => r.length > 0 || i < arr.length - 1);
      const matrixRows = rows.map((row) => row.split("&").map((cell) => new _LatexParser(cell.trim()).parseSequence(() => false)));
      const cols = Math.max(1, ...matrixRows.map((r) => r.length));
      const align = env === "aligned" || env === "align" || env === "align*" ? "left" : "center";
      const mrows = matrixRows.map((row) => `<m:mr>${row.map((cell) => `<m:e>${cell}</m:e>`).join("")}</m:mr>`).join("");
      const matrix = `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="${align}"/></m:mcPr></m:mc></m:mcs></m:mPr>${mrows}</m:m>`;
      const delims = {
        pmatrix: ["(", ")"],
        bmatrix: ["[", "]"],
        Bmatrix: ["{", "}"],
        vmatrix: ["|", "|"],
        Vmatrix: ["\u2016", "\u2016"],
        cases: ["{", ""]
      }[env];
      if (delims) {
        return {
          kind: "run",
          xml: `<m:d><m:dPr>${delims[0] !== "(" ? `<m:begChr m:val="${esc(delims[0])}"/>` : ""}${delims[1] !== ")" ? `<m:endChr m:val="${esc(delims[1])}"/>` : ""}</m:dPr><m:e>${matrix}</m:e></m:d>`
        };
      }
      return { kind: "run", xml: matrix };
    }
    if (name === "right") {
      this.readDelimiter();
      return null;
    }
    if (NARY[name]) {
      return { kind: "nary", chr: NARY[name], limits: name !== "int" && !name.startsWith("i") && name !== "oint" };
    }
    if (FUNCTIONS.has(name)) {
      return { kind: "run", xml: mr(name, "p") };
    }
    if (name === "\\" || name === "quad" || name === "qquad" || name === "," || name === ":" || name === ";" || name === "!" || name === " ") {
      const spaces = { "\\": "", quad: "\u2003", qquad: "\u2003\u2003", ",": "\u2009", ":": "\u205F", ";": "\u2004", "!": "", " ": " " };
      return { kind: "run", xml: mr(spaces[name] ?? " ", "p") };
    }
    if (name === "{" || name === "}" || name === "%" || name === "$" || name === "#" || name === "&" || name === "_") {
      return { kind: "run", xml: mr(name, "p") };
    }
    if (name === "|") return { kind: "run", xml: mr("\u2016", "p") };
    if (single && SYMBOLS[name]) return { kind: "run", xml: mr(SYMBOLS[name], "p") };
    if (SYMBOLS[name]) {
      const isGreekLower = /^[a-z]+$/.test(name) && name.length > 1 && !FUNCTIONS.has(name);
      return { kind: "run", xml: mr(SYMBOLS[name], isGreekLower ? "" : "p") };
    }
    return { kind: "run", xml: mr(name, "p") };
  }
  readDelimiter() {
    this.skipSpaces();
    const c = this.peek();
    if (c === void 0) return "";
    if (c === "\\") {
      const cmd = this.readCommand();
      const map = { "{": "{", "}": "}", "|": "\u2016", langle: "\u27E8", rangle: "\u27E9", lfloor: "\u230A", rfloor: "\u230B", lceil: "\u2308", rceil: "\u2309", vert: "|", lVert: "\u2016", rVert: "\u2016" };
      return map[cmd.name] ?? cmd.name;
    }
    this.pos += 1;
    return c;
  }
};
function applyScripts(baseXml, scripts) {
  const { sub, sup } = scripts;
  if (sub && sup) return `<m:sSubSup><m:e>${baseXml}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;
  if (sup) return `<m:sSup><m:e>${baseXml}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
  if (sub) return `<m:sSub><m:e>${baseXml}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
  return baseXml;
}
function renderNary(chr, scripts, body, limits) {
  const loc = limits ? "undOvr" : "subSup";
  return `<m:nary><m:naryPr><m:chr m:val="${chr}"/><m:limLoc m:val="${loc}"/><m:subHide m:val="${scripts.sub ? "0" : "1"}"/><m:supHide m:val="${scripts.sup ? "0" : "1"}"/></m:naryPr><m:sub>${scripts.sub ?? ""}</m:sub><m:sup>${scripts.sup ?? ""}</m:sup><m:e>${body || ""}</m:e></m:nary>`;
}
function latexToOmmlXml(latex, display = false) {
  const parser = new LatexParser(latex);
  let inner;
  try {
    inner = parser.parseSequence(() => false);
  } catch {
    inner = mr(String(latex), "p");
  }
  if (!inner) inner = mr("", "p");
  if (display) {
    return `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${inner}</m:oMath></m:oMathPara>`;
  }
  return `<m:oMath>${inner}</m:oMath>`;
}
function ommlToText(node) {
  if (!node) return "";
  if (node.nodeType === 3) return node.nodeValue ?? "";
  if (node.nodeType !== 1) {
    let out = "";
    for (let c = node.firstChild; c; c = c.nextSibling) out += ommlToText(c);
    return out;
  }
  const tag = node.tagName;
  if (tag === "m:t") return node.textContent ?? "";
  const kids = childElements(node);
  const child = (name) => kids.find((k) => k.tagName === name);
  const textOf = (name) => child(name) ? childElements(child(name)).map(ommlToText).join("") : "";
  switch (tag) {
    case "m:f":
      return `(${textOf("m:num")})/(${textOf("m:den")})`;
    case "m:sSup":
      return `${textOf("m:e")}^${textOf("m:sup")}`;
    case "m:sSub":
      return `${textOf("m:e")}_${textOf("m:sub")}`;
    case "m:sSubSup":
      return `${textOf("m:e")}_${textOf("m:sub")}^${textOf("m:sup")}`;
    case "m:rad": {
      const deg = textOf("m:deg");
      return `${deg ? `${deg}\u221A` : "\u221A"}(${textOf("m:e")})`;
    }
    case "m:nary": {
      const chr = attr(child("m:naryPr") ? firstChild(child("m:naryPr"), "m:chr") : null, "m:val") ?? "\u2211";
      return `${chr}_${textOf("m:sub")}^${textOf("m:sup")} ${textOf("m:e")}`;
    }
    case "m:d": {
      const pr = child("m:dPr");
      const beg = attr(pr ? firstChild(pr, "m:begChr") : null, "m:val") ?? "(";
      const end = attr(pr ? firstChild(pr, "m:endChr") : null, "m:val") ?? ")";
      return `${beg}${kids.filter((k) => k.tagName === "m:e").map(ommlToText).join(", ")}${end}`;
    }
    case "m:m":
      return kids.filter((k) => k.tagName === "m:mr").map((mr2) => childElements(mr2).map(ommlToText).join(" , ")).join(" ; ");
    default: {
      let out = "";
      for (const k of kids) out += ommlToText(k);
      return out;
    }
  }
}

// src/core/ooxml/parts.js
var W_XMLNS = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" };
function ensureSettingsPart(pkg) {
  const part = "word/settings.xml";
  if (pkg.has(part)) return pkg.xml(part);
  const doc = createXmlDocument("w:settings", {}, W_XMLNS);
  doc.documentElement.appendChild(el(doc, "w:zoom", { "w:percent": "100" }));
  doc.documentElement.appendChild(el(doc, "w:defaultTabStop", { "w:val": "420" }));
  pkg.setXml(part, doc);
  pkg.ensureRelSync("word/document.xml", { type: REL.settings, target: "settings.xml" });
  pkg.ensureOverride("/word/settings.xml", CT.settings);
  return doc;
}
function setUpdateFields(pkg, enabled = true) {
  const doc = ensureSettingsPart(pkg);
  const existing = firstChild(doc.documentElement, "w:updateFields");
  if (!enabled) {
    if (existing) doc.documentElement.removeChild(existing);
    return;
  }
  if (existing) {
    existing.setAttribute("w:val", "true");
    return;
  }
  insertOrdered(doc.documentElement, el(doc, "w:updateFields", { "w:val": "true" }), ORDER.settings);
}
function setEvenAndOddHeaders(pkg, enabled = true) {
  const doc = ensureSettingsPart(pkg);
  const existing = firstChild(doc.documentElement, "w:evenAndOddHeaders");
  if (!enabled) {
    if (existing) doc.documentElement.removeChild(existing);
    return;
  }
  if (!existing) insertOrdered(doc.documentElement, doc.createElement("w:evenAndOddHeaders"), ORDER.settings);
}

// src/core/ooxml/convert.js
function sniffImageExt(buffer) {
  if (!buffer || buffer.length < 12) return null;
  if (buffer[0] === 137 && buffer[1] === 80 && buffer[2] === 78 && buffer[3] === 71) return "png";
  if (buffer[0] === 255 && buffer[1] === 216) return "jpeg";
  if (buffer[0] === 71 && buffer[1] === 73 && buffer[2] === 70) return "gif";
  if (buffer[0] === 66 && buffer[1] === 77) return "bmp";
  if (buffer.toString("ascii", 0, 4) === "RIFF" && buffer.toString("ascii", 8, 12) === "WEBP") return "webp";
  return null;
}
var SUPPORTED_IMAGE_EXTS = /* @__PURE__ */ new Set(["png", "jpeg", "gif", "bmp", "webp"]);
function normalizeImageExt(ext) {
  const value = String(ext || "").toLowerCase();
  if (value === "jpg" || value === "pjpeg") return "jpeg";
  return SUPPORTED_IMAGE_EXTS.has(value) ? value : null;
}
function extFromName(name) {
  const m = /\.([a-zA-Z0-9]+)$/.exec(name || "");
  if (!m) return null;
  return normalizeImageExt(m[1]);
}
async function loadImage(src, baseDir) {
  const value = String(src ?? "").trim();
  if (!value) throw new DocxError("Empty image source.", { code: "EIMAGE" });
  if (/^data:/i.test(value)) {
    const dataUrl = /^data:(image\/[a-zA-Z0-9.+-]+)(?:;[^,;]*)*;base64,([\s\S]+)$/i.exec(value);
    if (!dataUrl) {
      throw new DocxError('Unsupported data URL image. Use "data:image/png;base64,<base64 data>" (png, jpeg, gif, bmp or webp).', {
        code: "EIMAGE"
      });
    }
    const mime = dataUrl[1].toLowerCase();
    const base64 = dataUrl[2].replace(/\s+/g, "");
    if (!base64 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64) || base64.length % 4 === 1) {
      throw new DocxError(`Inline image data URL is not valid base64 (${mime}).`, { code: "EIMAGE" });
    }
    const padded = base64.length % 4 === 0 ? base64 : base64 + "=".repeat(4 - base64.length % 4);
    const buffer2 = Buffer.from(padded, "base64");
    const ext2 = sniffImageExt(buffer2);
    if (!ext2) {
      throw new DocxError(`Data URL (${mime}) does not contain a valid png, jpeg, gif, bmp or webp image.`, { code: "EIMAGE" });
    }
    return { buffer: buffer2, ext: ext2, name: `image.${ext2}` };
  }
  if (/^https?:\/\//i.test(value)) {
    let response;
    try {
      response = await fetch(value, { signal: AbortSignal.timeout(3e4) });
    } catch (error) {
      throw new DocxError(`Failed to download image ${value}: ${error instanceof Error ? error.message : String(error)}`, {
        code: "EIMAGE"
      });
    }
    if (!response.ok) throw new DocxError(`Failed to download image ${value}: HTTP ${response.status}`, { code: "EIMAGE" });
    const buffer2 = Buffer.from(await response.arrayBuffer());
    if (buffer2.length > 30 * 1024 * 1024) throw new DocxError(`Image ${value} is larger than 30MB.`, { code: "EIMAGE" });
    const ext2 = sniffImageExt(buffer2) ?? extFromName(new URL(value).pathname);
    if (!ext2) throw new DocxError(`Unsupported image format at ${value}. Supported: png, jpeg, gif, bmp, webp.`, { code: "EIMAGE" });
    return { buffer: buffer2, ext: ext2, name: path3.basename(new URL(value).pathname) || `image.${ext2}` };
  }
  const filePath = path3.isAbsolute(value) ? value : path3.resolve(baseDir || process.cwd(), value);
  let buffer;
  try {
    buffer = await fs3.readFile(filePath);
  } catch (error) {
    throw new DocxError(`Image not found: "${value}" (resolved to ${filePath}): ${error instanceof Error ? error.message : String(error)}`, {
      code: "EIMAGE"
    });
  }
  const ext = sniffImageExt(buffer) ?? extFromName(filePath);
  if (!ext) {
    throw new DocxError(`Unsupported image format "${value}". Supported: png, jpeg, gif, bmp, webp.`, { code: "EIMAGE" });
  }
  return { buffer, ext, name: path3.basename(filePath) };
}
function marksToFormat(marks = {}, extra = {}) {
  const fmt = { ...extra };
  if (marks.bold) fmt.bold = true;
  if (marks.italic) fmt.italic = true;
  if (marks.underline) fmt.underline = true;
  if (marks.strike) fmt.strike = true;
  if (marks.code) {
    fmt.font = "Consolas";
    fmt.size = 10;
    fmt.shading = "F2F2F2";
    fmt.color = "1F3864";
  }
  if (marks.color) fmt.color = marks.color;
  if (marks.size) fmt.size = marks.size;
  if (marks.font) fmt.font = marks.font;
  if (marks.highlight) fmt.highlight = marks.highlight;
  if (marks.superscript) fmt.superscript = true;
  if (marks.subscript) fmt.subscript = true;
  if (marks.style) fmt.style = marks.style;
  return fmt;
}
async function tokensToNodes(tokens, ctx) {
  const nodes = [];
  const extra = ctx.extraMarks || {};
  for (const token of tokens ?? []) {
    if (!token) continue;
    if (token.type === "text") {
      const text = token.text;
      if (!text) continue;
      nodes.push(makeRun(ctx.doc, text, marksToFormat(token.marks, extra)));
    } else if (token.type === "break") {
      nodes.push(makeRun(ctx.doc, "\n", extra));
    } else if (token.type === "field") {
      const fmt = marksToFormat(token.marks, extra);
      nodes.push(...makeFieldRuns(ctx.doc, token.instr, token.placeholder || "1", fmt));
    } else if (token.type === "link") {
      const childCtx = { ...ctx, extraMarks: extra };
      const children = await tokensToNodes(token.children, childCtx);
      for (const child of children) {
        if (child.tagName !== "w:r") continue;
        const rPr = firstChild(child, "w:rPr") ?? insertOrdered(child, ctx.doc.createElement("w:rPr"), []);
        if (!firstChild(rPr, "w:rStyle")) applyRunFormat(ctx.doc, rPr, { style: "Hyperlink" });
      }
      nodes.push(makeHyperlink(ctx.doc, ctx.pkg, ctx.partPath, { href: token.href, anchor: token.anchor }, children));
    } else if (token.type === "image") {
      const loaded = await loadImage(token.src, ctx.baseDir);
      const widthCm = token.width !== void 0 ? parseLengthToCm(token.width, "cm") : void 0;
      const heightCm = token.height !== void 0 ? parseLengthToCm(token.height, "cm") : void 0;
      nodes.push(
        makeImageRun(ctx.pkg, ctx.doc, ctx.partPath, {
          buffer: loaded.buffer,
          ext: loaded.ext,
          widthCm,
          heightCm,
          alt: token.alt || loaded.name,
          name: loaded.name,
          maxWidthTwips: ctx.maxWidthTwips
        })
      );
    } else if (token.type === "math") {
      const frag = parseXmlFragment(ctx.doc, latexToOmmlXml(token.latex, false));
      for (const child of Array.from(frag.childNodes)) nodes.push(child);
    } else if (token.type === "text") {
      nodes.push(makeRun(ctx.doc, token.text, marksToFormat(token.marks, extra)));
    }
  }
  return nodes;
}
function makeTocParagraph(doc, opts = {}) {
  const minLevel = Math.min(6, Math.max(1, Number(opts.minLevel ?? 1)));
  const maxLevel = Math.min(6, Math.max(minLevel, Number(opts.maxLevel ?? 3)));
  const instr = `TOC \\o "${minLevel}-${maxLevel}"${opts.hyperlinks === false ? "" : " \\h"} \\z \\u`;
  const placeholder = opts.placeholder || "Table of Contents (right-click and choose Update Field in Word)";
  return makeParagraph(doc, { spacing: { before: 6, after: 6 } }, makeFieldRuns(doc, instr, placeholder));
}
async function renderBlocks(blocks, ctx) {
  const doc = ctx.doc;
  const out = [];
  for (const block of blocks ?? []) {
    const elements = await renderBlock(block, ctx);
    for (const el2 of elements) out.push(el2);
  }
  return out;
}
async function renderBlock(block, ctx) {
  const doc = ctx.doc;
  const baseCtx = {
    pkg: ctx.pkg,
    doc,
    partPath: ctx.partPath,
    baseDir: ctx.baseDir || process.cwd(),
    maxWidthTwips: ctx.maxWidthTwips
  };
  switch (block.type) {
    case "heading": {
      const level = Math.min(6, Math.max(1, Number(block.level) || 1));
      const runs = await tokensToNodes(block.tokens, baseCtx);
      return [
        makeParagraph(
          doc,
          {
            style: `Heading${level}`,
            outlineLevel: level - 1,
            keepNext: true,
            keepLines: true,
            spacing: { before: [17, 13, 12, 11, 10, 9][level - 1], after: [8, 6, 5, 4, 3, 3][level - 1] }
          },
          runs
        )
      ];
    }
    case "paragraph": {
      const runs = await tokensToNodes(block.tokens, baseCtx);
      const meaningful = (block.tokens ?? []).filter((t) => !(t.type === "text" && !t.text.trim()));
      const imagesOnly = meaningful.length > 0 && meaningful.every((t) => t.type === "image");
      return [makeParagraph(doc, imagesOnly ? { align: "center", spacing: { before: 4, after: 4 } } : {}, runs)];
    }
    case "code": {
      const lines = String(block.text ?? "").split("\n");
      const paragraph = makeParagraph(
        doc,
        { shading: "F2F2F2", spacing: { before: 4, after: 4, line: 1.15 }, indent: { left: 0.25, right: 0.25 } },
        [makeRun(doc, lines.join("\n"), { font: "Consolas", size: 10, color: "1F1F1F" })]
      );
      return [paragraph];
    }
    case "quote": {
      const inner = await renderBlocks(block.blocks, ctx);
      for (const el2 of inner) {
        if (el2.tagName !== "w:p") continue;
        const pPr = firstChild(el2, "w:pPr") ?? insertOrdered(el2, doc.createElement("w:pPr"), []);
        const pStyle = firstChild(pPr, "w:pStyle");
        if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "Quote");
        else if (pStyle.getAttribute("w:val") === "Normal") pStyle.setAttribute("w:val", "Quote");
      }
      return inner;
    }
    case "hr":
      return [makeParagraph(doc, { borderBottom: { val: "single", sz: 6, space: 1, color: "999999" } }, [])];
    case "pagebreak":
      return [makeParagraph(doc, {}, [makePageBreakRun(doc)])];
    case "toc": {
      setUpdateFields(ctx.pkg, true);
      return [makeTocParagraph(doc, { minLevel: 1, maxLevel: 3 })];
    }
    case "math": {
      const p = makeParagraph(doc, {});
      const frag = parseXmlFragment(doc, latexToOmmlXml(block.latex, true));
      for (const child of Array.from(frag.childNodes)) p.appendChild(child);
      return [p];
    }
    case "list": {
      const elements = [];
      const levelState = [];
      for (const item of block.items) {
        let state = levelState[item.level];
        if (!state || state.ordered !== item.ordered) {
          state = {
            ordered: item.ordered,
            numId: allocateListNum(ctx.pkg, {
              ordered: item.ordered,
              start: item.ordered ? Math.max(1, Number(item.number) || 1) : 1
            })
          };
          levelState[item.level] = state;
          for (let l = item.level + 1; l < levelState.length; l += 1) levelState[l] = void 0;
        }
        const runs = await tokensToNodes(item.tokens, baseCtx);
        elements.push(
          makeParagraph(
            doc,
            {
              style: "ListParagraph",
              numPr: { numId: state.numId, level: item.level },
              spacing: { after: 3 }
            },
            runs
          )
        );
      }
      return elements;
    }
    case "table": {
      const colCount = Math.max(1, ...block.rows.map((r) => r.length));
      const totalWidth = ctx.maxWidthTwips || 9e3;
      const colWidths = Array.from({ length: colCount }, () => Math.floor(totalWidth / colCount));
      const rows = [];
      for (let r = 0; r < block.rows.length; r += 1) {
        const isHeader = block.header && r === 0;
        const cells = [];
        for (let c = 0; c < colCount; c += 1) {
          const tokens = block.rows[r][c] ?? [];
          const runs = await tokensToNodes(tokens, { ...baseCtx, extraMarks: isHeader ? { bold: true } : {} });
          cells.push({
            paragraphs: [makeCellParagraph(doc, runs, { align: block.aligns?.[c] ?? "left", header: isHeader })]
          });
        }
        rows.push(cells);
      }
      return [makeTable(doc, { rows, header: Boolean(block.header), style: "TableGrid", colWidthsTwips: colWidths, totalWidthTwips: totalWidth })];
    }
    default: {
      if (typeof block.text === "string") return [makeParagraph(doc, {}, [makeRun(doc, block.text)])];
      return [];
    }
  }
}

// src/core/ooxml/extras.js
function ensureStylesPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.styles);
  let part = "word/styles.xml";
  if (existingRel) {
    const resolved = pkg.resolveRelTarget("word/document.xml", existingRel);
    if (resolved) part = resolved;
  }
  if (pkg.has(part)) return { part, doc: pkg.xml(part) };
  const doc = pkg.ensureXml(part, "w:styles", COMMON_XMLNS);
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.styles, target: part.replace(/^word\//, "") });
  pkg.ensureOverride(`/${part}`, CT.styles);
  return { part, doc };
}
function ensureCommentsPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.comments);
  if (existingRel) {
    const part2 = pkg.resolveRelTarget("word/document.xml", existingRel);
    if (part2 && pkg.has(part2)) {
      const doc2 = pkg.xml(part2);
      return { part: part2, doc: doc2 };
    }
  }
  let part = "word/comments.xml";
  if (existingRel) {
    const p = pkg.resolveRelTarget("word/document.xml", existingRel);
    if (p) part = p;
  }
  const doc = pkg.ensureXml(part, "w:comments", COMMON_XMLNS);
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.comments, target: part.replace(/^word\//, "") });
  pkg.ensureOverride(`/${part}`, CT.comments);
  return { part, doc };
}
function ensureFootnotesPart(pkg) {
  const existingRel = pkg.findRelSync("word/document.xml", (r) => r.type === REL.footnotes);
  if (existingRel) {
    const part2 = pkg.resolveRelTarget("word/document.xml", existingRel);
    if (part2 && pkg.has(part2)) return { part: part2, doc: pkg.xml(part2) };
  }
  let part = "word/footnotes.xml";
  if (existingRel) {
    const p = pkg.resolveRelTarget("word/document.xml", existingRel);
    if (p) part = p;
  }
  const doc = pkg.ensureXml(part, "w:footnotes", COMMON_XMLNS);
  if (!existingRel) pkg.addRelSync("word/document.xml", { type: REL.footnotes, target: part.replace(/^word\//, "") });
  pkg.ensureOverride(`/${part}`, CT.footnotes);
  if (!descendants(doc.documentElement, "w:footnote").length) {
    const sep = parseXmlFragment(
      doc,
      `<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>`
    );
    for (const node of Array.from(sep.childNodes)) doc.documentElement.appendChild(node);
  }
  return { part, doc };
}
function referencedHeaderFooterPart(pkg, sectPr, kind, type) {
  const qname = kind === "header" ? "w:headerReference" : "w:footerReference";
  for (const ref of Array.from(sectPr.getElementsByTagName(qname))) {
    if ((attr(ref, "w:type") || "default") !== type) continue;
    const rId = attr(ref, "r:id");
    const rel = pkg.findRelSync("word/document.xml", (r) => r.id === rId);
    if (rel) return pkg.resolveRelTarget("word/document.xml", rel);
  }
  return null;
}
function createHeaderFooterPart(model, kind) {
  const pkg = model.pkg;
  const prefix = kind === "header" ? "header" : "footer";
  const part = pkg.nextPartPath("word", prefix, "xml");
  const doc = pkg.ensureXml(part, kind === "header" ? "w:hdr" : "w:ftr", COMMON_XMLNS);
  const rId = pkg.addRelSync("word/document.xml", {
    type: kind === "header" ? REL.header : REL.footer,
    target: part.replace(/^word\//, "")
  });
  pkg.ensureOverride(`/${part}`, kind === "header" ? CT.header : CT.footer);
  return { part, doc, rId };
}
function setHeaderFooterRef(doc, sectPr, kind, type, rId) {
  const qname = kind === "header" ? "w:headerReference" : "w:footerReference";
  for (const ref2 of Array.from(sectPr.getElementsByTagName(qname))) {
    if ((attr(ref2, "w:type") || "default") === type) sectPr.removeChild(ref2);
  }
  const ref = el(doc, qname, { "w:type": type, "r:id": rId });
  insertOrdered(sectPr, ref, ORDER.sectPr);
}
async function fillHeaderFooterPart(model, part, partDoc, markdown, opts) {
  const root = partDoc.documentElement;
  for (const c of Array.from(root.childNodes)) root.removeChild(c);
  const content = String(markdown ?? "").trim();
  if (!content) {
    root.appendChild(partDoc.createElement("w:p"));
    return 0;
  }
  const blocks = parseMarkdown(content);
  const maxWidthTwips = getContentWidthTwips(model.ensureBodySectPr());
  const elements = await renderBlocks(blocks, {
    pkg: model.pkg,
    doc: partDoc,
    partPath: part,
    baseDir: opts.baseDir || process.cwd(),
    maxWidthTwips
  });
  for (const node of elements) {
    if (node.tagName === "w:p") {
      const pPr = firstChild(node, "w:pPr") ?? insertOrdered(node, partDoc.createElement("w:pPr"), []);
      const pStyle = firstChild(pPr, "w:pStyle");
      if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", opts.paragraphStyle);
      else if (pStyle.getAttribute("w:val") === "Normal") pStyle.setAttribute("w:val", opts.paragraphStyle);
    }
    root.appendChild(node);
  }
  return elements.length;
}
async function setHeaderFooter(model, options) {
  const pkg = model.pkg;
  const kind = options.kind;
  const type = options.type || "default";
  if (!["default", "first", "even"].includes(type)) {
    throw new DocxError(`Header/footer type "${type}" is invalid. Use "default", "first" or "even".`, { code: "EARGS" });
  }
  const sections = model.resolveSections(options.section, { defaultAll: true });
  const content = String(options.content ?? "");
  const parts = sections.map((s) => referencedHeaderFooterPart(pkg, s.sectPr, kind, type));
  const allSections = model.sections();
  let part = null;
  let rId = null;
  if (parts.every((p) => p && p === parts[0]) && parts[0]) {
    const candidate = parts[0];
    const referencing = allSections.filter((s) => referencedHeaderFooterPart(pkg, s.sectPr, kind, type) === candidate);
    const selected = new Set(sections.map((s) => s.index));
    if (referencing.every((s) => selected.has(s.index))) {
      part = candidate;
      const rel = pkg.findRelSync("word/document.xml", (r) => r.type === (kind === "header" ? REL.header : REL.footer) && pkg.resolveRelTarget("word/document.xml", r) === part);
      rId = rel ? rel.id : null;
    }
  }
  if (!part || !rId) {
    const created = createHeaderFooterPart(model, kind);
    part = created.part;
    rId = created.rId;
  }
  for (const sec of sections) {
    setHeaderFooterRef(model.doc, sec.sectPr, kind, type, rId);
    if (type === "first" && !firstChild(sec.sectPr, "w:titlePg")) {
      insertOrdered(sec.sectPr, model.doc.createElement("w:titlePg"), ORDER.sectPr);
    }
  }
  if (type === "even") setEvenAndOddHeaders(pkg, true);
  await fillHeaderFooterPart(model, part, pkg.xml(part), content, {
    baseDir: options.baseDir,
    paragraphStyle: kind === "header" ? "Header" : "Footer"
  });
  return { part, cleared: content.trim() === "" };
}
async function setWatermark(model, options) {
  const pkg = model.pkg;
  const text = String(options.text ?? "").trim();
  if (!text) throw new DocxError("Watermark text must not be empty.", { code: "EARGS" });
  const sections = model.resolveSections(options.section, { defaultAll: true });
  const partToSections = /* @__PURE__ */ new Map();
  const sectionsWithout = [];
  for (const sec of sections) {
    const part = referencedHeaderFooterPart(pkg, sec.sectPr, "header", "default");
    if (part && pkg.has(part)) {
      if (!partToSections.has(part)) partToSections.set(part, []);
      partToSections.get(part).push(sec);
    } else {
      sectionsWithout.push(sec);
    }
  }
  if (sectionsWithout.length) {
    const created = createHeaderFooterPart(model, "header");
    partToSections.set(created.part, sectionsWithout);
    for (const sec of sectionsWithout) setHeaderFooterRef(model.doc, sec.sectPr, "header", "default", created.rId);
  }
  const widthPt = options.widthPt || 415;
  const heightPt = options.heightPt || 207;
  const rotation = options.rotation ?? -45;
  const opacity = options.opacity ?? 0.35;
  const color = (options.color || "BFBFBF").replace(/^#/, "").toUpperCase();
  const fontSize = options.fontSize ?? 1;
  const font = options.font || "\u5B8B\u4F53";
  const wmXml = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape id="docxWatermark" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:${widthPt}pt;height:${heightPt}pt;rotation:${rotation};z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="${color}" stroked="f"><v:fill opacity="${opacity}"/><v:textpath style="font-family:&quot;${escapeAttr(font)}&quot;;font-size:${fontSize}pt" string="${escapeAttr(text)}"/></v:shape></w:pict></w:r></w:p>`;
  const parts = [];
  for (const [part, targetSections] of partToSections) {
    const hdr = pkg.xml(part);
    for (const drawing of Array.from(hdr.documentElement.getElementsByTagName("w:pict"))) {
      const shape = firstChild(drawing, "v:shape");
      if (shape && (attr(shape, "id") || "").startsWith("docxWatermark")) {
        const p = drawing.parentNode?.parentNode?.parentNode;
        if (p && p.tagName === "w:p" && p.parentNode) p.parentNode.removeChild(p);
      }
    }
    const frag = parseXmlFragment(hdr, wmXml);
    for (const node of Array.from(frag.childNodes)) hdr.documentElement.appendChild(node);
    parts.push(part);
    void targetSections;
  }
  return { part: parts[0], parts, text };
}
function escapeAttr(value) {
  return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// src/core/textmap.js
var INLINE_CONTAINERS = /* @__PURE__ */ new Set(["w:hyperlink", "w:ins", "w:moveTo", "w:smartTag", "w:sdtContent", "w:fldSimple"]);
var SPECIAL_RUN_CHILDREN = /* @__PURE__ */ new Set([
  "w:tab",
  "w:br",
  "w:cr",
  "w:drawing",
  "w:fldChar",
  "w:instrText",
  "w:footnoteReference",
  "w:endnoteReference",
  "w:commentReference",
  "w:sym",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:object",
  "w:pict",
  "w:ptab"
]);
function hasSpecialContent(run) {
  return childElements(run).some((c) => SPECIAL_RUN_CHILDREN.has(c.tagName));
}
function collectTextRuns(p) {
  const runs = [];
  let offset = 0;
  const visit = (container) => {
    for (const child of childElements(container)) {
      if (child.tagName === "w:r") {
        const tNodes = childElements(child).filter((c) => c.tagName === "w:t");
        const text = tNodes.map((t) => t.textContent ?? "").join("");
        const special = hasSpecialContent(child);
        if (!text && !special) continue;
        const start = offset;
        offset += text.length;
        runs.push({ node: child, parent: container, text, tNodes, special, start, end: offset });
      } else if (INLINE_CONTAINERS.has(child.tagName)) {
        visit(child);
      } else if (child.tagName === "w:sdt") {
        const content = firstChild(child, "w:sdtContent");
        if (content) visit(content);
      }
    }
  };
  visit(p);
  return { runs, text: runs.map((r) => r.text).join("") };
}
function visibleText(p) {
  let out = "";
  const visit = (node) => {
    for (const child of childElements(node)) {
      const tag = child.tagName;
      if (tag === "w:pPr" || tag === "w:rPr" || tag === "w:del" || tag === "w:moveFrom") continue;
      if (tag === "w:t") out += child.textContent ?? "";
      else if (tag === "w:tab") out += "	";
      else if (tag === "w:br" || tag === "w:cr") out += "\n";
      else if (tag === "w:noBreakHyphen") out += "-";
      else if (tag === "w:instrText" || tag === "w:delText" || tag === "w:instrText") continue;
      else if (tag === "w:drawing" || tag === "w:pict" || tag === "w:object") continue;
      else if (tag === "m:oMath" || tag === "m:oMathPara") out += ommlToText(child);
      else visit(child);
    }
  };
  visit(p);
  return out;
}
function setRunText(run, text) {
  const doc = run.ownerDocument;
  for (const child of childElements(run)) {
    if (child.tagName !== "w:rPr") run.removeChild(child);
  }
  appendRunContent(doc, run, String(text));
}
function setRunTextPreservingSpecials(run, text) {
  const doc = run.ownerDocument;
  const tNodes = childElements(run).filter((c) => c.tagName === "w:t");
  if (tNodes.length === 0) {
    if (String(text).length > 0) appendRunContent(doc, run, String(text));
    return;
  }
  const first = tNodes[0];
  const pieces = String(text).split(/(\n|\t)/);
  first.textContent = String(text);
  if (/^\s|\s$|\s{2}/.test(String(text))) first.setAttribute("xml:space", "preserve");
  else first.removeAttribute("xml:space");
  for (let i = 1; i < tNodes.length; i += 1) tNodes[i].parentNode.removeChild(tNodes[i]);
  void pieces;
}
function splitRunAtOffset(p, offset) {
  const { runs } = collectTextRuns(p);
  const hit = runs.find((r) => r.start < offset && offset < r.end);
  if (!hit) return true;
  if (hit.special) return false;
  const local = offset - hit.start;
  const leftText = hit.text.slice(0, local);
  const rightText = hit.text.slice(local);
  const right = hit.node.cloneNode(true);
  setRunText(hit.node, leftText);
  setRunText(right, rightText);
  hit.parent.insertBefore(right, hit.node.nextSibling);
  return true;
}
function isolateRange(p, start, end) {
  if (start === end) {
    const ok = splitRunAtOffset(p, start);
    return { ok, runs: [] };
  }
  const endOk = splitRunAtOffset(p, end);
  const startOk = splitRunAtOffset(p, start);
  if (!startOk || !endOk) return { ok: false, runs: [] };
  const { runs } = collectTextRuns(p);
  const covered = runs.filter((r) => r.text.length > 0 && r.start >= start && r.end <= end);
  const total = covered.reduce((sum, r) => sum + r.text.length, 0);
  return { ok: total === end - start, runs: covered };
}
function findMatchRanges(text, opts) {
  const all = opts.all !== false;
  const ranges = [];
  if (opts.regex !== void 0 && opts.regex !== null) {
    let flags = "g";
    if (!opts.matchCase) flags += "i";
    let re;
    try {
      re = new RegExp(opts.regex, flags);
    } catch (error) {
      throw new Error(`Invalid regular expression "${opts.regex}": ${error instanceof Error ? error.message : String(error)}`);
    }
    let m;
    let guard = 0;
    while ((m = re.exec(text)) !== null && guard++ < 5e3) {
      if (m[0].length === 0) {
        re.lastIndex += 1;
        if (re.lastIndex > text.length) break;
        continue;
      }
      ranges.push({ start: m.index, end: m.index + m[0].length, match: m[0], groups: m });
      if (!all) break;
    }
    return ranges;
  }
  const find = opts.find;
  if (typeof find !== "string" || find.length === 0) return [];
  const haystack = opts.matchCase === false ? text.toLowerCase() : text;
  const needle = opts.matchCase === false ? find.toLowerCase() : find;
  let from = 0;
  while (from <= haystack.length) {
    const idx = haystack.indexOf(needle, from);
    if (idx === -1) break;
    ranges.push({ start: idx, end: idx + find.length, match: text.slice(idx, idx + find.length) });
    if (!all) break;
    from = idx + Math.max(1, needle.length);
  }
  return ranges;
}
function replaceRangeInParagraph(p, start, end, replacement, opts = {}) {
  const doc = p.ownerDocument;
  const isolated = isolateRange(p, start, end);
  const replacementText = String(replacement ?? "");
  if (isolated.ok && end > start) {
    const runs2 = isolated.runs;
    const sameParent = runs2.every((r) => r.parent === runs2[0].parent);
    if (sameParent) {
      const parent = runs2[0].parent;
      const first = runs2[0];
      const firstRPr = firstChild(first.node, "w:rPr")?.cloneNode(true) ?? null;
      const stamp = () => opts.date || (/* @__PURE__ */ new Date()).toISOString().replace(/\.\d{3}Z$/, "Z");
      if (opts.trackChanges) {
        let lastDel = null;
        for (const r of runs2) {
          const del = doc.createElement("w:del");
          del.setAttribute("w:id", String(opts.nextId ? opts.nextId() : 1));
          del.setAttribute("w:author", opts.author || "opencode-docx-editor");
          del.setAttribute("w:date", stamp());
          const runNode = r.node;
          for (const t of childElements(runNode).filter((c) => c.tagName === "w:t")) {
            const delText = doc.createElement("w:delText");
            delText.setAttribute("xml:space", "preserve");
            delText.textContent = t.textContent ?? "";
            runNode.replaceChild(delText, t);
          }
          r.parent.replaceChild(del, runNode);
          del.appendChild(runNode);
          lastDel = del;
        }
        if (replacementText.length > 0) {
          const ins = doc.createElement("w:ins");
          ins.setAttribute("w:id", String(opts.nextId ? opts.nextId() : 1));
          ins.setAttribute("w:author", opts.author || "opencode-docx-editor");
          ins.setAttribute("w:date", stamp());
          const newRun = doc.createElement("w:r");
          if (firstRPr) newRun.appendChild(firstRPr);
          appendRunContent(doc, newRun, replacementText);
          ins.appendChild(newRun);
          parent.insertBefore(ins, lastDel.nextSibling);
        }
        return { changed: 1, tracked: true };
      }
      setRunText(first.node, replacementText);
      for (let i = 1; i < runs2.length; i += 1) runs2[i].parent.removeChild(runs2[i].node);
      return { changed: 1, tracked: false };
    }
  }
  if (isolated.ok && end === start) {
    const all = collectTextRuns(p).runs;
    const prev = all.filter((r) => r.end <= start && r.text.length > 0).pop();
    const newRun = doc.createElement("w:r");
    const rPr = prev ? firstChild(prev.node, "w:rPr")?.cloneNode(true) : null;
    if (rPr) newRun.appendChild(rPr);
    appendRunContent(doc, newRun, replacementText);
    if (prev) prev.parent.insertBefore(newRun, prev.node.nextSibling);
    else p.appendChild(newRun);
    return { changed: 1, tracked: false };
  }
  const { runs } = collectTextRuns(p);
  let inserted = false;
  for (const r of runs) {
    if (r.text.length === 0 || r.end <= start || r.start >= end) continue;
    const localStart = Math.max(0, start - r.start);
    const localEnd = Math.min(r.text.length, end - r.start);
    const before = r.text.slice(0, localStart);
    const after = r.text.slice(localEnd);
    const insert = inserted ? "" : replacementText;
    inserted = true;
    const newText = before + insert + after;
    if (r.special) setRunTextPreservingSpecials(r.node, newText);
    else setRunText(r.node, newText);
  }
  if (!inserted && replacementText.length > 0) {
    const before = runs.filter((r) => r.start <= start).pop();
    const newRun = doc.createElement("w:r");
    appendRunContent(doc, newRun, replacementText);
    if (before) before.parent.insertBefore(newRun, before.node.nextSibling);
    else p.appendChild(newRun);
  }
  return { changed: inserted ? 1 : 0, tracked: false };
}
function formatRangeInParagraph(p, start, end, formatting, { whole = false } = {}) {
  const doc = p.ownerDocument;
  const wholePara = whole || end <= start;
  if (!wholePara) {
    splitRunAtOffset(p, end);
    splitRunAtOffset(p, start);
  }
  const { runs } = collectTextRuns(p);
  let touched = 0;
  for (const r of runs) {
    if (!wholePara) {
      const fullyInside = r.start >= start && r.end <= end;
      const overlaps = r.start < end && r.end > start;
      if (!fullyInside && !(overlaps && r.special)) continue;
    }
    if (r.text.length === 0 && !!firstChild(r.node, "w:drawing")) continue;
    const rPr = firstChild(r.node, "w:rPr") ?? insertOrdered(r.node, doc.createElement("w:rPr"), []);
    if (formatting.clear) {
      for (const c of childElements(rPr)) rPr.removeChild(c);
    }
    applyRunFormat(doc, rPr, formatting);
    touched += 1;
  }
  return touched;
}
function paragraphStyleId(p) {
  const pPr = firstChild(p, "w:pPr");
  const pStyle = pPr ? firstChild(pPr, "w:pStyle") : null;
  return pStyle ? pStyle.getAttribute("w:val") : null;
}
function toggleOn(node) {
  if (!node) return false;
  const v = attr(node, "w:val");
  return v === null || !["0", "false", "off"].includes(String(v).toLowerCase());
}
function round2(n) {
  return Math.round(n * 100) / 100;
}
function readStyleParagraphProps(pPr) {
  if (!pPr) return null;
  const out = {};
  const jc = firstChild(pPr, "w:jc");
  if (jc) out.align = attr(jc, "w:val");
  const outline = firstChild(pPr, "w:outlineLvl");
  if (outline) {
    const v = Number(attr(outline, "w:val"));
    if (Number.isFinite(v)) out.outlineLevel = v;
  }
  for (const [tag, key] of [["w:keepNext", "keepNext"], ["w:keepLines", "keepLines"], ["w:pageBreakBefore", "pageBreakBefore"]]) {
    const el2 = firstChild(pPr, tag);
    if (el2) out[key] = toggleOn(el2);
  }
  const spacingEl = firstChild(pPr, "w:spacing");
  if (spacingEl) {
    const spacing = {};
    const before = attr(spacingEl, "w:before");
    if (before !== null) spacing.beforePt = round2(Number(before) / 20);
    const after = attr(spacingEl, "w:after");
    if (after !== null) spacing.afterPt = round2(Number(after) / 20);
    const beforeLines = attr(spacingEl, "w:beforeLines");
    if (beforeLines !== null) spacing.beforeLines = round2(Number(beforeLines) / 100);
    const afterLines = attr(spacingEl, "w:afterLines");
    if (afterLines !== null) spacing.afterLines = round2(Number(afterLines) / 100);
    const line = attr(spacingEl, "w:line");
    const lineRule = attr(spacingEl, "w:lineRule");
    if (line !== null) {
      if (lineRule && lineRule !== "auto") {
        spacing.linePt = round2(Number(line) / 20);
        spacing.lineRule = lineRule;
      } else {
        spacing.line = round2(Number(line) / 240);
        spacing.lineRule = "auto";
      }
    } else if (lineRule !== null) {
      spacing.lineRule = lineRule;
    }
    if (Object.keys(spacing).length) out.spacing = spacing;
  }
  const indEl = firstChild(pPr, "w:ind");
  if (indEl) {
    const indent = {};
    for (const [key, outKey] of [["left", "leftCm"], ["right", "rightCm"], ["firstLine", "firstLineCm"], ["hanging", "hangingCm"]]) {
      const raw = attr(indEl, `w:${key}`);
      if (raw !== null) indent[outKey] = twipsToCm(Number(raw));
    }
    if (Object.keys(indent).length) out.indent = indent;
  }
  return Object.keys(out).length ? out : null;
}
function readStyleRunProps(rPr) {
  if (!rPr) return null;
  const out = {};
  for (const [tag, key] of [
    ["w:b", "bold"],
    ["w:i", "italic"],
    ["w:strike", "strike"],
    ["w:caps", "caps"],
    ["w:smallCaps", "smallCaps"]
  ]) {
    const el2 = firstChild(rPr, tag);
    if (el2) out[key] = toggleOn(el2);
  }
  const u = firstChild(rPr, "w:u");
  if (u) out.underline = attr(u, "w:val") !== "none";
  const color = firstChild(rPr, "w:color");
  if (color && attr(color, "w:val") && attr(color, "w:val") !== "auto") out.color = String(attr(color, "w:val")).toUpperCase();
  const sz = firstChild(rPr, "w:sz") ?? firstChild(rPr, "w:szCs");
  if (sz && attr(sz, "w:val") !== null) out.sizePt = round2(Number(attr(sz, "w:val")) / 2);
  const rFonts = firstChild(rPr, "w:rFonts");
  if (rFonts) {
    const font = attr(rFonts, "w:eastAsia") || attr(rFonts, "w:ascii") || attr(rFonts, "w:hAnsi");
    if (font) out.font = font;
  }
  const hl = firstChild(rPr, "w:highlight");
  if (hl && attr(hl, "w:val")) out.highlight = attr(hl, "w:val");
  const va = firstChild(rPr, "w:vertAlign");
  if (va && attr(va, "w:val")) out.vertAlign = attr(va, "w:val");
  const shd = firstChild(rPr, "w:shd");
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.shading = String(attr(shd, "w:fill")).toUpperCase();
  const rStyle = firstChild(rPr, "w:rStyle");
  if (rStyle && attr(rStyle, "w:val")) out.style = attr(rStyle, "w:val");
  return Object.keys(out).length ? out : null;
}
function readStyles(pkg) {
  const map = /* @__PURE__ */ new Map();
  if (!pkg.has("word/styles.xml")) return map;
  const doc = pkg.xml("word/styles.xml");
  for (const style of Array.from(doc.documentElement.getElementsByTagName("w:style"))) {
    const id = style.getAttribute("w:styleId");
    if (!id) continue;
    const nameEl = firstChild(style, "w:name");
    const basedEl = firstChild(style, "w:basedOn");
    const nextEl = firstChild(style, "w:next");
    const linkEl = firstChild(style, "w:link");
    const uiPriorityEl = firstChild(style, "w:uiPriority");
    const customStyle = Boolean(firstChild(style, "w:customStyle"));
    const defaultAttr = style.getAttribute("w:default");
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
      element: style
    });
  }
  return map;
}
function styleChain(styles, styleId) {
  const chain = [];
  let cur = styleId;
  let guard = 0;
  while (cur && styles.has(cur) && guard++ < 16) {
    const s = styles.get(cur);
    chain.push(s);
    cur = s.basedOn;
  }
  return chain;
}

// src/core/read.js
function visibleTextWithFields(p) {
  let out = "";
  let field = null;
  let inResult = false;
  const visit = (node) => {
    for (const child of childElements(node)) {
      const tag = child.tagName;
      if (tag === "w:pPr" || tag === "w:rPr" || tag === "w:del" || tag === "w:moveFrom") continue;
      if (tag === "w:fldChar") {
        const type = attr(child, "w:fldCharType");
        if (type === "begin") {
          field = "";
          inResult = false;
        } else if (type === "separate") {
          if (field !== null) out += `{{${field.trim()}}}`;
          inResult = true;
        } else if (type === "end") {
          if (field !== null && !inResult) out += `{{${field.trim()}}}`;
          field = null;
          inResult = false;
        }
        continue;
      }
      if (tag === "w:instrText") {
        if (field !== null) field += child.textContent ?? "";
        continue;
      }
      if (tag === "w:t") {
        if (inResult) continue;
        out += child.textContent ?? "";
        continue;
      }
      if (tag === "w:tab") {
        out += "	";
        continue;
      }
      if (tag === "w:br" || tag === "w:cr") {
        out += "\n";
        continue;
      }
      if (tag === "w:noBreakHyphen") {
        out += "-";
        continue;
      }
      if (tag === "w:drawing") {
        const docPr = firstDescendant(child, "wp:docPr");
        const descr = docPr ? attr(docPr, "descr") : null;
        out += `[image${descr ? `:${descr}` : ""}]`;
        continue;
      }
      if (tag === "w:pict" || tag === "w:object") continue;
      if (tag === "m:oMath" || tag === "m:oMathPara") {
        out += ommlToText(child);
        continue;
      }
      visit(child);
    }
  };
  visit(p);
  return out;
}
function headingLevelOf(p, styles) {
  const pPr = firstChild(p, "w:pPr");
  if (pPr) {
    const outline = firstChild(pPr, "w:outlineLvl");
    if (outline) {
      const v = Number(attr(outline, "w:val"));
      if (Number.isFinite(v) && v >= 0 && v < 9) {
        if (v <= 5) return v + 1;
      }
    }
  }
  const styleId = paragraphStyleId(p);
  if (styleId) {
    for (const s of styleChain(styles, styleId)) {
      const m = /^heading\s*(\d)$/i.exec(s.name || "") || /^Heading(\d)$/i.exec(s.id || "");
      if (m) return Math.min(6, Number(m[1]));
      const el2 = s.element;
      const spPr = firstChild(el2, "w:pPr");
      const outline = spPr ? firstChild(spPr, "w:outlineLvl") : null;
      if (outline) {
        const v = Number(attr(outline, "w:val"));
        if (Number.isFinite(v) && v >= 0 && v <= 5) return v + 1;
      }
    }
  }
  return 0;
}
function describeRunFormat(r) {
  const rPr = firstChild(r, "w:rPr");
  if (!rPr) return {};
  const out = {};
  const toggle = (tag, key) => {
    const node = firstChild(rPr, tag);
    if (!node) return;
    const v = attr(node, "w:val");
    if (v === null || !["0", "false", "off"].includes(v.toLowerCase())) out[key] = true;
  };
  toggle("w:b", "b");
  toggle("w:i", "i");
  const u = firstChild(rPr, "w:u");
  if (u && attr(u, "w:val") !== "none") out.u = true;
  toggle("w:strike", "s");
  const color = firstChild(rPr, "w:color");
  if (color && attr(color, "w:val") && attr(color, "w:val") !== "auto") out.color = attr(color, "w:val");
  const sz = firstChild(rPr, "w:sz");
  if (sz) out.size = Number(attr(sz, "w:val")) / 2;
  const fonts = firstChild(rPr, "w:rFonts");
  if (fonts) {
    const f = attr(fonts, "w:eastAsia") || attr(fonts, "w:ascii") || attr(fonts, "w:hAnsi");
    if (f) out.font = f;
  }
  const hl = firstChild(rPr, "w:highlight");
  if (hl) out.hl = attr(hl, "w:val");
  const va = firstChild(rPr, "w:vertAlign");
  if (va) out.va = attr(va, "w:val");
  const rStyle = firstChild(rPr, "w:rStyle");
  if (rStyle) out.rStyle = attr(rStyle, "w:val");
  const shd = firstChild(rPr, "w:shd");
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.fill = attr(shd, "w:fill");
  return out;
}
function runLinkTarget(run, p, relById, pkg) {
  let cur = run.parentNode;
  while (cur && cur !== p) {
    if (cur.tagName === "w:hyperlink") {
      const anchor = attr(cur, "w:anchor");
      if (anchor) return `#${anchor}`;
      const rId = attr(cur, "r:id");
      const rel = rId ? relById.get(rId) : null;
      if (rel) return rel.target;
      return "(link)";
    }
    cur = cur.parentNode;
  }
  return null;
}
function formatRunLine(p, relById, pkg) {
  const { runs } = collectTextRuns(p);
  const out = [];
  for (const r of runs) {
    if (!r.text) continue;
    const fmt = describeRunFormat(r.node);
    const link = runLinkTarget(r.node, p, relById, pkg);
    if (link) fmt.link = link;
    if (r.special) fmt.special = true;
    out.push({ t: r.text, ...fmt });
  }
  return JSON.stringify(out);
}
function tableCellText(tc) {
  const paras = childElements(tc).filter((c) => c.tagName === "w:p");
  return paras.map((p) => visibleTextWithFields(p).replace(/\n/g, "<br>").replace(/\|/g, "\\|").trim()).join("<br>");
}
function tableCellMerge(tc) {
  const tcPr = childElements(tc).find((c) => c.tagName === "w:tcPr");
  const gsEl = tcPr ? childElements(tcPr).find((c) => c.tagName === "w:gridSpan") : null;
  const gridSpan = Math.max(1, Number(gsEl ? attr(gsEl, "w:val") : 1) || 1);
  const vmEl = tcPr ? childElements(tcPr).find((c) => c.tagName === "w:vMerge") : null;
  const vMerge = vmEl ? attr(vmEl, "w:val") || "continue" : null;
  return { gridSpan, vMerge };
}
function describeTable(tbl) {
  const rows = childElements(tbl).filter((c) => c.tagName === "w:tr");
  const grid = [];
  let colCount = 0;
  for (const tr of rows) {
    const cells = childElements(tr).filter((c) => c.tagName === "w:tc");
    const row = [];
    for (const tc of cells) {
      const { gridSpan, vMerge } = tableCellMerge(tc);
      const text = vMerge === "continue" ? "" : tableCellText(tc);
      row.push(text);
      for (let i = 1; i < gridSpan; i += 1) row.push("");
    }
    colCount = Math.max(colCount, row.length);
    grid.push(row);
  }
  const lines = [];
  for (const [rowIndex, row] of grid.entries()) {
    const padded = [...row];
    while (padded.length < colCount) padded.push("");
    lines.push(`  | ${padded.join(" | ")} |`);
    if (rowIndex === 0) lines.push(`  | ${padded.map(() => "---").join(" | ")} |`);
  }
  return { rowCount: rows.length, colCount, lines };
}
function headerFooterRefs(doc, relById, pkg, kind) {
  const relType = kind === "header" ? REL.header : REL.footer;
  const out = [];
  for (const ref of Array.from(doc.documentElement.getElementsByTagName(kind === "header" ? "w:headerReference" : "w:footerReference"))) {
    const rId = attr(ref, "r:id");
    const rel = rId ? relById.get(rId) : null;
    const type = attr(ref, "w:type") || "default";
    if (!rel) continue;
    const part = pkg.resolveRelTarget("word/document.xml", rel);
    out.push({ type, part, rId });
  }
  return out;
}
function describePartText(pkg, part) {
  if (!part || !pkg.has(part)) return "";
  const doc = pkg.xml(part);
  const root = doc.documentElement;
  const paras = Array.from(root.getElementsByTagName("w:p"));
  return paras.map((p) => visibleTextWithFields(p)).filter((t) => t.trim().length > 0).join("\n").trim();
}
function readCoreMetadata(pkg) {
  if (!pkg.has("docProps/core.xml")) return null;
  const doc = pkg.xml("docProps/core.xml");
  const text = (tag) => firstDescendant(doc.documentElement, tag)?.textContent?.trim() || null;
  return {
    title: text("dc:title"),
    creator: text("dc:creator"),
    lastModifiedBy: text("cp:lastModifiedBy"),
    created: text("dcterms:created"),
    modified: text("dcterms:modified")
  };
}
function describeStyleSummary(style) {
  const parts = [];
  const r = style.rPr;
  if (r) {
    if (r.sizePt !== void 0) parts.push(`${r.sizePt}pt`);
    if (r.bold === true) parts.push("bold");
    if (r.italic === true) parts.push("italic");
    if (r.underline === true) parts.push("underline");
    if (r.strike === true) parts.push("strike");
    if (r.color) parts.push(`color=${r.color}`);
    if (r.font) parts.push(`font=${r.font}`);
    if (r.highlight) parts.push(`highlight=${r.highlight}`);
    if (r.vertAlign) parts.push(`vertAlign=${r.vertAlign}`);
    if (r.shading) parts.push(`shading=${r.shading}`);
    if (r.style) parts.push(`rStyle=${r.style}`);
  }
  const p = style.pPr;
  if (p) {
    if (p.outlineLevel !== void 0) parts.push(`outline=${p.outlineLevel}`);
    if (p.align) parts.push(`align=${p.align}`);
    if (p.keepNext) parts.push("keepNext");
    if (p.keepLines) parts.push("keepLines");
    if (p.pageBreakBefore) parts.push("pageBreakBefore");
    if (p.spacing) {
      const s = p.spacing;
      const bits = [];
      if (s.beforePt !== void 0) bits.push(`before=${s.beforePt}pt`);
      if (s.afterPt !== void 0) bits.push(`after=${s.afterPt}pt`);
      if (s.beforeLines !== void 0) bits.push(`beforeLines=${s.beforeLines}`);
      if (s.afterLines !== void 0) bits.push(`afterLines=${s.afterLines}`);
      if (s.linePt !== void 0) bits.push(`line=${s.linePt}pt(${s.lineRule})`);
      else if (s.line !== void 0) bits.push(`line=${s.line}`);
      if (bits.length) parts.push(`spacing ${bits.join(" ")}`);
    }
    if (p.indent) {
      const i = p.indent;
      const bits = [];
      if (i.leftCm !== void 0) bits.push(`left=${i.leftCm}cm`);
      if (i.rightCm !== void 0) bits.push(`right=${i.rightCm}cm`);
      if (i.firstLineCm !== void 0) bits.push(`firstLine=${i.firstLineCm}cm`);
      if (i.hangingCm !== void 0) bits.push(`hanging=${i.hangingCm}cm`);
      if (bits.length) parts.push(`indent ${bits.join(" ")}`);
    }
  }
  if (style.basedOn) parts.push(`basedOn=${style.basedOn}`);
  if (style.next) parts.push(`next=${style.next}`);
  if (style.link) parts.push(`link=${style.link}`);
  if (style.customStyle) parts.push("custom");
  return parts.join(", ") || "(no explicit properties)";
}
async function describeDocx(model, opts = {}) {
  const pkg = model.pkg;
  const doc = model.doc;
  const detail = opts.detail || "text";
  const styles = readStyles(pkg);
  const numbering = readNumberingMap(pkg);
  const rels = await pkg.getRels("word/document.xml");
  const relById = new Map(rels.map((r) => [r.id, r]));
  const blocks = model.blocks();
  const paragraphs = blocks.filter((b) => b.tagName === "w:p").length;
  const tables = blocks.filter((b) => b.tagName === "w:tbl").length;
  const images = Array.from(doc.documentElement.getElementsByTagName("w:drawing")).length;
  const sections = model.sections();
  const from = Math.max(1, Number(opts.from) || 1);
  const to = Math.min(blocks.length, Number(opts.to) || blocks.length);
  const lines = [];
  const parts = [pkg.filePath ? pkg.filePath.replace(/\\/g, "/").split("/").pop() : "document.docx"];
  lines.push(`File: ${parts[0]} (.docx)`);
  lines.push(`Blocks: ${blocks.length} (${paragraphs} paragraph(s), ${tables} table(s)), images: ${images}, sections: ${sections.length}`);
  lines.push("");
  let printed = 0;
  for (let i = 0; i < blocks.length; i += 1) {
    const index = i + 1;
    if (index < from || index > to) continue;
    const block = blocks[i];
    if (block.tagName === "w:p") {
      const styleId = paragraphStyleId(block);
      const heading = headingLevelOf(block, styles);
      if (detail === "outline" && !heading) continue;
      let label = "P";
      let styleName = styleId || "Normal";
      if (heading) {
        label = `H${heading}`;
        styleName = styleId || `Heading${heading}`;
      } else if (styleId) {
        const s = styles.get(styleId) || [...styles.values()].find((x) => x.name === styleId);
        styleName = s ? s.name : styleId;
        if (/^(Title|Subtitle|Quote|IntenseQuote|Caption|TOC\d?)$/i.test(styleName)) label = styleName;
        else if (/^ListParagraph$/i.test(styleName) || /list/i.test(styleName)) label = "List";
        else label = `P[${styleName}]`;
      }
      const pPr = firstChild(block, "w:pPr");
      const breakSectPr = pPr ? firstChild(pPr, "w:sectPr") : null;
      let breakType = null;
      if (breakSectPr) {
        const endingSection = sections.find((sec) => sec.endBlock === index && sec.paragraph === block);
        const nextSection = endingSection ? sections[endingSection.index] : null;
        const typeSource = nextSection?.sectPr ?? breakSectPr;
        breakType = readPageSetup(typeSource)?.breakType ?? "nextPage";
      }
      const numPr = pPr ? firstChild(pPr, "w:numPr") : null;
      let listInfo = "";
      if (numPr) {
        const ilvl = Number(attr(firstChild(numPr, "w:ilvl") ?? numPr, "w:val") ?? 0);
        const numId = Number(attr(firstChild(numPr, "w:numId") ?? numPr, "w:val") ?? 0);
        const def = numbering.get(numId);
        const lvl = def?.levels?.[ilvl];
        const prefix = lvl ? lvl.numFmt === "bullet" ? "bullet" : `${lvl.numFmt}${lvl.lvlText ? ` ${lvl.lvlText}` : ""}` : "list";
        listInfo = ` [list level=${ilvl + 1} ${prefix}]`;
      }
      let text = visibleTextWithFields(block);
      const trimmed = text.replace(/\s+$/, "");
      let displayText;
      if (trimmed.length) {
        displayText = trimmed.replace(/\n/g, "\\n");
        if (breakType) displayText += ` [section break: ${breakType}]`;
      } else if (breakType) {
        displayText = `[section break: ${breakType}]`;
      } else {
        displayText = "(empty)";
      }
      let line = `[${index}] ${label}${listInfo}: ${displayText}`;
      if (detail === "runs") line += `
    runs=${formatRunLine(block, relById, pkg)}`;
      lines.push(line);
      printed += 1;
    } else if (block.tagName === "w:tbl") {
      const info = describeTable(block);
      lines.push(`[${index}] TABLE ${info.rowCount}x${info.colCount}:`);
      if (detail !== "outline") lines.push(...info.lines);
      printed += 1;
    } else {
      const text = visibleText(block);
      lines.push(`[${index}] SDT: ${text.trim() || "(empty)"}`);
      printed += 1;
    }
  }
  if (printed === 0) lines.push(detail === "outline" ? "(no headings in range)" : "(no blocks in range)");
  lines.push("");
  const include = Array.isArray(opts.include) ? new Set(opts.include) : null;
  const wants = (key) => include ? include.has(key) : key !== "styles";
  if (wants("sections")) {
    lines.push("Sections:");
    for (const sec of sections) {
      const info = readPageSetup(sec.sectPr);
      const size = info?.size;
      const sizeStr = size ? `${size.name ? size.name + " " : ""}${size.widthCm}\xD7${size.heightCm}cm ${size.orientation}` : "unknown size";
      const m = info?.margins;
      const mStr = m ? `margins T${m.top} R${m.right} B${m.bottom} L${m.left}cm (header ${m.header}, footer ${m.footer}, gutter ${m.gutter})` : "margins unknown";
      const pn = info?.pageNumbering;
      let pnStr = "page numbering default";
      if (pn?.explicit) {
        const bits = [];
        if (pn.start !== null) bits.push(`start=${pn.start}`);
        bits.push(`fmt=${pn.format}`);
        pnStr = `page numbering ${bits.join(" ")}`;
      }
      lines.push(`- Section ${sec.index}: ${sizeStr}, ${mStr}, blocks ${sec.startBlock}..${sec.endBlock}, break=${info?.breakType}${info?.titlePage ? ", different first page" : ""}, ${pnStr}`);
    }
  }
  if (wants("headers")) {
    const refs = headerFooterRefs(doc, relById, pkg, "header");
    const seen = /* @__PURE__ */ new Set();
    const unique = refs.filter((r) => {
      const key = `${r.type}|${r.part}`;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    if (unique.length) {
      lines.push("Headers:");
      for (const ref of unique) {
        const text = describePartText(pkg, ref.part);
        lines.push(`- ${ref.type} (${ref.part}): ${text ? text.replace(/\n/g, " / ") : "(empty)"}`);
      }
    }
  }
  if (wants("footers")) {
    const refs = headerFooterRefs(doc, relById, pkg, "footer");
    const seen = /* @__PURE__ */ new Set();
    const unique = refs.filter((r) => {
      const key = `${r.type}|${r.part}`;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    if (unique.length) {
      lines.push("Footers:");
      for (const ref of unique) {
        const text = describePartText(pkg, ref.part);
        lines.push(`- ${ref.type} (${ref.part}): ${text ? text.replace(/\n/g, " / ") : "(empty)"}`);
      }
    }
  }
  if (wants("comments")) {
    const rel = rels.find((r) => r.type === REL.comments);
    const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null;
    if (part && pkg.has(part)) {
      const cdoc = pkg.xml(part);
      const comments = Array.from(cdoc.documentElement.getElementsByTagName("w:comment"));
      if (comments.length) {
        lines.push(`Comments (${comments.length}):`);
        for (const c of comments) {
          const paras = childElements(c).filter((x) => x.tagName === "w:p");
          const text = paras.map((p) => visibleText(p)).join(" / ");
          lines.push(`- #${attr(c, "w:id")} [${attr(c, "w:author") || "unknown"}${attr(c, "w:date") ? `, ${attr(c, "w:date")}` : ""}]: ${text}`);
        }
      }
    }
  }
  if (wants("footnotes")) {
    const rel = rels.find((r) => r.type === REL.footnotes);
    const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null;
    if (part && pkg.has(part)) {
      const fdoc = pkg.xml(part);
      const notes = Array.from(fdoc.documentElement.getElementsByTagName("w:footnote")).filter((n) => Number(attr(n, "w:id") ?? 0) > 0);
      if (notes.length) {
        lines.push(`Footnotes (${notes.length}):`);
        for (const n of notes) {
          const paras = childElements(n).filter((x) => x.tagName === "w:p");
          const text = paras.map((p) => visibleText(p)).join(" / ");
          lines.push(`- [^${attr(n, "w:id")}]: ${text}`);
        }
      }
    }
  }
  if (wants("metadata")) {
    const meta = readCoreMetadata(pkg);
    if (meta) {
      const entries = Object.entries(meta).filter(([, v]) => v);
      if (entries.length) lines.push("Metadata: " + entries.map(([k, v]) => `${k}=${v}`).join(", "));
    }
  }
  if (include && include.has("styles")) {
    const allStyles = [...styles.values()];
    const paraStyles = allStyles.filter((s) => s.type === "paragraph");
    if (paraStyles.length) {
      lines.push(`Paragraph styles (${paraStyles.length}):`);
      for (const style of paraStyles) {
        const tag = style.default ? ", default" : "";
        lines.push(`- ${style.name} (${style.id}${tag}): ${describeStyleSummary(style)}`);
      }
    }
    const charStyles = allStyles.filter((s) => s.type === "character" && !s.default);
    if (charStyles.length) {
      lines.push(`Character styles (${charStyles.length}):`);
      for (const style of charStyles) {
        lines.push(`- ${style.name} (${style.id}): ${describeStyleSummary(style)}`);
      }
    }
    const tableStyles = allStyles.filter((s) => s.type === "table").map((s) => s.id);
    if (tableStyles.length) lines.push(`Table styles: ${tableStyles.join(", ")}`);
  }
  return lines.join("\n");
}
async function readLegacyDoc(filePath) {
  let WordExtractor;
  try {
    const mod = await import("word-extractor");
    WordExtractor = mod.default ?? mod;
  } catch (error) {
    throw new DocxError(`word-extractor is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" });
  }
  const extractor = new WordExtractor();
  let doc;
  try {
    doc = await extractor.extract(filePath);
  } catch (error) {
    throw new DocxError(`Failed to read legacy .doc file: ${error instanceof Error ? error.message : String(error)}`, {
      code: "EFORMAT"
    });
  }
  const section = (label, value) => {
    if (value === void 0 || value === null) return [];
    let text = "";
    if (typeof value === "string") text = value;
    else if (typeof value === "object") {
      const vals = Object.values(value).filter((v) => typeof v === "string" && v.trim());
      text = vals.join("\n");
    }
    if (!text.trim()) return [];
    return [`--- ${label} ---`, text.trim().replace(/\r\n?/g, "\n"), ""];
  };
  const lines = [
    `File: ${filePath.replace(/\\/g, "/").split("/").pop()} (legacy binary .doc \u2014 read-only)`,
    "Note: legacy .doc only supports plain-text extraction here. Convert it to .docx (Microsoft Word / WPS / LibreOffice) to edit it.",
    "",
    ...section("Body", doc.getBody()),
    ...section("Headers", doc.getHeaders?.()),
    ...section("Footers", doc.getFooters?.()),
    ...section("Footnotes", doc.getFootnotes?.()),
    ...section("Endnotes", doc.getEndnotes?.()),
    ...section("Text boxes", doc.getTextboxes?.())
  ];
  return lines.join("\n");
}

// src/core/ops.js
var RUN_FORMAT_KEYS = ["bold", "italic", "underline", "strike", "color", "size", "font", "highlight", "superscript", "subscript", "clear"];
function pickRunFormat(input) {
  const out = {};
  if (!input || typeof input !== "object") return out;
  for (const key of RUN_FORMAT_KEYS) {
    if (input[key] !== void 0) out[key] = input[key];
  }
  if (input.underlineStyle !== void 0) out.underline = input.underlineStyle;
  return out;
}
function runFormatFromRun(run) {
  const fmt = pickRunFormat(run);
  if (run.code) {
    fmt.font = "Consolas";
    fmt.size = 10;
    fmt.shading = "F2F2F2";
    fmt.color = "1F3864";
  }
  if (run.style) fmt.style = run.style;
  return fmt;
}
function ensurePPr(p) {
  const doc = p.ownerDocument;
  let pPr = firstChild(p, "w:pPr");
  if (!pPr) {
    pPr = doc.createElement("w:pPr");
    p.insertBefore(pPr, p.firstChild);
  }
  return pPr;
}
function resolveParagraph(model, index) {
  const block = model.blockAt(index);
  if (block.tagName !== "w:p") {
    const kind = block.tagName === "w:tbl" ? "a table" : "not a paragraph";
    throw new DocxError(`Block ${index} is ${kind}; this operation requires a paragraph block.`, {
      code: "EINDEX",
      hint: "Use docx_read to find paragraph block numbers (labels starting with P, H1..H6, List, Title, Quote)."
    });
  }
  return block;
}
function bodyParagraphs(model) {
  return Array.from(model.doc.documentElement.getElementsByTagName("w:p"));
}
function blockContext(model, baseDir) {
  return {
    pkg: model.pkg,
    doc: model.doc,
    partPath: "word/document.xml",
    baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(model.doc))
  };
}
async function structuredRunsToNodes(runs, ctx, baseFmt = {}) {
  const doc = ctx.doc;
  const nodes = [];
  for (const raw of runs ?? []) {
    if (raw === null || raw === void 0) continue;
    if (typeof raw === "string") {
      nodes.push(makeRun(doc, raw, baseFmt));
      continue;
    }
    if (typeof raw !== "object") continue;
    if (raw.type === "break") {
      nodes.push(makeRun(doc, "\n", baseFmt));
      continue;
    }
    if (raw.type === "field") {
      nodes.push(...makeFieldRuns(doc, String(raw.instr ?? "PAGE"), String(raw.placeholder ?? "1"), { ...baseFmt, ...runFormatFromRun(raw) }));
      continue;
    }
    const fmt = { ...baseFmt, ...runFormatFromRun(raw) };
    const text = String(raw.text ?? raw.t ?? "");
    const run = makeRun(doc, text, fmt);
    if (raw.href !== void 0 || raw.anchor !== void 0) {
      const rPr = firstChild(run, "w:rPr") ?? insertOrdered(run, doc.createElement("w:rPr"), []);
      if (!firstChild(rPr, "w:rStyle") && !raw.style) {
        applyRunFormat(doc, rPr, { style: "Hyperlink" });
      }
      nodes.push(makeHyperlink(doc, ctx.pkg, ctx.partPath, { href: raw.href, anchor: raw.anchor }, [run]));
    } else {
      nodes.push(run);
    }
  }
  return nodes;
}
function paragraphPropOptions(op) {
  const props = {};
  if (op.style !== void 0) props.style = op.style;
  if (op.align !== void 0) props.align = op.align;
  if (op.spacing !== void 0) props.spacing = op.spacing;
  if (op.indent !== void 0) props.indent = op.indent;
  if (op.outlineLevel !== void 0) props.outlineLevel = op.outlineLevel;
  if (op.pageBreakBefore !== void 0) props.pageBreakBefore = op.pageBreakBefore === null ? null : Boolean(op.pageBreakBefore);
  if (op.keepNext !== void 0) props.keepNext = op.keepNext === null ? null : Boolean(op.keepNext);
  if (op.keepLines !== void 0) props.keepLines = op.keepLines === null ? null : Boolean(op.keepLines);
  if (op.borderBottom !== void 0) props.borderBottom = op.borderBottom;
  if (op.shading !== void 0) props.shading = op.shading;
  return props;
}
function applyParagraphPropRemovals(doc, pPr, op) {
  if (op.borderBottom === null || op.borderBottom === false) {
    const pBdr = firstChild(pPr, "w:pBdr");
    const bottom = pBdr ? firstChild(pBdr, "w:bottom") : null;
    if (bottom) pBdr.removeChild(bottom);
    if (pBdr && childElements(pBdr).length === 0) pPr.removeChild(pBdr);
  }
  if (op.shading === null || op.shading === false) {
    const shd = firstChild(pPr, "w:shd");
    if (shd) pPr.removeChild(shd);
  }
}
var PARAGRAPH_PROP_ALIASES = {
  indent: ["w:ind"],
  spacing: ["w:spacing"],
  jc: ["w:jc"],
  align: ["w:jc"],
  alignment: ["w:jc"],
  keepnext: ["w:keepNext"],
  keeplines: ["w:keepLines"],
  pagebreakbefore: ["w:pageBreakBefore"],
  numpr: ["w:numPr"],
  list: ["w:numPr"],
  borderbottom: ["w:pBdr"],
  borders: ["w:pBdr"],
  pbdr: ["w:pBdr"],
  shading: ["w:shd"],
  shd: ["w:shd"],
  outlinelevel: ["w:outlineLvl"],
  outlinelvl: ["w:outlineLvl"],
  tabs: ["w:tabs"],
  widowcontrol: ["w:widowControl"],
  contextualspacing: ["w:contextualSpacing"],
  suppresslinenumbers: ["w:suppressLineNumbers"],
  suppressautohyphens: ["w:suppressAutoHyphens"],
  kinsoku: ["w:kinsoku"],
  wordwrap: ["w:wordWrap"],
  overflowpunct: ["w:overflowPunct"],
  toplinepunct: ["w:topLinePunct"],
  autospacede: ["w:autoSpaceDE"],
  autospacedn: ["w:autoSpaceDN"],
  bidi: ["w:bidi"],
  adjustrightind: ["w:adjustRightInd"],
  snaptogrid: ["w:snapToGrid"],
  framepr: ["w:framePr"],
  frame: ["w:framePr"],
  textdirection: ["w:textDirection"],
  textalignment: ["w:textAlignment"],
  mirrorindents: ["w:mirrorIndents"]
};
var RUN_PROP_ALIASES = {
  bold: ["w:b", "w:bCs"],
  b: ["w:b", "w:bCs"],
  italic: ["w:i", "w:iCs"],
  i: ["w:i", "w:iCs"],
  underline: ["w:u"],
  u: ["w:u"],
  strike: ["w:strike"],
  strikethrough: ["w:strike"],
  dstrike: ["w:dstrike"],
  color: ["w:color"],
  size: ["w:sz", "w:szCs"],
  fontsize: ["w:sz", "w:szCs"],
  sz: ["w:sz", "w:szCs"],
  font: ["w:rFonts"],
  rfonts: ["w:rFonts"],
  rfont: ["w:rFonts"],
  highlight: ["w:highlight"],
  superscript: ["w:vertAlign"],
  subscript: ["w:vertAlign"],
  vertalign: ["w:vertAlign"],
  shading: ["w:shd"],
  fill: ["w:shd"],
  shd: ["w:shd"],
  style: ["w:rStyle"],
  rstyle: ["w:rStyle"],
  caps: ["w:caps"],
  smallcaps: ["w:smallCaps"],
  outline: ["w:outline"],
  shadow: ["w:shadow"],
  emboss: ["w:emboss"],
  imprint: ["w:imprint"],
  noproof: ["w:noProof"],
  vanish: ["w:vanish"],
  webhidden: ["w:webHidden"],
  spacing: ["w:spacing"],
  kern: ["w:kern"],
  position: ["w:position"],
  rtl: ["w:rtl"],
  cs: ["w:cs"],
  em: ["w:em"],
  lang: ["w:lang"],
  effect: ["w:effect"],
  bdr: ["w:bdr"],
  fittext: ["w:fitText"],
  eastasianlayout: ["w:eastAsianLayout"]
};
function lookupPropAliases(map, name) {
  const raw = String(name ?? "").trim();
  if (!raw) return null;
  if (raw.startsWith("w:")) return [raw];
  return map[raw.toLowerCase()] ?? null;
}
function resolvePropTags(map, name, kind) {
  const tags = lookupPropAliases(map, name);
  if (!tags) {
    const examples = kind === "paragraph" ? "indent, spacing, align, keepNext, keepLines, pageBreakBefore, numPr, borderBottom, shading, outlineLevel" : "bold, italic, underline, strike, color, size, font, highlight, superscript, subscript, style";
    throw new DocxError(`Unknown ${kind} property "${name}". Examples: ${examples}.`, { code: "EARGS" });
  }
  return tags;
}
function asNameList(value) {
  if (value === void 0 || value === null) return [];
  return Array.isArray(value) ? value : [value];
}
function resolveClearFormattingSpec(op) {
  const mode = op.clearDirectFormatting;
  if (mode === void 0 || mode === null || mode === false) return null;
  if (mode === true) {
    const keepPara = /* @__PURE__ */ new Set(["w:pStyle", "w:sectPr"]);
    for (const name of asNameList(op.keepParagraphProps)) {
      for (const tag of resolvePropTags(PARAGRAPH_PROP_ALIASES, name, "paragraph")) keepPara.add(tag);
    }
    const keepRun = /* @__PURE__ */ new Set(["w:rStyle"]);
    for (const name of asNameList(op.keepRunProps)) {
      for (const tag of resolvePropTags(RUN_PROP_ALIASES, name, "run")) keepRun.add(tag);
    }
    const clearRun = op.clearRunFormatting !== false;
    return { allParagraph: true, allRun: clearRun, keepPara, keepRun, paraTags: [], runTags: [] };
  }
  if (Array.isArray(mode)) {
    const paraTags = /* @__PURE__ */ new Set();
    const runTags = /* @__PURE__ */ new Set();
    for (const name of mode) {
      const p = lookupPropAliases(PARAGRAPH_PROP_ALIASES, name);
      const r = lookupPropAliases(RUN_PROP_ALIASES, name);
      if (!p && !r) {
        throw new DocxError(
          `Unknown property "${name}" in clearDirectFormatting. Use paragraph properties (indent, spacing, align, keepNext, ...) or run properties (bold, italic, color, size, font, ...).`,
          { code: "EARGS" }
        );
      }
      if (p) for (const tag of p) paraTags.add(tag);
      if (r) for (const tag of r) runTags.add(tag);
    }
    return { allParagraph: false, allRun: false, keepPara: /* @__PURE__ */ new Set(), keepRun: /* @__PURE__ */ new Set(), paraTags: [...paraTags], runTags: [...runTags] };
  }
  throw new DocxError('clearDirectFormatting must be true, false or an array of property names (e.g. ["indent","spacing","bold"]).', {
    code: "EARGS"
  });
}
function collectParagraphRuns(p) {
  const runs = [];
  const visit = (node) => {
    for (const child of childElements(node)) {
      if (child.tagName === "w:r") runs.push(child);
      else if (child.tagName === "w:p" || child.tagName === "w:pPr" || child.tagName === "w:rPr" || child.tagName === "w:del" || child.tagName === "w:moveFrom") {
        continue;
      } else {
        visit(child);
      }
    }
  };
  visit(p);
  return runs;
}
function applyClearDirectFormatting(doc, p, op) {
  const spec = resolveClearFormattingSpec(op);
  if (!spec) return null;
  const cleared = { paragraphProps: [], runs: 0 };
  const pPr = firstChild(p, "w:pPr");
  if (pPr) {
    const removed = /* @__PURE__ */ new Set();
    if (spec.allParagraph) {
      for (const child of childElements(pPr)) {
        if (spec.keepPara.has(child.tagName)) continue;
        removed.add(child.tagName.replace(/^w:/, ""));
        pPr.removeChild(child);
      }
    } else {
      for (const tag of spec.paraTags) {
        for (const child of childElements(pPr).filter((c) => c.tagName === tag)) {
          removed.add(tag.replace(/^w:/, ""));
          pPr.removeChild(child);
        }
      }
    }
    if (removed.size) cleared.paragraphProps = [...removed];
    if ((pPr.attributes?.length ?? 0) === 0 && childElements(pPr).length === 0) p.removeChild(pPr);
  }
  if (spec.allRun || spec.runTags.length) {
    let touched = 0;
    for (const run of collectParagraphRuns(p)) {
      const rPr = firstChild(run, "w:rPr");
      if (!rPr) continue;
      let removedAny = false;
      if (spec.allRun) {
        for (const child of childElements(rPr)) {
          if (spec.keepRun.has(child.tagName)) continue;
          rPr.removeChild(child);
          removedAny = true;
        }
      } else {
        for (const tag of spec.runTags) {
          for (const child of childElements(rPr).filter((c) => c.tagName === tag)) {
            rPr.removeChild(child);
            removedAny = true;
          }
        }
      }
      if (!removedAny) continue;
      touched += 1;
      if ((rPr.attributes?.length ?? 0) === 0 && childElements(rPr).length === 0) run.removeChild(rPr);
    }
    cleared.runs = touched;
  }
  return cleared;
}
async function inlineContentToRuns(op, ctx, baseFmt) {
  const doc = ctx.doc;
  if (Array.isArray(op.runs)) {
    return structuredRunsToNodes(op.runs, ctx, baseFmt);
  }
  if (typeof op.markdown === "string") {
    if (op.markdown.trim() === "") return [];
    const tokens = parseInline(op.markdown.replace(/\r\n?/g, "\n"));
    return tokensToNodes(tokens, { ...ctx, extraMarks: baseFmt });
  }
  if (typeof op.text === "string") {
    if (op.text === "") return [];
    return [makeRun(doc, op.text, baseFmt)];
  }
  return null;
}
function insertElements(model, elements, index) {
  const firstIndex = model.insertElements(elements, index);
  return { firstIndex, inserted: elements.length };
}
function setSectPrType(doc, sectPr, type) {
  const allowed = /* @__PURE__ */ new Set(["nextPage", "continuous", "evenPage", "oddPage", "nextColumn"]);
  if (!allowed.has(type)) {
    throw new DocxError(`Invalid section break type "${type}". Use nextPage, continuous, evenPage, oddPage or nextColumn.`, {
      code: "EARGS"
    });
  }
  const existing = firstChild(sectPr, "w:type");
  if (existing) existing.setAttribute("w:val", type);
  else insertOrdered(sectPr, el(doc, "w:type", { "w:val": type }), ORDER.sectPr);
}
function tableRows(tbl) {
  return childElements(tbl).filter((c) => c.tagName === "w:tr");
}
function rowCells(tr) {
  return childElements(tr).filter((c) => c.tagName === "w:tc");
}
function tableColWidths(tbl) {
  const grid = firstChild(tbl, "w:tblGrid");
  if (grid) {
    const widths = childElements(grid).filter((c) => c.tagName === "w:gridCol").map((c) => Number(attr(c, "w:w") ?? 0)).filter((n) => n > 0);
    if (widths.length) return widths;
  }
  const firstRow = tableRows(tbl)[0];
  if (!firstRow) return [];
  return rowCells(firstRow).map((tc) => {
    const tcPr = firstChild(tc, "w:tcPr");
    const tcW = tcPr ? firstChild(tcPr, "w:tcW") : null;
    return Number(tcW ? attr(tcW, "w:w") : 0) || 2e3;
  });
}
async function buildTableRow(doc, values, { colWidths, header, aligns }, ctx) {
  const tr = doc.createElement("w:tr");
  insertOrdered(tr, doc.createElement("w:trPr"), []);
  for (let colIndex = 0; colIndex < values.length; colIndex += 1) {
    const raw = values[colIndex];
    const tc = doc.createElement("w:tc");
    const tcPr = insertOrdered(tc, doc.createElement("w:tcPr"), []);
    const tcW = ensureChild(tcPr, "w:tcW", ORDER.tcPr);
    tcW.setAttribute("w:w", String(colWidths[colIndex] ?? colWidths[colWidths.length - 1] ?? 2e3));
    tcW.setAttribute("w:type", "dxa");
    if (header) {
      const shd = ensureChild(tcPr, "w:shd", ORDER.tcPr);
      shd.setAttribute("w:val", "clear");
      shd.setAttribute("w:color", "auto");
      shd.setAttribute("w:fill", "E8EDF5");
    }
    ensureChild(tcPr, "w:vAlign", ORDER.tcPr).setAttribute("w:val", "center");
    const content = raw && typeof raw === "object" ? raw.markdown ?? raw.text ?? "" : String(raw ?? "");
    const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"));
    const runs = await tokensToNodes(tokens, { ...ctx, extraMarks: header ? { bold: true } : {} });
    const align = raw && typeof raw === "object" && raw.align || aligns?.[colIndex] || "left";
    tc.appendChild(makeCellParagraph(doc, runs, { align, header }));
    tr.appendChild(tc);
  }
  return tr;
}
async function opInsertMarkdown(model, op, env) {
  const markdown = String(op.markdown ?? "");
  if (!markdown.trim()) throw new DocxError("insert_markdown requires non-empty markdown.", { code: "EARGS" });
  const ctx = blockContext(model, env.baseDir);
  const blocks = parseMarkdown(markdown);
  const elements = await renderBlocks(blocks, ctx);
  if (op.style) {
    for (const node of elements) {
      if (node.tagName !== "w:p") continue;
      const pPr = ensurePPr(node);
      const pStyle = firstChild(pPr, "w:pStyle");
      if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", String(op.style));
    }
  }
  const info = insertElements(model, elements, op.index);
  return { ...info, firstIndex: info.firstIndex };
}
async function opInsertHeading(model, op, env) {
  const level = Number(op.level);
  if (!Number.isInteger(level) || level < 1 || level > 6) {
    throw new DocxError(`insert_heading requires level 1..6 (got ${JSON.stringify(op.level)}).`, { code: "EARGS" });
  }
  const ctx = blockContext(model, env.baseDir);
  const tokens = parseInline(String(op.text ?? ""));
  const elements = await renderBlocks([{ type: "heading", level, tokens }], ctx);
  return insertElements(model, elements, op.index);
}
async function opInsertParagraph(model, op, env) {
  const doc = model.doc;
  const ctx = blockContext(model, env.baseDir);
  const baseFmt = pickRunFormat(op);
  let runs = await inlineContentToRuns(op, ctx, baseFmt);
  if (runs === null) runs = [];
  const props = { style: op.style, align: op.align, spacing: op.spacing, indent: op.indent, outlineLevel: op.outlineLevel };
  if (op.bullet === true) {
    if (!props.style) props.style = "ListParagraph";
    props.numPr = { numId: allocateListNum(model.pkg, { ordered: false }), level: Number(op.level ?? 0) };
  } else if (op.numbered === true) {
    if (!props.style) props.style = "ListParagraph";
    props.numPr = { numId: allocateListNum(model.pkg, { ordered: true, start: Number(op.start ?? 1) }), level: Number(op.level ?? 0) };
  }
  const p = makeParagraph(doc, props, runs);
  return insertElements(model, [p], op.index);
}
async function opUpdateParagraph(model, op, env) {
  const p = resolveParagraph(model, op.index);
  const doc = model.doc;
  const ctx = blockContext(model, env.baseDir);
  const baseFmt = pickRunFormat(op);
  const cleared = applyClearDirectFormatting(doc, p, op);
  const hasContent = op.text !== void 0 || op.markdown !== void 0 || Array.isArray(op.runs);
  if (hasContent) {
    const runs = await inlineContentToRuns(op, ctx, baseFmt) ?? [];
    for (const c of childElements(p)) {
      if (c.tagName !== "w:pPr") p.removeChild(c);
    }
    for (const r of runs) p.appendChild(r);
  }
  const props = paragraphPropOptions(op);
  if (Object.keys(props).length > 0 || op.borderBottom === null || op.shading === null) {
    const pPr = ensurePPr(p);
    const { borderBottom, ...rest } = props;
    applyParagraphProps(doc, pPr, rest);
    if (borderBottom) applyParagraphProps(doc, pPr, { borderBottom });
    applyParagraphPropRemovals(doc, pPr, op);
  }
  return cleared ? { index: op.index, cleared } : { index: op.index };
}
async function opDeleteBlock(model, op) {
  const count = op.count === void 0 ? 1 : Math.max(1, Math.floor(Number(op.count)));
  const removed = model.removeBlocks(op.index, count);
  return { removed, firstIndex: op.index };
}
async function opReplaceText(model, op, env) {
  if (op.find === void 0 && op.regex === void 0) {
    throw new DocxError("replace_text requires 'find' (plain text) or 'regex'.", { code: "EARGS" });
  }
  if (op.replace === void 0 || op.replace === null) {
    throw new DocxError("replace_text requires 'replace' (use an empty string to delete the match).", { code: "EARGS" });
  }
  const targets = op.index !== void 0 && op.index !== null ? [resolveParagraph(model, op.index)] : bodyParagraphs(model);
  let replaced = 0;
  let tracked = 0;
  for (const p of targets) {
    const { text } = collectTextRuns(p);
    if (!text) continue;
    let ranges = findMatchRanges(text, {
      find: op.find,
      regex: op.regex,
      matchCase: op.matchCase !== false,
      all: op.all !== false
    });
    if (op.occurrence !== void 0 && op.occurrence !== null) {
      const idx = Math.max(1, Math.floor(Number(op.occurrence)));
      ranges = ranges.slice(idx - 1, idx);
    }
    if (!ranges.length) continue;
    for (const range of [...ranges].reverse()) {
      const replacement = expandReplacement(op, range);
      const res = replaceRangeInParagraph(p, range.start, range.end, replacement, {
        trackChanges: op.trackChanges === true,
        author: op.author,
        date: op.date,
        nextId: env.nextRevId
      });
      replaced += res.changed;
      if (res.tracked) tracked += 1;
    }
  }
  return { replaced, tracked, message: replaced === 0 ? "No match found; nothing changed." : void 0 };
}
function expandReplacement(op, range) {
  const template = String(op.replace ?? "");
  if (op.regex === void 0) return template;
  return template.replace(/\$(\$|\d{1,2})/g, (m, g) => {
    if (g === "$") return "$";
    const value = range.groups?.[Number(g)];
    return value === void 0 ? "" : value;
  });
}
async function opFormatText(model, op, env) {
  const formatting = pickRunFormat(op.formatting ?? {});
  if (Object.keys(formatting).length === 0) {
    throw new DocxError(`format_text requires a non-empty 'formatting' object (e.g. {bold:true,color:"FF0000"}).`, {
      code: "EARGS"
    });
  }
  const targets = op.index !== void 0 && op.index !== null ? [resolveParagraph(model, op.index)] : bodyParagraphs(model);
  const hasQuery = op.find !== void 0 || op.regex !== void 0;
  let touched = 0;
  for (const p of targets) {
    if (!hasQuery) {
      touched += formatRangeInParagraph(p, 0, 0, formatting, { whole: true });
      continue;
    }
    const { text } = collectTextRuns(p);
    if (!text) continue;
    let ranges = findMatchRanges(text, {
      find: op.find,
      regex: op.regex,
      matchCase: op.matchCase !== false,
      all: op.all !== false
    });
    if (op.occurrence !== void 0 && op.occurrence !== null) {
      const idx = Math.max(1, Math.floor(Number(op.occurrence)));
      ranges = ranges.slice(idx - 1, idx);
    }
    for (const range of [...ranges].reverse()) {
      touched += formatRangeInParagraph(p, range.start, range.end, formatting);
    }
  }
  return { paragraphsTouched: touched, message: touched === 0 ? "No matching text found; nothing changed." : void 0 };
}
var STYLE_TYPES = /* @__PURE__ */ new Set(["paragraph", "character", "table", "numbering"]);
var STYLE_PARA_KEY_MAP = {
  align: "align",
  alignment: "align",
  jc: "align",
  spacing: "spacing",
  indent: "indent",
  keepNext: "keepNext",
  keepLines: "keepLines",
  pageBreakBefore: "pageBreakBefore",
  borderBottom: "borderBottom",
  shading: "shading",
  outlineLevel: "outlineLevel",
  outlineLvl: "outlineLevel"
};
var STYLE_RUN_KEY_MAP = {
  bold: "bold",
  italic: "italic",
  underline: "underline",
  strike: "strike",
  color: "color",
  size: "size",
  fontSize: "size",
  font: "font",
  highlight: "highlight",
  superscript: "superscript",
  subscript: "subscript",
  vertAlign: "vertAlign",
  shading: "shading",
  style: "style"
};
function validateStyleId(value, label = "styleId") {
  const id = String(value ?? "").trim();
  if (!/^[A-Za-z0-9_\u4e00-\u9fff-]{1,120}$/.test(id)) {
    throw new DocxError(`Invalid ${label} "${value}". Use 1-120 characters: letters, digits, underscore, hyphen or CJK, without spaces.`, {
      code: "EARGS"
    });
  }
  return id;
}
function styleElements(doc) {
  return childElements(doc.documentElement).filter((c) => c.tagName === "w:style");
}
function styleNameOf(styleEl) {
  const nameEl = firstChild(styleEl, "w:name");
  return nameEl ? attr(nameEl, "w:val") : null;
}
function ensureStyleChild(doc, styleEl, qname) {
  const existing = firstChild(styleEl, qname);
  if (existing) return existing;
  return insertOrdered(styleEl, doc.createElement(qname), ORDER.style);
}
function removeStyleChild(styleEl, qname) {
  const node = firstChild(styleEl, qname);
  if (node) styleEl.removeChild(node);
}
function cleanupEmptyProp(styleEl, propEl) {
  if (!propEl) return;
  if ((propEl.attributes?.length ?? 0) === 0 && childElements(propEl).length === 0) styleEl.removeChild(propEl);
}
function removeStylePropTags(propEl, tags) {
  if (!propEl) return [];
  const removed = [];
  for (const tag of tags) {
    for (const child of childElements(propEl).filter((c) => c.tagName === tag)) {
      removed.push(tag.replace(/^w:/, ""));
      propEl.removeChild(child);
    }
  }
  return removed;
}
async function opUpdateStyle(model, op) {
  const pkg = model.pkg;
  const { doc: stylesDoc } = ensureStylesPart(pkg);
  const root = stylesDoc.documentElement;
  const requestedType = op.type !== void 0 && op.type !== null ? String(op.type) : null;
  if (requestedType !== null && !STYLE_TYPES.has(requestedType)) {
    throw new DocxError(`Invalid style type "${requestedType}". Use paragraph, character, table or numbering.`, { code: "EARGS" });
  }
  const createType = requestedType ?? "paragraph";
  const wantIdRaw = op.styleId !== void 0 && op.styleId !== null ? String(op.styleId).trim() : "";
  const wantName = op.name !== void 0 && op.name !== null ? String(op.name).trim() : "";
  let target = wantIdRaw ? styleElements(stylesDoc).find((el2) => attr(el2, "w:styleId") === wantIdRaw) ?? null : null;
  if (!target && wantName) {
    const matches = styleElements(stylesDoc).filter((el2) => {
      const n = styleNameOf(el2);
      return n && n.toLowerCase() === wantName.toLowerCase();
    });
    const preferred = requestedType ? matches.find((el2) => (attr(el2, "w:type") || "paragraph") === requestedType) : null;
    target = preferred ?? matches.find((el2) => (attr(el2, "w:type") || "paragraph") === "paragraph") ?? matches[0] ?? null;
  }
  const created = !target;
  if (created) {
    if (!wantIdRaw) {
      throw new DocxError(
        "update_style requires styleId when creating a new style (no existing style was found by styleId or name).",
        { code: "EARGS" }
      );
    }
    const id = validateStyleId(wantIdRaw);
    target = stylesDoc.createElement("w:style");
    target.setAttribute("w:type", createType);
    target.setAttribute("w:styleId", id);
    root.appendChild(target);
  }
  const styleId = attr(target, "w:styleId");
  if (!created && requestedType !== null) target.setAttribute("w:type", requestedType);
  const updated = [];
  if (op.name !== void 0 || created) {
    const nameValue = op.name === null ? styleId : wantName || styleId;
    ensureStyleChild(stylesDoc, target, "w:name").setAttribute("w:val", nameValue);
    updated.push("name");
  }
  const previousLinkEl = firstChild(target, "w:link");
  const previousLinkId = previousLinkEl ? attr(previousLinkEl, "w:val") : null;
  const setStyleRef = (qname, value, key) => {
    if (value === void 0) return;
    if (value === null) removeStyleChild(target, qname);
    else ensureStyleChild(stylesDoc, target, qname).setAttribute("w:val", String(value));
    updated.push(key);
  };
  setStyleRef("w:basedOn", op.basedOn, "basedOn");
  setStyleRef("w:next", op.next, "next");
  setStyleRef("w:link", op.link, "link");
  if (op.basedOn === void 0 && created) {
    const defaultBase = createType === "paragraph" ? "Normal" : createType === "character" ? "DefaultParagraphFont" : null;
    if (defaultBase && styleElements(stylesDoc).some((el2) => attr(el2, "w:styleId") === defaultBase)) {
      ensureStyleChild(stylesDoc, target, "w:basedOn").setAttribute("w:val", defaultBase);
    }
  }
  if (op.uiPriority !== void 0) {
    if (op.uiPriority === null) removeStyleChild(target, "w:uiPriority");
    else {
      const n = Number(op.uiPriority);
      if (!Number.isFinite(n)) throw new DocxError(`Invalid uiPriority "${op.uiPriority}".`, { code: "EARGS" });
      ensureStyleChild(stylesDoc, target, "w:uiPriority").setAttribute("w:val", String(Math.round(n)));
    }
    updated.push("uiPriority");
  }
  if (op.qFormat !== void 0 || created && op.qFormat === void 0) {
    const on = op.qFormat === void 0 ? true : Boolean(op.qFormat);
    if (on) ensureStyleChild(stylesDoc, target, "w:qFormat");
    else removeStyleChild(target, "w:qFormat");
    updated.push("qFormat");
  }
  if (op.customStyle !== void 0 || op.builtIn !== void 0) {
    let custom = op.customStyle === void 0 ? null : Boolean(op.customStyle);
    if (custom === null && op.builtIn !== void 0) custom = !op.builtIn;
    if (custom) ensureStyleChild(stylesDoc, target, "w:customStyle");
    else removeStyleChild(target, "w:customStyle");
    updated.push("customStyle");
  }
  if (op.default !== void 0) {
    if (op.default) target.setAttribute("w:default", "1");
    else target.removeAttribute("w:default");
    updated.push("default");
  }
  const paraOpts = {};
  if (op.paragraph !== void 0 && op.paragraph !== null) {
    if (typeof op.paragraph !== "object" || Array.isArray(op.paragraph)) {
      throw new DocxError("update_style paragraph must be an object of paragraph properties.", { code: "EARGS" });
    }
    for (const [key, value] of Object.entries(op.paragraph)) {
      const mapped = STYLE_PARA_KEY_MAP[key];
      if (!mapped) {
        throw new DocxError(
          `Unknown update_style paragraph property "${key}". Supported: ${Object.keys(STYLE_PARA_KEY_MAP).join(", ")}.`,
          { code: "EARGS" }
        );
      }
      if (value !== void 0) paraOpts[mapped] = value;
    }
  }
  if (op.outlineLevel !== void 0 && paraOpts.outlineLevel === void 0) paraOpts.outlineLevel = op.outlineLevel;
  let pPr = firstChild(target, "w:pPr");
  if (Object.keys(paraOpts).length > 0) {
    if (!pPr) pPr = insertOrdered(target, stylesDoc.createElement("w:pPr"), ORDER.style);
    applyParagraphProps(stylesDoc, pPr, paraOpts);
    updated.push("paragraph");
  }
  if (op.removeParagraphProps !== void 0) {
    const tags = [];
    for (const name of asNameList(op.removeParagraphProps)) {
      for (const tag of resolvePropTags(PARAGRAPH_PROP_ALIASES, name, "paragraph")) tags.push(tag);
    }
    if (tags.length) {
      if (!pPr) pPr = firstChild(target, "w:pPr");
      const removed = removeStylePropTags(pPr, tags);
      if (removed.length) updated.push("removeParagraphProps");
      cleanupEmptyProp(target, pPr);
    }
  }
  cleanupEmptyProp(target, pPr);
  const runFmt = {};
  if (op.run !== void 0 && op.run !== null) {
    if (typeof op.run !== "object" || Array.isArray(op.run)) {
      throw new DocxError("update_style run must be an object of character properties.", { code: "EARGS" });
    }
    for (const [key, value] of Object.entries(op.run)) {
      const mapped = STYLE_RUN_KEY_MAP[key];
      if (!mapped) {
        throw new DocxError(`Unknown update_style run property "${key}". Supported: ${Object.keys(STYLE_RUN_KEY_MAP).join(", ")}.`, {
          code: "EARGS"
        });
      }
      if (value !== void 0) runFmt[mapped] = value;
    }
  }
  let rPr = firstChild(target, "w:rPr");
  const hasRunFmt = Object.keys(runFmt).length > 0;
  if (hasRunFmt) {
    if (!rPr) rPr = insertOrdered(target, stylesDoc.createElement("w:rPr"), ORDER.style);
    applyRunFormat(stylesDoc, rPr, runFmt);
    updated.push("run");
  }
  let runRemoved = [];
  if (op.removeRunProps !== void 0) {
    const tags = [];
    for (const name of asNameList(op.removeRunProps)) {
      for (const tag of resolvePropTags(RUN_PROP_ALIASES, name, "run")) tags.push(tag);
    }
    if (tags.length) {
      if (!rPr) rPr = firstChild(target, "w:rPr");
      runRemoved = removeStylePropTags(rPr, tags);
      if (runRemoved.length) updated.push("removeRunProps");
      cleanupEmptyProp(target, rPr);
    }
  }
  cleanupEmptyProp(target, rPr);
  let linkId = null;
  if (op.link === null) linkId = null;
  else if (op.link !== void 0) linkId = String(op.link);
  else {
    const linkEl = firstChild(target, "w:link");
    linkId = linkEl ? attr(linkEl, "w:val") : null;
  }
  let linkedStyle;
  const hasRunChanges = hasRunFmt || runRemoved.length > 0;
  if (linkId && linkId !== styleId && op.updateLinkedStyle !== false) {
    let linked = styleElements(stylesDoc).find((el2) => attr(el2, "w:styleId") === linkId) ?? null;
    let linkedCreated = false;
    if (!linked && (op.link !== void 0 || hasRunChanges)) {
      const id = validateStyleId(linkId, "link");
      linked = stylesDoc.createElement("w:style");
      linked.setAttribute("w:type", "character");
      linked.setAttribute("w:styleId", id);
      const baseName = styleNameOf(target) || styleId;
      const nameEl = insertOrdered(linked, stylesDoc.createElement("w:name"), ORDER.style);
      nameEl.setAttribute("w:val", `${baseName} Char`);
      if (styleElements(stylesDoc).some((el2) => attr(el2, "w:styleId") === "DefaultParagraphFont")) {
        const baseEl = insertOrdered(linked, stylesDoc.createElement("w:basedOn"), ORDER.style);
        baseEl.setAttribute("w:val", "DefaultParagraphFont");
      }
      const backEl = insertOrdered(linked, stylesDoc.createElement("w:link"), ORDER.style);
      backEl.setAttribute("w:val", styleId);
      root.appendChild(linked);
      linkedCreated = true;
    }
    if (linked) {
      const backEl = ensureStyleChild(stylesDoc, linked, "w:link");
      backEl.setAttribute("w:val", styleId);
      const linkedUpdated = [];
      if (hasRunChanges) {
        let lrPr = firstChild(linked, "w:rPr");
        if (hasRunFmt) {
          if (!lrPr) lrPr = insertOrdered(linked, stylesDoc.createElement("w:rPr"), ORDER.style);
          applyRunFormat(stylesDoc, lrPr, runFmt);
          linkedUpdated.push("run");
        }
        if (runRemoved.length) {
          if (!lrPr) lrPr = firstChild(linked, "w:rPr");
          removeStylePropTags(lrPr, runRemoved.map((n) => `w:${n}`));
          cleanupEmptyProp(linked, lrPr);
        }
      }
      if (linkedCreated) linkedUpdated.push("created");
      linkedStyle = { styleId: linkId, created: linkedCreated, updated: linkedUpdated };
    }
  }
  if (op.link === null && previousLinkId && previousLinkId !== styleId) {
    const oldLinked = styleElements(stylesDoc).find((el2) => attr(el2, "w:styleId") === previousLinkId);
    const backEl = oldLinked ? firstChild(oldLinked, "w:link") : null;
    if (backEl && attr(backEl, "w:val") === styleId) oldLinked.removeChild(backEl);
  }
  return {
    styleId,
    name: styleNameOf(target) || styleId,
    created,
    updated,
    ...linkedStyle ? { linkedStyle } : {}
  };
}
async function opSetParagraphStyle(model, op, env) {
  const p = resolveParagraph(model, op.index);
  const cleared = applyClearDirectFormatting(model.doc, p, op);
  const pPr = ensurePPr(p);
  const props = paragraphPropOptions(op);
  const { borderBottom, ...rest } = props;
  applyParagraphProps(model.doc, pPr, rest);
  if (borderBottom) applyParagraphProps(model.doc, pPr, { borderBottom });
  applyParagraphPropRemovals(model.doc, pPr, op);
  return cleared ? { index: op.index, cleared } : { index: op.index };
}
async function opInsertTable(model, op, env) {
  const rows = op.rows;
  if (!Array.isArray(rows) || rows.length === 0 || !rows.every((r) => Array.isArray(r))) {
    throw new DocxError("insert_table requires 'rows' as a 2D array of cell strings (rows[0] is the header when header is true).", {
      code: "EARGS"
    });
  }
  const colCount = Math.max(1, ...rows.map((r) => r.length));
  const ctx = blockContext(model, env.baseDir);
  const totalWidth = ctx.maxWidthTwips;
  let colWidthsTwips;
  if (Array.isArray(op.columnWidths) && op.columnWidths.length === colCount) {
    colWidthsTwips = op.columnWidths.map((w) => parseLengthToTwips(w, "cm"));
  } else {
    colWidthsTwips = Array.from({ length: colCount }, () => Math.floor(totalWidth / colCount));
  }
  const header = op.header !== false;
  const colAligns = Array.isArray(op.alignments) ? op.alignments : null;
  const tableRowsData = [];
  for (let r = 0; r < rows.length; r += 1) {
    const isHeader = header && r === 0;
    const cells = [];
    for (let c = 0; c < colCount; c += 1) {
      const raw = rows[r][c];
      let content = "";
      let align = colAligns?.[c] ?? op.align ?? "left";
      if (typeof raw === "string") content = raw;
      else if (raw && typeof raw === "object") {
        content = raw.markdown ?? raw.text ?? "";
        if (raw.align) align = raw.align;
      }
      const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"));
      const runs = await tokensToNodes(tokens, { ...ctx, extraMarks: isHeader ? { bold: true } : {} });
      cells.push({ paragraphs: [makeCellParagraph(ctx.doc, runs, { align, header: isHeader })] });
    }
    tableRowsData.push(cells);
  }
  const tbl = makeTable(ctx.doc, {
    rows: tableRowsData,
    header,
    style: op.style || "TableGrid",
    colWidthsTwips,
    totalWidthTwips: totalWidth,
    align: op.align === "center" || op.align === "right" ? op.align : void 0,
    headerShading: op.headerShading !== false
  });
  return insertElements(model, [tbl], op.index);
}
async function opUpdateTableCell(model, op, env) {
  const tbl = model.blockAt(op.index);
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" });
  const rows = tableRows(tbl);
  const row = Number(op.row);
  const col = Number(op.col);
  if (!Number.isInteger(row) || row < 1 || row > rows.length) {
    throw new DocxError(`Row ${op.row} is out of range (table has ${rows.length} rows, 1-based).`, { code: "EINDEX" });
  }
  const cells = rowCells(rows[row - 1]);
  if (!Number.isInteger(col) || col < 1 || col > cells.length) {
    throw new DocxError(`Column ${op.col} is out of range (row ${row} has ${cells.length} cells, 1-based).`, { code: "EINDEX" });
  }
  const tc = cells[col - 1];
  const ctx = blockContext(model, env.baseDir);
  const content = op.markdown ?? op.text ?? "";
  const tokens = parseInline(String(content).replace(/\r\n?/g, "\n"));
  const runs = await tokensToNodes(tokens, ctx);
  for (const c of childElements(tc)) if (c.tagName !== "w:tcPr") tc.removeChild(c);
  tc.appendChild(makeCellParagraph(ctx.doc, runs, {}));
  return { index: op.index, row, col };
}
async function opAddTableRow(model, op, env) {
  const tbl = model.blockAt(op.index);
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" });
  if (!Array.isArray(op.values)) throw new DocxError("add_table_row requires 'values' (array of cell strings).", { code: "EARGS" });
  const ctx = blockContext(model, env.baseDir);
  const rows = tableRows(tbl);
  const colWidths = tableColWidths(tbl);
  const aligns = Array.isArray(op.alignments) ? op.alignments : null;
  const tr = await buildTableRow(ctx.doc, op.values, { colWidths, header: false, aligns }, ctx);
  if (op.position !== void 0 && op.position !== null) {
    const pos = Number(op.position);
    if (!Number.isInteger(pos) || pos < 1 || pos > rows.length) {
      throw new DocxError(`Row position ${op.position} is out of range (table has ${rows.length} rows).`, { code: "EINDEX" });
    }
    tbl.insertBefore(tr, rows[pos - 1]);
    return { index: op.index, addedAtRow: pos };
  }
  tbl.appendChild(tr);
  return { index: op.index, addedAtRow: rows.length + 1 };
}
async function opDeleteTableRow(model, op) {
  const tbl = model.blockAt(op.index);
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" });
  const rows = tableRows(tbl);
  const row = Number(op.row);
  if (!Number.isInteger(row) || row < 1 || row > rows.length) {
    throw new DocxError(`Row ${op.row} is out of range (table has ${rows.length} rows, 1-based).`, { code: "EINDEX" });
  }
  if (rows.length === 1) {
    model.removeBlocks(op.index, 1);
    return { index: op.index, removedTable: true, message: "Removed the whole table because its last row was deleted." };
  }
  tbl.removeChild(rows[row - 1]);
  return { index: op.index, removedRow: row };
}
async function opMergeTableCells(model, op) {
  const doc = model.doc;
  const tbl = model.blockAt(op.index);
  if (tbl.tagName !== "w:tbl") throw new DocxError(`Block ${op.index} is not a table.`, { code: "EINDEX" });
  const rows = tableRows(tbl);
  const rowSpan = op.rowSpan === void 0 ? 1 : Math.floor(Number(op.rowSpan));
  const colSpan = op.colSpan === void 0 ? 1 : Math.floor(Number(op.colSpan));
  const r0 = Number(op.row) - 1;
  const c0 = Number(op.col) - 1;
  if (!Number.isInteger(r0) || r0 < 0 || r0 >= rows.length) throw new DocxError(`Row ${op.row} is out of range.`, { code: "EINDEX" });
  if (!Number.isInteger(c0) || c0 < 0) throw new DocxError(`Column ${op.col} is invalid.`, { code: "EINDEX" });
  if (rowSpan < 1 || colSpan < 1 || r0 + rowSpan > rows.length) {
    throw new DocxError(`Merge range row=${op.row}, rowSpan=${rowSpan} exceeds the table.`, { code: "EINDEX" });
  }
  const topCells = rowCells(rows[r0]);
  if (c0 + colSpan > topCells.length) throw new DocxError(`Merge range col=${op.col}, colSpan=${colSpan} exceeds the row width.`, { code: "EINDEX" });
  if (rowSpan === 1 && colSpan === 1) return { index: op.index, message: "Nothing to merge." };
  const topLeft = topCells[c0];
  const topLeftTcPr = firstChild(topLeft, "w:tcPr") ?? insertOrdered(topLeft, doc.createElement("w:tcPr"), []);
  const absorbParagraphs = (tc) => {
    const paras = childElements(tc).filter((c) => c.tagName === "w:p");
    for (const p of paras) {
      const hasContent = childElements(p).some((c) => c.tagName !== "w:pPr");
      if (hasContent) topLeft.appendChild(p);
    }
  };
  for (let c = c0 + 1; c < c0 + colSpan; c += 1) {
    absorbParagraphs(topCells[c]);
    topCells[c].parentNode.removeChild(topCells[c]);
  }
  if (colSpan > 1) {
    ensureChild(topLeftTcPr, "w:gridSpan", ORDER.tcPr).setAttribute("w:val", String(colSpan));
  }
  if (rowSpan > 1) {
    const vMerge = ensureChild(topLeftTcPr, "w:vMerge", ORDER.tcPr);
    vMerge.setAttribute("w:val", "restart");
    for (let r = r0 + 1; r < r0 + rowSpan; r += 1) {
      const cells = rowCells(rows[r]);
      if (c0 + colSpan > cells.length) {
        throw new DocxError(`Merge range col=${op.col}, colSpan=${colSpan} exceeds row ${r + 1} width.`, { code: "EINDEX" });
      }
      const cell = cells[c0];
      const tcPr = firstChild(cell, "w:tcPr") ?? insertOrdered(cell, doc.createElement("w:tcPr"), []);
      absorbParagraphs(cell);
      for (const c of childElements(cell)) if (c.tagName !== "w:tcPr") cell.removeChild(c);
      cell.appendChild(doc.createElement("w:p"));
      const gs = ensureChild(tcPr, "w:gridSpan", ORDER.tcPr);
      gs.setAttribute("w:val", String(colSpan));
      const vm = ensureChild(tcPr, "w:vMerge", ORDER.tcPr);
      vm.removeAttribute("w:val");
      for (let c = c0 + 1; c < c0 + colSpan; c += 1) {
        absorbParagraphs(cells[c]);
        cells[c].parentNode.removeChild(cells[c]);
      }
    }
  }
  if (!firstChild(topLeft, "w:p")) topLeft.appendChild(doc.createElement("w:p"));
  return { index: op.index, merged: { row: op.row, col: op.col, rowSpan, colSpan } };
}
async function opInsertImage(model, op, env) {
  const ctx = blockContext(model, env.baseDir);
  const loaded = await loadImage(op.image ?? op.path, env.baseDir);
  const widthCm = op.width !== void 0 ? parseLengthToCm(op.width, "cm") : void 0;
  const heightCm = op.height !== void 0 ? parseLengthToCm(op.height, "cm") : void 0;
  const run = makeImageRun(model.pkg, model.doc, "word/document.xml", {
    buffer: loaded.buffer,
    ext: loaded.ext,
    widthCm,
    heightCm,
    alt: op.alt || loaded.name,
    name: loaded.name,
    maxWidthTwips: ctx.maxWidthTwips
  });
  const p = makeParagraph(model.doc, { align: op.align || "center", spacing: { before: 4, after: 4 } }, [run]);
  return insertElements(model, [p], op.index);
}
async function opInsertPageBreak(model, op) {
  const p = makeParagraph(model.doc, {}, [makePageBreakRun(model.doc)]);
  return insertElements(model, [p], op.index);
}
function isPageBreakElement(node) {
  return node && node.tagName === "w:br" && attr(node, "w:type") === "page";
}
function runHasMeaningfulContent(run) {
  for (const child of childElements(run)) {
    if (child.tagName === "w:rPr") continue;
    if (child.tagName === "w:t") {
      if ((child.textContent ?? "").length > 0) return true;
      continue;
    }
    return true;
  }
  return false;
}
async function opRemovePageBreaks(model, op) {
  const p = resolveParagraph(model, op.index);
  const scope = op.scope === void 0 || op.scope === null ? "all" : String(op.scope);
  if (scope !== "all" && scope !== "start") {
    throw new DocxError(`Invalid scope "${scope}" for remove_page_breaks. Use "all" (default) or "start".`, { code: "EARGS" });
  }
  let seenContent = false;
  let removed = 0;
  const touchedRuns = /* @__PURE__ */ new Set();
  for (const run of collectParagraphRuns(p)) {
    for (const child of childElements(run)) {
      if (child.tagName === "w:rPr") continue;
      if (isPageBreakElement(child)) {
        if (scope === "all" || !seenContent) {
          run.removeChild(child);
          removed += 1;
          touchedRuns.add(run);
        }
        continue;
      }
      if (child.tagName === "w:t") {
        if ((child.textContent ?? "").trim().length > 0) seenContent = true;
        continue;
      }
      if (child.tagName === "w:tab" || child.tagName === "w:softHyphen" || child.tagName === "w:lastRenderedPageBreak") continue;
      seenContent = true;
    }
  }
  let removedRuns = 0;
  for (const run of touchedRuns) {
    if (!runHasMeaningfulContent(run)) {
      run.parentNode?.removeChild(run);
      removedRuns += 1;
    }
  }
  return { index: op.index, removed, removedRuns };
}
async function opInsertSection(model, op, env) {
  const doc = model.doc;
  if (op.index === void 0 || op.index === null || op.index === "end") {
    throw new DocxError("insert_section requires 'index' (the block where the new section starts).", { code: "EARGS" });
  }
  model.blockAt(op.index);
  const originalSectPr = model.ensureBodySectPr();
  const newSectPr = originalSectPr.cloneNode(true);
  const prevSectPr = originalSectPr.cloneNode(true);
  setSectPrType(doc, newSectPr, op.type || "nextPage");
  if (op.page) applyPageSetupToSectPr(doc, newSectPr, op.page);
  if (op.inheritPageNumbering !== true) {
    const inherited = firstChild(newSectPr, "w:pgNumType");
    if (inherited) newSectPr.removeChild(inherited);
  }
  if (op.pageNumberStart !== void 0 || op.pageNumberFormat !== void 0) {
    const pn = {};
    if (op.pageNumberStart !== void 0) pn.start = op.pageNumberStart;
    if (op.pageNumberFormat !== void 0) pn.format = op.pageNumberFormat;
    applyPageNumberingToSectPr(doc, newSectPr, pn);
  }
  const breakParagraph = makeSectionBreakParagraph(doc, prevSectPr);
  model.insertElements([breakParagraph], op.index);
  model.body.replaceChild(newSectPr, originalSectPr);
  const sections = model.sections();
  return { sections: sections.length, newSection: sections.length, breakParagraphIndex: op.index };
}
async function opSetPageSetup(model, op) {
  const sections = model.resolveSections(op.section, { defaultAll: true });
  const page = {};
  if (op.size !== void 0) page.size = op.size;
  if (op.orientation !== void 0) page.orientation = op.orientation;
  if (op.margins !== void 0) page.margins = op.margins;
  if (Object.keys(page).length === 0) throw new DocxError("set_page_setup requires size, orientation or margins.", { code: "EARGS" });
  for (const sec of sections) applyPageSetupToSectPr(model.doc, sec.sectPr, page);
  return { sectionsUpdated: sections.map((s) => s.index) };
}
async function opSetPageNumbering(model, op) {
  if (op.clear !== true && op.start === void 0 && op.format === void 0) {
    throw new DocxError("set_page_numbering requires start, format or clear=true.", { code: "EARGS" });
  }
  const sections = model.resolveSections(op.section, { defaultAll: true });
  const opts = { clear: op.clear === true };
  if (op.start !== void 0) opts.start = op.start;
  if (op.format !== void 0) opts.format = op.format;
  for (const sec of sections) applyPageNumberingToSectPr(model.doc, sec.sectPr, opts);
  const settings = sections.map((sec) => {
    const pn = readPageSetup(sec.sectPr).pageNumbering;
    return { section: sec.index, explicit: pn.explicit, start: pn.start, format: pn.format };
  });
  return {
    sectionsUpdated: sections.map((s) => s.index),
    pageNumbering: settings.length === 1 ? settings[0] : settings
  };
}
async function opSetHeaderFooter(model, op, env, kind) {
  const res = await setHeaderFooter(model, {
    kind,
    content: op.content ?? "",
    type: op.type,
    section: op.section,
    baseDir: env.baseDir
  });
  return { kind, part: res.part, cleared: res.cleared };
}
async function opInsertToc(model, op, env) {
  const styles = readStyles(model.pkg);
  const headingCounts = {};
  let totalHeadings = 0;
  for (const block of model.blocks()) {
    if (block.tagName !== "w:p") continue;
    const level = headingLevelOf(block, styles);
    if (level >= 1 && level <= 6) {
      const key = String(level);
      headingCounts[key] = (headingCounts[key] ?? 0) + 1;
      totalHeadings += 1;
    }
  }
  const minLevel = Math.min(6, Math.max(1, Number(op.minLevel ?? 1)));
  const maxLevel = Math.min(6, Math.max(minLevel, Number(op.maxLevel ?? 3)));
  let headingsInRange = 0;
  for (const [level, count] of Object.entries(headingCounts)) {
    const n = Number(level);
    if (n >= minLevel && n <= maxLevel) headingsInRange += count;
  }
  let warning;
  if (headingsInRange === 0) {
    warning = `No headings found in levels ${minLevel}-${maxLevel} (document has ${totalHeadings} heading(s)). The TOC field was inserted but will have no entries until headings exist and the field is updated in Word.`;
    if (op.requireHeadings === true) throw new DocxError(warning, { code: "ENOHEADINGS" });
  }
  setUpdateFields(model.pkg, true);
  const p = makeTocParagraph(model.doc, {
    minLevel: op.minLevel,
    maxLevel: op.maxLevel,
    hyperlinks: op.hyperlinks,
    placeholder: op.placeholder
  });
  const info = insertElements(model, [p], op.index);
  return {
    ...info,
    headingCounts,
    headingsInRange,
    ...warning ? { warning } : {}
  };
}
async function opAddBookmark(model, op, env) {
  const p = resolveParagraph(model, op.index);
  const doc = model.doc;
  const name = String(op.name ?? "").trim();
  if (!/^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff-]{0,39}$/.test(name)) {
    throw new DocxError(
      `Invalid bookmark name "${name}". Use 1-40 characters: letters, digits, underscore, hyphen, CJK; must not start with a digit or contain spaces.`,
      { code: "EARGS" }
    );
  }
  for (const node of Array.from(doc.documentElement.getElementsByTagName("w:bookmarkStart"))) {
    if (attr(node, "w:name") === name) throw new DocxError(`Bookmark "${name}" already exists.`, { code: "EARGS" });
  }
  const id = model.nextBookmarkId();
  const start = el(doc, "w:bookmarkStart", { "w:id": String(id), "w:name": name });
  const end = el(doc, "w:bookmarkEnd", { "w:id": String(id) });
  const hasQuery = op.find !== void 0 || op.regex !== void 0;
  if (hasQuery) {
    const { text } = collectTextRuns(p);
    const ranges = findMatchRanges(text, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false });
    if (!ranges.length) throw new DocxError(`Bookmark anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" });
    const iso = isolateRange(p, ranges[0].start, ranges[0].end);
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const parent = iso.runs[0].parent;
      parent.insertBefore(start, iso.runs[0].node);
      parent.insertBefore(end, iso.runs[iso.runs.length - 1].node.nextSibling);
      return { index: op.index, bookmark: name, id, anchored: "text" };
    }
  }
  const pPr = firstChild(p, "w:pPr");
  if (pPr) p.insertBefore(start, pPr.nextSibling);
  else p.insertBefore(start, p.firstChild);
  p.appendChild(end);
  return { index: op.index, bookmark: name, id, anchored: hasQuery ? "paragraph (fallback)" : "paragraph" };
}
async function opAddComment(model, op, env) {
  const p = resolveParagraph(model, op.index);
  const doc = model.doc;
  const text = String(op.comment ?? "").trim();
  if (!text) throw new DocxError("add_comment requires non-empty 'comment' text.", { code: "EARGS" });
  const pkg = model.pkg;
  const { part, doc: cdoc } = ensureCommentsPart(pkg);
  let maxId = -1;
  for (const c of Array.from(cdoc.documentElement.getElementsByTagName("w:comment"))) {
    maxId = Math.max(maxId, Number(attr(c, "w:id") ?? -1));
  }
  const id = maxId + 1;
  const author = String(op.author || "opencode-docx-editor");
  const date = op.date || (/* @__PURE__ */ new Date()).toISOString().replace(/\.\d{3}Z$/, "Z");
  const commentEl = cdoc.createElement("w:comment");
  commentEl.setAttribute("w:id", String(id));
  commentEl.setAttribute("w:author", author);
  commentEl.setAttribute("w:date", date);
  commentEl.setAttribute("w:initials", String(op.initials || author.slice(0, 2).toUpperCase()));
  const ctx = {
    pkg,
    doc: cdoc,
    partPath: part,
    baseDir: env.baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(doc))
  };
  const blocks = parseMarkdown(text);
  const paras = blocks.length ? await renderBlocks(blocks, ctx) : [];
  const pNodes = paras.filter((n) => n.tagName === "w:p");
  if (!pNodes.length) pNodes.push(cdoc.createElement("w:p"));
  for (const cp of pNodes) {
    const pPr = ensurePPr(cp);
    const pStyle = firstChild(pPr, "w:pStyle");
    if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "CommentText");
    commentEl.appendChild(cp);
  }
  cdoc.documentElement.appendChild(commentEl);
  const rangeStart = el(doc, "w:commentRangeStart", { "w:id": String(id) });
  const rangeEnd = el(doc, "w:commentRangeEnd", { "w:id": String(id) });
  const refRun = doc.createElement("w:r");
  const refPr = insertOrdered(refRun, doc.createElement("w:rPr"), []);
  ensureChild(refPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "CommentReference");
  refRun.appendChild(el(doc, "w:commentReference", { "w:id": String(id) }));
  const hasQuery = op.find !== void 0 || op.regex !== void 0;
  let anchored = "paragraph";
  if (hasQuery) {
    const { text: ptext } = collectTextRuns(p);
    const ranges = findMatchRanges(ptext, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false });
    if (!ranges.length) throw new DocxError(`Comment anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" });
    const iso = isolateRange(p, ranges[0].start, ranges[0].end);
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const parent = iso.runs[0].parent;
      parent.insertBefore(rangeStart, iso.runs[0].node);
      const after = iso.runs[iso.runs.length - 1].node.nextSibling;
      parent.insertBefore(rangeEnd, after);
      parent.insertBefore(refRun, rangeEnd.nextSibling);
      anchored = "text";
    }
  }
  if (anchored === "paragraph") {
    const pPr = firstChild(p, "w:pPr");
    if (pPr) p.insertBefore(rangeStart, pPr.nextSibling);
    else p.insertBefore(rangeStart, p.firstChild);
    p.appendChild(rangeEnd);
    p.appendChild(refRun);
  }
  return { index: op.index, commentId: id, anchored };
}
async function opAddFootnote(model, op, env) {
  const p = resolveParagraph(model, op.index);
  const doc = model.doc;
  const text = String(op.footnote ?? op.text ?? "").trim();
  if (!text) throw new DocxError("add_footnote requires non-empty 'footnote' text.", { code: "EARGS" });
  const pkg = model.pkg;
  const { part, doc: fdoc } = ensureFootnotesPart(pkg);
  let maxId = 0;
  for (const f of Array.from(fdoc.documentElement.getElementsByTagName("w:footnote"))) {
    maxId = Math.max(maxId, Number(attr(f, "w:id") ?? 0));
  }
  const id = maxId + 1;
  const footnoteEl = fdoc.createElement("w:footnote");
  footnoteEl.setAttribute("w:id", String(id));
  const ctx = {
    pkg,
    doc: fdoc,
    partPath: part,
    baseDir: env.baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr() ?? createDefaultSectPr(doc))
  };
  const blocks = parseMarkdown(text);
  const rendered = blocks.length ? await renderBlocks(blocks, ctx) : [];
  const paras = rendered.filter((n) => n.tagName === "w:p");
  const startP = paras[0] ?? fdoc.createElement("w:p");
  const markRun = fdoc.createElement("w:r");
  const markPr = insertOrdered(markRun, fdoc.createElement("w:rPr"), []);
  ensureChild(markPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "FootnoteReference");
  markRun.appendChild(fdoc.createElement("w:footnoteRef"));
  const startPPr = firstChild(startP, "w:pPr");
  if (startPPr) startP.insertBefore(markRun, startPPr.nextSibling);
  else startP.insertBefore(markRun, startP.firstChild);
  startP.insertBefore(fdoc.createTextNode(" "), markRun.nextSibling);
  if (!paras.length) paras.push(startP);
  for (const fp of paras) {
    const pPr = ensurePPr(fp);
    const pStyle = firstChild(pPr, "w:pStyle");
    if (!pStyle) ensureChild(pPr, "w:pStyle", ORDER.pPr).setAttribute("w:val", "FootnoteText");
    footnoteEl.appendChild(fp);
  }
  fdoc.documentElement.appendChild(footnoteEl);
  const refRun = doc.createElement("w:r");
  const refPr = insertOrdered(refRun, doc.createElement("w:rPr"), []);
  ensureChild(refPr, "w:rStyle", ORDER.rPr).setAttribute("w:val", "FootnoteReference");
  refRun.appendChild(el(doc, "w:footnoteReference", { "w:id": String(id) }));
  const hasQuery = op.find !== void 0 || op.regex !== void 0;
  let anchored = "end of paragraph";
  if (hasQuery) {
    const { text: ptext } = collectTextRuns(p);
    const ranges = findMatchRanges(ptext, { find: op.find, regex: op.regex, matchCase: op.matchCase !== false, all: false });
    if (!ranges.length) throw new DocxError(`Footnote anchor text not found in block ${op.index}.`, { code: "ENOTFOUND" });
    const iso = isolateRange(p, ranges[0].start, ranges[0].end);
    if (iso.ok && iso.runs.length && iso.runs.every((r) => r.parent === iso.runs[0].parent)) {
      const last = iso.runs[iso.runs.length - 1];
      last.parent.insertBefore(refRun, last.node.nextSibling);
      anchored = "after text";
    }
  }
  if (anchored === "end of paragraph") p.appendChild(refRun);
  return { index: op.index, footnoteId: id, anchored };
}
async function opInsertFormula(model, op, env) {
  const doc = model.doc;
  const display = op.display !== false;
  let xml;
  if (op.latex !== void 0 && op.latex !== null) {
    xml = latexToOmmlXml(String(op.latex), display);
  } else if (op.omml !== void 0 && op.omml !== null) {
    const raw = String(op.omml).trim();
    if (raw.startsWith("<m:oMathPara")) xml = raw;
    else if (raw.startsWith("<m:oMath")) xml = display ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>${raw}</m:oMathPara>` : raw;
    else xml = display ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${raw}</m:oMath></m:oMathPara>` : `<m:oMath>${raw}</m:oMath>`;
  } else {
    throw new DocxError("insert_formula requires 'latex' (subset) or raw 'omml'.", { code: "EARGS" });
  }
  const p = makeParagraph(doc, {});
  const frag = parseXmlFragment(doc, xml);
  for (const child of Array.from(frag.childNodes)) p.appendChild(child);
  return { ...insertElements(model, [p], op.index), format: "omml" };
}
async function opSetWatermark(model, op, env) {
  const res = await setWatermark(model, { ...op, baseDir: env.baseDir });
  return { watermark: res.text, part: res.part };
}
var HANDLERS = {
  insert_markdown: opInsertMarkdown,
  insert_heading: opInsertHeading,
  insert_paragraph: opInsertParagraph,
  update_paragraph: opUpdateParagraph,
  delete_block: opDeleteBlock,
  replace_text: opReplaceText,
  format_text: opFormatText,
  set_paragraph_style: opSetParagraphStyle,
  update_style: opUpdateStyle,
  insert_table: opInsertTable,
  update_table_cell: opUpdateTableCell,
  add_table_row: opAddTableRow,
  delete_table_row: opDeleteTableRow,
  merge_table_cells: opMergeTableCells,
  insert_image: opInsertImage,
  insert_page_break: opInsertPageBreak,
  remove_page_breaks: opRemovePageBreaks,
  insert_section: opInsertSection,
  set_page_setup: opSetPageSetup,
  set_page_numbering: opSetPageNumbering,
  set_header: (model, op, env) => opSetHeaderFooter(model, op, env, "header"),
  set_footer: (model, op, env) => opSetHeaderFooter(model, op, env, "footer"),
  insert_toc: opInsertToc,
  add_bookmark: opAddBookmark,
  add_comment: opAddComment,
  add_footnote: opAddFootnote,
  insert_formula: opInsertFormula,
  set_watermark: opSetWatermark
};
var EDIT_OP_NAMES = Object.keys(HANDLERS);
async function applyEditOps(model, ops, options = {}) {
  if (!Array.isArray(ops) || ops.length === 0) {
    throw new DocxError("ops must be a non-empty array of edit operations.", { code: "EARGS" });
  }
  const env = { baseDir: options.baseDir || process.cwd(), nextRevId: null };
  let nextRev = model.nextRevisionId();
  env.nextRevId = () => {
    const id = nextRev;
    nextRev += 1;
    return id;
  };
  const results = [];
  for (let i = 0; i < ops.length; i += 1) {
    const op = ops[i];
    if (!op || typeof op !== "object" || typeof op.op !== "string") {
      throw new DocxError(`Operation ${i + 1}: each operation must be an object with a string "op" field.`, { code: "EARGS" });
    }
    const handler = HANDLERS[op.op];
    if (!handler) {
      throw new DocxError(`Operation ${i + 1}: unknown op "${op.op}". Supported: ${EDIT_OP_NAMES.join(", ")}.`, {
        code: "EARGS"
      });
    }
    try {
      const result = await handler(model, op, env);
      results.push({ op: op.op, ...result });
    } catch (error) {
      if (error instanceof DocxError) {
        throw new DocxError(`Operation ${i + 1} (${op.op}) failed: ${error.message}`, { code: error.code, hint: error.hint });
      }
      throw new DocxError(`Operation ${i + 1} (${op.op}) failed: ${error instanceof Error ? error.message : String(error)}`);
    }
  }
  return results;
}

// src/core/render/index.js
import fsp3 from "node:fs/promises";
import os5 from "node:os";
import path9 from "node:path";
import crypto4 from "node:crypto";

// src/core/render/browser.js
import fs4 from "node:fs";
import os2 from "node:os";
import path4 from "node:path";
function getBrowserCacheRoot({ platform = process.platform, env = process.env, homedir = os2.homedir() } = {}) {
  if (env.PLAYWRIGHT_BROWSERS_PATH) return env.PLAYWRIGHT_BROWSERS_PATH;
  if (platform === "win32") {
    const localAppData = env.LOCALAPPDATA || path4.join(env.USERPROFILE || homedir, "AppData", "Local");
    return path4.join(localAppData, "ms-playwright");
  }
  if (platform === "darwin") return path4.join(homedir, "Library", "Caches", "ms-playwright");
  return path4.join(homedir, ".cache", "ms-playwright");
}
function findFileInDir(dir, baseNames, maxDepth = 3) {
  const queue = [{ dir, depth: 0 }];
  while (queue.length) {
    const { dir: current, depth } = queue.shift();
    let entries;
    try {
      entries = fs4.readdirSync(current, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const entry of entries) {
      const full = path4.join(current, entry.name);
      if (entry.isFile() && baseNames.includes(entry.name)) return full;
      if (entry.isDirectory() && depth < maxDepth) queue.push({ dir: full, depth: depth + 1 });
    }
  }
  return null;
}
function executableNamesForPlatform(platform = process.platform) {
  const isWin = platform === "win32";
  return {
    shell: isWin ? ["chrome-headless-shell.exe", "headless_shell.exe"] : ["chrome-headless-shell"],
    chromium: isWin ? ["chrome.exe", "chromium.exe"] : ["chrome", "chromium"]
  };
}
function resolvePlaywrightCache(env = process.env) {
  const root = getBrowserCacheRoot({ env });
  if (!fs4.existsSync(root)) return null;
  const names = executableNamesForPlatform();
  const found = [];
  let entries;
  try {
    entries = fs4.readdirSync(root, { withFileTypes: true });
  } catch {
    return null;
  }
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    const m = /^(chromium_headless_shell|chromium)-(\d+)$/.exec(entry.name);
    if (!m) continue;
    const kind = m[1] === "chromium_headless_shell" ? "headless-shell" : "chromium";
    const dir = path4.join(root, entry.name);
    const file = findFileInDir(dir, kind === "headless-shell" ? names.shell : names.chromium);
    if (file) found.push({ executablePath: file, kind, revision: m[2], source: `playwright-cache:${root}` });
  }
  if (!found.length) return null;
  found.sort((a, b) => {
    if (a.kind !== b.kind) return a.kind === "headless-shell" ? -1 : 1;
    return Number(b.revision) - Number(a.revision);
  });
  return found[0];
}
function systemBrowserCandidates({ platform = process.platform, env = process.env } = {}) {
  const out = [];
  if (platform === "win32") {
    const roots = [env.PROGRAMFILES, env["PROGRAMFILES(X86)"], env.LOCALAPPDATA].filter(Boolean);
    for (const root of roots) {
      out.push(
        path4.join(root, "Google", "Chrome", "Application", "chrome.exe"),
        path4.join(root, "Microsoft", "Edge", "Application", "msedge.exe"),
        path4.join(root, "Chromium", "Application", "chrome.exe")
      );
    }
  } else if (platform === "darwin") {
    out.push(
      "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
      "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
      "/Applications/Chromium.app/Contents/MacOS/Chromium",
      "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser"
    );
  } else {
    const pathDirs = (env.PATH || "").split(path4.delimiter).filter(Boolean);
    const names = ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge", "microsoft-edge-stable", "brave-browser"];
    for (const dir of pathDirs) for (const name of names) out.push(path4.join(dir, name));
    out.push("/snap/bin/chromium", "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser");
  }
  return out;
}
function resolveBrowserExecutable(config = {}, env = process.env) {
  const explicit = config.browserPath || env.DOCX_BROWSER_EXECUTABLE || env.HBT_EXECUTABLE;
  if (explicit) {
    const abs = path4.resolve(String(explicit));
    if (!fs4.existsSync(abs)) {
      throw new DocxError(`Configured browser executable not found: ${abs}`, { code: "EBROWSER", hint: "Fix browserPath / DOCX_BROWSER_EXECUTABLE or remove it to auto-detect." });
    }
    return { executablePath: abs, kind: "explicit", source: "config/env" };
  }
  const cached = resolvePlaywrightCache(env);
  if (cached) return cached;
  for (const candidate of systemBrowserCandidates({ env })) {
    try {
      if (candidate && fs4.existsSync(candidate) && fs4.statSync(candidate).isFile()) {
        return { executablePath: candidate, kind: "system", source: "system-install" };
      }
    } catch {
    }
  }
  throw new DocxError("No Chromium/Chrome/Edge executable found for the headless-html renderer.", {
    code: "EBROWSER",
    hint: "Install one with: npx playwright install chromium --only-shell  (it is reused from the shared Playwright cache), or install Chrome/Edge, or set the plugin option browserPath / env DOCX_BROWSER_EXECUTABLE."
  });
}

// src/core/render/libreoffice.js
import fs6 from "node:fs";
import fsp from "node:fs/promises";
import os3 from "node:os";
import path6 from "node:path";
import { pathToFileURL } from "node:url";
import crypto2 from "node:crypto";

// src/core/render/process.js
import { spawn } from "node:child_process";
import fs5 from "node:fs";
import path5 from "node:path";
function runProcess(command, args, { timeoutMs = 12e4, cwd, env, signal } = {}) {
  return new Promise((resolve) => {
    let child;
    try {
      child = spawn(command, args, {
        cwd,
        env: env ? { ...process.env, ...env } : process.env,
        windowsHide: true,
        detached: false,
        shell: false,
        stdio: ["ignore", "pipe", "pipe"]
      });
    } catch (error) {
      resolve({ code: -1, stdout: "", stderr: error instanceof Error ? error.message : String(error), timedOut: false });
      return;
    }
    let stdout = "";
    let stderr = "";
    let settled = false;
    let timedOut = false;
    const finish = (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (signal) signal.removeEventListener("abort", onAbort);
      resolve({ code, stdout, stderr, timedOut });
    };
    const kill = () => {
      try {
        child.kill("SIGKILL");
      } catch {
      }
    };
    const onAbort = () => {
      kill();
      finish(-1);
    };
    const timer = setTimeout(() => {
      timedOut = true;
      kill();
      setTimeout(() => finish(-1), 1500);
    }, Math.max(1e3, timeoutMs));
    if (signal) {
      if (signal.aborted) {
        onAbort();
        return;
      }
      signal.addEventListener("abort", onAbort, { once: true });
    }
    child.stdout?.on("data", (d) => {
      stdout += String(d);
      if (stdout.length > 2e5) stdout = stdout.slice(-1e5);
    });
    child.stderr?.on("data", (d) => {
      stderr += String(d);
      if (stderr.length > 2e5) stderr = stderr.slice(-1e5);
    });
    child.on("error", (error) => {
      stderr += `
${error instanceof Error ? error.message : String(error)}`;
      finish(-1);
    });
    child.on("close", (code) => finish(code ?? -1));
  });
}
function findOnPath(names, env = process.env, platform = process.platform) {
  const pathDirs = (env.PATH || env.Path || "").split(platform === "win32" ? ";" : ":").filter(Boolean);
  const exts = platform === "win32" ? (env.PATHEXT || ".EXE;.CMD;.BAT;.COM").split(";").filter(Boolean) : [""];
  for (const dir of pathDirs) {
    for (const name of names) {
      const variants = platform === "win32" && !/\.[a-z0-9]+$/i.test(name) ? exts.map((e) => name + e.toLowerCase()) : [name];
      for (const variant of variants) {
        const full = joinPath(dir, variant);
        try {
          if (existsFile(full)) return full;
        } catch {
        }
      }
    }
  }
  return null;
}
function joinPath(dir, name) {
  return dir.endsWith("/") || dir.endsWith("\\") ? dir + name : `${dir}${path5.sep}${name}`;
}
function existsFile(file) {
  try {
    return fs5.statSync(file).isFile();
  } catch {
    return false;
  }
}

// src/core/render/libreoffice.js
function findSoffice(config = {}, env = process.env, platform = process.platform) {
  const explicit = config.sofficePath || env.DOCX_SOFFICE_PATH;
  if (explicit) {
    const abs = path6.resolve(String(explicit));
    if (!fs6.existsSync(abs)) {
      throw new DocxError(`Configured sofficePath not found: ${abs}`, {
        code: "ELIBREOFFICE",
        hint: "Fix the sofficePath plugin option / DOCX_SOFFICE_PATH env var, or remove it to auto-detect LibreOffice."
      });
    }
    return abs;
  }
  const names = platform === "win32" ? ["soffice.exe", "soffice.com", "soffice"] : ["soffice", "libreoffice"];
  const onPath = findOnPath(names, env, platform);
  if (onPath) return onPath;
  const candidates = [];
  if (platform === "win32") {
    for (const root of [env.PROGRAMFILES, env["PROGRAMFILES(X86)"], env.LOCALAPPDATA].filter(Boolean)) {
      candidates.push(path6.join(root, "LibreOffice", "program", "soffice.exe"), path6.join(root, "LibreOffice", "program", "soffice.com"));
    }
  } else if (platform === "darwin") {
    candidates.push("/Applications/LibreOffice.app/Contents/MacOS/soffice", "/opt/homebrew/bin/soffice", "/usr/local/bin/soffice");
  } else {
    candidates.push("/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/lib/libreoffice/program/soffice", "/snap/bin/libreoffice", "/opt/libreoffice/program/soffice");
  }
  for (const candidate of candidates) {
    try {
      if (candidate && fs6.existsSync(candidate)) return candidate;
    } catch {
    }
  }
  return null;
}
async function convertWithLibreOffice(options) {
  const { inputPath, outputPath, sofficePath } = options;
  const timeoutMs = options.timeoutMs ?? 18e4;
  const workDir = await fsp.mkdtemp(path6.join(os3.tmpdir(), `docx-lo-${crypto2.randomBytes(4).toString("hex")}-`));
  const outDir = path6.join(workDir, "out");
  const profileDir = path6.join(workDir, "profile");
  await fsp.mkdir(outDir, { recursive: true });
  await fsp.mkdir(profileDir, { recursive: true });
  try {
    const args = [
      `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
      "--headless",
      "--norestore",
      "--nolockcheck",
      "--nodefault",
      "--convert-to",
      "pdf",
      "--outdir",
      outDir,
      inputPath
    ];
    const res = await runProcess(sofficePath, args, { timeoutMs, signal: options.signal });
    if (res.code !== 0 || res.timedOut) {
      const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800);
      throw new DocxError(
        res.timedOut ? `LibreOffice timed out after ${Math.round(timeoutMs / 1e3)}s while converting "${path6.basename(inputPath)}".` : `LibreOffice failed to convert "${path6.basename(inputPath)}" to PDF (exit ${res.code}).${detail ? `
${detail}` : ""}`,
        { code: "ELIBREOFFICE" }
      );
    }
    const expected = path6.join(outDir, `${path6.basename(inputPath).replace(/\.[^.]+$/, "")}.pdf`);
    let pdfPath = expected;
    if (!fs6.existsSync(pdfPath)) {
      const pdfs = (await fsp.readdir(outDir)).filter((f) => f.toLowerCase().endsWith(".pdf"));
      if (!pdfs.length) {
        const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800);
        throw new DocxError(`LibreOffice reported success but produced no PDF for "${path6.basename(inputPath)}". ${detail}`, {
          code: "ELIBREOFFICE"
        });
      }
      pdfPath = path6.join(outDir, pdfs[0]);
    }
    const buffer = await fsp.readFile(pdfPath);
    await atomicWrite(outputPath, buffer);
    return { pdfPath: outputPath, renderer: "libreoffice", bytes: buffer.length };
  } finally {
    await fsp.rm(workDir, { recursive: true, force: true }).catch(() => {
    });
  }
}

// src/core/render/word-com.js
import fs7 from "node:fs";
import fsp2 from "node:fs/promises";
import os4 from "node:os";
import path7 from "node:path";
import crypto3 from "node:crypto";
var cachedAvailability = null;
function findPowerShell(env = process.env, platform = process.platform) {
  if (platform !== "win32") return null;
  const systemRoot = env.SystemRoot || env.WINDIR || "C:\\Windows";
  const builtin = path7.join(systemRoot, "System32", "WindowsPowerShell", "v1.0", "powershell.exe");
  try {
    if (fs7.existsSync(builtin)) return builtin;
  } catch {
  }
  return findOnPath(["powershell.exe", "pwsh.exe", "powershell", "pwsh"], env, platform);
}
function interpretWordProbe(res, timeoutMs = 0) {
  const stdout = String(res?.stdout ?? "").trim();
  const stderr = String(res?.stderr ?? "").trim();
  const okMatch = /(?:^|\n)\s*OK\s+(\S+)/.exec(stdout);
  if (okMatch) return { available: true, version: okMatch[1] };
  if (res?.timedOut) {
    const seconds = timeoutMs > 0 ? ` after ${Math.round(timeoutMs / 1e3)}s` : "";
    return { available: false, transient: true, reason: `Word COM probe timed out${seconds}` };
  }
  const errMatch = /(?:^|\n)\s*ERR\s+([\s\S]*)$/.exec(stdout);
  if (errMatch) {
    const reason = errMatch[1].trim().replace(/\s+/g, " ");
    return { available: false, reason: (reason || "Word COM unavailable").slice(0, 300) };
  }
  const detail = (stderr || stdout).replace(/\s+/g, " ").slice(0, 300);
  return { available: false, reason: detail || `PowerShell exit ${res?.code ?? "unknown"}` };
}
async function isWordComAvailable(config = {}, env = process.env, platform = process.platform) {
  if (platform !== "win32") return { available: false, reason: "not-windows" };
  if (config.disableWordCom === true) return { available: false, reason: "disabled" };
  const key = `${platform}:${env.SystemRoot || ""}`;
  const now = Date.now();
  if (cachedAvailability && cachedAvailability.key === key && (cachedAvailability.expiresAt === null || now < cachedAvailability.expiresAt)) {
    return cachedAvailability.value;
  }
  const ps = findPowerShell(env, platform);
  const probeTimeoutMs = Number(config.timeoutMs) > 0 ? Math.max(6e4, Number(config.timeoutMs)) : 12e4;
  if (!ps) {
    const value2 = { available: false, reason: "PowerShell was not found (needed to automate Microsoft Word)" };
    cachedAvailability = { key, value: value2, expiresAt: now + 6e4 };
    return value2;
  }
  const script = "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $ErrorActionPreference='Stop'; try { $w = New-Object -ComObject Word.Application; $v = $w.Version; [Console]::Out.Write('OK ' + $v); try { $w.Quit() } catch {} } catch { [Console]::Out.Write('ERR ' + $_.Exception.Message); exit 1 }";
  const res = await runProcess(
    ps,
    ["-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-Command", script],
    { timeoutMs: probeTimeoutMs, env }
  );
  const parsed = interpretWordProbe(res, probeTimeoutMs);
  const value = { ...parsed, powershell: ps };
  if (parsed.available) {
    cachedAvailability = { key, value, expiresAt: null };
  } else if (parsed.transient || !String((res.stdout || "") + (res.stderr || "")).trim()) {
    cachedAvailability = null;
  } else {
    cachedAvailability = { key, value, expiresAt: now + 6e4 };
  }
  return value;
}
async function convertWithWordCom(options) {
  const { inputPath, outputPath } = options;
  const timeoutMs = options.timeoutMs ?? 18e4;
  const availability = await isWordComAvailable({ timeoutMs: options.timeoutMs }, process.env, process.platform);
  if (!availability.available) {
    throw new DocxError(`Microsoft Word COM automation is unavailable (${availability.reason || "unknown reason"}).`, {
      code: "EWORDCOM"
    });
  }
  const workDir = await fsp2.mkdtemp(path7.join(os4.tmpdir(), `docx-word-${crypto3.randomBytes(4).toString("hex")}-`));
  const scriptPath = path7.join(workDir, "export-pdf.ps1");
  const script = `param(
  [Parameter(Mandatory = $true)][string]$InputPath,
  [Parameter(Mandatory = $true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  try { $word.AutomationSecurity = 3 } catch {}
  $doc = $word.Documents.Open($InputPath, $false, $true, $false)
  $doc.ExportAsFixedFormat($OutputPath, 17)
  $doc.Close($false)
  $doc = $null
  $word.Quit()
  $word = $null
} catch {
  if ($doc) { try { $doc.Close($false) } catch {} }
  if ($word) { try { $word.Quit() } catch {} }
  [Console]::Error.Write($_.Exception.Message)
  exit 1
}
`;
  try {
    await fsp2.writeFile(scriptPath, script, "utf8");
    const res = await runProcess(
      availability.powershell,
      [
        "-NoProfile",
        "-NonInteractive",
        "-WindowStyle",
        "Hidden",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        scriptPath,
        "-InputPath",
        inputPath,
        "-OutputPath",
        outputPath
      ],
      { timeoutMs, signal: options.signal }
    );
    if (res.code !== 0 || res.timedOut) {
      const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800);
      throw new DocxError(
        res.timedOut ? `Microsoft Word timed out after ${Math.round(timeoutMs / 1e3)}s while exporting "${path7.basename(inputPath)}".` : `Microsoft Word failed to export "${path7.basename(inputPath)}" to PDF (exit ${res.code}).${detail ? `
${detail}` : ""}`,
        { code: "EWORDCOM" }
      );
    }
    let stat;
    try {
      stat = await fsp2.stat(outputPath);
    } catch {
      throw new DocxError(`Microsoft Word reported success but did not create "${outputPath}".`, { code: "EWORDCOM" });
    }
    return { pdfPath: outputPath, renderer: "word-com", bytes: stat.size };
  } finally {
    await fsp2.rm(workDir, { recursive: true, force: true }).catch(() => {
    });
  }
}

// src/core/render/pdf.js
var pdfjsModule = null;
async function loadPdfjs() {
  if (pdfjsModule) return pdfjsModule;
  try {
    pdfjsModule = await import("pdfjs-dist/legacy/build/pdf.mjs");
    return pdfjsModule;
  } catch (error) {
    throw new DocxError(`pdfjs-dist is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" });
  }
}
async function openPdf(pdfBuffer) {
  const pdfjs = await loadPdfjs();
  const loadingTask = pdfjs.getDocument({
    data: new Uint8Array(pdfBuffer),
    useSystemFonts: true,
    disableFontFace: true,
    isEvalSupported: false,
    verbosity: 0
  });
  return loadingTask.promise;
}
async function getPdfPageCount(pdfBuffer) {
  const pdf = await openPdf(pdfBuffer);
  const count = pdf.numPages;
  await pdf.destroy?.();
  return count;
}
async function rasterizePdfBuffer(pdfBuffer, pages, dpi = 150) {
  const { createCanvas } = await import("@napi-rs/canvas");
  const pdf = await openPdf(pdfBuffer);
  try {
    const pageCount = pdf.numPages;
    const scale = Math.max(0.2, Math.min(4, dpi / 72));
    const images = [];
    for (const pageNumber of pages) {
      if (pageNumber < 1 || pageNumber > pageCount) continue;
      const page = await pdf.getPage(pageNumber);
      const viewport = page.getViewport({ scale });
      const canvas = createCanvas(Math.max(1, Math.ceil(viewport.width)), Math.max(1, Math.ceil(viewport.height)));
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport, canvas }).promise;
      const buffer = canvas.toBuffer("image/png");
      images.push({ page: pageNumber, buffer, width: canvas.width, height: canvas.height });
    }
    return { pageCount, images };
  } finally {
    await pdf.destroy?.();
  }
}

// src/core/render/headless-html.js
import fs8 from "node:fs/promises";
import path8 from "node:path";
import { createRequire } from "node:module";

// src/core/render/docx-html.js
var twToPt = (tw) => Math.round(Number(tw) / 20 * 100) / 100;
function escHtml(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function escAttr(text) {
  return escHtml(text).replace(/"/g, "&quot;");
}
var FONT_ALIASES = {
  \u5B8B\u4F53: "SimSun",
  SimSun: "SimSun",
  \u9ED1\u4F53: "SimHei",
  SimHei: "SimHei",
  \u5FAE\u8F6F\u96C5\u9ED1: "Microsoft YaHei",
  \u6977\u4F53: "KaiTi",
  KaiTi: "KaiTi",
  \u4EFF\u5B8B: "FangSong",
  FangSong: "FangSong",
  \u7B49\u7EBF: "DengXian"
};
function fontStack(ascii, hAnsi, eastAsia) {
  const names = [];
  for (const raw of [ascii, hAnsi, eastAsia]) {
    if (!raw) continue;
    const alias = FONT_ALIASES[raw] || raw;
    names.push(`"${alias}"`);
    if (alias !== raw) names.push(`"${raw}"`);
  }
  const fallback = ['"Microsoft YaHei"', '"Noto Sans CJK SC"', '"Noto Serif CJK SC"', '"WenQuanYi Micro Hei"', "sans-serif"];
  return [.../* @__PURE__ */ new Set([...names, ...fallback])].join(",");
}
var HIGHLIGHT_CSS = {
  yellow: "#ffff00",
  green: "#00ff00",
  cyan: "#00ffff",
  magenta: "#ff00ff",
  blue: "#0000ff",
  red: "#ff0000",
  darkBlue: "#000080",
  darkCyan: "#008080",
  darkGreen: "#008000",
  darkMagenta: "#800080",
  darkRed: "#800000",
  darkYellow: "#808000",
  darkGray: "#808080",
  lightGray: "#c0c0c0",
  black: "#000000",
  white: "#ffffff"
};
function toggleOn2(node) {
  const v = attr(node, "w:val");
  if (v === null) return true;
  return !["0", "false", "off"].includes(String(v).toLowerCase());
}
function mapAlign(value) {
  if (!value) return null;
  if (["center", "right", "both", "justify", "distribute", "left", "start", "end"].includes(value)) {
    if (value === "both" || value === "justify") return "justify";
    if (value === "start") return "left";
    if (value === "end") return "right";
    if (value === "distribute") return "justify";
    return value;
  }
  return null;
}
function extractPPr(pPr) {
  const out = {};
  if (!pPr) return out;
  const jc = firstChild(pPr, "w:jc");
  if (jc) out.align = attr(jc, "w:val");
  const spacing = firstChild(pPr, "w:spacing");
  if (spacing) {
    for (const key of ["before", "after", "line", "beforeLines", "afterLines"]) {
      const v = attr(spacing, `w:${key}`);
      if (v !== null && v !== "auto") out[`space_${key}`] = Number(v);
    }
    const rule = attr(spacing, "w:lineRule");
    if (rule) out.lineRule = rule;
  }
  const ind = firstChild(pPr, "w:ind");
  if (ind) {
    for (const key of ["left", "start", "right", "end", "firstLine", "hanging"]) {
      const v = attr(ind, `w:${key}`);
      if (v !== null) out[`ind_${key}`] = Number(v);
    }
  }
  const outline = firstChild(pPr, "w:outlineLvl");
  if (outline) out.outlineLvl = Number(attr(outline, "w:val"));
  const numPr = firstChild(pPr, "w:numPr");
  if (numPr) {
    const ilvl = firstChild(numPr, "w:ilvl");
    const numId = firstChild(numPr, "w:numId");
    if (ilvl) out.ilvl = Number(attr(ilvl, "w:val"));
    if (numId) out.numId = Number(attr(numId, "w:val"));
  }
  for (const tag of ["keepNext", "pageBreakBefore", "keepLines"]) {
    const n = firstChild(pPr, `w:${tag}`);
    if (n) out[tag] = toggleOn2(n);
  }
  const shd = firstChild(pPr, "w:shd");
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.fill = attr(shd, "w:fill");
  const pBdr = firstChild(pPr, "w:pBdr");
  if (pBdr) {
    for (const [side, key] of [["bottom", "borderBottom"], ["left", "borderLeft"], ["top", "borderTop"], ["right", "borderRight"]]) {
      const b = firstChild(pBdr, `w:${side}`);
      if (b && attr(b, "w:val") && attr(b, "w:val") !== "none" && attr(b, "w:val") !== "nil") {
        out[key] = { sz: Number(attr(b, "w:sz") ?? 4), color: attr(b, "w:color") || "auto", space: Number(attr(b, "w:space") ?? 0) };
      }
    }
  }
  return out;
}
function extractRPr(rPr) {
  const out = {};
  if (!rPr) return out;
  for (const [tag, key] of [["b", "bold"], ["i", "italic"], ["strike", "strike"], ["caps", "caps"]]) {
    const n = firstChild(rPr, `w:${tag}`);
    if (n) out[key] = toggleOn2(n);
  }
  const u = firstChild(rPr, "w:u");
  if (u) out.underline = attr(u, "w:val") !== "none";
  const color = firstChild(rPr, "w:color");
  if (color && attr(color, "w:val")) out.color = attr(color, "w:val");
  const sz = firstChild(rPr, "w:sz");
  if (sz) out.size = Number(attr(sz, "w:val"));
  const fonts = firstChild(rPr, "w:rFonts");
  if (fonts) {
    out.fontAscii = attr(fonts, "w:ascii");
    out.fontHAnsi = attr(fonts, "w:hAnsi");
    out.fontEastAsia = attr(fonts, "w:eastAsia");
  }
  const hl = firstChild(rPr, "w:highlight");
  if (hl) out.highlight = attr(hl, "w:val");
  const shd = firstChild(rPr, "w:shd");
  if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") out.shading = attr(shd, "w:fill");
  const va = firstChild(rPr, "w:vertAlign");
  if (va) out.vertAlign = attr(va, "w:val");
  const rStyle = firstChild(rPr, "w:rStyle");
  if (rStyle) out.rStyle = attr(rStyle, "w:val");
  return out;
}
function normalizeP(p) {
  if (p.ind_left === void 0 && p.ind_start !== void 0) p.ind_left = p.ind_start;
  if (p.ind_right === void 0 && p.ind_end !== void 0) p.ind_right = p.ind_end;
  return p;
}
function parseDocDefaults(stylesDoc) {
  const p = {};
  const r = {};
  if (!stylesDoc) return { p: { space_after: 160, space_line: 259, lineRule: "auto" }, r };
  const root = stylesDoc.documentElement;
  const defaults = firstChild(root, "w:docDefaults");
  if (defaults) {
    const pPrDef = firstChild(defaults, "w:pPrDefault");
    const rPrDef = firstChild(defaults, "w:rPrDefault");
    Object.assign(p, extractPPr(firstChild(pPrDef, "w:pPr")));
    Object.assign(r, extractRPr(firstChild(rPrDef, "w:rPr")));
  }
  if (p.space_after === void 0) p.space_after = 160;
  if (p.space_line === void 0) {
    p.space_line = 259;
    p.lineRule = "auto";
  }
  return { p, r };
}
function resolveParagraph2(styles, defaults, p) {
  const styleId = paragraphStyleId(p);
  const chain = styleChain(styles, styleId);
  let pAcc = { ...defaults.p };
  let rAcc = { ...defaults.r };
  for (const s of [...chain].reverse()) {
    pAcc = { ...pAcc, ...extractPPr(firstChild(s.element, "w:pPr")) };
    rAcc = { ...rAcc, ...extractRPr(firstChild(s.element, "w:rPr")) };
  }
  const directPPr = firstChild(p, "w:pPr");
  pAcc = { ...pAcc, ...extractPPr(directPPr) };
  return { p: normalizeP(pAcc), paraR: rAcc, styleId, chain };
}
function resolveRunFormat(styles, paraR, r) {
  const rPr = firstChild(r, "w:rPr");
  const direct = extractRPr(rPr);
  let acc = { ...paraR };
  if (direct.rStyle) {
    const chain = styleChain(styles, direct.rStyle);
    for (const s of [...chain].reverse()) acc = { ...acc, ...extractRPr(firstChild(s.element, "w:rPr")) };
  }
  acc = { ...acc, ...direct };
  return acc;
}
function runStyleCss(r) {
  const parts = [];
  const font = fontStack(r.fontAscii || r.fontHAnsi, r.fontHAnsi, r.fontEastAsia);
  parts.push(`font-family:${font}`);
  if (r.size) parts.push(`font-size:${r.size / 2}pt`);
  if (r.bold) parts.push("font-weight:700");
  if (r.italic) parts.push("font-style:italic");
  const deco = [];
  if (r.underline) deco.push("underline");
  if (r.strike) deco.push("line-through");
  if (deco.length) parts.push(`text-decoration-line:${deco.join(" ")}`);
  if (r.color && r.color !== "auto") parts.push(`color:#${r.color}`);
  if (r.highlight && HIGHLIGHT_CSS[r.highlight]) parts.push(`background-color:${HIGHLIGHT_CSS[r.highlight]}`);
  else if (r.shading) parts.push(`background-color:#${r.shading}`);
  if (r.vertAlign === "superscript") parts.push("vertical-align:super;font-size:70%");
  else if (r.vertAlign === "subscript") parts.push("vertical-align:sub;font-size:70%");
  if (r.caps) parts.push("text-transform:uppercase");
  return parts.join(";");
}
function paragraphStyleCss(p, opts = {}) {
  const parts = [];
  const align = mapAlign(p.align);
  if (align) parts.push(`text-align:${align}`);
  const fontSizePt = opts.fontSizePt ?? 11;
  if (p.space_before !== void 0) parts.push(`margin-top:${twToPt(p.space_before)}pt`);
  if (p.space_after !== void 0) parts.push(`margin-bottom:${twToPt(p.space_after)}pt`);
  if (p.space_beforeLines !== void 0) parts.push(`margin-top:${p.space_beforeLines / 100 * fontSizePt}pt`);
  if (p.space_afterLines !== void 0) parts.push(`margin-bottom:${p.space_afterLines / 100 * fontSizePt}pt`);
  if (p.space_line !== void 0) {
    if (p.lineRule === "exact" || p.lineRule === "atLeast") parts.push(`line-height:${twToPt(p.space_line)}pt`);
    else parts.push(`line-height:${Math.round(p.space_line / 240 * 1e3) / 1e3}`);
  }
  if (p.ind_left !== void 0) parts.push(`margin-left:${twToPt(p.ind_left)}pt`);
  if (p.ind_right !== void 0) parts.push(`margin-right:${twToPt(p.ind_right)}pt`);
  if (p.ind_firstLine !== void 0) parts.push(`text-indent:${twToPt(p.ind_firstLine)}pt`);
  if (p.ind_hanging !== void 0) parts.push(`text-indent:-${twToPt(p.ind_hanging)}pt`);
  if (p.fill) parts.push(`background-color:#${p.fill}`);
  for (const [key, prop] of [["borderBottom", "border-bottom"], ["borderTop", "border-top"], ["borderLeft", "border-left"], ["borderRight", "border-right"]]) {
    if (p[key]) {
      const color = p[key].color === "auto" ? "#444" : `#${p[key].color}`;
      parts.push(`${prop}:${Math.max(0.5, p[key].sz / 8)}pt solid ${color}`);
      if (p[key].space) parts.push(`${prop === "border-left" ? "padding-left" : prop === "border-top" ? "padding-top" : prop === "border-bottom" ? "padding-bottom" : "padding-right"}:${twToPt(p[key].space * 20)}pt`);
    }
  }
  if (opts.extra) parts.push(opts.extra);
  parts.push("white-space:pre-wrap;overflow-wrap:break-word;orphans:2;widows:2");
  return parts.join(";");
}
function toRoman(n) {
  const map = [[1e3, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
  let out = "";
  let v = Math.max(1, n);
  for (const [num, sym] of map) while (v >= num) {
    out += sym;
    v -= num;
  }
  return out;
}
function toLetters(n) {
  let out = "";
  let v = Math.max(1, n);
  while (v > 0) {
    v -= 1;
    out = String.fromCharCode(97 + v % 26) + out;
    v = Math.floor(v / 26);
  }
  return out;
}
function formatListNumber(n, fmt) {
  switch (fmt) {
    case "lowerLetter":
      return toLetters(n);
    case "upperLetter":
      return toLetters(n).toUpperCase();
    case "lowerRoman":
      return toRoman(n);
    case "upperRoman":
      return toRoman(n).toUpperCase();
    case "decimalZero":
      return String(n).padStart(2, "0");
    case "none":
      return "";
    default:
      return String(n);
  }
}
function createListState(numbering) {
  const counters = /* @__PURE__ */ new Map();
  return function marker(numId, ilvl) {
    const def = numbering.get(numId);
    if (!def) return null;
    const lvl = def.levels?.[ilvl];
    if (!lvl) return null;
    if (lvl.numFmt === "bullet") return { text: lvl.lvlText || "\u2022", left: lvl.left, hanging: lvl.hanging };
    if (lvl.numFmt === "none") return { text: "", left: lvl.left, hanging: lvl.hanging };
    let arr = counters.get(numId);
    if (!arr) {
      arr = [];
      counters.set(numId, arr);
    }
    if (arr[ilvl] === void 0) arr[ilvl] = (Number(lvl.start ?? 1) || 1) - 1;
    arr[ilvl] += 1;
    for (let l = ilvl + 1; l < 9; l += 1) arr[l] = void 0;
    const text = String(lvl.lvlText || `%${ilvl + 1}.`).replace(/%(\d)/g, (_, d) => {
      const idx = Number(d) - 1;
      const l = def.levels?.[idx];
      const val = arr[idx] ?? (Number(l?.start ?? 1) || 1);
      return formatListNumber(val, l?.numFmt ?? "decimal");
    });
    return { text, left: lvl.left, hanging: lvl.hanging };
  };
}
async function buildDocxHtml(model) {
  const pkg = model.pkg;
  const doc = model.doc;
  const styles = readStyles(pkg);
  const defaults = parseDocDefaults(pkg.has("word/styles.xml") ? pkg.xml("word/styles.xml") : null);
  const numbering = readNumberingMap(pkg);
  const listMarker = createListState(numbering);
  const docRels = await pkg.getRels("word/document.xml");
  const relById = new Map(docRels.map((r) => [r.id, r]));
  const mediaCache = /* @__PURE__ */ new Map();
  const imageMissing = /* @__PURE__ */ new Set();
  const footnotes = readFootnoteTexts(pkg, docRels);
  const warnings = [];
  async function mediaDataUri(partPath) {
    if (mediaCache.has(partPath)) return mediaCache.get(partPath);
    let uri = null;
    try {
      const buf = await pkg.readBuffer(partPath);
      const ext = (partPath.split(".").pop() || "").toLowerCase();
      const mime = ext === "png" ? "image/png" : ext === "jpeg" || ext === "jpg" ? "image/jpeg" : ext === "gif" ? "image/gif" : ext === "bmp" ? "image/bmp" : ext === "webp" ? "image/webp" : "application/octet-stream";
      uri = `data:${mime};base64,${buf.toString("base64")}`;
    } catch {
      uri = null;
    }
    mediaCache.set(partPath, uri);
    return uri;
  }
  async function renderRun(r, paraR) {
    const fmt = resolveRunFormat(styles, paraR, r);
    const parts = [];
    for (const child of childElements(r)) {
      const tag = child.tagName;
      if (tag === "w:t") {
        parts.push(escHtml(child.textContent ?? ""));
      } else if (tag === "w:tab") {
        parts.push(`<span style="display:inline-block;width:2em"></span>`);
      } else if (tag === "w:br") {
        if (attr(child, "w:type") === "page") parts.push(`<span class="docx-pagebreak"></span>`);
        else parts.push("<br/>");
      } else if (tag === "w:cr") {
        parts.push("<br/>");
      } else if (tag === "w:noBreakHyphen") {
        parts.push("-");
      } else if (tag === "w:drawing") {
        const blip = firstDescendant(child, "a:blip");
        const rId = blip ? attr(blip, "r:embed") : null;
        const rel = rId ? relById.get(rId) : null;
        const target = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null;
        const extent = firstDescendant(child, "wp:extent");
        const cx = extent ? Number(attr(extent, "cx") ?? 0) : 0;
        const cy = extent ? Number(attr(extent, "cy") ?? 0) : 0;
        const uri = target ? await mediaDataUri(target) : null;
        if (uri) {
          const size = cx && cy ? `width:${Math.round(cx / 12700 * 100) / 100}pt;height:${Math.round(cy / 12700 * 100) / 100}pt` : "max-width:100%";
          parts.push(`<img src="${uri}" style="${size};vertical-align:bottom" alt=""/>`);
        } else if (target) {
          if (!imageMissing.has(target)) {
            imageMissing.add(target);
            warnings.push(`image part not found: ${target}`);
          }
        }
      } else if (tag === "w:footnoteReference") {
        const id = Number(attr(child, "w:id") ?? 0);
        const text = footnotes.get(id);
        if (text) parts.push(`<span class="docx-footnote">${escHtml(text)}</span>`);
        else parts.push(`<sup>[${id}]</sup>`);
      } else if (tag === "w:pict" || tag === "w:object") {
      } else if (tag === "w:instrText" || tag === "w:fldChar" || tag === "w:commentReference" || tag === "w:footnoteRef" || tag === "w:endnoteReference") {
      } else if (tag === "w:sym") {
        const ch = attr(child, "w:char");
        if (ch) parts.push(escHtml(String.fromCharCode(parseInt(ch, 16))));
      }
    }
    const content = parts.join("");
    if (!content) return "";
    return `<span style="${escAttr(runStyleCss(fmt))}">${content}</span>`;
  }
  async function renderInlineChild(child, paraR, linkHref) {
    const tag = child.tagName;
    if (tag === "w:r") {
      return renderRun(child, paraR);
    }
    if (tag === "w:hyperlink") {
      const rId = attr(child, "r:id");
      const anchor = attr(child, "w:anchor");
      let href = anchor ? `#${anchor}` : "#";
      if (rId) {
        const rel = relById.get(rId);
        if (rel) href = rel.target;
      }
      return `<a href="${escAttr(href)}" style="color:#0563c1;text-decoration:underline">${await renderInlineChildren(child, paraR, href)}</a>`;
    }
    if (tag === "w:ins" || tag === "w:smartTag" || tag === "w:moveTo" || tag === "w:sdtContent") {
      return renderInlineChildren(child, paraR, linkHref);
    }
    if (tag === "w:sdt") {
      const content = firstChild(child, "w:sdtContent");
      return content ? renderInlineChildren(content, paraR, linkHref) : "";
    }
    if (tag === "w:fldSimple") {
      const instr = attr(child, "w:instr") || "";
      if (/^\s*TOC\b/i.test(instr)) {
        return `<span style="background:#eef2f7;border:1px dashed #9aa7b8;padding:1pt 4pt;color:#44546a">[TOC]</span>`;
      }
      return renderInlineChildren(child, paraR, linkHref);
    }
    if (tag === "m:oMath" || tag === "m:oMathPara" || tag === "w:oMath" || tag === "w:oMathPara") {
      return `<span style="font-family:'Cambria Math','Times New Roman',serif;font-style:italic">${escHtml(ommlToText(child))}</span>`;
    }
    return "";
  }
  async function renderInlineChildren(node, paraR, linkHref) {
    let out = "";
    for (const child of childElements(node)) {
      out += await renderInlineChild(child, paraR, linkHref);
    }
    return out;
  }
  function isPurePageBreakRun(r) {
    const kids = childElements(r).filter((c) => c.tagName !== "w:rPr");
    return kids.length === 1 && kids[0].tagName === "w:br" && attr(kids[0], "w:type") === "page";
  }
  async function renderParagraph(p, opts = {}) {
    const resolved = resolveParagraph2(styles, defaults, p);
    const pProps = resolved.p;
    let markerHtml = "";
    let listExtraCss = "";
    if (pProps.numId && pProps.numId > 0 && !opts.noListMarker) {
      const ilvl = pProps.ilvl ?? 0;
      const marker = listMarker(pProps.numId, ilvl);
      if (marker) {
        const left = pProps.ind_left ?? marker.left ?? 720 * (ilvl + 1);
        const hanging = pProps.ind_hanging ?? marker.hanging ?? 360;
        if (pProps.ind_left === void 0) listExtraCss += `margin-left:${twToPt(left)}pt;`;
        if (pProps.ind_firstLine === void 0 && pProps.ind_hanging === void 0) listExtraCss += `text-indent:-${twToPt(hanging)}pt;`;
        markerHtml = `<span style="display:inline-block;min-width:${twToPt(hanging)}pt;text-indent:0;white-space:nowrap">${escHtml(marker.text)}</span>`;
      }
    }
    const segments = [markerHtml];
    let field = null;
    for (const child of childElements(p)) {
      if (child.tagName === "w:r") {
        const fldChar = firstChild(child, "w:fldChar");
        if (fldChar) {
          const ftype = attr(fldChar, "w:fldCharType");
          if (ftype === "begin") {
            field = { instr: "", phase: "instr", result: "" };
            continue;
          }
          if (ftype === "separate") {
            if (field) field.phase = "result";
            continue;
          }
          if (ftype === "end") {
            if (field) {
              const upper = field.instr.trim().toUpperCase();
              let piece;
              if (/^PAGE\b/.test(upper)) piece = `<span class="docx-field-page"></span>`;
              else if (/^(NUMPAGES|SECTIONPAGES)\b/.test(upper)) piece = `<span class="docx-field-pages"></span>`;
              else if (/^TOC\b/.test(upper) && !field.result) {
                piece = `<span style="background:#eef2f7;border:1px dashed #9aa7b8;padding:1pt 4pt;color:#44546a">[TOC]</span>`;
              } else piece = field.result;
              segments[segments.length - 1] += piece;
            }
            field = null;
            continue;
          }
        }
        if (field) {
          const instrEl = firstChild(child, "w:instrText");
          if (instrEl) {
            field.instr += instrEl.textContent ?? "";
            continue;
          }
          if (field.phase === "result") {
            field.result += await renderInlineChild(child, resolved.paraR, null);
            continue;
          }
        }
        if (isPurePageBreakRun(child)) {
          segments.push("");
          continue;
        }
      }
      segments[segments.length - 1] += await renderInlineChild(child, resolved.paraR, null);
    }
    const heading = headingLevelOf(p, styles);
    const classes = ["docx-p"];
    if (heading) classes.push(`docx-h${heading}`);
    if (pProps.pageBreakBefore) classes.push("docx-pb-before");
    if (pProps.keepNext) classes.push("docx-keep-next");
    const style = paragraphStyleCss(pProps, { extra: listExtraCss || void 0 });
    if (segments.length === 1) {
      const inner = segments[0] || "<br/>";
      return `<p class="${classes.join(" ")}" style="${escAttr(style)}">${inner}</p>`;
    }
    let out = "";
    for (let i = 0; i < segments.length; i += 1) {
      const isLast = i === segments.length - 1;
      const seg = segments[i];
      if (!seg) {
        if (!isLast) out += `<div class="docx-pb-after"></div>`;
        continue;
      }
      out += `<p class="${classes.join(" ")}${isLast ? "" : " docx-pb-after"}" style="${escAttr(style)}">${seg}</p>`;
    }
    return out;
  }
  async function renderParagraphsInContainer(container, opts = {}) {
    let html = "";
    for (const child of childElements(container)) {
      if (child.tagName === "w:p") html += await renderParagraph(child, opts);
      else if (child.tagName === "w:tbl") html += await renderTable(child);
      else if (child.tagName === "w:sdt") {
        const content = firstChild(child, "w:sdtContent");
        if (content) html += await renderParagraphsInContainer(content, opts);
      }
    }
    return html;
  }
  function tableBordersCss(tbl, tblPr) {
    let bordersEl = tblPr ? firstChild(tblPr, "w:tblBorders") : null;
    if (!bordersEl) {
      const styleId = tblPr ? attr(firstChild(tblPr, "w:tblStyle") ?? tblPr, "w:val") : null;
      for (const s of styleChain(styles, styleId)) {
        const sp = firstChild(s.element, "w:tblPr");
        const b = sp ? firstChild(sp, "w:tblBorders") : null;
        if (b) {
          bordersEl = b;
          break;
        }
      }
    }
    const pick = (side) => {
      if (!bordersEl) return null;
      const b = firstChild(bordersEl, `w:${side}`);
      if (!b) return null;
      const val = attr(b, "w:val") || "single";
      if (["none", "nil"].includes(val)) return "none";
      const color = attr(b, "w:color");
      return `${Math.max(0.5, Number(attr(b, "w:sz") ?? 4) / 8)}pt solid ${!color || color === "auto" ? "#555" : `#${color}`}`;
    };
    return { top: pick("top"), left: pick("left"), bottom: pick("bottom"), right: pick("right"), insideH: pick("insideH"), insideV: pick("insideV") };
  }
  async function renderTable(tbl) {
    const tblPr = firstChild(tbl, "w:tblPr");
    const borders = tableBordersCss(tbl, tblPr);
    const gridEl = firstChild(tbl, "w:tblGrid");
    const gridCols = gridEl ? childElements(gridEl).filter((c) => c.tagName === "w:gridCol").map((c) => Number(attr(c, "w:w") ?? 0)) : [];
    const totalW = gridCols.reduce((a, b) => a + (b || 0), 0) || 9e3;
    let colgroup = "";
    if (gridCols.length) {
      colgroup = `<colgroup>${gridCols.map((w) => `<col style="width:${w ? Math.round(w / totalW * 1e4) / 100 : 0}%"/>`).join("")}</colgroup>`;
    }
    const rows = childElements(tbl).filter((c) => c.tagName === "w:tr");
    const active = /* @__PURE__ */ new Map();
    const rowEntries = [];
    for (const tr of rows) {
      const cells = childElements(tr).filter((c) => c.tagName === "w:tc");
      const entries = [];
      let col = 0;
      const incremented = /* @__PURE__ */ new Set();
      for (const tc of cells) {
        const tcPr = firstChild(tc, "w:tcPr");
        const gsEl = tcPr ? firstChild(tcPr, "w:gridSpan") : null;
        const gridSpan = Math.max(1, Number(gsEl ? attr(gsEl, "w:val") : 1) || 1);
        const vmEl = tcPr ? firstChild(tcPr, "w:vMerge") : null;
        const vMerge = vmEl ? attr(vmEl, "w:val") || "continue" : null;
        if (vMerge === "continue" && active.has(col)) {
          const entry2 = active.get(col);
          if (!incremented.has(entry2)) {
            entry2.rowSpan += 1;
            incremented.add(entry2);
          }
          entries.push({ coveredBy: entry2 });
          col += gridSpan;
          continue;
        }
        for (let c = col; c < col + gridSpan; c += 1) active.delete(c);
        const entry = { tc, col, colSpan: gridSpan, rowSpan: 1, tcPr, vMerge };
        entries.push(entry);
        if (vMerge === "restart") for (let c = col; c < col + gridSpan; c += 1) active.set(c, entry);
        col += gridSpan;
      }
      rowEntries.push(entries);
    }
    let rowsHtml = "";
    for (const entries of rowEntries) {
      let cellsHtml = "";
      for (const entry of entries) {
        if (entry.coveredBy) continue;
        const { tc, tcPr } = entry;
        const cellCss = [];
        const spanAttr = entry.rowSpan > 1 ? ` rowspan="${entry.rowSpan}"` : "";
        const colspanAttr = entry.colSpan > 1 ? ` colspan="${entry.colSpan}"` : "";
        if (borders.top) cellCss.push(`border-top:${borders.top};`);
        if (borders.bottom) cellCss.push(`border-bottom:${borders.bottom};`);
        if (borders.left) cellCss.push(`border-left:${borders.left};`);
        if (borders.right) cellCss.push(`border-right:${borders.right};`);
        const shd = tcPr ? firstChild(tcPr, "w:shd") : null;
        if (shd && attr(shd, "w:fill") && attr(shd, "w:fill") !== "auto") cellCss.push(`background-color:#${attr(shd, "w:fill")};`);
        const vAlign = tcPr ? firstChild(tcPr, "w:vAlign") : null;
        if (vAlign) {
          const va = attr(vAlign, "w:val");
          cellCss.push(`vertical-align:${va === "center" ? "middle" : va === "bottom" ? "bottom" : "top"};`);
        }
        const inner = await renderParagraphsInContainer(tc, {});
        cellsHtml += `<td${colspanAttr}${spanAttr} style="${escAttr(cellCss.join(""))}">${inner || '<p class="docx-p"><br/></p>'}</td>`;
      }
      rowsHtml += `<tr>${cellsHtml}</tr>`;
    }
    const tableCss = ["width:100%", "border-collapse:collapse", "table-layout:fixed", "margin:4pt 0"];
    if (borders.insideH && borders.insideH !== "none") tableCss.push(`--docx-inside-h:${borders.insideH}`);
    return `<table class="docx-table" style="${escAttr(tableCss.join(";"))}">${colgroup}<tbody>${rowsHtml}</tbody></table>`;
  }
  async function renderBlock2(block) {
    if (block.tagName === "w:p") return renderParagraph(block);
    if (block.tagName === "w:tbl") return renderTable(block);
    if (block.tagName === "w:sdt") {
      const content = firstChild(block, "w:sdtContent");
      return content ? renderParagraphsInContainer(content) : "";
    }
    return "";
  }
  const sections = model.sections();
  const blocks = model.blocks();
  const settingsDoc = pkg.has("word/settings.xml") ? pkg.xml("word/settings.xml") : null;
  const evenAndOdd = settingsDoc ? Boolean(firstChild(settingsDoc.documentElement, "w:evenAndOddHeaders")) : false;
  const inherited = { header: {}, footer: {} };
  const refsForSection = (sectPr, kind) => {
    const out = { ...inherited[kind] };
    const qname = kind === "header" ? "w:headerReference" : "w:footerReference";
    for (const ref of childElements(sectPr)) {
      if (ref.tagName !== qname) continue;
      const type = attr(ref, "w:type") || "default";
      const rId = attr(ref, "r:id");
      const rel = rId ? relById.get(rId) : null;
      if (rel) out[type] = pkg.resolveRelTarget("word/document.xml", rel);
    }
    inherited[kind] = out;
    return out;
  };
  const boxFor = (kind, align) => {
    const pos = kind === "header" ? "top" : "bottom";
    if (align === "center") return `${pos}-center`;
    if (align === "right" || align === "end") return `${pos}-right`;
    return `${pos}-left`;
  };
  function marginBoxes(part, kind) {
    const boxes = {};
    if (!part || !pkg.has(part)) return boxes;
    let pdoc;
    try {
      pdoc = pkg.xml(part);
    } catch {
      return boxes;
    }
    for (const p of Array.from(pdoc.documentElement.getElementsByTagName("w:p"))) {
      const pieces = fieldPieces(p);
      if (!pieces.length) continue;
      const pPr = firstChild(p, "w:pPr");
      const jc = pPr ? firstChild(pPr, "w:jc") : null;
      const align = jc ? attr(jc, "w:val") : "left";
      const box = boxFor(kind, align);
      if (!boxes[box]) boxes[box] = [];
      if (boxes[box].length) boxes[box].push({ type: "text", text: " " });
      for (const pc of pieces) boxes[box].push(pc);
    }
    return boxes;
  }
  const outSections = [];
  for (let idx = 0; idx < sections.length; idx += 1) {
    const sec = sections[idx];
    const n = idx + 1;
    const info = readPageSetup(sec.sectPr) || {};
    const size = info.size || { widthCm: 21, heightCm: 29.7, orientation: "portrait" };
    const m = info.margins || { top: 2.54, right: 3.17, bottom: 2.54, left: 3.17 };
    const headers = refsForSection(sec.sectPr, "header");
    const footers = refsForSection(sec.sectPr, "footer");
    const secBlocks = blocks.slice(sec.startBlock - 1, sec.endBlock);
    let secHtml = "";
    for (const block of secBlocks) secHtml += await renderBlock2(block);
    const breakType = info.breakType || "nextPage";
    let breakBefore = "page";
    if (idx === 0 || breakType === "continuous") breakBefore = "auto";
    else if (breakType === "evenPage") breakBefore = "right";
    else if (breakType === "oddPage") breakBefore = "left";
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
          even: { ...marginBoxes(headers.even, "header"), ...marginBoxes(footers.even, "footer") }
        },
        breakBefore
      }
    });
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
`;
  return { baseCss, sections: outSections, sectionCount: sections.length, warnings };
}
function fieldPieces(p) {
  const pieces = [];
  let field = null;
  let inResult = false;
  const pushText2 = (text) => {
    if (!text) return;
    const last = pieces[pieces.length - 1];
    if (last && last.type === "text") last.text += text;
    else pieces.push({ type: "text", text });
  };
  const visit = (node) => {
    for (const child of childElements(node)) {
      const tag = child.tagName;
      if (tag === "w:pPr" || tag === "w:rPr" || tag === "w:del" || tag === "w:moveFrom") continue;
      if (tag === "w:fldChar") {
        const type = attr(child, "w:fldCharType");
        if (type === "begin") {
          field = "";
          inResult = false;
        } else if (type === "separate") {
          if (field !== null) emitField(field, pieces, pushText2);
          inResult = true;
        } else if (type === "end") {
          if (field !== null && !inResult) emitField(field, pieces, pushText2);
          field = null;
          inResult = false;
        }
        continue;
      }
      if (tag === "w:instrText") {
        if (field !== null) field += child.textContent ?? "";
        continue;
      }
      if (tag === "w:t") {
        if (inResult && field !== null) continue;
        pushText2(child.textContent ?? "");
        continue;
      }
      if (tag === "w:tab") {
        pushText2(" ");
        continue;
      }
      if (tag === "w:br" || tag === "w:cr") {
        pushText2(" ");
        continue;
      }
      if (tag === "w:drawing" || tag === "w:pict" || tag === "w:object" || tag === "w:footnoteReference") continue;
      visit(child);
    }
  };
  visit(p);
  return pieces.filter((pc) => pc.type === "counter" || pc.text.length > 0);
}
function emitField(instr, pieces, pushText2) {
  const clean = instr.trim().toUpperCase();
  if (clean.startsWith("PAGE")) pieces.push({ type: "counter", name: "page" });
  else if (clean.startsWith("NUMPAGES") || clean.startsWith("SECTIONPAGES")) pieces.push({ type: "counter", name: "pages" });
  else if (clean.startsWith("TOC")) pushText2("[TOC]");
  else pushText2("");
}
function readFootnoteTexts(pkg, docRels) {
  const out = /* @__PURE__ */ new Map();
  const rel = docRels.find((r) => r.type === REL.footnotes);
  const part = rel ? pkg.resolveRelTarget("word/document.xml", rel) : null;
  if (!part || !pkg.has(part)) return out;
  try {
    const fdoc = pkg.xml(part);
    for (const fn of Array.from(fdoc.documentElement.getElementsByTagName("w:footnote"))) {
      const id = Number(attr(fn, "w:id") ?? 0);
      if (id <= 0) continue;
      const paras = childElements(fn).filter((c) => c.tagName === "w:p");
      const text = paras.map((p) => visibleText(p).trim()).filter(Boolean).join(" ");
      out.set(id, text);
    }
  } catch {
  }
  return out;
}

// src/core/render/headless-html.js
var require2 = createRequire(import.meta.url);
var ALL_BOXES = ["top-left", "top-center", "top-right", "bottom-left", "bottom-center", "bottom-right"];
var HEADER_FONT = '"Calibri","SimSun","\u5B8B\u4F53","Microsoft YaHei","Noto Sans CJK SC","Noto Serif CJK SC","WenQuanYi Micro Hei",sans-serif';
function resolvePagedPolyfillPath() {
  try {
    const main = require2.resolve("pagedjs");
    return path8.resolve(path8.dirname(main), "..", "dist", "paged.polyfill.js");
  } catch {
    return null;
  }
}
function counterCss(pieces) {
  if (!pieces || !pieces.length) return '""';
  return pieces.map((pc) => pc.type === "counter" ? `counter(${pc.name})` : JSON.stringify(pc.text)).join(" ");
}
function literalCss(pieces, globalPage, totalPages) {
  if (!pieces || !pieces.length) return "none";
  return pieces.map((pc) => JSON.stringify(String(pc.type === "counter" ? pc.name === "page" ? globalPage : totalPages : pc.text))).join(" ");
}
function marginBoxRules(boxes, { forDefault = false, allBoxes = [] } = {}) {
  const names = /* @__PURE__ */ new Set([...Object.keys(boxes), ...forDefault ? allBoxes : []]);
  let out = "";
  for (const box of ALL_BOXES) {
    if (!names.has(box)) continue;
    const pieces = boxes[box] || [];
    out += `  @${box} { content: ${counterCss(pieces)}; font-family: ${HEADER_FONT}; font-size: 9pt; color: #333; }
`;
  }
  return out;
}
function buildSectionHtml(built, section, { polyfillSource }) {
  const pg = section.page;
  const m = pg.margins;
  const allBoxes = [.../* @__PURE__ */ new Set([...ALL_BOXES.filter((b) => pg.boxes.default[b] || pg.boxes.first[b] || pg.boxes.even[b])])];
  const rules = [built.baseCss];
  rules.push(
    `@page {
  size: ${pg.widthCm}cm ${pg.heightCm}cm;
  margin: ${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm;
${marginBoxRules(pg.boxes.default, { forDefault: true, allBoxes })}}
`
  );
  const css = rules.join("");
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"/><title>preview</title><style>${css}</style></head><body><div class="docx-root">${section.bodyHtml}</div><script>window.PagedConfig={auto:false};window.addEventListener('error',function(e){window.__pagedError=String((e&&e.message)||e);});window.addEventListener('unhandledrejection',function(e){window.__pagedError=String((e&&e.reason)||e);});</script><script>${polyfillSource}</script><script>window.PagedPolyfill.preview().then(function(flow){window.__pagedDone=true;window.__pagedTotal=flow.total;},function(err){window.__pagedError=String((err&&err.stack)||err);});</script></body></html>`;
}
function buildMarginOverrideCss(section, { startPage, localCount, totalPages }) {
  const pg = section.page;
  const css = [];
  for (let k = 1; k <= localCount; k += 1) {
    const global = startPage + k - 1;
    let chosen = pg.boxes.default;
    if (pg.titlePage && k === 1) chosen = pg.boxes.first;
    else if (pg.evenAndOdd && global % 2 === 0) chosen = pg.boxes.even;
    for (const box of ALL_BOXES) {
      const content = literalCss(chosen[box], global, totalPages);
      css.push(`.pagedjs_page[data-page-number="${k}"] .pagedjs_margin-${box} > .pagedjs_margin-content::after { content: ${content} !important; }`);
    }
    css.push(`.pagedjs_page[data-page-number="${k}"] .docx-field-page::after { content: "${global}"; }`);
    css.push(`.pagedjs_page[data-page-number="${k}"] .docx-field-pages::after { content: "${totalPages}"; }`);
  }
  return css.join("\n");
}
var RENDER_BRIDGE_SCRIPT = `function waitImagesAndFonts(){
  return Promise.all(Array.from(document.images).map(function(img){
    return img.complete ? Promise.resolve() : new Promise(function(resolve){ img.onload = resolve; img.onerror = resolve; });
  })).then(function(){ return document.fonts && document.fonts.ready ? document.fonts.ready : null; });
}`;
async function renderWithHeadlessHtml(options) {
  const dpi = options.dpi ?? 150;
  const config = options.config || {};
  const resolved = resolveBrowserExecutable(config);
  let chromium;
  try {
    const mod = await import("playwright-core");
    chromium = mod.chromium;
  } catch (error) {
    throw new DocxError(`playwright-core is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" });
  }
  const polyfillPath = resolvePagedPolyfillPath();
  if (!polyfillPath) throw new DocxError("pagedjs is not installed (cannot find dist/paged.polyfill.js).", { code: "EINTERNAL" });
  const polyfillSource = (await fs8.readFile(polyfillPath, "utf8")).replace(/<\/script/gi, "<\\/script");
  let model;
  try {
    model = await DocumentModel.load(options.inputPath);
  } catch (error) {
    throw new DocxError(
      `headless-html renderer can only render OOXML .docx files: ${error instanceof Error ? error.message : String(error)}`,
      { code: "EFORMAT", hint: "For legacy .doc files install LibreOffice (or use Windows with Microsoft Word)." }
    );
  }
  const built = await buildDocxHtml(model);
  const sections = built.sections;
  if (!sections.length) throw new DocxError("Document has no sections to render.", { code: "ERENDER" });
  let browser;
  try {
    browser = await chromium.launch({
      executablePath: resolved.executablePath,
      headless: true,
      timeout: 45e3,
      args: ["--no-sandbox", "--disable-dev-shm-usage", "--font-render-hinting=none"]
    });
    const scale = Math.max(0.5, Math.min(4, dpi / 96));
    const context = await browser.newContext({ viewport: { width: 1600, height: 1300 }, deviceScaleFactor: scale });
    const page = await context.newPage();
    if (options.signal) {
      options.signal.addEventListener("abort", () => void browser.close().catch(() => {
      }), { once: true });
    }
    async function renderSection(section) {
      const html = buildSectionHtml(built, section, { polyfillSource });
      await page.setContent(html, { waitUntil: "load", timeout: 6e4 });
      await page.waitForFunction(() => window.__pagedDone === true || typeof window.__pagedError === "string", null, {
        timeout: 4e4
      });
      const state = await page.evaluate(
        `(() => (${RENDER_BRIDGE_SCRIPT})().then(() => ({ done: window.__pagedDone === true, error: window.__pagedError, pages: document.querySelectorAll(".pagedjs_page").length })))()`
      );
      if (state.error) {
        throw new DocxError(`Paged.js failed to paginate the document preview: ${state.error}`, { code: "ERENDER" });
      }
      if (!state.done) throw new DocxError("Paged.js did not finish paginating the document preview.", { code: "ERENDER" });
      return state.pages;
    }
    const counts = [];
    for (const section of sections) {
      counts.push(await renderSection(section));
    }
    const starts = [];
    let running = 1;
    for (const count of counts) {
      starts.push(running);
      running += count;
    }
    const pageCount = running - 1;
    if (!pageCount) throw new DocxError("Paged.js produced no pages for the document preview.", { code: "ERENDER" });
    const selected = options.selectPages ? options.selectPages(pageCount) : [1];
    const images = [];
    for (let idx = 0; idx < sections.length; idx += 1) {
      const start = starts[idx];
      const localCount = counts[idx];
      const localWanted = selected.filter((p) => p >= start && p < start + localCount).map((p) => ({ global: p, local: p - start + 1 }));
      if (!localWanted.length) continue;
      const renderedCount = await renderSection(sections[idx]);
      const overrideCss = buildMarginOverrideCss(sections[idx], {
        startPage: start,
        localCount: renderedCount,
        totalPages: pageCount
      });
      if (overrideCss.trim()) await page.addStyleTag({ content: overrideCss });
      for (const { global, local } of localWanted) {
        if (local > renderedCount) continue;
        const locator = page.locator(".pagedjs_page").nth(local - 1);
        const buffer = await locator.screenshot({ type: "png", animations: "disabled", timeout: 2e4 });
        images.push({ page: global, buffer });
      }
    }
    return { renderer: "headless-html", pageCount, images, warnings: built.warnings };
  } finally {
    if (browser) await browser.close().catch(() => {
    });
  }
}

// src/core/render/index.js
var ALL_RENDERERS = ["word-com", "libreoffice", "headless-html"];
var PDF_RENDERERS = ["word-com", "libreoffice"];
function cleanReason(reason) {
  return String(reason || "unavailable").trim().replace(/[.\s]+$/, "");
}
function rendererUnavailableHint(name) {
  if (name === "headless-html") {
    return "Install a browser with `npx playwright install chromium --only-shell` or set the browserPath option / DOCX_BROWSER_EXECUTABLE env var.";
  }
  if (name === "libreoffice") {
    return "Install LibreOffice or set the sofficePath option / DOCX_SOFFICE_PATH env var.";
  }
  return "Microsoft Word COM is only available on Windows with desktop Word installed.";
}
function normalizeRenderConfig(options = {}) {
  const raw = options && typeof options === "object" ? options : {};
  const order = Array.isArray(raw.rendererOrder) ? raw.rendererOrder.filter((name) => ALL_RENDERERS.includes(name)) : ALL_RENDERERS;
  const pdfOrder = Array.isArray(raw.pdfRendererOrder) ? raw.pdfRendererOrder.filter((name) => PDF_RENDERERS.includes(name)) : PDF_RENDERERS;
  return {
    sofficePath: raw.sofficePath || process.env.DOCX_SOFFICE_PATH || void 0,
    browserPath: raw.browserPath || process.env.DOCX_BROWSER_EXECUTABLE || process.env.HBT_EXECUTABLE || void 0,
    rendererOrder: order.length ? order : ALL_RENDERERS,
    pdfRendererOrder: pdfOrder.length ? pdfOrder : PDF_RENDERERS,
    disableWordCom: raw.disableWordCom === true,
    timeoutMs: Number(raw.timeoutMs) > 0 ? Number(raw.timeoutMs) : void 0
  };
}
async function checkRenderer(name, config = {}) {
  if (name === "word-com") {
    if (process.platform !== "win32") return { name, available: false, reason: "Windows only (Microsoft Word COM automation)" };
    const res = await isWordComAvailable(config);
    return res.available ? { name, available: true, detail: `Microsoft Word ${res.version || ""}`.trim() } : { name, available: false, reason: res.reason || "Microsoft Word not available" };
  }
  if (name === "libreoffice") {
    try {
      const soffice = findSoffice(config);
      return soffice ? { name, available: true, detail: soffice } : { name, available: false, reason: "LibreOffice (soffice) not found" };
    } catch (error) {
      return { name, available: false, reason: errorMessage(error) };
    }
  }
  if (name === "headless-html") {
    try {
      const exe = resolveBrowserExecutable(config);
      return { name, available: true, detail: `${exe.source} (${exe.kind})` };
    } catch (error) {
      return { name, available: false, reason: errorMessage(error) };
    }
  }
  return { name, available: false, reason: `unknown renderer "${name}"` };
}
function parsePageSpec(spec, pageCount, maxPages = 5) {
  const raw = spec === void 0 || spec === null || String(spec).trim() === "" ? "1" : String(spec).trim().toLowerCase();
  const cap = Math.max(1, Math.min(30, Math.floor(Number(maxPages) || 5)));
  let numbers = [];
  if (raw === "all" || raw === "*") {
    numbers = Array.from({ length: pageCount }, (_, i) => i + 1);
  } else {
    const parts = raw.split(",").map((s) => s.trim()).filter(Boolean);
    if (!parts.length) throw new DocxError(`Invalid pages specification "${spec}". Use "1", "2-4", "1,3,5" or "all".`, { code: "EARGS" });
    for (const part of parts) {
      const m = /^(\d+)(?:\s*[-~–]\s*(\d+))?$/.exec(part);
      if (!m) throw new DocxError(`Invalid pages specification "${spec}". Use "1", "2-4", "1,3,5" or "all".`, { code: "EARGS" });
      const a = Number(m[1]);
      const b = m[2] ? Number(m[2]) : a;
      if (a < 1 || b < a) throw new DocxError(`Invalid page range "${part}" in pages="${spec}".`, { code: "EARGS" });
      for (let p = a; p <= b; p += 1) numbers.push(p);
    }
  }
  numbers = [...new Set(numbers)].sort((x, y) => x - y);
  if (!numbers.length) throw new DocxError("No pages selected.", { code: "EARGS" });
  const invalid = numbers.filter((p) => p > pageCount);
  if (invalid.length) {
    throw new DocxError(`Page(s) ${invalid.join(", ")} out of range: the document has ${pageCount} page(s).`, {
      code: "EINDEX",
      hint: `Use pages "1".."${pageCount}" (or "all").`
    });
  }
  const truncated = numbers.length > cap;
  return { pages: truncated ? numbers.slice(0, cap) : numbers, requested: numbers.length, truncated, maxPages: cap };
}
async function withTempDir(fn) {
  const dir = await fsp3.mkdtemp(path9.join(os5.tmpdir(), `docx-render-${crypto4.randomBytes(4).toString("hex")}-`));
  try {
    return await fn(dir);
  } finally {
    await fsp3.rm(dir, { recursive: true, force: true }).catch(() => {
    });
  }
}
async function ensureInputExists(filePath) {
  try {
    await fsp3.access(filePath);
  } catch {
    throw new DocxError(`File not found: ${filePath}`, { code: "ENOENT" });
  }
}
async function exportTempPdf(filePath, rendererName, config, signal, dir) {
  const out = path9.join(dir, "out.pdf");
  if (rendererName === "word-com") {
    await convertWithWordCom({ inputPath: filePath, outputPath: out, signal, timeoutMs: config.timeoutMs });
  } else if (rendererName === "libreoffice") {
    const soffice = findSoffice(config);
    if (!soffice) throw new DocxError("LibreOffice (soffice) not found.", { code: "ELIBREOFFICE" });
    await convertWithLibreOffice({ inputPath: filePath, outputPath: out, sofficePath: soffice, signal, timeoutMs: config.timeoutMs });
  } else {
    throw new DocxError(`Renderer "${rendererName}" cannot export PDF.`, { code: "EARGS" });
  }
  return fsp3.readFile(out);
}
async function renderDocumentPages(options) {
  const config = normalizeRenderConfig(options.config);
  const dpi = Math.max(72, Math.min(300, Math.round(Number(options.dpi) || 150)));
  const requestedRenderer = options.renderer && options.renderer !== "auto" ? options.renderer : null;
  if (requestedRenderer && !ALL_RENDERERS.includes(requestedRenderer)) {
    throw new DocxError(`Unknown renderer "${requestedRenderer}". Use auto, word-com, libreoffice or headless-html.`, { code: "EARGS" });
  }
  await ensureInputExists(options.filePath);
  const order = requestedRenderer ? [requestedRenderer] : config.rendererOrder;
  const unavailable = [];
  const failures = [];
  for (const name of order) {
    const status = await checkRenderer(name, config);
    if (!status.available) {
      unavailable.push(`${name}: ${cleanReason(status.reason)}`);
      if (requestedRenderer) {
        throw new DocxError(`Renderer "${name}" is not available: ${cleanReason(status.reason)}.`, {
          code: "ERENDERER",
          hint: rendererUnavailableHint(name)
        });
      }
      continue;
    }
    try {
      if (name === "word-com" || name === "libreoffice") {
        const result2 = await withTempDir(async (dir) => {
          const pdfBuffer = await exportTempPdf(options.filePath, name, config, options.signal, dir);
          const pageCount = await getPdfPageCount(pdfBuffer);
          const spec2 = parsePageSpec(options.pages, pageCount, options.maxPages);
          const raster = await rasterizePdfBuffer(pdfBuffer, spec2.pages, dpi);
          return {
            renderer: name,
            pageCount,
            dpi,
            pages: spec2.pages,
            requestedPages: spec2.requested,
            truncated: spec2.truncated,
            maxPages: spec2.maxPages,
            images: raster.images,
            warnings: []
          };
        });
        return result2;
      }
      let spec = null;
      const result = await renderWithHeadlessHtml({
        inputPath: options.filePath,
        dpi,
        config,
        signal: options.signal,
        selectPages: (pageCount) => {
          spec = parsePageSpec(options.pages, pageCount, options.maxPages);
          return spec.pages;
        }
      });
      return {
        renderer: "headless-html",
        pageCount: result.pageCount,
        dpi,
        pages: spec?.pages ?? [],
        requestedPages: spec?.requested ?? 0,
        truncated: spec?.truncated ?? false,
        maxPages: spec?.maxPages ?? 5,
        images: result.images,
        warnings: result.warnings || []
      };
    } catch (error) {
      if (error instanceof DocxError && ["EINDEX", "EARGS"].includes(error.code)) throw error;
      failures.push(`${name}: ${errorMessage(error)}`);
      if (requestedRenderer) throw error;
    }
  }
  if (failures.length) {
    throw new DocxError(`All available renderers failed:
- ${failures.join("\n- ")}`, {
      code: "ERENDER",
      hint: unavailable.length ? `Unavailable: ${unavailable.join("; ")}` : void 0
    });
  }
  throw new DocxError(
    `No page renderer is available. Tried: ${order.join(", ")}. ${unavailable.length ? `Reasons: ${unavailable.join("; ")}` : ""}`.trim(),
    {
      code: "ERENDERER",
      hint: "Install a browser for the cross-platform headless-html renderer (`npx playwright install chromium --only-shell`), or install LibreOffice (or use Windows with Microsoft Word) for higher-fidelity rendering."
    }
  );
}
async function exportDocumentPdf(options) {
  const config = normalizeRenderConfig(options.config);
  const requestedRenderer = options.renderer && options.renderer !== "auto" ? options.renderer : null;
  if (requestedRenderer && !PDF_RENDERERS.includes(requestedRenderer)) {
    throw new DocxError(`Unknown PDF renderer "${requestedRenderer}". Use auto, word-com or libreoffice.`, { code: "EARGS" });
  }
  await ensureInputExists(options.filePath);
  try {
    await fsp3.mkdir(path9.dirname(options.outputPath), { recursive: true });
  } catch (error) {
    throw new DocxError(`Cannot create output directory "${path9.dirname(options.outputPath)}": ${errorMessage(error)}`, {
      code: "EOUTPUT"
    });
  }
  const order = requestedRenderer ? [requestedRenderer] : config.pdfRendererOrder;
  const unavailable = [];
  const failures = [];
  for (const name of order) {
    const status = await checkRenderer(name, config);
    if (!status.available) {
      unavailable.push(`${name}: ${cleanReason(status.reason)}`);
      if (requestedRenderer) {
        throw new DocxError(`Renderer "${name}" is not available: ${cleanReason(status.reason)}.`, {
          code: "ERENDERER",
          hint: rendererUnavailableHint(name)
        });
      }
      continue;
    }
    try {
      if (name === "word-com") {
        return await convertWithWordCom({
          inputPath: options.filePath,
          outputPath: options.outputPath,
          signal: options.signal,
          timeoutMs: config.timeoutMs
        });
      }
      const soffice = findSoffice(config);
      if (!soffice) throw new DocxError("LibreOffice (soffice) not found.", { code: "ELIBREOFFICE" });
      return await convertWithLibreOffice({
        inputPath: options.filePath,
        outputPath: options.outputPath,
        sofficePath: soffice,
        signal: options.signal,
        timeoutMs: config.timeoutMs
      });
    } catch (error) {
      failures.push(`${name}: ${errorMessage(error)}`);
      if (requestedRenderer) throw error;
    }
  }
  if (failures.length) {
    throw new DocxError(`PDF export failed:
- ${failures.join("\n- ")}`, {
      code: "ERENDER",
      hint: unavailable.length ? `Unavailable: ${unavailable.join("; ")}` : void 0
    });
  }
  throw new DocxError(
    `PDF export requires Microsoft Word (Windows) or LibreOffice, but neither is available. ${unavailable.length ? `Reasons: ${unavailable.join("; ")}` : ""}`.trim(),
    {
      code: "ERENDERER",
      hint: "Install LibreOffice (provides `soffice`) on Linux/macOS/Windows, or run on Windows with Microsoft Word installed. You can also point the plugin option sofficePath / env DOCX_SOFFICE_PATH to a soffice executable."
    }
  );
}

// src/tools.js
var PAGE_OPTION_SCHEMA = {
  type: "object",
  description: 'Page setup. size: A4|A3|A5|B4|B5|Letter|Legal or {width,height} (cm). orientation: portrait|landscape. margins: {top,right,bottom,left,header,footer,gutter} in cm (numbers) or strings like "1in".',
  properties: {
    size: { oneOf: [{ type: "string" }, { type: "object", properties: { width: { type: ["number", "string"] }, height: { type: ["number", "string"] } }, required: ["width", "height"] }] },
    orientation: { type: "string", enum: ["portrait", "landscape"] },
    margins: {
      type: "object",
      properties: {
        top: { type: ["number", "string"] },
        right: { type: ["number", "string"] },
        bottom: { type: ["number", "string"] },
        left: { type: ["number", "string"] },
        header: { type: ["number", "string"] },
        footer: { type: ["number", "string"] },
        gutter: { type: ["number", "string"] }
      },
      additionalProperties: false
    }
  },
  additionalProperties: false
};
var EDIT_OPS_DOC = `ops: ordered array of operations (each index is a 1-based block number from docx_read; paragraphs and tables are counted together; omit index/"end" appends at the end; each op sees the result of previous ops):
- insert_markdown {index?, markdown, style?}: parse markdown (headings #, bold/italic/strike/code, links, images ![alt](path){width=8cm height=5cm}, nested lists, GFM tables, blockquotes, fenced code, $$math$$ / $math$, [TOC], a line "\\pagebreak" for a page break) and insert blocks.
- insert_heading {index?, level 1-6, text (inline markdown)}
- insert_paragraph {index?, text | markdown | runs:[Run], style?, align? left|center|right|justify, spacing?{before,after (pt),line (multiplier)}, indent?{left,right,firstLine,hanging (cm)}, outlineLevel? 0-8 (0=Heading1), bold?, italic?, underline?, strike?, color?, size? (pt), font?, highlight?, bullet?, numbered?}
- update_paragraph {index, text | markdown | runs?, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? {sz,color} | null, shading? hex | null, clearDirectFormatting? true | string[], clearRunFormatting? (default true with true), keepParagraphProps? string[], keepRunProps? string[]} (replaces content when text/markdown/runs given, keeps paragraph properties; null removes a property/element, e.g. indent:null, spacing:null, align:null, indent:{firstLine:null})
- delete_block {index, count? (default 1)}
- replace_text {find | regex, replace, matchCase? (default true), all? (default true), index? (limit to one paragraph), occurrence?, trackChanges? false, author?} (regex replace supports $1..$9)
- format_text {index?, find | regex?, occurrence?, all?, formatting:{bold?,italic?,underline?,strike?,color?,size?,font?,highlight?,superscript?,subscript?,clear?}} (no find/regex = whole paragraph(s); booleans false remove formatting)
- set_paragraph_style {index, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? | null, shading? | null, clearDirectFormatting? true | string[], clearRunFormatting? (default true with true), keepParagraphProps? string[], keepRunProps? string[]} (clearDirectFormatting:true removes direct paragraph props except pStyle/sectPr and direct run formatting except rStyle (nested options to keep listed props); a string array like ["indent","spacing","bold"] clears only those; null values remove elements/attributes)
- update_style {styleId? | name?, type? paragraph|character|table|numbering, name?, basedOn? | null, next? | null, link? | null, uiPriority?, qFormat?, customStyle?, builtIn?, default?, outlineLevel? 0-8, paragraph?{align/alignment, spacing, indent, keepNext, keepLines, pageBreakBefore, borderBottom, shading, outlineLevel}, run?{bold, italic, underline, strike, color, size/fontSize (pt), font, highlight, superscript, subscript, vertAlign, shading, style}, removeParagraphProps? string[], removeRunProps? string[], updateLinkedStyle? (default true)} (upsert: creates the style when no existing style matches styleId or style name, case-insensitive; incremental update keeps untouched properties; when the style has a w:link character style like "\u6807\u9898 2 Char", run changes are mirrored to it; updating by name can match localised built-in styles such as styleId="2" name="heading 2")
- insert_table {index?, rows: string[][], header? true, style? "TableGrid", columnWidths? cm[], alignments? ("left"|"center"|"right")[], align?}
- update_table_cell {index (table block), row (1-based), col (1-based), markdown | text}
- add_table_row {index, values: string[], position? (1-based row to insert before; default append)}
- delete_table_row {index, row}
- merge_table_cells {index, row, col, rowSpan? (default 1), colSpan? (default 1)} (content of merged cells is appended to the top-left cell)
- insert_image {index?, image (local path relative to project, absolute path, URL, or data: URL), width?/height? (cm or "12pt"), align? center|left|right, alt?}
- insert_page_break {index?}
- remove_page_breaks {index, scope? "all"|"start" (default "all")} (deletes run-level <w:br w:type="page"/> page breaks in the paragraph; "start" only leading breaks before visible text; removes runs left empty, keeps the paragraph)
- insert_section {index, type? nextPage|continuous|evenPage|oddPage, page? {size?, orientation?, margins?}, pageNumberStart?, pageNumberFormat?, inheritPageNumbering? false} (starts a new section at block index; page settings apply to the new section; the new section does NOT inherit the previous section's page-number restart/format unless inheritPageNumbering=true; pageNumberStart/pageNumberFormat set w:pgNumType on the new section)
- set_page_setup {section? "all"|"last"|n (default "all"), size?, orientation?, margins?}
- set_page_numbering {section? "all"|"last"|n (default "all"), start? integer 0-32767 | null, format? decimal|lowerRoman|upperRoman|lowerLetter|upperLetter|chineseCounting|chineseCountingThousand|... | null, clear? true} (sets w:pgNumType start/fmt on the section; null removes that attribute; clear:true removes w:pgNumType entirely)
- set_header {content (markdown; use {{page}} and {{pages}} for page numbers; "" removes it), type? default|first|even, section? "all"|"last"|n}
- set_footer {content, type?, section?} (same as set_header)
- insert_toc {index?, minLevel? 1, maxLevel? 3, placeholder?, requireHeadings? false} (updates fields on open; Word/WPS fills entries when updating the field; returns headingCounts and headingsInRange; if no headings exist in minLevel..maxLevel it still inserts the field but returns warning; requireHeadings:true makes that an error)
- add_bookmark {index, name (letters/digits/_/-, no spaces), find? | regex?} (wraps matched text or the whole paragraph)
- add_comment {index, find? | regex?, comment (markdown), author?, initials?}
- add_footnote {index, find? | regex?, footnote (markdown)} (reference is placed after the match or at paragraph end)
- insert_formula {index?, latex? | omml? (raw <m:oMath> XML), display? true} (LaTeX subset: \\frac, \\sqrt, ^, _, _, \\sum/\\int/\\prod with limits, greek letters, \\left( \\right), matrix/pmatrix/bmatrix/cases/aligned, \\text, \\mathbf)
- set_watermark {text, color? "BFBFBF", opacity? 0.35, rotation? -45, fontSize?, font?, section?}
Sizes: spacing before/after in points, line as multiple; indent, margins and image width/height in cm (numbers) or unit strings ("12pt","1in","10mm"); colors "RRGGBB".
Available operations: ${EDIT_OP_NAMES.join(", ")}.`;
function createDocxTools({ baseDir, config } = {}) {
  if (typeof baseDir !== "string" || !baseDir) throw new Error("opencode-docx-editor: baseDir is required");
  const renderConfig = normalizeRenderConfig(config || {});
  const resolvePath = (input) => resolveUserPath(baseDir, input);
  const rel = (abs) => displayPath(baseDir, abs);
  async function sniffKind(abs) {
    let handle;
    try {
      handle = await fs9.open(abs, "r");
      const buf = Buffer.alloc(8);
      const { bytesRead } = await handle.read(buf, 0, 8, 0);
      if (bytesRead >= 4 && buf[0] === 80 && buf[1] === 75) return "docx";
      if (bytesRead >= 8 && buf[0] === 208 && buf[1] === 207 && buf[2] === 17 && buf[3] === 224) return "doc";
      return "unknown";
    } catch {
      return "missing";
    } finally {
      await handle?.close().catch(() => {
      });
    }
  }
  async function requireFile(input) {
    const abs = resolvePath(input);
    const kind = await sniffKind(abs);
    if (kind === "missing") throw new DocxError(`File not found: ${rel(abs)} (resolved to ${abs})`, { code: "ENOENT" });
    return { abs, kind };
  }
  const tools = [];
  tools.push({
    name: "create",
    description: "Create a new blank .docx file (with built-in Word styles: Heading1-6, Title, Subtitle, Quote, ListParagraph, TableGrid, FootnoteText, Header/Footer, TOC1-3...) and optional page setup. Fails if the file already exists unless overwrite=true (then the old file is backed up as <file>.bak). After creating, add content with docx_append_markdown, docx_edit, docx_add_table or docx_add_image. Legacy .doc cannot be created.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: 'Output path relative to the project (e.g. "docs/report.docx") or absolute. ".docx" is appended when no extension is given.' },
        overwrite: { type: "boolean", description: "Allow replacing an existing file (default false)." },
        page: PAGE_OPTION_SCHEMA,
        title: { type: "string", description: "Optional document title stored in core properties." },
        author: { type: "string", description: "Optional author stored in core properties." }
      },
      required: ["path"],
      additionalProperties: false
    },
    execute: async (input) => {
      let abs = resolvePath(input.path);
      const ext = path10.extname(abs).toLowerCase();
      if (!ext) abs += ".docx";
      else if (ext === ".doc") {
        throw new DocxError("Cannot create legacy binary .doc files; create a .docx instead.", { code: "EFORMAT" });
      } else if (ext !== ".docx") {
        throw new DocxError(`Unsupported output extension "${ext}". Use .docx.`, { code: "EARGS" });
      }
      const exists = await fileExists(abs);
      if (exists && input.overwrite !== true) {
        throw new DocxError(`File already exists: ${rel(abs)}. Pass overwrite=true to replace it (a .bak backup is kept), or choose another path.`, {
          code: "EEXISTS"
        });
      }
      const pkg = await createBlankPackage({ page: input.page, title: input.title, author: input.author });
      const buffer = await pkg.toBuffer();
      let backupPath = null;
      if (exists) backupPath = (await writeDocxWithBackup(abs, buffer)).backupPath;
      else await atomicWrite(abs, buffer);
      return {
        content: JSON.stringify(
          {
            path: rel(abs),
            created: true,
            blocks: 0,
            backup: backupPath ? rel(backupPath) : null,
            next: "Add content with docx_append_markdown {path, markdown} or docx_edit {path, ops:[...]}, then verify with docx_read / docx_render_page."
          },
          null,
          2
        ),
        metadata: { path: rel(abs) }
      };
    }
  });
  tools.push({
    name: "read",
    description: "Read a Word document. For .docx returns a structured outline: each body block with its 1-based block number (used by docx_edit), style label (H1..H6, P, List, Quote, Title), paragraph text (fields shown as {{PAGE}}), tables as markdown-like grids, plus sections (page size/margins, break type, page numbering), headers/footers, comments, footnotes and metadata. Section-break paragraphs are marked like '[section break: nextPage]'. detail='runs' also lists run-level formatting; detail='outline' lists only headings and tables. include:['styles'] lists paragraph/character styles with explicit properties (font size, bold/italic, colour, font, outline level, spacing, indent, basedOn/link). Legacy binary .doc returns extracted plain text only (read-only; cannot be edited).",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Document path (.docx or legacy .doc)." },
        detail: { type: "string", enum: ["text", "runs", "outline"], description: "Level of detail (default text)." },
        from: { type: "integer", minimum: 1, description: "First block number to show (1-based)." },
        to: { type: "integer", minimum: 1, description: "Last block number to show (1-based)." },
        include: {
          type: "array",
          items: { type: "string", enum: ["metadata", "sections", "headers", "footers", "comments", "footnotes", "styles"] },
          description: "Extra sections to include. Default: all except styles."
        }
      },
      required: ["path"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind === "doc") {
        const text2 = await readLegacyDoc(abs);
        return { content: text2, metadata: { path: rel(abs), format: "doc", readonly: true } };
      }
      if (kind !== "docx") {
        throw new DocxError(`Unsupported file format: ${rel(abs)} is neither .docx (ZIP) nor legacy .doc (OLE).`, { code: "EFORMAT" });
      }
      const model = await DocumentModel.load(abs);
      const text = await describeDocx(model, {
        detail: input.detail || "text",
        from: input.from,
        to: input.to,
        include: Array.isArray(input.include) ? input.include : void 0
      });
      return { content: text, metadata: { path: rel(abs), format: "docx", blocks: model.blockCount(), sections: model.sections().length } };
    }
  });
  tools.push({
    name: "edit",
    description: "Apply a batch of formatting-preserving edits to an existing .docx (operates directly on OOXML; untouched parts keep their original XML). Operations run sequentially and all-or-nothing (if any op fails, nothing is written). Before saving, the previous file is copied to <file>.bak. " + EDIT_OPS_DOC + " Returns per-operation results (e.g. firstIndex of inserted blocks, replaced counts) and the new block count. Verify with docx_read and visually with docx_render_page.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path (legacy .doc is read-only)." },
        ops: {
          type: "array",
          minItems: 1,
          description: 'Ordered edit operations. Each item is an object with an "op" field and op-specific parameters.',
          items: {
            type: "object",
            properties: {
              op: { type: "string", enum: EDIT_OP_NAMES }
            },
            required: ["op"],
            additionalProperties: true
          }
        }
      },
      required: ["path", "ops"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx") {
        throw new DocxError(`${rel(abs)} is not an OOXML .docx file; editing legacy .doc is not supported (read-only). Convert it to .docx first.`, {
          code: "EFORMAT"
        });
      }
      const model = await DocumentModel.load(abs);
      const results = await applyEditOps(model, input.ops, { baseDir });
      setUpdateFields(model.pkg, true);
      const buffer = await model.pkg.toBuffer();
      const { backupPath } = await writeDocxWithBackup(abs, buffer);
      return {
        content: JSON.stringify(
          {
            path: rel(abs),
            backup: backupPath ? rel(backupPath) : null,
            blocks: model.blockCount(),
            results,
            hint: "Run docx_read to verify content/indices, and docx_render_page to check the visual layout."
          },
          null,
          2
        ),
        metadata: { path: rel(abs), blocks: model.blockCount() }
      };
    }
  });
  tools.push({
    name: "rewrite",
    description: "Rewrite mode: rebuild a .docx from markdown with fresh layout (like creating a new document), replacing the original body. Page setup (size/orientation/margins/columns) is copied from the existing document unless keepPageSetup=false. Existing headers/footers/comments/footnotes and custom styles are NOT preserved (use docx_edit for fidelity-preserving changes). The target file is backed up as <file>.bak before overwriting (unless outputPath points to a new file).",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Existing .docx whose page setup is reused and which is overwritten by default." },
        markdown: { type: "string", description: "Full new content in markdown (see docx_append_markdown for supported syntax)." },
        outputPath: { type: "string", description: "Optional different output path; the source file is left untouched." },
        keepPageSetup: { type: "boolean", description: "Copy page size/margins/orientation from the source document (default true)." }
      },
      required: ["path", "markdown"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file.`, { code: "EFORMAT" });
      const source = await DocumentModel.load(abs);
      const pkg = await createBlankPackage();
      const model = await DocumentModel.fromPackage(pkg, abs);
      if (input.keepPageSetup !== false) {
        const srcSectPr = source.bodySectPr();
        const dstSectPr = model.ensureBodySectPr();
        if (srcSectPr) {
          for (const tag of ["w:pgSz", "w:pgMar", "w:cols", "w:docGrid", "w:pgNumType"]) {
            const srcNode = firstChild(srcSectPr, tag);
            if (!srcNode) continue;
            const old = firstChild(dstSectPr, tag);
            const clone = model.doc.importNode(srcNode, true);
            if (old) dstSectPr.replaceChild(clone, old);
            else dstSectPr.appendChild(clone);
          }
        }
      }
      const blocks = parseMarkdown(String(input.markdown ?? ""));
      const ctx = {
        pkg,
        doc: model.doc,
        partPath: "word/document.xml",
        baseDir,
        maxWidthTwips: getContentWidthTwips(model.bodySectPr())
      };
      const elements = await renderBlocks(blocks, ctx);
      model.insertElements(elements, null);
      setUpdateFields(pkg, true);
      const outAbs = input.outputPath ? resolvePath(input.outputPath) : abs;
      if (path10.extname(outAbs).toLowerCase() !== ".docx") {
        throw new DocxError(`Output path must end with .docx: ${rel(outAbs)}`, { code: "EARGS" });
      }
      const buffer = await pkg.toBuffer();
      let backupPath = null;
      if (await fileExists(outAbs)) backupPath = (await writeDocxWithBackup(outAbs, buffer)).backupPath;
      else await atomicWrite(outAbs, buffer);
      return {
        content: JSON.stringify(
          {
            path: rel(outAbs),
            source: rel(abs),
            blocks: model.blockCount(),
            backup: backupPath ? rel(backupPath) : null,
            mode: "rewrite"
          },
          null,
          2
        ),
        metadata: { path: rel(outAbs), blocks: model.blockCount() }
      };
    }
  });
  tools.push({
    name: "append_markdown",
    description: "Shortcut: append (or insert before block `index`) a markdown fragment into an existing .docx, preserving everything already in the document. Supported markdown: ATX headings (#..######) -> Heading1-6; paragraphs with **bold**, *italic*, ***bold italic***, ~~strike~~, `code`, [links](url), ![images](path){width=8cm height=5cm}, autolinks, hard breaks; nested ordered/unordered lists and task lists; GFM pipe tables (first row = header); > blockquotes; ``` fenced code blocks; --- horizontal rule; $$display math$$ / $inline math$ (LaTeX subset); [TOC] table of contents field; a line containing \\pagebreak for a page break; {{page}} / {{pages}} page-number fields. Relative image paths resolve against the project directory. Previous file is backed up to <file>.bak.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        markdown: { type: "string", description: "Markdown content to insert." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: 'Insert before this 1-based block number; omit or "end" to append.' },
        style: { type: "string", description: "Optional paragraph style ID applied to inserted paragraphs that have no style of their own." }
      },
      required: ["path", "markdown"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" });
      const model = await DocumentModel.load(abs);
      const results = await applyEditOps(
        model,
        [{ op: "insert_markdown", index: input.index, markdown: input.markdown, style: input.style }],
        { baseDir }
      );
      setUpdateFields(model.pkg, true);
      const buffer = await model.pkg.toBuffer();
      const { backupPath } = await writeDocxWithBackup(abs, buffer);
      return {
        content: JSON.stringify(
          { path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] },
          null,
          2
        ),
        metadata: { path: rel(abs), blocks: model.blockCount() }
      };
    }
  });
  tools.push({
    name: "add_table",
    description: "Shortcut: insert a table into a .docx. rows is a 2D array of cell strings (inline markdown allowed). When header=true (default) the first row is styled as a header row (bold, shaded, repeats on page breaks). Use columnWidths (cm) or alignments to control layout, or docx_edit ops (update_table_cell, add_table_row, merge_table_cells...) to change it later.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        rows: { type: "array", items: { type: "array", items: { type: "string" } }, description: "Table cells row by row." },
        header: { type: "boolean", description: "Treat the first row as a header row (default true)." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: "Insert before this block number; omit to append." },
        style: { type: "string", description: "Table style ID (default TableGrid)." },
        columnWidths: { type: "array", items: { type: ["number", "string"] }, description: "Column widths in cm (numbers) or unit strings." },
        alignments: { type: "array", items: { type: "string", enum: ["left", "center", "right"] }, description: "Per-column cell alignment." },
        align: { type: "string", enum: ["left", "center", "right"], description: "Table alignment." }
      },
      required: ["path", "rows"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" });
      const model = await DocumentModel.load(abs);
      const op = {
        op: "insert_table",
        index: input.index,
        rows: input.rows,
        header: input.header,
        style: input.style,
        columnWidths: input.columnWidths,
        alignments: input.alignments,
        align: input.align
      };
      const results = await applyEditOps(model, [op], { baseDir });
      const buffer = await model.pkg.toBuffer();
      const { backupPath } = await writeDocxWithBackup(abs, buffer);
      return {
        content: JSON.stringify({ path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] }, null, 2),
        metadata: { path: rel(abs), blocks: model.blockCount() }
      };
    }
  });
  tools.push({
    name: "add_image",
    description: "Shortcut: insert an image (png/jpeg/gif/bmp/webp) as its own centered paragraph. image may be a path relative to the project directory, an absolute path, an http(s) URL, or a data:image/...;base64,... URL. width/height are in cm (numbers) or unit strings; when only one is given the aspect ratio is kept; defaults to natural size fitted to the page text width.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Target .docx path." },
        image: { type: "string", description: "Image path, URL or data URL." },
        index: { oneOf: [{ type: "integer", minimum: 1 }, { type: "string", enum: ["end"] }], description: "Insert before this block number; omit to append." },
        width: { type: ["number", "string"], description: 'Width (cm number or unit string like "8cm", "300px").' },
        height: { type: ["number", "string"], description: "Height (cm number or unit string)." },
        align: { type: "string", enum: ["left", "center", "right"] },
        alt: { type: "string", description: "Alternative text." }
      },
      required: ["path", "image"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx") throw new DocxError(`${rel(abs)} is not a .docx file (legacy .doc is read-only).`, { code: "EFORMAT" });
      const model = await DocumentModel.load(abs);
      const results = await applyEditOps(
        model,
        [{ op: "insert_image", index: input.index, image: input.image, width: input.width, height: input.height, align: input.align, alt: input.alt }],
        { baseDir }
      );
      const buffer = await model.pkg.toBuffer();
      const { backupPath } = await writeDocxWithBackup(abs, buffer);
      return {
        content: JSON.stringify({ path: rel(abs), backup: backupPath ? rel(backupPath) : null, blocks: model.blockCount(), result: results[0] }, null, 2),
        metadata: { path: rel(abs), blocks: model.blockCount() }
      };
    }
  });
  tools.push({
    name: "export_pdf",
    description: "Export a .docx (or .doc) to PDF with high fidelity. Uses Microsoft Word COM automation on Windows when Word is installed, otherwise LibreOffice (soffice --headless) on Windows/Linux/macOS. Requires one of them to be installed (plugin options: sofficePath, disableWordCom). The PDF is written next to the source as <name>.pdf unless outputPath is given.",
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Source .docx (or .doc) path." },
        outputPath: { type: "string", description: "Optional output .pdf path." },
        renderer: { type: "string", enum: ["auto", "word-com", "libreoffice"], description: "Force a specific exporter (default auto)." }
      },
      required: ["path"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx" && kind !== "doc") throw new DocxError(`${rel(abs)} is not a Word document.`, { code: "EFORMAT" });
      let outAbs = input.outputPath ? resolvePath(input.outputPath) : abs.replace(/\.[^.\\/]+$/, "") + ".pdf";
      if (path10.extname(outAbs).toLowerCase() !== ".pdf") outAbs += ".pdf";
      const res = await exportDocumentPdf({ filePath: abs, outputPath: outAbs, renderer: input.renderer || "auto", config: renderConfig });
      return {
        content: JSON.stringify({ pdf: rel(outAbs), renderer: res.renderer, bytes: res.bytes ?? null }, null, 2),
        metadata: { pdf: rel(outAbs), renderer: res.renderer }
      };
    }
  });
  tools.push({
    name: "render_page",
    description: 'Render selected pages of a Word document to PNG images so you can visually judge layout, styles, alignment, spacing and page breaks. This is a direct tool (not routed through Code Mode execute) and returns the PNGs as image attachments, so you can see them directly. The PNGs are also saved under .docx-preview/<name>/page-N.png next to the document by default; if an image is not visible in your context, call the read tool on its saved path (e.g. read {path: "demo/.docx-preview/report/page-1.png"}) to view it. Renderer chain (auto): word-com (Windows + Microsoft Word, highest fidelity) -> libreoffice (soffice, high fidelity) -> headless-html (docx -> HTML -> Paged.js -> headless Chromium from the Playwright cache; medium fidelity, approximate layout for complex elements, watermarks not drawn, TOC shown as placeholder). Pagination of the renderer is authoritative for page numbers; the document text itself is not modified.',
    input: {
      type: "object",
      properties: {
        path: { type: "string", description: "Source .docx path." },
        pages: { type: ["string", "integer"], description: 'Pages to render: "1", "2-4", "1,3,5" or "all" (default "1").' },
        dpi: { type: "integer", minimum: 72, maximum: 300, description: "Resolution in DPI (default 150)." },
        maxPages: { type: "integer", minimum: 1, maximum: 30, description: "Maximum images returned per call (default 5; extra requested pages are truncated with a note)." },
        outputDir: { type: "string", description: "Directory for saved PNGs (default: .docx-preview/<name>/ next to the document)." },
        renderer: { type: "string", enum: ["auto", "word-com", "libreoffice", "headless-html"], description: "Force a specific renderer (default auto)." }
      },
      required: ["path"],
      additionalProperties: false
    },
    execute: async (input) => {
      const { abs, kind } = await requireFile(input.path);
      if (kind !== "docx" && kind !== "doc") throw new DocxError(`${rel(abs)} is not a Word document.`, { code: "EFORMAT" });
      const res = await renderDocumentPages({
        filePath: abs,
        pages: input.pages === void 0 || input.pages === null ? "1" : String(input.pages),
        dpi: input.dpi,
        maxPages: input.maxPages,
        renderer: input.renderer || "auto",
        config: renderConfig
      });
      const name = path10.basename(abs).replace(/\.[^.]+$/, "");
      const outDir = input.outputDir ? resolvePath(input.outputDir) : path10.join(path10.dirname(abs), ".docx-preview", name);
      await fs9.mkdir(outDir, { recursive: true });
      const files = [];
      for (const image of res.images) {
        const file = path10.join(outDir, `page-${image.page}.png`);
        await atomicWrite(file, image.buffer);
        files.push({ page: image.page, file, buffer: image.buffer });
      }
      const summary = {
        path: rel(abs),
        renderer: res.renderer,
        pageCount: res.pageCount,
        pages: res.pages,
        dpi: res.dpi,
        saved: files.map((f) => rel(f.file)),
        truncated: res.truncated,
        ...res.truncated ? { truncationNote: `Requested ${res.requestedPages} pages but maxPages=${res.maxPages}; only the first ${res.pages.length} were rendered. Call again with 1-based pages to see the rest.` } : {},
        warnings: res.warnings?.length ? res.warnings : void 0,
        note: "PNG images are attached to this tool result (base64 image/png file parts). If you cannot see them in your context, call the read tool on each path in `saved` to view the page images, then edit and render again after changes."
      };
      const content = [
        { type: "text", text: JSON.stringify(summary, null, 2) },
        ...files.map((f) => ({
          type: "file",
          uri: `data:image/png;base64,${f.buffer.toString("base64")}`,
          mime: "image/png",
          name: `page-${f.page}.png`
        }))
      ];
      return {
        content,
        metadata: { renderer: res.renderer, pageCount: res.pageCount, pages: res.pages, files: files.map((f) => rel(f.file)) }
      };
    }
  });
  return withErrorHints(tools);
}
function withErrorHints(tools) {
  return tools.map((tool) => ({
    ...tool,
    execute: async (input, context) => {
      try {
        return await tool.execute(input, context);
      } catch (error) {
        if (error instanceof DocxError && error.hint && !String(error.message).includes("Hint:")) {
          const base = String(error.message).replace(/[.\s]+$/, "");
          throw new DocxError(`${base}.
Hint: ${error.hint}`, { code: error.code, cause: error });
        }
        throw error;
      }
    }
  }));
}

// src/plugin.js
function createDocxPluginSetup({ createTools = createDocxTools, logger = console } = {}) {
  return async function setup(ctx) {
    const baseDir = ctx?.location?.directory;
    if (typeof baseDir !== "string" || !baseDir) {
      throw new Error("opencode-docx-editor: ctx.location.directory is required to resolve document paths");
    }
    const tools = createTools({ baseDir, config: ctx.options || {} });
    await ctx.tool.transform((editor) => {
      editor.namespace({
        name: "docx",
        description: "Create, read, batch-edit (formatting-preserving), rewrite and visually verify Word documents (.docx; legacy .doc read-only). Typical loop: docx_create -> docx_append_markdown / docx_edit / docx_add_table / docx_add_image -> docx_read to verify structure and block indices -> docx_render_page to inspect the rendered pages as images and fix layout -> docx_export_pdf when a PDF is needed."
      });
      for (const tool of tools) {
        const codemode = tool.name !== "render_page";
        editor.add({ ...tool, options: { namespace: "docx", codemode } });
      }
    });
    logger?.log?.(`[opencode-docx-editor] loaded v${PLUGIN_VERSION} (namespace docx, ${tools.length} tools) from ${baseDir}`);
  };
}
var plugin_default = Plugin.define({
  id: PLUGIN_ID,
  setup: createDocxPluginSetup()
});
export {
  createDocxPluginSetup,
  plugin_default as default
};
