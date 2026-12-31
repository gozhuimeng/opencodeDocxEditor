import { CT } from "../constants.js"
import { DocxPackage } from "./package.js"
import { applyPageSetupToSectPr } from "./page.js"
import { firstDescendant } from "./xml.js"

const XMLNS_W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`
const XMLNS_WR = `${XMLNS_W} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const XMLNS_EXTRA =
  `${XMLNS_WR} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
  `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
  `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ` +
  `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ` +
  `xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ` +
  `xmlns:w10="urn:schemas-microsoft-com:office:word" ` +
  `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
  `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
  `xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"`
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

function contentTypesXml() {
  return (
    DECL +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="${CT.rels}"/>` +
    `<Default Extension="xml" ContentType="${CT.xml}"/>` +
    `<Default Extension="png" ContentType="image/png"/>` +
    `<Default Extension="jpeg" ContentType="image/jpeg"/>` +
    `<Default Extension="jpg" ContentType="image/jpeg"/>` +
    `<Default Extension="gif" ContentType="image/gif"/>` +
    `<Default Extension="bmp" ContentType="image/bmp"/>` +
    `<Default Extension="webp" ContentType="image/webp"/>` +
    `<Override PartName="/word/document.xml" ContentType="${CT.document}"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${CT.styles}"/>` +
    `<Override PartName="/word/settings.xml" ContentType="${CT.settings}"/>` +
    `<Override PartName="/word/numbering.xml" ContentType="${CT.numbering}"/>` +
    `<Override PartName="/word/fontTable.xml" ContentType="${CT.fontTable}"/>` +
    `<Override PartName="/docProps/core.xml" ContentType="${CT.core}"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="${CT.app}"/>` +
    `</Types>`
  )
}

function rootRelsXml() {
  return (
    DECL +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
    `</Relationships>`
  )
}

function documentRelsXml() {
  return (
    DECL +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>` +
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>` +
    `</Relationships>`
  )
}

function coreXml(date) {
  return (
    DECL +
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    `xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ` +
    `xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title></dc:title><dc:creator>opencode-docx-editor</dc:creator>` +
    `<cp:lastModifiedBy>opencode-docx-editor</cp:lastModifiedBy>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${date}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${date}</dcterms:modified>` +
    `</cp:coreProperties>`
  )
}

function appXml() {
  return (
    DECL +
    `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    `xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
    `<Application>opencode-docx-editor</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>` +
    `<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged>` +
    `<AppVersion>1.0</AppVersion></Properties>`
  )
}

function documentXml() {
  return (
    DECL +
    `<w:document ${XMLNS_EXTRA}>` +
    `<w:body>` +
    `<w:sectPr>` +
    `<w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>` +
    `<w:cols w:space="425"/>` +
    `<w:docGrid w:type="lines" w:linePitch="312"/>` +
    `</w:sectPr>` +
    `</w:body>` +
    `</w:document>`
  )
}

function settingsXml() {
  return (
    DECL +
    `<w:settings ${XMLNS_W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
    `xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15">` +
    `<w:zoom w:percent="100"/>` +
    `<w:defaultTabStop w:val="420"/>` +
    `<w:characterSpacingControl w:val="compressPunctuation"/>` +
    `<w:compat>` +
    `<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>` +
    `<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>` +
    `</w:compat>` +
    `<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>` +
    `<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" ` +
    `w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" ` +
    `w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>` +
    `<w:decimalSymbol w:val="."/>` +
    `<w:listSeparator w:val=","/>` +
    `</w:settings>`
  )
}

function fontTableXml() {
  const fonts = [
    ["Calibri", "swiss", "variable", "00"],
    ["宋体", "auto", "variable", "86", "SimSun"],
    ["黑体", "modern", "fixed", "86", "SimHei"],
    ["微软雅黑", "swiss", "variable", "86", "Microsoft YaHei"],
    ["楷体", "modern", "fixed", "86", "KaiTi"],
    ["仿宋", "modern", "fixed", "86", "FangSong"],
    ["Times New Roman", "roman", "variable", "00"],
    ["Consolas", "modern", "fixed", "00"],
    ["Arial", "swiss", "variable", "00"],
    ["Cambria Math", "roman", "variable", "00"],
  ]
    .map(([name, family, pitch, charset, alt]) => {
      const altEl = alt ? `<w:altName w:val="${alt}"/>` : ""
      return `<w:font w:name="${name}">${altEl}<w:charset w:val="${charset}"/><w:family w:val="${family}"/><w:pitch w:val="${pitch}"/></w:font>`
    })
    .join("")
  return `${DECL}<w:fonts ${XMLNS_W}>${fonts}</w:fonts>`
}

function headingStyle(level, { size, color, before, after, italic = false }) {
  const id = `Heading${level}`
  const rpr = `<w:rPr><w:b/><w:bCs/>${italic ? "<w:i/><w:iCs/>" : ""}<w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`
  return (
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="heading ${level}"/>` +
    `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
    `${rpr}</w:style>`
  )
}

function stylesXml() {
  const headings = [
    [1, { size: 32, color: "1F3864", before: 340, after: 160 }],
    [2, { size: 28, color: "2F5496", before: 260, after: 120 }],
    [3, { size: 26, color: "2F5496", before: 240, after: 100 }],
    [4, { size: 24, color: "2F5496", before: 220, after: 80 }],
    [5, { size: 22, color: "2F5496", before: 200, after: 60 }],
    [6, { size: 22, color: "595959", before: 180, after: 60, italic: true }],
  ]
    .map(([level, opts]) => headingStyle(level, opts))
    .join("")

  return (
    DECL +
    `<w:styles ${XMLNS_W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
    `xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15">` +
    `<w:docDefaults>` +
    `<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="宋体" w:hAnsi="Calibri" w:cs="Times New Roman"/>` +
    `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>` +
    `</w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>` +
    `<w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/>` +
    `<w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/>` +
    `<w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>` +
    `<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>` +
    `</w:tblPr></w:style>` +
    `<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/>` +
    `<w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    headings +
    `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:before="240" w:after="160"/><w:jc w:val="center"/></w:pPr>` +
    `<w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="11"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="200"/><w:jc w:val="center"/></w:pPr>` +
    `<w:rPr><w:color w:val="44546A"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="A5B4CB"/></w:pBdr>` +
    `<w:spacing w:before="120" w:after="120"/><w:ind w:left="420" w:right="420"/></w:pPr>` +
    `<w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="60"/></w:pPr></w:style>` +
    `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/>` +
    `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>` +
    `<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>` +
    `<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
    `<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="CommentText"><w:name w:val="annotation text"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>` +
    `<w:style w:type="character" w:styleId="CommentReference"><w:name w:val="annotation reference"/>` +
    `<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
    `<w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="35"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr>` +
    `<w:rPr><w:i/><w:iCs/><w:color w:val="44546A"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs>` +
    `<w:spacing w:after="60"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs>` +
    `<w:spacing w:after="60"/><w:ind w:left="220"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>` +
    `<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs>` +
    `<w:spacing w:after="60"/><w:ind w:left="440"/></w:pPr></w:style>` +
    `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/>` +
    `<w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:tblPr><w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `</w:tblBorders></w:tblPr></w:style>` +
    `</w:styles>`
  )
}

function bulletLevel(level) {
  const bullets = ["•", "○", "▪"]
  const char = bullets[level % bullets.length]
  const left = 720 * (level + 1)
  return (
    `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${char}"/>` +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`
  )
}

function decimalLevel(level) {
  const left = 720 * (level + 1)
  const text = `%${level + 1}.`
  return (
    `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/>` +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
    `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:hint="default"/></w:rPr></w:lvl>`
  )
}

function numberingXml() {
  const bullets = Array.from({ length: 9 }, (_, i) => bulletLevel(i)).join("")
  const decimals = Array.from({ length: 9 }, (_, i) => decimalLevel(i)).join("")
  return (
    DECL +
    `<w:numbering ${XMLNS_W}>` +
    `<w:abstractNum w:abstractNumId="0"><w:nsid w:val="1A2B3C4D"/><w:multiLevelType w:val="hybridMultilevel"/>` +
    `<w:tmpl w:val="6F1A2B3C"/>${bullets}</w:abstractNum>` +
    `<w:abstractNum w:abstractNumId="1"><w:nsid w:val="2B3C4D5E"/><w:multiLevelType w:val="hybridMultilevel"/>` +
    `<w:tmpl w:val="7A2B3C4D"/>${decimals}</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>` +
    `</w:numbering>`
  )
}

/** Build a fresh blank .docx package, optionally configured with page setup. */
export async function createBlankPackage({ page, title, author } = {}) {
  const now = new Date().toISOString().replace(/\.\d{3}Z$/, "Z")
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
    "word/fontTable.xml": fontTableXml(),
  })

  if (page && typeof page === "object") {
    const doc = pkg.xml("word/document.xml")
    const sectPr = firstDescendant(doc.documentElement, "w:sectPr")
    if (sectPr) applyPageSetupToSectPr(doc, sectPr, page)
  }
  if (typeof title === "string" || typeof author === "string") {
    const core = pkg.xml("docProps/core.xml")
    const setText = (qname, value) => {
      if (typeof value !== "string") return
      const node = core.getElementsByTagName(qname)[0]
      if (node) node.textContent = value
    }
    setText("dc:title", title)
    setText("dc:creator", author)
    setText("cp:lastModifiedBy", author)
  }
  return pkg
}

/** Serialize a fresh blank package to a Buffer. */
export async function createBlankDocxBuffer(options = {}) {
  const pkg = await createBlankPackage(options)
  return pkg.toBuffer()
}

export const _internal = { stylesXml, numberingXml, settingsXml, documentXml, contentTypesXml }
