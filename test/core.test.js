import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import mammoth from "mammoth"
import { createBlankPackage } from "../src/core/template.js"
import { DocumentModel } from "../src/core/document.js"
import { applyEditOps } from "../src/core/ops.js"
import { describeDocx } from "../src/core/read.js"
import { parseMarkdown } from "../src/core/markdown.js"
import { renderBlocks } from "../src/core/ooxml/convert.js"
import { getContentWidthTwips, readPageSetup } from "../src/core/page.js"
import { readNumberingMap } from "../src/core/ooxml/numbering.js"
import { latexToOmmlXml, ommlToText } from "../src/core/ooxml/formula.js"
import { firstChild, parseXml } from "../src/core/xml.js"
import { makePageBreakRun, makeParagraph, makeRun } from "../src/core/ooxml/builder.js"
import { writeDocxWithBackup } from "../src/core/backup.js"
import { makePngBuffer, makeTempDir, exists } from "./support/helpers.js"

async function newModel(dir, name = "doc.docx") {
  const pkg = await createBlankPackage()
  return DocumentModel.fromPackage(pkg, path.join(dir, name))
}

async function appendMarkdown(model, markdown, baseDir) {
  const ctx = {
    pkg: model.pkg,
    doc: model.doc,
    partPath: "word/document.xml",
    baseDir,
    maxWidthTwips: getContentWidthTwips(model.bodySectPr()),
  }
  const elements = await renderBlocks(parseMarkdown(markdown), ctx)
  model.insertElements(elements, null)
  return elements.length
}

test("blank template creates a valid single-section A4 document and can be re-opened", async () => {
  const dir = await makeTempDir()
  const pkg = await createBlankPackage()
  const file = path.join(dir, "blank.docx")
  await fs.writeFile(file, await pkg.toBuffer())
  const model = await DocumentModel.load(file)
  assert.equal(model.blockCount(), 0)
  const sections = model.sections()
  assert.equal(sections.length, 1)
  const info = readPageSetup(sections[0].sectPr)
  assert.equal(info.size.name, "A4")
  assert.equal(info.size.orientation, "portrait")
  assert.equal(info.margins.top, 2.54)
})

test("markdown rendering covers headings, lists, tables, quotes, code, links, images and formulas", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  const png = await makePngBuffer()
  await fs.writeFile(path.join(dir, "pic.png"), png)
  const md = [
    "# 项目报告",
    "",
    "正文 **加粗** *斜体* `code` [链接](https://example.com) ![图](pic.png){width=4cm}。",
    "",
    "## 列表",
    "",
    "- 第一项",
    "- 第二项",
    "  - 嵌套项",
    "",
    "1. 有序一",
    "2. 有序二",
    "",
    "| 名称 | 数量 |",
    "| --- | ---: |",
    "| 苹果 | 2 |",
    "",
    "> 引用段落",
    "",
    "```js",
    "const x = 1",
    "```",
    "",
    "$$\\frac{a}{b} + \\sqrt{x^2}$$",
  ].join("\n")
  const count = await appendMarkdown(model, md, dir)
  assert.ok(count >= 12)
  const buf = await model.pkg.toBuffer()
  const file = path.join(dir, "rich.docx")
  await fs.writeFile(file, buf)
  const reloaded = await DocumentModel.load(file)
  const text = await describeDocx(reloaded, { detail: "text" })
  assert.match(text, /\[1\] H1: 项目报告/)
  assert.match(text, /\[2\] P: 正文 加粗 斜体 code 链接 \[image:图\]。/)
  assert.match(text, /\[3\] H2: 列表/)
  assert.match(text, /\[4\] List \[list level=1 bullet\]: 第一项/)
  assert.match(text, /\[6\] List \[list level=2 bullet\]: 嵌套项/)
  assert.match(text, /TABLE 2x2/)
  assert.match(text, /\| 苹果 \| 2 \|/)
  assert.match(text, /Quote: 引用段落/)
  assert.match(text, /const x = 1/)
  assert.match(text, /images: 1/)

  // Images registered as media + relationship + content type
  assert.ok(reloaded.pkg.has("word/media/image1.png"))
  const rels = await reloaded.pkg.getRels("word/document.xml")
  assert.ok(rels.some((r) => r.type.endsWith("/image") && r.target === "media/image1.png"))
  assert.ok(rels.some((r) => r.type.endsWith("/hyperlink") && r.target === "https://example.com"))

  // Numbering definitions exist for the bullet + decimal lists
  const numbering = readNumberingMap(reloaded.pkg)
  assert.ok(numbering.size >= 3)

  // Independent parser (mammoth) can read the package without structural errors
  const mammothResult = await mammoth.extractRawText({ buffer: buf })
  assert.match(mammothResult.value, /项目报告/)
  assert.match(mammothResult.value, /苹果/)
  const structural = mammothResult.messages.filter((m) => !/oMath/i.test(m.message))
  assert.deepEqual(structural, [])
})

test("edit ops: replace/format text, styles, paragraph updates and deletion", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "# 标题\n\n这是**加粗**和斜体文本。\n\n待删除段落\n\n最后一段", dir)
  const results = await applyEditOps(model, [
    { op: "replace_text", find: "斜体", replace: "斜体X" },
    { op: "replace_text", regex: "^这是(.*)$", replace: "开头：$1", index: 2, matchCase: false },
    { op: "format_text", index: 2, find: "开头", formatting: { bold: true, color: "FF0000" } },
    { op: "insert_heading", index: 3, level: 2, text: "插入的小标题" },
    { op: "delete_block", index: 4 },
    { op: "update_paragraph", index: 4, markdown: "更新后的段落 **重点**", align: "center" },
    { op: "set_paragraph_style", index: 4, style: "Quote", shading: "F2F2F2" },
    { op: "insert_paragraph", index: "end", text: "补充一句", bold: true, italic: true },
  ])
  assert.equal(results[0].replaced, 1)
  assert.equal(results[1].replaced, 1)
  assert.ok(results[2].paragraphsTouched >= 1)
  const file = path.join(dir, "edited.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  const text = await describeDocx(reloaded, { detail: "text", include: [] })
  assert.match(text, /开头：加粗和斜体X文本。/)
  assert.doesNotMatch(text, /待删除段落/)
  assert.match(text, /更新后的段落 重点/)
  assert.match(text, /补充一句/)
  assert.match(text, /\[3\] H2: 插入的小标题/)
  assert.match(text, /Quote: 更新后的段落 重点/)
})

test("replace_text with trackChanges produces w:ins / w:del and keeps formatting runs", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "第一段 旧词 结尾。", dir)
  const res = await applyEditOps(model, [{ op: "replace_text", find: "旧词", replace: "新词", trackChanges: true, author: "tester" }])
  assert.equal(res[0].tracked, 1)
  const doc = model.doc
  const ins = Array.from(doc.getElementsByTagName("w:ins"))
  const del = Array.from(doc.getElementsByTagName("w:del"))
  assert.equal(ins.length, 1)
  assert.equal(del.length, 1)
  assert.equal(ins[0].getAttribute("w:author"), "tester")
  assert.equal(del[0].getElementsByTagName("w:delText")[0].textContent, "旧词")
  const text = await describeDocx(model, { include: [] })
  assert.match(text, /第一段 新词 结尾。/)
})

test("table operations: insert, update cell, add/delete rows, merge cells", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await model.pkg.toBuffer()
  await applyEditOps(model, [
    { op: "insert_table", rows: [["A", "B", "C"], ["1", "2", "3"], ["4", "5", "6"]], header: true },
    { op: "update_table_cell", index: 1, row: 2, col: 2, markdown: "**two**" },
    { op: "add_table_row", index: 1, values: ["7", "8", "9"] },
    { op: "delete_table_row", index: 1, row: 3 },
    { op: "merge_table_cells", index: 1, row: 1, col: 1, rowSpan: 2, colSpan: 2 },
  ])
  const tbl = model.blockAt(1)
  assert.equal(tbl.tagName, "w:tbl")
  const trs = Array.from(tbl.getElementsByTagName("w:tr"))
  assert.equal(trs.length, 3)
  const firstRowCells = trs[0].childNodes
  let tcCount = 0
  for (let i = 0; i < firstRowCells.length; i += 1) if (firstRowCells[i].tagName === "w:tc") tcCount += 1
  assert.equal(tcCount, 2)
  const gridSpan = tbl.getElementsByTagName("w:gridSpan")[0]
  assert.equal(gridSpan.getAttribute("w:val"), "2")
  assert.ok(tbl.getElementsByTagName("w:vMerge").length >= 1)
  const text = await describeDocx(model, { include: [] })
  assert.match(text, /two/)
  assert.match(text, /TABLE 3x3/)
  // Merged cells keep the grid aligned: colspan/vMerge continuations are blank placeholders.
  assert.match(text, /\| A<br>B<br>1<br>two \|  \| C \|/)
  assert.match(text, /\| --- \| --- \| --- \|/)
  assert.match(text, /\|  \|  \| 3 \|/)
  assert.match(text, /\| 7 \| 8 \| 9 \|/)
})

test("headers, footers, page numbers, sections and page setup", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "# 第一节\n\n正文一\n\n第二节内容\n\n更多内容", dir)
  await applyEditOps(model, [
    { op: "set_header", content: "页眉：{{page}} / {{pages}}", type: "default" },
    { op: "set_footer", content: "机密文件", type: "default" },
    { op: "insert_section", index: 4, type: "nextPage", page: { orientation: "landscape", margins: { left: 1, right: 1 } } },
    { op: "set_page_setup", section: 1, margins: { top: 2, bottom: 2 } },
    { op: "set_header", content: "第二节页眉", section: 2, type: "default" },
    { op: "set_footer", content: "", section: 2 },
    { op: "set_watermark", text: "内部资料" },
  ], { baseDir: dir })
  const file = path.join(dir, "layout.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  const sections = reloaded.sections()
  assert.equal(sections.length, 2)
  const s1 = readPageSetup(sections[0].sectPr)
  const s2 = readPageSetup(sections[1].sectPr)
  assert.equal(s1.size.orientation, "portrait")
  assert.equal(s1.margins.top, 2)
  assert.equal(s2.size.orientation, "landscape")
  assert.equal(s2.margins.left, 1)
  assert.equal(s2.margins.top, 2.54) // section 2 keeps the original top/bottom margins
  const text = await describeDocx(reloaded, { include: ["headers", "footers", "sections"] })
  assert.match(text, /页眉：\{\{PAGE\}\} \/ \{\{NUMPAGES\}\}/)
  assert.match(text, /第二节页眉/)
  assert.match(text, /机密文件/)
  assert.match(text, /word\/footer2\.xml\): \(empty\)/)
  // watermark lives in header part as VML textpath
  assert.ok(Array.from(reloaded.pkg.xml("word/header1.xml").getElementsByTagName("v:textpath")).some((n) => n.getAttribute("string") === "内部资料"))
  // section 1 uses header1, section 2 uses a different header part (header2)
  assert.ok(reloaded.pkg.has("word/header2.xml"))
  // header/footer parts have content types and rels
  const ct = reloaded.pkg.contentTypesDoc()
  const overrides = Array.from(ct.getElementsByTagName("Override")).map((n) => n.getAttribute("PartName"))
  assert.ok(overrides.includes("/word/header1.xml"))
  assert.ok(overrides.includes("/word/header2.xml"))
})

test("comments, footnotes, bookmarks and TOC", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "# 标题\n\n第一段有目标文字。\n\n第二段。", dir)
  await applyEditOps(model, [
    { op: "add_bookmark", index: 2, name: "target", find: "目标" },
    { op: "add_comment", index: 2, find: "目标", comment: "请复核这里", author: "reviewer" },
    { op: "add_footnote", index: 2, find: "文字", footnote: "脚注 **内容**" },
    { op: "insert_toc", index: 2 },
  ], { baseDir: dir })
  const file = path.join(dir, "review.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  const text = await describeDocx(reloaded, { include: ["comments", "footnotes"] })
  assert.match(text, /Comments \(1\):/)
  assert.match(text, /#0 \[reviewer.*\]: 请复核这里/)
  assert.match(text, /Footnotes \(1\):/)
  assert.match(text, /\[\^1\]: 脚注 内容/)
  assert.match(text, /TOC \\o "1-3"/)
  const doc = reloaded.doc
  assert.equal(doc.getElementsByTagName("w:bookmarkStart")[0].getAttribute("w:name"), "target")
  // comments part is registered
  const rels = await reloaded.pkg.getRels("word/document.xml")
  assert.ok(rels.some((r) => r.type.endsWith("/comments")))
  assert.ok(rels.some((r) => r.type.endsWith("/footnotes")))
  // updateFields set so Word refreshes the TOC on open
  const settings = reloaded.pkg.xml("word/settings.xml")
  assert.ok(settings.getElementsByTagName("w:updateFields").length === 1)
  // XML parts are well-formed
  for (const part of ["word/comments.xml", "word/footnotes.xml", "word/document.xml"]) {
    const xmlText = await reloaded.pkg.readText(part)
    assert.doesNotThrow(() => parseXml(xmlText, part))
  }
})

test("rewrite copies page setup and rebuilds content from markdown", async () => {
  const dir = await makeTempDir()
  const pkg = await createBlankPackage({ page: { orientation: "landscape", margins: { left: 1.5, right: 1.5 } } })
  const model = await DocumentModel.fromPackage(pkg, path.join(dir, "src.docx"))
  await appendMarkdown(model, "旧内容", dir)
  const src = path.join(dir, "src.docx")
  await fs.writeFile(src, await pkg.toBuffer())
  // emulate docx_rewrite via tools in tools.test.js; here check DocumentModel + page setup copy logic basic
  const reloaded = await DocumentModel.load(src)
  const info = readPageSetup(reloaded.bodySectPr())
  assert.equal(info.size.orientation, "landscape")
  assert.equal(info.margins.left, 1.5)
})

test("LaTeX to OMML produces readable structure for common constructs", () => {
  const xml = latexToOmmlXml("\\frac{a}{b} + \\sqrt{x^2} + \\sum_{i=1}^{n} i", false)
  assert.match(xml, /<m:oMath>/)
  assert.match(xml, /<m:f>/)
  assert.match(xml, /<m:rad>/)
  assert.match(xml, /<m:nary>/)
  assert.match(xml, /<m:sSup>/)
  const doc = parseXml(`<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${xml}</root>`)
  const text = ommlToText(doc.documentElement)
  assert.match(text, /\(a\)\/\(b\)/)
  assert.match(text, /√\(x\^2\)/)
  const display = latexToOmmlXml("E = mc^2", true)
  assert.match(display, /<m:oMathPara>/)
  const matrix = latexToOmmlXml("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", false)
  assert.match(matrix, /<m:m>/)
})

test("writeDocxWithBackup keeps a .bak copy of the previous version", async () => {
  const dir = await makeTempDir()
  const file = path.join(dir, "f.docx")
  await fs.writeFile(file, Buffer.from("v1"))
  const res = await writeDocxWithBackup(file, Buffer.from("v2"))
  assert.equal(res.backupPath, `${file}.bak`)
  assert.equal(await fs.readFile(file, "utf8"), "v2")
  assert.equal(await fs.readFile(`${file}.bak`, "utf8"), "v1")
  const again = await writeDocxWithBackup(file, Buffer.from("v3"))
  assert.equal(again.backupPath, `${file}.bak`)
  assert.equal(await fs.readFile(`${file}.bak`, "utf8"), "v2")
  assert.ok(await exists(`${file}.bak`))
  assert.equal(await fs.readFile(file, "utf8"), "v3")
})

test("new numbering definitions are appended cleanly to existing numbering parts", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "- a\n- b\n\n1. x\n2. y\n\n- c", dir)
  const numbering = readNumberingMap(model.pkg)
  const bulletNums = [...numbering.values()].filter((v) => v.levels[0]?.numFmt === "bullet")
  const decimalNums = [...numbering.values()].filter((v) => v.levels[0]?.numFmt === "decimal")
  assert.ok(bulletNums.length >= 1)
  assert.ok(decimalNums.length >= 1)
  const file = path.join(dir, "lists.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  const docText = await describeDocx(reloaded, { include: [] })
  assert.match(docText, /List \[list level=1 bullet\]: a/)
  assert.match(docText, /List \[list level=1 bullet\]: c/)
})

test("insert_image accepts base64 data URLs (including whitespace and MIME parameters)", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  const png = await makePngBuffer(160, 80)
  const base64 = png.toString("base64").replace(/(.{40})/g, "$1\n  ")
  const dataUrl = `data:image/png;charset=utf-8;base64,${base64}`
  await applyEditOps(model, [{ op: "insert_image", image: dataUrl, width: 4, alt: "inline logo" }])
  const file = path.join(dir, "dataurl.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  assert.ok(reloaded.pkg.has("word/media/image1.png"))
  const media = await reloaded.pkg.readBuffer("word/media/image1.png")
  assert.deepEqual(media, png)
  const text = await describeDocx(reloaded, { include: [] })
  assert.match(text, /\[image:inline logo\]/)
  // width 4cm, aspect ratio 160:80 -> 2cm
  const extent = reloaded.doc.getElementsByTagName("wp:extent")[0]
  assert.equal(Number(extent.getAttribute("cx")), 4 * 360000)
  assert.equal(Number(extent.getAttribute("cy")), 2 * 360000)
  // Unsupported / malformed data URLs produce a clear error
  await assert.rejects(() => applyEditOps(model, [{ op: "insert_image", image: "data:text/plain;base64,aGVsbG8=" }]), /Unsupported data URL image/)
  // Invalid base64 characters must be rejected instead of writing a corrupted image
  const before = model.blockCount()
  await assert.rejects(
    () => applyEditOps(model, [{ op: "insert_image", image: "data:image/png;base64,!!!notbase64!!!" }]),
    /not valid base64/,
  )
  // Valid base64 that is not an image (magic bytes / length check) is rejected too
  await assert.rejects(
    () => applyEditOps(model, [{ op: "insert_image", image: "data:image/png;base64,aGVsbG8gd29ybGQhIQ==" }]),
    /does not contain a valid png, jpeg, gif, bmp or webp image/,
  )
  assert.equal(model.blockCount(), before)
  assert.equal(reloaded.pkg.parts().filter((p) => p.startsWith("word/media/")).length, 1)
})

test("update_style creates and updates style definitions, syncs linked character styles and shows details in docx_read", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  // Simulate a template without Heading1 and with a localised Heading2 (styleId "2", name "heading 2").
  const stylesDoc = model.pkg.xml("word/styles.xml")
  for (const el of Array.from(stylesDoc.documentElement.getElementsByTagName("w:style"))) {
    if (el.getAttribute("w:styleId") === "Heading1") el.parentNode.removeChild(el)
    if (el.getAttribute("w:styleId") === "Heading2") {
      el.setAttribute("w:styleId", "2")
      el.getElementsByTagName("w:name")[0].setAttribute("w:val", "heading 2")
    }
  }
  const results = await applyEditOps(model, [
    {
      op: "update_style",
      styleId: "Heading1",
      name: "heading 1",
      type: "paragraph",
      basedOn: "Normal",
      next: "Normal",
      link: "Heading1Char",
      outlineLevel: 0,
      paragraph: {
        spacing: { before: 0, after: 6, line: 1.25 },
        indent: { firstLine: 0 },
        alignment: "left",
      },
      run: { bold: true, fontSize: 16, font: "宋体", color: "1F3864" },
      qFormat: true,
    },
    {
      op: "update_style",
      styleId: "Heading2",
      name: "heading 2",
      run: { fontSize: 14, bold: true },
    },
    {
      op: "update_style",
      styleId: "Heading3",
      paragraph: { outlineLevel: 2, indent: { firstLine: 0 } },
      removeParagraphProps: ["keepNext", "keepLines"],
    },
  ])
  assert.equal(results[0].created, true)
  assert.equal(results[0].styleId, "Heading1")
  assert.equal(results[0].linkedStyle?.styleId, "Heading1Char")
  assert.equal(results[1].created, false)
  assert.equal(results[1].styleId, "2")

  const stylesAfter = Array.from(stylesDoc.documentElement.getElementsByTagName("w:style"))
  const byId = (id) => stylesAfter.find((el) => el.getAttribute("w:styleId") === id)
  assert.equal(stylesAfter.filter((el) => el.getAttribute("w:styleId") === "Heading1").length, 1)
  assert.equal(stylesAfter.filter((el) => el.getAttribute("w:styleId") === "Heading2").length, 0)
  assert.equal(stylesAfter.filter((el) => el.getElementsByTagName("w:name")[0]?.getAttribute("w:val") === "heading 2").length, 1)

  // Created Heading1 has its style definition and linked character style.
  const h1 = byId("Heading1")
  assert.equal(h1.getAttribute("w:type"), "paragraph")
  assert.equal(h1.getElementsByTagName("w:sz")[0].getAttribute("w:val"), "32")
  assert.equal(h1.getElementsByTagName("w:outlineLvl")[0].getAttribute("w:val"), "0")
  assert.equal(h1.getElementsByTagName("w:link")[0].getAttribute("w:val"), "Heading1Char")
  const h1Char = byId("Heading1Char")
  assert.ok(h1Char)
  assert.equal(h1Char.getAttribute("w:type"), "character")
  assert.equal(h1Char.getElementsByTagName("w:sz")[0].getAttribute("w:val"), "32")
  assert.equal(h1Char.getElementsByTagName("w:b").length, 1)
  assert.equal(h1Char.getElementsByTagName("w:link")[0].getAttribute("w:val"), "Heading1")

  // Updated localised Heading2 keeps styleId "2" and has the new run size/bold.
  const h2 = byId("2")
  assert.equal(h2.getElementsByTagName("w:sz")[0].getAttribute("w:val"), "28")
  assert.equal(h2.getElementsByTagName("w:b").length, 1)

  // Heading3 removals: keepNext/keepLines removed while existing colour/size etc. stay.
  const h3 = byId("Heading3")
  assert.equal(h3.getElementsByTagName("w:keepNext").length, 0)
  assert.equal(h3.getElementsByTagName("w:keepLines").length, 0)
  assert.equal(h3.getElementsByTagName("w:outlineLvl")[0].getAttribute("w:val"), "2")
  assert.ok(h3.getElementsByTagName("w:sz").length >= 1)

  // Apply the new Heading1 to a paragraph -> docx_read recognizes H1 and prints style details.
  await appendMarkdown(model, "章节标题", dir)
  await applyEditOps(model, [{ op: "set_paragraph_style", index: 1, style: "Heading1" }])
  const file = path.join(dir, "styles.docx")
  await fs.writeFile(file, await model.pkg.toBuffer())
  const reloaded = await DocumentModel.load(file)
  const reloadedStylesXml = await reloaded.pkg.readText("word/styles.xml")
  const text = await describeDocx(reloaded, { include: ["styles"] })
  assert.match(text, /\[1\] H1: 章节标题/)
  assert.match(text, /Paragraph styles \(\d+\):/)
  assert.match(
    text,
    /- heading 1 \(Heading1\): 16pt, bold, color=1F3864, font=宋体, outline=0, align=left, spacing before=0pt after=6pt line=1\.25, indent firstLine=0cm, basedOn=Normal, next=Normal, link=Heading1Char/,
  )
  assert.match(text, /Character styles \(\d+\):/)
  assert.match(text, /- heading 1 Char \(Heading1Char\): 16pt, bold, color=1F3864, font=宋体/)
  assert.doesNotThrow(() => parseXml(reloadedStylesXml))

  // Later run updates are mirrored to the existing linked character style and removeRunProps works.
  const updateRes = await applyEditOps(model, [
    { op: "update_style", styleId: "Heading1", run: { fontSize: 15, color: null }, removeRunProps: ["font"] },
  ])
  assert.equal(updateRes[0].linkedStyle?.styleId, "Heading1Char")
  const stylesDoc2 = model.pkg.xml("word/styles.xml")
  const findBy = (id) => Array.from(stylesDoc2.documentElement.getElementsByTagName("w:style")).find((el) => el.getAttribute("w:styleId") === id)
  for (const id of ["Heading1", "Heading1Char"]) {
    const el = findBy(id)
    assert.equal(el.getElementsByTagName("w:sz")[0].getAttribute("w:val"), "30", `${id} size updated`)
    assert.equal(el.getElementsByTagName("w:color").length, 0, `${id} color removed`)
    assert.equal(el.getElementsByTagName("w:rFonts").length, 0, `${id} font removed`)
    assert.equal(el.getElementsByTagName("w:b").length, 1, `${id} bold kept`)
  }
})



test("set_paragraph_style/update_paragraph clear direct formatting and support null property removal", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "**粗体** [链接](https://example.com) `code` 普通", dir)
  const res = await applyEditOps(model, [
    {
      op: "update_paragraph",
      index: 1,
      indent: { firstLine: 0.74, left: 1 },
      spacing: { before: 12, after: 6 },
      align: "center",
      keepNext: true,
      borderBottom: { sz: 6, color: "FF0000" },
      shading: "F2F2F2",
    },
    {
      op: "set_paragraph_style",
      index: 1,
      style: "Heading1",
      clearDirectFormatting: true,
      keepParagraphProps: ["keepNext"],
      keepRunProps: ["rStyle"],
    },
  ])
  assert.equal(res[1].cleared.runs > 0, true)
  const p = model.blockAt(1)
  const pPr = firstChild(p, "w:pPr")
  assert.equal(firstChild(pPr, "w:pStyle").getAttribute("w:val"), "Heading1")
  assert.ok(firstChild(pPr, "w:keepNext"))
  for (const tag of ["w:ind", "w:spacing", "w:jc", "w:pBdr", "w:shd"]) assert.equal(firstChild(pPr, tag), null, `${tag} removed`)
  for (const run of Array.from(p.getElementsByTagName("w:r"))) {
    const rPr = firstChild(run, "w:rPr")
    if (!rPr) continue
    const rStyle = firstChild(rPr, "w:rStyle")
    if (rStyle && rStyle.getAttribute("w:val") === "Hyperlink") continue
    assert.equal(firstChild(rPr, "w:b"), null)
    assert.equal(firstChild(rPr, "w:shd"), null)
  }
  assert.equal(p.getElementsByTagName("w:hyperlink").length, 1)
  assert.match(await describeDocx(model, { include: [] }), /粗体 .*链接.*普通/)

  // Fine-grained clearing only touches listed properties.
  await applyEditOps(model, [
    {
      op: "insert_paragraph",
      markdown: "**粗体** 普通",
      indent: { firstLine: 0.74 },
      align: "right",
    },
    { op: "update_paragraph", index: 2, keepNext: true },
    { op: "set_paragraph_style", index: 2, style: "Heading2", clearDirectFormatting: ["indent", "bold"] },
  ])
  const p2 = model.blockAt(2)
  const pPr2 = firstChild(p2, "w:pPr")
  assert.equal(firstChild(pPr2, "w:pStyle").getAttribute("w:val"), "Heading2")
  assert.equal(firstChild(pPr2, "w:ind"), null)
  assert.equal(firstChild(pPr2, "w:jc").getAttribute("w:val"), "right")
  assert.ok(firstChild(pPr2, "w:keepNext"))
  assert.equal(p2.getElementsByTagName("w:b").length, 0)

  // Explicit null removes whole elements or individual attributes.
  await applyEditOps(model, [
    {
      op: "insert_paragraph",
      markdown: "待清理",
      indent: { firstLine: 0.74, left: 1 },
      spacing: { before: 10, after: 4 },
      align: "center",
      outlineLevel: 1,
    },
    { op: "update_paragraph", index: 3, keepNext: true, indent: { firstLine: null }, spacing: null, align: null, outlineLevel: null },
  ])
  const p3 = model.blockAt(3)
  const pPr3 = firstChild(p3, "w:pPr")
  assert.equal(firstChild(pPr3, "w:ind").getAttribute("w:left"), "567")
  assert.equal(firstChild(pPr3, "w:ind").getAttribute("w:firstLine"), null)
  assert.equal(firstChild(pPr3, "w:spacing"), null)
  assert.equal(firstChild(pPr3, "w:jc"), null)
  assert.equal(firstChild(pPr3, "w:outlineLvl"), null)
  assert.ok(firstChild(pPr3, "w:keepNext"))

  // clearDirectFormatting also works on update_paragraph before applying new properties.
  await applyEditOps(model, [
    { op: "insert_paragraph", markdown: "**旧格式**", indent: { firstLine: 0.5 }, align: "right" },
    { op: "update_paragraph", index: 4, text: "新格式", clearDirectFormatting: true, align: "center", bold: true },
  ])
  const p4 = model.blockAt(4)
  const pPr4 = firstChild(p4, "w:pPr")
  assert.equal(firstChild(pPr4, "w:ind"), null)
  assert.equal(firstChild(pPr4, "w:jc").getAttribute("w:val"), "center")
  const rPr4 = firstChild(firstChild(p4, "w:r"), "w:rPr")
  assert.ok(rPr4 && firstChild(rPr4, "w:b"))
})

test("remove_page_breaks deletes run-level page breaks and cleans up empty runs", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  const p = makeParagraph(model.doc, {}, [
    makePageBreakRun(model.doc),
    makeRun(model.doc, "开头文字", { bold: true }),
    makePageBreakRun(model.doc),
    makeRun(model.doc, "结尾文字", { italic: true }),
  ])
  model.insertElements([p], null)
  const res = await applyEditOps(model, [{ op: "remove_page_breaks", index: 1, scope: "start" }])
  assert.equal(res[0].removed, 1)
  assert.equal(res[0].removedRuns, 1)
  assert.equal(p.getElementsByTagName("w:br").length, 1)
  assert.equal(p.getElementsByTagName("w:r").length, 3)

  const resAll = await applyEditOps(model, [{ op: "remove_page_breaks", index: 1, scope: "all" }])
  assert.equal(resAll[0].removed, 1)
  assert.equal(resAll[0].removedRuns, 1)
  assert.equal(p.getElementsByTagName("w:br").length, 0)
  const runs = Array.from(p.getElementsByTagName("w:r"))
  assert.equal(runs.length, 2)
  assert.ok(firstChild(firstChild(runs[0], "w:rPr"), "w:b"))
  assert.ok(firstChild(firstChild(runs[1], "w:rPr"), "w:i"))
  assert.match(await describeDocx(model, { include: [] }), /\[1\] P: 开头文字结尾文字/)

  // A page-break-only paragraph loses its empty run but keeps the paragraph block.
  await applyEditOps(model, [{ op: "insert_page_break" }])
  const res2 = await applyEditOps(model, [{ op: "remove_page_breaks", index: 2, scope: "all" }])
  assert.equal(res2[0].removed, 1)
  assert.equal(res2[0].removedRuns, 1)
  assert.equal(model.blockCount(), 2)
  assert.equal(model.blockAt(2).getElementsByTagName("w:r").length, 0)
  // Invalid scope and non-paragraph block are rejected.
  await assert.rejects(() => applyEditOps(model, [{ op: "remove_page_breaks", index: 2, scope: "bogus" }]), /Invalid scope/)
  await assert.rejects(() => applyEditOps(model, [{ op: "remove_page_breaks", index: 99 }]), /out of range/)
})

test("set_page_numbering, insert_section options and docx_read section summaries", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "# 封面\n\n目录\n\n# 第一章\n\n正文内容", dir)
  await applyEditOps(model, [
    { op: "insert_section", index: 2, type: "nextPage" },
    { op: "insert_section", index: 4, type: "nextPage" },
    { op: "set_page_numbering", section: 3, start: 1, format: "decimal" },
    { op: "set_footer", section: 3, content: "第 {{page}} 页" },
  ])
  const sections = model.sections()
  assert.equal(sections.length, 3)
  assert.equal(readPageSetup(sections[0].sectPr).pageNumbering.explicit, false)
  assert.equal(readPageSetup(sections[1].sectPr).pageNumbering.explicit, false)
  const pn3 = readPageSetup(sections[2].sectPr).pageNumbering
  assert.equal(pn3.explicit, true)
  assert.equal(pn3.start, 1)
  assert.equal(pn3.format, "decimal")
  const footerCount = (sectPr) => Array.from(sectPr.getElementsByTagName("w:footerReference")).length
  assert.equal(footerCount(sections[0].sectPr), 0)
  assert.equal(footerCount(sections[1].sectPr), 0)
  assert.equal(footerCount(sections[2].sectPr), 1)

  const text = await describeDocx(model, { include: ["sections", "footers"] })
  assert.match(text, /Section 1:.*page numbering default/)
  assert.match(text, /Section 3:.*page numbering start=1 fmt=decimal/)
  assert.match(text, /第 \{\{PAGE\}\} 页/)
  assert.match(text, /\[2\] P: \[section break: nextPage\]/)
  assert.match(text, /\[4\] P: \[section break: nextPage\]/)

  // insert_section does NOT inherit a previous section's pgNumType by default.
  const model2 = await newModel(await makeTempDir())
  await appendMarkdown(model2, "# A\n\n正文\n\n# B\n\n正文二", dir)
  await applyEditOps(model2, [
    { op: "set_page_numbering", section: "all", start: 1, format: "lowerRoman" },
    { op: "insert_section", index: 4, type: "nextPage" },
  ])
  const secs2 = model2.sections()
  assert.equal(secs2.length, 2)
  const p1 = readPageSetup(secs2[0].sectPr).pageNumbering
  assert.equal(p1.start, 1)
  assert.equal(p1.format, "lowerRoman")
  assert.equal(readPageSetup(secs2[1].sectPr).pageNumbering.explicit, false)

  // insert_section can apply explicit page numbering to the new section.
  const model3 = await newModel(await makeTempDir())
  await appendMarkdown(model3, "# A\n\n正文\n\n# B", dir)
  await applyEditOps(model3, [
    { op: "insert_section", index: 3, type: "continuous", pageNumberStart: 1, pageNumberFormat: "upperRoman" },
  ])
  const secs3 = model3.sections()
  assert.equal(secs3.length, 2)
  const pnNew = readPageSetup(secs3[1].sectPr).pageNumbering
  assert.equal(pnNew.explicit, true)
  assert.equal(pnNew.start, 1)
  assert.equal(pnNew.format, "upperRoman")
  assert.match(await describeDocx(model3, { include: ["sections"] }), /\[section break: continuous\]/)

  // start:null / format:null / clear semantics and validation errors.
  await applyEditOps(model3, [{ op: "set_page_numbering", section: "last", start: null }])
  let pn = readPageSetup(model3.sections()[1].sectPr).pageNumbering
  assert.equal(pn.explicit, true)
  assert.equal(pn.start, null)
  assert.equal(pn.format, "upperRoman")
  await applyEditOps(model3, [{ op: "set_page_numbering", section: "last", format: null }])
  pn = readPageSetup(model3.sections()[1].sectPr).pageNumbering
  assert.equal(pn.explicit, false)
  await applyEditOps(model3, [
    { op: "set_page_numbering", section: "last", start: 5, format: "decimal" },
    { op: "set_page_numbering", section: "last", clear: true },
  ])
  assert.equal(readPageSetup(model3.sections()[1].sectPr).pageNumbering.explicit, false)
  await assert.rejects(
    () => applyEditOps(model3, [{ op: "set_page_numbering", section: "last", format: "nonsense" }]),
    /Invalid page number format/,
  )
  await assert.rejects(() => applyEditOps(model3, [{ op: "set_page_numbering", section: "last", start: -1 }]), /Invalid page number start/)
  await assert.rejects(() => applyEditOps(model3, [{ op: "set_page_numbering", section: "last" }]), /requires start, format or clear/)
})

test("insert_toc checks heading structure and warns when no headings match", async () => {
  const dir = await makeTempDir()
  const model = await newModel(dir)
  await appendMarkdown(model, "只有正文段落。\n\n另一段。", dir)
  const res0 = await applyEditOps(model, [{ op: "insert_toc", index: 1 }])
  assert.equal(res0[0].inserted, 1)
  assert.deepEqual(res0[0].headingCounts, {})
  assert.equal(res0[0].headingsInRange, 0)
  assert.match(res0[0].warning, /No headings found/)
  await assert.rejects(
    () => applyEditOps(model, [{ op: "insert_toc", index: 1, requireHeadings: true }]),
    /No headings found/,
  )

  const model2 = await newModel(await makeTempDir())
  await appendMarkdown(model2, "# 一级\n\n## 二级一\n\n### 三级\n\n## 二级二", dir)
  const res2 = await applyEditOps(model2, [{ op: "insert_toc", index: 1, minLevel: 1, maxLevel: 2 }])
  assert.deepEqual(res2[0].headingCounts, { "1": 1, "2": 2, "3": 1 })
  assert.equal(res2[0].headingsInRange, 3)
  assert.equal(res2[0].warning, undefined)
})
