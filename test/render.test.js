import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import { createDocxTools } from "../src/tools.js"
import { DocxError } from "../src/errors.js"
import { parsePageSpec, describeRenderers, normalizeRenderConfig } from "../src/core/render/index.js"
import { hasBrowser, resolveBrowserExecutable } from "../src/core/render/browser.js"
import { rasterizePdfBuffer } from "../src/core/render/pdf.js"
import { makeTempDir, exists } from "./support/helpers.js"
import { createBlankPackage } from "../src/core/template.js"
import { DocumentModel } from "../src/core/document.js"
import { applyEditOps } from "../src/core/ops.js"
import { buildDocxHtml } from "../src/core/render/docx-html.js"
import { interpretWordProbe } from "../src/core/render/word-com.js"
import { exportDocumentPdf, renderDocumentPages } from "../src/core/render/index.js"
import { findSoffice } from "../src/core/render/libreoffice.js"

test("parsePageSpec parses single pages, ranges, lists, all, truncation and errors", () => {
  assert.deepEqual(parsePageSpec(undefined, 5, 5).pages, [1])
  assert.deepEqual(parsePageSpec("2", 5, 5).pages, [2])
  assert.deepEqual(parsePageSpec("2-4", 5, 5).pages, [2, 3, 4])
  assert.deepEqual(parsePageSpec("5,1,3-4,1", 5, 5).pages, [1, 3, 4, 5])
  assert.deepEqual(parsePageSpec("all", 3, 5).pages, [1, 2, 3])
  const truncated = parsePageSpec("all", 10, 5)
  assert.deepEqual(truncated.pages, [1, 2, 3, 4, 5])
  assert.equal(truncated.truncated, true)
  assert.equal(truncated.requested, 10)
  assert.throws(() => parsePageSpec("0", 5, 5), /Invalid page range/)
  assert.throws(() => parsePageSpec("abc", 5, 5), /Invalid pages specification/)
  assert.throws(() => parsePageSpec("9", 5, 5), (error) => error instanceof DocxError && error.code === "EINDEX")
})

test("describeRenderers reports availability objects for all backends", async () => {
  const list = await describeRenderers(normalizeRenderConfig({}))
  assert.deepEqual(list.map((r) => r.name), ["word-com", "libreoffice", "headless-html"])
  for (const item of list) {
    assert.equal(typeof item.available, "boolean")
    if (!item.available) assert.equal(typeof item.reason, "string")
  }
  if (process.platform !== "win32") assert.equal(list[0].available, false)
})

test("headless-html renderer produces PNG images for requested pages and returns file parts", async (t) => {
  if (!hasBrowser({})) {
    t.skip("no Chromium available")
    return
  }
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  const byName = new Map(tools.map((x) => [x.name, x]))
  const run = (name, input) => byName.get(name).execute(input)

  await run("create", { path: "doc.docx" })
  const paragraphs = Array.from({ length: 45 }, (_, i) => `第 ${i + 1} 段：这是一些用于分页测试的正文内容，包含 **粗体** 和 *斜体*，以便验证分页与渲染效果。`).join("\n\n")
  await run("append_markdown", { path: "doc.docx", markdown: `# 标题\n\n${paragraphs}` })
  await run("edit", {
    path: "doc.docx",
    ops: [
      { op: "set_header", content: "页眉：{{page}} / {{pages}}" },
      { op: "set_footer", content: "页脚文字" },
      { op: "insert_section", index: 23, type: "nextPage", page: { orientation: "landscape" } },
    ],
  })

  const res = await run("render_page", { path: "doc.docx", pages: "1,2", dpi: 96, outputDir: ".preview" })
  assert.ok(Array.isArray(res.content))
  const textPart = res.content[0]
  assert.equal(textPart.type, "text")
  const summary = JSON.parse(textPart.text)
  assert.equal(summary.renderer, "headless-html")
  assert.ok(summary.pageCount >= 3, `expected multi-page document, got ${summary.pageCount}`)
  assert.deepEqual(summary.pages, [1, 2])
  assert.equal(res.metadata.renderer, "headless-html")
  const imageParts = res.content.slice(1)
  assert.equal(imageParts.length, 2)
  for (const part of imageParts) {
    assert.equal(part.type, "file")
    assert.equal(part.mime, "image/png")
    assert.match(part.uri, /^data:image\/png;base64,/)
    assert.match(part.name, /^page-\d\.png$/)
  }
  // The inline data URL must decode to exactly the PNG saved on disk.
  for (let i = 0; i < imageParts.length; i += 1) {
    const part = imageParts[i]
    const saved = await fs.readFile(path.join(dir, ".preview", `page-${i + 1}.png`))
    assert.deepEqual(Buffer.from(part.uri.split(",", 2)[1], "base64"), saved)
  }
  assert.match(summary.note, /read tool on each path in `saved`/)
  for (const file of [".preview/page-1.png", ".preview/page-2.png"]) {
    const abs = path.join(dir, file)
    assert.ok(await exists(abs))
    const buf = await fs.readFile(abs)
    assert.deepEqual([...buf.subarray(0, 8)], [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    assert.ok(buf.length > 5000)
  }

  // maxPages truncation + note
  const truncated = await run("render_page", { path: "doc.docx", pages: "all", maxPages: 1, dpi: 72 })
  const truncSummary = JSON.parse(truncated.content[0].text)
  assert.equal(truncSummary.pages.length, 1)
  assert.equal(truncSummary.truncated, true)
  assert.match(truncSummary.truncationNote, /maxPages=1/)
  // default output directory next to the document
  assert.ok(await exists(path.join(dir, ".docx-preview/doc/page-1.png")))

  // out-of-range page
  await assert.rejects(() => run("render_page", { path: "doc.docx", pages: "999" }), (error) => error instanceof DocxError && error.code === "EINDEX")
})

test("rasterizePdfBuffer converts PDF pages to PNG with the requested DPI", async (t) => {
  if (!hasBrowser({})) {
    t.skip("no Chromium available")
    return
  }
  const { chromium } = await import("playwright-core")
  const exe = resolveBrowserExecutable({})
  const browser = await chromium.launch({ executablePath: exe.executablePath, headless: true, args: ["--no-sandbox"] })
  let pdf
  try {
    const page = await browser.newPage()
    await page.setContent('<h1 style="font-family:sans-serif">Page 1</h1><div style="break-before:page">Page 2</div>')
    pdf = await page.pdf({ format: "A4", printBackground: true })
  } finally {
    await browser.close()
  }
  const res = await rasterizePdfBuffer(pdf, [2], 72)
  assert.equal(res.pageCount, 2)
  assert.equal(res.images.length, 1)
  assert.equal(res.images[0].page, 2)
  assert.deepEqual([...res.images[0].buffer.subarray(0, 4)], [0x89, 0x50, 0x4e, 0x47])
  assert.ok(Math.abs(res.images[0].width - 595) <= 2)
  assert.ok(Math.abs(res.images[0].height - 842) <= 2)
  const hi = await rasterizePdfBuffer(pdf, [1], 144)
  assert.ok(Math.abs(hi.images[0].width - 1190) <= 4)
})

test("headless-html table rendering emits final rowspan/colspan and keeps merged cells aligned", async () => {
  const dir = await makeTempDir()
  const pkg = await createBlankPackage()
  const model = await DocumentModel.fromPackage(pkg, path.join(dir, "merge.docx"))
  await applyEditOps(model, [
    { op: "insert_table", rows: [["A", "B", "C"], ["1", "2", "已确认"], ["4", "5", "6"]], header: false },
    { op: "merge_table_cells", index: 1, row: 1, col: 1, rowSpan: 2, colSpan: 2 },
  ])
  const built = await buildDocxHtml(model)
  const html = built.sections[0].bodyHtml
  assert.match(html, /<td colspan="2" rowspan="2"/)
  assert.doesNotMatch(html, /colspan=&quot;/)
  const rows = [...html.matchAll(/<tr>([\s\S]*?)<\/tr>/g)].map((m) => m[1])
  assert.equal(rows.length, 3)
  // Row 1: merged top-left cell spans 2x2, plus the untouched third column cell
  assert.equal((rows[0].match(/<td/g) || []).length, 2)
  assert.match(rows[0], /rowspan="2"/)
  assert.match(rows[0], />C</)
  // Row 2: the vertical-merge continuation is not emitted; only the third cell remains
  assert.equal((rows[1].match(/<td/g) || []).length, 1)
  assert.match(rows[1], /已确认/)
  assert.doesNotMatch(rows[1], /rowspan/)
  // Row 3 is unaffected and still has all three columns
  assert.equal((rows[2].match(/<td/g) || []).length, 3)
})

test("interpretWordProbe accepts OK output even after a slow exit and never reports OK as an error reason", () => {
  const pick = (r) => ({ available: r.available, version: r.version, reason: r.reason, transient: r.transient })
  assert.deepEqual(pick(interpretWordProbe({ code: 0, stdout: "OK 16.0\r\n", stderr: "", timedOut: false })), {
    available: true,
    version: "16.0",
    reason: undefined,
    transient: undefined,
  })
  // Cold-started Word printed OK but Quit hung until the probe timeout: still available.
  const slow = interpretWordProbe({ code: -1, stdout: "OK 16.0", stderr: "", timedOut: true }, 120000)
  assert.equal(slow.available, true)
  assert.equal(slow.version, "16.0")
  // Real timeout without OK: transient, clear reason (no misleading "OK ..." text).
  const timeout = interpretWordProbe({ code: -1, stdout: "", stderr: "", timedOut: true }, 120000)
  assert.equal(timeout.available, false)
  assert.equal(timeout.transient, true)
  assert.match(timeout.reason, /timed out after 120s/)
  // Definite COM failure from the script.
  const err = interpretWordProbe({ code: 1, stdout: "ERR Retrieving the COM class factory failed", stderr: "", timedOut: false })
  assert.equal(err.available, false)
  assert.equal(err.transient, undefined)
  assert.match(err.reason, /COM class factory failed/)
  // Silent failure reports the exit code.
  const silent = interpretWordProbe({ code: 7, stdout: "", stderr: "", timedOut: false })
  assert.equal(silent.available, false)
  assert.match(silent.reason, /exit 7/)
})

test("exportDocumentPdf creates missing output parent directories and unavailable forced renderers include hints", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  const byName = new Map(tools.map((x) => [x.name, x]))
  await byName.get("create").execute({ path: "a.docx" })
  const outputPath = path.join(dir, "导出 结果", "nested", "报告 最终.pdf")
  const noExporter = process.platform !== "win32" && !findSoffice({})
  await assert.rejects(
    () => exportDocumentPdf({ filePath: path.join(dir, "a.docx"), outputPath, config: {} }),
    (error) => {
      if (!(error instanceof DocxError) || error.code !== "ERENDERER") return false
      if (noExporter) {
        assert.match(error.hint || "", /sofficePath/)
      }
      return true
    },
  )
  // The output directory is created before conversion is attempted (so Word/LibreOffice never sees an invalid path).
  assert.ok(await exists(path.dirname(outputPath)))
})

test("forced renderer errors never end with a double period", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  const byName = new Map(tools.map((x) => [x.name, x]))
  await byName.get("create").execute({ path: "a.docx" })
  const missingBrowser = path.join(dir, "no-such-browser")
  if (process.platform !== "win32" && !findSoffice({})) {
    await assert.rejects(
      () => exportDocumentPdf({ filePath: path.join(dir, "a.docx"), outputPath: path.join(dir, "a.pdf"), renderer: "libreoffice", config: {} }),
      (error) => error instanceof DocxError && !/\.\.\s*$/.test(error.message) && !/not available: [^\n]*\.\./.test(error.message),
    )
  }
  await assert.rejects(
    () =>
      renderDocumentPages({
        filePath: path.join(dir, "a.docx"),
        outputDir: path.join(dir, "preview"),
        renderer: "headless-html",
        config: { browserPath: missingBrowser },
      }),
    (error) => {
      if (!(error instanceof DocxError) || error.code !== "ERENDERER") return false
      assert.doesNotMatch(error.message, /\.\./)
      assert.doesNotMatch(error.hint || "", /\.\./)
      assert.match(error.message, /Configured browser executable not found/)
      return true
    },
  )
})
