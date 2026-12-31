import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import { createDocxTools } from "../src/tools.js"
import { createDocxPluginSetup } from "../src/plugin.js"
import { PLUGIN_ID, PLUGIN_VERSION } from "../src/constants.js"
import { DocxError } from "../src/errors.js"
import { DocumentModel } from "../src/core/document.js"
import { describeDocx } from "../src/core/read.js"
import { readPageSetup } from "../src/core/page.js"
import { makePngBuffer, makeTempDir, exists } from "./support/helpers.js"

function toolMap(tools) {
  return new Map(tools.map((t) => [t.name, t]))
}

async function call(tools, name, input) {
  const tool = toolMap(tools).get(name)
  assert.ok(tool, `tool ${name} exists`)
  const result = await tool.execute(input)
  return result
}

test("plugin setup registers the docx namespace and all nine tools", async () => {
  const dir = await makeTempDir()
  const namespaces = []
  const added = []
  const ctx = {
    location: { directory: dir },
    options: {},
    tool: {
      transform: async (callback) => {
        callback({
          namespace(ns) {
            namespaces.push(ns)
          },
          add(tool) {
            added.push(tool)
          },
        })
        return { dispose() {} }
      },
    },
  }
  const logs = []
  await createDocxPluginSetup({ logger: { log: (m) => logs.push(m) } })(ctx)
  assert.equal(namespaces.length, 1)
  assert.equal(namespaces[0].name, "docx")
  assert.deepEqual(
    added.map((t) => t.name),
    ["create", "read", "edit", "rewrite", "append_markdown", "add_table", "add_image", "export_pdf", "render_page"],
  )
  for (const tool of added) {
    assert.equal(tool.options.namespace, "docx")
    // render_page is a direct tool so its image attachments reach the model; the rest run in Code Mode.
    assert.equal(tool.options.codemode, tool.name !== "render_page")
    assert.equal(tool.input.type, "object")
    assert.ok(typeof tool.description === "string" && tool.description.length > 20)
  }
  const pkg = JSON.parse(await fs.readFile(new URL("../package.json", import.meta.url), "utf8"))
  assert.equal(PLUGIN_VERSION, pkg.version)
  assert.equal(PLUGIN_ID, "opencode-docx-editor")
  assert.match(logs[0], /opencode-docx-editor\] loaded v/)
  // Executors are bound to ctx.location.directory.
  const create = added.find((t) => t.name === "create")
  const result = await create.execute({ path: "in-plugin.docx" })
  assert.match(result.content, /"created": true/)
  assert.ok(await exists(path.join(dir, "in-plugin.docx")))
})

test("docx_create / docx_read / docx_append_markdown / docx_edit / docx_add_table / docx_add_image", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })

  const created = await call(tools, "create", {
    path: "docs/report.docx",
    page: { size: "Letter", orientation: "landscape", margins: { top: 2, bottom: 2, left: 2, right: 2 } },
  })
  const createdJson = JSON.parse(created.content)
  assert.equal(createdJson.path, "docs/report.docx")
  const file = path.join(dir, "docs/report.docx")
  assert.ok(await exists(file))

  const read0 = await call(tools, "read", { path: "docs/report.docx" })
  assert.match(read0.content, /Blocks: 0/)
  assert.match(read0.content, /Letter 27\.94×21\.59cm landscape/)

  // duplicate create fails without overwrite
  await assert.rejects(() => call(tools, "create", { path: "docs/report.docx" }), /already exists/)
  // overwrite keeps a .bak
  await call(tools, "create", { path: "docs/report.docx", overwrite: true })
  assert.ok(await exists(`${file}.bak`))

  const png = await makePngBuffer(60, 40)
  await fs.writeFile(path.join(dir, "logo.png"), png)
  await call(tools, "append_markdown", {
    path: "docs/report.docx",
    markdown: "# 报告标题\n\n正文段落，含 **粗体**。\n\n## 小节\n\n内容",
  })
  const img = await call(tools, "add_image", { path: "docs/report.docx", image: "logo.png", width: 3, alt: "logo" })
  assert.match(img.content, /"firstIndex": 5/)

  const table = await call(tools, "add_table", {
    path: "docs/report.docx",
    rows: [["列1", "列2"], ["a", "b"]],
    alignments: ["left", "right"],
  })
  assert.match(table.content, /"firstIndex": 6/)

  const edit = await call(tools, "edit", {
    path: "docs/report.docx",
    ops: [
      { op: "replace_text", find: "正文段落", replace: "修改后的段落" },
      { op: "insert_paragraph", index: "end", text: "结尾段落" },
      { op: "update_table_cell", index: 6, row: 2, col: 1, markdown: "**A1**" },
      { op: "set_header", content: "页眉 {{page}}/{{pages}}" },
      { op: "set_footer", content: "页脚" },
    ],
  })
  const editJson = JSON.parse(edit.content)
  assert.equal(editJson.results[0].replaced, 1)
  assert.ok(editJson.backup === "docs/report.docx.bak")

  const read = await call(tools, "read", { path: "docs/report.docx" })
  assert.match(read.content, /\[1\] H1: 报告标题/)
  assert.match(read.content, /修改后的段落/)
  assert.match(read.content, /\[image:logo\]/)
  assert.match(read.content, /TABLE 2x2/)
  assert.match(read.content, /\| A1 \| b \|/) // read shows visible text without markdown markers
  assert.match(read.content, /页眉 \{\{PAGE\}\}\/\{\{NUMPAGES\}\}/)
  assert.match(read.content, /页脚/)
  assert.match(read.content, /\[7\] P: 结尾段落/)
  assert.equal(editJson.blocks, 7)

  // runs detail exposes bold formatting
  const runsRead = await call(tools, "read", { path: "docs/report.docx", detail: "runs", from: 2, to: 2 })
  assert.match(runsRead.content, /"b":true/)

  // outline detail only lists headings/tables
  const outline = await call(tools, "read", { path: "docs/report.docx", detail: "outline" })
  assert.match(outline.content, /\[1\] H1: 报告标题/)
  assert.match(outline.content, /\[3\] H2: 小节/)
  assert.doesNotMatch(outline.content, /正文段落/)
})

test("docx_rewrite rebuilds content, keeps page setup, and can write to a new path", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  await call(tools, "create", { path: "src.docx", page: { orientation: "landscape", margins: { top: 1.5, left: 1.5, right: 1.5, bottom: 1.5 } } })
  await call(tools, "append_markdown", { path: "src.docx", markdown: "# 旧标题\n\n旧内容" })
  await call(tools, "edit", { path: "src.docx", ops: [{ op: "set_header", content: "旧页眉" }] })

  const res = await call(tools, "rewrite", { path: "src.docx", markdown: "# 新标题\n\n- 条目一\n- 条目二\n\n新内容", outputPath: "out/new.docx" })
  const json = JSON.parse(res.content)
  assert.equal(json.path, "out/new.docx")
  const srcModel = await DocumentModel.load(path.join(dir, "src.docx"))
  const outModel = await DocumentModel.load(path.join(dir, "out/new.docx"))
  // source untouched
  assert.match(await describeDocx(srcModel, { include: [] }), /旧标题/)
  // output rewritten
  const outText = await describeDocx(outModel, { include: ["headers"] })
  assert.match(outText, /新标题/)
  assert.doesNotMatch(outText, /旧标题/)
  assert.match(outText, /条目二/)
  assert.doesNotMatch(outText, /旧页眉/)
  // page setup copied
  const info = readPageSetup(outModel.bodySectPr())
  assert.equal(info.size.orientation, "landscape")
  assert.equal(info.margins.left, 1.5)

  // overwriting the source in place creates a .bak
  await call(tools, "rewrite", { path: "src.docx", markdown: "# 覆盖重写\n\n内容" })
  assert.ok(await exists(path.join(dir, "src.docx.bak")))
  const srcText = await describeDocx(await DocumentModel.load(path.join(dir, "src.docx")), { include: [] })
  assert.match(srcText, /覆盖重写/)
})

test("errors: missing files, unsupported formats, legacy .doc read-only, invalid ops", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  await assert.rejects(() => call(tools, "read", { path: "nope.docx" }), /File not found/)

  // random bytes .docx
  await fs.writeFile(path.join(dir, "bad.docx"), "not a docx")
  await assert.rejects(() => call(tools, "read", { path: "bad.docx" }), /Unsupported file format/)

  // legacy OLE .doc header (truncated): detected as legacy doc, read fails gracefully; editing is rejected
  const oleHeader = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0, 0, 0, 0, 0])
  await fs.writeFile(path.join(dir, "legacy.doc"), oleHeader)
  await assert.rejects(() => call(tools, "read", { path: "legacy.doc" }), (error) => error instanceof DocxError && error.code === "EFORMAT")
  await assert.rejects(() => call(tools, "edit", { path: "legacy.doc", ops: [{ op: "delete_block", index: 1 }] }), /not an OOXML \.docx/)
  await assert.rejects(() => call(tools, "create", { path: "x.doc" }), /Cannot create legacy binary \.doc/)

  // invalid ops
  await call(tools, "create", { path: "ok.docx" })
  await assert.rejects(() => call(tools, "edit", { path: "ok.docx", ops: [{ op: "nope" }] }), /unknown op "nope"/)
  await assert.rejects(() => call(tools, "edit", { path: "ok.docx", ops: [{ op: "delete_block", index: 1 }] }), /out of range/)
  await assert.rejects(() => call(tools, "edit", { path: "ok.docx", ops: [{ op: "insert_formula", latex: "x" }, { op: "delete_block", index: 99 }] }), /Operation 2 \(delete_block\) failed/)
  // all-or-nothing: first op's insert must not be persisted after failure
  const after = await call(tools, "read", { path: "ok.docx" })
  assert.match(after.content, /Blocks: 0/)
})

test("docx_export_pdf and docx_render_page report missing renderers clearly on this platform", async (t) => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  await call(tools, "create", { path: "a.docx" })
  // Force renderers that are definitely absent on a Linux box without LibreOffice; skip when installed.
  const { findSoffice } = await import("../src/core/render/libreoffice.js")
  if (process.platform !== "win32" && !findSoffice({})) {
    await assert.rejects(
      () => call(tools, "export_pdf", { path: "a.docx", renderer: "libreoffice" }),
      (error) =>
        error instanceof DocxError &&
        error.code === "ERENDERER" &&
        /not available/i.test(error.message) &&
        /Hint:/.test(error.message) &&
        /sofficePath/.test(error.message),
    )
    // tool_export_pdf also creates missing output parent directories before conversion (then fails for lack of a renderer here)
    const nested = path.join("导出 结果", "报告 最终.pdf")
    await assert.rejects(() => call(tools, "export_pdf", { path: "a.docx", outputPath: nested }), (error) => error instanceof DocxError)
    assert.ok(await exists(path.join(dir, "导出 结果")))
    // auto mode error must include the remediation hint in the visible message
    await assert.rejects(
      () => call(tools, "export_pdf", { path: "a.docx" }),
      (error) =>
        error instanceof DocxError &&
        error.code === "ERENDERER" &&
        /Hint:/.test(error.message) &&
        /sofficePath/.test(error.message),
    )
    // regular tool errors also surface their hints
    await assert.rejects(
      () => call(tools, "create", { path: "a.docx" }),
      (error) => error instanceof DocxError && /already exists/.test(error.message),
    )
    await assert.rejects(
      () => call(tools, "render_page", { path: "a.docx", renderer: "libreoffice" }),
      (error) => error instanceof DocxError && error.code === "ERENDERER",
    )
  } else {
    t.diagnostic("LibreOffice/Windows present; skipping missing-renderer assertions")
  }
})

test("legacy .doc read works with a real OLE .doc file when one is available on the machine", async (t) => {
  const candidates = [
    "/mnt/c/Program Files/Windows Kits/10/Debuggers/x64/dml.doc",
    "/mnt/c/Program Files/Windows Kits/10/Debuggers/x64/adplus.doc",
  ]
  let fixture = null
  for (const c of candidates) {
    try {
      await fs.access(c)
      fixture = c
      break
    } catch {
      // try next
    }
  }
  if (!fixture) {
    t.skip("no legacy .doc fixture available on this machine")
    return
  }
  const dir = await makeTempDir()
  await fs.copyFile(fixture, path.join(dir, "sample.doc"))
  const tools = createDocxTools({ baseDir: dir, config: {} })
  const res = await call(tools, "read", { path: "sample.doc" })
  assert.equal(res.metadata.format, "doc")
  assert.equal(res.metadata.readonly, true)
  assert.match(res.content, /legacy binary \.doc — read-only/)
  assert.match(res.content, /--- Body ---/)
  assert.ok(res.content.length > 200)
})

test("docx_add_image accepts base64 data URLs and keeps the aspect ratio", async () => {
  const dir = await makeTempDir()
  const tools = createDocxTools({ baseDir: dir, config: {} })
  await call(tools, "create", { path: "img.docx" })
  const png = await makePngBuffer(120, 60)
  const dataUrl = `data:image/png;base64,${png.toString("base64").slice(0, 20)}\n${png.toString("base64").slice(20)}`
  const res = await call(tools, "add_image", { path: "img.docx", image: dataUrl, width: "5cm", alt: "data-url-image" })
  assert.match(res.content, /"firstIndex": 1/)
  const read = await call(tools, "read", { path: "img.docx" })
  assert.match(read.content, /\[image:data-url-image\]/)
  const model = await DocumentModel.load(path.join(dir, "img.docx"))
  const extent = model.doc.getElementsByTagName("wp:extent")[0]
  assert.equal(Number(extent.getAttribute("cx")), 5 * 360000)
  assert.equal(Number(extent.getAttribute("cy")), 2.5 * 360000)
})
