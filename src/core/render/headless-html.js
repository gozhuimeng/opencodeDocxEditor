import fs from "node:fs/promises"
import path from "node:path"
import { createRequire } from "node:module"
import { DocxError } from "../../errors.js"
import { DocumentModel } from "../document.js"
import { resolveBrowserExecutable } from "./browser.js"
import { buildDocxHtml } from "./docx-html.js"

const require = createRequire(import.meta.url)

const ALL_BOXES = ["top-left", "top-center", "top-right", "bottom-left", "bottom-center", "bottom-right"]
const HEADER_FONT =
  '"Calibri","SimSun","宋体","Microsoft YaHei","Noto Sans CJK SC","Noto Serif CJK SC","WenQuanYi Micro Hei",sans-serif'

function resolvePagedPolyfillPath() {
  try {
    const main = require.resolve("pagedjs")
    return path.resolve(path.dirname(main), "..", "dist", "paged.polyfill.js")
  } catch {
    return null
  }
}

function counterCss(pieces) {
  if (!pieces || !pieces.length) return '""'
  return pieces.map((pc) => (pc.type === "counter" ? `counter(${pc.name})` : JSON.stringify(pc.text))).join(" ")
}

function literalCss(pieces, globalPage, totalPages) {
  if (!pieces || !pieces.length) return "none"
  return pieces
    .map((pc) => JSON.stringify(String(pc.type === "counter" ? (pc.name === "page" ? globalPage : totalPages) : pc.text)))
    .join(" ")
}

function marginBoxRules(boxes, { forDefault = false, allBoxes = [] } = {}) {
  const names = new Set([...Object.keys(boxes), ...(forDefault ? allBoxes : [])])
  let out = ""
  for (const box of ALL_BOXES) {
    if (!names.has(box)) continue
    const pieces = boxes[box] || []
    out += `  @${box} { content: ${counterCss(pieces)}; font-family: ${HEADER_FONT}; font-size: 9pt; color: #333; }\n`
  }
  return out
}

function buildSectionHtml(built, section, { polyfillSource }) {
  const pg = section.page
  const m = pg.margins
  const allBoxes = [...new Set([...ALL_BOXES.filter((b) => pg.boxes.default[b] || pg.boxes.first[b] || pg.boxes.even[b])])]
  const rules = [built.baseCss]
  rules.push(
    `@page {\n  size: ${pg.widthCm}cm ${pg.heightCm}cm;\n  margin: ${m.top}cm ${m.right}cm ${m.bottom}cm ${m.left}cm;\n` +
      `${marginBoxRules(pg.boxes.default, { forDefault: true, allBoxes })}}\n`,
  )
  const css = rules.join("")
  return (
    `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"/><title>preview</title><style>${css}</style></head><body>` +
    `<div class="docx-root">${section.bodyHtml}</div>` +
    `<script>window.PagedConfig={auto:false};` +
    `window.addEventListener('error',function(e){window.__pagedError=String((e&&e.message)||e);});` +
    `window.addEventListener('unhandledrejection',function(e){window.__pagedError=String((e&&e.reason)||e);});</script>` +
    `<script>${polyfillSource}</script>` +
    `<script>window.PagedPolyfill.preview().then(function(flow){window.__pagedDone=true;window.__pagedTotal=flow.total;},` +
    `function(err){window.__pagedError=String((err&&err.stack)||err);});</script>` +
    `</body></html>`
  )
}

/**
 * After pagination, replace each page's margin box content with literal page
 * numbers so that page numbering continues across separately paginated sections.
 */
function buildMarginOverrideCss(section, { startPage, localCount, totalPages }) {
  const pg = section.page
  const css = []
  for (let k = 1; k <= localCount; k += 1) {
    const global = startPage + k - 1
    let chosen = pg.boxes.default
    if (pg.titlePage && k === 1) chosen = pg.boxes.first
    else if (pg.evenAndOdd && global % 2 === 0) chosen = pg.boxes.even
    for (const box of ALL_BOXES) {
      const content = literalCss(chosen[box], global, totalPages)
      css.push(`.pagedjs_page[data-page-number="${k}"] .pagedjs_margin-${box} > .pagedjs_margin-content::after { content: ${content} !important; }`)
    }
    css.push(`.pagedjs_page[data-page-number="${k}"] .docx-field-page::after { content: "${global}"; }`)
    css.push(`.pagedjs_page[data-page-number="${k}"] .docx-field-pages::after { content: "${totalPages}"; }`)
  }
  return css.join("\n")
}

const RENDER_BRIDGE_SCRIPT = `function waitImagesAndFonts(){
  return Promise.all(Array.from(document.images).map(function(img){
    return img.complete ? Promise.resolve() : new Promise(function(resolve){ img.onload = resolve; img.onerror = resolve; });
  })).then(function(){ return document.fonts && document.fonts.ready ? document.fonts.ready : null; });
}`

/**
 * Render docx pages as PNG images using docx -> HTML/CSS -> Paged.js -> headless Chromium.
 * Each section is paginated separately so that page size, orientation, margins and
 * headers/footers can differ between sections.
 * @param {{ inputPath: string, dpi?: number, config?: object, signal?: AbortSignal, selectPages: (pageCount: number) => number[] }} options
 * @returns {Promise<{ renderer: "headless-html", pageCount: number, images: Array<{ page: number, buffer: Buffer }>, warnings: string[] }>}
 */
export async function renderWithHeadlessHtml(options) {
  const dpi = options.dpi ?? 150
  const config = options.config || {}
  const resolved = resolveBrowserExecutable(config)
  let chromium
  try {
    const mod = await import("playwright-core")
    chromium = mod.chromium
  } catch (error) {
    throw new DocxError(`playwright-core is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" })
  }
  const polyfillPath = resolvePagedPolyfillPath()
  if (!polyfillPath) throw new DocxError("pagedjs is not installed (cannot find dist/paged.polyfill.js).", { code: "EINTERNAL" })
  const polyfillSource = (await fs.readFile(polyfillPath, "utf8")).replace(/<\/script/gi, "<\\/script")

  let model
  try {
    model = await DocumentModel.load(options.inputPath)
  } catch (error) {
    throw new DocxError(
      `headless-html renderer can only render OOXML .docx files: ${error instanceof Error ? error.message : String(error)}`,
      { code: "EFORMAT", hint: "For legacy .doc files install LibreOffice (or use Windows with Microsoft Word)." },
    )
  }
  const built = await buildDocxHtml(model)
  const sections = built.sections
  if (!sections.length) throw new DocxError("Document has no sections to render.", { code: "ERENDER" })

  let browser
  try {
    browser = await chromium.launch({
      executablePath: resolved.executablePath,
      headless: true,
      timeout: 45000,
      args: ["--no-sandbox", "--disable-dev-shm-usage", "--font-render-hinting=none"],
    })
    const scale = Math.max(0.5, Math.min(4, dpi / 96))
    const context = await browser.newContext({ viewport: { width: 1600, height: 1300 }, deviceScaleFactor: scale })
    const page = await context.newPage()
    if (options.signal) {
      options.signal.addEventListener("abort", () => void browser.close().catch(() => {}), { once: true })
    }

    async function renderSection(section) {
      const html = buildSectionHtml(built, section, { polyfillSource })
      await page.setContent(html, { waitUntil: "load", timeout: 60000 })
      await page.waitForFunction(() => window.__pagedDone === true || typeof window.__pagedError === "string", null, {
        timeout: 40000,
      })
      const state = await page.evaluate(
        `(() => (${RENDER_BRIDGE_SCRIPT})().then(() => ({ done: window.__pagedDone === true, error: window.__pagedError, pages: document.querySelectorAll(".pagedjs_page").length })))()`,
      )
      if (state.error) {
        throw new DocxError(`Paged.js failed to paginate the document preview: ${state.error}`, { code: "ERENDER" })
      }
      if (!state.done) throw new DocxError("Paged.js did not finish paginating the document preview.", { code: "ERENDER" })
      return state.pages
    }

    // Pass 1: page counts per section.
    const counts = []
    for (const section of sections) {
      counts.push(await renderSection(section))
    }
    const starts = []
    let running = 1
    for (const count of counts) {
      starts.push(running)
      running += count
    }
    const pageCount = running - 1
    if (!pageCount) throw new DocxError("Paged.js produced no pages for the document preview.", { code: "ERENDER" })
    const selected = options.selectPages ? options.selectPages(pageCount) : [1]

    // Pass 2: re-render sections that contain requested pages, fix margin box page
    // numbers, then screenshot the requested pages.
    const images = []
    for (let idx = 0; idx < sections.length; idx += 1) {
      const start = starts[idx]
      const localCount = counts[idx]
      const localWanted = selected
        .filter((p) => p >= start && p < start + localCount)
        .map((p) => ({ global: p, local: p - start + 1 }))
      if (!localWanted.length) continue
      const renderedCount = await renderSection(sections[idx])
      const overrideCss = buildMarginOverrideCss(sections[idx], {
        startPage: start,
        localCount: renderedCount,
        totalPages: pageCount,
      })
      if (overrideCss.trim()) await page.addStyleTag({ content: overrideCss })
      for (const { global, local } of localWanted) {
        if (local > renderedCount) continue
        const locator = page.locator(".pagedjs_page").nth(local - 1)
        const buffer = await locator.screenshot({ type: "png", animations: "disabled", timeout: 20000 })
        images.push({ page: global, buffer })
      }
    }
    return { renderer: "headless-html", pageCount, images, warnings: built.warnings }
  } finally {
    if (browser) await browser.close().catch(() => {})
  }
}
