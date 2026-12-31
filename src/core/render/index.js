import fsp from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import crypto from "node:crypto"
import { DocxError, errorMessage } from "../../errors.js"
import { hasBrowser, resolveBrowserExecutable } from "./browser.js"
import { findSoffice, convertWithLibreOffice } from "./libreoffice.js"
import { isWordComAvailable, convertWithWordCom } from "./word-com.js"
import { getPdfPageCount, rasterizePdfBuffer } from "./pdf.js"
import { renderWithHeadlessHtml } from "./headless-html.js"

const ALL_RENDERERS = ["word-com", "libreoffice", "headless-html"]
const PDF_RENDERERS = ["word-com", "libreoffice"]

/** Strip trailing periods/whitespace so messages never end with a double period. */
function cleanReason(reason) {
  return String(reason || "unavailable").trim().replace(/[.\s]+$/, "")
}

function rendererUnavailableHint(name) {
  if (name === "headless-html") {
    return "Install a browser with `npx playwright install chromium --only-shell` or set the browserPath option / DOCX_BROWSER_EXECUTABLE env var."
  }
  if (name === "libreoffice") {
    return "Install LibreOffice or set the sofficePath option / DOCX_SOFFICE_PATH env var."
  }
  return "Microsoft Word COM is only available on Windows with desktop Word installed."
}

export function normalizeRenderConfig(options = {}) {
  const raw = options && typeof options === "object" ? options : {}
  const order = Array.isArray(raw.rendererOrder)
    ? raw.rendererOrder.filter((name) => ALL_RENDERERS.includes(name))
    : ALL_RENDERERS
  const pdfOrder = Array.isArray(raw.pdfRendererOrder)
    ? raw.pdfRendererOrder.filter((name) => PDF_RENDERERS.includes(name))
    : PDF_RENDERERS
  return {
    sofficePath: raw.sofficePath || process.env.DOCX_SOFFICE_PATH || undefined,
    browserPath: raw.browserPath || process.env.DOCX_BROWSER_EXECUTABLE || process.env.HBT_EXECUTABLE || undefined,
    rendererOrder: order.length ? order : ALL_RENDERERS,
    pdfRendererOrder: pdfOrder.length ? pdfOrder : PDF_RENDERERS,
    disableWordCom: raw.disableWordCom === true,
    timeoutMs: Number(raw.timeoutMs) > 0 ? Number(raw.timeoutMs) : undefined,
  }
}

/** Availability of a single renderer backend. */
export async function checkRenderer(name, config = {}) {
  if (name === "word-com") {
    if (process.platform !== "win32") return { name, available: false, reason: "Windows only (Microsoft Word COM automation)" }
    const res = await isWordComAvailable(config)
    return res.available
      ? { name, available: true, detail: `Microsoft Word ${res.version || ""}`.trim() }
      : { name, available: false, reason: res.reason || "Microsoft Word not available" }
  }
  if (name === "libreoffice") {
    try {
      const soffice = findSoffice(config)
      return soffice ? { name, available: true, detail: soffice } : { name, available: false, reason: "LibreOffice (soffice) not found" }
    } catch (error) {
      return { name, available: false, reason: errorMessage(error) }
    }
  }
  if (name === "headless-html") {
    try {
      const exe = resolveBrowserExecutable(config)
      return { name, available: true, detail: `${exe.source} (${exe.kind})` }
    } catch (error) {
      return { name, available: false, reason: errorMessage(error) }
    }
  }
  return { name, available: false, reason: `unknown renderer "${name}"` }
}

export async function describeRenderers(config = {}) {
  const out = []
  for (const name of ALL_RENDERERS) out.push(await checkRenderer(name, config))
  return out
}

/**
 * Parse a page spec ("1", "2-4", "1,3,5", "all") against a known page count.
 * @returns {{ pages: number[], requested: number, truncated: boolean, maxPages: number }}
 */
export function parsePageSpec(spec, pageCount, maxPages = 5) {
  const raw = spec === undefined || spec === null || String(spec).trim() === "" ? "1" : String(spec).trim().toLowerCase()
  const cap = Math.max(1, Math.min(30, Math.floor(Number(maxPages) || 5)))
  let numbers = []
  if (raw === "all" || raw === "*") {
    numbers = Array.from({ length: pageCount }, (_, i) => i + 1)
  } else {
    const parts = raw.split(",").map((s) => s.trim()).filter(Boolean)
    if (!parts.length) throw new DocxError(`Invalid pages specification "${spec}". Use "1", "2-4", "1,3,5" or "all".`, { code: "EARGS" })
    for (const part of parts) {
      const m = /^(\d+)(?:\s*[-~–]\s*(\d+))?$/.exec(part)
      if (!m) throw new DocxError(`Invalid pages specification "${spec}". Use "1", "2-4", "1,3,5" or "all".`, { code: "EARGS" })
      const a = Number(m[1])
      const b = m[2] ? Number(m[2]) : a
      if (a < 1 || b < a) throw new DocxError(`Invalid page range "${part}" in pages="${spec}".`, { code: "EARGS" })
      for (let p = a; p <= b; p += 1) numbers.push(p)
    }
  }
  numbers = [...new Set(numbers)].sort((x, y) => x - y)
  if (!numbers.length) throw new DocxError("No pages selected.", { code: "EARGS" })
  const invalid = numbers.filter((p) => p > pageCount)
  if (invalid.length) {
    throw new DocxError(`Page(s) ${invalid.join(", ")} out of range: the document has ${pageCount} page(s).`, {
      code: "EINDEX",
      hint: `Use pages "1".."${pageCount}" (or "all").`,
    })
  }
  const truncated = numbers.length > cap
  return { pages: truncated ? numbers.slice(0, cap) : numbers, requested: numbers.length, truncated, maxPages: cap }
}

async function withTempDir(fn) {
  const dir = await fsp.mkdtemp(path.join(os.tmpdir(), `docx-render-${crypto.randomBytes(4).toString("hex")}-`))
  try {
    return await fn(dir)
  } finally {
    await fsp.rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}

async function ensureInputExists(filePath) {
  try {
    await fsp.access(filePath)
  } catch {
    throw new DocxError(`File not found: ${filePath}`, { code: "ENOENT" })
  }
}

async function exportTempPdf(filePath, rendererName, config, signal, dir) {
  const out = path.join(dir, "out.pdf")
  if (rendererName === "word-com") {
    await convertWithWordCom({ inputPath: filePath, outputPath: out, signal, timeoutMs: config.timeoutMs })
  } else if (rendererName === "libreoffice") {
    const soffice = findSoffice(config)
    if (!soffice) throw new DocxError("LibreOffice (soffice) not found.", { code: "ELIBREOFFICE" })
    await convertWithLibreOffice({ inputPath: filePath, outputPath: out, sofficePath: soffice, signal, timeoutMs: config.timeoutMs })
  } else {
    throw new DocxError(`Renderer "${rendererName}" cannot export PDF.`, { code: "EARGS" })
  }
  return fsp.readFile(out)
}

/**
 * Render selected pages of a Word document to PNG images using the renderer chain.
 * @param {{ filePath: string, pages?: string, dpi?: number, maxPages?: number, renderer?: string, config?: object, signal?: AbortSignal }} options
 */
export async function renderDocumentPages(options) {
  const config = normalizeRenderConfig(options.config)
  const dpi = Math.max(72, Math.min(300, Math.round(Number(options.dpi) || 150)))
  const requestedRenderer = options.renderer && options.renderer !== "auto" ? options.renderer : null
  if (requestedRenderer && !ALL_RENDERERS.includes(requestedRenderer)) {
    throw new DocxError(`Unknown renderer "${requestedRenderer}". Use auto, word-com, libreoffice or headless-html.`, { code: "EARGS" })
  }
  await ensureInputExists(options.filePath)
  const order = requestedRenderer ? [requestedRenderer] : config.rendererOrder
  const unavailable = []
  const failures = []

  for (const name of order) {
    const status = await checkRenderer(name, config)
    if (!status.available) {
      unavailable.push(`${name}: ${cleanReason(status.reason)}`)
      if (requestedRenderer) {
        throw new DocxError(`Renderer "${name}" is not available: ${cleanReason(status.reason)}.`, {
          code: "ERENDERER",
          hint: rendererUnavailableHint(name),
        })
      }
      continue
    }
    try {
      if (name === "word-com" || name === "libreoffice") {
        const result = await withTempDir(async (dir) => {
          const pdfBuffer = await exportTempPdf(options.filePath, name, config, options.signal, dir)
          const pageCount = await getPdfPageCount(pdfBuffer)
          const spec = parsePageSpec(options.pages, pageCount, options.maxPages)
          const raster = await rasterizePdfBuffer(pdfBuffer, spec.pages, dpi)
          return {
            renderer: name,
            pageCount,
            dpi,
            pages: spec.pages,
            requestedPages: spec.requested,
            truncated: spec.truncated,
            maxPages: spec.maxPages,
            images: raster.images,
            warnings: [],
          }
        })
        return result
      }
      // headless-html: page count is only known after pagination.
      let spec = null
      const result = await renderWithHeadlessHtml({
        inputPath: options.filePath,
        dpi,
        config,
        signal: options.signal,
        selectPages: (pageCount) => {
          spec = parsePageSpec(options.pages, pageCount, options.maxPages)
          return spec.pages
        },
      })
      return {
        renderer: "headless-html",
        pageCount: result.pageCount,
        dpi,
        pages: spec?.pages ?? [],
        requestedPages: spec?.requested ?? 0,
        truncated: spec?.truncated ?? false,
        maxPages: spec?.maxPages ?? 5,
        images: result.images,
        warnings: result.warnings || [],
      }
    } catch (error) {
      if (error instanceof DocxError && ["EINDEX", "EARGS"].includes(error.code)) throw error
      failures.push(`${name}: ${errorMessage(error)}`)
      if (requestedRenderer) throw error
    }
  }

  if (failures.length) {
    throw new DocxError(`All available renderers failed:\n- ${failures.join("\n- ")}`, {
      code: "ERENDER",
      hint: unavailable.length ? `Unavailable: ${unavailable.join("; ")}` : undefined,
    })
  }
  throw new DocxError(
    `No page renderer is available. Tried: ${order.join(", ")}. ${unavailable.length ? `Reasons: ${unavailable.join("; ")}` : ""}`.trim(),
    {
      code: "ERENDERER",
      hint:
        "Install a browser for the cross-platform headless-html renderer (`npx playwright install chromium --only-shell`), " +
        "or install LibreOffice (or use Windows with Microsoft Word) for higher-fidelity rendering.",
    },
  )
}

/**
 * Export a Word document to PDF using Word COM (Windows) or LibreOffice.
 * @param {{ filePath: string, outputPath: string, renderer?: string, config?: object, signal?: AbortSignal }} options
 */
export async function exportDocumentPdf(options) {
  const config = normalizeRenderConfig(options.config)
  const requestedRenderer = options.renderer && options.renderer !== "auto" ? options.renderer : null
  if (requestedRenderer && !PDF_RENDERERS.includes(requestedRenderer)) {
    throw new DocxError(`Unknown PDF renderer "${requestedRenderer}". Use auto, word-com or libreoffice.`, { code: "EARGS" })
  }
  await ensureInputExists(options.filePath)
  try {
    await fsp.mkdir(path.dirname(options.outputPath), { recursive: true })
  } catch (error) {
    throw new DocxError(`Cannot create output directory "${path.dirname(options.outputPath)}": ${errorMessage(error)}`, {
      code: "EOUTPUT",
    })
  }
  const order = requestedRenderer ? [requestedRenderer] : config.pdfRendererOrder
  const unavailable = []
  const failures = []
  for (const name of order) {
    const status = await checkRenderer(name, config)
    if (!status.available) {
      unavailable.push(`${name}: ${cleanReason(status.reason)}`)
      if (requestedRenderer) {
        throw new DocxError(`Renderer "${name}" is not available: ${cleanReason(status.reason)}.`, {
          code: "ERENDERER",
          hint: rendererUnavailableHint(name),
        })
      }
      continue
    }
    try {
      if (name === "word-com") {
        return await convertWithWordCom({
          inputPath: options.filePath,
          outputPath: options.outputPath,
          signal: options.signal,
          timeoutMs: config.timeoutMs,
        })
      }
      const soffice = findSoffice(config)
      if (!soffice) throw new DocxError("LibreOffice (soffice) not found.", { code: "ELIBREOFFICE" })
      return await convertWithLibreOffice({
        inputPath: options.filePath,
        outputPath: options.outputPath,
        sofficePath: soffice,
        signal: options.signal,
        timeoutMs: config.timeoutMs,
      })
    } catch (error) {
      failures.push(`${name}: ${errorMessage(error)}`)
      if (requestedRenderer) throw error
    }
  }
  if (failures.length) {
    throw new DocxError(`PDF export failed:\n- ${failures.join("\n- ")}`, {
      code: "ERENDER",
      hint: unavailable.length ? `Unavailable: ${unavailable.join("; ")}` : undefined,
    })
  }
  throw new DocxError(
    `PDF export requires Microsoft Word (Windows) or LibreOffice, but neither is available. ${unavailable.length ? `Reasons: ${unavailable.join("; ")}` : ""}`.trim(),
    {
      code: "ERENDERER",
      hint:
        "Install LibreOffice (provides `soffice`) on Linux/macOS/Windows, or run on Windows with Microsoft Word installed. " +
        "You can also point the plugin option sofficePath / env DOCX_SOFFICE_PATH to a soffice executable.",
    },
  )
}

export { hasBrowser }
