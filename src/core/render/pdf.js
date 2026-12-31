import { DocxError } from "../../errors.js"

let pdfjsModule = null

async function loadPdfjs() {
  if (pdfjsModule) return pdfjsModule
  try {
    pdfjsModule = await import("pdfjs-dist/legacy/build/pdf.mjs")
    return pdfjsModule
  } catch (error) {
    throw new DocxError(`pdfjs-dist is unavailable: ${error instanceof Error ? error.message : String(error)}`, { code: "EINTERNAL" })
  }
}

async function openPdf(pdfBuffer) {
  const pdfjs = await loadPdfjs()
  const loadingTask = pdfjs.getDocument({
    data: new Uint8Array(pdfBuffer),
    useSystemFonts: true,
    disableFontFace: true,
    isEvalSupported: false,
    verbosity: 0,
  })
  return loadingTask.promise
}

export async function getPdfPageCount(pdfBuffer) {
  const pdf = await openPdf(pdfBuffer)
  const count = pdf.numPages
  await pdf.destroy?.()
  return count
}

/**
 * Rasterize selected PDF pages to PNG buffers.
 * @param {Buffer} pdfBuffer
 * @param {number[]} pages 1-based page numbers (already validated/deduped/sorted)
 * @param {number} dpi
 * @returns {Promise<{ pageCount: number, images: Array<{ page: number, buffer: Buffer, width: number, height: number }> }>}
 */
export async function rasterizePdfBuffer(pdfBuffer, pages, dpi = 150) {
  const { createCanvas } = await import("@napi-rs/canvas")
  const pdf = await openPdf(pdfBuffer)
  try {
    const pageCount = pdf.numPages
    const scale = Math.max(0.2, Math.min(4, dpi / 72))
    const images = []
    for (const pageNumber of pages) {
      if (pageNumber < 1 || pageNumber > pageCount) continue
      const page = await pdf.getPage(pageNumber)
      const viewport = page.getViewport({ scale })
      const canvas = createCanvas(Math.max(1, Math.ceil(viewport.width)), Math.max(1, Math.ceil(viewport.height)))
      const ctx = canvas.getContext("2d")
      ctx.fillStyle = "#ffffff"
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      await page.render({ canvasContext: ctx, viewport, canvas }).promise
      const buffer = canvas.toBuffer("image/png")
      images.push({ page: pageNumber, buffer, width: canvas.width, height: canvas.height })
    }
    return { pageCount, images }
  } finally {
    await pdf.destroy?.()
  }
}
