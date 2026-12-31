import fs from "node:fs/promises"
import os from "node:os"
import path from "node:path"

export async function makeTempDir(prefix = "docx-editor-test-") {
  return fs.mkdtemp(path.join(os.tmpdir(), prefix))
}

export async function exists(filePath) {
  try {
    await fs.access(filePath)
    return true
  } catch {
    return false
  }
}

/** Minimal valid 2x2 PNG (generated with @napi-rs/canvas when available). */
export async function makePngBuffer(width = 120, height = 80) {
  const { createCanvas } = await import("@napi-rs/canvas")
  const canvas = createCanvas(width, height)
  const ctx = canvas.getContext("2d")
  ctx.fillStyle = "#3366cc"
  ctx.fillRect(0, 0, width, height)
  ctx.fillStyle = "#ffffff"
  ctx.fillRect(10, 10, width - 20, height - 20)
  return canvas.toBuffer("image/png")
}
