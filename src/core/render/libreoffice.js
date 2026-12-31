import fs from "node:fs"
import fsp from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import { pathToFileURL } from "node:url"
import crypto from "node:crypto"
import { DocxError } from "../../errors.js"
import { atomicWrite } from "../backup.js"
import { runProcess, findOnPath } from "./process.js"

/**
 * Locate a LibreOffice soffice executable.
 * Order: config.sofficePath -> DOCX_SOFFICE_PATH env -> PATH -> common install locations.
 * @returns {string | null}
 */
export function findSoffice(config = {}, env = process.env, platform = process.platform) {
  const explicit = config.sofficePath || env.DOCX_SOFFICE_PATH
  if (explicit) {
    const abs = path.resolve(String(explicit))
    if (!fs.existsSync(abs)) {
      throw new DocxError(`Configured sofficePath not found: ${abs}`, {
        code: "ELIBREOFFICE",
        hint: "Fix the sofficePath plugin option / DOCX_SOFFICE_PATH env var, or remove it to auto-detect LibreOffice.",
      })
    }
    return abs
  }
  const names = platform === "win32" ? ["soffice.exe", "soffice.com", "soffice"] : ["soffice", "libreoffice"]
  const onPath = findOnPath(names, env, platform)
  if (onPath) return onPath
  const candidates = []
  if (platform === "win32") {
    for (const root of [env.PROGRAMFILES, env["PROGRAMFILES(X86)"], env.LOCALAPPDATA].filter(Boolean)) {
      candidates.push(path.join(root, "LibreOffice", "program", "soffice.exe"), path.join(root, "LibreOffice", "program", "soffice.com"))
    }
  } else if (platform === "darwin") {
    candidates.push("/Applications/LibreOffice.app/Contents/MacOS/soffice", "/opt/homebrew/bin/soffice", "/usr/local/bin/soffice")
  } else {
    candidates.push("/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/lib/libreoffice/program/soffice", "/snap/bin/libreoffice", "/opt/libreoffice/program/soffice")
  }
  for (const candidate of candidates) {
    try {
      if (candidate && fs.existsSync(candidate)) return candidate
    } catch {
      // ignore
    }
  }
  return null
}

/**
 * Convert a Word document (.docx / .doc) to PDF with LibreOffice headless.
 * @param {{ inputPath: string, outputPath: string, sofficePath: string, timeoutMs?: number, signal?: AbortSignal }} options
 */
export async function convertWithLibreOffice(options) {
  const { inputPath, outputPath, sofficePath } = options
  const timeoutMs = options.timeoutMs ?? 180000
  const workDir = await fsp.mkdtemp(path.join(os.tmpdir(), `docx-lo-${crypto.randomBytes(4).toString("hex")}-`))
  const outDir = path.join(workDir, "out")
  const profileDir = path.join(workDir, "profile")
  await fsp.mkdir(outDir, { recursive: true })
  await fsp.mkdir(profileDir, { recursive: true })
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
      inputPath,
    ]
    const res = await runProcess(sofficePath, args, { timeoutMs, signal: options.signal })
    if (res.code !== 0 || res.timedOut) {
      const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800)
      throw new DocxError(
        res.timedOut
          ? `LibreOffice timed out after ${Math.round(timeoutMs / 1000)}s while converting "${path.basename(inputPath)}".`
          : `LibreOffice failed to convert "${path.basename(inputPath)}" to PDF (exit ${res.code}).${detail ? `\n${detail}` : ""}`,
        { code: "ELIBREOFFICE" },
      )
    }
    const expected = path.join(outDir, `${path.basename(inputPath).replace(/\.[^.]+$/, "")}.pdf`)
    let pdfPath = expected
    if (!fs.existsSync(pdfPath)) {
      const pdfs = (await fsp.readdir(outDir)).filter((f) => f.toLowerCase().endsWith(".pdf"))
      if (!pdfs.length) {
        const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800)
        throw new DocxError(`LibreOffice reported success but produced no PDF for "${path.basename(inputPath)}". ${detail}`, {
          code: "ELIBREOFFICE",
        })
      }
      pdfPath = path.join(outDir, pdfs[0])
    }
    const buffer = await fsp.readFile(pdfPath)
    await atomicWrite(outputPath, buffer)
    return { pdfPath: outputPath, renderer: "libreoffice", bytes: buffer.length }
  } finally {
    await fsp.rm(workDir, { recursive: true, force: true }).catch(() => {})
  }
}
