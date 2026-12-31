import fs from "node:fs"
import fsp from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import crypto from "node:crypto"
import { DocxError } from "../../errors.js"
import { runProcess, findOnPath } from "./process.js"

let cachedAvailability = null

function findPowerShell(env = process.env, platform = process.platform) {
  if (platform !== "win32") return null
  const systemRoot = env.SystemRoot || env.WINDIR || "C:\\Windows"
  const builtin = path.join(systemRoot, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
  try {
    if (fs.existsSync(builtin)) return builtin
  } catch {
    // ignore
  }
  return findOnPath(["powershell.exe", "pwsh.exe", "powershell", "pwsh"], env, platform)
}

/** Check whether desktop Microsoft Word COM automation is usable (Windows only). */
export async function isWordComAvailable(config = {}, env = process.env, platform = process.platform) {
  if (platform !== "win32") return { available: false, reason: "not-windows" }
  if (config.disableWordCom === true) return { available: false, reason: "disabled" }
  const key = `${platform}:${env.SystemRoot || ""}`
  if (cachedAvailability && cachedAvailability.key === key) return cachedAvailability.value
  const ps = findPowerShell(env, platform)
  if (!ps) {
    const value = { available: false, reason: "no-powershell" }
    cachedAvailability = { key, value }
    return value
  }
  const script =
    "$ErrorActionPreference='Stop'; try { $w = New-Object -ComObject Word.Application; $v = $w.Version; $w.Quit(); " +
    "[Console]::Out.Write('OK ' + $v) } catch { [Console]::Out.Write('ERR ' + $_.Exception.Message); exit 1 }"
  const res = await runProcess(ps, ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script], {
    timeoutMs: 45000,
    env,
  })
  const ok = res.code === 0 && /^OK\s/.test(res.stdout.trim())
  const value = ok
    ? { available: true, version: res.stdout.trim().slice(3), powershell: ps }
    : { available: false, reason: (res.stdout + res.stderr).trim().slice(0, 300) || "word-not-installed", powershell: ps }
  cachedAvailability = { key, value }
  return value
}

/**
 * Export a Word document to PDF by driving the installed Microsoft Word via COM (Windows only).
 * @param {{ inputPath: string, outputPath: string, timeoutMs?: number, signal?: AbortSignal }} options
 */
export async function convertWithWordCom(options) {
  const { inputPath, outputPath } = options
  const timeoutMs = options.timeoutMs ?? 180000
  const availability = await isWordComAvailable({}, process.env, process.platform)
  if (!availability.available) {
    throw new DocxError(`Microsoft Word COM automation is unavailable (${availability.reason || "unknown reason"}).`, {
      code: "EWORDCOM",
    })
  }
  const workDir = await fsp.mkdtemp(path.join(os.tmpdir(), `docx-word-${crypto.randomBytes(4).toString("hex")}-`))
  const scriptPath = path.join(workDir, "export-pdf.ps1")
  const script = `param(
  [Parameter(Mandatory = $true)][string]$InputPath,
  [Parameter(Mandatory = $true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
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
`
  try {
    await fsp.writeFile(scriptPath, script, "utf8")
    const res = await runProcess(
      availability.powershell,
      [
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        scriptPath,
        "-InputPath",
        inputPath,
        "-OutputPath",
        outputPath,
      ],
      { timeoutMs, signal: options.signal },
    )
    if (res.code !== 0 || res.timedOut) {
      const detail = [res.stderr, res.stdout].filter(Boolean).join("\n").trim().slice(0, 800)
      throw new DocxError(
        res.timedOut
          ? `Microsoft Word timed out after ${Math.round(timeoutMs / 1000)}s while exporting "${path.basename(inputPath)}".`
          : `Microsoft Word failed to export "${path.basename(inputPath)}" to PDF (exit ${res.code}).${detail ? `\n${detail}` : ""}`,
        { code: "EWORDCOM" },
      )
    }
    let stat
    try {
      stat = await fsp.stat(outputPath)
    } catch {
      throw new DocxError(`Microsoft Word reported success but did not create "${outputPath}".`, { code: "EWORDCOM" })
    }
    return { pdfPath: outputPath, renderer: "word-com", bytes: stat.size }
  } finally {
    await fsp.rm(workDir, { recursive: true, force: true }).catch(() => {})
  }
}
