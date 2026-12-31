import fs from "node:fs"
import fsp from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import crypto from "node:crypto"
import { DocxError } from "../../errors.js"
import { runProcess, findOnPath } from "./process.js"

let cachedAvailability = null // { key, value, expiresAt: number | null }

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

/**
 * Interpret a finished (or timed out) Word COM availability probe.
 * A cold-started Word can take tens of seconds; if it already printed `OK <version>`
 * we treat Word as available even when the process was slow to exit (e.g. Quit hangs).
 * @param {{ code?: number, stdout?: string, stderr?: string, timedOut?: boolean }} res
 * @param {number} [timeoutMs]
 */
export function interpretWordProbe(res, timeoutMs = 0) {
  const stdout = String(res?.stdout ?? "").trim()
  const stderr = String(res?.stderr ?? "").trim()
  const okMatch = /(?:^|\n)\s*OK\s+(\S+)/.exec(stdout)
  if (okMatch) return { available: true, version: okMatch[1] }
  if (res?.timedOut) {
    const seconds = timeoutMs > 0 ? ` after ${Math.round(timeoutMs / 1000)}s` : ""
    return { available: false, transient: true, reason: `Word COM probe timed out${seconds}` }
  }
  const errMatch = /(?:^|\n)\s*ERR\s+([\s\S]*)$/.exec(stdout)
  if (errMatch) {
    const reason = errMatch[1].trim().replace(/\s+/g, " ")
    return { available: false, reason: (reason || "Word COM unavailable").slice(0, 300) }
  }
  const detail = (stderr || stdout).replace(/\s+/g, " ").slice(0, 300)
  return { available: false, reason: detail || `PowerShell exit ${res?.code ?? "unknown"}` }
}

/** Check whether desktop Microsoft Word COM automation is usable (Windows only). */
export async function isWordComAvailable(config = {}, env = process.env, platform = process.platform) {
  if (platform !== "win32") return { available: false, reason: "not-windows" }
  if (config.disableWordCom === true) return { available: false, reason: "disabled" }
  const key = `${platform}:${env.SystemRoot || ""}`
  const now = Date.now()
  if (
    cachedAvailability &&
    cachedAvailability.key === key &&
    (cachedAvailability.expiresAt === null || now < cachedAvailability.expiresAt)
  ) {
    return cachedAvailability.value
  }
  const ps = findPowerShell(env, platform)
  const probeTimeoutMs = Number(config.timeoutMs) > 0 ? Math.max(60000, Number(config.timeoutMs)) : 120000
  if (!ps) {
    const value = { available: false, reason: "PowerShell was not found (needed to automate Microsoft Word)" }
    cachedAvailability = { key, value, expiresAt: now + 60000 }
    return value
  }
  // Print OK before Quit so a slow shutdown never loses the probe result.
  const script =
    "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; $ErrorActionPreference='Stop'; " +
    "try { $w = New-Object -ComObject Word.Application; $v = $w.Version; [Console]::Out.Write('OK ' + $v); " +
    "try { $w.Quit() } catch {} } catch { [Console]::Out.Write('ERR ' + $_.Exception.Message); exit 1 }"
  const res = await runProcess(
    ps,
    ["-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-Command", script],
    { timeoutMs: probeTimeoutMs, env },
  )
  const parsed = interpretWordProbe(res, probeTimeoutMs)
  const value = { ...parsed, powershell: ps }
  if (parsed.available) {
    // A successful probe stays valid for the lifetime of the process.
    cachedAvailability = { key, value, expiresAt: null }
  } else if (parsed.transient || !String((res.stdout || "") + (res.stderr || "")).trim()) {
    // Timeouts and silent failures are transient (cold start, antivirus, ...): never cache them.
    cachedAvailability = null
  } else {
    // Definite failures (e.g. Word not installed) are cached briefly so repeated calls stay fast.
    cachedAvailability = { key, value, expiresAt: now + 60000 }
  }
  return value
}

/**
 * Export a Word document to PDF by driving the installed Microsoft Word via COM (Windows only).
 * @param {{ inputPath: string, outputPath: string, timeoutMs?: number, signal?: AbortSignal }} options
 */
export async function convertWithWordCom(options) {
  const { inputPath, outputPath } = options
  const timeoutMs = options.timeoutMs ?? 180000
  const availability = await isWordComAvailable({ timeoutMs: options.timeoutMs }, process.env, process.platform)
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
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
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
        "-WindowStyle",
        "Hidden",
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
