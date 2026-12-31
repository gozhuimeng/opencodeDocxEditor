import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import { DocxError } from "../../errors.js"

/** Playwright's per-user browser cache directory for this platform. */
export function getBrowserCacheRoot({ platform = process.platform, env = process.env, homedir = os.homedir() } = {}) {
  if (env.PLAYWRIGHT_BROWSERS_PATH) return env.PLAYWRIGHT_BROWSERS_PATH
  if (platform === "win32") {
    const localAppData = env.LOCALAPPDATA || path.join(env.USERPROFILE || homedir, "AppData", "Local")
    return path.join(localAppData, "ms-playwright")
  }
  if (platform === "darwin") return path.join(homedir, "Library", "Caches", "ms-playwright")
  return path.join(homedir, ".cache", "ms-playwright")
}

function findFileInDir(dir, baseNames, maxDepth = 3) {
  const queue = [{ dir, depth: 0 }]
  while (queue.length) {
    const { dir: current, depth } = queue.shift()
    let entries
    try {
      entries = fs.readdirSync(current, { withFileTypes: true })
    } catch {
      continue
    }
    for (const entry of entries) {
      const full = path.join(current, entry.name)
      if (entry.isFile() && baseNames.includes(entry.name)) return full
      if (entry.isDirectory() && depth < maxDepth) queue.push({ dir: full, depth: depth + 1 })
    }
  }
  return null
}

export function executableNamesForPlatform(platform = process.platform) {
  const isWin = platform === "win32"
  return {
    shell: isWin ? ["chrome-headless-shell.exe", "headless_shell.exe"] : ["chrome-headless-shell"],
    chromium: isWin ? ["chrome.exe", "chromium.exe"] : ["chrome", "chromium"],
  }
}

function resolvePlaywrightCache(env = process.env) {
  const root = getBrowserCacheRoot({ env })
  if (!fs.existsSync(root)) return null
  const names = executableNamesForPlatform()
  const found = []
  let entries
  try {
    entries = fs.readdirSync(root, { withFileTypes: true })
  } catch {
    return null
  }
  for (const entry of entries) {
    if (!entry.isDirectory()) continue
    const m = /^(chromium_headless_shell|chromium)-(\d+)$/.exec(entry.name)
    if (!m) continue
    const kind = m[1] === "chromium_headless_shell" ? "headless-shell" : "chromium"
    const dir = path.join(root, entry.name)
    const file = findFileInDir(dir, kind === "headless-shell" ? names.shell : names.chromium)
    if (file) found.push({ executablePath: file, kind, revision: m[2], source: `playwright-cache:${root}` })
  }
  if (!found.length) return null
  found.sort((a, b) => {
    if (a.kind !== b.kind) return a.kind === "headless-shell" ? -1 : 1
    return Number(b.revision) - Number(a.revision)
  })
  return found[0]
}

function systemBrowserCandidates({ platform = process.platform, env = process.env } = {}) {
  const out = []
  if (platform === "win32") {
    const roots = [env.PROGRAMFILES, env["PROGRAMFILES(X86)"], env.LOCALAPPDATA].filter(Boolean)
    for (const root of roots) {
      out.push(
        path.join(root, "Google", "Chrome", "Application", "chrome.exe"),
        path.join(root, "Microsoft", "Edge", "Application", "msedge.exe"),
        path.join(root, "Chromium", "Application", "chrome.exe"),
      )
    }
  } else if (platform === "darwin") {
    out.push(
      "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
      "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
      "/Applications/Chromium.app/Contents/MacOS/Chromium",
      "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    )
  } else {
    const pathDirs = (env.PATH || "").split(path.delimiter).filter(Boolean)
    const names = ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge", "microsoft-edge-stable", "brave-browser"]
    for (const dir of pathDirs) for (const name of names) out.push(path.join(dir, name))
    out.push("/snap/bin/chromium", "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser")
  }
  return out
}

/**
 * Resolve a Chromium executable for the headless-html renderer.
 * Order: explicit config/env -> Playwright browser cache -> system browser.
 * @param {{ browserPath?: string }} [config]
 * @returns {{ executablePath: string, kind: string, source: string }}
 */
export function resolveBrowserExecutable(config = {}, env = process.env) {
  const explicit = config.browserPath || env.DOCX_BROWSER_EXECUTABLE || env.HBT_EXECUTABLE
  if (explicit) {
    const abs = path.resolve(String(explicit))
    if (!fs.existsSync(abs)) {
      throw new DocxError(`Configured browser executable not found: ${abs}`, { code: "EBROWSER", hint: "Fix browserPath / DOCX_BROWSER_EXECUTABLE or remove it to auto-detect." })
    }
    return { executablePath: abs, kind: "explicit", source: "config/env" }
  }
  const cached = resolvePlaywrightCache(env)
  if (cached) return cached
  for (const candidate of systemBrowserCandidates({ env })) {
    try {
      if (candidate && fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
        return { executablePath: candidate, kind: "system", source: "system-install" }
      }
    } catch {
      // ignore
    }
  }
  throw new DocxError("No Chromium/Chrome/Edge executable found for the headless-html renderer.", {
    code: "EBROWSER",
    hint:
      "Install one with: npx playwright install chromium --only-shell  (it is reused from the shared Playwright cache), " +
      "or install Chrome/Edge, or set the plugin option browserPath / env DOCX_BROWSER_EXECUTABLE.",
  })
}

/** True when a browser can be resolved (does not throw). */
export function hasBrowser(config = {}, env = process.env) {
  try {
    resolveBrowserExecutable(config, env)
    return true
  } catch {
    return false
  }
}
