import { spawn } from "node:child_process"
import fs from "node:fs"
import path from "node:path"

/**
 * Run an external command without a shell, collecting stdout/stderr.
 * @returns {Promise<{ code: number, stdout: string, stderr: string, timedOut: boolean }>}
 */
export function runProcess(command, args, { timeoutMs = 120000, cwd, env, signal } = {}) {
  return new Promise((resolve) => {
    let child
    try {
      child = spawn(command, args, {
        cwd,
        env: env ? { ...process.env, ...env } : process.env,
        windowsHide: true,
        detached: false,
        shell: false,
        stdio: ["ignore", "pipe", "pipe"],
      })
    } catch (error) {
      resolve({ code: -1, stdout: "", stderr: error instanceof Error ? error.message : String(error), timedOut: false })
      return
    }
    let stdout = ""
    let stderr = ""
    let settled = false
    let timedOut = false
    const finish = (code) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      if (signal) signal.removeEventListener("abort", onAbort)
      resolve({ code, stdout, stderr, timedOut })
    }
    const kill = () => {
      try {
        child.kill("SIGKILL")
      } catch {
        // ignore
      }
    }
    const onAbort = () => {
      kill()
      finish(-1)
    }
    const timer = setTimeout(() => {
      timedOut = true
      kill()
      setTimeout(() => finish(-1), 1500)
    }, Math.max(1000, timeoutMs))
    if (signal) {
      if (signal.aborted) {
        onAbort()
        return
      }
      signal.addEventListener("abort", onAbort, { once: true })
    }
    child.stdout?.on("data", (d) => {
      stdout += String(d)
      if (stdout.length > 200000) stdout = stdout.slice(-100000)
    })
    child.stderr?.on("data", (d) => {
      stderr += String(d)
      if (stderr.length > 200000) stderr = stderr.slice(-100000)
    })
    child.on("error", (error) => {
      stderr += `\n${error instanceof Error ? error.message : String(error)}`
      finish(-1)
    })
    child.on("close", (code) => finish(code ?? -1))
  })
}

/** Locate an executable on PATH (with Windows PATHEXT support). */
export function findOnPath(names, env = process.env, platform = process.platform) {
  const pathDirs = (env.PATH || env.Path || "").split(platform === "win32" ? ";" : ":").filter(Boolean)
  const exts = platform === "win32" ? (env.PATHEXT || ".EXE;.CMD;.BAT;.COM").split(";").filter(Boolean) : [""]
  for (const dir of pathDirs) {
    for (const name of names) {
      const variants = platform === "win32" && !/\.[a-z0-9]+$/i.test(name) ? exts.map((e) => name + e.toLowerCase()) : [name]
      for (const variant of variants) {
        const full = joinPath(dir, variant)
        try {
          if (existsFile(full)) return full
        } catch {
          // ignore
        }
      }
    }
  }
  return null
}

function joinPath(dir, name) {
  return dir.endsWith("/") || dir.endsWith("\\") ? dir + name : `${dir}${path.sep}${name}`
}

function existsFile(file) {
  try {
    return fs.statSync(file).isFile()
  } catch {
    return false
  }
}
