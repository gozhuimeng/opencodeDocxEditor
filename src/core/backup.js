import fs from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import crypto from "node:crypto"

/** Resolve a user-supplied path against the project base directory. */
export function resolveUserPath(baseDir, input) {
  if (typeof input !== "string" || !input.trim()) throw new Error("A non-empty file path is required.")
  let value = input.trim()
  if (value === "~") value = os.homedir()
  else if (value.startsWith("~/") || value.startsWith("~\\")) value = path.join(os.homedir(), value.slice(2))
  return path.isAbsolute(value) ? path.normalize(value) : path.resolve(baseDir, value)
}

/** Path relative to baseDir (POSIX slashes) when inside it, otherwise absolute. */
export function displayPath(baseDir, absolutePath) {
  if (!baseDir) return absolutePath
  const rel = path.relative(baseDir, absolutePath)
  if (!rel || rel.startsWith("..") || path.isAbsolute(rel)) return absolutePath
  return rel.split(path.sep).join("/")
}

/** Convert a filesystem path to a file:// URL (handles Windows drive letters). */
export function toFileUrl(absolutePath) {
  let resolved = path.resolve(absolutePath).replace(/\\/g, "/")
  if (!resolved.startsWith("/")) resolved = `/${resolved}`
  return `file://${encodeURI(resolved).replace(/#/g, "%23").replace(/\?/g, "%3F")}`
}

/** Write a file atomically (temp file in the same directory + rename). */
export async function atomicWrite(filePath, data) {
  await fs.mkdir(path.dirname(filePath), { recursive: true })
  const tmp = path.join(
    path.dirname(filePath),
    `.${path.basename(filePath)}.tmp-${process.pid}-${crypto.randomBytes(4).toString("hex")}`,
  )
  try {
    await fs.writeFile(tmp, data)
    await fs.rename(tmp, filePath)
  } catch (error) {
    await fs.rm(tmp, { force: true }).catch(() => {})
    throw error
  }
}

/**
 * Save a document buffer to disk. When the target already exists, a `.bak`
 * copy of the previous version is kept next to it first.
 * @returns {Promise<{ backupPath: string | null }>}
 */
export async function writeDocxWithBackup(filePath, buffer) {
  let backupPath = null
  try {
    await fs.access(filePath)
    backupPath = `${filePath}.bak`
    await fs.copyFile(filePath, backupPath)
  } catch {
    backupPath = null
  }
  await atomicWrite(filePath, buffer)
  return { backupPath }
}

export async function fileExists(filePath) {
  try {
    await fs.access(filePath)
    return true
  } catch {
    return false
  }
}
