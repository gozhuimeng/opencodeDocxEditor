export class DocxError extends Error {
  /**
   * @param {string} message
   * @param {{ code?: string, hint?: string, cause?: unknown }} [options]
   */
  constructor(message, options = {}) {
    super(message)
    this.name = "DocxError"
    this.code = options.code ?? "EDOCX"
    if (options.hint) this.hint = options.hint
    if (options.cause) this.cause = options.cause
  }
}

export function errorMessage(error) {
  if (error instanceof DocxError) {
    return error.hint ? `${error.message}\nHint: ${error.hint}` : error.message
  }
  return error instanceof Error ? error.message : String(error)
}
