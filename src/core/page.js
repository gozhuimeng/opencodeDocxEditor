import { ORDER, PAGE_SIZES } from "../constants.js"
import { DocxError } from "../errors.js"
import { attr, ensureChild, firstChild, insertOrdered } from "./xml.js"

export const TWIPS_PER_CM = 1440 / 2.54
export const EMU_PER_CM = 360000
export const EMU_PER_TWIP = 635

export function cmToTwips(cm) {
  return Math.round(cm * TWIPS_PER_CM)
}

export function twipsToCm(twips) {
  return Math.round((twips / TWIPS_PER_CM) * 100) / 100
}

export function cmToEmu(cm) {
  return Math.round(cm * EMU_PER_CM)
}

export function emuToCm(emu) {
  return Math.round((emu / EMU_PER_CM) * 100) / 100
}

export function twipsToEmu(twips) {
  return Math.round(twips * EMU_PER_TWIP)
}

export function ptToTwips(pt) {
  return Math.round(pt * 20)
}

/**
 * Parse a length into twips. Numbers use `defaultUnit` (default cm).
 * Strings accept cm, mm, in, pt, px (96dpi), twips, emu.
 * @param {number | string} value
 * @param {"cm" | "pt" | "twips" | "emu" | "mm" | "in" | "px"} [defaultUnit]
 * @returns {number}
 */
export function parseLengthToTwips(value, defaultUnit = "cm") {
  if (typeof value === "number" && Number.isFinite(value)) {
    return convertToTwips(value, defaultUnit)
  }
  if (typeof value !== "string") {
    throw new DocxError(`Invalid length: ${String(value)}`, { code: "EUNIT" })
  }
  const m = /^(-?\d+(?:\.\d+)?)\s*(cm|mm|in|inch|pt|px|emu|twips?|twip)?$/i.exec(value.trim())
  if (!m) throw new DocxError(`Invalid length "${value}". Use a number (cm) or strings like "2.5cm", "1in", "12pt".`, { code: "EUNIT" })
  const unit = (m[2] || defaultUnit).toLowerCase()
  const normalized = unit === "inch" ? "in" : unit === "twip" ? "twips" : unit
  return convertToTwips(Number(m[1]), normalized)
}

function convertToTwips(value, unit) {
  switch (unit) {
    case "cm":
      return Math.round(value * TWIPS_PER_CM)
    case "mm":
      return Math.round((value / 10) * TWIPS_PER_CM)
    case "in":
      return Math.round(value * 1440)
    case "pt":
      return Math.round(value * 20)
    case "px":
      return Math.round(value * 15)
    case "twips":
      return Math.round(value)
    case "emu":
      return Math.round(value / EMU_PER_TWIP)
    default:
      throw new DocxError(`Unknown unit "${unit}"`, { code: "EUNIT" })
  }
}

/**
 * Parse a length into cm (numbers are cm).
 * @param {number | string} value
 * @param {"cm" | "pt" | "twips" | "emu" | "mm" | "in" | "px"} [defaultUnit]
 */
export function parseLengthToCm(value, defaultUnit = "cm") {
  return twipsToCm(parseLengthToTwips(value, defaultUnit))
}

export function resolvePageSize(size) {
  if (typeof size === "string") {
    const key = Object.keys(PAGE_SIZES).find((k) => k.toLowerCase() === size.toLowerCase())
    if (!key) {
      throw new DocxError(`Unknown page size "${size}". Supported: ${Object.keys(PAGE_SIZES).join(", ")} or {width,height}.`, {
        code: "EPAGE",
      })
    }
    return { name: key, width: PAGE_SIZES[key][0], height: PAGE_SIZES[key][1] }
  }
  if (size && typeof size === "object") {
    if (size.width === undefined || size.height === undefined) {
      throw new DocxError("Custom page size needs both width and height (e.g. {width: 21, height: 29.7} in cm).", {
        code: "EPAGE",
      })
    }
    return {
      name: null,
      width: parseLengthToTwips(size.width, "cm"),
      height: parseLengthToTwips(size.height, "cm"),
    }
  }
  throw new DocxError("page.size must be a size name (A4, A3, A5, B4, B5, Letter, Legal) or {width,height}.", {
    code: "EPAGE",
  })
}

export function getPageSizeTwips(sectPr) {
  const pgSz = firstChild(sectPr, "w:pgSz")
  if (!pgSz) return null
  const w = Number(attr(pgSz, "w:w") ?? 0)
  const h = Number(attr(pgSz, "w:h") ?? 0)
  if (!w || !h) return null
  return { w, h, orient: attr(pgSz, "w:orient") || (w > h ? "landscape" : "portrait") }
}

export function matchPageSizeName(w, h) {
  const min = Math.min(w, h)
  const max = Math.max(w, h)
  for (const [name, [pw, ph]] of Object.entries(PAGE_SIZES)) {
    if (Math.abs(pw - min) <= 30 && Math.abs(ph - max) <= 30) return name
  }
  return null
}

/**
 * Apply page setup options to a w:sectPr element in place.
 * @param {Document} doc
 * @param {Element} sectPr
 * @param {{ size?: string | {width?: number|string, height?: number|string}, orientation?: "portrait"|"landscape", margins?: Record<string, number|string> }} [opts]
 */
export function applyPageSetupToSectPr(doc, sectPr, opts = {}) {
  const current = getPageSizeTwips(sectPr)
  const hasSize = opts.size !== undefined && opts.size !== null
  let baseW = current?.w ?? PAGE_SIZES.A4[0]
  let baseH = current?.h ?? PAGE_SIZES.A4[1]
  let currentOrient = current?.orient ?? "portrait"

  // Normalise current dimensions to portrait orientation for rotation logic.
  if (current && currentOrient === "landscape") {
    const tmp = baseW
    baseW = baseH
    baseH = tmp
  }

  let orient = opts.orientation ?? null
  if (hasSize) {
    const resolved = resolvePageSize(opts.size)
    baseW = resolved.width
    baseH = resolved.height
    if (!orient && typeof opts.size === "object") {
      // Custom dimensions are used verbatim unless orientation is requested.
      orient = baseW > baseH ? "landscape" : "portrait"
      if (orient === "landscape") {
        const tmp = baseW
        baseW = baseH
        baseH = tmp
      }
    }
  }
  if (!orient) orient = hasSize ? "portrait" : currentOrient

  const pgSz = ensureChild(sectPr, "w:pgSz", ORDER.sectPr)
  const finalW = orient === "landscape" ? baseH : baseW
  const finalH = orient === "landscape" ? baseW : baseH
  pgSz.setAttribute("w:w", String(finalW))
  pgSz.setAttribute("w:h", String(finalH))
  if (orient === "landscape") pgSz.setAttribute("w:orient", "landscape")
  else pgSz.removeAttribute("w:orient")

  if (opts.margins && typeof opts.margins === "object") {
    const pgMar = ensureChild(sectPr, "w:pgMar", ORDER.sectPr)
    const defaults = { top: 1440, right: 1800, bottom: 1440, left: 1800, header: 851, footer: 992, gutter: 0 }
    for (const key of Object.keys(defaults)) {
      if (pgMar.hasAttribute(`w:${key}`)) defaults[key] = Number(pgMar.getAttribute(`w:${key}`))
    }
    for (const [key, raw] of Object.entries(opts.margins)) {
      if (!(key in defaults) || raw === undefined || raw === null) continue
      defaults[key] = key === "gutter" ? parseLengthToTwips(raw, "cm") : parseLengthToTwips(raw, "cm")
    }
    for (const [key, value] of Object.entries(defaults)) {
      pgMar.setAttribute(`w:${key}`, String(Math.round(value)))
    }
  }
  // Ensure single-column default exists (placed in schema order).
  let cols = firstChild(sectPr, "w:cols")
  if (!cols) {
    cols = doc.createElement("w:cols")
    insertOrdered(sectPr, cols, ORDER.sectPr)
  }
  if (!cols.hasAttribute("w:space")) cols.setAttribute("w:space", "425")

  return sectPr
}

/**
 * Read page setup from a sectPr into human-readable values (cm).
 */
export function readPageSetup(sectPr) {
  if (!sectPr) return null
  const size = getPageSizeTwips(sectPr)
  const pgMar = firstChild(sectPr, "w:pgMar")
  const margins = pgMar
    ? {
        top: twipsToCm(Number(attr(pgMar, "w:top") ?? 1440)),
        right: twipsToCm(Number(attr(pgMar, "w:right") ?? 1800)),
        bottom: twipsToCm(Number(attr(pgMar, "w:bottom") ?? 1440)),
        left: twipsToCm(Number(attr(pgMar, "w:left") ?? 1800)),
        header: twipsToCm(Number(attr(pgMar, "w:header") ?? 851)),
        footer: twipsToCm(Number(attr(pgMar, "w:footer") ?? 992)),
        gutter: twipsToCm(Number(attr(pgMar, "w:gutter") ?? 0)),
      }
    : null
  const cols = firstChild(sectPr, "w:cols")
  const typeEl = firstChild(sectPr, "w:type")
  const pgNumType = firstChild(sectPr, "w:pgNumType")
  const startAttr = pgNumType ? attr(pgNumType, "w:start") : null
  return {
    size: size
      ? {
          name: matchPageSizeName(size.w, size.h),
          widthCm: twipsToCm(size.w),
          heightCm: twipsToCm(size.h),
          orientation: size.orient,
        }
      : null,
    margins,
    columns: cols ? Number(attr(cols, "w:num") ?? 1) : 1,
    breakType: attr(typeEl, "w:val") ?? "nextPage",
    titlePage: Boolean(firstChild(sectPr, "w:titlePg")),
    pageNumbering: {
      explicit: Boolean(pgNumType),
      format: pgNumType ? attr(pgNumType, "w:fmt") ?? "decimal" : "decimal",
      start: startAttr !== null && startAttr !== undefined && startAttr !== "" ? Number(startAttr) : null,
    },
  }
}

export const PAGE_NUMBER_FORMATS = [
  "decimal", "decimalZero", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter",
  "ordinal", "cardinalText", "ordinalText", "hex", "chicago", "ideographDigital",
  "japaneseCounting", "aiueo", "iroha", "decimalFullWidth", "decimalHalfWidth",
  "japaneseLegal", "japaneseDigitalTenThousand", "decimalEnclosedCircle", "decimalFullWidth2",
  "aiueoFullWidth", "irohaFullWidth", "bullet", "ganada", "chosung",
  "decimalEnclosedFullstop", "decimalEnclosedParen", "decimalEnclosedCircleChinese",
  "ideographEnclosedCircle", "ideographTraditional", "ideographZodiac",
  "ideographZodiacTraditional", "taiwaneseCounting", "ideographLegalTraditional",
  "taiwaneseCountingThousand", "taiwaneseDigital", "chineseCounting",
  "chineseLegalSimplified", "chineseCountingThousand", "koreanDigital", "koreanCounting",
  "koreanLegal", "koreanDigital2", "vietnameseCounting", "russianLower", "russianUpper",
  "none", "numberInDash", "hebrew1", "hebrew2", "arabicAlpha", "arabicAbjad",
  "hindiVowels", "hindiConsonants", "hindiNumbers", "hindiCounting", "thaiLetters",
  "thaiNumbers", "thaiCounting", "bahtText", "dollarText",
]
const PAGE_NUMBER_FORMAT_SET = new Set(PAGE_NUMBER_FORMATS)

/**
 * Apply page-numbering options to a w:sectPr element in place.
 * @param {Document} doc
 * @param {Element} sectPr
 * @param {{ start?: number | null, format?: string | null, clear?: boolean }} opts
 */
export function applyPageNumberingToSectPr(doc, sectPr, opts = {}) {
  const existing = firstChild(sectPr, "w:pgNumType")
  if (opts.clear === true) {
    if (existing) sectPr.removeChild(existing)
    return sectPr
  }
  const hasStart = opts.start !== undefined
  const hasFormat = opts.format !== undefined
  if (!hasStart && !hasFormat) {
    throw new DocxError("Page numbering options need start, format or clear=true.", { code: "EARGS" })
  }
  let start = null
  if (hasStart && opts.start !== null) {
    const n = Number(opts.start)
    if (!Number.isInteger(n) || n < 0 || n > 32767) {
      throw new DocxError(`Invalid page number start "${opts.start}". Use an integer between 0 and 32767 (or null to remove it).`, {
        code: "EARGS",
      })
    }
    start = n
  }
  let format = null
  if (hasFormat && opts.format !== null) {
    const fmt = String(opts.format)
    if (!PAGE_NUMBER_FORMAT_SET.has(fmt)) {
      throw new DocxError(
        `Invalid page number format "${fmt}". Common values: decimal, lowerRoman, upperRoman, lowerLetter, upperLetter, chineseCounting, chineseCountingThousand.`,
        { code: "EARGS" },
      )
    }
    format = fmt
  }
  if (!existing && start === null && format === null) return sectPr
  const pgNumType = existing ?? insertOrdered(sectPr, doc.createElement("w:pgNumType"), ORDER.sectPr)
  if (hasStart) {
    if (start === null) pgNumType.removeAttribute("w:start")
    else pgNumType.setAttribute("w:start", String(start))
  }
  if (hasFormat) {
    if (format === null) pgNumType.removeAttribute("w:fmt")
    else pgNumType.setAttribute("w:fmt", format)
  }
  if (pgNumType.attributes.length === 0) sectPr.removeChild(pgNumType)
  return sectPr
}

/** Usable content width of a section in twips. */
export function getContentWidthTwips(sectPr) {
  const size = getPageSizeTwips(sectPr)
  const pgMar = sectPr ? firstChild(sectPr, "w:pgMar") : null
  const width = size?.w ?? PAGE_SIZES.A4[0]
  const left = Number(attr(pgMar, "w:left") ?? 1800)
  const right = Number(attr(pgMar, "w:right") ?? 1800)
  const gutter = Number(attr(pgMar, "w:gutter") ?? 0)
  return Math.max(2000, width - left - right - gutter)
}

export function getContentHeightTwips(sectPr) {
  const size = getPageSizeTwips(sectPr)
  const pgMar = sectPr ? firstChild(sectPr, "w:pgMar") : null
  const height = size?.h ?? PAGE_SIZES.A4[1]
  const top = Number(attr(pgMar, "w:top") ?? 1440)
  const bottom = Number(attr(pgMar, "w:bottom") ?? 1440)
  return Math.max(2000, height - top - bottom)
}
