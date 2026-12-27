import {
  CHART_TYPES,
  DEFAULT_THEME,
  ELEMENT_TYPES,
  HEX_RE,
  ID_RE,
  ROLE_RE,
  SLIDE_H,
  SLIDE_W,
  SPEC_VERSION,
} from "./constants.js"
import { cloneJson, DeckError, isFiniteNumber, isPlainObject, isReservedWindowsName } from "./errors.js"
import { isColorValue } from "./color.js"

const ELEMENT_TYPE_SET = new Set(ELEMENT_TYPES)
const CHART_TYPE_SET = new Set(CHART_TYPES)
const ALIGN_SET = new Set(["left", "center", "right"])
const VALIGN_SET = new Set(["top", "middle", "bottom"])

/** Keys that set_style is allowed to change, per element type. */
export const STYLE_KEYS = Object.freeze({
  text: ["fontSize", "bold", "italic", "underline", "color", "align", "valign", "bullet", "margin", "fontFace", "lineSpacing", "lineSpacingMultiple", "paraSpaceBefore", "paraSpaceAfter"],
  rect: ["fill", "line", "lineWidth", "transparency"],
  table: ["fontSize", "color", "fill", "headerFill", "headerColor"],
  chart: [
    "chartType",
    "seriesName",
    "showLegend",
    "showValue",
    "showPercent",
    "showCategoryName",
    "showSeriesName",
    "chartColors",
    "legendFontSize",
    "dataLabelFontSize",
    "legendColor",
    "dataLabelColor",
  ],
  image: ["alt"],
})

const COMMON_ELEMENT_KEYS = ["id", "type", "role", "x", "y", "w", "h"]
const TYPE_KEYS = {
  text: ["text", "fontSize", "bold", "italic", "underline", "color", "align", "valign", "bullet", "margin", "fontFace", "lineSpacing", "lineSpacingMultiple", "paraSpaceBefore", "paraSpaceAfter"],
  rect: ["fill", "line", "lineWidth", "transparency"],
  table: ["rows", "colW", "rowH", "fontSize", "color", "fill", "headerFill", "headerColor"],
  chart: [
    "chartType",
    "labels",
    "values",
    "seriesName",
    "showLegend",
    "showValue",
    "showPercent",
    "showCategoryName",
    "showSeriesName",
    "chartColors",
    "legendFontSize",
    "dataLabelFontSize",
    "legendColor",
    "dataLabelColor",
  ],
  image: ["path", "data", "alt"],
}
const ALLOWED_ELEMENT_KEYS = Object.fromEntries(
  ELEMENT_TYPES.map((type) => [type, new Set([...COMMON_ELEMENT_KEYS, ...TYPE_KEYS[type]])]),
)
const SLIDE_KEYS = new Set(["id", "notes", "background", "elements"])
const META_KEYS = new Set(["title", "author"])
const SPEC_KEYS = new Set(["version", "meta", "theme", "slides"])

export function createDeckSpec({ title = "Untitled deck", author = "" } = {}) {
  const spec = {
    version: SPEC_VERSION,
    meta: { title, author },
    theme: { ...DEFAULT_THEME },
    slides: [],
  }
  assertValidSpec(spec)
  return spec
}

/**
 * Merge defaults for omitted top-level fields. Does NOT repair invalid specs;
 * call validateSpec afterwards.
 */
export function normalizeSpec(input) {
  if (!isPlainObject(input)) return input
  const spec = cloneJson(input)
  if (spec.version === undefined) spec.version = SPEC_VERSION
  if (spec.meta === undefined) spec.meta = { title: "Untitled deck", author: "" }
  else if (isPlainObject(spec.meta)) spec.meta = { title: "Untitled deck", author: "", ...spec.meta }
  if (isPlainObject(spec.theme)) spec.theme = { ...DEFAULT_THEME, ...spec.theme }
  return spec
}

export function isSafeRelativePath(value) {
  if (typeof value !== "string" || value.length === 0) return false
  if (value.includes("\\") || value.startsWith("/") || /^[A-Za-z]:/.test(value)) return false
  return value.split("/").every((segment) => segment !== "" && segment !== "." && segment !== "..")
}

/**
 * Validate a normalized spec. Returns a list of human-readable errors (empty when valid).
 * @returns {string[]}
 */
export function validateSpec(spec) {
  const errors = []
  if (!isPlainObject(spec)) return ["spec must be an object"]

  for (const key of Object.keys(spec)) {
    if (!SPEC_KEYS.has(key)) errors.push(`spec: unknown property "${key}"`)
  }
  if (spec.version !== SPEC_VERSION) errors.push(`spec.version: must be ${SPEC_VERSION}`)

  if (!isPlainObject(spec.meta)) {
    errors.push("spec.meta: must be an object")
  } else {
    for (const key of Object.keys(spec.meta)) {
      if (!META_KEYS.has(key)) errors.push(`spec.meta: unknown property "${key}"`)
    }
    if (typeof spec.meta.title !== "string" || spec.meta.title.length === 0) errors.push("spec.meta.title: must be a non-empty string")
    if (typeof spec.meta.author !== "string") errors.push("spec.meta.author: must be a string")
  }

  const theme = {}
  if (!isPlainObject(spec.theme)) {
    errors.push("spec.theme: must be an object")
  } else {
    for (const [key, value] of Object.entries(spec.theme)) {
      if (!/^[A-Za-z][A-Za-z0-9_-]*$/.test(key)) {
        errors.push(`spec.theme.${key}: invalid token name`)
        continue
      }
      if (key === "font") {
        if (typeof value !== "string" || value.length === 0) errors.push("spec.theme.font: must be a non-empty font name")
        else theme.font = value
      } else if (typeof value !== "string" || !HEX_RE.test(value)) {
        errors.push(`spec.theme.${key}: must be a 6-digit hex color like "1E293B"`)
      } else {
        theme[key] = value
      }
    }
    for (const required of ["bg", "fg"]) {
      if (!(required in (spec.theme ?? {}))) errors.push(`spec.theme.${required}: required color token is missing`)
    }
  }

  if (!Array.isArray(spec.slides)) {
    errors.push("spec.slides: must be an array")
    return errors
  }

  const slideIds = new Map()
  const elementIds = new Map()
  spec.slides.forEach((slide, slideIndex) => {
    const slidePath = `slides[${slideIndex}]`
    if (!isPlainObject(slide)) {
      errors.push(`${slidePath}: must be an object`)
      return
    }
    for (const key of Object.keys(slide)) {
      if (!SLIDE_KEYS.has(key)) errors.push(`${slidePath}: unknown property "${key}"`)
    }
    if (typeof slide.id !== "string" || !ID_RE.test(slide.id)) errors.push(`${slidePath}.id: must match ${ID_RE}`)
    else if (isReservedWindowsName(slide.id)) {
      errors.push(`${slidePath}.id: "${slide.id}" is a reserved or trailing-dot file name on Windows; use another slide id (it is also used for snapshot file names)`)
    } else if (slideIds.has(slide.id)) errors.push(`${slidePath}.id: duplicate slide id "${slide.id}" (also at ${slideIds.get(slide.id)})`)
    else slideIds.set(slide.id, slidePath)

    if (slide.notes !== undefined && typeof slide.notes !== "string") errors.push(`${slidePath}.notes: must be a string`)
    if (slide.background !== undefined && !isColorValue(slide.background, theme)) {
      errors.push(`${slidePath}.background: must be 6-digit hex or a theme color token`)
    }
    if (!Array.isArray(slide.elements)) {
      errors.push(`${slidePath}.elements: must be an array`)
      return
    }
    slide.elements.forEach((element, elementIndex) => {
      validateElement(element, `${slidePath}.elements[${elementIndex}]`, errors, theme, elementIds)
    })
  })

  return errors
}

function validateElement(el, path, errors, theme, elementIds) {
  if (!isPlainObject(el)) {
    errors.push(`${path}: must be an object`)
    return
  }
  const allowed = ALLOWED_ELEMENT_KEYS[el.type]
  if (!ELEMENT_TYPE_SET.has(el.type)) {
    errors.push(`${path}.type: must be one of ${ELEMENT_TYPES.join(", ")}`)
    return
  }
  for (const key of Object.keys(el)) {
    if (!allowed.has(key)) errors.push(`${path}: unknown property "${key}" for type "${el.type}"`)
  }

  if (typeof el.id !== "string" || !ID_RE.test(el.id)) {
    errors.push(`${path}.id: must match ${ID_RE}`)
  } else if (elementIds.has(el.id)) {
    errors.push(`${path}.id: duplicate element id "${el.id}" (also at ${elementIds.get(el.id)})`)
  } else {
    elementIds.set(el.id, path)
  }
  if (el.role !== undefined && (typeof el.role !== "string" || !ROLE_RE.test(el.role))) {
    errors.push(`${path}.role: must match ${ROLE_RE}`)
  }

  const label = typeof el.id === "string" ? `[${el.id}]` : ""
  for (const key of ["x", "y", "w", "h"]) {
    if (!isFiniteNumber(el[key])) errors.push(`${path}.${key}${label}: must be a finite number (inches)`)
  }
  if (isFiniteNumber(el.w) && el.w <= 0) errors.push(`${path}.w${label}: must be > 0`)
  if (isFiniteNumber(el.h) && el.h <= 0) errors.push(`${path}.h${label}: must be > 0`)
  if (isFiniteNumber(el.x) && isFiniteNumber(el.w) && (el.x < -0.001 || el.x + el.w > SLIDE_W + 0.02)) {
    errors.push(`${path}${label}: x + w must stay within the ${SLIDE_W}in slide width (x=${el.x}, w=${el.w})`)
  }
  if (isFiniteNumber(el.y) && isFiniteNumber(el.h) && (el.y < -0.001 || el.y + el.h > SLIDE_H + 0.02)) {
    errors.push(`${path}${label}: y + h must stay within the ${SLIDE_H}in slide height (y=${el.y}, h=${el.h})`)
  }

  const checkColor = (key, value) => {
    if (value !== undefined && !isColorValue(value, theme)) {
      errors.push(`${path}.${key}${label}: must be 6-digit hex or a theme color token`)
    }
  }
  const checkBool = (key, value) => {
    if (value !== undefined && typeof value !== "boolean") errors.push(`${path}.${key}${label}: must be a boolean`)
  }
  const checkNumberRange = (key, value, min, max) => {
    if (value !== undefined && (!isFiniteNumber(value) || value < min || value > max)) {
      errors.push(`${path}.${key}${label}: must be a number between ${min} and ${max}`)
    }
  }

  if (el.type === "text") {
    const textOk =
      (typeof el.text === "string" && el.text.length > 0) ||
      (Array.isArray(el.text) && el.text.length > 0 && el.text.every((line) => typeof line === "string" && line.length > 0))
    if (!textOk) errors.push(`${path}.text${label}: must be a non-empty string or a non-empty array of non-empty strings`)
    checkNumberRange("fontSize", el.fontSize, 6, 144)
    checkNumberRange("margin", el.margin, 0, 1)
    checkNumberRange("lineSpacing", el.lineSpacing, 1, 400)
    checkNumberRange("lineSpacingMultiple", el.lineSpacingMultiple, 0.5, 5)
    checkNumberRange("paraSpaceBefore", el.paraSpaceBefore, 0, 200)
    checkNumberRange("paraSpaceAfter", el.paraSpaceAfter, 0, 200)
    if (el.lineSpacing !== undefined && el.lineSpacingMultiple !== undefined) {
      errors.push(`${path}${label}: use either lineSpacing (points) or lineSpacingMultiple (multiplier), not both`)
    }
    checkColor("color", el.color)
    checkBool("bold", el.bold)
    checkBool("italic", el.italic)
    checkBool("underline", el.underline)
    checkBool("bullet", el.bullet)
    if (el.align !== undefined && !ALIGN_SET.has(el.align)) errors.push(`${path}.align${label}: must be left, center or right`)
    if (el.valign !== undefined && !VALIGN_SET.has(el.valign)) errors.push(`${path}.valign${label}: must be top, middle or bottom`)
    if (el.fontFace !== undefined && (typeof el.fontFace !== "string" || el.fontFace.length === 0)) {
      errors.push(`${path}.fontFace${label}: must be a non-empty string`)
    }
  } else if (el.type === "rect") {
    checkColor("fill", el.fill)
    checkColor("line", el.line)
    checkNumberRange("lineWidth", el.lineWidth, 0, 20)
    checkNumberRange("transparency", el.transparency, 0, 100)
  } else if (el.type === "table") {
    validateTable(el, path, label, errors, theme, checkColor, checkNumberRange)
  } else if (el.type === "chart") {
    validateChart(el, path, label, errors, theme, checkColor, checkBool, checkNumberRange)
  } else if (el.type === "image") {
    const hasPath = el.path !== undefined
    const hasData = el.data !== undefined
    if (hasPath === hasData) errors.push(`${path}${label}: image needs exactly one of "path" or "data"`)
    if (hasPath && !isSafeRelativePath(el.path)) errors.push(`${path}.path${label}: must be a safe relative path inside the deck directory`)
    if (hasData && (typeof el.data !== "string" || !el.data.startsWith("data:image/"))) {
      errors.push(`${path}.data${label}: must be a data:image/... URI`)
    }
    if (el.alt !== undefined && typeof el.alt !== "string") errors.push(`${path}.alt${label}: must be a string`)
  }
}

function validateTable(el, path, label, errors, theme, checkColor, checkNumberRange) {
  const rows = el.rows
  if (!Array.isArray(rows) || rows.length === 0) {
    errors.push(`${path}.rows${label}: must be a non-empty array of rows`)
  } else {
    const cols = Array.isArray(rows[0]) ? rows[0].length : 0
    if (cols === 0) errors.push(`${path}.rows${label}: first row must be a non-empty array`)
    rows.forEach((row, rowIndex) => {
      if (!Array.isArray(row) || row.length !== cols) {
        errors.push(`${path}.rows[${rowIndex}]${label}: must be an array with ${cols} cells`)
        return
      }
      row.forEach((cell, cellIndex) => {
        if (!(typeof cell === "string" || isFiniteNumber(cell))) {
          errors.push(`${path}.rows[${rowIndex}][${cellIndex}]${label}: cell must be a string or number`)
        }
      })
    })
    if (el.colW !== undefined) {
      if (!Array.isArray(el.colW) || el.colW.length !== cols || !el.colW.every((v) => isFiniteNumber(v) && v > 0)) {
        errors.push(`${path}.colW${label}: must be an array of ${cols} positive numbers`)
      } else if (isFiniteNumber(el.w)) {
        const sum = el.colW.reduce((total, value) => total + value, 0)
        if (Math.abs(sum - el.w) > 0.26) {
          errors.push(`${path}.colW${label}: columns sum to ${sum.toFixed(2)}in but w is ${el.w}in (keep the sum within 0.25in of w)`)
        }
      }
    }
    if (Array.isArray(el.rowH)) {
      if (el.rowH.length !== rows.length || !el.rowH.every((v) => isFiniteNumber(v) && v > 0)) {
        errors.push(`${path}.rowH${label}: must be an array of ${rows.length} positive numbers`)
      }
    } else if (el.rowH !== undefined) {
      checkNumberRange("rowH", el.rowH, 0.05, 5)
    }
  }
  checkNumberRange("fontSize", el.fontSize, 6, 72)
  checkColor("color", el.color)
  checkColor("fill", el.fill)
  checkColor("headerFill", el.headerFill)
  checkColor("headerColor", el.headerColor)
}

function validateChart(el, path, label, errors, theme, checkColor, checkBool, checkNumberRange) {
  if (!CHART_TYPE_SET.has(el.chartType)) errors.push(`${path}.chartType${label}: must be one of ${CHART_TYPES.join(", ")}`)
  const labelsOk = Array.isArray(el.labels) && el.labels.length > 0 && el.labels.every((v) => typeof v === "string" || isFiniteNumber(v))
  const valuesOk = Array.isArray(el.values) && el.values.length > 0 && el.values.every(isFiniteNumber)
  if (!labelsOk) errors.push(`${path}.labels${label}: must be a non-empty array of strings or numbers`)
  if (!valuesOk) errors.push(`${path}.values${label}: must be a non-empty array of finite numbers`)
  if (labelsOk && valuesOk && el.labels.length !== el.values.length) {
    errors.push(`${path}${label}: labels and values must have the same length (${el.labels.length} vs ${el.values.length})`)
  }
  if (el.seriesName !== undefined && (typeof el.seriesName !== "string" || el.seriesName.length === 0)) {
    errors.push(`${path}.seriesName${label}: must be a non-empty string`)
  }
  checkBool("showLegend", el.showLegend)
  checkBool("showValue", el.showValue)
  checkBool("showPercent", el.showPercent)
  checkBool("showCategoryName", el.showCategoryName)
  checkBool("showSeriesName", el.showSeriesName)
  checkNumberRange("legendFontSize", el.legendFontSize, 6, 72)
  checkNumberRange("dataLabelFontSize", el.dataLabelFontSize, 6, 72)
  checkColor("legendColor", el.legendColor)
  checkColor("dataLabelColor", el.dataLabelColor)
  if (el.chartColors !== undefined) {
    if (!Array.isArray(el.chartColors) || el.chartColors.length === 0 || el.chartColors.length > 8) {
      errors.push(`${path}.chartColors${label}: must be an array of 1-8 colors`)
    } else {
      el.chartColors.forEach((c, i) => {
        if (!isColorValue(c, theme)) errors.push(`${path}.chartColors[${i}]${label}: must be 6-digit hex or a theme color token`)
      })
    }
  }
}

export function assertValidSpec(spec) {
  const errors = validateSpec(spec)
  if (errors.length > 0) {
    throw new DeckError(`Invalid deck spec:\n- ${errors.join("\n- ")}`, { code: "INVALID_SPEC", details: { errors } })
  }
  return spec
}
