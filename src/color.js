import { HEX_RE } from "./constants.js"

/** A color value is either a 6-digit hex string or a theme token name (e.g. "accent"). */
export function isColorValue(value, theme) {
  if (typeof value !== "string") return false
  if (HEX_RE.test(value)) return true
  return Object.prototype.hasOwnProperty.call(theme, value) && value !== "font" && typeof theme[value] === "string" && HEX_RE.test(theme[value])
}

/**
 * Resolve a color token or hex string to a 6-digit hex string for PptxGenJS.
 * @param {string} value
 * @param {Record<string, string>} theme
 * @returns {string}
 */
export function resolveColor(value, theme) {
  if (typeof value !== "string") throw new Error(`color value must be a string, got ${typeof value}`)
  if (HEX_RE.test(value)) return value.toUpperCase()
  const resolved = theme[value]
  if (typeof resolved === "string" && HEX_RE.test(resolved)) return resolved.toUpperCase()
  throw new Error(`unknown color ${JSON.stringify(value)}: expected 6-digit hex or a theme color token`)
}
