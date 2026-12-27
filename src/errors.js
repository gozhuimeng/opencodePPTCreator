export class DeckError extends Error {
  /**
   * @param {string} message
   * @param {{ code?: string, details?: unknown }} [options]
   */
  constructor(message, options = {}) {
    super(message)
    this.name = "DeckError"
    this.code = options.code ?? "DECK_ERROR"
    this.details = options.details
  }
}

export function isPlainObject(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value)
}

export function cloneJson(value) {
  return value === undefined ? undefined : JSON.parse(JSON.stringify(value))
}

export function isFiniteNumber(value) {
  return typeof value === "number" && Number.isFinite(value)
}

export function round3(value) {
  return Math.round(value * 1000) / 1000
}

export function isReservedWindowsName(name) {
  if (typeof name !== "string") return false
  // CON, PRN, AUX, NUL, COM1-9, LPT1-9 are reserved even with an extension, and trailing dots/spaces are stripped by Windows.
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i.test(name)) return true
  return name.endsWith(".") || name.endsWith(" ")
}

export function assertDeckName(name) {
  if (typeof name !== "string" || !/^[A-Za-z0-9][A-Za-z0-9_-]*$/.test(name)) {
    throw new DeckError(`Invalid deck name ${JSON.stringify(name)}: use letters, digits, "_" or "-" (no path separators)`, {
      code: "INVALID_DECK_NAME",
    })
  }
  if (isReservedWindowsName(name)) {
    throw new DeckError(`Invalid deck name ${JSON.stringify(name)}: this name is reserved on Windows; pick another deck name`, {
      code: "INVALID_DECK_NAME",
    })
  }
  return name
}
