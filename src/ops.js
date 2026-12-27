import { HEX_RE, ID_RE } from "./constants.js"
import { cloneJson, DeckError, isFiniteNumber, isPlainObject } from "./errors.js"
import { assertValidSpec, normalizeSpec, STYLE_KEYS } from "./spec.js"

/**
 * Apply a batch of edit operations to a copy of the spec.
 * Either every operation succeeds and the new spec is valid, or a DeckError is thrown
 * and the caller's spec is left untouched.
 *
 * @param {object} inputSpec normalized spec
 * @param {object[]} ops
 * @returns {{ spec: object, results: object[] }}
 */
export function applyOps(inputSpec, ops) {
  if (!Array.isArray(ops) || ops.length === 0) {
    throw new DeckError("ops must be a non-empty array of operations", { code: "INVALID_OPS" })
  }
  const spec = normalizeSpec(inputSpec)
  const results = []

  ops.forEach((op, index) => {
    try {
      if (!isPlainObject(op)) throw new Error("operation must be an object")
      if (typeof op.op !== "string") throw new Error('operation needs a string "op" field')
      const targets = applyOne(spec, op)
      results.push({ index, op: op.op, targets })
    } catch (error) {
      const detail = error instanceof Error ? error.message : String(error)
      const opName = isPlainObject(op) && typeof op.op === "string" ? ` ${op.op}` : ""
      throw new DeckError(`ops[${index}]${opName}: ${detail}`, {
        code: "INVALID_OP",
        details: { index, op: isPlainObject(op) ? op.op : undefined, reason: detail },
      })
    }
  })

  const finalSpec = normalizeSpec(spec)
  assertValidSpec(finalSpec)
  return { spec: finalSpec, results }
}

function applyOne(spec, op) {
  switch (op.op) {
    case "add":
      return opAdd(spec, op)
    case "remove":
      return opRemove(spec, op)
    case "set_text":
      return opSetText(spec, op)
    case "set_geometry":
      return opSetGeometry(spec, op)
    case "set_style":
      return opSetStyle(spec, op)
    case "set_data":
      return opSetData(spec, op)
    case "set_chart_point":
      return opSetChartPoint(spec, op)
    case "set_table_cell":
      return opSetTableCell(spec, op)
    case "set_notes":
      return opSetNotes(spec, op)
    case "set_slide":
      return opSetSlide(spec, op)
    case "move_element":
      return opMoveElement(spec, op)
    case "set_theme":
      return opSetTheme(spec, op)
    case "add_slide":
      return opAddSlide(spec, op)
    case "remove_slide":
      return opRemoveSlide(spec, op)
    case "move_slide":
      return opMoveSlide(spec, op)
    default:
      throw new Error(
        `unknown op; supported: add, remove, set_text, set_geometry, set_style, set_data, set_chart_point, set_table_cell, set_notes, set_slide, move_element, set_theme, add_slide, remove_slide, move_slide`,
      )
  }
}

function requireString(value, label) {
  if (typeof value !== "string" || value.length === 0) throw new Error(`${label} must be a non-empty string`)
  return value
}

function findSlide(spec, slideId) {
  requireString(slideId, "slide")
  const slide = spec.slides.find((s) => s.id === slideId)
  if (!slide) throw new Error(`slide ${JSON.stringify(slideId)} not found`)
  return slide
}

function findElement(spec, id) {
  requireString(id, "id")
  for (const slide of spec.slides) {
    const element = slide.elements.find((e) => e.id === id)
    if (element) return { slide, element }
  }
  throw new Error(`element ${JSON.stringify(id)} not found`)
}

function hasAnyKey(object, keys) {
  return keys.some((key) => Object.prototype.hasOwnProperty.call(object, key))
}

function opAdd(spec, op) {
  const slide = findSlide(spec, op.slide)
  if (!isPlainObject(op.element)) throw new Error("element must be an object")
  const id = requireString(op.element.id, "element.id")
  for (const s of spec.slides) {
    if (s.elements.some((e) => e.id === id)) throw new Error(`element id ${JSON.stringify(id)} already exists in slide ${JSON.stringify(s.id)}`)
  }
  slide.elements.push(cloneJson(op.element))
  return [id]
}

function opRemove(spec, op) {
  const { slide, element } = findElement(spec, op.id)
  slide.elements = slide.elements.filter((e) => e.id !== element.id)
  return [element.id]
}

function opSetText(spec, op) {
  const { element } = findElement(spec, op.id)
  if (element.type !== "text") throw new Error(`element ${JSON.stringify(op.id)} is ${element.type}, not text`)
  const text = op.text
  const valid = typeof text === "string" ? text.length > 0 : Array.isArray(text) && text.length > 0
  if (!valid) throw new Error("text must be a non-empty string or a non-empty array of strings")
  element.text = cloneJson(text)
  return [element.id]
}

function opSetGeometry(spec, op) {
  const { element } = findElement(spec, op.id)
  const keys = ["x", "y", "w", "h"].filter((key) => Object.prototype.hasOwnProperty.call(op, key))
  if (keys.length === 0) throw new Error("set_geometry needs at least one of x, y, w, h")
  for (const key of keys) {
    if (!isFiniteNumber(op[key])) throw new Error(`${key} must be a finite number`)
    element[key] = op[key]
  }
  return [element.id]
}

function opSetStyle(spec, op) {
  if (!isPlainObject(op.set) || Object.keys(op.set).length === 0) throw new Error("set must be a non-empty object of style properties")
  const targetModes = ["id", "ids", "selector"].filter((key) => op[key] !== undefined)
  if (targetModes.length === 0) throw new Error("set_style needs exactly one of id, ids, or selector")
  if (targetModes.length > 1) {
    throw new Error(`set_style accepts only one of id, ids, or selector (got: ${targetModes.join(", ")})`)
  }
  const targets = resolveStyleTargets(spec, op)
  for (const { element } of targets) {
    for (const [key, value] of Object.entries(op.set)) {
      const allowed = STYLE_KEYS[element.type] ?? []
      if (!allowed.includes(key)) {
        throw new Error(
          `property ${JSON.stringify(key)} is not allowed on ${element.type} element ${JSON.stringify(element.id)} (allowed: ${allowed.join(", ")})`,
        )
      }
      element[key] = cloneJson(value)
    }
  }
  return targets.map(({ element }) => element.id)
}

function resolveStyleTargets(spec, op) {
  const targets = []
  if (op.id !== undefined) {
    targets.push(findElement(spec, op.id))
  } else if (op.ids !== undefined) {
    if (!Array.isArray(op.ids) || op.ids.length === 0 || !op.ids.every((id) => typeof id === "string")) {
      throw new Error("ids must be a non-empty array of element ids")
    }
    const seen = new Set()
    for (const id of op.ids) {
      if (seen.has(id)) continue
      seen.add(id)
      targets.push(findElement(spec, id))
    }
  } else if (op.selector !== undefined) {
    if (!isPlainObject(op.selector)) throw new Error("selector must be an object like { slide, type, role }")
    const selectorKeys = Object.keys(op.selector)
    if (selectorKeys.length === 0) throw new Error("selector needs at least one of slide, type, role")
    for (const key of selectorKeys) {
      if (!["slide", "type", "role"].includes(key)) throw new Error(`selector: unknown property ${JSON.stringify(key)}`)
    }
    let slides = spec.slides
    if (op.selector.slide !== undefined) slides = [findSlide(spec, op.selector.slide)]
    for (const slide of slides) {
      for (const element of slide.elements) {
        if (op.selector.type !== undefined && element.type !== op.selector.type) continue
        if (op.selector.role !== undefined && element.role !== op.selector.role) continue
        targets.push({ slide, element })
      }
    }
    if (targets.length === 0) throw new Error(`selector ${JSON.stringify(op.selector)} matched no elements`)
  } else {
    throw new Error("set_style needs one of id, ids, or selector")
  }
  return targets
}

function opSetData(spec, op) {
  const { element } = findElement(spec, op.id)
  if (element.type === "table") {
    const allowed = ["rows", "colW", "rowH"]
    const keys = allowed.filter((key) => Object.prototype.hasOwnProperty.call(op, key))
    if (keys.length === 0) throw new Error("set_data on a table needs at least one of rows, colW, rowH")
    for (const key of keys) element[key] = cloneJson(op[key])
    return [element.id]
  }
  if (element.type === "chart") {
    const allowed = ["labels", "values", "seriesName"]
    const keys = allowed.filter((key) => Object.prototype.hasOwnProperty.call(op, key))
    if (keys.length === 0) throw new Error("set_data on a chart needs at least one of labels, values, seriesName")
    for (const key of keys) {
      element[key] = cloneJson(op[key])
    }
    return [element.id]
  }
  throw new Error(`set_data supports table or chart elements, got ${element.type}`)
}

function opSetChartPoint(spec, op) {
  const { element } = findElement(spec, op.id)
  if (element.type !== "chart") throw new Error(`element ${JSON.stringify(op.id)} is ${element.type}, not chart`)
  if (!Number.isInteger(op.index) || op.index < 0 || op.index >= element.labels.length) {
    throw new Error(`index must be an integer between 0 and ${element.labels.length - 1}`)
  }
  const hasValue = Object.prototype.hasOwnProperty.call(op, "value")
  const hasLabel = Object.prototype.hasOwnProperty.call(op, "label")
  if (!hasValue && !hasLabel) throw new Error("set_chart_point needs at least one of value or label")
  if (hasValue) {
    if (!isFiniteNumber(op.value)) throw new Error("value must be a finite number")
    element.values[op.index] = op.value
  }
  if (hasLabel) {
    const labelOk = (typeof op.label === "string" && op.label.length > 0) || isFiniteNumber(op.label)
    if (!labelOk) throw new Error("label must be a non-empty string or a finite number")
    element.labels[op.index] = op.label
  }
  return [element.id]
}

function opSetTableCell(spec, op) {
  const { element } = findElement(spec, op.id)
  if (element.type !== "table") throw new Error(`element ${JSON.stringify(op.id)} is ${element.type}, not table`)
  const rows = element.rows.length
  const cols = element.rows[0].length
  if (!Number.isInteger(op.row) || op.row < 0 || op.row >= rows) throw new Error(`row must be an integer between 0 and ${rows - 1}`)
  if (!Number.isInteger(op.col) || op.col < 0 || op.col >= cols) throw new Error(`col must be an integer between 0 and ${cols - 1}`)
  if (!Object.prototype.hasOwnProperty.call(op, "text")) throw new Error("set_table_cell needs text")
  if (!(typeof op.text === "string" || isFiniteNumber(op.text))) throw new Error("text must be a string or a finite number")
  element.rows[op.row][op.col] = op.text
  return [element.id]
}

function opSetSlide(spec, op) {
  const slide = findSlide(spec, op.slide)
  const keys = ["background", "notes"].filter((key) => Object.prototype.hasOwnProperty.call(op, key))
  if (keys.length === 0) throw new Error("set_slide needs at least one of background, notes")
  if (Object.prototype.hasOwnProperty.call(op, "background")) {
    if (op.background === null) delete slide.background
    else if (typeof op.background !== "string" || op.background.length === 0) {
      throw new Error("background must be a color token/hex string, or null to reset to the theme background")
    } else slide.background = op.background
  }
  if (Object.prototype.hasOwnProperty.call(op, "notes")) {
    if (typeof op.notes !== "string") throw new Error("notes must be a string")
    slide.notes = op.notes
  }
  return [slide.id]
}

function opMoveElement(spec, op) {
  const { slide, element } = findElement(spec, op.id)
  const count = slide.elements.length
  if (!Number.isInteger(op.index) || op.index < 0 || op.index >= count) {
    throw new Error(`index must be an integer between 0 and ${count - 1} (0 = bottom layer, ${count - 1} = top layer)`)
  }
  if (slide.elements.indexOf(element) === op.index) return [element.id]
  slide.elements = slide.elements.filter((e) => e.id !== element.id)
  slide.elements.splice(op.index, 0, element)
  return [element.id]
}

function opSetNotes(spec, op) {
  const slide = findSlide(spec, op.slide)
  if (typeof op.notes !== "string") throw new Error("notes must be a string")
  slide.notes = op.notes
  return [slide.id]
}

function opSetTheme(spec, op) {
  if (!isPlainObject(op.set) || Object.keys(op.set).length === 0) throw new Error("set must be a non-empty object of theme tokens")
  const changed = []
  for (const [token, value] of Object.entries(op.set)) {
    if (!/^[A-Za-z][A-Za-z0-9_-]*$/.test(token)) throw new Error(`invalid theme token name ${JSON.stringify(token)}`)
    if (token === "font") {
      if (typeof value !== "string" || value.length === 0) throw new Error("theme.font must be a non-empty font name")
    } else if (typeof value !== "string" || !HEX_RE.test(value)) {
      throw new Error(`theme.${token} must be a 6-digit hex color`)
    }
    spec.theme[token] = value
    changed.push(token)
  }
  return changed
}

function opAddSlide(spec, op) {
  if (!isPlainObject(op.slide)) throw new Error("slide must be an object with at least an id")
  const slide = cloneJson(op.slide)
  if (!Array.isArray(slide.elements)) slide.elements = []
  const id = requireString(slide.id, "slide.id")
  if (!ID_RE.test(id)) throw new Error(`slide.id must match ${ID_RE}`)
  if (spec.slides.some((s) => s.id === id)) throw new Error(`slide id ${JSON.stringify(id)} already exists`)
  let index = spec.slides.length
  if (op.index !== undefined) {
    if (!Number.isInteger(op.index) || op.index < 0 || op.index > spec.slides.length) {
      throw new Error(`index must be an integer between 0 and ${spec.slides.length}`)
    }
    index = op.index
  }
  spec.slides.splice(index, 0, slide)
  return [id]
}

function opRemoveSlide(spec, op) {
  const slide = findSlide(spec, op.slide)
  if (spec.slides.length <= 1) throw new Error("cannot remove the last slide")
  spec.slides = spec.slides.filter((s) => s.id !== slide.id)
  return [slide.id]
}

function opMoveSlide(spec, op) {
  const slide = findSlide(spec, op.slide)
  if (!Number.isInteger(op.index) || op.index < 0 || op.index >= spec.slides.length) {
    throw new Error(`index must be an integer between 0 and ${spec.slides.length - 1}`)
  }
  if (op.index === spec.slides.indexOf(slide)) return [slide.id]
  spec.slides = spec.slides.filter((s) => s.id !== slide.id)
  spec.slides.splice(op.index, 0, slide)
  return [slide.id]
}
