import { SLIDE_H, SLIDE_W } from "./constants.js"
import { openAnnotationCounts, findElementLocation } from "./annotations.js"
import { cloneJson, DeckError, round3 } from "./errors.js"

export function truncate(value, max = 180) {
  const text = String(value)
  return text.length > max ? `${text.slice(0, max - 1)}…` : text
}

function elementSearchText(element) {
  const parts = [element.id, element.type, element.role ?? ""]
  if (element.type === "text") parts.push(...(Array.isArray(element.text) ? element.text : [element.text]))
  else if (element.type === "table") parts.push(...element.rows.flat().map(String))
  else if (element.type === "chart") parts.push(Array.isArray(element.labels) ? element.labels.join(" ") : "", element.seriesName ?? "", ...(element.values ?? []).map(String))
  else if (element.type === "image") parts.push(element.path ?? "", element.alt ?? "")
  return parts.join(" ").toLowerCase()
}

/** Compact, model-friendly summary of one element. Full element is available with element filter. */
export function summarizeElement(element, openCounts = new Map()) {
  const summary = { id: element.id, type: element.type }
  if (element.role) summary.role = element.role
  summary.box = [round3(element.x), round3(element.y), round3(element.w), round3(element.h)]

  if (element.type === "text") {
    summary.text = truncate(Array.isArray(element.text) ? element.text.join(" / ") : element.text, 180)
    const style = {}
    if (element.fontSize !== undefined) style.fontSize = element.fontSize
    if (element.bold) style.bold = true
    if (element.color) style.color = element.color
    if (element.align) style.align = element.align
    if (element.bullet) style.bullet = true
    if (Object.keys(style).length > 0) summary.style = style
  } else if (element.type === "rect") {
    summary.fill = element.fill ?? "card"
    if (element.line) summary.line = element.line
  } else if (element.type === "table") {
    const cols = element.rows[0]?.length ?? 0
    summary.table = { rows: element.rows.length, cols, header: element.rows[0].map(String).slice(0, 8), preview: truncate(element.rows.slice(1, 3).map((row) => row.join(" | ")).join(" / "), 120) }
    if (element.fontSize !== undefined) summary.style = { fontSize: element.fontSize }
  } else if (element.type === "chart") {
    summary.chart = {
      chartType: element.chartType,
      labels: element.labels.slice(0, 8).map(String),
      values: element.values.slice(0, 8),
      ...(element.labels.length > 8 ? { truncated: element.labels.length } : {}),
      ...(element.seriesName ? { seriesName: element.seriesName } : {}),
    }
  } else if (element.type === "image") {
    summary.image = element.path ? { path: element.path, ...(element.alt ? { alt: element.alt } : {}) } : { inline: true, ...(element.alt ? { alt: element.alt } : {}) }
  }

  const open = openCounts.get(element.id) ?? 0
  if (open > 0) summary.openAnnotations = open
  return summary
}

/**
 * Build the payload for the ppt_inspect tool.
 * @param {{ spec: object, annotationsDoc: object, slide?: string, element?: string, query?: string, includeTheme?: boolean }} input
 */
export function inspectDeck({ spec, annotationsDoc, slide, element, query, includeTheme }) {
  const openCounts = openAnnotationCounts(annotationsDoc)

  if (element) {
    const location = findElementLocation(spec, element)
    if (!location) throw new DeckError(`element ${JSON.stringify(element)} was not found in the deck`, { code: "UNKNOWN_ELEMENT" })
    const open = openCounts.get(element) ?? 0
    return {
      slide: location.slide.id,
      openAnnotations: open,
      element: cloneJson(location.element),
    }
  }

  let slides = spec.slides
  if (slide !== undefined) {
    slides = slides.filter((s) => s.id === slide)
    if (slides.length === 0) throw new DeckError(`slide ${JSON.stringify(slide)} was not found in the deck`, { code: "UNKNOWN_SLIDE" })
  }

  const needle = typeof query === "string" && query.trim() ? query.trim().toLowerCase() : null
  const resultSlides = []
  for (const current of slides) {
    const elements = needle ? current.elements.filter((el) => elementSearchText(el).includes(needle)) : current.elements
    if (needle && elements.length === 0) continue
    resultSlides.push({
      id: current.id,
      ...(current.background ? { background: current.background } : {}),
      ...(current.notes ? { notes: current.notes } : {}),
      elements: elements.map((el) => summarizeElement(el, openCounts)),
    })
  }

  const totalElements = resultSlides.reduce((sum, s) => sum + s.elements.length, 0)
  const totalOpen = (annotationsDoc?.annotations ?? []).filter((a) => (a?.status ?? "open") === "open").length
  const showTheme = includeTheme === true || (includeTheme === undefined && !slide && !needle)

  const payload = {
    title: spec.meta.title,
    slideSize: [SLIDE_W, SLIDE_H],
    counts: {
      slides: resultSlides.length,
      totalSlides: spec.slides.length,
      elements: totalElements,
      totalElements: spec.slides.reduce((sum, s) => sum + s.elements.length, 0),
      openAnnotations: totalOpen,
    },
    ...(showTheme ? { theme: spec.theme } : {}),
    slides: resultSlides,
  }
  if (!needle && spec.slides.length === 0) {
    payload.hint = "This deck has no slides yet. Add one with ppt_apply: { ops: [{ op: \"add_slide\", slide: { id: \"s01\", elements: [...] } }] }."
  }
  return payload
}
