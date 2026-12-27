import {
  ANNOTATION_KINDS,
  ANNOTATION_STATUSES,
  ANNOTATIONS_VERSION,
} from "./constants.js"
import { cloneJson, DeckError, isPlainObject } from "./errors.js"

/**
 * @typedef {{ id: string, slide: string | null, target: string | null, kind: string, author: string, instruction: string, status: "open"|"resolved", createdAt: string, resolvedAt?: string, resolution?: string, replies: {author: string, text: string, at: string}[] }} Annotation
 */

export function findElementLocation(spec, elementId) {
  for (const slide of spec.slides) {
    const element = slide.elements.find((e) => e.id === elementId)
    if (element) return { slide, element }
  }
  return null
}

export function nextAnnotationId(annotations) {
  let max = 0
  for (const annotation of annotations) {
    const match = typeof annotation?.id === "string" ? /^a-(\d+)$/.exec(annotation.id) : null
    if (match) max = Math.max(max, Number(match[1]))
  }
  return `a-${String(max + 1).padStart(4, "0")}`
}

/**
 * Add an annotation to a copy of the annotations document.
 * @param {{ version?: number, annotations: Annotation[] }} doc
 * @param {object} spec
 * @param {{ target?: string | null, slide?: string | null, kind?: string, author?: string, instruction: string }} input
 */
export function addAnnotation(doc, spec, input) {
  if (!isPlainObject(input)) throw new DeckError("annotation input must be an object", { code: "INVALID_ANNOTATION" })
  const instruction = typeof input.instruction === "string" ? input.instruction.trim() : ""
  if (!instruction) throw new DeckError("annotation instruction must be a non-empty string", { code: "INVALID_ANNOTATION" })

  const kind = input.kind ?? "change_request"
  if (!ANNOTATION_KINDS.includes(kind)) {
    throw new DeckError(`annotation kind must be one of ${ANNOTATION_KINDS.join(", ")}`, { code: "INVALID_ANNOTATION" })
  }
  const author = typeof input.author === "string" && input.author.trim() ? input.author.trim() : "model"

  const target = input.target ?? null
  let slideId = input.slide ?? null
  if (target !== null) {
    if (typeof target !== "string") throw new DeckError("annotation target must be an element id or null", { code: "INVALID_ANNOTATION" })
    const location = findElementLocation(spec, target)
    if (!location) throw new DeckError(`annotation target ${JSON.stringify(target)} was not found in the deck spec`, { code: "UNKNOWN_TARGET" })
    if (slideId !== null && slideId !== location.slide.id) {
      throw new DeckError(`slide ${JSON.stringify(slideId)} does not contain element ${JSON.stringify(target)} (it is in ${JSON.stringify(location.slide.id)})`, {
        code: "INVALID_ANNOTATION",
      })
    }
    slideId = location.slide.id
  } else {
    if (!slideId) throw new DeckError("annotation needs a target element id, or a slide id for a slide-level note", { code: "INVALID_ANNOTATION" })
    if (!spec.slides.some((s) => s.id === slideId)) throw new DeckError(`annotation slide ${JSON.stringify(slideId)} was not found`, { code: "UNKNOWN_TARGET" })
  }

  const next = { version: doc.version ?? ANNOTATIONS_VERSION, annotations: cloneJson(doc.annotations ?? []) }
  const annotation = {
    id: nextAnnotationId(next.annotations),
    slide: slideId,
    target,
    kind,
    author,
    instruction,
    status: "open",
    createdAt: new Date().toISOString(),
    replies: [],
  }
  next.annotations.push(annotation)
  return { doc: next, annotation }
}

export function findAnnotation(doc, id) {
  if (typeof id !== "string" || !id) throw new DeckError("annotation id is required", { code: "INVALID_ANNOTATION" })
  const index = (doc.annotations ?? []).findIndex((a) => a?.id === id)
  if (index < 0) throw new DeckError(`annotation ${JSON.stringify(id)} not found`, { code: "UNKNOWN_ANNOTATION" })
  return index
}

export function replyToAnnotation(doc, { id, text, author = "model" } = {}) {
  const index = findAnnotation(doc, id)
  const reply = typeof text === "string" ? text.trim() : ""
  if (!reply) throw new DeckError("reply text must be a non-empty string", { code: "INVALID_ANNOTATION" })
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) }
  const annotation = next.annotations[index]
  annotation.replies = Array.isArray(annotation.replies) ? annotation.replies : []
  annotation.replies.push({ author: typeof author === "string" && author.trim() ? author.trim() : "model", text: reply, at: new Date().toISOString() })
  return { doc: next, annotation }
}

export function resolveAnnotation(doc, { id, resolution } = {}) {
  const index = findAnnotation(doc, id)
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) }
  const annotation = next.annotations[index]
  annotation.status = "resolved"
  annotation.resolvedAt = new Date().toISOString()
  if (typeof resolution === "string" && resolution.trim()) annotation.resolution = resolution.trim()
  else if (!annotation.resolution) annotation.resolution = "resolved"
  return { doc: next, annotation }
}

export function deleteAnnotation(doc, { id } = {}) {
  const index = findAnnotation(doc, id)
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) }
  const [removed] = next.annotations.splice(index, 1)
  return { doc: next, annotation: removed }
}

export function listAnnotations(doc, { status = "open" } = {}) {
  const annotations = doc.annotations ?? []
  if (status === "all") return cloneJson(annotations)
  if (!ANNOTATION_STATUSES.includes(status)) {
    throw new DeckError(`status must be one of ${ANNOTATION_STATUSES.join(", ")}, or "all"`, { code: "INVALID_ANNOTATION" })
  }
  return cloneJson(annotations.filter((a) => (a?.status ?? "open") === status))
}

export function openAnnotationCounts(doc) {
  const counts = new Map()
  for (const annotation of doc?.annotations ?? []) {
    if ((annotation?.status ?? "open") !== "open" || !annotation.target) continue
    counts.set(annotation.target, (counts.get(annotation.target) ?? 0) + 1)
  }
  return counts
}
