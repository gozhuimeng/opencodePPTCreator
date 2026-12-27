import test from "node:test"
import assert from "node:assert/strict"
import { DeckError } from "../src/errors.js"
import {
  addAnnotation,
  deleteAnnotation,
  listAnnotations,
  nextAnnotationId,
  openAnnotationCounts,
  replyToAnnotation,
  resolveAnnotation,
} from "../src/annotations.js"
import { makeBaseSpec } from "./support/helpers.js"

test("addAnnotation validates targets and assigns sequential ids", () => {
  const spec = makeBaseSpec()
  const doc = { version: 1, annotations: [] }
  const first = addAnnotation(doc, spec, { target: "s02.kpi1", author: "dev", instruction: "  数字改为 47%  " })
  assert.equal(first.annotation.id, "a-0001")
  assert.equal(first.annotation.slide, "s02")
  assert.equal(first.annotation.target, "s02.kpi1")
  assert.equal(first.annotation.status, "open")
  assert.equal(first.annotation.instruction, "数字改为 47%")
  assert.deepEqual(first.annotation.replies, [])
  assert.equal(doc.annotations.length, 0) // input doc is untouched

  const second = addAnnotation(first.doc, spec, { slide: "s01", kind: "note", instruction: "整页配色再淡一点" })
  assert.equal(second.annotation.id, "a-0002")
  assert.equal(second.annotation.target, null)
  assert.equal(second.annotation.slide, "s01")

  assert.equal(nextAnnotationId([{ id: "a-0009" }, { id: "a-0010" }, { id: "x" }]), "a-0011")
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.nope", instruction: "x" }), /was not found in the deck spec/)
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.kpi1", slide: "s01", instruction: "x" }), /does not contain element/)
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.kpi1", instruction: "   " }), /non-empty string/)
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.kpi1", kind: "demand", instruction: "x" }), /kind must be one of/)
  assert.throws(() => addAnnotation(doc, spec, { instruction: "no target" }), /needs a target element id/)
  assert.throws(() => addAnnotation(doc, spec, { target: 123, instruction: "x" }), DeckError)
})

test("reply, resolve, delete and list operate on copies", () => {
  let { doc } = addAnnotation({ version: 1, annotations: [] }, makeBaseSpec(), { target: "s02.kpi1", instruction: "改为 47%" })
  const replied = replyToAnnotation(doc, { id: "a-0001", text: "确认用新口径", author: "dev" })
  assert.equal(replied.annotation.replies.length, 1)
  assert.equal(replied.annotation.replies[0].author, "dev")
  assert.equal(doc.annotations[0].replies.length, 0)

  doc = resolveAnnotation(replied.doc, { id: "a-0001", resolution: "已更新" }).doc
  assert.equal(doc.annotations[0].status, "resolved")
  assert.equal(doc.annotations[0].resolution, "已更新")
  assert.ok(doc.annotations[0].resolvedAt)
  assert.equal(listAnnotations(doc, { status: "open" }).length, 0)
  assert.equal(listAnnotations(doc, { status: "resolved" }).length, 1)
  assert.equal(listAnnotations(doc, { status: "all" }).length, 1)

  const deleted = deleteAnnotation(doc, { id: "a-0001" })
  assert.equal(deleted.doc.annotations.length, 0)
  assert.throws(() => resolveAnnotation(doc, { id: "a-9999" }), /not found/)
  assert.throws(() => listAnnotations(doc, { status: "bogus" }), /status must be one of/)
})

test("openAnnotationCounts counts only open annotations with a target", () => {
  let doc = { version: 1, annotations: [] }
  doc = addAnnotation(doc, makeBaseSpec(), { target: "s02.kpi1", instruction: "a" }).doc
  doc = addAnnotation(doc, makeBaseSpec(), { target: "s02.kpi1", instruction: "b" }).doc
  doc = addAnnotation(doc, makeBaseSpec(), { slide: "s02", instruction: "slide-level" }).doc
  assert.equal(openAnnotationCounts(doc).get("s02.kpi1"), 2)
  doc = resolveAnnotation(doc, { id: "a-0001" }).doc
  assert.equal(openAnnotationCounts(doc).get("s02.kpi1"), 1)
})
