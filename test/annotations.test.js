import test from "node:test"
import assert from "node:assert/strict"
import { DeckError } from "../src/errors.js"
import {
  addAnnotation,
  deleteAnnotation,
  describePart,
  listAnnotations,
  nextAnnotationId,
  openAnnotationCounts,
  parsePart,
  replyToAnnotation,
  resolveAnnotation,
  validatePart,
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

test("part targeting: chart data points / labels and table cells", () => {
  const spec = makeBaseSpec()
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  const table = spec.slides[1].elements.find((e) => e.id === "s02.table")

  assert.deepEqual(parsePart("value:1"), { kind: "value", index: 1 })
  assert.deepEqual(parsePart("label:3"), { kind: "label", index: 3 })
  assert.deepEqual(parsePart("cell:2,1"), { kind: "cell", row: 2, col: 1 })
  assert.equal(parsePart("value:-1"), null)
  assert.equal(parsePart("cell:1"), null)
  assert.equal(parsePart(""), null)

  assert.equal(validatePart(chart, "value:3"), "value:3")
  assert.equal(validatePart(chart, "label:0"), "label:0")
  assert.equal(validatePart(table, "cell:3,2"), "cell:3,2")
  assert.throws(() => validatePart(chart, "value:4"), /out of range for chart "s02\.chart" \(valid indexes: 0\.\.3\)/)
  assert.throws(() => validatePart(chart, "cell:0,0"), /not valid for chart "s02\.chart"/)
  assert.throws(() => validatePart(table, "value:0"), /not valid for table "s02\.table"/)
  assert.throws(() => validatePart(table, "cell:4,0"), /valid rows 0\.\.3, cols 0\.\.2/)
  assert.throws(() => validatePart(table, "cell:1,3"), /valid rows 0\.\.3, cols 0\.\.2/)
  assert.throws(() => validatePart(spec.slides[1].elements.find((e) => e.id === "s02.kpi1"), "value:0"), /only supported for chart and table/)
  assert.throws(() => validatePart(chart, "bogus"), /invalid part "bogus"/)

  assert.equal(describePart(chart, "value:2"), "数据点 #3 Q3 · 当前值 31")
  assert.equal(describePart(chart, "label:3"), "类别 #4 · Q4")
  assert.equal(describePart(table, "cell:2,1"), "单元格 R3C2 · 流程嵌入")
  assert.equal(describePart(table, "cell:0,0"), "单元格 R1C1 · 阶段")
  assert.equal(describePart(chart, "whatever"), "whatever")

  const doc = { version: 1, annotations: [] }
  const withPart = addAnnotation(doc, spec, { target: "s02.chart", part: "value:1", instruction: "把 20 改成 25" })
  assert.equal(withPart.annotation.part, "value:1")
  assert.equal(withPart.annotation.slide, "s02")
  const cellPart = addAnnotation(withPart.doc, spec, { target: "s02.table", part: "cell:2,1", author: "dev", instruction: "改为流程嵌入" })
  assert.equal(cellPart.annotation.part, "cell:2,1")
  const elementOnly = addAnnotation(cellPart.doc, spec, { target: "s02.chart", instruction: "整体换颜色" })
  assert.equal(elementOnly.annotation.part, null)

  assert.throws(() => addAnnotation(doc, spec, { target: "s02.chart", part: "value:9", instruction: "x" }), /out of range/)
  assert.throws(() => addAnnotation(doc, spec, { part: "value:0", slide: "s02", instruction: "x" }), /part requires a target element id/)
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.kpi1", part: "value:0", instruction: "x" }), /only supported for chart and table/)
  assert.throws(() => addAnnotation(doc, spec, { target: "s02.table", part: "cell:9,9", instruction: "x" }), /out of range for table/)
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
