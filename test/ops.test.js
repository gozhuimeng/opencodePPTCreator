import test from "node:test"
import assert from "node:assert/strict"
import { DeckError } from "../src/errors.js"
import { applyOps } from "../src/ops.js"
import { makeBaseSpec } from "./support/helpers.js"

function element(spec, id) {
  for (const slide of spec.slides) {
    const found = slide.elements.find((e) => e.id === id)
    if (found) return found
  }
  return undefined
}

test("applyOps applies a mixed batch atomically and leaves the input spec untouched", () => {
  const spec = makeBaseSpec()
  const before = JSON.stringify(spec)

  const { spec: next, results } = applyOps(spec, [
    { op: "set_text", id: "s02.kpi1", text: "47%" },
    { op: "set_style", selector: { role: "kpi" }, set: { color: "accent2", fontSize: 34 } },
    { op: "set_geometry", id: "s01.subtitle", y: 3.45 },
    { op: "add", slide: "s02", element: { id: "s02.card2", type: "rect", role: "card", x: 10.0, y: 1.6, w: 2.45, h: 1.55, fill: "card" } },
    { op: "set_theme", set: { accent: "DC2626" } },
    { op: "set_notes", slide: "s02", notes: "第二页备注" },
  ])

  assert.equal(JSON.stringify(spec), before)
  assert.equal(results.length, 6)
  assert.equal(element(next, "s02.kpi1").text, "47%")
  assert.equal(element(next, "s02.kpi1").color, "accent2")
  assert.equal(element(next, "s02.kpi1").fontSize, 34)
  assert.equal(element(next, "s01.subtitle").y, 3.45)
  assert.equal(element(next, "s02.card2").w, 2.45)
  assert.equal(next.theme.accent, "DC2626")
  assert.equal(next.slides[1].notes, "第二页备注")
  assert.deepEqual(results.find((r) => r.op === "add").targets, ["s02.card2"])
})

test("selectors can restyle several elements across slides in one op", () => {
  const spec = makeBaseSpec()
  const { spec: next, results } = applyOps(spec, [{ op: "set_style", selector: { type: "text", role: "title" }, set: { fontSize: 34, color: "fg" } }])
  assert.deepEqual(results[0].targets, ["s01.title", "s02.title"])
  assert.equal(element(next, "s01.title").fontSize, 34)
  assert.equal(element(next, "s02.title").fontSize, 34)
})

test("set_style accepts ids and rejects properties not allowed for the element type", () => {
  const spec = makeBaseSpec()
  const { spec: next } = applyOps(spec, [{ op: "set_style", ids: ["s01.title", "s02.title"], set: { bold: false, italic: true } }])
  assert.equal(element(next, "s01.title").bold, false)
  assert.equal(element(next, "s02.title").italic, true)

  assert.throws(
    () => applyOps(spec, [{ op: "set_style", id: "s02.card1", set: { fontSize: 20 } }]),
    (error) => error instanceof DeckError && error.code === "INVALID_OP" && /not allowed on rect element "s02.card1"/.test(error.message),
  )
})

test("set_style requires exactly one target mode: id, ids, or selector", () => {
  const spec = makeBaseSpec()
  for (const op of [
    { op: "set_style", id: "s01.title", ids: ["s02.title"], set: { bold: true } },
    { op: "set_style", id: "s01.title", selector: { role: "title" }, set: { bold: true } },
    { op: "set_style", ids: ["s01.title"], selector: { role: "title" }, set: { bold: true } },
    { op: "set_style", id: "s01.title", ids: ["s02.title"], selector: { type: "text" }, set: { bold: true } },
  ]) {
    assert.throws(
      () => applyOps(spec, [op]),
      (error) => error instanceof DeckError && error.code === "INVALID_OP" && /set_style accepts only one of id, ids, or selector/.test(error.message),
    )
  }
  assert.throws(() => applyOps(spec, [{ op: "set_style", set: { bold: true } }]), /set_style needs exactly one of id, ids, or selector/)
  assert.equal(JSON.stringify(spec), JSON.stringify(makeBaseSpec())) // failures never mutate the input spec
})

test("a failing op aborts the whole batch with an indexed error", () => {
  const spec = makeBaseSpec()
  const before = JSON.stringify(spec)
  assert.throws(
    () =>
      applyOps(spec, [
        { op: "set_text", id: "s02.kpi1", text: "47%" },
        { op: "set_geometry", id: "s02.missing", x: 1 },
      ]),
    (error) =>
      error instanceof DeckError &&
      error.code === "INVALID_OP" &&
      error.details.index === 1 &&
      /element "s02\.missing" not found/.test(error.message),
  )
  assert.equal(JSON.stringify(spec), before)
})

test("final spec validation catches problems that only appear after applying ops", () => {
  const spec = makeBaseSpec()
  assert.throws(
    () => applyOps(spec, [{ op: "add", slide: "s02", element: { id: "s01.title", type: "rect", x: 1, y: 1, w: 1, h: 1 } }]),
    /already exists in slide "s01"/,
  )
  assert.throws(
    () => applyOps(spec, [{ op: "set_geometry", id: "s02.card1", w: 30 }]),
    (error) => error instanceof DeckError && error.code === "INVALID_SPEC" && error.details.errors.some((e) => e.includes("slide width")),
  )
  assert.throws(
    () => applyOps(spec, [{ op: "set_data", id: "s02.chart", values: [1] }]),
    (error) => error instanceof DeckError && error.code === "INVALID_SPEC" && error.details.errors.some((e) => e.includes("same length")),
  )
})

test("slide lifecycle ops: add_slide, move_slide and remove_slide", () => {
  const spec = makeBaseSpec()
  const { spec: next } = applyOps(spec, [
    { op: "add_slide", slide: { id: "s03", elements: [{ id: "s03.title", type: "text", x: 1, y: 1, w: 5, h: 1, text: "End" }] } },
    { op: "add_slide", slide: { id: "s00", elements: [] }, index: 0 },
    { op: "move_slide", slide: "s03", index: 1 },
    { op: "remove_slide", slide: "s00" },
  ])
  assert.deepEqual(next.slides.map((s) => s.id), ["s03", "s01", "s02"])
  assert.throws(() => applyOps(spec, [{ op: "add_slide", slide: { id: "s02", elements: [] } }]), /already exists/)
  assert.throws(() => applyOps(spec, [{ op: "move_slide", slide: "s01", index: 9 }]), /index must be an integer/)
})

test("cannot remove the last slide and unknown ops are rejected", () => {
  const single = applyOps(makeBaseSpec(), [{ op: "remove_slide", slide: "s02" }]).spec
  assert.throws(() => applyOps(single, [{ op: "remove_slide", slide: "s01" }]), /cannot remove the last slide/)
  assert.throws(() => applyOps(single, [{ op: "explode", id: "s01.title" }]), /ops\[0\] explode: unknown op/)
  assert.throws(() => applyOps(single, []), /non-empty array/)
})

test("set_chart_point and set_table_cell change one point/cell per op", () => {
  const spec = makeBaseSpec()
  const before = JSON.stringify(spec)
  const { spec: next, results } = applyOps(spec, [
    { op: "set_chart_point", id: "s02.chart", index: 1, value: 25, label: "编辑" },
    { op: "set_chart_point", id: "s02.chart", index: 0, label: "初始化" },
    { op: "set_table_cell", id: "s02.table", row: 2, col: 1, text: "流程嵌入（新）" },
    { op: "set_table_cell", id: "s02.table", row: 0, col: 2, text: "Owner" },
  ])
  assert.equal(JSON.stringify(spec), before)
  assert.deepEqual(results.map((r) => r.targets[0]), ["s02.chart", "s02.chart", "s02.table", "s02.table"])
  const chart = element(next, "s02.chart")
  assert.deepEqual(chart.values, [12, 25, 31, 44])
  assert.deepEqual(chart.labels, ["初始化", "编辑", "Q3", "Q4"])
  const table = element(next, "s02.table")
  assert.equal(table.rows[2][1], "流程嵌入（新）")
  assert.equal(table.rows[0][2], "Owner")
  // existing array identity/order is preserved, only the targeted entry changes
  assert.equal(table.rows[1][1], "底座统一")

  assert.throws(() => applyOps(spec, [{ op: "set_chart_point", id: "s02.kpi1", index: 0, value: 1 }]), /is text, not chart/)
  assert.throws(() => applyOps(spec, [{ op: "set_chart_point", id: "s02.chart", index: 9, value: 1 }]), /index must be an integer between 0 and 3/)
  assert.throws(() => applyOps(spec, [{ op: "set_chart_point", id: "s02.chart", index: 0 }]), /needs at least one of value or label/)
  assert.throws(() => applyOps(spec, [{ op: "set_chart_point", id: "s02.chart", index: 0, value: "x" }]), /value must be a finite number/)
  assert.throws(() => applyOps(spec, [{ op: "set_chart_point", id: "s02.chart", index: 0, label: "" }]), /label must be a non-empty string/)
  assert.throws(() => applyOps(spec, [{ op: "set_table_cell", id: "s02.chart", row: 0, col: 0, text: "x" }]), /is chart, not table/)
  assert.throws(() => applyOps(spec, [{ op: "set_table_cell", id: "s02.table", row: 9, col: 0, text: "x" }]), /row must be an integer between 0 and 3/)
  assert.throws(() => applyOps(spec, [{ op: "set_table_cell", id: "s02.table", row: 0, col: 0 }]), /needs text/)
})

test("set_data updates table rows and chart values, set_style can restyle charts", () => {
  const spec = makeBaseSpec()
  const { spec: next } = applyOps(spec, [
    { op: "set_data", id: "s02.table", rows: [["A", "B"], ["1", "2"]], colW: [2.5, 2.6] },
    { op: "set_data", id: "s02.chart", labels: ["H1", "H2"], values: [5, 9], seriesName: "营收" },
    { op: "set_style", id: "s02.chart", set: { chartType: "pie", showLegend: true, chartColors: ["accent", "accent2"] } },
  ])
  assert.equal(element(next, "s02.table").rows.length, 2)
  assert.equal(element(next, "s02.chart").chartType, "pie")
  assert.deepEqual(element(next, "s02.chart").labels, ["H1", "H2"])
  assert.equal(element(next, "s02.chart").seriesName, "营收")
})

test("set_slide changes background and notes without rebuilding slides; null resets background", () => {
  const spec = makeBaseSpec()
  const { spec: next } = applyOps(spec, [
    { op: "set_slide", slide: "s01", background: "0F172A", notes: "深色封面" },
    { op: "set_slide", slide: "s02", notes: "" },
  ])
  assert.equal(next.slides[0].background, "0F172A")
  assert.equal(next.slides[0].notes, "深色封面")
  assert.equal(next.slides[0].elements.length, 4) // elements/ids untouched
  assert.equal(next.slides[1].notes, "")
  assert.equal(spec.slides[0].background, undefined)

  const reset = applyOps(next, [{ op: "set_slide", slide: "s01", background: null }]).spec
  assert.equal("background" in reset.slides[0], false)
  assert.equal(reset.slides[0].notes, "深色封面")

  assert.throws(() => applyOps(spec, [{ op: "set_slide", slide: "s01" }]), /set_slide needs at least one of background, notes/)
  assert.throws(() => applyOps(spec, [{ op: "set_slide", slide: "s01", notes: 5 }]), /notes must be a string/)
  assert.throws(() => applyOps(spec, [{ op: "set_slide", slide: "s01", background: 123 }]), /background must be a color token\/hex string/)
  assert.throws(() => applyOps(spec, [{ op: "set_slide", slide: "s99", background: "FFFFFF" }]), /slide "s99" not found/)
})

test("move_element reorders one element within its slide's layer stack", () => {
  const spec = makeBaseSpec()
  const beforeIds = spec.slides[1].elements.map((e) => e.id)
  const { spec: next } = applyOps(spec, [
    { op: "move_element", id: "s02.chart", index: 0 },
    { op: "move_element", id: "s02.title", index: 5 },
  ])
  const ids = next.slides[1].elements.map((e) => e.id)
  assert.equal(ids[0], "s02.chart")
  assert.equal(ids[5], "s02.title")
  assert.equal(ids.length, beforeIds.length)
  assert.deepEqual([...ids].sort(), [...beforeIds].sort())
  assert.equal(spec.slides[1].elements[0].id, beforeIds[0]) // input untouched
  assert.throws(() => applyOps(spec, [{ op: "move_element", id: "s02.chart", index: 99 }]), /index must be an integer between 0 and 6/)
  assert.throws(() => applyOps(spec, [{ op: "move_element", id: "s02.nope", index: 0 }]), /element "s02\.nope" not found/)
})
