import test from "node:test"
import assert from "node:assert/strict"
import { DEFAULT_THEME } from "../src/constants.js"
import { assertDeckName } from "../src/errors.js"
import { createDeckSpec, normalizeSpec, validateSpec } from "../src/spec.js"
import { makeBaseSpec } from "./support/helpers.js"

test("createDeckSpec uses the light business default theme and validates", () => {
  const spec = createDeckSpec({ title: "Q4 复盘", author: "dev" })
  assert.equal(spec.version, 1)
  assert.deepEqual(spec.slides, [])
  assert.equal(spec.theme.bg, "FFFFFF")
  assert.equal(spec.theme.fg, "0F172A")
  assert.equal(spec.theme.accent, "2563EB")
  assert.deepEqual(validateSpec(spec), [])
})

test("normalizeSpec merges missing theme tokens with defaults", () => {
  const spec = normalizeSpec({ version: 1, meta: { title: "x", author: "" }, theme: { accent: "DC2626" }, slides: [] })
  assert.equal(spec.theme.accent, "DC2626")
  assert.equal(spec.theme.card, DEFAULT_THEME.card)
  assert.equal(spec.theme.bg, DEFAULT_THEME.bg)
  assert.deepEqual(validateSpec(spec), [])
})

test("base spec is valid", () => {
  assert.deepEqual(validateSpec(makeBaseSpec()), [])
})

test("validateSpec reports duplicate ids, unknown keys, bounds, and type problems", () => {
  const spec = makeBaseSpec()
  spec.slides[0].elements.push({ id: "s01.title", type: "text", x: 0, y: 0, w: 1, h: 1, text: "dup" })
  spec.slides[0].elements.push({ id: "s01.badkey", type: "text", x: 0, y: 0, w: 1, h: 1, text: "x", fontsize: 20 })
  spec.slides[1].elements[3].x = 13.2 // kpi1 goes off-slide
  spec.slides[1].elements[6].values = [1, 2] // chart length mismatch
  spec.slides[1].elements[2].fill = "notacolor"

  const errors = validateSpec(spec)
  assert.ok(errors.some((e) => e.includes('duplicate element id "s01.title"')))
  assert.ok(errors.some((e) => e.includes('unknown property "fontsize"')))
  assert.ok(errors.some((e) => e.includes("slide width")))
  assert.ok(errors.some((e) => e.includes("labels and values must have the same length")))
  assert.ok(errors.some((e) => e.includes("fill")))
})

test("validateSpec enforces table column widths, chart types and image sources", () => {
  const spec = makeBaseSpec()
  spec.slides[1].elements[5].colW = [1.5, 2.0] // two widths for three columns
  spec.slides[1].elements[6].chartType = "radar"
  spec.slides[1].elements.push({ id: "s02.img", type: "image", x: 1, y: 1, w: 1, h: 1, path: "../escape.png" })
  spec.slides[1].elements.push({ id: "s02.img2", type: "image", x: 1, y: 1, w: 1, h: 1, path: "ok.png", data: "data:image/png;base64,AAAA" })
  const errors = validateSpec(spec)
  assert.ok(errors.some((e) => e.includes("colW") && e.includes("3 positive numbers")))
  assert.ok(errors.some((e) => e.includes("chartType")))
  assert.ok(errors.some((e) => e.includes("safe relative path")))
  assert.ok(errors.some((e) => e.includes("exactly one of")))
})

test("Windows-reserved deck names and slide ids are rejected", () => {
  for (const name of ["CON", "nul", "Com1", "LPT9", "aux", "prn"]) {
    assert.throws(() => assertDeckName(name), /reserved on Windows/, name)
  }
  assert.equal(assertDeckName("q4-review_2026"), "q4-review_2026")

  for (const id of ["CON", "nul.png", "com1", "s01."]) {
    const spec = makeBaseSpec()
    spec.slides[0].id = id
    const errors = validateSpec(spec)
    assert.ok(errors.some((e) => e.includes("reserved or trailing-dot file name on Windows")), id)
  }
})

test("text spacing and extended chart fields validate", () => {
  const spec = makeBaseSpec()
  const text = spec.slides[1].elements.find((e) => e.id === "s02.bullets")
  text.lineSpacing = 28
  text.paraSpaceBefore = 4
  text.paraSpaceAfter = 12
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  Object.assign(chart, {
    showPercent: false,
    showCategoryName: true,
    showSeriesName: true,
    legendFontSize: 18,
    dataLabelFontSize: 14,
    legendColor: "accent",
    dataLabelColor: "DC2626",
  })
  assert.deepEqual(validateSpec(spec), [])

  const bad = makeBaseSpec()
  const badText = bad.slides[1].elements.find((e) => e.id === "s02.bullets")
  Object.assign(badText, { lineSpacing: 28, lineSpacingMultiple: 1.5, paraSpaceBefore: -1, paraSpaceAfter: 999 })
  const badChart = bad.slides[1].elements.find((e) => e.id === "s02.chart")
  Object.assign(badChart, { legendFontSize: 100, dataLabelFontSize: 2, legendColor: "nope", showPercent: "yes", showCategoryName: 1 })
  const errors = validateSpec(bad)
  assert.ok(errors.some((e) => e.includes("either lineSpacing") && e.includes("not both")))
  assert.ok(errors.some((e) => e.includes("paraSpaceBefore") && e.includes("between 0 and 200")))
  assert.ok(errors.some((e) => e.includes("paraSpaceAfter") && e.includes("between 0 and 200")))
  assert.ok(errors.some((e) => e.includes("legendFontSize") && e.includes("between 6 and 72")))
  assert.ok(errors.some((e) => e.includes("dataLabelFontSize") && e.includes("between 6 and 72")))
  assert.ok(errors.some((e) => e.includes("legendColor")))
  assert.ok(errors.some((e) => e.includes("showPercent") && e.includes("boolean")))
  assert.ok(errors.some((e) => e.includes("showCategoryName") && e.includes("boolean")))
})

test("validateSpec rejects duplicate slide ids and non-object specs", () => {
  assert.deepEqual(validateSpec(null), ["spec must be an object"])
  const spec = makeBaseSpec()
  spec.slides[1].id = "s01"
  assert.ok(validateSpec(spec).some((e) => e.includes('duplicate slide id "s01"')))
})
