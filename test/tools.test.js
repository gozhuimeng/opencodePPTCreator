import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import { getDeckPaths } from "../src/store.js"
import { createDeckTools } from "../src/tools.js"
import { exists, makeBaseSpec, makeTempDir } from "./support/helpers.js"

function makeTools(baseDir) {
  return Object.fromEntries(createDeckTools({ baseDir }).map((tool) => [tool.name, tool]))
}

async function call(tools, name, args = {}) {
  const result = await tools[name].execute(args, {})
  assert.equal(typeof result.content, "string")
  return JSON.parse(result.content)
}

function sampleSlideOps() {
  return makeBaseSpec().slides.map((slide) => ({ op: "add_slide", slide }))
}

test("tools expose the expected names, descriptions and strict object schemas", () => {
  const tools = createDeckTools({ baseDir: "/tmp/whatever" })
  assert.deepEqual(tools.map((t) => t.name), ["init", "inspect", "apply", "snapshot", "render", "annotations"])
  for (const tool of tools) {
    assert.ok(tool.description.length > 30)
    assert.equal(tool.input.type, "object")
    assert.equal(typeof tool.execute, "function")
  }
  const byName = Object.fromEntries(tools.map((t) => [t.name, t]))
  // The model only sees tool descriptions and input schemas, so key workflow facts must be in the descriptions themselves.
  assert.match(byName.init.description, /FIRST/)
  assert.match(byName.init.description, /add_slide/)
  assert.match(byName.apply.description, /13\.333 x 7\.5/)
  assert.match(byName.apply.description, /set_style/)
  assert.match(byName.apply.description, /table:/)
  assert.match(byName.apply.description, /elements\?/)
  assert.match(byName.snapshot.description, /read tool/)
  assert.match(byName.snapshot.description, /not a pixel-identical/)
  assert.match(byName.apply.description, /set_chart_point/)
  assert.match(byName.apply.description, /set_table_cell/)
  assert.match(byName.apply.description, /set_slide/)
  assert.match(byName.apply.description, /move_element/)
  assert.match(byName.apply.description, /lineSpacing/)
  assert.match(byName.apply.description, /legendFontSize/)
  assert.match(byName.apply.description, /showPercent/)
  assert.match(byName.apply.description, /Layer order = array order/)
  assert.match(byName.annotations.description, /change_request/)
  assert.match(byName.annotations.description, /part/)
  assert.match(byName.annotations.description, /value:<index>/)
  assert.match(byName.annotations.description, /cell:<row>,<col>/)
  assert.match(byName.annotations.description, /resolve/)
  assert.match(byName.render.description, /ppt_apply already rebuilds/)
})

test("full workflow: init, apply, inspect, annotate, batch resolve, render", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  const paths = getDeckPaths(baseDir, "main")

  const init = await call(tools, "init", { title: "AI 平台年度汇报", author: "Zephyr" })
  assert.equal(init.deck, "main")
  assert.equal(init.slides, 0)
  assert.ok(await exists(paths.specPath))
  assert.ok(await exists(paths.annotationsPath))
  assert.ok(await exists(paths.outDir))
  await assert.rejects(() => call(tools, "init", {}), /already exists/)
  const reinit = await call(tools, "init", { title: "Reset", overwrite: true })
  assert.equal(reinit.slides, 0)

  const applied = await call(tools, "apply", { ops: sampleSlideOps() })
  assert.equal(applied.applied, 2)
  assert.equal(applied.dryRun, false)
  assert.deepEqual(applied.outputs, { pptx: "decks/main/out/deck.pptx", review: "decks/main/out/review.html" })
  assert.equal(applied.remainingOpenAnnotations, 0)
  assert.ok(await exists(paths.pptxPath))
  assert.ok(await exists(paths.reviewPath))
  assert.ok(await exists(paths.buildInfoPath))
  const buildInfo = JSON.parse(await fs.readFile(paths.buildInfoPath, "utf8"))
  assert.match(buildInfo.revision, /^[0-9a-f]{10}$/)
  assert.equal(buildInfo.revision, applied.revision)
  assert.ok(buildInfo.builtAt)
  assert.equal(buildInfo.pluginVersion, "0.1.0")
  assert.ok((await fs.readFile(paths.reviewPath, "utf8")).includes('"buildInfo":{"revision"'))
  assert.equal(JSON.parse(await fs.readFile(paths.specPath, "utf8")).slides.length, 2)

  const overview = await call(tools, "inspect")
  assert.equal(overview.deck, "main")
  assert.deepEqual(overview.counts, { slides: 2, totalSlides: 2, elements: 11, totalElements: 11, openAnnotations: 0 })
  assert.equal(overview.theme.accent, "2563EB")
  assert.deepEqual(overview.slides[1].elements.find((e) => e.id === "s02.kpi1").box, [7.6, 1.78, 2.1, 0.6])
  assert.equal(overview.slides[1].elements.find((e) => e.id === "s02.kpi1").text, "42%")
  assert.equal(overview.slides[1].elements.find((e) => e.id === "s02.chart").chart.chartType, "bar")

  const one = await call(tools, "inspect", { element: "s02.kpi1" })
  assert.equal(one.slide, "s02")
  assert.equal(one.element.fontSize, 30)
  assert.equal(one.element.color, "accent")

  const query = await call(tools, "inspect", { query: "kpi" })
  assert.equal(query.counts.slides, 1)
  assert.deepEqual(query.slides[0].elements.map((e) => e.id), ["s02.kpi1", "s02.kpi1.label"])
  assert.equal("theme" in query, false)

  const slide1 = await call(tools, "inspect", { slide: "s01" })
  assert.equal(slide1.slides.length, 1)
  assert.equal(slide1.slides[0].notes, "开场备注")
  assert.equal("theme" in slide1, false)
  await assert.rejects(() => call(tools, "inspect", { slide: "s99" }), /slide "s99" was not found/)
  await assert.rejects(() => call(tools, "inspect", { element: "s99" }), /element "s99" was not found/)

  const a1 = await call(tools, "annotations", { action: "add", author: "dev", target: "s02.kpi1", instruction: "数字改为 47%" })
  assert.equal(a1.annotation.id, "a-0001")
  assert.equal(a1.annotation.slide, "s02")
  assert.equal(a1.openCount, 1)
  assert.ok((await fs.readFile(paths.reviewPath, "utf8")).includes("数字改为 47%"))
  const a2 = await call(tools, "annotations", { action: "add", author: "dev", target: "s01.title", kind: "question", instruction: "年份对吗？" })
  assert.equal(a2.annotation.id, "a-0002")
  const a3 = await call(tools, "annotations", { action: "add", author: "dev", slide: "s02", kind: "note", instruction: "整页再简洁一点" })
  assert.equal(a3.annotation.target, null)

  const open = await call(tools, "annotations", { action: "list" })
  assert.equal(open.count, 3)
  assert.deepEqual(open.annotations.map((a) => a.id), ["a-0001", "a-0002", "a-0003"])

  const withCounts = await call(tools, "inspect", { query: "kpi" })
  assert.equal(withCounts.slides[0].elements.find((e) => e.id === "s02.kpi1").openAnnotations, 1)
  assert.equal(withCounts.counts.openAnnotations, 3)

  const specBeforeDryRun = await fs.readFile(paths.specPath, "utf8")
  const dry = await call(tools, "apply", {
    dryRun: true,
    ops: [
      { op: "set_text", id: "s02.kpi1", text: "47%" },
      { op: "set_style", selector: { role: "kpi" }, set: { color: "accent2" } },
    ],
  })
  assert.equal(dry.dryRun, true)
  assert.equal(dry.applied, 2)
  assert.deepEqual(dry.changed, ["s02.kpi1"])
  assert.equal(await fs.readFile(paths.specPath, "utf8"), specBeforeDryRun)

  const edited = await call(tools, "apply", {
    ops: [
      { op: "set_text", id: "s02.kpi1", text: "47%" },
      { op: "set_style", selector: { role: "kpi" }, set: { color: "accent2" } },
      { op: "set_style", selector: { type: "text", role: "title" }, set: { fontSize: 34 } },
    ],
  })
  assert.equal(edited.applied, 3)
  assert.deepEqual(edited.changed, ["s02.kpi1", "s01.title", "s02.title"])
  assert.equal(edited.remainingOpenAnnotations, 3)
  const savedSpec = JSON.parse(await fs.readFile(paths.specPath, "utf8"))
  assert.equal(savedSpec.slides[1].elements.find((e) => e.id === "s02.kpi1").text, "47%")
  assert.equal(savedSpec.slides[1].elements.find((e) => e.id === "s02.kpi1").color, "accent2")
  assert.equal(savedSpec.slides[0].elements.find((e) => e.id === "s01.title").fontSize, 34)

  const replied = await call(tools, "annotations", { action: "reply", id: "a-0002", author: "model", text: "年份沿用 2026 财年" })
  assert.equal(replied.annotation.replies[0].text, "年份沿用 2026 财年")
  const resolved = await call(tools, "annotations", { action: "resolve", id: "a-0001", resolution: "已改为 47%" })
  assert.equal(resolved.annotation.status, "resolved")
  assert.equal(resolved.annotation.resolution, "已改为 47%")
  assert.equal(resolved.openCount, 2)
  const deleted = await call(tools, "annotations", { action: "delete", id: "a-0003" })
  assert.equal(deleted.deleted, "a-0003")
  assert.equal(deleted.openCount, 1)

  const rendered = await call(tools, "render")
  assert.equal(rendered.slideCount, 2)
  assert.equal(rendered.elementCount, 11)
  assert.match(rendered.revision, /^[0-9a-f]{10}$/)
  assert.notEqual(rendered.revision, buildInfo.revision) // spec was edited after the first build
  const finalBuild = JSON.parse(await fs.readFile(paths.buildInfoPath, "utf8"))
  assert.equal(finalBuild.revision, rendered.revision)
  assert.deepEqual(rendered.outputs, { pptx: "decks/main/out/deck.pptx", review: "decks/main/out/review.html" })
  assert.deepEqual(rendered.warnings, [])
})

test("dryRun validates, empty decks cannot render, and failed ops do not write files", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  await call(tools, "init", {})
  const paths = getDeckPaths(baseDir, "main")

  const dry = await call(tools, "apply", { dryRun: true, ops: [{ op: "set_theme", set: { accent: "DC2626" } }] })
  assert.equal(dry.dryRun, true)
  assert.deepEqual(dry.changed, ["accent"])
  await assert.rejects(() => call(tools, "apply", { ops: [{ op: "set_theme", set: { accent: "DC2626" } }] }), /Deck has no slides yet/)
  const specOnDisk = JSON.parse(await fs.readFile(paths.specPath, "utf8"))
  assert.equal(specOnDisk.theme.accent, "2563EB") // unchanged
  await assert.rejects(() => call(tools, "render"), /Deck has no slides yet/)

  await call(tools, "apply", { ops: sampleSlideOps() })
  const before = await fs.readFile(paths.specPath, "utf8")
  await assert.rejects(
    () => call(tools, "apply", { ops: [{ op: "set_text", id: "s02.kpi1", text: "47%" }, { op: "set_text", id: "s02.nope", text: "x" }] }),
    /ops\[1\] set_text: element "s02\.nope" not found/,
  )
  assert.equal(await fs.readFile(paths.specPath, "utf8"), before)
})

test("decks are isolated by name and invalid deck names are rejected", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  await call(tools, "init", { deck: "q4", title: "Q4 Review" })
  await call(tools, "apply", { deck: "q4", ops: sampleSlideOps().slice(0, 1) })
  const inspected = await call(tools, "inspect", { deck: "q4" })
  assert.equal(inspected.counts.slides, 1)
  await assert.rejects(() => call(tools, "inspect", {}), /deck spec for "main"/)
  await assert.rejects(() => call(tools, "init", { deck: "../evil" }), /Invalid deck name/)
  await assert.rejects(() => call(tools, "init", { deck: "con" }), /reserved on Windows/)
  await assert.rejects(() => call(tools, "inspect", { deck: "a/b" }), /Invalid deck name/)
  assert.equal(JSON.parse(await fs.readFile(getDeckPaths(baseDir, "q4").specPath, "utf8")).meta.title, "Q4 Review")
})

test("annotations tool validates inputs and reports errors clearly", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  await call(tools, "init", {})
  assert.equal((await call(tools, "annotations", { action: "list" })).count, 0)
  await assert.rejects(() => call(tools, "annotations", { action: "add", instruction: "x" }), /needs a target element id/)
  await assert.rejects(() => call(tools, "annotations", { action: "add", target: "s99.x", instruction: "x" }), /not found in the deck spec/)
  await assert.rejects(() => call(tools, "annotations", { action: "add", slide: "s99", instruction: "x" }), /slide "s99" was not found/)
  await assert.rejects(() => call(tools, "annotations", { action: "add", target: "s01.title", instruction: "  " }), /non-empty string/)
  await assert.rejects(() => call(tools, "annotations", { action: "resolve", id: "a-9999" }), /annotation "a-9999" not found/)
  await assert.rejects(() => call(tools, "annotations", { action: "bogus" }), /unknown annotations action/)
  await call(tools, "apply", { ops: sampleSlideOps() })
  await assert.rejects(() => call(tools, "annotations", { action: "add", target: "s02.kpi1", slide: "s01", instruction: "x" }), /does not contain element/)
})

test("annotations.json survives a missing file and store creates defaults on load", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  await call(tools, "init", {})
  const paths = getDeckPaths(baseDir, "main")
  await fs.rm(paths.annotationsPath)
  assert.equal((await call(tools, "annotations", { action: "list" })).count, 0)
  assert.equal(await exists(path.join(baseDir, "decks", "main")), true)
})

test("part annotations: add with part, list, apply with focused ops, resolve", async () => {
  const baseDir = await makeTempDir()
  const tools = makeTools(baseDir)
  await call(tools, "init", {})
  await call(tools, "apply", { ops: sampleSlideOps() })

  const a1 = await call(tools, "annotations", { action: "add", author: "dev", target: "s02.chart", part: "value:1", instruction: "第二个数值 20 改为 25" })
  assert.equal(a1.annotation.part, "value:1")
  assert.equal(a1.annotation.target, "s02.chart")
  const a2 = await call(tools, "annotations", { action: "add", author: "dev", target: "s02.chart", part: "label:2", instruction: "Q3 改成“回款”" })
  assert.equal(a2.annotation.part, "label:2")
  const a3 = await call(tools, "annotations", { action: "add", author: "dev", target: "s02.table", part: "cell:2,1", instruction: "流程嵌入改为“流程自动化”" })
  assert.equal(a3.annotation.part, "cell:2,1")

  await assert.rejects(
    () => call(tools, "annotations", { action: "add", target: "s02.chart", part: "value:9", instruction: "x" }),
    /out of range for chart/,
  )
  await assert.rejects(
    () => call(tools, "annotations", { action: "add", target: "s02.kpi1", part: "value:0", instruction: "x" }),
    /only supported for chart and table/,
  )

  const open = await call(tools, "annotations", { action: "list" })
  assert.equal(open.count, 3)
  assert.deepEqual(open.annotations.map((a) => a.part), ["value:1", "label:2", "cell:2,1"])
  assert.ok((await fs.readFile(getDeckPaths(baseDir, "main").reviewPath, "utf8")).includes('"part":"value:1"'))

  const inspected = await call(tools, "inspect", { element: "s02.chart" })
  assert.deepEqual(inspected.element.values, [12, 20, 31, 44])
  assert.equal(inspected.openAnnotations, 2)

  const edited = await call(tools, "apply", {
    ops: [
      { op: "set_chart_point", id: "s02.chart", index: 1, value: 25 },
      { op: "set_chart_point", id: "s02.chart", index: 2, label: "回款" },
      { op: "set_table_cell", id: "s02.table", row: 2, col: 1, text: "流程自动化" },
    ],
  })
  assert.equal(edited.applied, 3)
  assert.deepEqual(edited.changed, ["s02.chart", "s02.table"])
  assert.equal(edited.remainingOpenAnnotations, 3)

  const after = await call(tools, "inspect", { element: "s02.chart" })
  assert.deepEqual(after.element.values, [12, 25, 31, 44])
  assert.deepEqual(after.element.labels, ["Q1", "Q2", "回款", "Q4"])
  const table = await call(tools, "inspect", { element: "s02.table" })
  assert.equal(table.element.rows[2][1], "流程自动化")

  for (const id of ["a-0001", "a-0002", "a-0003"]) {
    await call(tools, "annotations", { action: "resolve", id, resolution: "done" })
  }
  assert.equal((await call(tools, "annotations", { action: "list" })).count, 0)
  // resolved annotations keep their part history
  const all = await call(tools, "annotations", { action: "list", status: "all" })
  assert.deepEqual(all.annotations.map((a) => a.part), ["value:1", "label:2", "cell:2,1"])
})
