import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import JSZip from "jszip"
import { compilePptx } from "../src/compiler.js"
import { applyOps } from "../src/ops.js"
import { makeBaseSpec, makeTempDir, TINY_PNG_BASE64 } from "./support/helpers.js"

async function shapeNamesBySlide(pptxPath) {
  const zip = await JSZip.loadAsync(await fs.readFile(pptxPath))
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => Number(a.match(/slide(\d+)\.xml/)[1]) - Number(b.match(/slide(\d+)\.xml/)[1]))
  const result = []
  for (const file of slideFiles) {
    const xml = await zip.file(file).async("string")
    const names = [...xml.matchAll(/<p:cNvPr[^>]*name="([^"]*)"/g)].map((m) => m[1]).filter(Boolean)
    result.push({ file, xml, names })
  }
  return { zip, slides: result }
}

test("compilePptx writes native objects named by element id, plus notes and charts", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const outPath = path.join(dir, "out", "deck.pptx")
  const stats = await compilePptx({ spec, deckDir: dir, outPath })
  assert.equal(stats.slideCount, 2)
  assert.equal(stats.elementCount, 11)
  assert.match(stats.revision, /^[0-9a-f]{10}$/)

  const { zip, slides } = await shapeNamesBySlide(outPath)
  const coreXml = await zip.file("docProps/core.xml").async("string")
  assert.ok(coreXml.includes(`rev ${stats.revision}`), "PPTX subject/metadata should embed the deck spec revision")
  assert.ok(coreXml.includes("opencode-ppt-creator"))
  assert.equal(slides.length, 2)
  assert.deepEqual(slides[0].names, ["s01.title", "s01.subtitle", "s01.accent", "s01.footer"])
  assert.deepEqual(slides[1].names, [
    "s02.title",
    "s02.bullets",
    "s02.card1",
    "s02.kpi1",
    "s02.kpi1.label",
    "s02.table",
    "s02.chart",
  ])
  // Table and chart are stored as native graphicFrame objects, not pictures.
  assert.match(slides[1].xml, /<p:graphicFrame>/)
  assert.match(slides[1].xml, /chart/)
  assert.ok(Object.keys(zip.files).some((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name)))

  const notes = Object.keys(zip.files).filter((name) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(name))
  assert.ok(notes.length >= 1)
  const notesXml = (await Promise.all(notes.map((name) => zip.file(name).async("string")))).join("\n")
  assert.ok(notesXml.includes("开场备注"))
})

test("compilePptx supports inline and file images, and pie/line chart types", async () => {
  const dir = await makeTempDir()
  await fs.mkdir(path.join(dir, "assets"), { recursive: true })
  const png = Buffer.from(TINY_PNG_BASE64, "base64")
  await fs.writeFile(path.join(dir, "assets", "pixel.png"), png)

  let spec = makeBaseSpec()
  spec = applyOps(spec, [
    { op: "add", slide: "s02", element: { id: "s02.pic.inline", type: "image", x: 10.2, y: 3.5, w: 1, h: 0.8, data: `data:image/png;base64,${TINY_PNG_BASE64}`, alt: "pixel" } },
    { op: "add", slide: "s02", element: { id: "s02.pic.file", type: "image", x: 11.5, y: 3.5, w: 1, h: 0.8, path: "assets/pixel.png" } },
  ]).spec

  for (const chartType of ["bar", "line", "pie"]) {
    const chartSpec = applyOps(spec, [{ op: "set_style", id: "s02.chart", set: { chartType, chartColors: ["accent", "accent2", "accent3"] } }]).spec
    const outPath = path.join(dir, "out", `deck-${chartType}.pptx`)
    await compilePptx({ spec: chartSpec, deckDir: dir, outPath })
    const { slides } = await shapeNamesBySlide(outPath)
    assert.ok(slides[1].names.includes("s02.pic.inline"))
    assert.ok(slides[1].names.includes("s02.pic.file"))
    assert.ok(slides[1].names.includes("s02.chart"))
  }
})

test("normalizeChartCategoryRefs converts bar multiLvlStrRef categories to strRef", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const outPath = path.join(dir, "out", "deck.pptx")
  await compilePptx({ spec, deckDir: dir, outPath })
  const zip = await JSZip.loadAsync(await fs.readFile(outPath))
  const chartFiles = Object.keys(zip.files).filter((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))
  assert.ok(chartFiles.length >= 1)
  for (const file of chartFiles) {
    const xml = await zip.file(file).async("string")
    assert.equal(xml.includes("multiLvlStrRef"), false, `${file} still has multiLvlStrRef`)
  }
  const barChart = await zip.file(chartFiles[0]).async("string")
  assert.match(barChart, /<c:barChart>/)
  // values [12,20,31,44] -> fixed axis 0..50 step 10 shared with the previews
  assert.match(barChart, /<c:valAx>[\s\S]*?<c:scaling><c:orientation val="minMax"\/><c:max val="50"\/><c:min val="0"\/>\s*<\/c:scaling>[\s\S]*?<c:majorUnit val="10"\/>/)
  assert.ok(barChart.includes('<a:srgbClr val="64748B"/>'))
  assert.match(barChart, /<c:cat>\s*<c:strRef>/)
  assert.match(barChart, /<c:strCache><c:ptCount val="4"\/>/)
  for (const label of ["Q1", "Q2", "Q3", "Q4"]) assert.ok(barChart.includes(`<c:v>${label}</c:v>`))
})

test("compilePptx maps chart label/legend options and text spacing to OOXML", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  chart.chartType = "pie"
  chart.showPercent = false
  chart.showValue = true
  chart.showCategoryName = true
  chart.showSeriesName = true
  chart.legendFontSize = 18
  chart.dataLabelFontSize = 14
  chart.legendColor = "accent"
  chart.dataLabelColor = "DC2626"
  const bullets = spec.slides[1].elements.find((e) => e.id === "s02.bullets")
  bullets.lineSpacing = 28
  bullets.paraSpaceBefore = 4
  bullets.paraSpaceAfter = 12
  spec.slides[1].elements[0].lineSpacingMultiple = 1.5

  const outPath = path.join(dir, "out", "deck.pptx")
  await compilePptx({ spec, deckDir: dir, outPath })
  const zip = await JSZip.loadAsync(await fs.readFile(outPath))
  const chartXmls = await Promise.all(
    Object.keys(zip.files)
      .filter((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))
      .map((name) => zip.file(name).async("string")),
  )
  const chartXml = chartXmls.find((xml) => xml.includes("<c:pieChart>"))
  assert.ok(chartXml, "pie chart part not found")
  assert.match(chartXml, /<c:showVal val="1"\/>/)
  assert.match(chartXml, /<c:showPercent val="0"\/>/)
  assert.match(chartXml, /<c:showCatName val="1"\/>/)
  assert.match(chartXml, /<c:showSerName val="1"\/>/)
  assert.match(chartXml, /sz="1400"/) // dataLabelFontSize 14pt
  assert.match(chartXml, /sz="1800"/) // legendFontSize 18pt
  assert.ok(chartXml.includes("DC2626")) // dataLabelColor
  assert.ok(chartXml.includes("2563EB")) // legendColor = accent

  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => Number(a.match(/slide(\d+)\.xml/)[1]) - Number(b.match(/slide(\d+)\.xml/)[1]))
  const slideXml = await zip.file(slideFiles[1]).async("string")
  assert.match(slideXml, /<a:lnSpc><a:spcPts val="2800"\/><\/a:lnSpc>/)
  assert.match(slideXml, /<a:spcBef><a:spcPts val="400"\/><\/a:spcBef>/)
  assert.match(slideXml, /<a:spcAft><a:spcPts val="1200"\/><\/a:spcAft>/)
  assert.match(slideXml, /<a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc>/) // s02.title lineSpacingMultiple 1.5

  // bar/line showValue:false is respected in export
  const dir2 = await makeTempDir()
  const spec2 = makeBaseSpec()
  spec2.slides[1].elements.find((e) => e.id === "s02.chart").showValue = false
  const out2 = path.join(dir2, "out", "deck.pptx")
  await compilePptx({ spec: spec2, deckDir: dir2, outPath: out2 })
  const zip2 = await JSZip.loadAsync(await fs.readFile(out2))
  const barXml = await Promise.all(
    Object.keys(zip2.files)
      .filter((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))
      .map((name) => zip2.file(name).async("string")),
  ).then((list) => list.find((xml) => xml.includes("<c:barChart>")))
  assert.ok(barXml, "bar chart part not found")
  assert.match(barXml, /<c:showVal val="0"\/>/)
})

test("compilePptx rejects invalid specs", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  spec.slides[1].elements[3].x = 99
  await assert.rejects(() => compilePptx({ spec, deckDir: dir, outPath: path.join(dir, "out", "bad.pptx") }), /Invalid deck spec/)

  const unnormalized = makeBaseSpec()
  assert.equal(unnormalized.theme.bg, "FFFFFF")
})
