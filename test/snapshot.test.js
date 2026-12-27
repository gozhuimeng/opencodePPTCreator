import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import { renderSlideSvg, snapshotSlide, wrapText } from "../src/snapshot.js"
import { getDeckPaths } from "../src/store.js"
import { createDeckTools } from "../src/tools.js"
import { makeBaseSpec, makeTempDir, TINY_PNG_BASE64 } from "./support/helpers.js"

function pngSize(buffer) {
  // PNG signature + IHDR: width/height are big-endian uint32 at offsets 16 and 20.
  assert.equal(buffer.subarray(0, 8).toString("hex"), "89504e470d0a1a0a")
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) }
}

test("wrapText wraps CJK and ASCII by measured width and keeps paragraphs", () => {
  assert.deepEqual(wrapText("hello world", 20, 60), ["hello", "world"])
  const lines = wrapText("一二三四五六", 16, 50)
  assert.ok(lines.length >= 2)
  assert.equal(lines.join(""), "一二三四五六")
  assert.deepEqual(wrapText("a\n\nb", 12, 100), ["a", "", "b"])
})

test("renderSlideSvg draws background, text, table, chart, image and escapes XML", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  spec.slides[1].elements[1].text = ["中文 <标签> & \"引号\"", "第二行"]
  spec.slides[1].elements.push({
    id: "s02.pic",
    type: "image",
    x: 10.2,
    y: 3.5,
    w: 1,
    h: 0.8,
    data: `data:image/png;base64,${TINY_PNG_BASE64}`,
  })
  const slide = spec.slides[1]
  const svg = await renderSlideSvg({ spec, slide, deckDir: dir })
  assert.ok(svg.startsWith("<svg "))
  assert.ok(svg.includes('viewBox="0 0 1280 720"'))
  assert.ok(svg.includes('fill="#FFFFFF"')) // light theme background
  assert.ok(svg.includes("中文 &lt;标签&gt; &amp; &quot;引号&quot;"))
  assert.ok(svg.includes("<clipPath"))
  assert.ok(svg.includes("42%"))
  assert.ok(svg.includes("阶段"))
  assert.ok(svg.includes("<rect"))
  assert.ok(svg.includes(`href="data:image/png;base64,${TINY_PNG_BASE64}"`))
  assert.ok(svg.includes("<polygon") === false) // bar chart uses rects, not the line area polygon
  assert.equal((svg.match(/<svg /g) || []).length, 1)
})

test("renderSlideSvg covers pie and line charts plus missing images", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const slide = spec.slides[1]
  slide.elements.find((e) => e.id === "s02.chart").chartType = "pie"
  slide.elements.push({ id: "s02.line", type: "chart", x: 0.8, y: 3.4, w: 4, h: 1.8, chartType: "line", labels: ["a", "b", "c", "d"], values: [3, 7, 5, 9] })
  slide.elements.push({ id: "s02.missing", type: "image", x: 5, y: 3.4, w: 1, h: 1, path: "assets/nope.png" })

  const svg = await renderSlideSvg({ spec, slide, deckDir: dir })
  assert.ok(svg.includes("<clipPath"))
  // pie uses a circle for single value, otherwise paths; four slices => path elements
  assert.ok(svg.includes("<path d=\"M "))
  assert.ok(svg.includes("<polyline"))
  assert.ok(svg.includes("<circle"))
  assert.ok(svg.includes("image not found"))
})

test("bar preview uses per-bar chartColors like the exported PPTX, single color stays single", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const svg = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  const barFills = [...svg.matchAll(/<rect [^>]*fill="(#[0-9A-F]{6})" rx="1\.5"\/>/g)].map((m) => m[1])
  assert.deepEqual(barFills, ["#2563EB", "#10B981", "#F59E0B", "#64748B"])

  spec.slides[1].elements.find((e) => e.id === "s02.chart").chartColors = ["accent"]
  const single = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  const singleFills = [...single.matchAll(/<rect [^>]*fill="(#[0-9A-F]{6})" rx="1\.5"\/>/g)].map((m) => m[1])
  assert.deepEqual(singleFills, ["#2563EB", "#2563EB", "#2563EB", "#2563EB"])
})

test("bar and line previews respect showValue", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  const withLabels = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.ok(withLabels.includes(">44<")) // data label (44 is not an axis tick: ticks are 0,10,20,30,40,50)
  checkAxisTicks(withLabels)
  chart.showValue = false
  const hidden = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.equal(hidden.includes(">44<"), false)
  assert.ok(hidden.includes(">Q2<"))
  assert.ok(hidden.includes(">50<")) // y-axis tick remains when data labels are hidden

  chart.chartType = "line"
  chart.showValue = true
  const lineLabels = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.ok(lineLabels.includes(">44<"))
  assert.ok(lineLabels.includes("<polyline"))
  checkAxisTicks(lineLabels)
  chart.showValue = false
  const lineHidden = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.equal(lineHidden.includes(">44<"), false)
  assert.ok(lineHidden.includes("<polyline"))
  assert.ok(lineHidden.includes(">50<"))
})

function checkAxisTicks(svg) {
  // values [12,20,31,44] -> deterministic axis 0..50 step 10 (same vals written into the PPTX)
  for (const tick of ["0", "10", "20", "30", "40", "50"]) {
    assert.ok(svg.includes(`>${tick}</text>`), `missing y-axis tick ${tick}`)
  }
  assert.ok(svg.includes('stroke-width="1"') && svg.includes(">50</text>"))
}

test("line chart first/last category labels anchor inward so they are not clipped", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  Object.assign(chart, { chartType: "line", labels: ["7月", "8月", "12月"], values: [10, 20, 15] })
  const svg = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  const attrsFor = (label) => {
    const match = new RegExp(`<text ([^>]*)>${label}</text>`).exec(svg)
    assert.ok(match, `missing label ${label}`)
    return match[1]
  }
  const first = attrsFor("7月")
  const middle = attrsFor("8月")
  const last = attrsFor("12月")
  assert.ok(!first.includes("text-anchor="), "first label should use the default start anchor")
  assert.ok(middle.includes('text-anchor="middle"'))
  assert.ok(last.includes('text-anchor="end"'))
})

test("pie preview draws percent/value/category labels and respects legend/data label styling", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  const chart = spec.slides[1].elements.find((e) => e.id === "s02.chart")
  Object.assign(chart, { chartType: "pie", labels: ["文本", "表格", "图表", "矩形"], values: [40, 25, 20, 15] })

  const defaultSvg = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  for (const label of ["40%", "25%", "20%", "15%"]) assert.ok(defaultSvg.includes(`>${label}<`), `missing ${label}`)
  assert.equal(defaultSvg.includes(">40<"), false)

  chart.showPercent = false
  chart.showValue = true
  const valuesOnly = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.ok(valuesOnly.includes(">40<"))
  assert.equal(valuesOnly.includes(">40%<"), false)

  // showValue:true without explicit showPercent shows only values (safe for older decks that set showValue on a pie).
  delete chart.showPercent
  const legacyValueOnly = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.ok(legacyValueOnly.includes(">40<"))
  assert.equal(legacyValueOnly.includes(">40%<"), false)
  chart.showPercent = false

  chart.showValue = false
  chart.showCategoryName = false
  const noLabels = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.equal(noLabels.includes(">40<"), false)

  chart.showCategoryName = true
  chart.showSeriesName = true
  chart.seriesName = "占比"
  chart.legendFontSize = 18
  chart.dataLabelFontSize = 14
  chart.legendColor = "accent"
  chart.dataLabelColor = "DC2626"
  const styled = await renderSlideSvg({ spec, slide: spec.slides[1], deckDir: dir })
  assert.ok(styled.includes(">占比 文本<"))
  assert.ok(styled.includes('font-size="24"')) // legend 18pt * 4/3
  assert.ok(styled.includes('font-size="18.67"')) // data label 14pt * 4/3
  assert.ok(styled.includes('fill="#2563EB"'))
  assert.ok(styled.includes('fill="#DC2626"'))
})

test("text preview honors lineSpacing / lineSpacingMultiple / paragraph spacing", async () => {
  const dir = await makeTempDir()
  const spec = makeBaseSpec()
  spec.slides = [
    {
      id: "s01",
      elements: [{ id: "t1", type: "text", x: 1, y: 1, w: 8, h: 4, fontSize: 16, text: ["第一行", "第二行"] }],
    },
  ]
  const baseline = async () => {
    const svg = await renderSlideSvg({ spec, slide: spec.slides[0], deckDir: dir })
    const ys = [...svg.matchAll(/<text [^>]*y="([\d.]+)"[^>]*>(第一行|第二行)<\/text>/g)].map((m) => ({ text: m[2], y: Number(m[1]) }))
    const first = ys.find((item) => item.text === "第一行")
    const second = ys.find((item) => item.text === "第二行")
    return second.y - first.y
  }
  const fontPx = 16 * (4 / 3)
  assert.ok(Math.abs((await baseline()) - fontPx * 1.25) < 0.05)

  spec.slides[0].elements[0].lineSpacing = 40
  assert.ok(Math.abs((await baseline()) - 40 * (4 / 3)) < 0.05)
  delete spec.slides[0].elements[0].lineSpacing

  spec.slides[0].elements[0].lineSpacingMultiple = 2
  assert.ok(Math.abs((await baseline()) - fontPx * 2) < 0.05)
  delete spec.slides[0].elements[0].lineSpacingMultiple

  spec.slides[0].elements[0].paraSpaceAfter = 20
  assert.ok(Math.abs((await baseline()) - (fontPx * 1.25 + 20 * (4 / 3))) < 0.05)
})

test("snapshotSlide writes a valid PNG of the requested size and the tool returns its path", async () => {
  const baseDir = await makeTempDir()
  const tools = Object.fromEntries(createDeckTools({ baseDir }).map((tool) => [tool.name, tool]))
  await tools.init.execute({ title: "Snapshot Test" }, {})
  await tools.apply.execute({ ops: makeBaseSpec().slides.map((slide) => ({ op: "add_slide", slide })) }, {})

  const first = await snapshotSlide({ baseDir, deck: "main", slide: "s02", scale: 1 })
  assert.equal(first.width, 1280)
  assert.equal(first.height, 720)
  const buffer = await fs.readFile(first.imagePath)
  assert.deepEqual(pngSize(buffer), { width: 1280, height: 720 })
  assert.ok(buffer.length > 1000)
  assert.equal(first.imagePath, path.join(getDeckPaths(baseDir, "main").outDir, "snapshots", "s02.png"))

  const half = await snapshotSlide({ baseDir, deck: "main", slide: "s01", scale: 0.5 })
  assert.deepEqual(pngSize(await fs.readFile(half.imagePath)), { width: 640, height: 360 })

  const result = await tools.snapshot.execute({ slide: "s02", scale: 1 }, {})
  const payload = JSON.parse(result.content)
  assert.equal(payload.deck, "main")
  assert.equal(payload.slide, "s02")
  assert.equal(payload.slideIndex, 1)
  assert.equal(payload.image, "decks/main/out/snapshots/s02.png")
  assert.equal(payload.width, 1280)
  assert.equal(payload.height, 720)
  assert.equal(payload.engine, "svg-preview")
  assert.match(payload.next, /read tool/)
  assert.equal(result.metadata.deck, "main")
  assert.ok((await fs.stat(path.join(baseDir, payload.image))).size > 1000)

  await assert.rejects(() => snapshotSlide({ baseDir, deck: "main", slide: "s99" }), /available slides: s01, s02/)
  await assert.rejects(() => snapshotSlide({ baseDir, deck: "main", slide: "s01", scale: 9 }), /scale must be a number between/)
  await assert.rejects(() => snapshotSlide({ baseDir, deck: "main", slide: "" }), /slide id is required/)
})
