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
