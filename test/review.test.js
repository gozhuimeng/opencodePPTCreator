import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import path from "node:path"
import { addAnnotation } from "../src/annotations.js"
import { REVIEW_CLIENT_SCRIPT } from "../src/review-client.js"
import { generateReviewHtml } from "../src/review.js"
import { createReviewServer } from "../src/review-server.js"
import { getDeckPaths } from "../src/store.js"
import { createDeckTools } from "../src/tools.js"
import { makeBaseSpec, makeTempDir, TINY_PNG_BASE64 } from "./support/helpers.js"

function embeddedData(html) {
  const match = /window\.__PPT_DECK_REVIEW__ = ([\s\S]*?);<\/script>/.exec(html)
  assert.ok(match, "embedded review data not found")
  return JSON.parse(match[1])
}

test("generateReviewHtml embeds spec + annotations safely and ships valid client script", () => {
  const spec = makeBaseSpec()
  spec.meta.title = '标题 </script><script>alert("x")</script> & more'
  const { doc } = addAnnotation({ version: 1, annotations: [] }, spec, { target: "s02.kpi1", author: "dev", instruction: "改为 47%" })
  const html = generateReviewHtml(spec, doc, { assetBase: "../" })

  for (const marker of ['id="annotation-form"', 'id="slides"', 'id="annotation-list"', 'id="status-pill"', 'id="download-json"', 'id="quick-tags"']) {
    assert.ok(html.includes(marker), `missing ${marker}`)
  }
  assert.equal(html.includes('</script><script>alert("x")'), false)
  const data = embeddedData(html)
  assert.equal(data.spec.meta.title, spec.meta.title)
  assert.equal(data.annotations.annotations.length, 1)
  assert.equal(data.annotations.annotations[0].target, "s02.kpi1")
  assert.equal(data.assetBase, "../")
  assert.equal(data.spec.slides.length, 2)

  assert.equal(REVIEW_CLIENT_SCRIPT.includes("</script"), false)
  assert.doesNotThrow(() => new Function(REVIEW_CLIENT_SCRIPT))

  // Regression guards for the hover/selection overlay fix and responsive scaling.
  assert.equal(html.includes(".el:hover"), false)
  assert.equal(html.includes("z-index: 4"), false)
  assert.equal(html.includes("z-index: 6"), false)
  assert.ok(html.includes(".slide-overlay"))
  assert.ok(html.includes("pointer-events: none"))
  assert.ok(html.includes("transform: scale(var(--slide-scale, 1))"))
  assert.ok(html.includes("width: calc(1120px * var(--slide-scale, 1))"))
  // Sub-target annotation support in the client script.
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("selectPart"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("part-selected"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("cell:"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("ResizeObserver"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("part: state.selected && state.selectedPart ? state.selectedPart : null"))
  // Chart/table/text preview parity + auto refresh + favicon.
  assert.ok(html.includes('<link rel="icon" href="data:,">'))
  assert.ok(html.includes(".pie-dlabels"))
  assert.ok(html.includes(".line-point"))
  assert.ok(html.includes('id="build-badge"') && html.includes('id="sync-warning"') && html.includes(".sync-warning"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("renderBuildState"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("导出 rev "))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("与 PPTX 同步"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("element.showPercent !== undefined ? element.showPercent === true : element.showValue !== true"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("element.showValue !== false"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("palette[i % palette.length]"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("dataLabelFontSize"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("lineSpacing"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("pollForUpdates"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("setInterval(pollForUpdates, 2500)"))
  assert.ok(REVIEW_CLIENT_SCRIPT.includes("addEventListener(\"focus\", pollForUpdates)"))
})

test("review server reports deck/PPTX sync state and flags a stale export", async () => {
  const baseDir = await makeTempDir()
  const tools = Object.fromEntries(createDeckTools({ baseDir }).map((t) => [t.name, t]))
  await tools.init.execute({ title: "Sync Test" }, {})
  const spec = makeBaseSpec()
  await tools.apply.execute({ ops: spec.slides.map((slide) => ({ op: "add_slide", slide })) }, {})
  const paths = getDeckPaths(baseDir, "main")
  const build = JSON.parse(await fs.readFile(paths.buildInfoPath, "utf8"))
  const server = await createReviewServer({ baseDir, deck: "main", port: 0 })
  try {
    let state = await (await fetch(`${server.url}api/state`)).json()
    assert.equal(state.stale, false)
    assert.equal(state.build.revision, build.revision)
    assert.equal(state.currentRevision, build.revision)
    let embedded = embeddedData(await (await fetch(server.url)).text())
    assert.equal(embedded.stale, false)
    assert.equal(embedded.buildInfo.revision, build.revision)

    // Simulate an external deck.json edit without rebuilding the PPTX.
    const editedSpec = JSON.parse(await fs.readFile(paths.specPath, "utf8"))
    editedSpec.meta.title = "Changed without rebuild"
    await fs.writeFile(paths.specPath, JSON.stringify(editedSpec, null, 2))

    state = await (await fetch(`${server.url}api/state`)).json()
    assert.equal(state.stale, true)
    assert.notEqual(state.currentRevision, build.revision)
    assert.equal(state.build.revision, build.revision)
    embedded = embeddedData(await (await fetch(server.url)).text())
    assert.equal(embedded.stale, true)
    assert.equal(embedded.currentRevision, state.currentRevision)

    // Rebuilding with the CLI/tool clears the stale flag and produces a new revision.
    const rendered = JSON.parse((await tools.render.execute({}, {})).content)
    assert.equal(rendered.revision, state.currentRevision)
    state = await (await fetch(`${server.url}api/state`)).json()
    assert.equal(state.stale, false)
    assert.equal(state.build.revision, state.currentRevision)
  } finally {
    await server.close()
  }
})

test("review server persists part annotations and rejects invalid parts", async () => {
  const baseDir = await makeTempDir()
  const tools = Object.fromEntries(createDeckTools({ baseDir }).map((t) => [t.name, t]))
  await tools.init.execute({ title: "Part Review Test" }, {})
  const spec = makeBaseSpec()
  await tools.apply.execute({ ops: spec.slides.map((slide) => ({ op: "add_slide", slide })) }, {})
  const paths = getDeckPaths(baseDir, "main")
  const server = await createReviewServer({ baseDir, deck: "main", port: 0 })
  try {
    const post = async (body) => {
      const res = await fetch(`${server.url}api/annotations/add`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) })
      return { status: res.status, body: await res.json() }
    }
    const add = await post({ target: "s02.chart", part: "value:1", kind: "change_request", author: "dev", instruction: "20 改成 25" })
    assert.equal(add.status, 200)
    assert.equal(add.body.annotation.part, "value:1")
    assert.equal(add.body.annotation.target, "s02.chart")
    assert.equal(add.body.annotation.slide, "s02")

    const cell = await post({ target: "s02.table", part: "cell:2,1", author: "dev", instruction: "改为流程自动化" })
    assert.equal(cell.status, 200)
    assert.equal(cell.body.annotation.part, "cell:2,1")
    assert.equal(cell.body.annotation.id, "a-0002")

    const badIndex = await post({ target: "s02.chart", part: "value:9", instruction: "x" })
    assert.equal(badIndex.status, 400)
    assert.match(badIndex.body.error, /out of range for chart "s02\.chart"/)

    const badKind = await post({ target: "s02.table", part: "value:0", instruction: "x" })
    assert.equal(badKind.status, 400)
    assert.match(badKind.body.error, /not valid for table "s02\.table"/)

    const badElement = await post({ target: "s02.kpi1", part: "value:0", instruction: "x" })
    assert.equal(badElement.status, 400)
    assert.match(badElement.body.error, /only supported for chart and table/)

    const onDisk = JSON.parse(await fs.readFile(paths.annotationsPath, "utf8"))
    assert.deepEqual(onDisk.annotations.map((a) => a.part), ["value:1", "cell:2,1"])

    const listed = JSON.parse((await tools.annotations.execute({ action: "list" }, {})).content)
    assert.equal(listed.count, 2)
    assert.equal(listed.annotations[0].part, "value:1")
    assert.equal(listed.annotations[1].part, "cell:2,1")
  } finally {
    await server.close()
  }
})

test("review server serves state/html, persists annotation mutations and protects assets", async () => {
  const baseDir = await makeTempDir()
  const tools = Object.fromEntries(createDeckTools({ baseDir }).map((t) => [t.name, t]))
  await tools.init.execute({ title: "Review Test" }, {})
  const spec = makeBaseSpec()
  await tools.apply.execute({ ops: spec.slides.map((slide) => ({ op: "add_slide", slide })) }, {})
  const paths = getDeckPaths(baseDir, "main")

  await fs.mkdir(path.join(paths.deckDir, "assets"), { recursive: true })
  await fs.writeFile(path.join(paths.deckDir, "assets", "pic.png"), Buffer.from(TINY_PNG_BASE64, "base64"))
  await fs.writeFile(path.join(baseDir, "secret.png"), Buffer.from(TINY_PNG_BASE64, "base64"))

  const server = await createReviewServer({ baseDir, deck: "main", port: 0 })
  try {
    assert.match(server.url, /^http:\/\/127\.0\.0\.1:\d+\/$/)

    const stateRes = await fetch(`${server.url}api/state`)
    assert.equal(stateRes.status, 200)
    const state = await stateRes.json()
    assert.equal(state.deck, "main")
    assert.equal(state.spec.slides.length, 2)
    assert.deepEqual(state.annotations.annotations, [])

    const favicon = await fetch(`${server.url}favicon.ico`)
    assert.equal(favicon.status, 204)
    assert.equal((await favicon.text()).length, 0)

    const pageRes = await fetch(server.url)
    assert.equal(pageRes.status, 200)
    assert.match(pageRes.headers.get("content-type"), /text\/html/)
    const html = await pageRes.text()
    assert.equal(embeddedData(html).assetBase, "/assets/")

    const addRes = await fetch(`${server.url}api/annotations/add`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ target: "s02.kpi1", kind: "change_request", author: "dev", instruction: "数字改为 47%" }),
    })
    assert.equal(addRes.status, 200)
    const added = await addRes.json()
    assert.equal(added.annotation.id, "a-0001")
    assert.equal(added.annotation.slide, "s02")
    assert.equal(added.annotations.length, 1)
    const onDisk = JSON.parse(await fs.readFile(paths.annotationsPath, "utf8"))
    assert.equal(onDisk.annotations[0].instruction, "数字改为 47%")
    const refreshed = embeddedData(await (await fetch(server.url)).text())
    assert.equal(refreshed.annotations.annotations.length, 1)
    assert.equal(refreshed.annotations.annotations[0].instruction, "数字改为 47%")

    const slideNoteRes = await fetch(`${server.url}api/annotations/add`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ slide: "s01", kind: "note", author: "dev", instruction: "整页批注" }),
    })
    assert.equal(slideNoteRes.status, 200)
    const second = await slideNoteRes.json()
    assert.equal(second.annotation.target, null)
    assert.equal(second.annotation.id, "a-0002")

    const badRes = await fetch(`${server.url}api/annotations/add`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ target: "s99.nope", instruction: "x" }),
    })
    assert.equal(badRes.status, 400)
    assert.match((await badRes.json()).error, /not found in the deck spec/)

    const badJson = await fetch(`${server.url}api/annotations/add`, { method: "POST", headers: { "Content-Type": "application/json" }, body: "{" })
    assert.equal(badJson.status, 400)

    const replyRes = await fetch(`${server.url}api/annotations/reply`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: "a-0001", text: "下标也改成中文" }),
    })
    assert.equal(replyRes.status, 200)
    assert.equal((await replyRes.json()).annotation.replies[0].text, "下标也改成中文")

    const resolveRes = await fetch(`${server.url}api/annotations/resolve`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: "a-0002" }),
    })
    assert.equal(resolveRes.status, 200)
    assert.equal((await resolveRes.json()).annotation.status, "resolved")

    // Annotation written by the review page is visible to the model-facing tool.
    const listed = JSON.parse((await tools.annotations.execute({ action: "list" }, {})).content)
    assert.equal(listed.count, 1)
    assert.equal(listed.annotations[0].instruction, "数字改为 47%")

    const deleteRes = await fetch(`${server.url}api/annotations/delete`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: "a-0001" }),
    })
    assert.equal(deleteRes.status, 200)
    assert.equal((await deleteRes.json()).annotations.length, 1)

    const assetRes = await fetch(`${server.url}assets/assets/pic.png`)
    assert.equal(assetRes.status, 200)
    assert.equal(assetRes.headers.get("content-type"), "image/png")
    assert.deepEqual(Buffer.from(await assetRes.arrayBuffer()), Buffer.from(TINY_PNG_BASE64, "base64"))

    const escapes = [
      `${server.url}assets/..%2Fsecret.png`,
      `${server.url}assets/assets%2F..%2F..%2Fsecret.png`,
      `${server.url}assets/..%2Fdeck.json`,
      `${server.url}assets/assets%2Fpic.png%00`,
      `${server.url}assets/missing.png`,
    ]
    for (const url of escapes) {
      const res = await fetch(url)
      assert.equal(res.status, 404, `expected 404 for ${url}`)
    }

    const missing = await fetch(`${server.url}api/unknown`)
    assert.equal(missing.status, 404)
  } finally {
    await server.close()
  }
})
