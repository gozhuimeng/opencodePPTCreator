import test from "node:test"
import assert from "node:assert/strict"
import fs from "node:fs/promises"
import { PLUGIN_ID, PLUGIN_VERSION } from "../src/constants.js"
import { createDeckPluginSetup } from "../src/plugin.js"
import { exists, makeTempDir } from "./support/helpers.js"

function fakeContext(directory) {
  const namespaces = []
  const added = []
  const ctx = {
    location: { directory },
    tool: {
      transform: async (callback) => {
        callback({
          namespace(ns) {
            namespaces.push(ns)
          },
          add(tool) {
            added.push(tool)
          },
        })
        return { dispose() {} }
      },
    },
  }
  return { ctx, namespaces, added }
}

test("plugin setup registers the ppt namespace and all six tools as codemode tools", async () => {
  const dir = await makeTempDir()
  const { ctx, namespaces, added } = fakeContext(dir)
  await createDeckPluginSetup()(ctx)
  assert.deepEqual(namespaces, [
    {
      name: "ppt",
      description:
        "Create, inspect, batch-edit, snapshot and annotate editable PowerPoint decks stored under decks/<name>/. Typical loop: ppt_init → ppt_apply (batch add_slide / elements / edits; auto-rebuilds out/deck.pptx + out/review.html) → ppt_snapshot + read the PNG to check visuals → ppt_annotations list (developer change requests) → one ppt_apply batch → ppt_annotations resolve.",
    },
  ])
  assert.deepEqual(added.map((t) => t.name), ["init", "inspect", "apply", "snapshot", "render", "annotations"])
  for (const tool of added) {
    assert.equal(tool.options.namespace, "ppt")
    assert.equal(tool.options.codemode, true)
    assert.equal(tool.input.type, "object")
  }
  // Registered executors are bound to the plugin's location directory.
  const init = added.find((t) => t.name === "init")
  const result = JSON.parse((await init.execute({ title: "From plugin" }, {})).content)
  assert.equal(result.deckDir, "decks/main")
  assert.ok(await exists(`${dir}/decks/main/deck.json`))
})

test("plugin logs its loaded version and stays in sync with package.json", async () => {
  const pkg = JSON.parse(await fs.readFile(new URL("../package.json", import.meta.url), "utf8"))
  assert.equal(PLUGIN_VERSION, pkg.version)
  assert.equal(PLUGIN_ID, "opencode-ppt-creator")
  const dir = await makeTempDir()
  const { ctx } = fakeContext(dir)
  const logs = []
  await createDeckPluginSetup({ logger: { log: (line) => logs.push(line) } })(ctx)
  assert.equal(logs.length, 1)
  assert.match(logs[0], new RegExp(`\\[opencode-ppt-creator\\] loaded v${pkg.version.replace(/\./g, "\\.")} \\(namespace ppt, 6 tools\\) from `))
})

test("plugin setup fails fast without a location directory", async () => {
  await assert.rejects(() => createDeckPluginSetup()({ tool: { transform: async () => {} } }), /ctx\.location\.directory is required/)
})
