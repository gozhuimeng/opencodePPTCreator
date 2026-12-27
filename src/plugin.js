import { Plugin } from "@opencode/plugin"
import { createDeckTools } from "./tools.js"

/**
 * OpenCode V2 plugin setup. Registers the "ppt" tool namespace:
 * ppt_init, ppt_inspect, ppt_apply, ppt_snapshot, ppt_render, ppt_annotations.
 *
 * @param {{ createTools?: typeof createDeckTools }} [dependencies]
 */
export function createDeckPluginSetup({ createTools = createDeckTools } = {}) {
  return async function setup(ctx) {
    const baseDir = ctx?.location?.directory
    if (typeof baseDir !== "string" || !baseDir) {
      throw new Error("opencode-ppt-creator: ctx.location.directory is required to locate decks/<name>/")
    }
    const tools = createTools({ baseDir })
    await ctx.tool.transform((editor) => {
      editor.namespace({
        name: "ppt",
        description:
          "Create, inspect, batch-edit, snapshot and annotate editable PowerPoint decks stored under decks/<name>/. Typical loop: ppt_init → ppt_apply (batch add_slide / elements / edits; auto-rebuilds out/deck.pptx + out/review.html) → ppt_snapshot + read the PNG to check visuals → ppt_annotations list (developer change requests) → one ppt_apply batch → ppt_annotations resolve.",
      })
      for (const tool of tools) {
        editor.add({ ...tool, options: { namespace: "ppt", codemode: true } })
      }
    })
  }
}

export default Plugin.define({
  id: "opencode-ppt-creator",
  setup: createDeckPluginSetup(),
})
