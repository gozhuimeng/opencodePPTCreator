import { build } from "esbuild"

const external = ["@opencode/plugin", "pptxgenjs", "jszip", "@resvg/resvg-js"]

await build({
  entryPoints: ["src/plugin.js"],
  outfile: "dist/index.js",
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node20",
  external,
  legalComments: "none",
  logLevel: "info",
})

await build({
  entryPoints: ["src/cli.js"],
  outfile: "dist/cli.js",
  bundle: true,
  platform: "node",
  format: "esm",
  target: "node20",
  external,
  legalComments: "none",
  logLevel: "info",
})
