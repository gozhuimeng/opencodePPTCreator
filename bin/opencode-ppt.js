#!/usr/bin/env node
import { main } from "../dist/cli.js"

main(process.argv.slice(2)).catch((error) => {
  process.stderr.write(`${error?.message || String(error)}\n`)
  process.exitCode = 1
})
