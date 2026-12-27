import path from "node:path"
import { DEFAULT_DECK } from "./constants.js"
import { createReviewServer } from "./review-server.js"
import { renderDeck } from "./render.js"
import { initDeck } from "./store.js"

const HELP = `opencode-ppt — OpenCode PPT Creator CLI

Usage:
  opencode-ppt <command> [options]

Commands:
  review     Start the local review server (annotations are written back to annotations.json)
  build      Compile deck.json to out/deck.pptx and out/review.html
  init       Create a new deck workspace under decks/<deck>/

Options:
  --deck <name>     Deck name under decks/ (default: ${DEFAULT_DECK})
  --base <dir>      Project directory (default: current working directory)
  --port <port>     Review server port (default: 4173; use 0 for a free port)
  --host <host>     Review server host (default: 127.0.0.1)
  --pdf             Also try to generate out/deck.pdf with LibreOffice (build)
  --title <text>    Deck title (init)
  --author <text>   Author (init)
  --overwrite       Reset an existing deck (init)
  -h, --help        Show this help
`

export function parseArgs(argv) {
  const positionals = []
  const options = {}
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i]
    if (arg === "-h" || arg === "--help") {
      options.help = true
    } else if (arg === "--pdf" || arg === "--overwrite") {
      options[arg.slice(2)] = true
    } else if (arg.startsWith("--")) {
      const eq = arg.indexOf("=")
      let key
      let value
      if (eq >= 0) {
        key = arg.slice(2, eq)
        value = arg.slice(eq + 1)
      } else {
        key = arg.slice(2)
        value = argv[i + 1]
        if (value === undefined || value.startsWith("--")) throw new Error(`option --${key} needs a value`)
        i += 1
      }
      options[key] = value
    } else {
      positionals.push(arg)
    }
  }
  return { positionals, options }
}

function toPosixRelative(from, to) {
  return path.relative(from, to).split(path.sep).join("/")
}

export async function main(argv = process.argv.slice(2)) {
  const { positionals, options } = parseArgs(argv)
  const command = positionals[0]
  if (options.help || !command || command === "help") {
    process.stdout.write(HELP)
    return null
  }

  const baseDir = path.resolve(options.base ?? process.cwd())
  const deck = options.deck ?? DEFAULT_DECK

  if (command === "build") {
    const result = await renderDeck(baseDir, { deck, pdf: options.pdf === true })
    const payload = {
      deck,
      outputs: {
        pptx: toPosixRelative(baseDir, result.pptxPath),
        review: toPosixRelative(baseDir, result.reviewPath),
        ...(result.pdfPath ? { pdf: toPosixRelative(baseDir, result.pdfPath) } : {}),
      },
      slideCount: result.slideCount,
      elementCount: result.elementCount,
      revision: result.revision ?? null,
      warnings: result.warnings,
    }
    process.stdout.write(`${JSON.stringify(payload, null, 2)}\n`)
    return payload
  }

  if (command === "review") {
    const port = options.port === undefined ? 4173 : Number(options.port)
    if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error(`invalid --port ${JSON.stringify(options.port)}`)
    const started = await createReviewServer({ baseDir, deck, host: options.host ?? "127.0.0.1", port })
    process.stdout.write(`PPT review server: ${started.url}\nDeck: ${path.join(baseDir, "decks", deck)}\nAnnotations are written to decks/${deck}/annotations.json. Press Ctrl+C to stop.\n`)
    return started
  }

  if (command === "init") {
    const paths = await initDeck(baseDir, {
      deck,
      title: options.title ?? "Untitled deck",
      author: options.author ?? "",
      overwrite: options.overwrite === true,
    })
    process.stdout.write(
      `Initialized deck "${deck}" at ${toPosixRelative(baseDir, paths.deckDir)}\nAdd slides with the OpenCode ppt_apply tool or edit deck.json, then run: opencode-ppt build --deck ${deck}\n`,
    )
    return paths
  }

  throw new Error(`unknown command ${JSON.stringify(command)} (try --help)`)
}
