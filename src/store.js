import fs from "node:fs/promises"
import path from "node:path"
import {
  ANNOTATIONS_VERSION,
  DECKS_DIR,
  DEFAULT_DECK,
  OUT_DIR,
  PPTX_FILE,
  REVIEW_FILE,
} from "./constants.js"
import { assertDeckName, DeckError, isPlainObject } from "./errors.js"
import { assertValidSpec, createDeckSpec, normalizeSpec } from "./spec.js"

/**
 * @param {string} baseDir project directory
 * @param {string} [deck]
 */
export function getDeckPaths(baseDir, deck = DEFAULT_DECK) {
  assertDeckName(deck)
  const base = path.resolve(baseDir)
  const deckDir = path.join(base, DECKS_DIR, deck)
  return {
    baseDir: base,
    deck,
    deckDir,
    specPath: path.join(deckDir, "deck.json"),
    annotationsPath: path.join(deckDir, "annotations.json"),
    outDir: path.join(deckDir, OUT_DIR),
    pptxPath: path.join(deckDir, OUT_DIR, PPTX_FILE),
    reviewPath: path.join(deckDir, OUT_DIR, REVIEW_FILE),
    buildInfoPath: path.join(deckDir, OUT_DIR, "build.json"),
  }
}

export async function pathExists(filePath) {
  try {
    await fs.access(filePath)
    return true
  } catch {
    return false
  }
}

export async function readJsonFile(filePath, label) {
  let raw
  try {
    raw = await fs.readFile(filePath, "utf8")
  } catch (error) {
    if (error?.code === "ENOENT") throw new DeckError(`${label} not found: ${filePath}`, { code: "NOT_FOUND" })
    throw error
  }
  try {
    return JSON.parse(raw)
  } catch (error) {
    throw new DeckError(`${label} is not valid JSON: ${filePath} (${error.message})`, { code: "INVALID_JSON" })
  }
}

export async function writeTextAtomic(filePath, text) {
  await fs.mkdir(path.dirname(filePath), { recursive: true })
  const tmp = `${filePath}.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 8)}.tmp`
  await fs.writeFile(tmp, text, "utf8")
  await fs.rename(tmp, filePath)
}

export async function writeJsonAtomic(filePath, value) {
  await writeTextAtomic(filePath, `${JSON.stringify(value, null, 2)}\n`)
}

export function emptyAnnotations() {
  return { version: ANNOTATIONS_VERSION, annotations: [] }
}

export async function initDeck(baseDir, { deck = DEFAULT_DECK, title = "Untitled deck", author = "", overwrite = false } = {}) {
  const paths = getDeckPaths(baseDir, deck)
  if (!overwrite && (await pathExists(paths.specPath))) {
    throw new DeckError(`Deck "${deck}" already exists at ${paths.specPath}; inspect it or pass overwrite: true to reset`, {
      code: "DECK_EXISTS",
      details: { deckDir: paths.deckDir },
    })
  }
  const spec = createDeckSpec({ title, author })
  await writeJsonAtomic(paths.specPath, spec)
  if (overwrite || !(await pathExists(paths.annotationsPath))) {
    await writeJsonAtomic(paths.annotationsPath, emptyAnnotations())
  }
  await fs.mkdir(paths.outDir, { recursive: true })
  return paths
}

export async function loadSpec(baseDir, deck = DEFAULT_DECK) {
  const paths = getDeckPaths(baseDir, deck)
  const raw = await readJsonFile(paths.specPath, `deck spec for "${deck}" (run ppt_init first)`)
  const spec = normalizeSpec(raw)
  assertValidSpec(spec)
  return { paths, spec }
}

export async function saveSpec(baseDir, deck, spec) {
  const paths = getDeckPaths(baseDir, deck)
  const normalized = normalizeSpec(spec)
  assertValidSpec(normalized)
  await writeJsonAtomic(paths.specPath, normalized)
  return { paths, spec: normalized }
}

export async function loadAnnotations(baseDir, deck = DEFAULT_DECK) {
  const paths = getDeckPaths(baseDir, deck)
  if (!(await pathExists(paths.annotationsPath))) return { paths, doc: emptyAnnotations() }
  const raw = await readJsonFile(paths.annotationsPath, `annotations for "${deck}"`)
  const doc = normalizeAnnotationsDoc(raw, paths.annotationsPath)
  return { paths, doc }
}

export function normalizeAnnotationsDoc(raw, label = "annotations") {
  if (!isPlainObject(raw)) throw new DeckError(`${label} must be an object with an "annotations" array`, { code: "INVALID_ANNOTATIONS" })
  if (!Array.isArray(raw.annotations)) throw new DeckError(`${label}.annotations must be an array`, { code: "INVALID_ANNOTATIONS" })
  return { ...raw, version: raw.version ?? ANNOTATIONS_VERSION, annotations: raw.annotations }
}

export async function saveAnnotations(baseDir, deck, doc) {
  const paths = getDeckPaths(baseDir, deck)
  const normalized = normalizeAnnotationsDoc(doc)
  await writeJsonAtomic(paths.annotationsPath, normalized)
  return normalized
}
