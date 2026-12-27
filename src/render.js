import { execFile, spawnSync } from "node:child_process"
import fs from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import { pathToFileURL } from "node:url"
import { promisify } from "node:util"
import { compilePptx, computeSpecRevision } from "./compiler.js"
import { DEFAULT_DECK, PLUGIN_VERSION, PPTX_FILE } from "./constants.js"
import { DeckError } from "./errors.js"
import { generateReviewHtml } from "./review.js"
import { loadAnnotations, loadSpec, writeJsonAtomic, writeTextAtomic } from "./store.js"

const execFileAsync = promisify(execFile)

export async function readBuildInfo(paths) {
  try {
    const raw = JSON.parse(await fs.readFile(paths.buildInfoPath, "utf8"))
    if (raw && typeof raw.revision === "string") return raw
  } catch {
    // missing or unreadable build.json -> treated as "not built"
  }
  return null
}

export async function writeReviewHtml(paths, spec, annotationsDoc, buildInfo) {
  const info = buildInfo === undefined ? await readBuildInfo(paths) : buildInfo
  const currentRevision = computeSpecRevision(spec)
  const stale = !info || info.revision !== currentRevision
  const html = generateReviewHtml(spec, annotationsDoc, {
    assetBase: "../",
    buildInfo: info ?? null,
    currentRevision,
    stale,
  })
  await writeTextAtomic(paths.reviewPath, html)
  return paths.reviewPath
}

/**
 * Write out/deck.pptx and out/review.html from an in-memory spec.
 * @param {{ paths: object, spec: object, annotationsDoc: object }} input
 */
export async function writeDeckOutputs({ paths, spec, annotationsDoc }) {
  if (!Array.isArray(spec.slides) || spec.slides.length === 0) {
    throw new DeckError(
      'Deck has no slides yet. Add one with ppt_apply: { ops: [{ op: "add_slide", slide: { id: "s01", elements: [...] } }] }.',
      { code: "EMPTY_DECK" },
    )
  }
  let compiled
  try {
    compiled = await compilePptx({ spec, deckDir: paths.deckDir, outPath: paths.pptxPath })
  } catch (error) {
    if (error?.code === "EBUSY" || error?.code === "EPERM" || error?.code === "EACCES") {
      throw new DeckError(
        `Could not write out/deck.pptx (${error.code}). If the file is open in PowerPoint, WPS or LibreOffice, close it and run again.`,
        { code: "OUTPUT_LOCKED", details: { cause: error?.message } },
      )
    }
    throw error
  }
  const buildInfo = {
    revision: compiled.revision,
    builtAt: new Date().toISOString(),
    pluginVersion: PLUGIN_VERSION,
    slideCount: compiled.slideCount,
    elementCount: compiled.elementCount,
  }
  const reviewPath = await writeReviewHtml(paths, spec, annotationsDoc, buildInfo)
  await writeJsonAtomic(paths.buildInfoPath, buildInfo)
  return {
    pptxPath: paths.pptxPath,
    reviewPath,
    slideCount: compiled.slideCount,
    elementCount: compiled.elementCount,
    revision: compiled.revision,
    buildInfo,
  }
}

export function findSoffice() {
  for (const command of ["soffice", "libreoffice"]) {
    try {
      const result = spawnSync(command, ["--version"], { stdio: "ignore", timeout: 5000 })
      if (result.status === 0) return command
    } catch {
      // keep looking
    }
  }
  return null
}

/**
 * Best-effort PDF preview via LibreOffice headless. Never throws; returns a warning instead.
 * @param {object} paths
 */
export async function tryConvertToPdf(paths) {
  const command = findSoffice()
  if (!command) {
    return { pdfPath: null, warning: "PDF preview skipped: LibreOffice (soffice / libreoffice) was not found on PATH." }
  }
  const profileDir = await fs.mkdtemp(path.join(os.tmpdir(), "opencode-ppt-lo-"))
  const profileUrl = pathToFileURL(profileDir).href
  try {
    await execFileAsync(
      command,
      ["--headless", `-env:UserInstallation=${profileUrl}`, "--convert-to", "pdf", "--outdir", paths.outDir, paths.pptxPath],
      { timeout: 120_000, maxBuffer: 10 * 1024 * 1024 },
    )
    const pdfPath = path.join(paths.outDir, path.basename(PPTX_FILE, ".pptx") + ".pdf")
    try {
      await fs.access(pdfPath)
      return { pdfPath, warning: null }
    } catch {
      return { pdfPath: null, warning: "PDF preview failed: LibreOffice did not produce out/deck.pdf." }
    }
  } catch (error) {
    return { pdfPath: null, warning: `PDF preview failed: ${error?.message || String(error)}` }
  } finally {
    await fs.rm(profileDir, { recursive: true, force: true }).catch(() => {})
  }
}

/**
 * Rebuild outputs for an existing deck on disk.
 * @param {string} baseDir
 * @param {{ deck?: string, pdf?: boolean }} [options]
 */
export async function renderDeck(baseDir, { deck = DEFAULT_DECK, pdf = false } = {}) {
  const { paths, spec } = await loadSpec(baseDir, deck)
  const { doc } = await loadAnnotations(baseDir, deck)
  const outputs = await writeDeckOutputs({ paths, spec, annotationsDoc: doc })
  const result = { deck, ...outputs, warnings: [] }
  if (pdf) {
    const converted = await tryConvertToPdf(paths)
    if (converted.pdfPath) result.pdfPath = converted.pdfPath
    if (converted.warning) result.warnings.push(converted.warning)
  }
  return result
}
