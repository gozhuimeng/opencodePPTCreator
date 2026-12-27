import http from "node:http"
import fs from "node:fs/promises"
import path from "node:path"
import { addAnnotation, deleteAnnotation, replyToAnnotation, resolveAnnotation } from "./annotations.js"
import { DEFAULT_DECK } from "./constants.js"
import { computeSpecRevision } from "./compiler.js"
import { DeckError, isPlainObject } from "./errors.js"
import { generateReviewHtml } from "./review.js"
import { readBuildInfo, writeReviewHtml } from "./render.js"
import { getDeckPaths, loadAnnotations, loadSpec, pathExists, saveAnnotations } from "./store.js"

const MAX_BODY_BYTES = 1024 * 1024
const ASSET_MIME = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
}

function sendJson(res, status, value) {
  const body = JSON.stringify(value)
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" })
  res.end(body)
}

async function readJsonBody(req) {
  const chunks = []
  let size = 0
  for await (const chunk of req) {
    size += chunk.length
    if (size > MAX_BODY_BYTES) throw new DeckError("request body is too large", { code: "BODY_TOO_LARGE" })
    chunks.push(chunk)
  }
  if (size === 0) return {}
  let parsed
  try {
    parsed = JSON.parse(Buffer.concat(chunks).toString("utf8"))
  } catch (error) {
    throw new DeckError(`invalid JSON body: ${error.message}`, { code: "INVALID_JSON" })
  }
  if (!isPlainObject(parsed)) throw new DeckError("JSON body must be an object", { code: "INVALID_JSON" })
  return parsed
}

/**
 * Local review server: serves the click-to-annotate page and persists every annotation
 * to decks/<deck>/annotations.json through /api/annotations/*.
 *
 * @param {{ baseDir: string, deck?: string, host?: string, port?: number }} options
 */
export async function createReviewServer({ baseDir, deck = DEFAULT_DECK, host = "127.0.0.1", port = 4173 }) {
  const paths = getDeckPaths(baseDir, deck)

  async function loadSyncState() {
    const { spec } = await loadSpec(baseDir, deck)
    const build = await readBuildInfo(paths)
    const currentRevision = computeSpecRevision(spec)
    const stale = !build || build.revision !== currentRevision || !(await pathExists(paths.pptxPath))
    return { spec, build, currentRevision, stale }
  }

  async function handleApi(req, res, pathname) {
    if (req.method === "GET" && pathname === "/api/state") {
      const { spec, build, currentRevision, stale } = await loadSyncState()
      const { doc } = await loadAnnotations(baseDir, deck)
      return sendJson(res, 200, { deck, spec, annotations: doc, build, currentRevision, stale })
    }

    if (req.method === "POST" && pathname.startsWith("/api/annotations/")) {
      const action = pathname.slice("/api/annotations/".length)
      const body = await readJsonBody(req)
      const { spec } = await loadSpec(baseDir, deck)
      const { doc } = await loadAnnotations(baseDir, deck)

      // Persist annotations and keep the static out/review.html snapshot in sync.
      const persist = async (nextDoc) => {
        await saveAnnotations(baseDir, deck, nextDoc)
        await writeReviewHtml(paths, spec, nextDoc)
      }

      if (action === "add") {
        const { doc: nextDoc, annotation } = addAnnotation(doc, spec, {
          target: typeof body.target === "string" && body.target.trim() ? body.target.trim() : null,
          slide: typeof body.slide === "string" && body.slide.trim() ? body.slide.trim() : null,
          part: typeof body.part === "string" && body.part.trim() ? body.part.trim() : null,
          kind: body.kind ?? "change_request",
          author: typeof body.author === "string" && body.author.trim() ? body.author.trim() : "dev",
          instruction: typeof body.instruction === "string" ? body.instruction : "",
        })
        await persist(nextDoc)
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations })
      }

      if (action === "reply") {
        const { doc: nextDoc, annotation } = replyToAnnotation(doc, {
          id: body.id,
          text: body.text,
          author: typeof body.author === "string" && body.author.trim() ? body.author.trim() : "dev",
        })
        await persist(nextDoc)
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations })
      }

      if (action === "resolve") {
        const { doc: nextDoc, annotation } = resolveAnnotation(doc, { id: body.id, resolution: body.resolution })
        await persist(nextDoc)
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations })
      }

      if (action === "delete") {
        const { doc: nextDoc, annotation } = deleteAnnotation(doc, { id: body.id })
        await persist(nextDoc)
        return sendJson(res, 200, { deleted: annotation.id, annotations: nextDoc.annotations })
      }

      throw new DeckError(`unknown annotations action ${JSON.stringify(action)}`, { code: "NOT_FOUND" })
    }

    return sendJson(res, 404, { error: "not found" })
  }

  async function serveAsset(res, pathname) {
    const raw = pathname.slice("/assets/".length)
    let relative
    try {
      relative = raw.split("/").map((segment) => decodeURIComponent(segment)).join("/")
    } catch {
      return sendJson(res, 400, { error: "invalid asset path" })
    }
    const mime = ASSET_MIME[path.extname(relative).toLowerCase()]
    if (!mime) return sendJson(res, 404, { error: "asset type not allowed" })
    const target = path.resolve(paths.deckDir, relative)
    const relativeToDeck = path.relative(paths.deckDir, target)
    if (!relativeToDeck || relativeToDeck.startsWith("..") || path.isAbsolute(relativeToDeck)) {
      return sendJson(res, 404, { error: "asset not found" })
    }
    let data
    try {
      data = await fs.readFile(target)
    } catch {
      return sendJson(res, 404, { error: "asset not found" })
    }
    res.writeHead(200, { "Content-Type": mime, "Cache-Control": "no-store" })
    res.end(data)
  }

  const server = http.createServer(async (req, res) => {
    try {
      const url = new URL(req.url || "/", `http://${req.headers.host || "127.0.0.1"}`)
      const pathname = url.pathname

      if (req.method === "GET" && pathname === "/favicon.ico") {
        res.writeHead(204, { "Cache-Control": "public, max-age=86400" })
        res.end()
        return
      }
      if (req.method === "GET" && (pathname === "/" || pathname === "/index.html")) {
        const { spec, build, currentRevision, stale } = await loadSyncState()
        const { doc } = await loadAnnotations(baseDir, deck)
        const html = generateReviewHtml(spec, doc, { assetBase: "/assets/", buildInfo: build, currentRevision, stale })
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store" })
        res.end(html)
        return
      }
      if (pathname === "/api/state" || pathname.startsWith("/api/annotations/")) {
        await handleApi(req, res, pathname)
        return
      }
      if (req.method === "GET" && pathname.startsWith("/assets/")) {
        await serveAsset(res, pathname)
        return
      }
      sendJson(res, 404, { error: "not found" })
    } catch (error) {
      const status = error instanceof DeckError ? (error.code === "NOT_FOUND" ? 404 : 400) : 500
      sendJson(res, status, { error: error?.message || String(error) })
    }
  })

  await new Promise((resolve, reject) => {
    server.once("error", reject)
    server.listen(port, host, () => resolve())
  })
  const address = server.address()
  const actualPort = address && typeof address === "object" ? address.port : port
  return {
    server,
    port: actualPort,
    url: `http://${host}:${actualPort}/`,
    close: () => new Promise((resolve) => server.close(() => resolve())),
  }
}
