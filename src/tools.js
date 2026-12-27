import path from "node:path"
import { DEFAULT_DECK } from "./constants.js"
import {
  addAnnotation,
  deleteAnnotation,
  listAnnotations,
  replyToAnnotation,
  resolveAnnotation,
} from "./annotations.js"
import { DeckError } from "./errors.js"
import { inspectDeck } from "./inspect.js"
import { applyOps } from "./ops.js"
import { renderDeck, tryConvertToPdf, writeDeckOutputs, writeReviewHtml } from "./render.js"
import { snapshotSlide } from "./snapshot.js"
import {
  initDeck,
  loadAnnotations,
  loadSpec,
  saveAnnotations,
  saveSpec,
} from "./store.js"

const deckSchema = {
  type: "string",
  pattern: "^[A-Za-z0-9][A-Za-z0-9_-]*$",
  description: 'Deck name under decks/<name> (default "main").',
}

function rel(baseDir, target) {
  return path.relative(baseDir, target).split(path.sep).join("/")
}

function toolResult(payload) {
  const result = { content: JSON.stringify(payload, null, 2) }
  if (payload && typeof payload.deck === "string") result.metadata = { deck: payload.deck }
  return result
}

function openCount(doc) {
  return (doc.annotations ?? []).filter((a) => (a?.status ?? "open") === "open").length
}

/**
 * Create OpenCode tool definitions bound to a project directory.
 * The returned objects follow the OpenCode V2 plugin tool shape: { name, description, input, execute }.
 * @param {{ baseDir: string }} options
 */
export function createDeckTools({ baseDir }) {
  const initTool = {
    name: "init",
    description:
      'Create a new PPT project workspace at decks/<deck>/ (deck "main" by default) containing deck.json, annotations.json and out/. Use this FIRST before any other ppt_* tool. The new deck has 0 slides, so the next step is ppt_apply with { op: "add_slide", slide: { id: "s01", elements: [...] } } (you can add every slide in one batch). Fails if the deck already exists unless overwrite=true, which resets deck.json and annotations.json. Different deck names are isolated under decks/<name>/; use one deck per presentation. Returns relative paths.',
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        title: { type: "string", description: "Deck title shown on the cover and in metadata." },
        author: { type: "string", description: "Optional author name." },
        overwrite: { type: "boolean", description: "Reset an existing deck spec and annotations (default false)." },
      },
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const paths = await initDeck(baseDir, {
        deck,
        title: typeof input.title === "string" && input.title.trim() ? input.title.trim() : "Untitled deck",
        author: typeof input.author === "string" ? input.author : "",
        overwrite: input.overwrite === true,
      })
      return toolResult({
        deck,
        deckDir: rel(baseDir, paths.deckDir),
        specPath: rel(baseDir, paths.specPath),
        annotationsPath: rel(baseDir, paths.annotationsPath),
        slides: 0,
        next: 'Add your first slide with ppt_apply: { ops: [{ op: "add_slide", slide: { id: "s01", elements: [...] } }] }.',
      })
    },
  }

  const inspectTool = {
    name: "inspect",
    description:
      "Read a compact view of a deck before editing: title, slide size (16:9, 13.333 x 7.5 inches), theme color/font tokens, and every slide with element summaries (id, type, role, box [x,y,w,h] in inches, text/data snippet, style hints, openAnnotations count). Element ids returned here are the stable handles required by ppt_apply and ppt_annotations; call ppt_inspect first (or after a change) whenever you do not already know them. Filters: slide=<slide id> restricts to one slide; query=<text> case-insensitive match over id, role, text, table cells, chart labels and image path; element=<element id> returns that single element's FULL JSON (use it before rewriting a whole element); includeTheme controls the theme table (default: included only when no slide/query filter is set). Summary text may be truncated; element returns exact values.",
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        slide: { type: "string", description: "Only inspect this slide id." },
        element: { type: "string", description: "Return the full JSON of one element by id." },
        query: { type: "string", description: "Case-insensitive filter over element id, role, text, table cells, chart labels and image path." },
        includeTheme: { type: "boolean", description: "Include the theme token table. Defaults to true only when no slide/query filter is given." },
      },
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const { spec } = await loadSpec(baseDir, deck)
      const { doc } = await loadAnnotations(baseDir, deck)
      const payload = inspectDeck({
        spec,
        annotationsDoc: doc,
        slide: input.slide,
        element: input.element,
        query: input.query,
        includeTheme: input.includeTheme,
      })
      return toolResult({ deck, ...payload })
    },
  }

  const applyTool = {
    name: "apply",
    description:
      `Apply a BATCH of edits to deck.json in ONE call. Ops are validated and applied atomically; if any op is invalid nothing is written and the error identifies ops[i]. On success out/deck.pptx (editable native shapes, each named by its element id) and out/review.html are rebuilt automatically. Use dryRun=true to validate without writing. Coordinates are inches on a 16:9 slide (13.333 x 7.5, origin top-left). Any color is "RRGGBB" hex or a theme token (bg, fg, muted, accent, accent2, accent3, card, border; run ppt_inspect to see values). Element ids must be unique across the deck. Layer order = array order in elements: put background rects before the text/shapes that should appear on top.",

Element fields (all need id, type, x, y, w, h; optional role):
- text: text (string OR array of strings = separate paragraphs), fontSize? (default 16, 6-144), bold?, italic?, underline?, color? (default "fg"), align? "left"|"center"|"right", valign? "top"|"middle"|"bottom", bullet? (true = each array item prefixed with a bullet), margin?, fontFace?, lineSpacing? (exact line height in points, 1-400), lineSpacingMultiple? (line-height multiplier 0.5-5, cannot combine with lineSpacing), paraSpaceBefore? / paraSpaceAfter? (paragraph spacing in points, 0-200; default paraSpaceAfter = 10 when bullet=true, else 0)
- rect: fill? (default "card"), line?, lineWidth?, transparency? (0-100)
- table: rows (array of rows, first row is the header; cells strings/numbers), colW? (number[] summing to about w), rowH? (number or number[]), fontSize?, color?, fill?, headerFill? (default "accent"), headerColor? (default "bg")
- chart: chartType "bar"|"line"|"pie", labels (string[]), values (number[], same length as labels), seriesName?, showLegend? (default true for pie, false otherwise), showValue? (bar/line default true; pie default false), showPercent? (pie only, default true; if showValue=true is set and showPercent is omitted, defaults to false so labels show values instead of duplicates), showCategoryName? (pie only, default false), showSeriesName? (default false), chartColors? (color[], default accent/accent2/accent3/muted; single-series bar colors each bar in order, line uses the first color, pie colors each slice), legendFontSize? / dataLabelFontSize? (points, default 10), legendColor? / dataLabelColor? (default "fg")
- image: path (relative to the deck dir, forward slashes, e.g. "assets/pic.png") OR data ("data:image/png;base64,..."), alt?

Ops:
- add { slide, element: <full element> }  |  remove { id }
- set_text { id, text }  (text accepts string or string array)
- set_geometry { id, x?, y?, w?, h? }  (inches)
- set_style { id | ids: [...] | selector: { slide?, type?, role? }, set: {...} }  (provide EXACTLY ONE of id / ids / selector; selector updates EVERY matching element at once, e.g. all role="kpi"; allowed set keys by type: text=fontSize,bold,italic,underline,color,align,valign,bullet,margin,fontFace,lineSpacing,lineSpacingMultiple,paraSpaceBefore,paraSpaceAfter; rect=fill,line,lineWidth,transparency; table=fontSize,color,fill,headerFill,headerColor; chart=chartType,seriesName,showLegend,showValue,showPercent,showCategoryName,showSeriesName,chartColors,legendFontSize,dataLabelFontSize,legendColor,dataLabelColor; image=alt)
- set_data { id, rows?|colW?|rowH? (table); labels?|values?|seriesName? (chart) }
- set_chart_point { id (chart), index (0-based), value?, label? }  (change ONE data point's value and/or category label; use this for annotations whose part is "value:<index>" or "label:<index>", e.g. part "value:1" -> index 1)
- set_table_cell { id (table), row, col, text }  (change ONE cell, 0-based; header row is 0; use for annotations whose part is "cell:<row>,<col>")
- set_notes { slide, notes }  |  set_slide { slide, background?, notes? }  (background is a color token/hex, or null to reset to the theme background; notes is a string; changes page properties without rebuilding elements/annotations)
- move_element { id, index }  (0-based final layer index inside its slide's elements array; 0 = bottom, last = top)
- set_theme { set: { token: "RRGGBB" | font: "Font Name" } }  (changes every reference to that token)
- add_slide { slide: { id, elements?, notes?, background? }, index? }  |  remove_slide { slide }  |  move_slide { slide, index }  (index is 0-based final position)
Returns applied count, changed ids, output paths and remainingOpenAnnotations. Put every edit you can into ONE call (e.g. resolve all open annotated change requests together).`,
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        ops: {
          type: "array",
          minItems: 1,
          description: "Ordered list of operations applied atomically; see the tool description for element shapes and every op.",
          items: {
            type: "object",
            properties: { op: { type: "string", description: "Operation name." } },
            required: ["op"],
            additionalProperties: true,
          },
        },
        dryRun: { type: "boolean", description: "Validate ops and return the target ids without writing files (default false)." },
        pdf: { type: "boolean", description: "Also try to generate out/deck.pdf with LibreOffice when available (default false)." },
      },
      required: ["ops"],
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const { paths, spec } = await loadSpec(baseDir, deck)
      const { doc } = await loadAnnotations(baseDir, deck)
      const { spec: nextSpec, results } = applyOps(spec, input.ops)
      const changed = [...new Set(results.flatMap((r) => r.targets))]

      if (input.dryRun === true) {
        return toolResult({ deck, dryRun: true, applied: results.length, changed, results })
      }
      if (nextSpec.slides.length === 0) {
        throw new DeckError(
          'Deck has no slides yet, so there is nothing to render. Add a slide first with { op: "add_slide", slide: { id: "s01", elements: [...] } }.',
          { code: "EMPTY_DECK" },
        )
      }

      // Render first so a compile error (e.g. missing image) never leaves deck.json ahead of the PPTX.
      const outputs = await writeDeckOutputs({ paths, spec: nextSpec, annotationsDoc: doc })
      await saveSpec(baseDir, deck, nextSpec)

      const payload = {
        deck,
        dryRun: false,
        applied: results.length,
        changed,
        results,
        outputs: {
          pptx: rel(baseDir, paths.pptxPath),
          review: rel(baseDir, paths.reviewPath),
        },
        revision: outputs.revision,
        remainingOpenAnnotations: openCount(doc),
      }
      if (input.pdf === true) {
        const pdf = await tryConvertToPdf(paths)
        if (pdf.pdfPath) payload.outputs.pdf = rel(baseDir, pdf.pdfPath)
        if (pdf.warning) payload.warnings = [pdf.warning]
      }
      return toolResult(payload)
    },
  }

  const snapshotTool = {
    name: "snapshot",
    description:
      "Render ONE slide from the saved deck.json to a PNG at decks/<deck>/out/snapshots/<slide>.png and return its path, so you can judge the overall visual result. The returned image is NOT shown to you automatically: call the read tool on that path (e.g. read the file decks/main/out/snapshots/s02.png) to actually receive the picture, then revise layout, overflow, hierarchy or balance if needed. Use it after ppt_apply when visual quality matters (especially before final delivery). Default scale=1.5 gives 1920x1080; scale=1 gives 1280x720; range 0.5-3. The PNG is a close preview drawn from the deck spec (geometry, colors, approximate text wrapping, tables, charts, images), not a pixel-identical PowerPoint screenshot. Unknown slide ids produce an error listing the available slides.",
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        slide: { type: "string", description: 'Slide id to capture, e.g. "s02".' },
        scale: { type: "number", minimum: 0.5, maximum: 3, description: "Output scale relative to 1280x720 (default 1.5 = 1920x1080)." },
      },
      required: ["slide"],
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const result = await snapshotSlide({ baseDir, deck, slide: input.slide, scale: input.scale ?? 1.5 })
      return toolResult({
        deck,
        slide: result.slide,
        slideIndex: result.slideIndex,
        image: rel(baseDir, result.imagePath),
        width: result.width,
        height: result.height,
        bytes: result.bytes,
        engine: result.engine,
        next: "Call the read tool on the image path to view this slide as an image, then judge the overall layout and iterate if needed.",
      })
    },
  }

  const renderTool = {
    name: "render",
    description:
      "Rebuild out/deck.pptx and out/review.html from the current deck.json and annotations.json on disk. ppt_apply already rebuilds both after every successful edit, so call ppt_render only after editing deck.json manually or when you need pdf=true (also tries to write out/deck.pdf with LibreOffice; if LibreOffice is missing it succeeds with a warning). The deck must have at least one slide. Returns output paths, slide/element counts and warnings.",
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        pdf: { type: "boolean", description: "Also try to generate out/deck.pdf with LibreOffice when available (default false)." },
      },
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const result = await renderDeck(baseDir, { deck, pdf: input.pdf === true })
      const payload = {
        deck,
        outputs: {
          pptx: rel(baseDir, result.pptxPath),
          review: rel(baseDir, result.reviewPath),
          ...(result.pdfPath ? { pdf: rel(baseDir, result.pdfPath) } : {}),
        },
        slideCount: result.slideCount,
        elementCount: result.elementCount,
        revision: result.revision ?? null,
        warnings: result.warnings,
      }
      return toolResult(payload)
    },
  }

  const annotationsTool = {
    name: "annotations",
    description:
      `Manage the review queue in annotations.json (the browser review page writes to the same file). Required field: action. Actions:
- "list": return annotations; status defaults to "open" (also "resolved" or "all"). Each annotation has id (e.g. "a-0001"), slide, target (element id, or null for a page-level note), part (null, or a sub-target of target; see below), kind, author, instruction, status, createdAt, replies and optional resolution.
- "add": create an annotation. Requires instruction (non-empty) and either target=<element id> (slide is optional and must match the element's slide) or slide=<slide id> with target omitted for a page-level note. kind: "change_request" (default), "question" (ask the developer to confirm something) or "note". author defaults to "model". Optional part narrows the target to one chart data point or table cell: part="value:<index>" or "label:<index>" for charts (0-based index into labels/values), part="cell:<row>,<col>" for tables (0-based, header row is 0). part requires target. Returns the new id.
- "reply": append text to an existing annotation (id + text; author optional).
- "resolve": mark an annotation resolved (id; optional resolution note). Apply the requested edit with ppt_apply BEFORE resolving a change_request; only resolve what you actually handled. Leave unclear ones open and reply with what you need.
- "delete": remove an annotation by id.
How to apply annotations that carry a part: chart part "value:<i>" or "label:<i>" -> ppt_apply { op: "set_chart_point", id: target, index: i, value?/label? }; chart part "label:<i>" -> set_chart_point with label (value optional); table part "cell:<r>,<c>" -> { op: "set_table_cell", id: target, row: r, col: c, text }. Annotations without part are element-level as described in ppt_apply.
Developer change requests from the review page appear as open change_requests. Typical loop: list (open) → put all edits in one ppt_apply batch → resolve each handled id (one call per id).`,
    input: {
      type: "object",
      properties: {
        deck: deckSchema,
        action: { type: "string", enum: ["list", "add", "reply", "resolve", "delete"] },
        status: { type: "string", enum: ["open", "resolved", "all"], description: 'Filter for action="list" (default "open").' },
        id: { type: "string", description: "Annotation id for reply / resolve / delete." },
        target: { type: "string", description: 'Element id for action="add". Omit when adding a slide-level note with slide.' },
        part: { type: "string", description: 'Optional sub-target for action="add" (requires target): "value:<index>" or "label:<index>" for chart data points / category labels (0-based), or "cell:<row>,<col>" for table cells (0-based, header row is 0).' },
        slide: { type: "string", description: 'Slide id for action="add". Optional when target is given (validated against the element); required when target is omitted.' },
        kind: { type: "string", enum: ["change_request", "question", "note"], description: 'Annotation kind for action="add" (default "change_request").' },
        author: { type: "string", description: 'Author name for add/reply (default "model").' },
        instruction: { type: "string", description: 'Annotation text for action="add".' },
        text: { type: "string", description: 'Reply text for action="reply".' },
        resolution: { type: "string", description: 'Optional resolution note for action="resolve".' },
      },
      required: ["action"],
      additionalProperties: false,
    },
    execute: async (input = {}) => {
      const deck = input.deck ?? DEFAULT_DECK
      const action = input.action
      const { paths, spec } = await loadSpec(baseDir, deck)
      const { doc } = await loadAnnotations(baseDir, deck)
      const persist = async (nextDoc) => {
        await saveAnnotations(baseDir, deck, nextDoc)
        // Keep the static out/review.html snapshot in sync with annotations.json.
        await writeReviewHtml(paths, spec, nextDoc)
      }

      if (action === "list") {
        const status = input.status ?? "open"
        const annotations = listAnnotations(doc, { status })
        return toolResult({ deck, status, count: annotations.length, annotations })
      }

      if (action === "add") {
        const target = typeof input.target === "string" && input.target.trim() ? input.target.trim() : null
        const { doc: nextDoc, annotation } = addAnnotation(doc, spec, {
          target,
          part: typeof input.part === "string" && input.part.trim() ? input.part.trim() : null,
          slide: typeof input.slide === "string" && input.slide.trim() ? input.slide.trim() : null,
          kind: input.kind ?? "change_request",
          author: input.author ?? "model",
          instruction: input.instruction ?? "",
        })
        await persist(nextDoc)
        return toolResult({ deck, annotation, openCount: openCount(nextDoc) })
      }

      if (action === "reply") {
        const { doc: nextDoc, annotation } = replyToAnnotation(doc, {
          id: input.id,
          text: input.text ?? "",
          author: input.author ?? "model",
        })
        await persist(nextDoc)
        return toolResult({ deck, annotation, openCount: openCount(nextDoc) })
      }

      if (action === "resolve") {
        const { doc: nextDoc, annotation } = resolveAnnotation(doc, { id: input.id, resolution: input.resolution })
        await persist(nextDoc)
        return toolResult({ deck, annotation, openCount: openCount(nextDoc) })
      }

      if (action === "delete") {
        const { doc: nextDoc, annotation } = deleteAnnotation(doc, { id: input.id })
        await persist(nextDoc)
        return toolResult({ deck, deleted: annotation.id, openCount: openCount(nextDoc) })
      }

      throw new DeckError(`unknown annotations action ${JSON.stringify(action)}`, { code: "INVALID_ACTION" })
    },
  }

  return [initTool, inspectTool, applyTool, snapshotTool, renderTool, annotationsTool]
}
