import { createHash } from "node:crypto"
import fs from "node:fs/promises"
import path from "node:path"
import PptxGenJS from "pptxgenjs"
import JSZip from "jszip"
import { CHART_PALETTE_TOKENS, PLUGIN_NAME, PLUGIN_VERSION, SLIDE_H, SLIDE_W } from "./constants.js"
import { resolveColor } from "./color.js"
import { computeValueAxisScale } from "./axis.js"
import { DeckError } from "./errors.js"
import { assertValidSpec, normalizeSpec } from "./spec.js"

/** Deterministic short revision of the (normalized) deck spec; written to build.json and the PPTX subject. */
export function computeSpecRevision(spec) {
  const normalized = normalizeSpec(spec)
  return createHash("sha1").update(JSON.stringify(normalized)).digest("hex").slice(0, 10)
}

/**
 * Compile a Deck Spec into an editable .pptx file.
 * Every element is written as a native shape / text box / table / chart / picture
 * whose PowerPoint object name is the element id.
 *
 * @param {{ spec: object, deckDir: string, outPath: string }} input
 */
export async function compilePptx({ spec, deckDir, outPath }) {
  const normalized = normalizeSpec(spec)
  assertValidSpec(normalized)
  const theme = normalized.theme
  const revision = computeSpecRevision(normalized)

  const pptx = new PptxGenJS()
  pptx.defineLayout({ name: "DECK_16X9", width: SLIDE_W, height: SLIDE_H })
  pptx.layout = "DECK_16X9"
  pptx.author = normalized.meta.author || "opencode-ppt-creator"
  pptx.title = normalized.meta.title
  pptx.subject = `${normalized.meta.title} · rev ${revision} · ${PLUGIN_NAME} v${PLUGIN_VERSION}`

  let elementCount = 0
  for (const slideSpec of normalized.slides) {
    const slide = pptx.addSlide()
    slide.background = { color: resolveColor(slideSpec.background ?? "bg", theme) }
    if (slideSpec.notes) slide.addNotes(slideSpec.notes)
    for (const element of slideSpec.elements) {
      compileElement({ pptx, slide, element, theme, deckDir })
      elementCount += 1
    }
  }

  await fs.mkdir(path.dirname(outPath), { recursive: true })
  await pptx.writeFile({ fileName: outPath })
  await normalizeChartCategoryRefs(outPath)
  return { outPath, slideCount: normalized.slides.length, elementCount, revision }
}

function baseProps(element) {
  return { x: element.x, y: element.y, w: element.w, h: element.h, objectName: element.id }
}

// PptxGenJS writes simple category labels as <c:multiLvlStrRef> for bar/line charts. Some viewers
// (WPS / older LibreOffice / custom renderers) fail to parse that single-level wrapper and show
// 1,2,3... instead of the labels. Convert single-level caches to the widely supported <c:strRef>.
const MULTI_LEVEL_CAT_RE =
  /<c:multiLvlStrRef>\s*<c:f>([\s\S]*?)<\/c:f>\s*<c:multiLvlStrCache>\s*<c:ptCount val="(\d+)"\s*\/>\s*<c:lvl>([\s\S]*?)<\/c:lvl>\s*<\/c:multiLvlStrCache>\s*<\/c:multiLvlStrRef>/g

export async function normalizeChartCategoryRefs(pptxPath) {
  const zip = await JSZip.loadAsync(await fs.readFile(pptxPath))
  const chartFiles = Object.keys(zip.files).filter((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))
  let changed = false
  for (const file of chartFiles) {
    const xml = await zip.file(file).async("string")
    const next = xml.replace(
      MULTI_LEVEL_CAT_RE,
      (_match, formula, count, points) => `<c:strRef><c:f>${formula}</c:f><c:strCache><c:ptCount val="${count}"/>${points}</c:strCache></c:strRef>`,
    )
    if (next !== xml) {
      zip.file(file, next)
      changed = true
    }
  }
  if (!changed) return
  const buffer = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" })
  await fs.writeFile(pptxPath, buffer)
}

function compileElement({ pptx, slide, element, theme, deckDir }) {
  switch (element.type) {
    case "rect":
      return compileRect({ pptx, slide, element, theme })
    case "text":
      return compileText({ slide, element, theme })
    case "table":
      return compileTable({ slide, element, theme })
    case "chart":
      return compileChart({ pptx, slide, element, theme })
    case "image":
      return compileImage({ slide, element, theme, deckDir })
    default:
      throw new DeckError(`Unsupported element type ${JSON.stringify(element.type)}`, { code: "UNSUPPORTED_TYPE" })
  }
}

function compileRect({ pptx, slide, element, theme }) {
  const fillColor = resolveColor(element.fill ?? "card", theme)
  const lineColor = element.line ? resolveColor(element.line, theme) : fillColor
  const fill = { color: fillColor }
  if (element.transparency !== undefined) fill.transparency = element.transparency
  const line = { color: lineColor, width: element.line ? (element.lineWidth ?? 1) : 0 }
  slide.addShape(pptx.ShapeType.rect, { ...baseProps(element), fill, line })
}

function compileText({ slide, element, theme }) {
  const lines = Array.isArray(element.text) ? element.text : [element.text]
  const useBullets = element.bullet === true
  const runs = lines.map((line) => ({
    text: line,
    options: {
      bullet: useBullets ? { code: "2022", indent: 14 } : false,
      breakLine: true,
    },
  }))

  const options = {
    ...baseProps(element),
    fontFace: element.fontFace ?? theme.font,
    fontSize: element.fontSize ?? 16,
    bold: element.bold === true,
    italic: element.italic === true,
    color: resolveColor(element.color ?? "fg", theme),
    align: element.align ?? "left",
    valign: element.valign ?? "top",
    margin: element.margin ?? 0.04,
    fit: "shrink",
  }
  if (element.lineSpacing !== undefined) options.lineSpacing = element.lineSpacing
  else if (element.lineSpacingMultiple !== undefined) options.lineSpacingMultiple = element.lineSpacingMultiple
  const paraSpaceBefore = element.paraSpaceBefore ?? 0
  const paraSpaceAfter = element.paraSpaceAfter ?? (useBullets ? 10 : 0)
  if (paraSpaceBefore > 0) options.paraSpaceBefore = paraSpaceBefore
  if (paraSpaceAfter > 0) options.paraSpaceAfter = paraSpaceAfter
  if (element.underline === true) options.underline = { style: "sng" }
  slide.addText(runs, options)
}

function compileTable({ slide, element, theme }) {
  const cols = element.rows[0].length
  const colW = element.colW ?? Array.from({ length: cols }, () => element.w / cols)
  const headerFill = resolveColor(element.headerFill ?? "accent", theme)
  const headerColor = resolveColor(element.headerColor ?? "bg", theme)
  const bodyFill = resolveColor(element.fill ?? "card", theme)
  const bodyColor = resolveColor(element.color ?? "fg", theme)
  const borderColor = resolveColor(theme.border ? "border" : "muted", theme)

  const rows = element.rows.map((row, rowIndex) =>
    row.map((cell) => {
      const text = String(cell)
      if (rowIndex !== 0) return { text, options: { color: bodyColor, fill: { color: bodyFill }, align: "left" } }
      return { text, options: { bold: true, color: headerColor, fill: { color: headerFill }, align: "center" } }
    }),
  )

  slide.addTable(rows, {
    ...baseProps(element),
    colW,
    rowH: element.rowH ?? 0.42,
    fontFace: theme.font,
    fontSize: element.fontSize ?? 12,
    color: bodyColor,
    fill: { color: bodyFill },
    border: { type: "solid", pt: 0.5, color: borderColor },
    margin: 0.05,
    valign: "middle",
  })
}

function compileChart({ pptx, slide, element, theme }) {
  const chartTypeMap = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }
  const chartType = chartTypeMap[element.chartType]
  const data = [{ name: element.seriesName ?? element.id, labels: element.labels.map(String), values: element.values }]
  const palette = (element.chartColors ?? CHART_PALETTE_TOKENS).map((token) => resolveColor(token, theme))
  const isPie = element.chartType === "pie"
  const showValue = isPie ? element.showValue === true : (element.showValue ?? true)
  // Pie defaults to percent labels; if showValue is explicitly enabled without setting showPercent, show only values
  // (avoids duplicate "40 40%" labels for specs that used showValue before pie supported it).
  const showPercent = isPie ? (element.showPercent ?? (element.showValue === true ? false : true)) : false

  const muted = resolveColor("muted", theme)
  const options = {
    ...baseProps(element),
    chartColors: palette,
    showTitle: false,
    showLegend: element.showLegend ?? isPie,
    showValue,
    showSerName: element.showSeriesName === true,
    dataLabelColor: resolveColor(element.dataLabelColor ?? "fg", theme),
    dataLabelFontSize: element.dataLabelFontSize ?? 10,
    dataLabelFontFace: theme.font,
    catAxisLabelColor: muted,
    valAxisLabelColor: muted,
    catAxisLabelFontFace: theme.font,
    valAxisLabelFontFace: theme.font,
    catAxisLabelFontSize: 12,
    valAxisLabelFontSize: 12,
    valGridLine: { style: "none" },
    catGridLine: { style: "none" },
    legendColor: resolveColor(element.legendColor ?? "fg", theme),
    legendFontSize: element.legendFontSize ?? 10,
    legendFontFace: theme.font,
  }
  if (isPie) {
    options.showPercent = showPercent
    options.showLabel = element.showCategoryName === true
  } else {
    // Fix the value axis explicitly so PPTX renderers and our previews share identical tick values.
    const axis = computeValueAxisScale(element.values)
    options.valAxisMinVal = axis.min
    options.valAxisMaxVal = axis.max
    options.valAxisMajorUnit = axis.step
    options.valAxisLineShow = true
    options.catAxisLineShow = true
    options.valAxisLineColor = muted
    options.catAxisLineColor = muted
  }

  slide.addChart(chartType, data, options)
}

function compileImage({ slide, element, theme, deckDir }) {
  const props = { ...baseProps(element), altText: element.alt ?? element.id }
  if (element.data) {
    slide.addImage({ ...props, data: element.data })
    return
  }
  const resolvedDeckDir = path.resolve(deckDir)
  const imagePath = path.resolve(resolvedDeckDir, element.path)
  const relative = path.relative(resolvedDeckDir, imagePath)
  if (relative.startsWith("..") || path.isAbsolute(relative)) {
    throw new DeckError(`Image path for ${element.id} escapes the deck directory: ${element.path}`, { code: "INVALID_IMAGE_PATH" })
  }
  slide.addImage({ ...props, path: imagePath })
}

export { resolveColor }
