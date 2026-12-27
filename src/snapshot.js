import { spawnSync } from "node:child_process"
import fsSync from "node:fs"
import fs from "node:fs/promises"
import path from "node:path"
import { CHART_PALETTE_TOKENS, DEFAULT_DECK, SLIDE_H, SLIDE_W } from "./constants.js"
import { computeValueAxisScale, formatAxisTick } from "./axis.js"
import { resolveColor } from "./color.js"
import { DeckError, isFiniteNumber } from "./errors.js"
import { loadSpec } from "./store.js"

const SVG_W = 1280
const SVG_H = 720
const SX = SVG_W / SLIDE_W
const SY = SVG_H / SLIDE_H
const PT_PX = 96 / 72
const FONT_FALLBACKS = [
  "Microsoft YaHei",
  "PingFang SC",
  "Noto Sans CJK SC",
  "Noto Sans SC",
  "Source Han Sans SC",
  "WenQuanYi Micro Hei",
  "SimHei",
  "Arial",
  "sans-serif",
]
const DEFAULT_SCALE = 1.5
const MIN_SCALE = 0.5
const MAX_SCALE = 3

function esc(value) {
  return String(value).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" })[ch])
}

function num(value) {
  const rounded = Math.round(Number(value) * 100) / 100
  return String(Object.is(rounded, -0) ? 0 : rounded)
}

function safeId(id) {
  return String(id).replace(/[^A-Za-z0-9_-]/g, "-")
}

function xml(text) {
  return esc(text)
}

function fontStack(theme, element) {
  const primary = element.fontFace ?? theme.font ?? "Microsoft YaHei"
  const families = [primary, ...FONT_FALLBACKS.filter((name) => name !== primary)]
  return families.map((name) => (name === "sans-serif" ? name : `'${name.replace(/'/g, "")}'`)).join(", ")
}

let cachedInstalledFonts
/** Map lowercased family name -> display name, detected with fontconfig when available. */
function installedFonts() {
  if (cachedInstalledFonts !== undefined) return cachedInstalledFonts
  const found = new Map()
  try {
    const result = spawnSync("fc-list", ["--format=%{family}\\n"], { encoding: "utf8", timeout: 5000, maxBuffer: 32 * 1024 * 1024 })
    if (result.status === 0 && typeof result.stdout === "string") {
      for (const line of result.stdout.split("\n")) {
        for (const raw of line.split(",")) {
          const name = raw.trim()
          if (name) found.set(name.toLowerCase(), name)
        }
      }
    }
  } catch {
    // fontconfig is not available (common on Windows); use platform hints below.
  }
  for (const [file, name] of [
    ["/System/Library/Fonts/PingFang.ttc", "PingFang SC"],
    ["/System/Library/Fonts/STHeiti Light.ttc", "Heiti SC"],
    ["/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"],
    ["/System/Library/Fonts/Supplemental/Songti.ttc", "Songti SC"],
  ]) {
    try {
      if (fsSync.existsSync(file) && !found.has(name.toLowerCase())) found.set(name.toLowerCase(), name)
    } catch {
      // ignore
    }
  }
  if (process.platform === "win32") {
    // fontconfig is rarely available on Windows; assume the fonts that ship with Windows 10/11 are installed.
    const windowsFonts = [
      "Microsoft YaHei",
      "Microsoft YaHei UI",
      "SimHei",
      "SimSun",
      "NSimSun",
      "KaiTi",
      "FangSong",
      "DengXian",
      "Microsoft JhengHei",
      "Arial",
      "Calibri",
      "Cambria",
      "Segoe UI",
      "Tahoma",
      "Verdana",
      "Georgia",
      "Times New Roman",
      "Consolas",
    ]
    for (const name of windowsFonts) {
      if (!found.has(name.toLowerCase())) found.set(name.toLowerCase(), name)
    }
  }
  cachedInstalledFonts = found.size > 0 ? found : null
  return cachedInstalledFonts
}

/**
 * resvg only renders the exact font family it can find; a missing first family falls back to a
 * serif default instead of walking the CSS font stack. Pick the first installed candidate so
 * snapshots keep the intended sans-serif look on Linux/macOS/Windows.
 */
function pickRasterFont(theme, element) {
  const candidates = [
    element?.fontFace,
    theme.font,
    ...FONT_FALLBACKS.filter((name) => name !== "sans-serif"),
    "Noto Sans",
    "DejaVu Sans",
    "Liberation Sans",
    "Arial",
  ].filter(Boolean)
  const installed = installedFonts()
  if (!installed) return candidates[0]
  for (const name of candidates) {
    const hit = installed.get(String(name).toLowerCase())
    if (hit) return hit
  }
  return candidates[0]
}

function charWidth(ch, fontPx) {
  const code = ch.codePointAt(0)
  if (ch === " " || ch === "\t" || ch === "\u00a0") return fontPx * 0.3
  const isWide =
    code >= 0x1100 &&
    (code <= 0x115f ||
      code === 0x2329 ||
      code === 0x232a ||
      (code >= 0x2e80 && code <= 0xa4cf) ||
      (code >= 0xac00 && code <= 0xd7a3) ||
      (code >= 0xf900 && code <= 0xfaff) ||
      (code >= 0xfe30 && code <= 0xfe6f) ||
      (code >= 0xff00 && code <= 0xff60) ||
      (code >= 0xffe0 && code <= 0xffe6) ||
      (code >= 0x1f300 && code <= 0x1faff) ||
      (code >= 0x20000 && code <= 0x3fffd))
  if (isWide) return fontPx
  if (ch === "i" || ch === "l" || ch === "I" || ch === "." || ch === "," || ch === ":" || ch === ";" || ch === "'" || ch === "!" || ch === "|") return fontPx * 0.3
  if (ch === "m" || ch === "w" || ch === "M" || ch === "W") return fontPx * 0.82
  if (code >= 65 && code <= 90) return fontPx * 0.66
  if (code >= 97 && code <= 122) return fontPx * 0.54
  if (code >= 48 && code <= 57) return fontPx * 0.58
  return fontPx * 0.56
}

/** Greedy character-level wrapping. Approximation is intentional: it keeps the preview dependency-free. */
export function wrapText(text, fontPx, maxWidth, bold = false) {
  const factor = bold ? 1.04 : 1
  const source = String(text).split("\n")
  const result = []
  for (const paragraph of source) {
    if (paragraph === "") {
      result.push("")
      continue
    }
    let line = ""
    let width = 0
    for (const ch of paragraph) {
      const chW = charWidth(ch, fontPx) * factor
      if (line !== "" && width + chW > maxWidth) {
        result.push(line.replace(/[ \t]+$/, ""))
        if (ch === " " || ch === "\t") {
          line = ""
          width = 0
        } else {
          line = ch
          width = chW
        }
      } else {
        line += ch
        width += chW
      }
    }
    if (line !== "") result.push(line.replace(/[ \t]+$/, ""))
  }
  return result.length > 0 ? result : [""]
}

function clipDef(id, x, y, w, h) {
  return `<clipPath id="${id}"><rect x="${num(x)}" y="${num(y)}" width="${num(w)}" height="${num(h)}"/></clipPath>`
}

function textLineSvg({ text, x, y, fontPx, fill, bold, italic, underline, anchor, font }) {
  const attrs = [
    `x="${num(x)}"`,
    `y="${num(y)}"`,
    `font-size="${num(fontPx)}"`,
    `font-family="${esc(font)}"`,
    `fill="${esc(fill)}"`,
    `xml:space="preserve"`,
  ]
  if (bold) attrs.push('font-weight="700"')
  if (italic) attrs.push('font-style="italic"')
  if (underline) attrs.push('text-decoration="underline"')
  if (anchor && anchor !== "start") attrs.push(`text-anchor="${anchor}"`)
  return `<text ${attrs.join(" ")}>${xml(text)}</text>`
}

function textColor(theme, value, fallback = "fg") {
  return `#${resolveColor(value ?? fallback, theme)}`
}

function renderTextElement(element, theme, defs, resolveFont) {
  const x = element.x * SX
  const y = element.y * SY
  const w = element.w * SX
  const h = element.h * SY
  const margin = (element.margin ?? 0.04) * SX
  const fontPx = (element.fontSize ?? 16) * PT_PX
  const bold = element.bold === true
  const bullet = element.bullet === true
  const contentW = Math.max(1, w - 2 * margin)
  const contentH = Math.max(1, h - 2 * margin)
  const lineHeight =
    element.lineSpacing !== undefined
      ? element.lineSpacing * PT_PX
      : element.lineSpacingMultiple !== undefined
        ? fontPx * element.lineSpacingMultiple
        : fontPx * 1.25
  const paraGap = ((element.paraSpaceBefore ?? 0) + (element.paraSpaceAfter ?? (bullet ? 10 : 0))) * PT_PX
  const bulletIndent = bullet ? fontPx * 1.0 : 0
  const lines = Array.isArray(element.text) ? element.text : [element.text]

  const arranged = []
  let cursor = 0
  lines.forEach((sourceLine, index) => {
    if (index > 0 && paraGap > 0) cursor += paraGap
    const usable = bullet ? contentW - bulletIndent : contentW
    const wrapped = wrapText(sourceLine, fontPx, usable, bold)
    wrapped.forEach((text, lineIndex) => {
      arranged.push({
        text: bullet && lineIndex === 0 ? `• ${text}` : text,
        indent: bullet && lineIndex > 0 ? bulletIndent : 0,
        top: cursor,
      })
      cursor += lineHeight
    })
  })
  const totalHeight = cursor
  const valign = element.valign ?? "top"
  const offset = valign === "middle" ? Math.max(0, (contentH - totalHeight) / 2) : valign === "bottom" ? Math.max(0, contentH - totalHeight) : 0
  const align = element.align ?? "left"
  const anchor = align === "center" ? "middle" : align === "right" ? "end" : "start"
  const fill = textColor(theme, element.color)
  const font = resolveFont ? resolveFont(element) : fontStack(theme, element)
  const clipId = `clip-${safeId(element.id)}`
  defs.push(clipDef(clipId, x, y, w, h))

  const svgLines = arranged.map((line) => {
    let textX = x + margin + line.indent
    if (align === "center") textX = x + w / 2
    else if (align === "right") textX = x + w - margin
    const baseY = y + margin + offset + line.top + fontPx * 1.02
    return textLineSvg({
      text: line.text,
      x: textX,
      y: baseY,
      fontPx,
      fill,
      bold,
      italic: element.italic === true,
      underline: element.underline === true,
      anchor,
      font,
    })
  })
  return `<g clip-path="url(#${clipId})">${svgLines.join("")}</g>`
}

function renderRectElement(element, theme) {
  const x = element.x * SX
  const y = element.y * SY
  const w = element.w * SX
  const h = element.h * SY
  const fill = `#${resolveColor(element.fill ?? "card", theme)}`
  const opacity = element.transparency !== undefined ? Math.max(0, 1 - element.transparency / 100) : 1
  let attrs = `x="${num(x)}" y="${num(y)}" width="${num(w)}" height="${num(h)}" fill="${fill}"`
  if (opacity < 1) attrs += ` fill-opacity="${num(opacity)}"`
  if (element.line) {
    attrs += ` stroke="#${resolveColor(element.line, theme)}" stroke-width="${num((element.lineWidth ?? 1) * PT_PX)}"`
  }
  return `<rect ${attrs}/>`
}

function renderTableElement(element, theme, defs, resolveFont) {
  const x = element.x * SX
  const y = element.y * SY
  const cols = element.rows[0].length
  const colW = (element.colW ?? Array.from({ length: cols }, () => element.w / cols)).map((v) => v * SX)
  const rowHeightsIn = Array.isArray(element.rowH) ? element.rowH : element.rows.map(() => element.rowH ?? 0.42)
  const fontPx = (element.fontSize ?? 12) * PT_PX
  const headerFill = `#${resolveColor(element.headerFill ?? "accent", theme)}`
  const headerColor = textColor(theme, element.headerColor, "bg")
  const bodyFill = `#${resolveColor(element.fill ?? "card", theme)}`
  const bodyColor = textColor(theme, element.color, "fg")
  const border = `#${resolveColor(theme.border ? "border" : "muted", theme)}`
  const font = resolveFont ? resolveFont(element) : fontStack(theme, element)
  const pad = 0.05 * SX
  const lineHeight = fontPx * 1.2
  const parts = []

  let cursorY = y
  element.rows.forEach((row, rowIndex) => {
    const rowH = rowHeightsIn[rowIndex] * SY
    let cursorX = x
    row.forEach((cell, colIndex) => {
      const cellW = colW[colIndex]
      const header = rowIndex === 0
      const fill = header ? headerFill : bodyFill
      const color = header ? headerColor : bodyColor
      const align = header ? "center" : "left"
      parts.push(
        `<rect x="${num(cursorX)}" y="${num(cursorY)}" width="${num(cellW)}" height="${num(rowH)}" fill="${fill}" stroke="${border}" stroke-width="0.8"/>`,
      )
      const lines = wrapText(String(cell), fontPx, Math.max(1, cellW - 2 * pad), header)
      const totalH = lines.length * lineHeight
      const offset = Math.max(0, (rowH - totalH) / 2)
      const cellClip = `clip-${safeId(element.id)}-${rowIndex}-${colIndex}`
      defs.push(clipDef(cellClip, cursorX, cursorY, cellW, rowH))
      const texts = lines.map((line, i) => {
        const tx = align === "center" ? cursorX + cellW / 2 : cursorX + pad
        const ty = cursorY + offset + (i + 1) * lineHeight - fontPx * 0.22
        return textLineSvg({ text: line, x: tx, y: ty, fontPx, fill: color, bold: header, anchor: align === "center" ? "middle" : "start", font })
      })
      parts.push(`<g clip-path="url(#${cellClip})">${texts.join("")}</g>`)
      cursorX += cellW
    })
    cursorY += rowH
  })
  return parts.join("")
}

function chartLegend(labels, palette, box, fontPx, font) {
  const items = []
  const maxItems = labels.length
  const itemH = fontPx * 1.6
  const startY = box.cy - (maxItems * itemH) / 2 + itemH / 2
  const labelColor = `#${box.textColor}`
  labels.forEach((label, i) => {
    const ly = startY + i * itemH
    const swatch = Math.min(9, itemH * 0.55)
    items.push(`<rect x="${num(box.x)}" y="${num(ly - swatch / 2)}" width="${num(swatch)}" height="${num(swatch)}" rx="1.5" fill="${palette[i % palette.length]}"/>`)
    const labelText = String(label).length > 14 ? `${String(label).slice(0, 13)}…` : String(label)
    items.push(textLineSvg({ text: labelText, x: box.x + swatch + 5, y: ly + fontPx * 0.34, fontPx, fill: labelColor, font }))
  })
  return items.join("")
}

function renderChartElement(element, theme, defs, resolveFont) {
  const x = element.x * SX
  const y = element.y * SY
  const w = element.w * SX
  const h = element.h * SY
  const palette = (element.chartColors ?? CHART_PALETTE_TOKENS).map((token) => `#${resolveColor(token, theme)}`)
  const labels = element.labels.map(String)
  const values = element.values
  const font = resolveFont ? resolveFont({}) : fontStack(theme, {})
  const axisColor = textColor(theme, "muted")
  const dataLabelColor = textColor(theme, element.dataLabelColor ?? "fg")
  const dataLabelFontPx = (element.dataLabelFontSize ?? 10) * PT_PX
  const legendFontPx = (element.legendFontSize ?? 10) * PT_PX
  const legendTextColor = resolveColor(element.legendColor ?? "fg", theme)
  const border = `#${resolveColor(theme.border ? "border" : "muted", theme)}`
  const clipId = `clip-${safeId(element.id)}`
  defs.push(clipDef(clipId, x, y, w, h))
  const parts = []

  if (element.chartType === "pie") {
    const total = values.reduce((sum, v) => sum + Math.max(0, v), 0)
    const showLegend = element.showLegend !== false
    const legendW = showLegend ? w * 0.36 : 0
    const pieBoxW = w - legendW
    const radius = Math.max(4, Math.min(pieBoxW, h) * 0.44)
    const cx = x + pieBoxW / 2
    const cy = y + h / 2
    const showValue = element.showValue === true
    const showPercent = element.showPercent !== undefined ? element.showPercent === true : element.showValue !== true
    const showCategory = element.showCategoryName === true
    const showSeries = element.showSeriesName === true && typeof element.seriesName === "string" && element.seriesName.length > 0
    const dataLabels = []
    const makeLabel = (value, index) => {
      const pieces = []
      if (showSeries) pieces.push(element.seriesName)
      if (showCategory) pieces.push(labels[index] ?? "")
      if (showValue) pieces.push(String(value))
      if (showPercent && total > 0) pieces.push(`${Math.round((Math.max(0, value) / total) * 100)}%`)
      return pieces.filter((piece) => piece !== "").join(" ")
    }
    if (total <= 0) {
      parts.push(textLineSvg({ text: "no data", x: cx, y: cy, fontPx: 14, fill: axisColor, anchor: "middle", font }))
    } else if (values.length === 1) {
      parts.push(`<circle cx="${num(cx)}" cy="${num(cy)}" r="${num(radius)}" fill="${palette[0]}"/>`)
      const label = makeLabel(values[0], 0)
      if (label) dataLabels.push({ x: cx, y: cy + dataLabelFontPx * 0.35, text: label })
    } else {
      let angle = -Math.PI / 2
      values.forEach((value, i) => {
        const slice = (Math.max(0, value) / total) * Math.PI * 2
        if (slice <= 0) return
        const a0 = angle
        const a1 = angle + slice
        const x0 = cx + radius * Math.cos(a0)
        const y0 = cy + radius * Math.sin(a0)
        const x1 = cx + radius * Math.cos(a1)
        const y1 = cy + radius * Math.sin(a1)
        const large = slice > Math.PI ? 1 : 0
        parts.push(
          `<path d="M ${num(cx)} ${num(cy)} L ${num(x0)} ${num(y0)} A ${num(radius)} ${num(radius)} 0 ${large} 1 ${num(x1)} ${num(y1)} Z" fill="${palette[i % palette.length]}" stroke="${num(1)}" stroke-opacity="0.35"/>`,
        )
        const label = makeLabel(value, i)
        if (label) {
          const mid = a0 + slice / 2
          dataLabels.push({
            x: cx + radius * 0.62 * Math.cos(mid),
            y: cy + radius * 0.62 * Math.sin(mid) + dataLabelFontPx * 0.35,
            text: label,
          })
        }
        angle = a1
      })
    }
    for (const label of dataLabels) {
      parts.push(textLineSvg({ text: label.text, x: label.x, y: label.y, fontPx: dataLabelFontPx, fill: dataLabelColor, anchor: "middle", font }))
    }
    if (showLegend) {
      parts.push(chartLegend(labels, palette, { x: x + pieBoxW + 8, cy: y + h / 2, textColor: legendTextColor }, legendFontPx, font))
    }
    return `<g clip-path="url(#${clipId})">${parts.join("")}</g>`
  }

  // XY charts (bar / line): value axis + plot layout come from the same computeValueAxisScale() that the compiler
  // writes into valAxisMinVal / valAxisMaxVal / valAxisMajorUnit, so preview ticks match the exported PPTX.
  const axis = computeValueAxisScale(values)
  const axisFontPx = 12 * PT_PX
  const tickLabels = axis.ticks.map((tick) => formatAxisTick(tick, axis.step))
  const maxLabelLength = Math.max(...tickLabels.map((label) => label.length), 1)
  const padLeft = Math.ceil(maxLabelLength * axisFontPx * 0.62 + 10)
  const padRight = 10
  const padTop = Math.ceil(axisFontPx * 0.9)
  const padBottom = Math.ceil(axisFontPx + 14)
  const plotX = x + padLeft
  const plotRight = x + w - padRight
  const plotTop = y + padTop
  const plotBottom = y + h - padBottom
  const plotW = Math.max(1, plotRight - plotX)
  const plotH = Math.max(1, plotBottom - plotTop)
  const yFor = (value) => plotBottom - ((value - axis.min) / (axis.max - axis.min)) * plotH
  const axisLine = `#${resolveColor("muted", theme)}`
  const valueColor = dataLabelColor
  const showValue = element.showValue ?? true
  const catFontPx = axisFontPx

  // value axis line + baseline + ticks
  parts.push(`<line x1="${num(plotX)}" y1="${num(plotTop)}" x2="${num(plotX)}" y2="${num(plotBottom)}" stroke="${axisLine}" stroke-width="1"/>`)
  parts.push(`<line x1="${num(plotX)}" y1="${num(plotBottom)}" x2="${num(plotRight)}" y2="${num(plotBottom)}" stroke="${axisLine}" stroke-width="1"/>`)
  axis.ticks.forEach((tick, i) => {
    const ty = yFor(tick)
    parts.push(`<line x1="${num(plotX - 4)}" y1="${num(ty)}" x2="${num(plotX)}" y2="${num(ty)}" stroke="${axisLine}" stroke-width="1"/>`)
    parts.push(textLineSvg({ text: tickLabels[i], x: plotX - 7, y: ty + axisFontPx * 0.36, fontPx: axisFontPx, fill: axisColor, anchor: "end", font }))
  })

  const labelY = plotBottom + catFontPx + 4
  if (element.chartType === "line") {
    const points = values.map((value, i) => {
      const px = values.length === 1 ? plotX + plotW / 2 : plotX + (i / (values.length - 1)) * plotW
      return { px, py: yFor(value), value, i }
    })
    const poly = points.map((p) => `${num(p.px)},${num(p.py)}`).join(" ")
    parts.push(`<polygon points="${num(plotX)},${num(plotBottom)} ${poly} ${num(plotRight)},${num(plotBottom)}" fill="${palette[0]}" fill-opacity="0.12"/>`)
    parts.push(`<polyline points="${poly}" fill="none" stroke="${palette[0]}" stroke-width="2.5" stroke-linejoin="round" stroke-linecap="round"/>`)
    for (const p of points) parts.push(`<line x1="${num(p.px)}" y1="${num(plotBottom)}" x2="${num(p.px)}" y2="${num(plotBottom + 4)}" stroke="${axisLine}" stroke-width="1"/>`)
    points.forEach((p) => {
      parts.push(`<circle cx="${num(p.px)}" cy="${num(p.py)}" r="3.2" fill="${palette[0]}"/>`)
      if (showValue) {
        const short = String(p.value).length > 7 ? String(p.value).slice(0, 6) + "…" : String(p.value)
        parts.push(
          textLineSvg({
            text: short,
            x: p.px,
            y: Math.max(y + dataLabelFontPx, p.py - dataLabelFontPx * 0.65),
            fontPx: dataLabelFontPx,
            fill: valueColor,
            anchor: "middle",
            font,
          }),
        )
      }
      const label = labels[p.i] ?? ""
      const labelText = label.length > 12 ? label.slice(0, 11) + "…" : label
      // Edge labels anchor inward so they stay inside the chart box instead of being clipped by its clipPath.
      const labelAnchor = points.length === 1 ? "middle" : p.i === 0 ? "start" : p.i === points.length - 1 ? "end" : "middle"
      parts.push(textLineSvg({ text: labelText, x: p.px, y: labelY, fontPx: catFontPx, fill: axisColor, anchor: labelAnchor, font }))
    })
    return `<g clip-path="url(#${clipId})">${parts.join("")}</g>`
  }

  // bar / column chart (single series)
  const slotW = plotW / values.length
  const barW = Math.max(4, Math.min(slotW * 0.58, 52))
  for (let i = 0; i <= values.length; i += 1) {
    const tx = plotX + slotW * i
    parts.push(`<line x1="${num(tx)}" y1="${num(plotBottom)}" x2="${num(tx)}" y2="${num(plotBottom + 4)}" stroke="${axisLine}" stroke-width="1"/>`)
  }
  values.forEach((value, i) => {
    const ratio = Math.max(0, Math.min(1, (value - axis.min) / (axis.max - axis.min)))
    const height = Math.max(1, ratio * plotH)
    const barX = plotX + slotW * i + (slotW - barW) / 2
    const barY = plotBottom - height
    // PptxGenJS colors single-series bars point-by-point from chartColors (dPt per bar), so match that in previews.
    parts.push(`<rect x="${num(barX)}" y="${num(barY)}" width="${num(barW)}" height="${num(height)}" fill="${palette[i % palette.length]}" rx="1.5"/>`)
    if (showValue) {
      const short = String(value).length > 7 ? String(value).slice(0, 6) + "…" : String(value)
      parts.push(
        textLineSvg({
          text: short,
          x: barX + barW / 2,
          y: Math.max(y + dataLabelFontPx, barY - dataLabelFontPx * 0.35),
          fontPx: dataLabelFontPx,
          fill: valueColor,
          anchor: "middle",
          font,
        }),
      )
    }
    const label = labels[i] ?? ""
    parts.push(textLineSvg({ text: label.length > 12 ? label.slice(0, 11) + "…" : label, x: plotX + slotW * (i + 0.5), y: labelY, fontPx: catFontPx, fill: axisColor, anchor: "middle", font }))
  })
  return `<g clip-path="url(#${clipId})">${parts.join("")}</g>`
}

async function resolveImageHref(element, deckDir) {
  if (element.data) return element.data
  const absolute = path.resolve(deckDir, element.path)
  const relative = path.relative(path.resolve(deckDir), absolute)
  if (relative.startsWith("..") || path.isAbsolute(relative)) return null
  try {
    const buffer = await fs.readFile(absolute)
    const ext = path.extname(absolute).toLowerCase()
    const mime = { ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp", ".svg": "image/svg+xml" }[ext] ?? "image/png"
    return `data:${mime};base64,${buffer.toString("base64")}`
  } catch {
    return null
  }
}

async function renderImageElement(element, theme, deckDir, defs) {
  const x = element.x * SX
  const y = element.y * SY
  const w = element.w * SX
  const h = element.h * SY
  const href = await resolveImageHref(element, deckDir)
  if (!href) {
    return `<g><rect x="${num(x)}" y="${num(y)}" width="${num(w)}" height="${num(h)}" fill="#E2E8F0" stroke="#94A3B8" stroke-dasharray="6 4"/><text x="${num(x + w / 2)}" y="${num(y + h / 2)}" font-size="12" font-family="sans-serif" fill="#64748B" text-anchor="middle">image not found</text></g>`
  }
  return `<image x="${num(x)}" y="${num(y)}" width="${num(w)}" height="${num(h)}" preserveAspectRatio="none" href="${esc(href)}"/>`
}

/**
 * Build a self-contained SVG preview of one slide from the deck spec.
 * @param {{ spec: object, slide: object, deckDir: string }} input
 */
export async function renderSlideSvg({ spec, slide, deckDir, resolveFont }) {
  const theme = spec.theme
  const defs = []
  const parts = []
  for (const element of slide.elements ?? []) {
    if (element.type === "rect") {
      parts.push(renderRectElement(element, theme))
    } else if (element.type === "text") {
      parts.push(renderTextElement(element, theme, defs, resolveFont))
    } else if (element.type === "table") {
      parts.push(renderTableElement(element, theme, defs, resolveFont))
    } else if (element.type === "chart") {
      parts.push(renderChartElement(element, theme, defs, resolveFont))
    } else if (element.type === "image") {
      parts.push(await renderImageElement(element, theme, deckDir, defs))
    }
  }
  const background = `#${resolveColor(slide.background ?? "bg", theme)}`
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${SVG_W}" height="${SVG_H}" viewBox="0 0 ${SVG_W} ${SVG_H}">` +
    `<defs>${defs.join("")}</defs>` +
    `<rect x="0" y="0" width="${SVG_W}" height="${SVG_H}" fill="${background}"/>` +
    parts.join("") +
    `</svg>`
  )
}

/**
 * Snapshot one slide of a deck to decks/<deck>/out/snapshots/<slide>.png.
 * @param {{ baseDir: string, deck?: string, slide: string, scale?: number }} input
 */
export async function snapshotSlide({ baseDir, deck = DEFAULT_DECK, slide, scale = DEFAULT_SCALE }) {
  if (typeof slide !== "string" || !slide) throw new DeckError("slide id is required (see ppt_inspect for slide ids)", { code: "INVALID_SLIDE" })
  if (!isFiniteNumber(scale) || scale < MIN_SCALE || scale > MAX_SCALE) {
    throw new DeckError(`scale must be a number between ${MIN_SCALE} and ${MAX_SCALE}`, { code: "INVALID_SCALE" })
  }
  const { paths, spec } = await loadSpec(baseDir, deck)
  const slideIndex = spec.slides.findIndex((s) => s.id === slide)
  if (slideIndex < 0) {
    const available = spec.slides.map((s) => s.id).join(", ") || "(no slides)"
    throw new DeckError(`slide ${JSON.stringify(slide)} was not found; available slides: ${available}`, { code: "UNKNOWN_SLIDE" })
  }
  const slideSpec = spec.slides[slideIndex]
  const svg = await renderSlideSvg({
    spec,
    slide: slideSpec,
    deckDir: paths.deckDir,
    resolveFont: (element) => pickRasterFont(spec.theme, element),
  })

  let Resvg
  try {
    ;({ Resvg } = await import("@resvg/resvg-js"))
  } catch (error) {
    throw new DeckError(`snapshot renderer is unavailable (@resvg/resvg-js failed to load): ${error?.message || error}`, {
      code: "SNAPSHOT_RENDERER_UNAVAILABLE",
    })
  }
  const width = Math.round(SVG_W * scale)
  const height = Math.round(SVG_H * scale)
  const resvg = new Resvg(svg, {
    fitTo: { mode: "width", value: width },
    font: { loadSystemFonts: true },
  })
  const png = resvg.render().asPng()
  const snapshotDir = path.join(paths.outDir, "snapshots")
  await fs.mkdir(snapshotDir, { recursive: true })
  const imagePath = path.join(snapshotDir, `${slide}.png`)
  await fs.writeFile(imagePath, png)
  return {
    paths,
    slide: slideSpec.id,
    slideIndex,
    imagePath,
    width,
    height,
    bytes: png.length,
    scale,
    elementCount: slideSpec.elements.length,
    engine: "svg-preview",
  }
}

export { SVG_W, SVG_H, DEFAULT_SCALE }
