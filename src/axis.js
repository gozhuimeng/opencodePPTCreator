/**
 * Deterministic value-axis scale shared by the PPTX compiler and the previews.
 * Both the exported chart (valAxisMinVal / valAxisMaxVal / valAxisMajorUnit) and the
 * HTML/SVG previews draw ticks from this scale, so the axis never differs between them.
 */
function clean(value) {
  return Number(value.toPrecision(12))
}

export function computeValueAxisScale(values) {
  const numbers = (Array.isArray(values) ? values : []).filter((value) => typeof value === "number" && Number.isFinite(value))
  const dataMin = Math.min(0, ...numbers)
  let dataMax = Math.max(0, ...numbers)
  if (dataMin === dataMax) dataMax = dataMin + 1
  const range = Math.max(dataMax - dataMin, 1e-9)
  const rawStep = range / 5
  const magnitude = Math.pow(10, Math.floor(Math.log10(rawStep)))
  const candidate = [1, 2, 5, 10].map((factor) => factor * magnitude).find((step) => step >= rawStep - 1e-12) ?? 10 * magnitude
  const step = clean(candidate)
  const min = dataMin < 0 ? clean(Math.floor(dataMin / step) * step) : 0
  let max = clean(Math.ceil(dataMax / step) * step)
  if (max <= min) max = clean(min + step)
  const count = Math.max(1, Math.round((max - min) / step))
  const ticks = []
  for (let i = 0; i <= count; i += 1) ticks.push(clean(min + i * step))
  return { min, max, step, ticks }
}

export function formatAxisTick(value, step) {
  const decimals = Math.max(0, -Math.floor(Math.log10(step) + 1e-12))
  const rounded = Number(value.toFixed(Math.min(decimals, 10)))
  return String(Object.is(rounded, -0) ? 0 : rounded)
}
