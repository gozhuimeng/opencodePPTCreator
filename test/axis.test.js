import test from "node:test"
import assert from "node:assert/strict"
import { computeValueAxisScale, formatAxisTick } from "../src/axis.js"

test("computeValueAxisScale picks deterministic nice ticks shared by export and previews", () => {
  assert.deepEqual(computeValueAxisScale([5, 18, 17, 11]), { min: 0, max: 20, step: 5, ticks: [0, 5, 10, 15, 20] })
  assert.deepEqual(computeValueAxisScale([12, 20, 31, 44]), { min: 0, max: 50, step: 10, ticks: [0, 10, 20, 30, 40, 50] })
  assert.deepEqual(computeValueAxisScale([0, 100]), { min: 0, max: 100, step: 20, ticks: [0, 20, 40, 60, 80, 100] })
  assert.deepEqual(computeValueAxisScale([-15, 8]), { min: -15, max: 10, step: 5, ticks: [-15, -10, -5, 0, 5, 10] })
  assert.deepEqual(computeValueAxisScale([0, 0]), { min: 0, max: 1, step: 0.2, ticks: [0, 0.2, 0.4, 0.6, 0.8, 1] })
})

test("formatAxisTick trims floating noise and respects the tick step precision", () => {
  assert.equal(formatAxisTick(0, 5), "0")
  assert.equal(formatAxisTick(20, 5), "20")
  assert.equal(formatAxisTick(0.30000000000000004, 0.1), "0.3")
  assert.equal(formatAxisTick(0.6000000000000001, 0.2), "0.6")
  assert.equal(formatAxisTick(1.5, 0.5), "1.5")
  assert.equal(formatAxisTick(-20, 10), "-20")
})
