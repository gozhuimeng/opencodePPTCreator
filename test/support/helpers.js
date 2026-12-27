import fs from "node:fs/promises"
import os from "node:os"
import path from "node:path"
import { normalizeSpec } from "../../src/spec.js"

export const TINY_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="

export function makeBaseSpec() {
  return normalizeSpec({
    version: 1,
    meta: { title: "Test Deck", author: "Tester" },
    theme: {},
    slides: [
      {
        id: "s01",
        notes: "开场备注",
        elements: [
          { id: "s01.title", type: "text", role: "title", x: 0.9, y: 2.2, w: 11.5, h: 1.0, text: "年度技术路线图", fontSize: 40, bold: true },
          { id: "s01.subtitle", type: "text", role: "subtitle", x: 0.92, y: 3.35, w: 10, h: 0.6, text: "从原型到规模化交付", fontSize: 20, color: "muted" },
          { id: "s01.accent", type: "rect", role: "decor", x: 0.55, y: 2.35, w: 0.12, h: 1.4, fill: "accent" },
          { id: "s01.footer", type: "text", role: "footer", x: 0.92, y: 6.7, w: 6, h: 0.35, text: "内部评审", fontSize: 12, color: "muted" },
        ],
      },
      {
        id: "s02",
        elements: [
          { id: "s02.title", type: "text", role: "title", x: 0.8, y: 0.5, w: 11.5, h: 0.7, text: "三条主线，一个目标", fontSize: 30, bold: true },
          {
            id: "s02.bullets",
            type: "text",
            role: "body",
            x: 0.8,
            y: 1.6,
            w: 6.2,
            h: 3.8,
            fontSize: 18,
            bullet: true,
            text: ["统一数据底座", "工具链内嵌到研发流程", "按周交付可验证结果"],
          },
          { id: "s02.card1", type: "rect", role: "card", x: 7.4, y: 1.6, w: 2.45, h: 1.55, fill: "card" },
          { id: "s02.kpi1", type: "text", role: "kpi", x: 7.6, y: 1.78, w: 2.1, h: 0.6, text: "42%", fontSize: 30, bold: true, color: "accent" },
          { id: "s02.kpi1.label", type: "text", role: "label", x: 7.6, y: 2.48, w: 2.1, h: 0.4, text: "交付周期缩短", fontSize: 12, color: "muted" },
          {
            id: "s02.table",
            type: "table",
            role: "table",
            x: 7.4,
            y: 3.5,
            w: 5.1,
            h: 1.9,
            colW: [1.5, 2.0, 1.6],
            rowH: 0.44,
            fontSize: 12,
            rows: [
              ["阶段", "目标", "负责人"],
              ["Q1", "底座统一", "平台组"],
              ["Q2", "流程嵌入", "效能组"],
              ["Q3", "规模化", "业务组"],
            ],
          },
          { id: "s02.chart", type: "chart", role: "chart", x: 0.8, y: 5.55, w: 5.4, h: 1.5, chartType: "bar", labels: ["Q1", "Q2", "Q3", "Q4"], values: [12, 20, 31, 44] },
        ],
      },
    ],
  })
}

export async function makeTempDir(prefix = "opencode-ppt-test-") {
  return fs.mkdtemp(path.join(os.tmpdir(), prefix))
}

export async function exists(filePath) {
  try {
    await fs.access(filePath)
    return true
  } catch {
    return false
  }
}
