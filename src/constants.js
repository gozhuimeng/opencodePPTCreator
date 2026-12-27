export const SPEC_VERSION = 1
export const ANNOTATIONS_VERSION = 1

export const SLIDE_W = 13.333
export const SLIDE_H = 7.5

export const DEFAULT_DECK = "main"
export const PLUGIN_NAME = "@zephyr.m/opencode-ppt-creator"
export const PLUGIN_ID = "opencode-ppt-creator"
export const PLUGIN_VERSION = "0.1.0"
export const DECKS_DIR = "decks"
export const OUT_DIR = "out"
export const PPTX_FILE = "deck.pptx"
export const REVIEW_FILE = "review.html"

export const DECK_NAME_RE = /^[A-Za-z0-9][A-Za-z0-9_-]*$/
export const ID_RE = /^[A-Za-z0-9][A-Za-z0-9_.-]*$/
export const ROLE_RE = /^[A-Za-z][A-Za-z0-9_-]*$/
export const HEX_RE = /^[0-9A-Fa-f]{6}$/

export const ELEMENT_TYPES = ["text", "rect", "table", "chart", "image"]
export const CHART_TYPES = ["bar", "line", "pie"]

export const DEFAULT_THEME = Object.freeze({
  bg: "FFFFFF",
  fg: "0F172A",
  muted: "64748B",
  accent: "2563EB",
  accent2: "10B981",
  accent3: "F59E0B",
  card: "F1F5F9",
  border: "CBD5E1",
  font: "Microsoft YaHei",
})

export const CHART_PALETTE_TOKENS = ["accent", "accent2", "accent3", "muted"]

export const ANNOTATION_KINDS = ["change_request", "question", "note"]
export const ANNOTATION_STATUSES = ["open", "resolved"]
