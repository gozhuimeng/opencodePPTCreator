import { REVIEW_CLIENT_SCRIPT } from "./review-client.js"

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch])
}

function safeInlineJson(value) {
  return JSON.stringify(value).replace(/</g, "\\u003c").replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029")
}

const STYLES = `
:root { color-scheme: light; }
* { box-sizing: border-box; }
body {
  margin: 0;
  background: #eef2f7;
  color: #0f172a;
  font-family: system-ui, -apple-system, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif;
  font-size: 14px;
}
button { font-family: inherit; }
.topbar {
  position: sticky; top: 0; z-index: 30;
  display: flex; align-items: center; gap: 14px; flex-wrap: wrap;
  padding: 12px 24px; background: #ffffff; border-bottom: 1px solid #e2e8f0;
  box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
}
.brand { font-weight: 800; letter-spacing: -0.01em; color: #1d4ed8; font-size: 14px; white-space: nowrap; }
.titles h1 { font-size: 16px; margin: 0; line-height: 1.25; }
.stats { font-size: 12px; color: #64748b; margin-top: 2px; }
.spacer { flex: 1 1 auto; }
.status-pill { font-size: 12px; padding: 4px 10px; border-radius: 999px; white-space: nowrap; }
.status-pill.served { background: #dcfce7; color: #166534; }
.status-pill.static { background: #fef3c7; color: #92400e; }
.build-badge { font-size: 12px; padding: 4px 10px; border-radius: 999px; white-space: nowrap; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; }
.build-badge.ok { background: #f1f5f9; color: #475569; }
.build-badge.stale { background: #fee2e2; color: #b91c1c; font-weight: 600; }
.sync-warning { display: none; max-width: 1672px; margin: 14px auto 0; padding: 10px 16px; border-radius: 10px; background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; font-size: 13px; line-height: 1.55; }
.sync-warning.show { display: block; }
@media (max-width: 1720px) { .sync-warning { margin: 14px 24px 0; } }
.btn {
  border: 1px solid #cbd5e1; background: #ffffff; color: #0f172a;
  border-radius: 8px; padding: 7px 12px; font-size: 13px; cursor: pointer;
}
.btn:hover { background: #f8fafc; }
.btn-primary { background: #2563eb; border-color: #2563eb; color: #ffffff; font-weight: 600; }
.btn-primary:hover { background: #1d4ed8; }
.btn-small { padding: 4px 9px; font-size: 12px; }
.link-btn { border: none; background: none; color: #2563eb; cursor: pointer; font-size: 12px; padding: 0 4px; text-decoration: underline; }
.layout {
  display: flex; align-items: flex-start; gap: 22px;
  padding: 20px 24px 70px; max-width: 1720px; margin: 0 auto;
}
.slides-pane {
  --slide-scale: 1;
  flex: 1 1 auto; min-width: 0; display: flex; flex-direction: column; align-items: center; gap: 26px;
  overflow-x: auto; padding-bottom: 10px;
}
.slide-block { width: calc(1120px * var(--slide-scale, 1)); flex: 0 0 auto; }
.slide-head { display: flex; align-items: center; gap: 10px; margin-bottom: 6px; color: #475569; font-size: 13px; min-height: 20px; }
.slide-label { font-weight: 700; color: #1e293b; white-space: nowrap; }
.slide-notes { color: #64748b; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 60%; }
.slide-head .link-btn { margin-left: auto; white-space: nowrap; }
.slide-viewport {
  position: relative; width: calc(1120px * var(--slide-scale, 1)); height: calc(630px * var(--slide-scale, 1));
  overflow: hidden; border-radius: 4px; background: #ffffff;
  box-shadow: 0 12px 32px rgba(15, 23, 42, 0.16), 0 0 0 1px rgba(15, 23, 42, 0.08);
}
.slide-canvas {
  position: absolute; left: 0; top: 0; width: 1120px; height: 630px; overflow: hidden;
  background: #ffffff; transform: scale(var(--slide-scale, 1)); transform-origin: top left;
}
.slide-overlay { position: absolute; inset: 0; pointer-events: none; }
.hl { position: absolute; display: none; box-sizing: border-box; border-radius: 2px; pointer-events: none; }
.hl-hover { border: 2px solid rgba(37, 99, 235, 0.55); }
.hl-selected { border: 3px solid #f97316; }
.el {
  position: absolute; box-sizing: border-box; cursor: pointer; border-radius: 2px;
}
.el-inner { width: 100%; height: 100%; overflow: hidden; box-sizing: border-box; }
.el:focus-visible { outline: 3px solid #2563eb; outline-offset: 1px; }
.el-text .el-inner { display: flex; flex-direction: column; overflow-wrap: anywhere; line-height: 1.25; }
.text-line { white-space: pre-wrap; }
.text-line.bullet { padding-left: 1em; text-indent: -1em; }
.preview-table { width: 100%; height: 100%; border-collapse: collapse; table-layout: fixed; }
.preview-table th, .preview-table td { border: 1px solid #cbd5e1; padding: 2px 6px; overflow: hidden; word-break: break-word; vertical-align: middle; }
.part { cursor: pointer; }
.preview-table th.part:hover, .preview-table td.part:hover { box-shadow: inset 0 0 0 2px #2563eb; }
.preview-table th.part-selected, .preview-table td.part-selected { box-shadow: inset 0 0 0 3px #f97316 !important; }
.chart-xy { position: relative; width: 100%; height: 100%; overflow: hidden; }
.chart-axis-line { position: absolute; pointer-events: none; }
.chart-yaxis-line { width: 1px; }
.chart-xaxis-line { height: 1px; }
.chart-ytick { position: absolute; width: 4px; height: 1px; pointer-events: none; }
.chart-xtick { position: absolute; width: 1px; height: 4px; pointer-events: none; }
.chart-ylabel { position: absolute; transform: translateY(-50%); text-align: right; line-height: 1; white-space: nowrap; pointer-events: none; }
.chart-plot { position: absolute; }
.chart-bars { position: absolute; inset: 0; display: flex; align-items: stretch; gap: 8px; }
.bar-col { position: relative; flex: 1 1 0; min-width: 0; height: 100%; }
.bar { position: absolute; bottom: 0; left: 50%; transform: translateX(-50%); width: 70%; max-width: 46px; min-height: 2px; border-radius: 3px 3px 0 0; }
.bar-val { position: absolute; transform: translateX(-50%); padding: 1px 3px; border-radius: 3px; line-height: 1.1; white-space: nowrap; }
.chart-x-labels { position: absolute; overflow: hidden; }
.chart-x-labels.bar-labels { display: flex; align-items: flex-start; }
.chart-x-labels.bar-labels .cat-label { flex: 1 1 0; min-width: 0; text-align: center; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; padding: 1px 2px; box-sizing: border-box; line-height: 1.15; border-radius: 3px; }
.chart-x-labels.line-labels .cat-label { line-height: 1.15; border-radius: 3px; cursor: pointer; }
.bar.part:hover { filter: brightness(1.08); outline: 2px solid rgba(37, 99, 235, 0.85); outline-offset: 1px; }
.bar.part-selected { outline: 3px solid #f97316; outline-offset: 1px; }
.bar-val.part:hover, .cat-label.part:hover { background: rgba(37, 99, 235, 0.12); box-shadow: 0 0 0 1px rgba(37, 99, 235, 0.65); }
.bar-val.part-selected, .cat-label.part-selected { background: rgba(249, 115, 22, 0.16); box-shadow: 0 0 0 2px #f97316; color: #c2410c !important; }
.line-svg { position: absolute; left: 0; top: 0; width: 100%; height: 100%; overflow: visible; }
.line-point { position: absolute; width: 0; height: 0; }
.line-hit { position: absolute; left: -13px; top: -13px; width: 26px; height: 26px; border-radius: 50%; }
.line-dot { position: absolute; left: -5.5px; top: -5.5px; width: 11px; height: 11px; border-radius: 50%; box-shadow: 0 0 0 2px #ffffff; pointer-events: none; }
.line-val { position: absolute; left: 0; bottom: 9px; transform: translateX(-50%); line-height: 1.1; white-space: nowrap; padding: 1px 3px; border-radius: 3px; cursor: pointer; }
.line-point.part:hover .line-dot { box-shadow: 0 0 0 2px #ffffff, 0 0 0 4px rgba(37, 99, 235, 0.85); }
.line-point.part:hover .line-val { background: rgba(37, 99, 235, 0.12); box-shadow: 0 0 0 1px rgba(37, 99, 235, 0.65); }
.line-point.part-selected .line-dot { background: #f97316 !important; box-shadow: 0 0 0 2px #ffffff, 0 0 0 4px #f97316; }
.line-point.part-selected .line-val { background: rgba(249, 115, 22, 0.16); box-shadow: 0 0 0 2px #f97316; color: #c2410c !important; font-weight: 700; }
.chart-pie { width: 100%; height: 100%; display: flex; align-items: center; justify-content: center; gap: 12px; padding: 8px 10px; }
.pie-wrap { position: relative; height: 88%; aspect-ratio: 1 / 1; flex: 0 0 auto; max-width: 58%; }
.chart-pie.no-legend .pie-wrap { max-width: 100%; }
.pie-svg { width: 100%; height: 100%; display: block; overflow: visible; filter: drop-shadow(0 2px 5px rgba(15, 23, 42, 0.16)); }
.pie-dlabels { position: absolute; inset: 0; pointer-events: none; }
.pie-dlabel { position: absolute; transform: translate(-50%, -50%); white-space: nowrap; line-height: 1.1; text-align: center; }
.pie-svg path.part:hover { stroke: #2563eb; stroke-opacity: 0.95; stroke-width: 2.4px; }
.pie-svg path.part-selected { stroke: #f97316; stroke-opacity: 1; stroke-width: 3.6px; }
.pie-svg circle.part-selected { stroke: #f97316; stroke-width: 3.6px; }
.pie-legend { display: flex; flex-direction: column; gap: 4px; max-width: 42%; overflow: hidden; font-size: 12px; line-height: 1.2; }
.legend-item { display: flex; align-items: center; gap: 6px; padding: 1px 4px; border-radius: 4px; white-space: nowrap; overflow: hidden; }
.legend-item.part:hover { background: rgba(37, 99, 235, 0.12); box-shadow: 0 0 0 1px rgba(37, 99, 235, 0.65); }
.legend-item.part-selected { background: rgba(249, 115, 22, 0.16); box-shadow: 0 0 0 2px #f97316; }
.legend-swatch { width: 10px; height: 10px; border-radius: 2px; flex: 0 0 auto; }
.legend-text { overflow: hidden; text-overflow: ellipsis; }
.el-image img { width: 100%; height: 100%; object-fit: fill; display: block; pointer-events: none; }
.el-badge {
  position: absolute; top: -9px; right: -9px; min-width: 18px; height: 18px; padding: 0 5px;
  border-radius: 9px; background: #f97316; color: #ffffff;
  font: 600 11px/18px system-ui, sans-serif; text-align: center;
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.3); pointer-events: none; z-index: 8; overflow: visible;
}
.sidebar {
  width: 410px; flex: 0 0 410px; position: sticky; top: 84px;
  max-height: calc(100vh - 104px); overflow-y: auto;
  display: flex; flex-direction: column; gap: 14px; padding-right: 2px;
}
.panel { background: #ffffff; border-radius: 12px; padding: 16px; box-shadow: 0 1px 3px rgba(15, 23, 42, 0.08), 0 0 0 1px rgba(15, 23, 42, 0.04); }
.panel h2 { font-size: 14px; margin: 0 0 10px; }
.panel-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 10px; }
.panel-head h2 { margin: 0; }
.count { color: #64748b; font-weight: 500; font-size: 12px; margin-left: 4px; }
.filter { display: inline-flex; background: #f1f5f9; border-radius: 8px; padding: 2px; }
.filter-btn { border: none; background: transparent; padding: 4px 10px; font-size: 12px; border-radius: 6px; cursor: pointer; color: #475569; }
.filter-btn.active { background: #ffffff; color: #0f172a; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.12); font-weight: 600; }
.message { display: none; padding: 9px 12px; border-radius: 8px; background: #eff6ff; color: #1d4ed8; font-size: 12px; line-height: 1.5; }
.message.show { display: block; }
.message.error { background: #fef2f2; color: #b91c1c; }
.selection-info { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 10px 12px; margin-bottom: 10px; }
.selection-info:empty { display: none; }
.sel-id { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 13px; font-weight: 700; color: #0f172a; word-break: break-all; }
.sel-meta { font-size: 12px; color: #64748b; margin-top: 3px; }
.sel-text { margin-top: 6px; font-size: 12px; color: #334155; line-height: 1.5; word-break: break-word; }
.sel-part { margin-top: 6px; font-size: 12px; font-weight: 600; color: #c2410c; line-height: 1.5; word-break: break-word; }
.part-back { margin-top: 5px; padding: 0; font-size: 12px; }
.sel-box { margin-top: 5px; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 11px; color: #94a3b8; }
.hint { font-size: 12px; color: #64748b; line-height: 1.6; background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: 10px; padding: 10px 12px; }
.hidden { display: none !important; }
.form-title { font-size: 12px; font-weight: 600; color: #334155; margin-bottom: 8px; }
.field-row { display: flex; gap: 10px; margin-bottom: 10px; }
.field-row label { flex: 1 1 0; font-size: 12px; color: #475569; display: flex; flex-direction: column; gap: 4px; }
.field-row select, .field-row input, textarea {
  width: 100%; border: 1px solid #cbd5e1; border-radius: 8px; padding: 7px 9px;
  font: inherit; font-size: 13px; color: #0f172a; background: #ffffff;
}
.field-row select:focus, .field-row input:focus, textarea:focus { outline: 2px solid rgba(37, 99, 235, 0.35); border-color: #2563eb; }
.quick-tags { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 8px; }
.tag-btn { border: 1px solid #dbe3ee; background: #f8fafc; border-radius: 999px; padding: 4px 10px; font-size: 12px; color: #334155; cursor: pointer; }
.tag-btn:hover { background: #eff6ff; border-color: #93c5fd; color: #1d4ed8; }
textarea { resize: vertical; min-height: 92px; line-height: 1.5; }
.form-actions { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-top: 10px; }
.kbd-hint { font-size: 11px; color: #94a3b8; }
.annotation-list { display: flex; flex-direction: column; gap: 10px; }
.empty { font-size: 12px; color: #94a3b8; padding: 10px 4px; text-align: center; }
.anno-card { border: 1px solid #e2e8f0; border-radius: 10px; padding: 10px 12px; background: #ffffff; }
.anno-card.resolved { background: #f8fafc; opacity: 0.82; }
.anno-top { display: flex; align-items: center; gap: 7px; flex-wrap: wrap; }
.anno-id { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 12px; font-weight: 700; color: #334155; }
.anno-kind { font-size: 11px; padding: 1px 7px; border-radius: 999px; font-weight: 600; }
.kind-change_request { background: #eff6ff; color: #1d4ed8; }
.kind-question { background: #fef3c7; color: #92400e; }
.kind-note { background: #f1f5f9; color: #475569; }
.anno-author { font-size: 11px; color: #94a3b8; margin-left: auto; }
.anno-target { display: inline-block; margin: 6px 0 4px; border: none; background: #f1f5f9; color: #1e40af; border-radius: 6px; padding: 2px 7px; font: 12px ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; cursor: pointer; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.anno-target:hover { background: #dbeafe; }
.anno-instruction { font-size: 13px; line-height: 1.55; color: #0f172a; white-space: pre-wrap; word-break: break-word; }
.anno-reply { margin-top: 6px; padding: 6px 8px; background: #f8fafc; border-left: 3px solid #cbd5e1; border-radius: 0 6px 6px 0; font-size: 12px; line-height: 1.5; color: #334155; }
.reply-author { font-weight: 600; margin-right: 6px; color: #475569; }
.anno-resolution { margin-top: 6px; font-size: 12px; color: #166534; }
.anno-actions { margin-top: 8px; display: flex; justify-content: flex-end; }
@media (max-width: 1580px) {
  .layout { flex-direction: column; align-items: stretch; }
  .slides-pane { align-items: center; }
  .sidebar { width: 100%; flex: 0 0 auto; position: static; max-height: none; }
}
@media (max-width: 700px) {
  .topbar { padding: 10px 12px; gap: 8px; }
  .layout { padding: 14px 12px 50px; }
  .slide-head { flex-wrap: wrap; }
  .slide-notes { max-width: 100%; order: 3; flex-basis: 100%; }
}
`

/**
 * Build a standalone review.html. It loads embedded deck state; when served by
 * the review server it additionally reads/writes annotations through /api/*.
 *
 * @param {object} spec normalized deck spec
 * @param {{ annotations: object[] }} annotationsDoc
 * @param {{ assetBase?: string }} [options]
 */
export function generateReviewHtml(spec, annotationsDoc, { assetBase = "../", buildInfo = null, currentRevision = null, stale = false } = {}) {
  const data = { spec, annotations: annotationsDoc, assetBase, buildInfo: buildInfo ?? null, currentRevision: currentRevision ?? null, stale: stale === true }
  const title = `${spec?.meta?.title || "Untitled deck"} · PPT 批注评审`
  return `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="icon" href="data:,">
<title>${escapeHtml(title)}</title>
<style>${STYLES}</style>
</head>
<body>
<header class="topbar">
  <div class="brand">OpenCode PPT</div>
  <div class="titles">
    <h1 id="deck-title">${escapeHtml(spec?.meta?.title || "Untitled deck")}</h1>
    <div id="deck-stats" class="stats"></div>
  </div>
  <div class="spacer"></div>
  <span id="build-badge" class="build-badge ok"></span>
  <span id="status-pill" class="status-pill static">正在检测评审服务…</span>
  <button id="refresh-deck" class="btn" type="button">刷新</button>
  <button id="download-json" class="btn" type="button">下载批注 JSON</button>
</header>
<div id="sync-warning" class="sync-warning"></div>
<main class="layout">
  <div id="slides" class="slides-pane"></div>
  <aside class="sidebar">
    <div id="message" class="message"></div>
    <section class="panel">
      <h2>元素批注</h2>
      <div id="selection-info" class="selection-info"></div>
      <div id="selection-hint" class="hint">点击左侧幻灯片中的任意元素；图表里的柱子、数值、类别、饼图扇区/图例，以及表格单元格也可以单独点击选中。选中后填写修改说明即可加入批注队列。</div>
      <form id="annotation-form" class="annotation-form hidden" autocomplete="off">
        <div id="form-title" class="form-title"></div>
        <div class="field-row">
          <label>类型
            <select id="kind">
              <option value="change_request">修改请求</option>
              <option value="question">提问</option>
              <option value="note">备注</option>
            </select>
          </label>
          <label>作者
            <input id="author" type="text" value="dev">
          </label>
        </div>
        <div id="quick-tags" class="quick-tags"></div>
        <textarea id="instruction" rows="4" placeholder="希望怎么改？例如：数字改为 47%，标签改成「交付周期」"></textarea>
        <div class="form-actions">
          <span class="kbd-hint">Ctrl / ⌘ + Enter 提交</span>
          <button type="submit" class="btn btn-primary">添加批注</button>
        </div>
      </form>
    </section>
    <section class="panel">
      <div class="panel-head">
        <h2>批注列表 <span id="list-count" class="count"></span></h2>
        <div class="filter">
          <button type="button" class="filter-btn active" data-filter="open">未解决</button>
          <button type="button" class="filter-btn" data-filter="all">全部</button>
        </div>
      </div>
      <div id="annotation-list" class="annotation-list"></div>
    </section>
  </aside>
</main>
<script>window.__PPT_DECK_REVIEW__ = ${safeInlineJson(data)};</script>
<script>${REVIEW_CLIENT_SCRIPT}</script>
</body>
</html>
`
}
