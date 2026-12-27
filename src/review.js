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
  flex: 1 1 auto; min-width: 0; display: flex; flex-direction: column; align-items: center; gap: 26px;
  overflow-x: auto; padding-bottom: 10px;
}
.slide-block { width: 1120px; flex: 0 0 auto; }
.slide-head { display: flex; align-items: center; gap: 10px; margin-bottom: 6px; color: #475569; font-size: 13px; min-height: 20px; }
.slide-label { font-weight: 700; color: #1e293b; }
.slide-notes { color: #64748b; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 700px; }
.slide-head .link-btn { margin-left: auto; }
.slide-canvas {
  position: relative; width: 1120px; height: 630px; overflow: hidden;
  border-radius: 4px; background: #ffffff;
  box-shadow: 0 12px 32px rgba(15, 23, 42, 0.16), 0 0 0 1px rgba(15, 23, 42, 0.08);
}
.el {
  position: absolute; box-sizing: border-box; cursor: pointer; border-radius: 2px;
  transition: outline-color 0.08s ease;
}
.el-inner { width: 100%; height: 100%; overflow: hidden; box-sizing: border-box; }
.el:hover { outline: 2px solid rgba(37, 99, 235, 0.55); outline-offset: 1px; z-index: 4; }
.el.selected { outline: 3px solid #f97316; outline-offset: 1px; z-index: 6; }
.el:focus-visible { outline: 3px solid #2563eb; outline-offset: 1px; }
.el-text .el-inner { display: flex; flex-direction: column; overflow-wrap: anywhere; line-height: 1.25; }
.text-line { white-space: pre-wrap; }
.text-line.bullet { padding-left: 1em; text-indent: -1em; }
.preview-table { width: 100%; height: 100%; border-collapse: collapse; table-layout: fixed; }
.preview-table th, .preview-table td { border: 1px solid #cbd5e1; padding: 2px 6px; overflow: hidden; word-break: break-word; vertical-align: middle; }
.chart-bars { display: flex; align-items: flex-end; gap: 8px; width: 100%; height: 100%; padding: 8px 10px; }
.bar-col { flex: 1 1 0; min-width: 0; height: 100%; display: flex; flex-direction: column; justify-content: flex-end; align-items: center; gap: 2px; font-size: 11px; line-height: 1.1; }
.bar { flex: 0 0 auto; width: 70%; max-width: 46px; min-height: 3px; border-radius: 3px 3px 0 0; }
.bar-val { flex: 0 0 auto; }
.bar-cat { flex: 0 0 auto; max-width: 100%; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.chart-line { width: 100%; height: 100%; display: flex; flex-direction: column; padding: 6px 8px; }
.line-svg { flex: 1 1 auto; width: 100%; min-height: 0; }
.chart-labels { display: flex; justify-content: space-between; gap: 6px; font-size: 11px; color: #64748b; padding: 2px 2px 0; overflow: hidden; }
.chart-pie { width: 100%; height: 100%; display: flex; align-items: center; justify-content: center; padding: 8px; }
.pie { height: 86%; aspect-ratio: 1 / 1; border-radius: 50%; box-shadow: 0 2px 8px rgba(15, 23, 42, 0.18); }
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
  .slides-pane { align-items: flex-start; }
  .sidebar { width: 100%; flex: 0 0 auto; position: static; max-height: none; }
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
export function generateReviewHtml(spec, annotationsDoc, { assetBase = "../" } = {}) {
  const data = { spec, annotations: annotationsDoc, assetBase }
  const title = `${spec?.meta?.title || "Untitled deck"} · PPT 批注评审`
  return `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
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
  <span id="status-pill" class="status-pill static">正在检测评审服务…</span>
  <button id="refresh-deck" class="btn" type="button">刷新</button>
  <button id="download-json" class="btn" type="button">下载批注 JSON</button>
</header>
<main class="layout">
  <div id="slides" class="slides-pane"></div>
  <aside class="sidebar">
    <div id="message" class="message"></div>
    <section class="panel">
      <h2>元素批注</h2>
      <div id="selection-info" class="selection-info"></div>
      <div id="selection-hint" class="hint">点击左侧幻灯片中的任意元素，或点击幻灯片标题旁的「整页批注」。选中后填写修改说明即可加入批注队列。</div>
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
