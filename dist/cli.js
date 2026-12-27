// src/cli.js
import path5 from "node:path";

// src/constants.js
var SPEC_VERSION = 1;
var ANNOTATIONS_VERSION = 1;
var SLIDE_W = 13.333;
var SLIDE_H = 7.5;
var DEFAULT_DECK = "main";
var DECKS_DIR = "decks";
var OUT_DIR = "out";
var PPTX_FILE = "deck.pptx";
var REVIEW_FILE = "review.html";
var ID_RE = /^[A-Za-z0-9][A-Za-z0-9_.-]*$/;
var ROLE_RE = /^[A-Za-z][A-Za-z0-9_-]*$/;
var HEX_RE = /^[0-9A-Fa-f]{6}$/;
var ELEMENT_TYPES = ["text", "rect", "table", "chart", "image"];
var CHART_TYPES = ["bar", "line", "pie"];
var DEFAULT_THEME = Object.freeze({
  bg: "FFFFFF",
  fg: "0F172A",
  muted: "64748B",
  accent: "2563EB",
  accent2: "10B981",
  accent3: "F59E0B",
  card: "F1F5F9",
  border: "CBD5E1",
  font: "Microsoft YaHei"
});
var CHART_PALETTE_TOKENS = ["accent", "accent2", "accent3", "muted"];
var ANNOTATION_KINDS = ["change_request", "question", "note"];

// src/review-server.js
import http from "node:http";
import fs4 from "node:fs/promises";
import path4 from "node:path";

// src/errors.js
var DeckError = class extends Error {
  /**
   * @param {string} message
   * @param {{ code?: string, details?: unknown }} [options]
   */
  constructor(message, options = {}) {
    super(message);
    this.name = "DeckError";
    this.code = options.code ?? "DECK_ERROR";
    this.details = options.details;
  }
};
function isPlainObject(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}
function cloneJson(value) {
  return value === void 0 ? void 0 : JSON.parse(JSON.stringify(value));
}
function isFiniteNumber(value) {
  return typeof value === "number" && Number.isFinite(value);
}
function isReservedWindowsName(name) {
  if (typeof name !== "string") return false;
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i.test(name)) return true;
  return name.endsWith(".") || name.endsWith(" ");
}
function assertDeckName(name) {
  if (typeof name !== "string" || !/^[A-Za-z0-9][A-Za-z0-9_-]*$/.test(name)) {
    throw new DeckError(`Invalid deck name ${JSON.stringify(name)}: use letters, digits, "_" or "-" (no path separators)`, {
      code: "INVALID_DECK_NAME"
    });
  }
  if (isReservedWindowsName(name)) {
    throw new DeckError(`Invalid deck name ${JSON.stringify(name)}: this name is reserved on Windows; pick another deck name`, {
      code: "INVALID_DECK_NAME"
    });
  }
  return name;
}

// src/annotations.js
function findElementLocation(spec, elementId) {
  for (const slide of spec.slides) {
    const element = slide.elements.find((e) => e.id === elementId);
    if (element) return { slide, element };
  }
  return null;
}
function nextAnnotationId(annotations) {
  let max = 0;
  for (const annotation of annotations) {
    const match = typeof annotation?.id === "string" ? /^a-(\d+)$/.exec(annotation.id) : null;
    if (match) max = Math.max(max, Number(match[1]));
  }
  return `a-${String(max + 1).padStart(4, "0")}`;
}
function addAnnotation(doc, spec, input) {
  if (!isPlainObject(input)) throw new DeckError("annotation input must be an object", { code: "INVALID_ANNOTATION" });
  const instruction = typeof input.instruction === "string" ? input.instruction.trim() : "";
  if (!instruction) throw new DeckError("annotation instruction must be a non-empty string", { code: "INVALID_ANNOTATION" });
  const kind = input.kind ?? "change_request";
  if (!ANNOTATION_KINDS.includes(kind)) {
    throw new DeckError(`annotation kind must be one of ${ANNOTATION_KINDS.join(", ")}`, { code: "INVALID_ANNOTATION" });
  }
  const author = typeof input.author === "string" && input.author.trim() ? input.author.trim() : "model";
  const target = input.target ?? null;
  let slideId = input.slide ?? null;
  if (target !== null) {
    if (typeof target !== "string") throw new DeckError("annotation target must be an element id or null", { code: "INVALID_ANNOTATION" });
    const location = findElementLocation(spec, target);
    if (!location) throw new DeckError(`annotation target ${JSON.stringify(target)} was not found in the deck spec`, { code: "UNKNOWN_TARGET" });
    if (slideId !== null && slideId !== location.slide.id) {
      throw new DeckError(`slide ${JSON.stringify(slideId)} does not contain element ${JSON.stringify(target)} (it is in ${JSON.stringify(location.slide.id)})`, {
        code: "INVALID_ANNOTATION"
      });
    }
    slideId = location.slide.id;
  } else {
    if (!slideId) throw new DeckError("annotation needs a target element id, or a slide id for a slide-level note", { code: "INVALID_ANNOTATION" });
    if (!spec.slides.some((s) => s.id === slideId)) throw new DeckError(`annotation slide ${JSON.stringify(slideId)} was not found`, { code: "UNKNOWN_TARGET" });
  }
  const next = { version: doc.version ?? ANNOTATIONS_VERSION, annotations: cloneJson(doc.annotations ?? []) };
  const annotation = {
    id: nextAnnotationId(next.annotations),
    slide: slideId,
    target,
    kind,
    author,
    instruction,
    status: "open",
    createdAt: (/* @__PURE__ */ new Date()).toISOString(),
    replies: []
  };
  next.annotations.push(annotation);
  return { doc: next, annotation };
}
function findAnnotation(doc, id) {
  if (typeof id !== "string" || !id) throw new DeckError("annotation id is required", { code: "INVALID_ANNOTATION" });
  const index = (doc.annotations ?? []).findIndex((a) => a?.id === id);
  if (index < 0) throw new DeckError(`annotation ${JSON.stringify(id)} not found`, { code: "UNKNOWN_ANNOTATION" });
  return index;
}
function replyToAnnotation(doc, { id, text, author = "model" } = {}) {
  const index = findAnnotation(doc, id);
  const reply = typeof text === "string" ? text.trim() : "";
  if (!reply) throw new DeckError("reply text must be a non-empty string", { code: "INVALID_ANNOTATION" });
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) };
  const annotation = next.annotations[index];
  annotation.replies = Array.isArray(annotation.replies) ? annotation.replies : [];
  annotation.replies.push({ author: typeof author === "string" && author.trim() ? author.trim() : "model", text: reply, at: (/* @__PURE__ */ new Date()).toISOString() });
  return { doc: next, annotation };
}
function resolveAnnotation(doc, { id, resolution } = {}) {
  const index = findAnnotation(doc, id);
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) };
  const annotation = next.annotations[index];
  annotation.status = "resolved";
  annotation.resolvedAt = (/* @__PURE__ */ new Date()).toISOString();
  if (typeof resolution === "string" && resolution.trim()) annotation.resolution = resolution.trim();
  else if (!annotation.resolution) annotation.resolution = "resolved";
  return { doc: next, annotation };
}
function deleteAnnotation(doc, { id } = {}) {
  const index = findAnnotation(doc, id);
  const next = { ...cloneJson(doc), annotations: cloneJson(doc.annotations) };
  const [removed] = next.annotations.splice(index, 1);
  return { doc: next, annotation: removed };
}

// src/review-client.js
var REVIEW_CLIENT_SCRIPT = String.raw`
(function () {
  "use strict";
  var SLIDE_W = 13.333, SLIDE_H = 7.5, PX_PER_IN = 84, PT_TO_PX = PX_PER_IN / 72;
  var KIND_LABELS = { change_request: "修改请求", question: "提问", note: "备注" };
  var data = window.__PPT_DECK_REVIEW__ || { spec: { slides: [], theme: {} }, annotations: { annotations: [] }, assetBase: "../" };
  var state = {
    spec: data.spec,
    annotations: (data.annotations && data.annotations.annotations) || [],
    assetBase: data.assetBase || "../",
    served: false,
    selected: null,
    selectedSlide: null,
    filter: "open",
    nodes: {},
    localSeq: 0
  };

  function $(sel) { return document.querySelector(sel); }
  function el(tag, cls, text) {
    var node = document.createElement(tag);
    if (cls) node.className = cls;
    if (text !== undefined && text !== null) node.textContent = String(text);
    return node;
  }
  function showMessage(text, isError) {
    var box = $("#message");
    if (!box) return;
    box.textContent = text || "";
    box.className = "message" + (text ? " show" : "") + (isError ? " error" : "");
  }
  function resolveColor(value, theme) {
    if (typeof value !== "string" || !value) return "#000000";
    if (/^[0-9A-Fa-f]{6}$/.test(value)) return "#" + value;
    var token = theme[value];
    if (typeof token === "string" && /^[0-9A-Fa-f]{6}$/.test(token)) return "#" + token;
    return "#000000";
  }
  function slideById(id) {
    for (var i = 0; i < state.spec.slides.length; i++) if (state.spec.slides[i].id === id) return state.spec.slides[i];
    return null;
  }
  function locateElement(id) {
    for (var i = 0; i < state.spec.slides.length; i++) {
      var slide = state.spec.slides[i];
      for (var j = 0; j < slide.elements.length; j++) {
        if (slide.elements[j].id === id) return { slide: slide, element: slide.elements[j] };
      }
    }
    return null;
  }
  function openCounts() {
    var counts = {};
    state.annotations.forEach(function (a) {
      if (a && a.target && (a.status || "open") === "open") counts[a.target] = (counts[a.target] || 0) + 1;
    });
    return counts;
  }
  function assetUrl(element) {
    if (element.data) return element.data;
    if (!element.path) return "";
    return state.assetBase + element.path.split("/").map(encodeURIComponent).join("/");
  }

  function applyBox(node, element) {
    node.style.left = (element.x / SLIDE_W * 100) + "%";
    node.style.top = (element.y / SLIDE_H * 100) + "%";
    node.style.width = (element.w / SLIDE_W * 100) + "%";
    node.style.height = (element.h / SLIDE_H * 100) + "%";
  }

  function renderText(node, element, theme) {
    node.style.color = resolveColor(element.color || "fg", theme);
    node.style.fontSize = ((element.fontSize || 16) * PT_TO_PX).toFixed(1) + "px";
    node.style.fontWeight = element.bold ? "700" : "400";
    node.style.fontStyle = element.italic ? "italic" : "normal";
    node.style.textDecoration = element.underline ? "underline" : "none";
    node.style.fontFamily = '"' + (element.fontFace || theme.font || "Microsoft YaHei") + '", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif';
    node.style.textAlign = element.align || "left";
    node.style.justifyContent = element.valign === "middle" ? "center" : element.valign === "bottom" ? "flex-end" : "flex-start";
    node.style.padding = ((element.margin === undefined ? 0.04 : element.margin) * PX_PER_IN) + "px";
    var lines = Array.isArray(element.text) ? element.text : [element.text];
    lines.forEach(function (line) {
      var row = el("div", "text-line");
      if (element.bullet) {
        row.className += " bullet";
        row.textContent = "• " + line;
      } else {
        row.textContent = line;
      }
      node.appendChild(row);
    });
  }

  function renderTable(node, element, theme) {
    var table = el("table", "preview-table");
    var headerFill = resolveColor(element.headerFill || "accent", theme);
    var headerColor = resolveColor(element.headerColor || "bg", theme);
    var bodyFill = resolveColor(element.fill || "card", theme);
    var bodyColor = resolveColor(element.color || "fg", theme);
    var border = resolveColor(theme.border || "muted", theme);
    table.style.fontSize = ((element.fontSize || 12) * PT_TO_PX).toFixed(1) + "px";
    table.style.borderColor = border;
    var cols = element.rows[0] ? element.rows[0].length : 1;
    var colgroup = document.createElement("colgroup");
    for (var c = 0; c < cols; c++) {
      var col = document.createElement("col");
      if (Array.isArray(element.colW) && element.colW[c]) col.style.width = (element.colW[c] / element.w * 100) + "%";
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);
    element.rows.forEach(function (row, ri) {
      var tr = document.createElement("tr");
      row.forEach(function (cell) {
        var td = el(ri === 0 ? "th" : "td", "", cell);
        td.style.borderColor = border;
        if (ri === 0) {
          td.style.background = headerFill;
          td.style.color = headerColor;
          td.style.fontWeight = "700";
          td.style.textAlign = "center";
        } else {
          td.style.background = bodyFill;
          td.style.color = bodyColor;
        }
        tr.appendChild(td);
      });
      table.appendChild(tr);
    });
    node.appendChild(table);
  }

  function renderChart(node, element, theme) {
    var paletteKeys = element.chartColors || ["accent", "accent2", "accent3", "muted"];
    var palette = paletteKeys.map(function (key) { return resolveColor(key, theme); });
    var values = element.values || [];
    var labels = (element.labels || []).map(String);
    var textColor = resolveColor("fg", theme);
    var mutedColor = resolveColor("muted", theme);

    if (element.chartType === "pie") {
      var wrap = el("div", "chart-pie");
      var total = values.reduce(function (a, b) { return a + b; }, 0) || 1;
      var acc = 0;
      var stops = values.map(function (v, i) {
        var start = acc / total * 100;
        acc += v;
        var end = acc / total * 100;
        return palette[i % palette.length] + " " + start.toFixed(2) + "% " + end.toFixed(2) + "%";
      });
      var pie = el("div", "pie");
      pie.style.background = "conic-gradient(" + stops.join(", ") + ")";
      wrap.appendChild(pie);
      node.appendChild(wrap);
      return;
    }

    if (element.chartType === "line") {
      var lineWrap = el("div", "chart-line");
      var svgNS = "http://www.w3.org/2000/svg";
      var svg = document.createElementNS(svgNS, "svg");
      svg.setAttribute("viewBox", "0 0 100 60");
      svg.setAttribute("preserveAspectRatio", "none");
      svg.classList.add("line-svg");
      var max = Math.max.apply(null, values.concat([1]));
      var min = Math.min.apply(null, values.concat([0]));
      var span = (max - min) || 1;
      var pts = values.map(function (v, i) {
        var x = values.length <= 1 ? 50 : (i / (values.length - 1)) * 100;
        var y = 55 - ((v - min) / span) * 45;
        return x.toFixed(2) + "," + y.toFixed(2);
      }).join(" ");
      var poly = document.createElementNS(svgNS, "polyline");
      poly.setAttribute("points", pts);
      poly.setAttribute("fill", "none");
      poly.setAttribute("stroke", palette[0]);
      poly.setAttribute("stroke-width", "2");
      poly.setAttribute("vector-effect", "non-scaling-stroke");
      svg.appendChild(poly);
      var area = document.createElementNS(svgNS, "polygon");
      area.setAttribute("points", "0,60 " + pts + " 100,60");
      area.setAttribute("fill", palette[0]);
      area.setAttribute("fill-opacity", "0.12");
      svg.insertBefore(area, poly);
      lineWrap.appendChild(svg);
      var lineLabels = el("div", "chart-labels");
      labels.forEach(function (label) { lineLabels.appendChild(el("span", "", label)); });
      lineWrap.appendChild(lineLabels);
      node.appendChild(lineWrap);
      return;
    }

    var bars = el("div", "chart-bars");
    var maxV = Math.max.apply(null, values.concat([0.0001]));
    values.forEach(function (value, i) {
      var col = el("div", "bar-col");
      var val = el("div", "bar-val", value);
      val.style.color = mutedColor;
      var bar = el("div", "bar");
      var h = Math.max(4, (value / maxV) * 100);
      bar.style.height = "calc(" + h.toFixed(1) + "% - 30px)";
      bar.style.background = palette[0];
      var cat = el("div", "bar-cat", labels[i] === undefined ? "" : labels[i]);
      cat.style.color = textColor;
      cat.style.opacity = "0.75";
      col.appendChild(val);
      col.appendChild(bar);
      col.appendChild(cat);
      bars.appendChild(col);
    });
    node.appendChild(bars);
  }

  function renderElement(element, theme) {
    var node = el("div", "el el-" + element.type);
    node.setAttribute("data-id", element.id);
    node.setAttribute("data-type", element.type);
    node.tabIndex = 0;
    applyBox(node, element);
    var inner = el("div", "el-inner");
    node.appendChild(inner);

    if (element.type === "rect") {
      node.style.background = resolveColor(element.fill || "card", theme);
      if (element.transparency !== undefined) node.style.opacity = String(1 - element.transparency / 100);
      if (element.line) node.style.border = ((element.lineWidth === undefined ? 1 : element.lineWidth) * 1.34).toFixed(1) + "px solid " + resolveColor(element.line, theme);
    } else if (element.type === "text") {
      renderText(inner, element, theme);
    } else if (element.type === "table") {
      renderTable(inner, element, theme);
    } else if (element.type === "chart") {
      renderChart(inner, element, theme);
    } else if (element.type === "image") {
      var img = document.createElement("img");
      img.src = assetUrl(element);
      img.alt = element.alt || element.id;
      img.draggable = false;
      inner.appendChild(img);
    }

    node.addEventListener("click", function (event) {
      event.stopPropagation();
      selectElement(element.id);
    });
    node.addEventListener("keydown", function (event) {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        selectElement(element.id);
      }
    });
    return node;
  }

  function renderSlides() {
    var host = $("#slides");
    host.textContent = "";
    state.nodes = {};
    var theme = state.spec.theme || {};
    (state.spec.slides || []).forEach(function (slide, index) {
      var block = el("section", "slide-block");
      block.setAttribute("data-slide", slide.id);

      var head = el("div", "slide-head");
      var no = String(index + 1).padStart(2, "0");
      head.appendChild(el("span", "slide-label", no + " · " + slide.id));
      if (slide.notes) head.appendChild(el("span", "slide-notes", "备注：" + slide.notes));
      var noteBtn = el("button", "link-btn", "＋ 整页批注");
      noteBtn.type = "button";
      noteBtn.addEventListener("click", function (event) {
        event.stopPropagation();
        selectSlideNote(slide.id);
      });
      head.appendChild(noteBtn);
      block.appendChild(head);

      var canvas = el("div", "slide-canvas");
      canvas.style.background = resolveColor(slide.background || "bg", theme);
      canvas.addEventListener("click", function () { clearSelection(); });
      slide.elements.forEach(function (element) {
        var node = renderElement(element, theme);
        state.nodes[element.id] = node;
        canvas.appendChild(node);
      });
      block.appendChild(canvas);
      host.appendChild(block);
    });
    applySelectionClasses();
    updateBadges();
  }

  function applySelectionClasses() {
    Object.keys(state.nodes).forEach(function (id) {
      if (state.selected === id) state.nodes[id].classList.add("selected");
      else state.nodes[id].classList.remove("selected");
    });
  }

  function updateBadges() {
    var counts = openCounts();
    Object.keys(state.nodes).forEach(function (id) {
      var node = state.nodes[id];
      var old = node.querySelector(".el-badge");
      if (old) old.remove();
      if (counts[id]) node.appendChild(el("span", "el-badge", counts[id]));
    });
  }

  function selectedElement() {
    return state.selected ? locateElement(state.selected) : null;
  }

  function selectElement(id) {
    var loc = locateElement(id);
    if (!loc) return;
    state.selected = id;
    state.selectedSlide = loc.slide.id;
    applySelectionClasses();
    renderSidebar();
  }

  function selectSlideNote(slideId) {
    if (!slideById(slideId)) return;
    state.selected = null;
    state.selectedSlide = slideId;
    applySelectionClasses();
    renderSidebar();
  }

  function clearSelection() {
    state.selected = null;
    state.selectedSlide = null;
    applySelectionClasses();
    renderSidebar();
  }

  function kindLabel(kind) {
    return KIND_LABELS[kind] || kind || "批注";
  }

  function setAnnotationFilter(filter) {
    state.filter = filter;
    document.querySelectorAll("[data-filter]").forEach(function (btn) {
      btn.classList.toggle("active", btn.getAttribute("data-filter") === filter);
    });
    renderAnnotationList();
  }

  function renderSidebar() {
    var loc = selectedElement();
    var info = $("#selection-info");
    var form = $("#annotation-form");
    var hint = $("#selection-hint");

    info.textContent = "";
    if (loc) {
      var element = loc.element;
      info.appendChild(el("div", "sel-id", element.id));
      var meta = [loc.slide.id, element.type, element.role ? "role=" + element.role : null].filter(Boolean).join(" · ");
      info.appendChild(el("div", "sel-meta", meta));
      var textPreview = "";
      if (element.type === "text") textPreview = Array.isArray(element.text) ? element.text.join(" / ") : element.text;
      else if (element.type === "table") textPreview = element.rows.map(function (r) { return r.join(" | "); }).join(" / ");
      else if (element.type === "chart") textPreview = element.chartType + ": " + element.values.join(", ");
      else if (element.type === "image") textPreview = element.path || "embedded image";
      if (textPreview) info.appendChild(el("div", "sel-text", String(textPreview).slice(0, 240)));
      info.appendChild(el("div", "sel-box", "x=" + element.x + " y=" + element.y + " w=" + element.w + " h=" + element.h));
      form.classList.remove("hidden");
      hint.classList.add("hidden");
      $("#form-title").textContent = "给这个元素添加批注";
    } else if (state.selectedSlide) {
      info.appendChild(el("div", "sel-id", "整页 · " + state.selectedSlide));
      info.appendChild(el("div", "sel-meta", "slide-level annotation"));
      form.classList.remove("hidden");
      hint.classList.add("hidden");
      $("#form-title").textContent = "给整页添加批注";
    } else {
      form.classList.add("hidden");
      hint.classList.remove("hidden");
    }
    renderAnnotationList();
    updateStats();
  }

  function renderAnnotationList() {
    var host = $("#annotation-list");
    if (!host) return;
    host.textContent = "";
    var items = state.annotations.filter(function (a) {
      return state.filter === "all" ? true : (a.status || "open") === "open";
    });
    items.sort(function (a, b) { return String(a.id).localeCompare(String(b.id)); });
    $("#list-count").textContent = items.length + " 条";
    if (items.length === 0) {
      host.appendChild(el("div", "empty", state.filter === "open" ? "没有未解决的批注。" : "还没有任何批注。"));
      return;
    }
    items.forEach(function (a) {
      var card = el("article", "anno-card" + ((a.status || "open") === "resolved" ? " resolved" : ""));
      var top = el("div", "anno-top");
      top.appendChild(el("span", "anno-id", a.id));
      var kindCls = "kind-" + (a.kind || "note");
      top.appendChild(el("span", "anno-kind " + kindCls, kindLabel(a.kind)));
      top.appendChild(el("span", "anno-author", a.author || "unknown"));
      card.appendChild(top);

      var targetBtn = el("button", "anno-target", a.target ? "元素 " + a.target : "整页 " + (a.slide || "?"));
      targetBtn.type = "button";
      targetBtn.addEventListener("click", function () {
        if (a.target) selectElement(a.target);
        else if (a.slide) selectSlideNote(a.slide);
      });
      card.appendChild(targetBtn);
      card.appendChild(el("div", "anno-instruction", a.instruction));
      (a.replies || []).forEach(function (reply) {
        var r = el("div", "anno-reply");
        r.appendChild(el("span", "reply-author", reply.author || "reply"));
        r.appendChild(el("span", "", reply.text));
        card.appendChild(r);
      });
      if ((a.status || "open") === "resolved") {
        card.appendChild(el("div", "anno-resolution", "已解决：" + (a.resolution || "resolved")));
      } else {
        var actions = el("div", "anno-actions");
        var resolveBtn = el("button", "btn btn-small", "标为已解决");
        resolveBtn.type = "button";
        resolveBtn.addEventListener("click", function () { resolveAnnotation(a.id); });
        actions.appendChild(resolveBtn);
        card.appendChild(actions);
      }
      host.appendChild(card);
    });
  }

  function updateStats() {
    var slides = (state.spec.slides || []).length;
    var elements = 0;
    (state.spec.slides || []).forEach(function (s) { elements += s.elements.length; });
    var open = state.annotations.filter(function (a) { return (a.status || "open") === "open"; }).length;
    $("#deck-title").textContent = (state.spec.meta && state.spec.meta.title) || "Untitled deck";
    $("#deck-stats").textContent = slides + " 页 · " + elements + " 个元素 · " + open + " 条未解决";
  }

  async function api(path, body) {
    var res = await fetch(path, {
      method: body ? "POST" : "GET",
      headers: body ? { "Content-Type": "application/json" } : undefined,
      body: body ? JSON.stringify(body) : undefined,
      cache: "no-store"
    });
    var json = null;
    try { json = await res.json(); } catch (e) { json = null; }
    if (!res.ok) throw new Error((json && json.error) || ("HTTP " + res.status));
    return json;
  }

  async function addAnnotationFromForm(event) {
    if (event) event.preventDefault();
    var instruction = $("#instruction").value.trim();
    if (!instruction) { showMessage("请填写修改说明。", true); return; }
    if (!state.selected && !state.selectedSlide) { showMessage("请先点击一个元素，或点击「整页批注」。", true); return; }
    var kind = $("#kind").value;
    var author = $("#author").value.trim() || "dev";
    try { localStorage.setItem("ppt-review-author", author); } catch (e) {}
    var payload = { target: state.selected || null, slide: state.selectedSlide || null, kind: kind, author: author, instruction: instruction };
    try {
      if (state.served) {
        var resp = await api("/api/annotations/add", payload);
        state.annotations = resp.annotations || [];
      } else {
        state.localSeq += 1;
        state.annotations.push({
          id: "a-local-" + state.localSeq,
          slide: payload.slide,
          target: payload.target,
          kind: kind,
          author: author,
          instruction: instruction,
          status: "open",
          createdAt: new Date().toISOString(),
          replies: []
        });
      }
      $("#instruction").value = "";
      renderAnnotationList();
      updateBadges();
      updateStats();
      showMessage(state.served ? "批注已写入 annotations.json" : "已加入本地批注列表；请点击「下载批注 JSON」覆盖 annotations.json", false);
    } catch (error) {
      showMessage("保存失败：" + error.message, true);
    }
  }

  async function resolveAnnotation(id) {
    try {
      if (state.served) {
        var resp = await api("/api/annotations/resolve", { id: id });
        state.annotations = resp.annotations || [];
      } else {
        state.annotations.forEach(function (a) {
          if (a.id === id) {
            a.status = "resolved";
            a.resolvedAt = new Date().toISOString();
            a.resolution = a.resolution || "resolved (static)";
          }
        });
      }
      renderSidebar();
      updateBadges();
      showMessage("已标记为已解决。", false);
    } catch (error) {
      showMessage("操作失败：" + error.message, true);
    }
  }

  function downloadAnnotations() {
    var blob = new Blob([JSON.stringify({ version: 1, annotations: state.annotations }, null, 2) + "\n"], { type: "application/json" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = "annotations.json";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
  }

  async function refreshFromServer() {
    if (!state.served) { window.location.reload(); return; }
    try {
      var resp = await api("/api/state");
      state.spec = resp.spec;
      state.annotations = (resp.annotations && resp.annotations.annotations) || [];
      if (!state.selected || !locateElement(state.selected)) { state.selected = null; }
      renderSlides();
      renderSidebar();
      showMessage("已刷新。", false);
    } catch (error) {
      showMessage("刷新失败：" + error.message, true);
    }
  }

  function setupLibrary() {
    var tags = $("#quick-tags");
    [
      ["改文案", "把文案改为："],
      ["改样式", "样式调整为："],
      ["调位置", "位置/尺寸调整为："],
      ["改数据", "数据改为："],
      ["删除", "删除这个元素"],
      ["放大", "放大这个元素"]
    ].forEach(function (pair) {
      var btn = el("button", "tag-btn", pair[0]);
      btn.type = "button";
      btn.addEventListener("click", function () {
        var area = $("#instruction");
        area.value = pair[1];
        area.focus();
        area.setSelectionRange(area.value.length, area.value.length);
      });
      tags.appendChild(btn);
    });
    document.querySelectorAll("[data-filter]").forEach(function (btn) {
      btn.addEventListener("click", function () { setAnnotationFilter(btn.getAttribute("data-filter")); });
    });
    $("#annotation-form").addEventListener("submit", addAnnotationFromForm);
    $("#instruction").addEventListener("keydown", function (event) {
      if ((event.ctrlKey || event.metaKey) && event.key === "Enter") addAnnotationFromForm(event);
    });
    $("#download-json").addEventListener("click", downloadAnnotations);
    $("#refresh-deck").addEventListener("click", refreshFromServer);
    document.addEventListener("keydown", function (event) {
      if (event.key === "Escape") clearSelection();
    });
  }

  async function init() {
    $("#author").value = state.author || (function () { try { return localStorage.getItem("ppt-review-author") || "dev"; } catch (e) { return "dev"; } })();
    setupLibrary();
    if (window.location.protocol !== "file:") {
      try {
        var resp = await api("/api/state");
        if (resp && resp.spec) {
          state.served = true;
          state.spec = resp.spec;
          state.annotations = (resp.annotations && resp.annotations.annotations) || [];
          state.assetBase = "/assets/";
        }
      } catch (e) {
        state.served = false;
      }
    }
    var pill = $("#status-pill");
    if (state.served) {
      pill.textContent = "已连接本地服务 · 批注自动写回 annotations.json";
      pill.className = "status-pill served";
    } else {
      pill.textContent = "静态预览 · 修改后需下载批注 JSON 覆盖 annotations.json";
      pill.className = "status-pill static";
    }
    renderSlides();
    renderSidebar();
    setAnnotationFilter("open");
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
`;

// src/review.js
function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]);
}
function safeInlineJson(value) {
  return JSON.stringify(value).replace(/</g, "\\u003c").replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029");
}
var STYLES = `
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
`;
function generateReviewHtml(spec, annotationsDoc, { assetBase = "../" } = {}) {
  const data = { spec, annotations: annotationsDoc, assetBase };
  const title = `${spec?.meta?.title || "Untitled deck"} \xB7 PPT \u6279\u6CE8\u8BC4\u5BA1`;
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
  <span id="status-pill" class="status-pill static">\u6B63\u5728\u68C0\u6D4B\u8BC4\u5BA1\u670D\u52A1\u2026</span>
  <button id="refresh-deck" class="btn" type="button">\u5237\u65B0</button>
  <button id="download-json" class="btn" type="button">\u4E0B\u8F7D\u6279\u6CE8 JSON</button>
</header>
<main class="layout">
  <div id="slides" class="slides-pane"></div>
  <aside class="sidebar">
    <div id="message" class="message"></div>
    <section class="panel">
      <h2>\u5143\u7D20\u6279\u6CE8</h2>
      <div id="selection-info" class="selection-info"></div>
      <div id="selection-hint" class="hint">\u70B9\u51FB\u5DE6\u4FA7\u5E7B\u706F\u7247\u4E2D\u7684\u4EFB\u610F\u5143\u7D20\uFF0C\u6216\u70B9\u51FB\u5E7B\u706F\u7247\u6807\u9898\u65C1\u7684\u300C\u6574\u9875\u6279\u6CE8\u300D\u3002\u9009\u4E2D\u540E\u586B\u5199\u4FEE\u6539\u8BF4\u660E\u5373\u53EF\u52A0\u5165\u6279\u6CE8\u961F\u5217\u3002</div>
      <form id="annotation-form" class="annotation-form hidden" autocomplete="off">
        <div id="form-title" class="form-title"></div>
        <div class="field-row">
          <label>\u7C7B\u578B
            <select id="kind">
              <option value="change_request">\u4FEE\u6539\u8BF7\u6C42</option>
              <option value="question">\u63D0\u95EE</option>
              <option value="note">\u5907\u6CE8</option>
            </select>
          </label>
          <label>\u4F5C\u8005
            <input id="author" type="text" value="dev">
          </label>
        </div>
        <div id="quick-tags" class="quick-tags"></div>
        <textarea id="instruction" rows="4" placeholder="\u5E0C\u671B\u600E\u4E48\u6539\uFF1F\u4F8B\u5982\uFF1A\u6570\u5B57\u6539\u4E3A 47%\uFF0C\u6807\u7B7E\u6539\u6210\u300C\u4EA4\u4ED8\u5468\u671F\u300D"></textarea>
        <div class="form-actions">
          <span class="kbd-hint">Ctrl / \u2318 + Enter \u63D0\u4EA4</span>
          <button type="submit" class="btn btn-primary">\u6DFB\u52A0\u6279\u6CE8</button>
        </div>
      </form>
    </section>
    <section class="panel">
      <div class="panel-head">
        <h2>\u6279\u6CE8\u5217\u8868 <span id="list-count" class="count"></span></h2>
        <div class="filter">
          <button type="button" class="filter-btn active" data-filter="open">\u672A\u89E3\u51B3</button>
          <button type="button" class="filter-btn" data-filter="all">\u5168\u90E8</button>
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
`;
}

// src/render.js
import { execFile, spawnSync } from "node:child_process";
import fs3 from "node:fs/promises";
import os from "node:os";
import path3 from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

// src/compiler.js
import fs from "node:fs/promises";
import path from "node:path";
import PptxGenJS from "pptxgenjs";

// src/color.js
function isColorValue(value, theme) {
  if (typeof value !== "string") return false;
  if (HEX_RE.test(value)) return true;
  return Object.prototype.hasOwnProperty.call(theme, value) && value !== "font" && typeof theme[value] === "string" && HEX_RE.test(theme[value]);
}
function resolveColor(value, theme) {
  if (typeof value !== "string") throw new Error(`color value must be a string, got ${typeof value}`);
  if (HEX_RE.test(value)) return value.toUpperCase();
  const resolved = theme[value];
  if (typeof resolved === "string" && HEX_RE.test(resolved)) return resolved.toUpperCase();
  throw new Error(`unknown color ${JSON.stringify(value)}: expected 6-digit hex or a theme color token`);
}

// src/spec.js
var ELEMENT_TYPE_SET = new Set(ELEMENT_TYPES);
var CHART_TYPE_SET = new Set(CHART_TYPES);
var ALIGN_SET = /* @__PURE__ */ new Set(["left", "center", "right"]);
var VALIGN_SET = /* @__PURE__ */ new Set(["top", "middle", "bottom"]);
var STYLE_KEYS = Object.freeze({
  text: ["fontSize", "bold", "italic", "underline", "color", "align", "valign", "bullet", "margin", "fontFace"],
  rect: ["fill", "line", "lineWidth", "transparency"],
  table: ["fontSize", "color", "fill", "headerFill", "headerColor"],
  chart: ["chartType", "seriesName", "showLegend", "showValue", "chartColors"],
  image: ["alt"]
});
var COMMON_ELEMENT_KEYS = ["id", "type", "role", "x", "y", "w", "h"];
var TYPE_KEYS = {
  text: ["text", "fontSize", "bold", "italic", "underline", "color", "align", "valign", "bullet", "margin", "fontFace"],
  rect: ["fill", "line", "lineWidth", "transparency"],
  table: ["rows", "colW", "rowH", "fontSize", "color", "fill", "headerFill", "headerColor"],
  chart: ["chartType", "labels", "values", "seriesName", "showLegend", "showValue", "chartColors"],
  image: ["path", "data", "alt"]
};
var ALLOWED_ELEMENT_KEYS = Object.fromEntries(
  ELEMENT_TYPES.map((type) => [type, /* @__PURE__ */ new Set([...COMMON_ELEMENT_KEYS, ...TYPE_KEYS[type]])])
);
var SLIDE_KEYS = /* @__PURE__ */ new Set(["id", "notes", "background", "elements"]);
var META_KEYS = /* @__PURE__ */ new Set(["title", "author"]);
var SPEC_KEYS = /* @__PURE__ */ new Set(["version", "meta", "theme", "slides"]);
function createDeckSpec({ title = "Untitled deck", author = "" } = {}) {
  const spec = {
    version: SPEC_VERSION,
    meta: { title, author },
    theme: { ...DEFAULT_THEME },
    slides: []
  };
  assertValidSpec(spec);
  return spec;
}
function normalizeSpec(input) {
  if (!isPlainObject(input)) return input;
  const spec = cloneJson(input);
  if (spec.version === void 0) spec.version = SPEC_VERSION;
  if (spec.meta === void 0) spec.meta = { title: "Untitled deck", author: "" };
  else if (isPlainObject(spec.meta)) spec.meta = { title: "Untitled deck", author: "", ...spec.meta };
  if (isPlainObject(spec.theme)) spec.theme = { ...DEFAULT_THEME, ...spec.theme };
  return spec;
}
function isSafeRelativePath(value) {
  if (typeof value !== "string" || value.length === 0) return false;
  if (value.includes("\\") || value.startsWith("/") || /^[A-Za-z]:/.test(value)) return false;
  return value.split("/").every((segment) => segment !== "" && segment !== "." && segment !== "..");
}
function validateSpec(spec) {
  const errors = [];
  if (!isPlainObject(spec)) return ["spec must be an object"];
  for (const key of Object.keys(spec)) {
    if (!SPEC_KEYS.has(key)) errors.push(`spec: unknown property "${key}"`);
  }
  if (spec.version !== SPEC_VERSION) errors.push(`spec.version: must be ${SPEC_VERSION}`);
  if (!isPlainObject(spec.meta)) {
    errors.push("spec.meta: must be an object");
  } else {
    for (const key of Object.keys(spec.meta)) {
      if (!META_KEYS.has(key)) errors.push(`spec.meta: unknown property "${key}"`);
    }
    if (typeof spec.meta.title !== "string" || spec.meta.title.length === 0) errors.push("spec.meta.title: must be a non-empty string");
    if (typeof spec.meta.author !== "string") errors.push("spec.meta.author: must be a string");
  }
  const theme = {};
  if (!isPlainObject(spec.theme)) {
    errors.push("spec.theme: must be an object");
  } else {
    for (const [key, value] of Object.entries(spec.theme)) {
      if (!/^[A-Za-z][A-Za-z0-9_-]*$/.test(key)) {
        errors.push(`spec.theme.${key}: invalid token name`);
        continue;
      }
      if (key === "font") {
        if (typeof value !== "string" || value.length === 0) errors.push("spec.theme.font: must be a non-empty font name");
        else theme.font = value;
      } else if (typeof value !== "string" || !HEX_RE.test(value)) {
        errors.push(`spec.theme.${key}: must be a 6-digit hex color like "1E293B"`);
      } else {
        theme[key] = value;
      }
    }
    for (const required of ["bg", "fg"]) {
      if (!(required in (spec.theme ?? {}))) errors.push(`spec.theme.${required}: required color token is missing`);
    }
  }
  if (!Array.isArray(spec.slides)) {
    errors.push("spec.slides: must be an array");
    return errors;
  }
  const slideIds = /* @__PURE__ */ new Map();
  const elementIds = /* @__PURE__ */ new Map();
  spec.slides.forEach((slide, slideIndex) => {
    const slidePath = `slides[${slideIndex}]`;
    if (!isPlainObject(slide)) {
      errors.push(`${slidePath}: must be an object`);
      return;
    }
    for (const key of Object.keys(slide)) {
      if (!SLIDE_KEYS.has(key)) errors.push(`${slidePath}: unknown property "${key}"`);
    }
    if (typeof slide.id !== "string" || !ID_RE.test(slide.id)) errors.push(`${slidePath}.id: must match ${ID_RE}`);
    else if (isReservedWindowsName(slide.id)) {
      errors.push(`${slidePath}.id: "${slide.id}" is a reserved or trailing-dot file name on Windows; use another slide id (it is also used for snapshot file names)`);
    } else if (slideIds.has(slide.id)) errors.push(`${slidePath}.id: duplicate slide id "${slide.id}" (also at ${slideIds.get(slide.id)})`);
    else slideIds.set(slide.id, slidePath);
    if (slide.notes !== void 0 && typeof slide.notes !== "string") errors.push(`${slidePath}.notes: must be a string`);
    if (slide.background !== void 0 && !isColorValue(slide.background, theme)) {
      errors.push(`${slidePath}.background: must be 6-digit hex or a theme color token`);
    }
    if (!Array.isArray(slide.elements)) {
      errors.push(`${slidePath}.elements: must be an array`);
      return;
    }
    slide.elements.forEach((element, elementIndex) => {
      validateElement(element, `${slidePath}.elements[${elementIndex}]`, errors, theme, elementIds);
    });
  });
  return errors;
}
function validateElement(el, path6, errors, theme, elementIds) {
  if (!isPlainObject(el)) {
    errors.push(`${path6}: must be an object`);
    return;
  }
  const allowed = ALLOWED_ELEMENT_KEYS[el.type];
  if (!ELEMENT_TYPE_SET.has(el.type)) {
    errors.push(`${path6}.type: must be one of ${ELEMENT_TYPES.join(", ")}`);
    return;
  }
  for (const key of Object.keys(el)) {
    if (!allowed.has(key)) errors.push(`${path6}: unknown property "${key}" for type "${el.type}"`);
  }
  if (typeof el.id !== "string" || !ID_RE.test(el.id)) {
    errors.push(`${path6}.id: must match ${ID_RE}`);
  } else if (elementIds.has(el.id)) {
    errors.push(`${path6}.id: duplicate element id "${el.id}" (also at ${elementIds.get(el.id)})`);
  } else {
    elementIds.set(el.id, path6);
  }
  if (el.role !== void 0 && (typeof el.role !== "string" || !ROLE_RE.test(el.role))) {
    errors.push(`${path6}.role: must match ${ROLE_RE}`);
  }
  const label = typeof el.id === "string" ? `[${el.id}]` : "";
  for (const key of ["x", "y", "w", "h"]) {
    if (!isFiniteNumber(el[key])) errors.push(`${path6}.${key}${label}: must be a finite number (inches)`);
  }
  if (isFiniteNumber(el.w) && el.w <= 0) errors.push(`${path6}.w${label}: must be > 0`);
  if (isFiniteNumber(el.h) && el.h <= 0) errors.push(`${path6}.h${label}: must be > 0`);
  if (isFiniteNumber(el.x) && isFiniteNumber(el.w) && (el.x < -1e-3 || el.x + el.w > SLIDE_W + 0.02)) {
    errors.push(`${path6}${label}: x + w must stay within the ${SLIDE_W}in slide width (x=${el.x}, w=${el.w})`);
  }
  if (isFiniteNumber(el.y) && isFiniteNumber(el.h) && (el.y < -1e-3 || el.y + el.h > SLIDE_H + 0.02)) {
    errors.push(`${path6}${label}: y + h must stay within the ${SLIDE_H}in slide height (y=${el.y}, h=${el.h})`);
  }
  const checkColor = (key, value) => {
    if (value !== void 0 && !isColorValue(value, theme)) {
      errors.push(`${path6}.${key}${label}: must be 6-digit hex or a theme color token`);
    }
  };
  const checkBool = (key, value) => {
    if (value !== void 0 && typeof value !== "boolean") errors.push(`${path6}.${key}${label}: must be a boolean`);
  };
  const checkNumberRange = (key, value, min, max) => {
    if (value !== void 0 && (!isFiniteNumber(value) || value < min || value > max)) {
      errors.push(`${path6}.${key}${label}: must be a number between ${min} and ${max}`);
    }
  };
  if (el.type === "text") {
    const textOk = typeof el.text === "string" && el.text.length > 0 || Array.isArray(el.text) && el.text.length > 0 && el.text.every((line) => typeof line === "string" && line.length > 0);
    if (!textOk) errors.push(`${path6}.text${label}: must be a non-empty string or a non-empty array of non-empty strings`);
    checkNumberRange("fontSize", el.fontSize, 6, 144);
    checkNumberRange("margin", el.margin, 0, 1);
    checkColor("color", el.color);
    checkBool("bold", el.bold);
    checkBool("italic", el.italic);
    checkBool("underline", el.underline);
    checkBool("bullet", el.bullet);
    if (el.align !== void 0 && !ALIGN_SET.has(el.align)) errors.push(`${path6}.align${label}: must be left, center or right`);
    if (el.valign !== void 0 && !VALIGN_SET.has(el.valign)) errors.push(`${path6}.valign${label}: must be top, middle or bottom`);
    if (el.fontFace !== void 0 && (typeof el.fontFace !== "string" || el.fontFace.length === 0)) {
      errors.push(`${path6}.fontFace${label}: must be a non-empty string`);
    }
  } else if (el.type === "rect") {
    checkColor("fill", el.fill);
    checkColor("line", el.line);
    checkNumberRange("lineWidth", el.lineWidth, 0, 20);
    checkNumberRange("transparency", el.transparency, 0, 100);
  } else if (el.type === "table") {
    validateTable(el, path6, label, errors, theme, checkColor, checkNumberRange);
  } else if (el.type === "chart") {
    validateChart(el, path6, label, errors, theme, checkColor, checkBool);
  } else if (el.type === "image") {
    const hasPath = el.path !== void 0;
    const hasData = el.data !== void 0;
    if (hasPath === hasData) errors.push(`${path6}${label}: image needs exactly one of "path" or "data"`);
    if (hasPath && !isSafeRelativePath(el.path)) errors.push(`${path6}.path${label}: must be a safe relative path inside the deck directory`);
    if (hasData && (typeof el.data !== "string" || !el.data.startsWith("data:image/"))) {
      errors.push(`${path6}.data${label}: must be a data:image/... URI`);
    }
    if (el.alt !== void 0 && typeof el.alt !== "string") errors.push(`${path6}.alt${label}: must be a string`);
  }
}
function validateTable(el, path6, label, errors, theme, checkColor, checkNumberRange) {
  const rows = el.rows;
  if (!Array.isArray(rows) || rows.length === 0) {
    errors.push(`${path6}.rows${label}: must be a non-empty array of rows`);
  } else {
    const cols = Array.isArray(rows[0]) ? rows[0].length : 0;
    if (cols === 0) errors.push(`${path6}.rows${label}: first row must be a non-empty array`);
    rows.forEach((row, rowIndex) => {
      if (!Array.isArray(row) || row.length !== cols) {
        errors.push(`${path6}.rows[${rowIndex}]${label}: must be an array with ${cols} cells`);
        return;
      }
      row.forEach((cell, cellIndex) => {
        if (!(typeof cell === "string" || isFiniteNumber(cell))) {
          errors.push(`${path6}.rows[${rowIndex}][${cellIndex}]${label}: cell must be a string or number`);
        }
      });
    });
    if (el.colW !== void 0) {
      if (!Array.isArray(el.colW) || el.colW.length !== cols || !el.colW.every((v) => isFiniteNumber(v) && v > 0)) {
        errors.push(`${path6}.colW${label}: must be an array of ${cols} positive numbers`);
      } else if (isFiniteNumber(el.w)) {
        const sum = el.colW.reduce((total, value) => total + value, 0);
        if (Math.abs(sum - el.w) > 0.26) {
          errors.push(`${path6}.colW${label}: columns sum to ${sum.toFixed(2)}in but w is ${el.w}in (keep the sum within 0.25in of w)`);
        }
      }
    }
    if (Array.isArray(el.rowH)) {
      if (el.rowH.length !== rows.length || !el.rowH.every((v) => isFiniteNumber(v) && v > 0)) {
        errors.push(`${path6}.rowH${label}: must be an array of ${rows.length} positive numbers`);
      }
    } else if (el.rowH !== void 0) {
      checkNumberRange("rowH", el.rowH, 0.05, 5);
    }
  }
  checkNumberRange("fontSize", el.fontSize, 6, 72);
  checkColor("color", el.color);
  checkColor("fill", el.fill);
  checkColor("headerFill", el.headerFill);
  checkColor("headerColor", el.headerColor);
}
function validateChart(el, path6, label, errors, theme, checkColor, checkBool) {
  if (!CHART_TYPE_SET.has(el.chartType)) errors.push(`${path6}.chartType${label}: must be one of ${CHART_TYPES.join(", ")}`);
  const labelsOk = Array.isArray(el.labels) && el.labels.length > 0 && el.labels.every((v) => typeof v === "string" || isFiniteNumber(v));
  const valuesOk = Array.isArray(el.values) && el.values.length > 0 && el.values.every(isFiniteNumber);
  if (!labelsOk) errors.push(`${path6}.labels${label}: must be a non-empty array of strings or numbers`);
  if (!valuesOk) errors.push(`${path6}.values${label}: must be a non-empty array of finite numbers`);
  if (labelsOk && valuesOk && el.labels.length !== el.values.length) {
    errors.push(`${path6}${label}: labels and values must have the same length (${el.labels.length} vs ${el.values.length})`);
  }
  if (el.seriesName !== void 0 && (typeof el.seriesName !== "string" || el.seriesName.length === 0)) {
    errors.push(`${path6}.seriesName${label}: must be a non-empty string`);
  }
  checkBool("showLegend", el.showLegend);
  checkBool("showValue", el.showValue);
  if (el.chartColors !== void 0) {
    if (!Array.isArray(el.chartColors) || el.chartColors.length === 0 || el.chartColors.length > 8) {
      errors.push(`${path6}.chartColors${label}: must be an array of 1-8 colors`);
    } else {
      el.chartColors.forEach((c, i) => {
        if (!isColorValue(c, theme)) errors.push(`${path6}.chartColors[${i}]${label}: must be 6-digit hex or a theme color token`);
      });
    }
  }
}
function assertValidSpec(spec) {
  const errors = validateSpec(spec);
  if (errors.length > 0) {
    throw new DeckError(`Invalid deck spec:
- ${errors.join("\n- ")}`, { code: "INVALID_SPEC", details: { errors } });
  }
  return spec;
}

// src/compiler.js
async function compilePptx({ spec, deckDir, outPath }) {
  const normalized = normalizeSpec(spec);
  assertValidSpec(normalized);
  const theme = normalized.theme;
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "DECK_16X9", width: SLIDE_W, height: SLIDE_H });
  pptx.layout = "DECK_16X9";
  pptx.author = normalized.meta.author || "opencode-ppt-creator";
  pptx.title = normalized.meta.title;
  pptx.subject = normalized.meta.title;
  let elementCount = 0;
  for (const slideSpec of normalized.slides) {
    const slide = pptx.addSlide();
    slide.background = { color: resolveColor(slideSpec.background ?? "bg", theme) };
    if (slideSpec.notes) slide.addNotes(slideSpec.notes);
    for (const element of slideSpec.elements) {
      compileElement({ pptx, slide, element, theme, deckDir });
      elementCount += 1;
    }
  }
  await fs.mkdir(path.dirname(outPath), { recursive: true });
  await pptx.writeFile({ fileName: outPath });
  return { outPath, slideCount: normalized.slides.length, elementCount };
}
function baseProps(element) {
  return { x: element.x, y: element.y, w: element.w, h: element.h, objectName: element.id };
}
function compileElement({ pptx, slide, element, theme, deckDir }) {
  switch (element.type) {
    case "rect":
      return compileRect({ pptx, slide, element, theme });
    case "text":
      return compileText({ slide, element, theme });
    case "table":
      return compileTable({ slide, element, theme });
    case "chart":
      return compileChart({ pptx, slide, element, theme });
    case "image":
      return compileImage({ slide, element, theme, deckDir });
    default:
      throw new DeckError(`Unsupported element type ${JSON.stringify(element.type)}`, { code: "UNSUPPORTED_TYPE" });
  }
}
function compileRect({ pptx, slide, element, theme }) {
  const fillColor = resolveColor(element.fill ?? "card", theme);
  const lineColor = element.line ? resolveColor(element.line, theme) : fillColor;
  const fill = { color: fillColor };
  if (element.transparency !== void 0) fill.transparency = element.transparency;
  const line = { color: lineColor, width: element.line ? element.lineWidth ?? 1 : 0 };
  slide.addShape(pptx.ShapeType.rect, { ...baseProps(element), fill, line });
}
function compileText({ slide, element, theme }) {
  const lines = Array.isArray(element.text) ? element.text : [element.text];
  const useBullets = element.bullet === true;
  const runs = lines.map((line) => ({
    text: line,
    options: {
      bullet: useBullets ? { code: "2022", indent: 14 } : false,
      breakLine: true
    }
  }));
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
    paraSpaceAfterPt: useBullets ? 10 : 0
  };
  if (element.underline === true) options.underline = { style: "sng" };
  slide.addText(runs, options);
}
function compileTable({ slide, element, theme }) {
  const cols = element.rows[0].length;
  const colW = element.colW ?? Array.from({ length: cols }, () => element.w / cols);
  const headerFill = resolveColor(element.headerFill ?? "accent", theme);
  const headerColor = resolveColor(element.headerColor ?? "bg", theme);
  const bodyFill = resolveColor(element.fill ?? "card", theme);
  const bodyColor = resolveColor(element.color ?? "fg", theme);
  const borderColor = resolveColor(theme.border ? "border" : "muted", theme);
  const rows = element.rows.map(
    (row, rowIndex) => row.map((cell) => {
      const text = String(cell);
      if (rowIndex !== 0) return { text, options: { color: bodyColor, fill: { color: bodyFill }, align: "left" } };
      return { text, options: { bold: true, color: headerColor, fill: { color: headerFill }, align: "center" } };
    })
  );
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
    valign: "middle"
  });
}
function compileChart({ pptx, slide, element, theme }) {
  const chartTypeMap = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie };
  const chartType = chartTypeMap[element.chartType];
  const data = [{ name: element.seriesName ?? element.id, labels: element.labels.map(String), values: element.values }];
  const palette = (element.chartColors ?? CHART_PALETTE_TOKENS).map((token) => resolveColor(token, theme));
  const isPie = element.chartType === "pie";
  const options = {
    ...baseProps(element),
    chartColors: palette,
    showTitle: false,
    showLegend: element.showLegend ?? isPie,
    showValue: isPie ? false : element.showValue ?? true,
    dataLabelColor: resolveColor("fg", theme),
    dataLabelFontSize: 10,
    catAxisLabelColor: resolveColor("muted", theme),
    valAxisLabelColor: resolveColor("muted", theme),
    valGridLine: { style: "none" },
    catGridLine: { style: "none" },
    legendColor: resolveColor("fg", theme),
    legendFontSize: 10
  };
  if (isPie) options.showPercent = true;
  slide.addChart(chartType, data, options);
}
function compileImage({ slide, element, theme, deckDir }) {
  const props = { ...baseProps(element), altText: element.alt ?? element.id };
  if (element.data) {
    slide.addImage({ ...props, data: element.data });
    return;
  }
  const resolvedDeckDir = path.resolve(deckDir);
  const imagePath = path.resolve(resolvedDeckDir, element.path);
  const relative = path.relative(resolvedDeckDir, imagePath);
  if (relative.startsWith("..") || path.isAbsolute(relative)) {
    throw new DeckError(`Image path for ${element.id} escapes the deck directory: ${element.path}`, { code: "INVALID_IMAGE_PATH" });
  }
  slide.addImage({ ...props, path: imagePath });
}

// src/store.js
import fs2 from "node:fs/promises";
import path2 from "node:path";
function getDeckPaths(baseDir, deck = DEFAULT_DECK) {
  assertDeckName(deck);
  const base = path2.resolve(baseDir);
  const deckDir = path2.join(base, DECKS_DIR, deck);
  return {
    baseDir: base,
    deck,
    deckDir,
    specPath: path2.join(deckDir, "deck.json"),
    annotationsPath: path2.join(deckDir, "annotations.json"),
    outDir: path2.join(deckDir, OUT_DIR),
    pptxPath: path2.join(deckDir, OUT_DIR, PPTX_FILE),
    reviewPath: path2.join(deckDir, OUT_DIR, REVIEW_FILE)
  };
}
async function pathExists(filePath) {
  try {
    await fs2.access(filePath);
    return true;
  } catch {
    return false;
  }
}
async function readJsonFile(filePath, label) {
  let raw;
  try {
    raw = await fs2.readFile(filePath, "utf8");
  } catch (error) {
    if (error?.code === "ENOENT") throw new DeckError(`${label} not found: ${filePath}`, { code: "NOT_FOUND" });
    throw error;
  }
  try {
    return JSON.parse(raw);
  } catch (error) {
    throw new DeckError(`${label} is not valid JSON: ${filePath} (${error.message})`, { code: "INVALID_JSON" });
  }
}
async function writeTextAtomic(filePath, text) {
  await fs2.mkdir(path2.dirname(filePath), { recursive: true });
  const tmp = `${filePath}.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 8)}.tmp`;
  await fs2.writeFile(tmp, text, "utf8");
  await fs2.rename(tmp, filePath);
}
async function writeJsonAtomic(filePath, value) {
  await writeTextAtomic(filePath, `${JSON.stringify(value, null, 2)}
`);
}
function emptyAnnotations() {
  return { version: ANNOTATIONS_VERSION, annotations: [] };
}
async function initDeck(baseDir, { deck = DEFAULT_DECK, title = "Untitled deck", author = "", overwrite = false } = {}) {
  const paths = getDeckPaths(baseDir, deck);
  if (!overwrite && await pathExists(paths.specPath)) {
    throw new DeckError(`Deck "${deck}" already exists at ${paths.specPath}; inspect it or pass overwrite: true to reset`, {
      code: "DECK_EXISTS",
      details: { deckDir: paths.deckDir }
    });
  }
  const spec = createDeckSpec({ title, author });
  await writeJsonAtomic(paths.specPath, spec);
  if (overwrite || !await pathExists(paths.annotationsPath)) {
    await writeJsonAtomic(paths.annotationsPath, emptyAnnotations());
  }
  await fs2.mkdir(paths.outDir, { recursive: true });
  return paths;
}
async function loadSpec(baseDir, deck = DEFAULT_DECK) {
  const paths = getDeckPaths(baseDir, deck);
  const raw = await readJsonFile(paths.specPath, `deck spec for "${deck}" (run ppt_init first)`);
  const spec = normalizeSpec(raw);
  assertValidSpec(spec);
  return { paths, spec };
}
async function loadAnnotations(baseDir, deck = DEFAULT_DECK) {
  const paths = getDeckPaths(baseDir, deck);
  if (!await pathExists(paths.annotationsPath)) return { paths, doc: emptyAnnotations() };
  const raw = await readJsonFile(paths.annotationsPath, `annotations for "${deck}"`);
  const doc = normalizeAnnotationsDoc(raw, paths.annotationsPath);
  return { paths, doc };
}
function normalizeAnnotationsDoc(raw, label = "annotations") {
  if (!isPlainObject(raw)) throw new DeckError(`${label} must be an object with an "annotations" array`, { code: "INVALID_ANNOTATIONS" });
  if (!Array.isArray(raw.annotations)) throw new DeckError(`${label}.annotations must be an array`, { code: "INVALID_ANNOTATIONS" });
  return { ...raw, version: raw.version ?? ANNOTATIONS_VERSION, annotations: raw.annotations };
}
async function saveAnnotations(baseDir, deck, doc) {
  const paths = getDeckPaths(baseDir, deck);
  const normalized = normalizeAnnotationsDoc(doc);
  await writeJsonAtomic(paths.annotationsPath, normalized);
  return normalized;
}

// src/render.js
var execFileAsync = promisify(execFile);
async function writeReviewHtml(paths, spec, annotationsDoc) {
  const html = generateReviewHtml(spec, annotationsDoc, { assetBase: "../" });
  await writeTextAtomic(paths.reviewPath, html);
  return paths.reviewPath;
}
async function writeDeckOutputs({ paths, spec, annotationsDoc }) {
  if (!Array.isArray(spec.slides) || spec.slides.length === 0) {
    throw new DeckError(
      'Deck has no slides yet. Add one with ppt_apply: { ops: [{ op: "add_slide", slide: { id: "s01", elements: [...] } }] }.',
      { code: "EMPTY_DECK" }
    );
  }
  let compiled;
  try {
    compiled = await compilePptx({ spec, deckDir: paths.deckDir, outPath: paths.pptxPath });
  } catch (error) {
    if (error?.code === "EBUSY" || error?.code === "EPERM" || error?.code === "EACCES") {
      throw new DeckError(
        `Could not write out/deck.pptx (${error.code}). If the file is open in PowerPoint, WPS or LibreOffice, close it and run again.`,
        { code: "OUTPUT_LOCKED", details: { cause: error?.message } }
      );
    }
    throw error;
  }
  const reviewPath = await writeReviewHtml(paths, spec, annotationsDoc);
  return {
    pptxPath: paths.pptxPath,
    reviewPath,
    slideCount: compiled.slideCount,
    elementCount: compiled.elementCount
  };
}
function findSoffice() {
  for (const command of ["soffice", "libreoffice"]) {
    try {
      const result = spawnSync(command, ["--version"], { stdio: "ignore", timeout: 5e3 });
      if (result.status === 0) return command;
    } catch {
    }
  }
  return null;
}
async function tryConvertToPdf(paths) {
  const command = findSoffice();
  if (!command) {
    return { pdfPath: null, warning: "PDF preview skipped: LibreOffice (soffice / libreoffice) was not found on PATH." };
  }
  const profileDir = await fs3.mkdtemp(path3.join(os.tmpdir(), "opencode-ppt-lo-"));
  const profileUrl = pathToFileURL(profileDir).href;
  try {
    await execFileAsync(
      command,
      ["--headless", `-env:UserInstallation=${profileUrl}`, "--convert-to", "pdf", "--outdir", paths.outDir, paths.pptxPath],
      { timeout: 12e4, maxBuffer: 10 * 1024 * 1024 }
    );
    const pdfPath = path3.join(paths.outDir, path3.basename(PPTX_FILE, ".pptx") + ".pdf");
    try {
      await fs3.access(pdfPath);
      return { pdfPath, warning: null };
    } catch {
      return { pdfPath: null, warning: "PDF preview failed: LibreOffice did not produce out/deck.pdf." };
    }
  } catch (error) {
    return { pdfPath: null, warning: `PDF preview failed: ${error?.message || String(error)}` };
  } finally {
    await fs3.rm(profileDir, { recursive: true, force: true }).catch(() => {
    });
  }
}
async function renderDeck(baseDir, { deck = DEFAULT_DECK, pdf = false } = {}) {
  const { paths, spec } = await loadSpec(baseDir, deck);
  const { doc } = await loadAnnotations(baseDir, deck);
  const outputs = await writeDeckOutputs({ paths, spec, annotationsDoc: doc });
  const result = { deck, ...outputs, warnings: [] };
  if (pdf) {
    const converted = await tryConvertToPdf(paths);
    if (converted.pdfPath) result.pdfPath = converted.pdfPath;
    if (converted.warning) result.warnings.push(converted.warning);
  }
  return result;
}

// src/review-server.js
var MAX_BODY_BYTES = 1024 * 1024;
var ASSET_MIME = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml"
};
function sendJson(res, status, value) {
  const body = JSON.stringify(value);
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
  res.end(body);
}
async function readJsonBody(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > MAX_BODY_BYTES) throw new DeckError("request body is too large", { code: "BODY_TOO_LARGE" });
    chunks.push(chunk);
  }
  if (size === 0) return {};
  let parsed;
  try {
    parsed = JSON.parse(Buffer.concat(chunks).toString("utf8"));
  } catch (error) {
    throw new DeckError(`invalid JSON body: ${error.message}`, { code: "INVALID_JSON" });
  }
  if (!isPlainObject(parsed)) throw new DeckError("JSON body must be an object", { code: "INVALID_JSON" });
  return parsed;
}
async function createReviewServer({ baseDir, deck = DEFAULT_DECK, host = "127.0.0.1", port = 4173 }) {
  const paths = getDeckPaths(baseDir, deck);
  async function handleApi(req, res, pathname) {
    if (req.method === "GET" && pathname === "/api/state") {
      const { spec } = await loadSpec(baseDir, deck);
      const { doc } = await loadAnnotations(baseDir, deck);
      return sendJson(res, 200, { deck, spec, annotations: doc });
    }
    if (req.method === "POST" && pathname.startsWith("/api/annotations/")) {
      const action = pathname.slice("/api/annotations/".length);
      const body = await readJsonBody(req);
      const { spec } = await loadSpec(baseDir, deck);
      const { doc } = await loadAnnotations(baseDir, deck);
      const persist = async (nextDoc) => {
        await saveAnnotations(baseDir, deck, nextDoc);
        await writeReviewHtml(paths, spec, nextDoc);
      };
      if (action === "add") {
        const { doc: nextDoc, annotation } = addAnnotation(doc, spec, {
          target: typeof body.target === "string" && body.target.trim() ? body.target.trim() : null,
          slide: typeof body.slide === "string" && body.slide.trim() ? body.slide.trim() : null,
          kind: body.kind ?? "change_request",
          author: typeof body.author === "string" && body.author.trim() ? body.author.trim() : "dev",
          instruction: typeof body.instruction === "string" ? body.instruction : ""
        });
        await persist(nextDoc);
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations });
      }
      if (action === "reply") {
        const { doc: nextDoc, annotation } = replyToAnnotation(doc, {
          id: body.id,
          text: body.text,
          author: typeof body.author === "string" && body.author.trim() ? body.author.trim() : "dev"
        });
        await persist(nextDoc);
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations });
      }
      if (action === "resolve") {
        const { doc: nextDoc, annotation } = resolveAnnotation(doc, { id: body.id, resolution: body.resolution });
        await persist(nextDoc);
        return sendJson(res, 200, { annotation, annotations: nextDoc.annotations });
      }
      if (action === "delete") {
        const { doc: nextDoc, annotation } = deleteAnnotation(doc, { id: body.id });
        await persist(nextDoc);
        return sendJson(res, 200, { deleted: annotation.id, annotations: nextDoc.annotations });
      }
      throw new DeckError(`unknown annotations action ${JSON.stringify(action)}`, { code: "NOT_FOUND" });
    }
    return sendJson(res, 404, { error: "not found" });
  }
  async function serveAsset(res, pathname) {
    const raw = pathname.slice("/assets/".length);
    let relative;
    try {
      relative = raw.split("/").map((segment) => decodeURIComponent(segment)).join("/");
    } catch {
      return sendJson(res, 400, { error: "invalid asset path" });
    }
    const mime = ASSET_MIME[path4.extname(relative).toLowerCase()];
    if (!mime) return sendJson(res, 404, { error: "asset type not allowed" });
    const target = path4.resolve(paths.deckDir, relative);
    const relativeToDeck = path4.relative(paths.deckDir, target);
    if (!relativeToDeck || relativeToDeck.startsWith("..") || path4.isAbsolute(relativeToDeck)) {
      return sendJson(res, 404, { error: "asset not found" });
    }
    let data;
    try {
      data = await fs4.readFile(target);
    } catch {
      return sendJson(res, 404, { error: "asset not found" });
    }
    res.writeHead(200, { "Content-Type": mime, "Cache-Control": "no-store" });
    res.end(data);
  }
  const server = http.createServer(async (req, res) => {
    try {
      const url = new URL(req.url || "/", `http://${req.headers.host || "127.0.0.1"}`);
      const pathname = url.pathname;
      if (req.method === "GET" && (pathname === "/" || pathname === "/index.html")) {
        const { spec } = await loadSpec(baseDir, deck);
        const { doc } = await loadAnnotations(baseDir, deck);
        const html = generateReviewHtml(spec, doc, { assetBase: "/assets/" });
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store" });
        res.end(html);
        return;
      }
      if (pathname === "/api/state" || pathname.startsWith("/api/annotations/")) {
        await handleApi(req, res, pathname);
        return;
      }
      if (req.method === "GET" && pathname.startsWith("/assets/")) {
        await serveAsset(res, pathname);
        return;
      }
      sendJson(res, 404, { error: "not found" });
    } catch (error) {
      const status = error instanceof DeckError ? error.code === "NOT_FOUND" ? 404 : 400 : 500;
      sendJson(res, status, { error: error?.message || String(error) });
    }
  });
  await new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(port, host, () => resolve());
  });
  const address = server.address();
  const actualPort = address && typeof address === "object" ? address.port : port;
  return {
    server,
    port: actualPort,
    url: `http://${host}:${actualPort}/`,
    close: () => new Promise((resolve) => server.close(() => resolve()))
  };
}

// src/cli.js
var HELP = `opencode-ppt \u2014 OpenCode PPT Creator CLI

Usage:
  opencode-ppt <command> [options]

Commands:
  review     Start the local review server (annotations are written back to annotations.json)
  build      Compile deck.json to out/deck.pptx and out/review.html
  init       Create a new deck workspace under decks/<deck>/

Options:
  --deck <name>     Deck name under decks/ (default: ${DEFAULT_DECK})
  --base <dir>      Project directory (default: current working directory)
  --port <port>     Review server port (default: 4173; use 0 for a free port)
  --host <host>     Review server host (default: 127.0.0.1)
  --pdf             Also try to generate out/deck.pdf with LibreOffice (build)
  --title <text>    Deck title (init)
  --author <text>   Author (init)
  --overwrite       Reset an existing deck (init)
  -h, --help        Show this help
`;
function parseArgs(argv) {
  const positionals = [];
  const options = {};
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "-h" || arg === "--help") {
      options.help = true;
    } else if (arg === "--pdf" || arg === "--overwrite") {
      options[arg.slice(2)] = true;
    } else if (arg.startsWith("--")) {
      const eq = arg.indexOf("=");
      let key;
      let value;
      if (eq >= 0) {
        key = arg.slice(2, eq);
        value = arg.slice(eq + 1);
      } else {
        key = arg.slice(2);
        value = argv[i + 1];
        if (value === void 0 || value.startsWith("--")) throw new Error(`option --${key} needs a value`);
        i += 1;
      }
      options[key] = value;
    } else {
      positionals.push(arg);
    }
  }
  return { positionals, options };
}
function toPosixRelative(from, to) {
  return path5.relative(from, to).split(path5.sep).join("/");
}
async function main(argv = process.argv.slice(2)) {
  const { positionals, options } = parseArgs(argv);
  const command = positionals[0];
  if (options.help || !command || command === "help") {
    process.stdout.write(HELP);
    return null;
  }
  const baseDir = path5.resolve(options.base ?? process.cwd());
  const deck = options.deck ?? DEFAULT_DECK;
  if (command === "build") {
    const result = await renderDeck(baseDir, { deck, pdf: options.pdf === true });
    const payload = {
      deck,
      outputs: {
        pptx: toPosixRelative(baseDir, result.pptxPath),
        review: toPosixRelative(baseDir, result.reviewPath),
        ...result.pdfPath ? { pdf: toPosixRelative(baseDir, result.pdfPath) } : {}
      },
      slideCount: result.slideCount,
      elementCount: result.elementCount,
      warnings: result.warnings
    };
    process.stdout.write(`${JSON.stringify(payload, null, 2)}
`);
    return payload;
  }
  if (command === "review") {
    const port = options.port === void 0 ? 4173 : Number(options.port);
    if (!Number.isInteger(port) || port < 0 || port > 65535) throw new Error(`invalid --port ${JSON.stringify(options.port)}`);
    const started = await createReviewServer({ baseDir, deck, host: options.host ?? "127.0.0.1", port });
    process.stdout.write(`PPT review server: ${started.url}
Deck: ${path5.join(baseDir, "decks", deck)}
Annotations are written to decks/${deck}/annotations.json. Press Ctrl+C to stop.
`);
    return started;
  }
  if (command === "init") {
    const paths = await initDeck(baseDir, {
      deck,
      title: options.title ?? "Untitled deck",
      author: options.author ?? "",
      overwrite: options.overwrite === true
    });
    process.stdout.write(
      `Initialized deck "${deck}" at ${toPosixRelative(baseDir, paths.deckDir)}
Add slides with the OpenCode ppt_apply tool or edit deck.json, then run: opencode-ppt build --deck ${deck}
`
    );
    return paths;
  }
  throw new Error(`unknown command ${JSON.stringify(command)} (try --help)`);
}
export {
  main,
  parseArgs
};
