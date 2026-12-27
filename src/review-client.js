export const REVIEW_CLIENT_SCRIPT = String.raw`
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
`
