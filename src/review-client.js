export const REVIEW_CLIENT_SCRIPT = String.raw`
(function () {
  "use strict";
  var SLIDE_W = 13.333, SLIDE_H = 7.5, PX_PER_IN = 84, PT_TO_PX = PX_PER_IN / 72;
  var BASE_CANVAS_W = 1120, MIN_SCALE = 0.35;
  var KIND_LABELS = { change_request: "修改请求", question: "提问", note: "备注" };
  var data = window.__PPT_DECK_REVIEW__ || { spec: { slides: [], theme: {} }, annotations: { annotations: [] }, assetBase: "../" };
  var state = {
    spec: data.spec,
    annotations: (data.annotations && data.annotations.annotations) || [],
    assetBase: data.assetBase || "../",
    served: false,
    selected: null,
    selectedPart: null,
    selectedSlide: null,
    hoverId: null,
    filter: "open",
    nodes: {},
    partNodes: {},
    localSeq: 0,
    fingerprint: "",
    polling: false,
    build: data.buildInfo || null,
    currentRevision: data.currentRevision || null,
    stale: data.stale === true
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
  function findElement(id) {
    var loc = locateElement(id);
    return loc ? loc.element : null;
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
  function closestWithClass(node, cls) {
    while (node && node.nodeType === 1) {
      if (node.classList && node.classList.contains(cls)) return node;
      node = node.parentNode;
    }
    return null;
  }

  function describePart(element, part) {
    if (!part) return "";
    var m = /^(value|label):(\d+)$/.exec(part);
    if (m) {
      var idx = Number(m[2]);
      if (!element || element.type !== "chart") {
        return (m[1] === "value" ? "数据点 #" : "类别 #") + (idx + 1);
      }
      var label = element.labels && element.labels[idx] !== undefined ? String(element.labels[idx]) : "";
      var value = element.values && element.values[idx] !== undefined ? String(element.values[idx]) : "";
      if (m[1] === "value") return "数据点 #" + (idx + 1) + (label ? " " + label : "") + (value !== "" ? " · 当前值 " + value : "");
      return "类别 #" + (idx + 1) + (label ? " · " + label : "");
    }
    m = /^cell:(\d+),(\d+)$/.exec(part);
    if (m) {
      var r = Number(m[1]), c = Number(m[2]);
      var cell = element && element.type === "table" && element.rows && element.rows[r] ? element.rows[r][c] : undefined;
      return "单元格 R" + (r + 1) + "C" + (c + 1) + (cell !== undefined ? " · " + String(cell) : "");
    }
    return part;
  }
  function partExists(element, part) {
    if (!element || !part) return false;
    var m = /^(value|label):(\d+)$/.exec(part);
    if (m) return element.type === "chart" && Number(m[2]) >= 0 && Number(m[2]) < element.labels.length;
    m = /^cell:(\d+),(\d+)$/.exec(part);
    if (m) return element.type === "table" && !!element.rows[Number(m[1])] && Number(m[2]) >= 0 && Number(m[2]) < element.rows[0].length;
    return false;
  }
  function cleanNum(value) { return Number(value.toPrecision(12)); }
  function computeValueAxis(values) {
    var numbers = (values || []).filter(function (v) { return typeof v === "number" && isFinite(v); });
    var dataMin = Math.min.apply(null, [0].concat(numbers));
    var dataMax = Math.max.apply(null, [0].concat(numbers));
    if (dataMin === dataMax) dataMax = dataMin + 1;
    var range = Math.max(dataMax - dataMin, 1e-9);
    var rawStep = range / 5;
    var magnitude = Math.pow(10, Math.floor(Math.log(rawStep) / Math.LN10));
    var factors = [1, 2, 5, 10];
    var step = null;
    for (var i = 0; i < factors.length; i++) {
      var candidate = factors[i] * magnitude;
      if (candidate >= rawStep - 1e-12) { step = candidate; break; }
    }
    if (step === null) step = 10 * magnitude;
    step = cleanNum(step);
    var min = dataMin < 0 ? cleanNum(Math.floor(dataMin / step) * step) : 0;
    var max = cleanNum(Math.ceil(dataMax / step) * step);
    if (max <= min) max = cleanNum(min + step);
    var count = Math.max(1, Math.round((max - min) / step));
    var ticks = [];
    for (var k = 0; k <= count; k++) ticks.push(cleanNum(min + k * step));
    return { min: min, max: max, step: step, ticks: ticks };
  }
  function formatAxisTick(value, step) {
    var decimals = Math.max(0, -Math.floor(Math.log(step) / Math.LN10 + 1e-12));
    var rounded = Number(value.toFixed(Math.min(decimals, 10)));
    return String(rounded === 0 ? 0 : rounded);
  }

  function markPart(node, element, part) {
    node.setAttribute("data-part", part);
    if (node.classList) node.classList.add("part");
    node.setAttribute("title", "点击单独批注：" + describePart(element, part));
    var key = element.id + "|" + part;
    if (!state.partNodes[key]) state.partNodes[key] = [];
    state.partNodes[key].push(node);
    return node;
  }

  function applyBox(node, element) {
    node.style.left = (element.x / SLIDE_W * 100) + "%";
    node.style.top = (element.y / SLIDE_H * 100) + "%";
    node.style.width = (element.w / SLIDE_W * 100) + "%";
    node.style.height = (element.h / SLIDE_H * 100) + "%";
  }
  function setOverlayBox(box, element) {
    box.style.left = (element.x / SLIDE_W * 100) + "%";
    box.style.top = (element.y / SLIDE_H * 100) + "%";
    box.style.width = (element.w / SLIDE_W * 100) + "%";
    box.style.height = (element.h / SLIDE_H * 100) + "%";
    box.style.display = "block";
  }
  function hideOverlayBoxes(selector) {
    var list = document.querySelectorAll(selector);
    for (var i = 0; i < list.length; i++) list[i].style.display = "none";
  }
  function updateHoverOverlay() {
    hideOverlayBoxes(".hl-hover");
    if (!state.hoverId || state.hoverId === state.selected) return;
    var node = state.nodes[state.hoverId];
    if (!node) return;
    var loc = locateElement(state.hoverId);
    var canvas = closestWithClass(node, "slide-canvas");
    if (!loc || !canvas) return;
    var box = canvas.querySelector(".hl-hover");
    if (box) setOverlayBox(box, loc.element);
  }
  function updateSelectedOverlay() {
    hideOverlayBoxes(".hl-selected");
    if (!state.selected) return;
    var node = state.nodes[state.selected];
    if (!node) return;
    var loc = locateElement(state.selected);
    var canvas = closestWithClass(node, "slide-canvas");
    if (!loc || !canvas) return;
    var box = canvas.querySelector(".hl-selected");
    if (box) setOverlayBox(box, loc.element);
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
    var fontPx = (element.fontSize || 16) * PT_TO_PX;
    if (element.lineSpacing !== undefined) node.style.lineHeight = (element.lineSpacing * PT_TO_PX).toFixed(1) + "px";
    else if (element.lineSpacingMultiple !== undefined) node.style.lineHeight = (fontPx * element.lineSpacingMultiple).toFixed(1) + "px";
    var paraGapPx = ((element.paraSpaceBefore || 0) + (element.paraSpaceAfter === undefined ? (element.bullet ? 10 : 0) : element.paraSpaceAfter)) * PT_TO_PX;
    lines.forEach(function (line, index) {
      var row = el("div", "text-line");
      if (index > 0 && paraGapPx > 0) row.style.marginTop = paraGapPx.toFixed(1) + "px";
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
      row.forEach(function (cell, ci) {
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
        markPart(td, element, "cell:" + ri + "," + ci);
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
    var dataLabelFontPx = (element.dataLabelFontSize === undefined ? 10 : element.dataLabelFontSize) * PT_TO_PX;
    var legendFontPx = (element.legendFontSize === undefined ? 10 : element.legendFontSize) * PT_TO_PX;
    var dataLabelColor = resolveColor(element.dataLabelColor || "fg", theme);
    var legendColor = resolveColor(element.legendColor || "fg", theme);
    var showPointLabels = element.showValue !== false;
    var svgNS = "http://www.w3.org/2000/svg";

    if (element.chartType === "pie") {
      var total = values.reduce(function (a, b) { return a + Math.max(0, b); }, 0) || 1;
      var showLegend = element.showLegend !== false;
      var pieShowValue = element.showValue === true;
      var pieShowPercent = element.showPercent !== undefined ? element.showPercent === true : element.showValue !== true;
      var pieShowCategory = element.showCategoryName === true;
      var pieShowSeries = element.showSeriesName === true && !!element.seriesName;
      var pieLabelText = function (value, index) {
        var pieces = [];
        if (pieShowSeries) pieces.push(String(element.seriesName));
        if (pieShowCategory) pieces.push(labels[index] === undefined ? "" : labels[index]);
        if (pieShowValue) pieces.push(String(value));
        if (pieShowPercent) pieces.push(Math.round((Math.max(0, value) / total) * 100) + "%");
        return pieces.filter(function (piece) { return piece !== ""; }).join(" ");
      };
      var wrap = el("div", "chart-pie" + (showLegend ? "" : " no-legend"));
      var pieWrap = el("div", "pie-wrap");
      var svg = document.createElementNS(svgNS, "svg");
      svg.setAttribute("viewBox", "0 0 100 100");
      svg.setAttribute("class", "pie-svg");
      var labelSpecs = [];
      if (values.length === 1) {
        var circle = document.createElementNS(svgNS, "circle");
        circle.setAttribute("cx", "50");
        circle.setAttribute("cy", "50");
        circle.setAttribute("r", "46");
        circle.setAttribute("fill", palette[0]);
        circle.setAttribute("stroke", "none");
        circle.setAttribute("vector-effect", "non-scaling-stroke");
        markPart(circle, element, "value:0");
        svg.appendChild(circle);
        var onlyLabel = pieLabelText(values[0], 0);
        if (onlyLabel) labelSpecs.push({ x: 50, y: 50, text: onlyLabel });
      } else {
        var angle = -Math.PI / 2;
        values.forEach(function (value, i) {
          var slice = (Math.max(0, value) / total) * Math.PI * 2;
          if (slice <= 0) return;
          var a0 = angle, a1 = angle + slice;
          var x0 = 50 + 46 * Math.cos(a0), y0 = 50 + 46 * Math.sin(a0);
          var x1 = 50 + 46 * Math.cos(a1), y1 = 50 + 46 * Math.sin(a1);
          var large = slice > Math.PI ? 1 : 0;
          var path = document.createElementNS(svgNS, "path");
          path.setAttribute("d", "M 50 50 L " + x0.toFixed(2) + " " + y0.toFixed(2) + " A 46 46 0 " + large + " 1 " + x1.toFixed(2) + " " + y1.toFixed(2) + " Z");
          path.setAttribute("fill", palette[i % palette.length]);
          path.setAttribute("stroke", "#FFFFFF");
          path.setAttribute("stroke-opacity", "0.55");
          path.setAttribute("stroke-width", "0.8");
          path.setAttribute("vector-effect", "non-scaling-stroke");
          markPart(path, element, "value:" + i);
          svg.appendChild(path);
          var label = pieLabelText(value, i);
          if (label) {
            var mid = a0 + slice / 2;
            labelSpecs.push({ x: 50 + 46 * 0.62 * Math.cos(mid), y: 50 + 46 * 0.62 * Math.sin(mid), text: label });
          }
          angle = a1;
        });
      }
      pieWrap.appendChild(svg);
      if (labelSpecs.length > 0) {
        var labelsLayer = el("div", "pie-dlabels");
        labelSpecs.forEach(function (spec) {
          var lab = el("span", "pie-dlabel", spec.text);
          lab.style.left = spec.x.toFixed(2) + "%";
          lab.style.top = spec.y.toFixed(2) + "%";
          lab.style.fontSize = dataLabelFontPx.toFixed(1) + "px";
          lab.style.color = dataLabelColor;
          labelsLayer.appendChild(lab);
        });
        pieWrap.appendChild(labelsLayer);
      }
      wrap.appendChild(pieWrap);
      if (showLegend) {
        var legend = el("div", "pie-legend");
        legend.style.color = legendColor;
        legend.style.fontSize = legendFontPx.toFixed(1) + "px";
        legend.style.gap = Math.max(4, legendFontPx * 0.35).toFixed(1) + "px";
        var swatchSize = Math.max(8, Math.min(16, legendFontPx * 0.8));
        labels.forEach(function (label, i) {
          var item = el("div", "legend-item");
          var sw = el("span", "legend-swatch");
          sw.style.background = palette[i % palette.length];
          sw.style.width = swatchSize.toFixed(1) + "px";
          sw.style.height = swatchSize.toFixed(1) + "px";
          item.appendChild(sw);
          item.appendChild(el("span", "legend-text", label));
          markPart(item, element, "label:" + i);
          legend.appendChild(item);
        });
        wrap.appendChild(legend);
      }
      node.appendChild(wrap);
      return;
    }

    // XY charts (bar / line): the value axis + plot layout mirror the compiler's valAxisMinVal/MaxVal/MajorUnit
    // (same computeValueAxis algorithm) so tick labels, axis lines and bar/point heights match the exported PPTX.
    var showValue = element.showValue !== false;
    var axis = computeValueAxis(values);
    var axisFontPx = 12 * PT_TO_PX;
    var tickLabels = axis.ticks.map(function (t) { return formatAxisTick(t, axis.step); });
    var maxLabelLen = 1;
    tickLabels.forEach(function (t) { if (t.length > maxLabelLen) maxLabelLen = t.length; });
    var totalW = element.w * PX_PER_IN;
    var totalH = element.h * PX_PER_IN;
    var padLeft = Math.ceil(maxLabelLen * axisFontPx * 0.62 + 10);
    var padRight = 10;
    var padTop = Math.ceil(axisFontPx * 0.9);
    var padBottom = Math.ceil(axisFontPx + 12);
    var plotW = Math.max(1, totalW - padLeft - padRight);
    var plotH = Math.max(1, totalH - padTop - padBottom);
    var yFor = function (value) { return plotH - ((value - axis.min) / (axis.max - axis.min)) * plotH; };
    var axisLine = mutedColor;
    var chartFont = '"' + (theme.font || "Microsoft YaHei") + '", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", sans-serif';
    var xy = el("div", "chart-xy");
    xy.style.fontFamily = chartFont;

    var yLine = el("div", "chart-axis-line chart-yaxis-line");
    yLine.style.left = padLeft + "px";
    yLine.style.top = padTop + "px";
    yLine.style.height = plotH + "px";
    yLine.style.background = axisLine;
    xy.appendChild(yLine);
    var xLine = el("div", "chart-axis-line chart-xaxis-line");
    xLine.style.left = padLeft + "px";
    xLine.style.top = (padTop + plotH) + "px";
    xLine.style.width = plotW + "px";
    xLine.style.background = axisLine;
    xy.appendChild(xLine);
    axis.ticks.forEach(function (tick, ti) {
      var ty = padTop + yFor(tick);
      var tickMark = el("span", "chart-ytick");
      tickMark.style.left = (padLeft - 4) + "px";
      tickMark.style.top = ty.toFixed(2) + "px";
      tickMark.style.background = axisLine;
      xy.appendChild(tickMark);
      var tickLabel = el("span", "chart-ylabel", tickLabels[ti]);
      tickLabel.style.left = "0";
      tickLabel.style.width = Math.max(0, padLeft - 8) + "px";
      tickLabel.style.top = ty.toFixed(2) + "px";
      tickLabel.style.fontSize = axisFontPx.toFixed(1) + "px";
      tickLabel.style.color = mutedColor;
      xy.appendChild(tickLabel);
    });

    var plot = el("div", "chart-plot");
    plot.style.left = padLeft + "px";
    plot.style.top = padTop + "px";
    plot.style.width = plotW + "px";
    plot.style.height = plotH + "px";

    if (element.chartType === "line") {
      var lineSvg = document.createElementNS(svgNS, "svg");
      lineSvg.setAttribute("viewBox", "0 0 100 60");
      lineSvg.setAttribute("preserveAspectRatio", "none");
      lineSvg.setAttribute("class", "line-svg");
      var coords = values.map(function (v, i) {
        var xPct = values.length <= 1 ? 50 : (i / (values.length - 1)) * 100;
        var ratio = (v - axis.min) / (axis.max - axis.min);
        return { x: xPct, y: (1 - ratio) * 100, ySvg: (1 - ratio) * 60, value: v, i: i };
      });
      var pts = coords.map(function (p) { return p.x.toFixed(2) + "," + p.ySvg.toFixed(2); }).join(" ");
      var area = document.createElementNS(svgNS, "polygon");
      area.setAttribute("points", "0,60 " + pts + " 100,60");
      area.setAttribute("fill", palette[0]);
      area.setAttribute("fill-opacity", "0.12");
      lineSvg.appendChild(area);
      var poly = document.createElementNS(svgNS, "polyline");
      poly.setAttribute("points", pts);
      poly.setAttribute("fill", "none");
      poly.setAttribute("stroke", palette[0]);
      poly.setAttribute("stroke-width", "2");
      poly.setAttribute("vector-effect", "non-scaling-stroke");
      lineSvg.appendChild(poly);
      plot.appendChild(lineSvg);
      var lineLabels = el("div", "chart-x-labels line-labels");
      lineLabels.style.left = padLeft + "px";
      lineLabels.style.top = (padTop + plotH + 3) + "px";
      lineLabels.style.width = plotW + "px";
      lineLabels.style.height = padBottom + "px";
      coords.forEach(function (p) {
        var xtick = el("span", "chart-xtick");
        xtick.style.left = (padLeft + (p.x / 100) * plotW).toFixed(2) + "px";
        xtick.style.top = (padTop + plotH) + "px";
        xtick.style.background = axisLine;
        xy.appendChild(xtick);

        var point = el("div", "line-point");
        point.style.left = p.x.toFixed(2) + "%";
        point.style.top = p.y.toFixed(2) + "%";
        var hit = el("span", "line-hit");
        var dot = el("span", "line-dot");
        dot.style.background = palette[0];
        point.appendChild(hit);
        point.appendChild(dot);
        if (showPointLabels) {
          var valueSpan = el("span", "line-val", p.value);
          valueSpan.style.color = dataLabelColor;
          valueSpan.style.fontSize = dataLabelFontPx.toFixed(1) + "px";
          point.appendChild(valueSpan);
        }
        markPart(point, element, "value:" + p.i);
        plot.appendChild(point);

        var label = el("span", "cat-label", labels[p.i] === undefined ? "" : labels[p.i]);
        label.style.position = "absolute";
        label.style.left = p.x.toFixed(2) + "%";
        if (values.length > 1 && p.i === 0) label.style.transform = "translateX(0)";
        else if (values.length > 1 && p.i === values.length - 1) label.style.transform = "translateX(-100%)";
        else label.style.transform = "translateX(-50%)";
        label.style.top = "0";
        label.style.fontSize = axisFontPx.toFixed(1) + "px";
        label.style.color = mutedColor;
        label.style.whiteSpace = "nowrap";
        label.style.maxWidth = "32%";
        label.style.overflow = "hidden";
        label.style.textOverflow = "ellipsis";
        markPart(label, element, "label:" + p.i);
        lineLabels.appendChild(label);
      });
      xy.appendChild(plot);
      xy.appendChild(lineLabels);
      node.appendChild(xy);
      return;
    }

    // bar / column chart
    var bars = el("div", "chart-bars");
    var slotW = plotW / values.length;
    var barLabels = el("div", "chart-x-labels bar-labels");
    barLabels.style.left = padLeft + "px";
    barLabels.style.top = (padTop + plotH + 3) + "px";
    barLabels.style.width = plotW + "px";
    barLabels.style.height = padBottom + "px";
    for (var bi = 0; bi <= values.length; bi++) {
      var catTick = el("span", "chart-xtick");
      catTick.style.left = (padLeft + slotW * bi).toFixed(2) + "px";
      catTick.style.top = (padTop + plotH) + "px";
      catTick.style.background = axisLine;
      xy.appendChild(catTick);
    }
    values.forEach(function (value, i) {
      var ratio = Math.max(0, Math.min(1, (value - axis.min) / (axis.max - axis.min)));
      var hPct = ratio * 100;
      var col = el("div", "bar-col");
      var bar = el("div", "bar");
      bar.style.height = hPct.toFixed(2) + "%";
      // PptxGenJS colors single-series bars point-by-point from chartColors (dPt per bar).
      bar.style.background = palette[i % palette.length];
      markPart(bar, element, "value:" + i);
      col.appendChild(bar);
      if (showPointLabels) {
        var val = el("div", "bar-val", value);
        val.style.left = "50%";
        val.style.bottom = "calc(" + hPct.toFixed(2) + "% + 3px)";
        val.style.color = dataLabelColor;
        val.style.fontSize = dataLabelFontPx.toFixed(1) + "px";
        markPart(val, element, "value:" + i);
        col.appendChild(val);
      }
      bars.appendChild(col);

      var cat = el("span", "cat-label bar-cat", labels[i] === undefined ? "" : labels[i]);
      cat.style.fontSize = axisFontPx.toFixed(1) + "px";
      cat.style.color = mutedColor;
      markPart(cat, element, "label:" + i);
      barLabels.appendChild(cat);
    });
    plot.appendChild(bars);
    xy.appendChild(plot);
    xy.appendChild(barLabels);
    node.appendChild(xy);
  }

  function renderImage(node, element) {
    var img = document.createElement("img");
    img.src = assetUrl(element);
    img.alt = element.alt || element.id;
    img.draggable = false;
    node.appendChild(img);
  }

  function renderElement(element, theme) {
    var node = el("div", "el el-" + element.type);
    node.setAttribute("data-id", element.id);
    node.setAttribute("data-type", element.type);
    node.setAttribute("title", element.id);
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
      renderImage(inner, element);
    }

    // Clicks on chart/table sub-parts select the part; other clicks fall through to the element.
    inner.addEventListener("click", function (event) {
      var target = event.target;
      while (target && target !== inner) {
        if (target.getAttribute && target.getAttribute("data-part")) {
          event.stopPropagation();
          selectPart(element.id, target.getAttribute("data-part"));
          return;
        }
        target = target.parentNode;
      }
    });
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

  function onCanvasMouseOver(event) {
    var node = closestWithClass(event.target, "el");
    var id = node ? node.getAttribute("data-id") : null;
    if (id !== state.hoverId) {
      state.hoverId = id;
      updateHoverOverlay();
    }
  }

  function renderSlides() {
    var host = $("#slides");
    host.textContent = "";
    state.nodes = {};
    state.partNodes = {};
    state.hoverId = null;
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

      var viewport = el("div", "slide-viewport");
      var canvas = el("div", "slide-canvas");
      canvas.style.background = resolveColor(slide.background || "bg", theme);
      canvas.addEventListener("click", function () { clearSelection(); });
      canvas.addEventListener("mouseover", onCanvasMouseOver);
      canvas.addEventListener("mouseleave", function () {
        if (state.hoverId !== null) {
          state.hoverId = null;
          updateHoverOverlay();
        }
      });
      slide.elements.forEach(function (element) {
        var node = renderElement(element, theme);
        state.nodes[element.id] = node;
        canvas.appendChild(node);
      });

      // Highlight boxes live in a non-interactive overlay above every element. Element z-index is never changed,
      // so hovering/selecting a background shape can never paint over or block a text box in front of it.
      var overlay = el("div", "slide-overlay");
      overlay.appendChild(el("div", "hl hl-hover"));
      overlay.appendChild(el("div", "hl hl-selected"));
      canvas.appendChild(overlay);

      viewport.appendChild(canvas);
      block.appendChild(viewport);
      host.appendChild(block);
    });
    applySelectionClasses();
    updateBadges();
  }

  function applySelectionClasses() {
    Object.keys(state.nodes).forEach(function (id) {
      state.nodes[id].classList.toggle("selected", state.selected === id);
    });
    Object.keys(state.partNodes).forEach(function (key) {
      var on = !!(state.selected && state.selectedPart && key === state.selected + "|" + state.selectedPart);
      state.partNodes[key].forEach(function (node) { node.classList.toggle("part-selected", on); });
    });
    updateSelectedOverlay();
    updateHoverOverlay();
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
    state.selectedPart = null;
    state.selectedSlide = loc.slide.id;
    state.hoverId = null;
    applySelectionClasses();
    renderSidebar();
  }

  function selectPart(id, part) {
    var loc = locateElement(id);
    if (!loc) return;
    state.selected = id;
    state.selectedSlide = loc.slide.id;
    state.selectedPart = part && partExists(loc.element, part) ? part : null;
    state.hoverId = null;
    applySelectionClasses();
    renderSidebar();
  }

  function selectTarget(target, part) {
    if (!target) return;
    if (part) selectPart(target, part);
    else selectElement(target);
  }

  function selectSlideNote(slideId) {
    if (!slideById(slideId)) return;
    state.selected = null;
    state.selectedPart = null;
    state.selectedSlide = slideId;
    state.hoverId = null;
    applySelectionClasses();
    renderSidebar();
  }

  function clearSelection() {
    state.selected = null;
    state.selectedPart = null;
    state.selectedSlide = null;
    state.hoverId = null;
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

  function quickTagsFor(element, part) {
    if (!part) {
      return [
        ["改文案", "把文案改为："],
        ["改样式", "样式调整为："],
        ["调位置", "位置/尺寸调整为："],
        ["改数据", "数据改为："],
        ["删除", "删除这个元素"],
        ["放大", "放大这个元素"]
      ];
    }
    if (/^value:/.test(part)) {
      return [["改数值", "把这个数值改为："], ["改类别文字", "对应类别文字改为："]];
    }
    if (/^label:/.test(part)) {
      return [["改类别文字", "类别文字改为："], ["改数值", "对应数值改为："]];
    }
    if (/^cell:/.test(part)) {
      return [["改内容", "单元格内容改为："]];
    }
    return [];
  }
  function renderQuickTags() {
    var host = $("#quick-tags");
    if (!host) return;
    host.textContent = "";
    var loc = selectedElement();
    quickTagsFor(loc ? loc.element : null, state.selectedPart).forEach(function (pair) {
      var btn = el("button", "tag-btn", pair[0]);
      btn.type = "button";
      btn.addEventListener("click", function () {
        var area = $("#instruction");
        area.value = pair[1];
        area.focus();
        area.setSelectionRange(area.value.length, area.value.length);
      });
      host.appendChild(btn);
    });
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
      if (state.selectedPart) {
        info.appendChild(el("div", "sel-part", "子目标：" + describePart(element, state.selectedPart)));
        var back = el("button", "link-btn part-back", "改选整个" + (element.type === "chart" ? "图表" : element.type === "table" ? "表格" : "元素"));
        back.type = "button";
        back.addEventListener("click", function (event) {
          event.stopPropagation();
          selectElement(element.id);
        });
        info.appendChild(back);
      }
      var textPreview = "";
      if (element.type === "text") textPreview = Array.isArray(element.text) ? element.text.join(" / ") : element.text;
      else if (element.type === "table") textPreview = element.rows.map(function (r) { return r.join(" | "); }).join(" / ");
      else if (element.type === "chart") textPreview = element.chartType + ": " + element.values.join(", ");
      else if (element.type === "image") textPreview = element.path || "embedded image";
      if (textPreview) info.appendChild(el("div", "sel-text", String(textPreview).slice(0, 240)));
      info.appendChild(el("div", "sel-box", "x=" + element.x + " y=" + element.y + " w=" + element.w + " h=" + element.h));
      form.classList.remove("hidden");
      hint.classList.add("hidden");
      $("#form-title").textContent = state.selectedPart ? "给这个子目标添加批注" : "给这个元素添加批注";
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
    renderQuickTags();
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

      var targetLabel;
      if (a.target) {
        targetLabel = "元素 " + a.target + (a.part ? " · " + describePart(findElement(a.target), a.part) : "");
      } else {
        targetLabel = "整页 " + (a.slide || "?");
      }
      var targetBtn = el("button", "anno-target", targetLabel);
      targetBtn.type = "button";
      targetBtn.addEventListener("click", function () {
        if (a.target) selectTarget(a.target, a.part || null);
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

  function formatShortTime(iso) {
    try {
      var d = new Date(iso);
      if (isNaN(d.getTime())) return "";
      return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0");
    } catch (e) {
      return "";
    }
  }
  function renderBuildState() {
    var badge = $("#build-badge");
    var warn = $("#sync-warning");
    if (!badge || !warn) return;
    var b = state.build;
    if (!b) {
      badge.textContent = "尚未生成 PPTX";
      badge.className = "build-badge stale";
      warn.textContent = "⚠ 还没有可对照的 out/deck.pptx（缺少 out/build.json）。请让模型执行 ppt_apply，或运行 opencode-ppt build 后再导出检查。";
      warn.classList.add("show");
      return;
    }
    var time = b.builtAt ? formatShortTime(b.builtAt) : "";
    if (state.stale) {
      badge.textContent = "导出 rev " + b.revision + (time ? " · " + time : "") + " · 已过期";
      badge.className = "build-badge stale";
      warn.textContent = "⚠ 当前预览来自最新 deck.json（rev " + (state.currentRevision || "?") + "），而 out/deck.pptx 对应旧版本 rev " + b.revision + "（" + (b.builtAt || "未知时间") + "）。请让模型重新执行 ppt_apply，或运行 opencode-ppt build 后再对照导出。";
      warn.classList.add("show");
    } else {
      badge.textContent = "rev " + b.revision + (time ? " · " + time : "") + " · 与 PPTX 同步";
      badge.className = "build-badge ok";
      warn.textContent = "";
      warn.classList.remove("show");
    }
    badge.title = "out/deck.pptx 对应 deck.json rev " + b.revision + (b.builtAt ? "，构建于 " + b.builtAt : "") + (b.pluginVersion ? "，插件 v" + b.pluginVersion : "");
  }

  function updateStats() {
    var slides = (state.spec.slides || []).length;
    var elements = 0;
    (state.spec.slides || []).forEach(function (s) { elements += s.elements.length; });
    var open = state.annotations.filter(function (a) { return (a.status || "open") === "open"; }).length;
    $("#deck-title").textContent = (state.spec.meta && state.spec.meta.title) || "Untitled deck";
    $("#deck-stats").textContent = slides + " 页 · " + elements + " 个元素 · " + open + " 条未解决";
    renderBuildState();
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
    if (!state.selected && !state.selectedSlide) { showMessage("请先点击一个元素、子目标，或点击「整页批注」。", true); return; }
    var kind = $("#kind").value;
    var author = $("#author").value.trim() || "dev";
    try { localStorage.setItem("ppt-review-author", author); } catch (e) {}
    var payload = {
      target: state.selected || null,
      part: state.selected && state.selectedPart ? state.selectedPart : null,
      slide: state.selectedSlide || null,
      kind: kind,
      author: author,
      instruction: instruction
    };
    try {
      if (state.served) {
        var resp = await api("/api/annotations/add", payload);
        state.annotations = resp.annotations || [];
        syncFingerprint();
      } else {
        state.localSeq += 1;
        state.annotations.push({
          id: "a-local-" + state.localSeq,
          slide: payload.slide,
          target: payload.target,
          part: payload.part,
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
        syncFingerprint();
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

  function stateFingerprint(spec, annotations, extra) {
    return JSON.stringify({
      spec: spec,
      annotations: annotations,
      buildRevision: extra && extra.build ? extra.build.revision : null,
      builtAt: extra && extra.build ? extra.build.builtAt : null,
      stale: !!(extra && extra.stale),
      currentRevision: (extra && extra.currentRevision) || null
    });
  }
  function currentExtra() {
    return { build: state.build, stale: state.stale, currentRevision: state.currentRevision };
  }
  function syncFingerprint() {
    state.fingerprint = stateFingerprint(state.spec, state.annotations, currentExtra());
  }
  function applyRemoteState(resp) {
    state.spec = resp.spec;
    state.annotations = (resp.annotations && resp.annotations.annotations) || [];
    state.build = resp.build || null;
    state.currentRevision = resp.currentRevision || null;
    state.stale = resp.stale === true;
    if (!state.selected || !locateElement(state.selected)) {
      state.selected = null;
      state.selectedPart = null;
    } else if (state.selectedPart && !partExists(findElement(state.selected), state.selectedPart)) {
      state.selectedPart = null;
    }
    if (!state.selected && state.selectedSlide && !slideById(state.selectedSlide)) state.selectedSlide = null;
    syncFingerprint();
  }

  async function checkForUpdates(manual) {
    if (!state.served) {
      if (manual) window.location.reload();
      return false;
    }
    if (state.polling) return false;
    state.polling = true;
    try {
      var resp = await api("/api/state");
      if (!resp || !resp.spec) return false;
      var incomingAnnotations = (resp.annotations && resp.annotations.annotations) || [];
      var incomingFingerprint = stateFingerprint(resp.spec, incomingAnnotations, {
        build: resp.build,
        stale: resp.stale,
        currentRevision: resp.currentRevision
      });
      var changed = incomingFingerprint !== state.fingerprint;
      if (changed) {
        applyRemoteState(resp);
        renderSlides();
        renderSidebar();
        setAnnotationFilter(state.filter);
      }
      if (manual) showMessage(changed ? "已刷新，内容已更新。" : "已是最新内容。", false);
      return changed;
    } catch (error) {
      if (manual) showMessage("刷新失败：" + error.message, true);
      return false;
    } finally {
      state.polling = false;
    }
  }

  async function refreshFromServer() {
    await checkForUpdates(true);
  }

  async function pollForUpdates() {
    if (!state.served || document.hidden) return;
    await checkForUpdates(false);
  }

  function applyScale() {
    var pane = $("#slides");
    if (!pane) return;
    var available = pane.clientWidth || BASE_CANVAS_W;
    var scale = Math.min(1, Math.max(MIN_SCALE, available / BASE_CANVAS_W));
    scale = Math.round(scale * 10000) / 10000;
    pane.style.setProperty("--slide-scale", String(scale));
    pane.setAttribute("data-slide-scale", scale.toFixed(4));
  }

  function setupResizeHandling() {
    applyScale();
    if (window.ResizeObserver) {
      var observer = new ResizeObserver(function () { applyScale(); });
      observer.observe($("#slides"));
    } else {
      window.addEventListener("resize", applyScale);
    }
  }

  function setupLibrary() {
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
    try {
      $("#author").value = localStorage.getItem("ppt-review-author") || "dev";
    } catch (e) {
      $("#author").value = "dev";
    }
    setupLibrary();
    if (window.location.protocol !== "file:") {
      try {
        var resp = await api("/api/state");
        if (resp && resp.spec) {
          state.served = true;
          state.spec = resp.spec;
          state.annotations = (resp.annotations && resp.annotations.annotations) || [];
          state.build = resp.build || null;
          state.currentRevision = resp.currentRevision || null;
          state.stale = resp.stale === true;
          state.assetBase = "/assets/";
          syncFingerprint();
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
    setupResizeHandling();
    if (state.served) {
      window.setInterval(pollForUpdates, 2500);
      window.addEventListener("focus", pollForUpdates);
      document.addEventListener("visibilitychange", function () {
        if (!document.hidden) pollForUpdates();
      });
    }
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
`
