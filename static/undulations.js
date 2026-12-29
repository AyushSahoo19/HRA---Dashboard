(() => {
  "use strict";

  // ── Suite Toggle & Sidebar Navigation Refs ────────────────────────────────
  const modeBtnGradient    = document.getElementById("modeBtnGradient");
  const modeBtnUndulations = document.getElementById("modeBtnUndulations");
  const navGroupGradient   = document.getElementById("navGroupGradient");
  const navGroupUnd        = document.getElementById("navGroupUndulations");
  const pageTitle          = document.getElementById("pageTitle");
  const sidebar            = document.getElementById("sidebar");
  const sidebarBackdrop    = document.getElementById("sidebarBackdrop");

  // ── Undulations Upload & Controls Refs ────────────────────────────────────
  const uploadExpanded     = document.getElementById("undUploadExpanded");
  const uploadCollapsed    = document.getElementById("undUploadCollapsed");
  const changeFileBtn      = document.getElementById("undChangeFileBtn");
  const activeFileNameEl   = document.getElementById("undActiveFileName");
  const dropZone           = document.getElementById("undDropZone");
  const fileInput          = document.getElementById("undFileInput");
  const fileLabel          = document.getElementById("undFileLabel");
  const labelInput         = document.getElementById("undDatasetLabel");
  const presetSelect       = document.getElementById("undPresetSelect");
  const runBtn             = document.getElementById("undRunBtn");
  const runSpinner         = document.getElementById("undRunSpinner");
  const runText            = document.getElementById("undRunText");
  const errorBox           = document.getElementById("undErrorBanner");

  // ── Visuals: Google Map + Severity Capsule Chart ──────────────────────────
  const chartSubtitle      = document.getElementById("undChartSubtitle");
  const mapControls        = document.getElementById("undMapControls");
  const mapStage           = document.getElementById("undMapStage");
  const barsStage          = document.getElementById("undBarsStage");
  const mapEl              = document.getElementById("undGoogleMap");
  const mapEmptyBadge      = document.getElementById("undMapEmptyBadge");
  const barsCanvas         = document.getElementById("undSeverityCanvas");
  const barsTooltip        = document.getElementById("undBarsTooltip");
  const barsEmptyBadge     = document.getElementById("undBarsEmptyBadge");
  const mapRangeSelect     = document.getElementById("undMapRangeSelect");
  const metricFilter       = document.getElementById("undMapMetricSelect");
  const layerSelect        = document.getElementById("undMapLayerSelect");
  const fitBtn             = document.getElementById("undMapFitBtn");

  // ── Hotspots, Tables, Exports & Official Report ───────────────────────────
  const hotspotBarsEl      = document.getElementById("undHotspotBars");
  const rangeTabsEl        = document.getElementById("undRangeTabs");
  const exportTabsEl       = document.getElementById("undExportTabs");
  const tableSearch        = document.getElementById("undTableSearch");
  const rackTbody          = document.getElementById("undRackTbody");
  const biasTbody          = document.getElementById("undBiasTbody");

  const genRepBtn          = document.getElementById("undGenReportBtn");
  const genRepSpinner      = document.getElementById("undGenReportSpinner");
  const genRepText         = document.getElementById("undGenReportText");
  const repReadyBar        = document.getElementById("undReportReadyBar");
  const repSlideBadge      = document.getElementById("undReportSlideBadge");
  const dlPptx             = document.getElementById("undDlPptx");
  const dlPdf              = document.getElementById("undDlPdf");
  const studioGenRepBtn    = document.getElementById("undStudioGenReportBtn");
  const studioDlPptx       = document.getElementById("undStudioDlPptx");
  const studioDlPdf        = document.getElementById("undStudioDlPdf");

  // ── Rack & Bias Calculator Refs ───────────────────────────────────────────
  const calcFR             = document.getElementById("calcFR");
  const calcFL             = document.getElementById("calcFL");
  const calcRR             = document.getElementById("calcRR");
  const calcRL             = document.getElementById("calcRL");
  const calcRackOut        = document.getElementById("calcRackOut");
  const calcBiasOut        = document.getElementById("calcBiasOut");
  const calcRackBadge      = document.getElementById("calcRackBadge");
  const calcBiasBadge      = document.getElementById("calcBiasBadge");
  const calcSevPill        = document.getElementById("undCalcSeverityPill");

  if (!dropZone || !fileInput) return;

  // ── State ─────────────────────────────────────────────────────────────────
  let activeSuite   = "gradient";   // "gradient" | "undulations"
  let undView       = "und-overview";
  let undChartMode  = "map";        // "map" | "bars"
  let selectedFile  = null;
  let lastPayload   = null;
  let activeKey     = null;
  let undMap        = null;
  let undTileLayer  = null;
  let undLinesLayer = null;
  let undPinsLayer  = null;
  let undBounds     = null;
  let barHitBoxes   = [];

  const TILE_URLS = {
    hybrid:    "https://mt1.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
    satellite: "https://mt1.google.com/vt/lyrs=s&x={x}&y={y}&z={z}",
    terrain:   "https://mt1.google.com/vt/lyrs=p&x={x}&y={y}&z={z}",
    roadmap:   "https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}",
  };

  const UND_TITLES = {
    "und-overview": "Undulations Dashboard",
    "und-hotspots": "Undulation Hotspots",
    "und-exports":  "Undulations Exports",
    "und-calc":     "Rack & Bias Calculator",
  };

  function esc(v) {
    return String(v ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function showError(msg) {
    errorBox.textContent = msg;
    errorBox.classList.remove("hidden");
  }

  function clearError() {
    errorBox.textContent = "";
    errorBox.classList.add("hidden");
  }

  function formatBytes(b) {
    if (b < 1024) return `${b} B`;
    if (b < 1048576) return `${(b / 1024).toFixed(1)} KB`;
    return `${(b / 1048576).toFixed(2)} MB`;
  }

  function closeMobileDrawer() {
    if (sidebar) sidebar.classList.remove("is-open");
    if (sidebarBackdrop) sidebarBackdrop.classList.add("hidden");
  }

  // ── Suite Mode Switcher (Gradient | Undulations) ──────────────────────────
  function setSuite(suite) {
    activeSuite = suite;
    const isUnd = suite === "undulations";

    modeBtnGradient.classList.toggle("is-active", !isUnd);
    modeBtnGradient.setAttribute("aria-selected", String(!isUnd));
    modeBtnUndulations.classList.toggle("is-active", isUnd);
    modeBtnUndulations.setAttribute("aria-selected", String(isUnd));

    navGroupGradient.classList.toggle("hidden", isUnd);
    navGroupUnd.classList.toggle("hidden", !isUnd);

    if (isUnd) {
      switchUndView("und-overview");
    } else {
      // Trigger existing Gradient Overview cleanly via its own nav button
      const gradOverviewBtn = navGroupGradient.querySelector('[data-nav="overview"]');
      if (gradOverviewBtn) gradOverviewBtn.click();
    }
  }

  function switchUndView(target) {
    closeMobileDrawer();

    if (target === "und-upload") {
      switchUndView("und-overview");
      uploadExpanded.classList.remove("hidden");
      uploadCollapsed.classList.add("hidden");
      dropZone.focus();
      return;
    }

    if (target === "und-map") {
      switchUndView("und-overview");
      setUndChartMode("map");
      setActiveUndNav("und-map");
      return;
    }

    undView = target;
    document.querySelectorAll(".view-pane").forEach((pane) => {
      pane.classList.toggle("is-active", pane.id === `view-${target}`);
    });
    setActiveUndNav(target);
    if (pageTitle) pageTitle.textContent = UND_TITLES[target] || "Undulations Dashboard";

    if (target === "und-overview") {
      requestAnimationFrame(() => {
        if (undChartMode === "map") {
          ensureMap();
          if (undMap) undMap.invalidateSize();
        } else {
          drawSeverityChart();
        }
      });
    }
  }

  function setActiveUndNav(key) {
    navGroupUnd.querySelectorAll(".nav-subitem, .nav-item").forEach((el) => {
      el.classList.toggle("is-active", el.dataset.undNav === key);
    });
  }

  function setUndChartMode(mode) {
    undChartMode = mode;
    document.querySelectorAll(".und-seg-btn").forEach((b) => {
      const act = b.dataset.undChart === mode;
      b.classList.toggle("is-active", act);
      b.setAttribute("aria-selected", String(act));
    });
    if (mode === "map") {
      mapStage.classList.remove("hidden");
      barsStage.classList.add("hidden");
      mapControls.classList.remove("hidden");
      chartSubtitle.textContent = "Google Satellite KML & Rack/Bias hotspots";
      requestAnimationFrame(() => {
        ensureMap();
        if (undMap) undMap.invalidateSize();
        if (lastPayload && activeKey) {
          const tObj = lastPayload.thresholds.find((t) => t.key === activeKey);
          if (tObj) renderMapForThreshold(tObj, false);
        }
      });
    } else {
      mapStage.classList.add("hidden");
      barsStage.classList.remove("hidden");
      mapControls.classList.add("hidden");
      chartSubtitle.textContent = "Rack vs Bias undulation counts across kPa severity tiers";
      requestAnimationFrame(drawSeverityChart);
    }
  }

  if (modeBtnGradient) modeBtnGradient.addEventListener("click", () => setSuite("gradient"));
  if (modeBtnUndulations) modeBtnUndulations.addEventListener("click", () => setSuite("undulations"));

  document.querySelectorAll("[data-und-nav]").forEach((el) => {
    el.addEventListener("click", (e) => {
      e.preventDefault();
      if (activeSuite !== "undulations") setSuite("undulations");
      switchUndView(el.dataset.undNav);
    });
  });

  document.querySelectorAll(".und-seg-btn").forEach((btn) => {
    btn.addEventListener("click", () => setUndChartMode(btn.dataset.undChart));
  });

  if (changeFileBtn) {
    changeFileBtn.addEventListener("click", () => {
      uploadExpanded.classList.remove("hidden");
      uploadCollapsed.classList.add("hidden");
    });
  }

  // ── Upload Dropzone ───────────────────────────────────────────────────────
  function setFile(file) {
    clearError();
    if (!file) {
      selectedFile = null;
      fileLabel.textContent = "Drop .csv, .xlsx, .xlsm, or .xls telemetry file here";
      runBtn.disabled = true;
      return;
    }
    const ext = file.name.split(".").pop().toLowerCase();
    if (!["csv", "xlsx", "xlsm", "xls"].includes(ext)) {
      showError("Unsupported file format. Please upload a .csv, .xlsx, .xlsm, or .xls file.");
      return;
    }
    selectedFile = file;
    fileLabel.textContent = `${file.name} (${formatBytes(file.size)})`;
    runBtn.disabled = false;
  }

  dropZone.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", () => {
    if (fileInput.files.length > 0) setFile(fileInput.files[0]);
  });
  ["dragenter", "dragover"].forEach((ev) => {
    dropZone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropZone.classList.add("is-dragover");
    });
  });
  ["dragleave", "drop"].forEach((ev) => {
    dropZone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropZone.classList.remove("is-dragover");
    });
  });
  dropZone.addEventListener("drop", (e) => {
    if (e.dataTransfer.files.length > 0) setFile(e.dataTransfer.files[0]);
  });

  // ── Google Satellite Map ──────────────────────────────────────────────────
  function setTileLayer(key) {
    if (!undMap || typeof L === "undefined") return;
    if (undTileLayer) undMap.removeLayer(undTileLayer);
    undTileLayer = L.tileLayer(TILE_URLS[key] || TILE_URLS.hybrid, {
      maxZoom: 21,
      attribution: "&copy; Google Maps",
    }).addTo(undMap);
  }

  function ensureMap() {
    if (undMap || !mapEl || typeof L === "undefined") return;
    undMap = L.map(mapEl, { center: [22.0093, 85.4324], zoom: 14 });
    setTileLayer(layerSelect ? layerSelect.value : "hybrid");
    undLinesLayer = L.layerGroup().addTo(undMap);
    undPinsLayer  = L.layerGroup().addTo(undMap);
  }

  function renderMapForThreshold(tObj, shouldFit = true) {
    ensureMap();
    if (!undMap || typeof L === "undefined" || !lastPayload || !tObj) return;

    undLinesLayer.clearLayers();
    undPinsLayer.clearLayers();
    if (mapEmptyBadge) mapEmptyBadge.classList.add("hidden");

    const mode = metricFilter ? metricFilter.value : "rack";
    const segs = lastPayload.route_segments || [];
    const latLngs = [];

    // Very subtle semi-transparent violet line highlighting the dumper's travelled path
    const step = Math.max(1, Math.floor(segs.length / 2200));
    for (let i = 0; i < segs.length; i += step) {
      const s = segs[i];
      L.polyline([[s.lat1, s.lon1], [s.lat2, s.lon2]], {
        color: "#8B5CF6",
        weight: 2.5,
        opacity: 0.28,
        interactive: false,
      }).addTo(undLinesLayer);
    }

    const addRedDots = (pts, typeLabel) => {
      (pts || []).forEach((pt) => {
        const popup =
          `<div class="kml-popup-title">${esc(typeLabel)} ${esc(pt.point_name)}</div>` +
          `<div class="kml-popup-meta">Pressure: <strong>${Number(pt.value).toFixed(2)} kPa</strong> (|${Number(pt.abs_value).toFixed(2)}|)<br/>` +
          `Coords: ${Number(pt.latitude).toFixed(6)}, ${Number(pt.longitude).toFixed(6)}</div>`;
        L.circleMarker([pt.latitude, pt.longitude], {
          radius: 6.5,
          fillColor: "#EF4444",
          color: "#111827",
          weight: 1.5,
          opacity: 1,
          fillOpacity: 0.95,
        })
          .bindTooltip(`${pt.point_name}: ${Number(pt.value).toFixed(1)} kPa`, { direction: "top", offset: [0, -6] })
          .bindPopup(popup)
          .addTo(undPinsLayer);
        latLngs.push([pt.latitude, pt.longitude]);
      });
    };

    if (mode === "rack" || mode === "both") addRedDots(tObj.rack_points, "Rack");
    if (mode === "bias" || mode === "both") addRedDots(tObj.bias_points, "Bias");

    if (latLngs.length >= 2) {
      undBounds = L.latLngBounds(latLngs);
      if (shouldFit) undMap.fitBounds(undBounds, { padding: [36, 36], maxZoom: 18 });
    } else if (latLngs.length === 1) {
      undBounds = L.latLngBounds(latLngs);
      if (shouldFit) undMap.setView(latLngs[0], 17);
    } else if (lastPayload.stats && lastPayload.stats.bounds) {
      const b = lastPayload.stats.bounds;
      undBounds = L.latLngBounds([[b.min_lat, b.min_lon], [b.max_lat, b.max_lon]]);
      if (shouldFit) undMap.fitBounds(undBounds, { padding: [30, 30], maxZoom: 17 });
    }
  }

  function focusPinOnMap(pt, typeLabel) {
    if (undView !== "und-overview") switchUndView("und-overview");
    if (undChartMode !== "map") setUndChartMode("map");
    setTimeout(() => {
      ensureMap();
      if (!undMap || typeof L === "undefined") return;
      undMap.invalidateSize();
      undMap.setView([pt.latitude, pt.longitude], 18, { animate: true });
      L.popup()
        .setLatLng([pt.latitude, pt.longitude])
        .setContent(
          `<div class="kml-popup-title">${esc(typeLabel)} ${esc(pt.point_name)}</div>` +
          `<div class="kml-popup-meta">Pressure: <strong>${Number(pt.value).toFixed(2)} kPa</strong><br/>` +
          `${Number(pt.latitude).toFixed(6)}, ${Number(pt.longitude).toFixed(6)}</div>`
        )
        .openOn(undMap);
    }, 120);
  }

  // ── Severity Capsule Bar Chart (HTML5 Canvas) ─────────────────────────────
  function drawSeverityChart() {
    if (!barsCanvas || !barsStage || barsStage.classList.contains("hidden")) return;
    const rect = barsStage.getBoundingClientRect();
    const width = Math.max(300, Math.floor(rect.width));
    const height = Math.max(240, Math.floor(rect.height));
    const dpr = window.devicePixelRatio || 1;

    barsCanvas.width = Math.floor(width * dpr);
    barsCanvas.height = Math.floor(height * dpr);
    barsCanvas.style.width = `${width}px`;
    barsCanvas.style.height = `${height}px`;

    const ctx = barsCanvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, width, height);

    barHitBoxes = [];
    const thresholds = lastPayload?.thresholds || [];
    if (!thresholds.length) {
      if (barsEmptyBadge) barsEmptyBadge.classList.remove("hidden");
      return;
    }
    if (barsEmptyBadge) barsEmptyBadge.classList.add("hidden");

    const padL = 54, padR = 24, padT = 28, padB = 46;
    const plotW = width - padL - padR;
    const plotH = height - padT - padB;
    const maxVal = Math.max(5, ...thresholds.map((t) => Math.max(t.rack_count, t.bias_count)));

    // Horizontal gridlines
    ctx.strokeStyle = "#F1F5F9";
    ctx.fillStyle = "#94A3B8";
    ctx.font = '600 11px "Inter", sans-serif';
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";
    for (let i = 0; i <= 4; i++) {
      const y = padT + (plotH * i) / 4;
      const val = Math.round(maxVal * (1 - i / 4));
      ctx.beginPath();
      ctx.moveTo(padL, y);
      ctx.lineTo(width - padR, y);
      ctx.stroke();
      ctx.fillText(String(val), padL - 10, y);
    }

    const groupW = plotW / thresholds.length;
    const capW = Math.min(22, Math.max(10, groupW * 0.18));
    const gap = 8;

    thresholds.forEach((t, idx) => {
      const cx = padL + groupW * (idx + 0.5);
      const rH = Math.max(6, (t.rack_count / maxVal) * plotH);
      const bH = Math.max(6, (t.bias_count / maxVal) * plotH);

      // Rack capsule (coral-red)
      const rx = cx - capW - gap / 2;
      const ry = padT + plotH - rH;
      ctx.fillStyle = t.key === activeKey ? "#DC2626" : "#F0715E";
      ctx.beginPath();
      ctx.roundRect(rx, ry, capW, rH, capW / 2);
      ctx.fill();

      // Bias capsule (violet)
      const bx = cx + gap / 2;
      const by = padT + plotH - bH;
      ctx.fillStyle = t.key === activeKey ? "#6D28D9" : "#8B5CF6";
      ctx.beginPath();
      ctx.roundRect(bx, by, capW, bH, capW / 2);
      ctx.fill();

      // X-axis label
      ctx.fillStyle = t.key === activeKey ? "#0A84FF" : "#64748B";
      ctx.font = `${t.key === activeKey ? "700" : "600"} 11.5px "Plus Jakarta Sans", sans-serif`;
      ctx.textAlign = "center";
      ctx.fillText(t.label.replace(" (Default)", ""), cx, padT + plotH + 22);

      barHitBoxes.push({ x0: cx - groupW / 2, x1: cx + groupW / 2, cx, topY: Math.min(ry, by), t });
    });
  }

  if (barsCanvas) {
    barsCanvas.addEventListener("mousemove", (e) => {
      if (!barHitBoxes.length) return;
      const rect = barsCanvas.getBoundingClientRect();
      const mx = e.clientX - rect.left;
      const hit = barHitBoxes.find((b) => mx >= b.x0 && mx <= b.x1);
      if (!hit) {
        barsTooltip.classList.add("hidden");
        return;
      }
      barsTooltip.innerHTML = `<strong>${esc(hit.t.label)}</strong><span>Rack: ${hit.t.rack_count} &bull; Bias: ${hit.t.bias_count}</span>`;
      barsTooltip.style.left = `${Math.max(70, Math.min(rect.width - 70, hit.cx))}px`;
      barsTooltip.style.top = `${Math.max(44, hit.topY - 10)}px`;
      barsTooltip.classList.remove("hidden");
    });
    barsCanvas.addEventListener("mouseleave", () => barsTooltip.classList.add("hidden"));
    barsCanvas.addEventListener("click", (e) => {
      const rect = barsCanvas.getBoundingClientRect();
      const mx = e.clientX - rect.left;
      const hit = barHitBoxes.find((b) => mx >= b.x0 && mx <= b.x1);
      if (hit) selectThreshold(hit.t.key);
    });
  }

  // ── Tables & Top Hotspot Bars ─────────────────────────────────────────────
  function renderTopHotspotBars(tObj) {
    const combined = [
      ...(tObj.rack_points || []).map((p) => ({ ...p, kind: "Rack" })),
      ...(tObj.bias_points || []).map((p) => ({ ...p, kind: "Bias" })),
    ].sort((a, b) => b.abs_value - a.abs_value).slice(0, 6);

    if (!combined.length) {
      hotspotBarsEl.innerHTML = `<div class="empty-inline">No undulation spots above ${esc(tObj.label)}.</div>`;
      return;
    }

    const maxAbs = Math.max(1, ...combined.map((c) => c.abs_value));
    hotspotBarsEl.innerHTML = "";
    combined.forEach((pt) => {
      const pct = Math.max(12, Math.round((pt.abs_value / maxAbs) * 100));
      const row = document.createElement("div");
      row.className = "seg-bar-row";
      row.innerHTML = `
        <span class="seg-bar-label">${esc(pt.point_name)}</span>
        <div class="seg-bar-track"><div class="seg-bar-fill" style="width:${pct}%;${pt.kind === "Bias" ? "background:#8B5CF6;" : ""}"></div></div>
        <span class="seg-bar-meta">${pt.kind} &bull; ${pt.abs_value.toFixed(1)} kPa</span>
      `;
      row.addEventListener("click", () => focusPinOnMap(pt, pt.kind));
      hotspotBarsEl.appendChild(row);
    });
  }

  function renderTable(tbody, pts, typeLabel) {
    const q = (tableSearch ? tableSearch.value : "").trim().toLowerCase();
    const filtered = q
      ? (pts || []).filter((p) =>
          `${p.point_name} ${p.value} ${p.latitude} ${p.longitude}`.toLowerCase().includes(q)
        )
      : (pts || []);

    tbody.innerHTML = "";
    if (!filtered.length) {
      tbody.innerHTML = `<tr><td colspan="5" style="color:#8B95A5;padding:18px;">No ${typeLabel} spots matching filter.</td></tr>`;
      return;
    }
    const frag = document.createDocumentFragment();
    filtered.forEach((p) => {
      const tr = document.createElement("tr");
      const coords = `${Number(p.latitude).toFixed(6)}, ${Number(p.longitude).toFixed(6)}`;
      tr.innerHTML = `
        <td><strong>${esc(p.point_name)}</strong></td>
        <td class="und-val-red">${Number(p.value) >= 0 ? "+" : ""}${Number(p.value).toFixed(2)}</td>
        <td>${Number(p.latitude).toFixed(6)}</td>
        <td>${Number(p.longitude).toFixed(6)}</td>
        <td><button type="button" class="und-copy-btn">Copy</button></td>
      `;
      tr.querySelector(".und-copy-btn").addEventListener("click", (e) => {
        e.stopPropagation();
        if (navigator.clipboard) navigator.clipboard.writeText(coords).catch(() => {});
        e.target.textContent = "Copied";
        setTimeout(() => { e.target.textContent = "Copy"; }, 1200);
      });
      tr.addEventListener("click", () => focusPinOnMap(p, typeLabel));
      frag.appendChild(tr);
    });
    tbody.appendChild(frag);
  }

  function bindLink(id, url, fname, labelId) {
    const el = document.getElementById(id);
    if (!el) return;
    el.href = url;
    if (fname) el.setAttribute("download", fname);
    el.classList.remove("is-disabled");
    el.removeAttribute("aria-disabled");
    if (labelId) {
      const lbl = document.getElementById(labelId);
      if (lbl && fname) lbl.textContent = fname;
    }
  }

  function selectThreshold(key) {
    if (!lastPayload) return;
    const tObj = (lastPayload.thresholds || []).find((t) => t.key === key);
    if (!tObj) return;
    activeKey = key;

    [rangeTabsEl, exportTabsEl].forEach((wrap) => {
      if (!wrap) return;
      wrap.querySelectorAll(".und-range-tab").forEach((b) => {
        b.classList.toggle("is-active", b.dataset.tkey === key);
      });
    });
    if (mapRangeSelect) mapRangeSelect.value = key;

    document.getElementById("undNavBadgeSpots").textContent = String(tObj.total_undulations);
    document.getElementById("undRangeTitle").textContent = `${tObj.label} — ${tObj.severity} Severity`;
    document.getElementById("undRangeRackCount").textContent = String(tObj.rack_count);
    document.getElementById("undRangeBiasCount").textContent = String(tObj.bias_count);
    document.getElementById("undRangeRemoved").textContent = String(
      (tObj.rack_dedup_stats?.removed_rows || 0) + (tObj.bias_dedup_stats?.removed_rows || 0)
    );

    // Bind Overview & Exports Studio download buttons (KML + Rack/Bias CSVs)
    bindLink("undOvDlRackKml", tObj.files.rack_kml.download_url, tObj.files.rack_kml.filename, "undOvRackKmlName");
    bindLink("undOvDlBiasKml", tObj.files.bias_kml.download_url, tObj.files.bias_kml.filename, "undOvBiasKmlName");
    bindLink("undOvDlRackCsv", tObj.files.rack_csv.download_url, tObj.files.rack_csv.filename, "undOvRackCsvName");
    bindLink("undOvDlBiasCsv", tObj.files.bias_csv.download_url, tObj.files.bias_csv.filename, "undOvBiasCsvName");
    bindLink("undDlRackKml", tObj.files.rack_kml.download_url, tObj.files.rack_kml.filename, "undExpRackKmlName");
    bindLink("undDlBiasKml", tObj.files.bias_kml.download_url, tObj.files.bias_kml.filename, "undExpBiasKmlName");
    bindLink("undDlRackCsv", tObj.files.rack_csv.download_url, tObj.files.rack_csv.filename);
    bindLink("undDlBiasCsv", tObj.files.bias_csv.download_url, tObj.files.bias_csv.filename);
    bindLink("undDlRangeZip", tObj.zip_download_url, `${tObj.folder_name}.zip`);

    // Reset Official Report bar when threshold changes
    repReadyBar.classList.add("hidden");
    genRepText.textContent = `Official Report (${tObj.label.replace(" (Default)", "")} PPT/PDF)`;
    if (studioGenRepBtn) {
      studioGenRepBtn.classList.remove("hidden");
      studioGenRepBtn.disabled = false;
      studioGenRepBtn.textContent = `Generate Official Report (${tObj.label.replace(" (Default)", "")})`;
    }
    if (studioDlPptx) studioDlPptx.classList.add("hidden");
    if (studioDlPdf) studioDlPdf.classList.add("hidden");

    renderTopHotspotBars(tObj);
    renderTable(rackTbody, tObj.rack_points, "Rack");
    renderTable(biasTbody, tObj.bias_points, "Bias");

    requestAnimationFrame(() => {
      if (undChartMode === "map") {
        ensureMap();
        if (undMap) undMap.invalidateSize();
        renderMapForThreshold(tObj, true);
      } else {
        drawSeverityChart();
      }
    });
  }

  // ── Run Analysis API Call ─────────────────────────────────────────────────
  runBtn.addEventListener("click", async () => {
    if (!selectedFile) return;
    clearError();
    runBtn.disabled = true;
    runSpinner.classList.remove("hidden");
    runText.textContent = "Analyzing...";

    const fd = new FormData();
    fd.append("file", selectedFile);
    fd.append("preset", presetSelect.value || "official");
    fd.append("include_route", "true");
    if (labelInput.value.trim()) fd.append("dataset_label", labelInput.value.trim());

    try {
      const resp = await fetch("/api/undulations/analyze", { method: "POST", body: fd });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.detail || "Undulations analysis failed.");

      lastPayload = data;
      activeFileNameEl.textContent = data.source_filename;
      document.getElementById("undDatasetTag").textContent =
        `${data.dataset_label} • ${data.rack_bias_calculated ? "Rack/Bias Auto-Computed" : "Pre-Computed"}`;
      uploadExpanded.classList.add("hidden");
      uploadCollapsed.classList.remove("hidden");

      const st = data.stats;
      document.getElementById("undNavBadgeBands").textContent = `${data.thresholds.length} bands`;
      document.getElementById("undKpiRows").textContent   = st.total_rows.toLocaleString();
      document.getElementById("undKpiGps").textContent    = st.valid_gps_points.toLocaleString();
      document.getElementById("undKpiRack").textContent   = `${st.max_abs_rack_kpa.toFixed(2)} kPa`;
      document.getElementById("undKpiBias").textContent   = `${st.max_abs_bias_kpa.toFixed(2)} kPa`;
      document.getElementById("undKpiSplits").textContent = String(st.session_splits);

      bindLink("undDlAllZip", data.downloads.all_zip_url);
      bindLink("undDlProcessedCsv", data.downloads.processed_csv_url);
      bindLink("undStudioAllZip", data.downloads.all_zip_url);
      bindLink("undStudioProcCsv", data.downloads.processed_csv_url);
      genRepBtn.disabled = false;
      if (studioGenRepBtn) studioGenRepBtn.disabled = false;

      // Populate threshold tabs & map selector
      [rangeTabsEl, exportTabsEl].forEach((wrap) => {
        if (!wrap) return;
        wrap.innerHTML = "";
        (data.thresholds || []).forEach((t) => {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "und-range-tab";
          btn.dataset.tkey = t.key;
          btn.innerHTML = `<span>${esc(t.label)}</span><span class="und-range-count">${t.total_undulations}</span>`;
          btn.addEventListener("click", () => selectThreshold(t.key));
          wrap.appendChild(btn);
        });
      });

      if (mapRangeSelect) {
        mapRangeSelect.innerHTML = "";
        (data.thresholds || []).forEach((t) => {
          const opt = document.createElement("option");
          opt.value = t.key;
          opt.textContent = `${t.label.replace(" (Default)", "")} (${t.total_undulations})`;
          mapRangeSelect.appendChild(opt);
        });
      }

      const defaultTab = (data.thresholds || []).find((t) => t.key === "16_1") || data.thresholds[0];
      if (defaultTab) selectThreshold(defaultTab.key);
    } catch (err) {
      showError(err.message || "Unexpected error during undulations analysis.");
    } finally {
      runBtn.disabled = !selectedFile;
      runSpinner.classList.add("hidden");
      runText.textContent = "Run Undulations Analysis";
    }
  });

  // ── Official PPTX & PDF Report Generation ─────────────────────────────────
  async function generateUndReport() {
    if (!lastPayload || !lastPayload.job_id) return;
    clearError();
    genRepBtn.disabled = true;
    genRepSpinner.classList.remove("hidden");
    genRepText.textContent = "Rendering Satellite Slides...";
    if (studioGenRepBtn) {
      studioGenRepBtn.disabled = true;
      studioGenRepBtn.textContent = "Rendering Satellite Slides...";
    }

    try {
      const resp = await fetch(`/api/undulations/jobs/${encodeURIComponent(lastPayload.job_id)}/generate-report`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ threshold_key: activeKey }),
      });
      const rep = await resp.json();
      if (!resp.ok) throw new Error(rep.detail || "Report generation failed.");

      [dlPptx, studioDlPptx].forEach((a) => {
        if (!a) return;
        a.href = rep.pptx_url;
        a.setAttribute("download", rep.report_pptx);
      });
      [dlPdf, studioDlPdf].forEach((a) => {
        if (!a) return;
        a.href = rep.pdf_url;
        a.setAttribute("download", rep.report_pdf);
      });

      repSlideBadge.textContent = `Report Ready (${rep.slide_count} slides)`;
      repReadyBar.classList.remove("hidden");
      genRepText.textContent = "Regenerate Report";
      if (studioGenRepBtn) studioGenRepBtn.classList.add("hidden");
      if (studioDlPptx) studioDlPptx.classList.remove("hidden");
      if (studioDlPdf) studioDlPdf.classList.remove("hidden");
    } catch (err) {
      showError(err.message || "Failed to generate undulations PPT/PDF report.");
      genRepText.textContent = "Official Report (PPT / PDF)";
      if (studioGenRepBtn) {
        studioGenRepBtn.disabled = false;
        studioGenRepBtn.textContent = "Generate Official Report (PPT & PDF)";
      }
    } finally {
      genRepBtn.disabled = false;
      genRepSpinner.classList.add("hidden");
    }
  }

  genRepBtn.addEventListener("click", generateUndReport);
  if (studioGenRepBtn) studioGenRepBtn.addEventListener("click", generateUndReport);

  if (mapRangeSelect) {
    mapRangeSelect.addEventListener("change", () => {
      if (mapRangeSelect.value) selectThreshold(mapRangeSelect.value);
    });
  }
  if (metricFilter) {
    metricFilter.addEventListener("change", () => {
      if (!lastPayload || !activeKey) return;
      const tObj = lastPayload.thresholds.find((t) => t.key === activeKey);
      if (tObj) renderMapForThreshold(tObj, false);
    });
  }
  if (layerSelect) layerSelect.addEventListener("change", () => setTileLayer(layerSelect.value));
  if (fitBtn) {
    fitBtn.addEventListener("click", () => {
      if (undMap && undBounds) undMap.fitBounds(undBounds, { padding: [30, 30], maxZoom: 18 });
    });
  }
  if (tableSearch) {
    tableSearch.addEventListener("input", () => {
      if (!lastPayload || !activeKey) return;
      const tObj = lastPayload.thresholds.find((t) => t.key === activeKey);
      if (tObj) {
        renderTable(rackTbody, tObj.rack_points, "Rack");
        renderTable(biasTbody, tObj.bias_points, "Bias");
      }
    });
  }

  // ── Rack & Bias Calculator ────────────────────────────────────────────────
  function classifyPressure(absVal) {
    if (absVal < 12.0)  return { text: "Normal (< 12)",    cls: "delta-mint" };
    if (absVal <= 14.0) return { text: "Low (12–14)",      cls: "delta-mint" };
    if (absVal <= 14.5) return { text: "Moderate (> 14)",  cls: "delta-amber" };
    if (absVal <= 16.1) return { text: "Elevated (> 14.5)",cls: "delta-amber" };
    if (absVal <= 17.5) return { text: "High (> 16.1)",    cls: "delta-coral" };
    if (absVal <= 18.9) return { text: "Severe (> 17.5)",  cls: "delta-coral" };
    return { text: "Critical (> 18.9)", cls: "delta-coral" };
  }

  function updateCalculator() {
    if (!calcFR) return;
    const fr = parseFloat(calcFR.value) || 0;
    const fl = parseFloat(calcFL.value) || 0;
    const rr = parseFloat(calcRR.value) || 0;
    const rl = parseFloat(calcRL.value) || 0;
    const rack = ((fr + rl) - (fl + rr)) / 10.0;
    const bias = ((fr + rr) - (fl + rl)) / 10.0;

    calcRackOut.textContent = `${rack >= 0 ? "+" : ""}${rack.toFixed(2)} kPa`;
    calcBiasOut.textContent = `${bias >= 0 ? "+" : ""}${bias.toFixed(2)} kPa`;

    const rTier = classifyPressure(Math.abs(rack));
    const bTier = classifyPressure(Math.abs(bias));
    const peakTier = classifyPressure(Math.max(Math.abs(rack), Math.abs(bias)));

    calcRackBadge.textContent = rTier.text;
    calcRackBadge.className = `delta-pill ${rTier.cls}`;
    calcBiasBadge.textContent = bTier.text;
    calcBiasBadge.className = `delta-pill ${bTier.cls}`;
    calcSevPill.textContent = peakTier.text;
    calcSevPill.className = `delta-pill ${peakTier.cls}`;
  }

  [calcFR, calcFL, calcRR, calcRL].forEach((inp) => {
    if (inp) inp.addEventListener("input", updateCalculator);
  });
  document.querySelectorAll(".und-calc-preset").forEach((btn) => {
    btn.addEventListener("click", () => {
      calcFR.value = btn.dataset.fr;
      calcFL.value = btn.dataset.fl;
      calcRR.value = btn.dataset.rr;
      calcRL.value = btn.dataset.rl;
      updateCalculator();
    });
  });

  window.addEventListener("resize", () => {
    if (activeSuite === "undulations" && undView === "und-overview") {
      if (undChartMode === "bars") drawSeverityChart();
      else if (undMap) undMap.invalidateSize();
    }
  });

  updateCalculator();
})();
