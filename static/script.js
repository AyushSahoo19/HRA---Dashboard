(() => {
  "use strict";

  // =========================================================================
  // DOM References
  // =========================================================================
  const sidebar          = document.getElementById("sidebar");
  const sidebarBackdrop  = document.getElementById("sidebarBackdrop");
  const sidebarOpenBtn   = document.getElementById("sidebarOpenBtn");
  const sidebarCloseBtn  = document.getElementById("sidebarCloseBtn");
  const pageTitle        = document.getElementById("pageTitle");
  const headerDatePill   = document.getElementById("headerDatePill");
  const globalSearch     = document.getElementById("globalSearch");
  const topUploadBtn     = document.getElementById("topUploadBtn");

  const navBadgeTotal    = document.getElementById("navBadgeTotal");
  const navBadgeRed      = document.getElementById("navBadgeRed");

  // Upload
  const uploadExpanded   = document.getElementById("uploadExpanded");
  const uploadCollapsed  = document.getElementById("uploadCollapsed");
  const dropZone         = document.getElementById("dropZone");
  const fileInput        = document.getElementById("fileInput");
  const selectedFileLbl  = document.getElementById("selectedFileLabel");
  const minLengthInput   = document.getElementById("minLengthInput");
  const runBtn           = document.getElementById("runBtn");
  const runBtnText       = document.getElementById("runBtnText");
  const runSpinner       = document.getElementById("runSpinner");
  const activeFileName   = document.getElementById("activeFileName");
  const activeFileMeta   = document.getElementById("activeFileMeta");
  const changeFileBtn    = document.getElementById("changeFileBtn");
  const errorBanner      = document.getElementById("errorBanner");

  // Main Chart Card (Google Map + Capsule Chart)
  const chartSubtitle    = document.getElementById("chartSubtitle");
  const mapControls      = document.getElementById("mapControls");
  const mapLayerSelect   = document.getElementById("mapLayerSelect");
  const kmlFilterSelect  = document.getElementById("kmlFilterSelect");
  const toggleLabels     = document.getElementById("toggleLabels");
  const resetMapFocusBtn = document.getElementById("resetMapFocusBtn");
  const capsuleStage     = document.getElementById("capsuleStage");
  const capsuleCanvas    = document.getElementById("capsuleCanvas");
  const capsuleTooltip   = document.getElementById("capsuleTooltip");
  const capsuleEmptyBadge = document.getElementById("capsuleEmptyBadge");
  const mapStage         = document.getElementById("mapStage");
  const googleKmlMapEl   = document.getElementById("googleKmlMap");
  const mapEmptyBadge    = document.getElementById("mapEmptyBadge");

  // Concentric Ring + Audience Bars
  const ringCanvas       = document.getElementById("ringCanvas");
  const segmentBarsList  = document.getElementById("segmentBarsList");

  // Red Segments Table
  const tableCountChip   = document.getElementById("tableCountChip");
  const segmentsTbody    = document.getElementById("segmentsTbody");
  const emptyTableMsg    = document.getElementById("emptyTableMsg");
  const sortableHeaders  = Array.from(document.querySelectorAll("#segmentsTable th.sortable"));

  // Official Report (PPTX / PDF)
  const genReportBtn       = document.getElementById("genReportBtn");
  const genReportSpinner   = document.getElementById("genReportSpinner");
  const genReportText      = document.getElementById("genReportText");
  const reportReadyBar     = document.getElementById("reportReadyBar");
  const reportSlideBadge   = document.getElementById("reportSlideBadge");
  const studioGenReportBtn = document.getElementById("studioGenReportBtn");
  const studioDlPptx       = document.getElementById("studioDlPptx");
  const studioDlPdf        = document.getElementById("studioDlPdf");

  // Converter
  const convDeg          = document.getElementById("convDeg");
  const convRatio        = document.getElementById("convRatio");
  const convPct          = document.getElementById("convPct");
  const convTierPill     = document.getElementById("convTierPill");

  // =========================================================================
  // Application State
  // =========================================================================
  let selectedFile       = null;
  let hasResult          = false;
  let currentJobId       = null;
  let activeView         = "overview";
  let chartMode          = "map"; // "map" | "capsule"

  let lastMeta           = null;
  let allSegments        = [];
  let trackPreview       = [];
  let markersPreview     = [];
  let kmlSegments        = [];
  let spotlightInterval  = null;
  let sortState          = { key: "sno", dir: "asc" };

  let capsuleColumns     = []; // Hit-test geometry for capsule chart
  let hoveredColIndex    = -1;

  // Leaflet Google Map State
  let leafletMap         = null;
  let activeTileLayer    = null;
  let kmlLinesLayer      = null;
  let kmlPinsLayer       = null;
  let kmlSpotlightLayer  = null;
  let fullRouteBounds    = null;

  // =========================================================================
  // Utilities
  // =========================================================================
  function escapeHtml(val) {
    return String(val ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1048576) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / 1048576).toFixed(2)} MB`;
  }

  function parseNumeric(val) {
    const n = parseFloat(String(val ?? "").replace(/[^\d.-]/g, ""));
    return Number.isFinite(n) ? n : 0;
  }

  function parseRatioDenominator(ratioStr) {
    const parts = String(ratioStr ?? "").split(":");
    if (parts.length === 2) {
      const n = parseFloat(parts[1]);
      if (Number.isFinite(n)) return n;
    }
    return 9999;
  }

  function haversineMeters(lat1, lon1, lat2, lon2) {
    const R = 6371000;
    const toRad = (d) => (d * Math.PI) / 180;
    const dLat = toRad(lat2 - lat1);
    const dLon = toRad(lon2 - lon1);
    const a =
      Math.sin(dLat / 2) ** 2 +
      Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
    return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  }

  function showError(msg) {
    errorBanner.textContent = msg;
    errorBanner.classList.remove("hidden");
  }

  function clearError() {
    errorBanner.textContent = "";
    errorBanner.classList.add("hidden");
  }

  // =========================================================================
  // Sidebar & View Navigation
  // =========================================================================
  const VIEW_TITLES = {
    overview: "Dashboard",
    segments: "Red Segments",
    routemap: "Dashboard",
    exports: "Exports",
    converter: "Gradient Converter",
  };

  function closeMobileSidebar() {
    sidebar.classList.remove("is-open");
    sidebarBackdrop.classList.add("hidden");
  }

  function setChartMode(mode) {
    chartMode = mode;
    document.querySelectorAll(".seg-btn").forEach((btn) => {
      const active = btn.dataset.chartMode === mode;
      btn.classList.toggle("is-active", active);
      btn.setAttribute("aria-selected", String(active));
    });

    if (mode === "capsule") {
      capsuleStage.classList.remove("hidden");
      mapStage.classList.add("hidden");
      mapControls.classList.add("hidden");
      chartSubtitle.textContent = hasResult ? "Shift timeline gradient profile" : "Shift gradient profile";
      requestAnimationFrame(drawCapsuleChart);
    } else {
      capsuleStage.classList.add("hidden");
      mapStage.classList.remove("hidden");
      mapControls.classList.remove("hidden");
      chartSubtitle.textContent = hasResult ? "Live KML paths & S1–S2 pins on Google Maps" : "Google Satellite KML viewer";
      requestAnimationFrame(() => {
        ensureGoogleMap();
        if (leafletMap) leafletMap.invalidateSize();
        renderKmlOnGoogleMap(false);
      });
    }
  }

  function openUploadPanel(focusBrowse = false) {
    switchView("overview");
    uploadExpanded.classList.remove("hidden");
    uploadCollapsed.classList.add("hidden");
    if (focusBrowse) {
      dropZone.focus();
    }
  }

  function switchView(target) {
    closeMobileSidebar();

    if (target === "upload") {
      openUploadPanel(true);
      return;
    }

    if (target === "routemap") {
      activeView = "overview";
      showViewPane("overview");
      setActiveNav("routemap");
      pageTitle.textContent = VIEW_TITLES.routemap;
      setChartMode("map");
      return;
    }

    activeView = target;
    showViewPane(target);
    setActiveNav(target);
    pageTitle.textContent = VIEW_TITLES[target] || "Dashboard";

    if (target === "overview") {
      requestAnimationFrame(() => {
        if (chartMode === "capsule") drawCapsuleChart();
        else {
          ensureGoogleMap();
          if (leafletMap) leafletMap.invalidateSize();
        }
        drawConcentricRings();
      });
    }
    window.dispatchEvent(new CustomEvent("hrg:view-changed", { detail: { view: target } }));
  }

  function showViewPane(viewKey) {
    document.querySelectorAll(".view-pane").forEach((pane) => {
      pane.classList.toggle("is-active", pane.id === `view-${viewKey}`);
    });
  }

  function setActiveNav(navKey) {
    document.querySelectorAll(".nav-subitem, .nav-item").forEach((el) => {
      el.classList.toggle("is-active", el.dataset.nav === navKey);
    });
  }

  document.querySelectorAll("[data-nav]").forEach((el) => {
    el.addEventListener("click", (e) => {
      e.preventDefault();
      switchView(el.dataset.nav);
    });
  });

  document.querySelectorAll('[data-action="open-upload"]').forEach((el) => {
    el.addEventListener("click", () => {
      closeMobileSidebar();
      openUploadPanel(true);
    });
  });

  topUploadBtn.addEventListener("click", () => openUploadPanel(true));

  sidebarOpenBtn.addEventListener("click", () => {
    sidebar.classList.add("is-open");
    sidebarBackdrop.classList.remove("hidden");
  });
  sidebarCloseBtn.addEventListener("click", closeMobileSidebar);
  sidebarBackdrop.addEventListener("click", closeMobileSidebar);

  document.querySelectorAll(".seg-btn").forEach((btn) => {
    btn.addEventListener("click", () => setChartMode(btn.dataset.chartMode));
  });

  // Top-right Search wired to Red Segments table (and switches view if typing)
  globalSearch.addEventListener("input", () => {
    applyTableFilterAndSort();
    if (globalSearch.value.trim().length > 0 && activeView !== "segments" && hasResult) {
      switchView("segments");
    }
  });

  // =========================================================================
  // Upload & /api/process
  // =========================================================================
  function setSelectedFile(file) {
    clearError();
    if (!file) {
      selectedFile = null;
      selectedFileLbl.textContent = "No file selected";
      runBtn.disabled = true;
      return;
    }
    const ext = file.name.split(".").pop().toLowerCase();
    if (!["csv", "xlsx", "xls"].includes(ext)) {
      showError("Unsupported file type. Upload a .csv, .xlsx, or .xls file.");
      return;
    }
    selectedFile = file;
    selectedFileLbl.textContent = `${file.name} (${formatBytes(file.size)})`;
    runBtn.disabled = false;
  }

  dropZone.addEventListener("click", () => fileInput.click());
  dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files.length > 0) setSelectedFile(fileInput.files[0]);
  });

  ["dragenter", "dragover"].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.add("drag-over");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.remove("drag-over");
    });
  });
  dropZone.addEventListener("drop", (e) => {
    if (e.dataTransfer.files.length > 0) setSelectedFile(e.dataTransfer.files[0]);
  });

  changeFileBtn.addEventListener("click", () => {
    uploadExpanded.classList.remove("hidden");
    uploadCollapsed.classList.add("hidden");
  });

  function bindDownload(anchorIds, jobId, filename, labelIds = []) {
    const href = `/download/${encodeURIComponent(jobId)}/${encodeURIComponent(filename)}`;
    anchorIds.forEach((id) => {
      const a = document.getElementById(id);
      if (!a) return;
      a.href = href;
      a.setAttribute("download", filename);
      a.classList.remove("is-disabled");
      a.removeAttribute("aria-disabled");
    });
    labelIds.forEach((id) => {
      const el = document.getElementById(id);
      if (el) el.textContent = filename;
    });
  }

  runBtn.addEventListener("click", async () => {
    if (!selectedFile) return;
    clearError();

    runBtn.disabled = true;
    runSpinner.classList.remove("hidden");
    runBtnText.textContent = "Analyzing...";

    const formData = new FormData();
    formData.append("file", selectedFile);
    formData.append("min_length", minLengthInput.value || "24");

    try {
      const resp = await fetch("/api/process", { method: "POST", body: formData });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Failed to process telemetry file.");

      const { job_id, filename, meta, files, segments, track_preview, markers_preview, kml_segments } = data;
      hasResult = true;
      currentJobId = job_id;
      lastMeta = meta;
      allSegments = segments || [];
      trackPreview = track_preview || [];
      markersPreview = markers_preview || [];
      kmlSegments = kml_segments || [];
      spotlightInterval = null;
      sortState = { key: "sno", dir: "asc" };

      // Reset & enable Official Report (PPT / PDF) buttons for this new job
      if (genReportBtn) {
        genReportBtn.disabled = false;
        genReportText.textContent = "Official Report (PPT / PDF)";
      }
      if (reportReadyBar) reportReadyBar.classList.add("hidden");
      if (studioGenReportBtn) {
        studioGenReportBtn.disabled = false;
        studioGenReportBtn.textContent = "Generate Official Report (PPT & PDF)";
        studioGenReportBtn.classList.remove("hidden");
      }
      if (studioDlPptx) studioDlPptx.classList.add("hidden");
      if (studioDlPdf) studioDlPdf.classList.add("hidden");

      // Collapse upload bar into clean 1-line status
      activeFileName.textContent = filename;
      activeFileMeta.textContent = `${meta.date_str} • ${meta.shift}`;
      uploadExpanded.classList.add("hidden");
      uploadCollapsed.classList.remove("hidden");

      // Header date pill & sidebar counts
      headerDatePill.textContent = meta.date_str;
      headerDatePill.classList.remove("hidden");
      navBadgeTotal.textContent = meta.total_color_segments.toLocaleString();
      navBadgeRed.textContent = String(meta.steep_red_count);

      // 5-Column KPI Strip
      const totalPts = Math.max(1, (meta.green_pts || 0) + (meta.yellow_pts || 0) + (meta.red_pts || 0));
      const safePct = ((meta.green_pts || 0) / totalPts) * 100;

      document.getElementById("kpiMinLen").textContent = meta.min_red_length_m;
      document.getElementById("kpiRedCount").textContent = meta.steep_red_count.toLocaleString();
      document.getElementById("kpiRedDist").textContent = `${Math.round(meta.total_steep_red_dist).toLocaleString()} m`;
      document.getElementById("kpiRedDistPill").textContent = `${meta.steep_red_count} stretches`;
      document.getElementById("kpiSafePct").textContent = `${safePct.toFixed(1)} %`;
      document.getElementById("kpiPoints").textContent = meta.valid_points.toLocaleString();
      document.getElementById("kpiShiftPill").textContent = meta.shift;
      document.getElementById("kpiSteepest").textContent = meta.steep_red_count > 0 ? meta.steepest_ratio : "None";
      document.getElementById("kpiSteepestDeg").textContent = meta.steep_red_count > 0 ? `${meta.max_steep_deg}°` : "0°";

      // Bind all 3 Primary Downloads + ZIP & XLSX (both Overview and Exports Studio)
      bindDownload(["dlCsv", "studioDlCsv"], job_id, files.steep_red_csv, ["nameCsv", "studioNameCsv"]);
      bindDownload(["dlMarkedKml", "studioDlMarkedKml"], job_id, files.steep_red_marked_kml, ["nameMarkedKml", "studioNameMarkedKml"]);
      bindDownload(["dlCodedKml", "studioDlCodedKml"], job_id, files.color_coded_kml, ["nameCodedKml", "studioNameCodedKml"]);
      bindDownload(["dlZip", "studioDlZip"], job_id, files.bundle_zip);
      bindDownload(["dlXlsx", "studioDlXlsx"], job_id, files.steep_red_xlsx);

      // Update Visualizations & Lists
      capsuleEmptyBadge.classList.add("hidden");
      if (mapEmptyBadge) mapEmptyBadge.classList.add("hidden");
      chartSubtitle.textContent =
        chartMode === "capsule" ? "Shift timeline gradient profile" : "Live KML paths & S1–S2 pins on Google Maps";

      renderAudienceBars();
      applyTableFilterAndSort();

      requestAnimationFrame(() => {
        drawConcentricRings();
        if (chartMode === "capsule") {
          drawCapsuleChart();
        } else {
          ensureGoogleMap();
          if (leafletMap) leafletMap.invalidateSize();
          renderKmlOnGoogleMap(true);
        }
      });
    } catch (err) {
      showError(err.message || "Unexpected error processing file.");
    } finally {
      runBtn.disabled = !selectedFile;
      runSpinner.classList.add("hidden");
      runBtnText.textContent = "Run Analysis";
    }
  });

  // =========================================================================
  // Official Phased Report Generation (PPTX & PDF)
  // =========================================================================
  async function handleGenerateOfficialReport() {
    if (!currentJobId) return;
    clearError();

    if (genReportBtn) {
      genReportBtn.disabled = true;
      genReportSpinner.classList.remove("hidden");
      genReportText.textContent = "Rendering Satellite Slides...";
    }
    if (studioGenReportBtn) {
      studioGenReportBtn.disabled = true;
      studioGenReportBtn.textContent = "Rendering Satellite Slides...";
    }

    try {
      const resp = await fetch(`/api/generate-report/${encodeURIComponent(currentJobId)}`, {
        method: "POST",
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Failed to generate official report.");

      bindDownload(["dlPptx", "studioDlPptx"], currentJobId, data.report_pptx);
      bindDownload(["dlPdf", "studioDlPdf"], currentJobId, data.report_pdf);

      if (reportSlideBadge) {
        reportSlideBadge.textContent = `Report Ready (${data.slide_count} slides)`;
      }
      if (reportReadyBar) reportReadyBar.classList.remove("hidden");
      if (genReportText) genReportText.textContent = "Regenerate Report";
      if (studioGenReportBtn) studioGenReportBtn.classList.add("hidden");
      if (studioDlPptx) studioDlPptx.classList.remove("hidden");
      if (studioDlPdf) studioDlPdf.classList.remove("hidden");
    } catch (err) {
      showError(err.message || "Official report generation failed.");
      if (genReportText) genReportText.textContent = "Official Report (PPT / PDF)";
      if (studioGenReportBtn) {
        studioGenReportBtn.disabled = false;
        studioGenReportBtn.textContent = "Generate Official Report (PPT & PDF)";
      }
    } finally {
      if (genReportBtn) genReportBtn.disabled = false;
      if (genReportSpinner) genReportSpinner.classList.add("hidden");
    }
  }

  if (genReportBtn) genReportBtn.addEventListener("click", handleGenerateOfficialReport);
  if (studioGenReportBtn) studioGenReportBtn.addEventListener("click", handleGenerateOfficialReport);

  // =========================================================================
  // Capsule Bar Chart (HTML5 Canvas — Reference Signature)
  // =========================================================================
  function buildCapsuleBins() {
    const binCount = 30;
    if (!trackPreview || trackPreview.length < 2) {
      // Soft ghost placeholder profile so the chart looks clean before upload
      const demo = [
        [34, 18, 8], [46, 20, 9], [58, 22, 10], [48, 26, 11], [50, 18, 9],
        [44, 24, 10], [40, 22, 9], [36, 20, 8], [30, 22, 8], [34, 18, 9],
        [36, 26, 10], [28, 28, 9], [22, 26, 11], [28, 22, 8], [32, 16, 6],
        [26, 22, 9], [30, 26, 11], [24, 24, 9], [46, 16, 8], [42, 28, 10],
        [38, 22, 9], [46, 18, 10], [36, 26, 9], [30, 24, 8], [42, 16, 7],
        [34, 18, 8], [26, 20, 7], [38, 18, 8], [44, 22, 9], [40, 26, 10],
      ];
      return demo.map(([g, y, r], i) => ({
        label: `T${i + 1}`,
        green: g,
        yellow: y,
        red: r,
        total: g + y + r,
        maxGrad: 0,
        isPlaceholder: true,
      }));
    }

    const bins = [];
    const n = trackPreview.length;
    for (let b = 0; b < binCount; b++) {
      const start = Math.floor((b * n) / binCount);
      const end = Math.max(start + 1, Math.floor(((b + 1) * n) / binCount));
      let g = 0, y = 0, r = 0, maxGrad = 0;
      for (let i = start; i < end && i < n; i++) {
        const pt = trackPreview[i];
        if (pt.color === "Green") g++;
        else if (pt.color === "Yellow") y++;
        else r++;
        const ag = Math.abs(Number(pt.grad) || 0);
        if (ag > maxGrad) maxGrad = ag;
      }
      const pctLabel = `${Math.round(((b + 0.5) / binCount) * 100)}%`;
      bins.push({
        label: pctLabel,
        green: g,
        yellow: y,
        red: r,
        total: g + y + r,
        maxGrad,
        isPlaceholder: false,
      });
    }
    return bins;
  }

  function drawRoundedCapsule(ctx, x, y, w, h, color) {
    if (h <= 1) return;
    const r = Math.min(w / 2, h / 2);
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.roundRect(x, y, w, h, r);
    ctx.fill();
  }

  function drawCapsuleChart() {
    if (!capsuleCanvas || !capsuleStage || capsuleStage.classList.contains("hidden")) return;

    const rect = capsuleStage.getBoundingClientRect();
    const width = Math.max(300, Math.floor(rect.width));
    const height = Math.max(240, Math.floor(rect.height));
    const dpr = window.devicePixelRatio || 1;

    capsuleCanvas.width = Math.floor(width * dpr);
    capsuleCanvas.height = Math.floor(height * dpr);
    capsuleCanvas.style.width = `${width}px`;
    capsuleCanvas.style.height = `${height}px`;

    const ctx = capsuleCanvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, width, height);

    const bins = buildCapsuleBins();
    const maxVal = Math.max(10, ...bins.map((b) => b.total));
    const niceMax = Math.ceil(maxVal / 10) * 10;

    const padLeft = 42;
    const padRight = 14;
    const padTop = 20;
    const padBottom = 28;
    const plotW = width - padLeft - padRight;
    const plotH = height - padTop - padBottom;

    // Y-axis numeric labels
    ctx.fillStyle = "#94A3B8";
    ctx.font = '500 11px "Plus Jakarta Sans", sans-serif';
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";
    const yTicks = 5;
    for (let t = 0; t <= yTicks; t++) {
      const val = Math.round((niceMax * t) / yTicks);
      const y = padTop + plotH - (plotH * t) / yTicks;
      ctx.fillText(String(val), padLeft - 10, y);
    }

    // Vertical light-gray gridlines & capsule bars
    const colStep = plotW / bins.length;
    const barW = Math.max(5, Math.min(8, colStep * 0.34));
    const gap = 4;
    capsuleColumns = [];

    bins.forEach((bin, i) => {
      const cx = padLeft + colStep * (i + 0.5);
      const bx = cx - barW / 2;
      const isHovered = !bin.isPlaceholder && i === hoveredColIndex;

      // Subtle vertical track line (exact reference detail)
      ctx.strokeStyle = isHovered ? "#DCE4F0" : "#F1F5F9";
      ctx.lineWidth = isHovered ? 2 : 1;
      ctx.beginPath();
      ctx.moveTo(cx, padTop);
      ctx.lineTo(cx, padTop + plotH);
      ctx.stroke();

      // Stacked segmented vertical capsules: bottom Coral/Green, middle Sky/Amber, top Violet/Red
      const totalH = (bin.total / niceMax) * (plotH - 12);
      const gH = bin.total > 0 ? (bin.green / bin.total) * totalH : 0;
      const yH = bin.total > 0 ? (bin.yellow / bin.total) * totalH : 0;
      const rH = bin.total > 0 ? (bin.red / bin.total) * totalH : 0;

      const alpha = bin.isPlaceholder ? 0.24 : 1;
      ctx.save();
      ctx.globalAlpha = alpha;

      let curBottom = padTop + plotH;
      if (gH > 2) {
        const segH = Math.max(4, gH - (yH > 2 || rH > 2 ? gap / 2 : 0));
        drawRoundedCapsule(ctx, bx, curBottom - segH, barW, segH, "#F08A6C");
        curBottom -= segH + gap;
      }
      if (yH > 2) {
        const segH = Math.max(4, yH - (rH > 2 ? gap / 2 : 0));
        drawRoundedCapsule(ctx, bx, curBottom - segH, barW, segH, "#1DA1F2");
        curBottom -= segH + gap;
      }
      if (rH > 2) {
        const segH = Math.max(5, rH);
        drawRoundedCapsule(ctx, bx, curBottom - segH, barW, segH, "#9B6BFF");
        curBottom -= segH;
      }
      ctx.restore();

      capsuleColumns.push({
        cx,
        topY: Math.max(padTop + 14, curBottom),
        bin,
      });

      // Sparse X-axis labels
      if (i % 5 === 0) {
        ctx.fillStyle = "#94A3B8";
        ctx.font = '500 11px "Plus Jakarta Sans", sans-serif';
        ctx.textAlign = "center";
        ctx.textBaseline = "top";
        ctx.fillText(bin.label, cx, padTop + plotH + 9);
      }
    });
  }

  capsuleCanvas.addEventListener("mousemove", (e) => {
    if (!hasResult || !capsuleColumns.length) {
      capsuleTooltip.classList.add("hidden");
      return;
    }
    const rect = capsuleCanvas.getBoundingClientRect();
    const mx = e.clientX - rect.left;

    let closestIdx = -1;
    let bestDx = 22;
    capsuleColumns.forEach((col, idx) => {
      const dx = Math.abs(col.cx - mx);
      if (dx < bestDx) {
        bestDx = dx;
        closestIdx = idx;
      }
    });

    if (closestIdx === -1) {
      if (hoveredColIndex !== -1) {
        hoveredColIndex = -1;
        drawCapsuleChart();
      }
      capsuleTooltip.classList.add("hidden");
      return;
    }

    if (hoveredColIndex !== closestIdx) {
      hoveredColIndex = closestIdx;
      drawCapsuleChart();
    }

    const col = capsuleColumns[closestIdx];
    const b = col.bin;
    capsuleTooltip.innerHTML = `
      <strong>${b.maxGrad.toFixed(1)}&deg; peak</strong>
      <span>G ${b.green} &bull; Y ${b.yellow} &bull; R ${b.red} (${b.label})</span>
    `;
    const clampedX = Math.max(66, Math.min(rect.width - 66, col.cx));
    const clampedY = Math.max(46, col.topY - 10);
    capsuleTooltip.style.left = `${clampedX}px`;
    capsuleTooltip.style.top = `${clampedY}px`;
    capsuleTooltip.classList.remove("hidden");
  });

  capsuleCanvas.addEventListener("mouseleave", () => {
    hoveredColIndex = -1;
    capsuleTooltip.classList.add("hidden");
    drawCapsuleChart();
  });

  // =========================================================================
  // Interactive Google Map (Leaflet + Google Satellite/Terrain/Road + KML)
  // =========================================================================
  const GOOGLE_TILE_URLS = {
    hybrid:    "https://mt1.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
    satellite: "https://mt1.google.com/vt/lyrs=s&x={x}&y={y}&z={z}",
    terrain:   "https://mt1.google.com/vt/lyrs=p&x={x}&y={y}&z={z}",
    roadmap:   "https://mt1.google.com/vt/lyrs=m&x={x}&y={y}&z={z}",
  };

  function setGoogleTileLayer(layerKey) {
    if (!leafletMap || typeof L === "undefined") return;
    if (activeTileLayer) {
      leafletMap.removeLayer(activeTileLayer);
    }
    const url = GOOGLE_TILE_URLS[layerKey] || GOOGLE_TILE_URLS.hybrid;
    activeTileLayer = L.tileLayer(url, {
      maxZoom: 21,
      subdomains: ["mt0", "mt1", "mt2", "mt3"],
      attribution: "&copy; Google Maps",
    }).addTo(leafletMap);
  }

  function ensureGoogleMap() {
    if (leafletMap || !googleKmlMapEl || typeof L === "undefined") return;
    leafletMap = L.map(googleKmlMapEl, {
      center: [22.0093, 85.4324], // Default Joda East Mine center
      zoom: 14,
      zoomControl: true,
    });
    setGoogleTileLayer(mapLayerSelect ? mapLayerSelect.value : "hybrid");
    kmlLinesLayer = L.layerGroup().addTo(leafletMap);
    kmlSpotlightLayer = L.layerGroup().addTo(leafletMap);
    kmlPinsLayer = L.layerGroup().addTo(leafletMap);
  }

  function renderKmlOnGoogleMap(shouldFitBounds = false) {
    ensureGoogleMap();
    if (!leafletMap || typeof L === "undefined") return;

    kmlLinesLayer.clearLayers();
    kmlSpotlightLayer.clearLayers();
    kmlPinsLayer.clearLayers();

    if (!kmlSegments.length && !trackPreview.length) {
      if (mapEmptyBadge) mapEmptyBadge.classList.remove("hidden");
      return;
    }
    if (mapEmptyBadge) mapEmptyBadge.classList.add("hidden");

    const filterMode = kmlFilterSelect ? kmlFilterSelect.value : "full";
    const showPins = toggleLabels ? toggleLabels.checked : true;
    const colorMap = { Green: "#22C55E", Yellow: "#FACC15", Red: "#EF4444" };
    const allLatLngs = [];

    // 1. Plot KML Color-Coded Polylines
    kmlSegments.forEach((seg) => {
      if (filterMode === "red24" && !seg.is_red_24m) return;
      if (!seg.coords || seg.coords.length < 2) return;

      const isRed24 = Boolean(seg.is_red_24m);
      const poly = L.polyline(seg.coords, {
        color: colorMap[seg.color] || "#22C55E",
        weight: isRed24 ? 5.5 : 3.4,
        opacity: isRed24 ? 0.98 : 0.88,
        lineJoin: "round",
        lineCap: "round",
      });

      if (isRed24) {
        poly.bindPopup(
          `<div class="kml-popup-title">${escapeHtml(seg.interval)} &bull; ${escapeHtml(seg.grad_ratio)}</div>` +
          `<div class="kml-popup-meta">Distance: <strong>${Number(seg.distance_m).toFixed(2)} m</strong><br/>` +
          `Gradient: <strong>${seg.grad_deg}&deg;</strong><br/>` +
          `Time: ${escapeHtml(seg.start_time)} – ${escapeHtml(seg.end_time)}</div>`
        );
      }

      poly.addTo(kmlLinesLayer);
      seg.coords.forEach((pt) => allLatLngs.push(pt));
    });

    // 2. Plot S1, S2, S3, S4... Endpoint Pins for Steep Red >= 24m
    let spotMarkerObj = null;
    (markersPreview || []).forEach((m) => {
      const isSpot = spotlightInterval && spotlightInterval === m.interval;
      if (isSpot) spotMarkerObj = m;

      if (isSpot && m.coords && m.coords.length >= 2) {
        L.polyline(m.coords, {
          color: "#0A84FF",
          weight: 10,
          opacity: 0.45,
        }).addTo(kmlSpotlightLayer);
      }

      if (showPins || isSpot) {
        const popupHtml =
          `<div class="kml-popup-title">${escapeHtml(m.interval)} &bull; ${escapeHtml(m.grad_ratio)}</div>` +
          `<div class="kml-popup-meta">Distance: <strong>${Number(m.distance_m).toFixed(2)} m</strong> (${m.grad_deg}&deg;)<br/>` +
          `Time: ${escapeHtml(m.start_time || "")} – ${escapeHtml(m.end_time || "")}</div>`;

        [
          { lat: m.start_lat, lon: m.start_lon, pin: m.start_marker },
          { lat: m.end_lat,   lon: m.end_lon,   pin: m.end_marker },
        ].forEach(({ lat, lon, pin }) => {
          const icon = L.divIcon({
            className: "kml-pin-icon",
            html: `<div class="kml-pin-chip${isSpot ? " is-spot" : ""}">${escapeHtml(pin)}</div>`,
            iconSize: [0, 0],
          });
          const marker = L.marker([lat, lon], { icon }).bindPopup(popupHtml);
          marker.addTo(kmlPinsLayer);
          if (isSpot && pin === m.start_marker) {
            setTimeout(() => marker.openPopup(), 220);
          }
        });
      }
    });

    if (allLatLngs.length >= 2) {
      fullRouteBounds = L.latLngBounds(allLatLngs);
      if (spotMarkerObj && spotMarkerObj.coords && spotMarkerObj.coords.length >= 2) {
        leafletMap.fitBounds(L.latLngBounds(spotMarkerObj.coords), { padding: [60, 60], maxZoom: 19 });
      } else if (shouldFitBounds) {
        leafletMap.fitBounds(fullRouteBounds, { padding: [32, 32], maxZoom: 18 });
      }
    }
  }

  function drawRouteCanvas() {
    renderKmlOnGoogleMap(false);
  }

  if (mapLayerSelect) {
    mapLayerSelect.addEventListener("change", () => setGoogleTileLayer(mapLayerSelect.value));
  }
  if (kmlFilterSelect) {
    kmlFilterSelect.addEventListener("change", () => renderKmlOnGoogleMap(true));
  }
  if (toggleLabels) {
    toggleLabels.addEventListener("change", () => renderKmlOnGoogleMap(false));
  }
  if (resetMapFocusBtn) {
    resetMapFocusBtn.addEventListener("click", () => {
      spotlightInterval = null;
      applyTableFilterAndSort();
      renderKmlOnGoogleMap(true);
    });
  }

  // =========================================================================
  // Concentric Radial Ring Chart ("Gradient Breakdown")
  // =========================================================================
  function drawConcentricRings() {
    if (!ringCanvas) return;
    const size = 168;
    const dpr = window.devicePixelRatio || 1;
    ringCanvas.width = size * dpr;
    ringCanvas.height = size * dpr;
    ringCanvas.style.width = `${size}px`;
    ringCanvas.style.height = `${size}px`;

    const ctx = ringCanvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, size, size);

    let gPct = 0.72, yPct = 0.18, rPct = 0.10;
    let isPlaceholder = true;

    if (lastMeta) {
      const g = lastMeta.green_pts || 0;
      const y = lastMeta.yellow_pts || 0;
      const r = lastMeta.red_pts || 0;
      const tot = Math.max(1, g + y + r);
      gPct = g / tot;
      yPct = y / tot;
      rPct = r / tot;
      isPlaceholder = false;

      document.getElementById("ringPctGreen").textContent = `${(gPct * 100).toFixed(1)}%`;
      document.getElementById("ringPctYellow").textContent = `${(yPct * 100).toFixed(1)}%`;
      document.getElementById("ringPctRed").textContent = `${(rPct * 100).toFixed(1)}%`;
    }

    const cx = size / 2;
    const cy = size / 2;
    const rings = [
      { radius: 68, pct: gPct, color: "#22C55E" },
      { radius: 52, pct: yPct, color: "#F59E0B" },
      { radius: 36, pct: rPct, color: "#F0715E" },
    ];

    ctx.lineCap = "round";
    rings.forEach((ring) => {
      // Background track
      ctx.strokeStyle = "#F1F5F9";
      ctx.lineWidth = 7;
      ctx.beginPath();
      ctx.arc(cx, cy, ring.radius, 0, Math.PI * 2);
      ctx.stroke();

      // Active arc
      const sweep = Math.max(0.06, ring.pct) * Math.PI * 2;
      ctx.save();
      ctx.globalAlpha = isPlaceholder ? 0.25 : 1;
      ctx.strokeStyle = ring.color;
      ctx.lineWidth = 7;
      ctx.beginPath();
      ctx.arc(cx, cy, ring.radius, -Math.PI / 2, -Math.PI / 2 + sweep);
      ctx.stroke();
      ctx.restore();
    });
  }

  // =========================================================================
  // Bottom Right Card: Steep Red Segments Horizontal Bars
  // =========================================================================
  function renderAudienceBars() {
    if (!allSegments.length) {
      segmentBarsList.innerHTML = `<div class="empty-inline">No Steep Red segments found.</div>`;
      return;
    }

    const top = [...allSegments]
      .sort((a, b) => (Number(b["Distance (m)"]) || 0) - (Number(a["Distance (m)"]) || 0))
      .slice(0, 6);
    const maxDist = Math.max(1, ...top.map((s) => Number(s["Distance (m)"]) || 0));

    segmentBarsList.innerHTML = "";
    top.forEach((seg) => {
      const dist = Number(seg["Distance (m)"]) || 0;
      const pct = Math.max(8, Math.round((dist / maxDist) * 100));
      const interval = seg["Segment Interval"];
      const ratio = seg["Gradient (Ratio)"];

      const row = document.createElement("div");
      row.className = "seg-bar-row";
      row.innerHTML = `
        <span class="seg-bar-label">${escapeHtml(interval)}</span>
        <div class="seg-bar-track"><div class="seg-bar-fill" style="width:${pct}%"></div></div>
        <span class="seg-bar-meta">${dist.toFixed(0)}m &bull; ${escapeHtml(ratio)}</span>
      `;
      row.addEventListener("click", () => {
        spotlightInterval = interval;
        setChartMode("map");
      });
      segmentBarsList.appendChild(row);
    });
  }

  // =========================================================================
  // Red Segments Sortable Table + Copy Coords
  // =========================================================================
  function getSortedRows(rows) {
    const { key, dir } = sortState;
    const mult = dir === "asc" ? 1 : -1;
    return [...rows].sort((a, b) => {
      let va, vb;
      switch (key) {
        case "distance": va = Number(a["Distance (m)"]) || 0; vb = Number(b["Distance (m)"]) || 0; break;
        case "ratio":    va = parseRatioDenominator(a["Gradient (Ratio)"]); vb = parseRatioDenominator(b["Gradient (Ratio)"]); break;
        case "degree":   va = parseNumeric(a["Gradient (Degree)"]); vb = parseNumeric(b["Gradient (Degree)"]); break;
        case "percent":  va = parseNumeric(a["Gradient (%)"]); vb = parseNumeric(b["Gradient (%)"]); break;
        default:         va = Number(a["S.No."]) || 0; vb = Number(b["S.No."]) || 0; break;
      }
      return (va - vb) * mult;
    });
  }

  function updateSortIndicators() {
    sortableHeaders.forEach((th) => {
      const ind = th.querySelector(".sort-ind");
      if (!ind) return;
      ind.textContent = th.dataset.sort === sortState.key ? (sortState.dir === "asc" ? "▲" : "▼") : "";
    });
  }

  async function copyText(text, btn) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
      }
      const prev = btn.textContent;
      btn.textContent = "Copied";
      btn.classList.add("is-copied");
      setTimeout(() => {
        btn.textContent = prev;
        btn.classList.remove("is-copied");
      }, 1400);
    } catch {
      // Ignore clipboard error
    }
  }

  function applyTableFilterAndSort() {
    const q = globalSearch.value.trim().toLowerCase();
    const filtered = q
      ? allSegments.filter((r) => Object.values(r).some((v) => String(v).toLowerCase().includes(q)))
      : allSegments;

    const sorted = getSortedRows(filtered);
    updateSortIndicators();

    tableCountChip.textContent = `${sorted.length} segment${sorted.length === 1 ? "" : "s"}`;
    segmentsTbody.innerHTML = "";

    if (!sorted.length) {
      emptyTableMsg.classList.remove("hidden");
      emptyTableMsg.textContent = hasResult
        ? "No segments match your search."
        : "Upload a telemetry file to list Steep Red (≥ 24 m) segments.";
      return;
    }
    emptyTableMsg.classList.add("hidden");

    const frag = document.createDocumentFragment();
    sorted.forEach((r) => {
      const interval = r["Segment Interval"];
      const startCoords = r["Start Coordinates (Lat, Lon)"];
      const endCoords = r["End Coordinates (Lat, Lon)"];
      const startT = String(r["Start Time"] || "").split(" ").pop();
      const endT = String(r["End Time"] || "").split(" ").pop();

      const tr = document.createElement("tr");
      if (spotlightInterval && spotlightInterval === interval) tr.classList.add("is-spotlight");

      tr.innerHTML = `
        <td>${escapeHtml(r["S.No."])}</td>
        <td><span class="interval-chip">${escapeHtml(interval)}</span></td>
        <td><strong>${Number(r["Distance (m)"]).toFixed(1)}</strong></td>
        <td><strong>${escapeHtml(r["Gradient (Ratio)"])}</strong></td>
        <td>${escapeHtml(r["Gradient (Degree)"])}</td>
        <td>${escapeHtml(r["Gradient (%)"])}</td>
        <td>${escapeHtml(startT)} – ${escapeHtml(endT)}</td>
        <td>${escapeHtml(startCoords)}</td>
        <td>${escapeHtml(endCoords)}</td>
        <td><button type="button" class="copy-btn">Copy</button></td>
      `;

      tr.addEventListener("click", (e) => {
        if (e.target.closest(".copy-btn")) return;
        spotlightInterval = interval;
        switchView("routemap");
      });

      const copyBtn = tr.querySelector(".copy-btn");
      copyBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        copyText(`${interval} | Start: ${startCoords} | End: ${endCoords}`, copyBtn);
      });

      frag.appendChild(tr);
    });
    segmentsTbody.appendChild(frag);
  }

  sortableHeaders.forEach((th) => {
    th.addEventListener("click", () => {
      const key = th.dataset.sort;
      if (sortState.key === key) {
        sortState.dir = sortState.dir === "asc" ? "desc" : "asc";
      } else {
        sortState = { key, dir: key === "sno" || key === "ratio" ? "asc" : "desc" };
      }
      applyTableFilterAndSort();
    });
  });

  // =========================================================================
  // Minimal Gradient Converter
  // =========================================================================
  function updateConverterTier(deg) {
    const d = Math.max(0, Math.min(45, deg));
    convTierPill.className = "pill";
    if (d > 5.71) {
      convTierPill.classList.add("pill-red");
      convTierPill.textContent = "Steep Red";
    } else if (d >= 3.58) {
      convTierPill.classList.add("pill-amber");
      convTierPill.textContent = "Caution Yellow";
    } else {
      convTierPill.classList.add("pill-green");
      convTierPill.textContent = "Safe Green";
    }
  }

  function syncFromDeg(deg) {
    const d = Math.max(0, Math.min(45, deg));
    const tanV = Math.tan((d * Math.PI) / 180);
    convPct.value = (tanV * 100).toFixed(2);
    convRatio.value = tanV > 1e-6 ? (1 / tanV).toFixed(2) : "999.00";
    updateConverterTier(d);
  }

  function syncFromRatio(ratio) {
    const r = Math.max(0.5, ratio);
    const rad = Math.atan(1 / r);
    const d = (rad * 180) / Math.PI;
    convDeg.value = d.toFixed(2);
    convPct.value = (100 / r).toFixed(2);
    updateConverterTier(d);
  }

  function syncFromPct(pct) {
    const p = Math.max(0, Math.min(100, pct));
    const rad = Math.atan(p / 100);
    const d = (rad * 180) / Math.PI;
    convDeg.value = d.toFixed(2);
    convRatio.value = p > 1e-4 ? (100 / p).toFixed(2) : "999.00";
    updateConverterTier(d);
  }

  convDeg.addEventListener("input", () => {
    const v = parseFloat(convDeg.value);
    if (Number.isFinite(v)) syncFromDeg(v);
  });
  convRatio.addEventListener("input", () => {
    const v = parseFloat(convRatio.value);
    if (Number.isFinite(v) && v > 0) syncFromRatio(v);
  });
  convPct.addEventListener("input", () => {
    const v = parseFloat(convPct.value);
    if (Number.isFinite(v)) syncFromPct(v);
  });

  document.querySelectorAll(".preset-pill").forEach((btn) => {
    btn.addEventListener("click", () => {
      const r = parseFloat(btn.dataset.ratio);
      if (Number.isFinite(r)) {
        convRatio.value = r.toFixed(2);
        syncFromRatio(r);
      }
    });
  });

  // =========================================================================
  // Initial Render & Resize Handling
  // =========================================================================
  window.addEventListener("resize", () => {
    if (activeView === "overview") {
      if (chartMode === "capsule") drawCapsuleChart();
      else if (leafletMap) leafletMap.invalidateSize();
    }
  });

  syncFromRatio(8);
  requestAnimationFrame(() => {
    ensureGoogleMap();
    drawConcentricRings();
  });
})();
