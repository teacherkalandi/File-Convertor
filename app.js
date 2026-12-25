(() => {
  "use strict";

  const MAX_BYTES = 50 * 1024 * 1024;

  const ICONS = {
    doc: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/></svg>`,
    pdf: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M9 17v-4h1.5a1.5 1.5 0 0 1 0 3H9"/></svg>`,
    sheet: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="10" y1="3" x2="10" y2="21"/></svg>`,
    image: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>`,
    merge: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M8 6h8"/><path d="M8 10h8"/><rect x="4" y="2" width="16" height="12" rx="2"/><path d="M4 18a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2"/></svg>`,
    grip: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="9" cy="6" r="1"/><circle cx="15" cy="6" r="1"/><circle cx="9" cy="12" r="1"/><circle cx="15" cy="12" r="1"/><circle cx="9" cy="18" r="1"/><circle cx="15" cy="18" r="1"/></svg>`,
    up: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg>`,
    down: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>`,
    close: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`,
  };

  const TOOLS = [
    {
      id: "pdf-to-word",
      category: "documents",
      title: "PDF to Word",
      shortSub: "Editable .docx",
      fromLabel: "PDF",
      fromTone: "pdf",
      toLabel: "DOCX",
      toTone: "word",
      icon: "doc",
      iconTone: "word",
      endpoint: "api/convert/pdf-to-word",
      description: "Convert PDF documents into editable Word (.docx) files while retaining paragraphs, headings, and tables.",
      accept: ".pdf,application/pdf",
      extensions: [".pdf"],
      multiple: false,
      minFiles: 1,
      fieldName: "file",
      buttonLabel: "Convert to Word",
      dropTitle: "Drop your PDF file here",
      hint: ".PDF · max 50 MB",
    },
    {
      id: "word-to-pdf",
      category: "documents",
      title: "Word to PDF",
      shortSub: "Print-ready .pdf",
      fromLabel: "DOCX",
      fromTone: "word",
      toLabel: "PDF",
      toTone: "pdf",
      icon: "pdf",
      iconTone: "pdf",
      endpoint: "api/convert/word-to-pdf",
      description: "Render Word documents (.docx, .doc, .odt, .rtf) into crisp, shareable PDFs via LibreOffice Writer.",
      accept: ".doc,.docx,.odt,.rtf",
      extensions: [".doc", ".docx", ".odt", ".rtf"],
      multiple: false,
      minFiles: 1,
      fieldName: "file",
      buttonLabel: "Convert to PDF",
      dropTitle: "Drop your Word document here",
      hint: ".DOC / .DOCX · max 50 MB",
    },
    {
      id: "pdf-to-excel",
      category: "documents",
      title: "PDF to Excel",
      shortSub: "Structured .xlsx",
      fromLabel: "PDF",
      fromTone: "pdf",
      toLabel: "XLSX",
      toTone: "excel",
      icon: "sheet",
      iconTone: "excel",
      endpoint: "api/convert/pdf-to-excel",
      description: "Extract tables and structured rows from PDF pages into formatted Excel worksheets with auto-sized columns.",
      accept: ".pdf,application/pdf",
      extensions: [".pdf"],
      multiple: false,
      minFiles: 1,
      fieldName: "file",
      buttonLabel: "Convert to Excel",
      dropTitle: "Drop your PDF file here",
      hint: ".PDF · max 50 MB",
    },
    {
      id: "excel-to-pdf",
      category: "documents",
      title: "Excel to PDF",
      shortSub: "Formatted .pdf",
      fromLabel: "XLSX",
      fromTone: "excel",
      toLabel: "PDF",
      toTone: "pdf",
      icon: "pdf",
      iconTone: "pdf",
      endpoint: "api/convert/excel-to-pdf",
      description: "Export spreadsheets (.xlsx, .xls, .csv, .ods) to PDF with automatic width fitting and page orientation.",
      accept: ".xlsx,.xls,.csv,.ods",
      extensions: [".xlsx", ".xls", ".csv", ".ods"],
      multiple: false,
      minFiles: 1,
      fieldName: "file",
      buttonLabel: "Convert to PDF",
      dropTitle: "Drop your spreadsheet here",
      hint: ".XLSX / .CSV · max 50 MB",
    },
    {
      id: "jpg-to-png",
      category: "images",
      title: "JPG to PNG",
      shortSub: "Lossless · Batch",
      fromLabel: "JPG",
      fromTone: "img",
      toLabel: "PNG",
      toTone: "img",
      icon: "image",
      iconTone: "img",
      endpoint: "api/convert/jpg-to-png",
      description: "Convert one or multiple JPG photos into lossless PNG images. Batch uploads download together as a ZIP.",
      accept: ".jpg,.jpeg,.jfif,image/jpeg",
      extensions: [".jpg", ".jpeg", ".jfif"],
      multiple: true,
      minFiles: 1,
      fieldName: "files",
      buttonLabel: "Convert to PNG",
      dropTitle: "Drop JPG images here",
      hint: ".JPG / .JPEG · batch supported",
    },
    {
      id: "png-to-jpg",
      category: "images",
      title: "PNG to JPG",
      shortSub: "Compact · Quality",
      fromLabel: "PNG",
      fromTone: "img",
      toLabel: "JPG",
      toTone: "img",
      icon: "image",
      iconTone: "img",
      endpoint: "api/convert/png-to-jpg",
      description: "Compress PNG images to progressive JPG with adjustable quality and custom background fill for transparency.",
      accept: ".png,image/png",
      extensions: [".png"],
      multiple: true,
      minFiles: 1,
      fieldName: "files",
      buttonLabel: "Convert to JPG",
      dropTitle: "Drop PNG images here",
      hint: ".PNG · batch supported",
    },
    {
      id: "merge-pdf",
      category: "pdf",
      title: "Merge PDF",
      shortSub: "Combine in order",
      fromLabel: "PDF × N",
      fromTone: "pdf",
      toLabel: "PDF",
      toTone: "pdf",
      icon: "merge",
      iconTone: "pdf",
      endpoint: "api/convert/merge-pdf",
      description: "Combine two or more PDF files into one document. Reorder files before merging and inspect total page counts.",
      accept: ".pdf,application/pdf",
      extensions: [".pdf"],
      multiple: true,
      minFiles: 2,
      fieldName: "files",
      buttonLabel: "Merge PDFs",
      dropTitle: "Drop 2 or more PDF files here",
      hint: ".PDF · 2+ files",
    },
  ];

  // State
  let activeCategory = "all";
  let activeToolId = "pdf-to-word";
  let selectedFiles = []; // [{ id, file, pages, inspecting }]
  let isConverting = false;
  let timerHandle = null;
  let dragIndex = null;
  let currentResultUrl = null;
  const historyItems = []; // [{ id, token, toolTitle, filename, summary, sizeLabel, downloadUrl }]

  const optionsState = {
    page_range: "",
    excel_mode: "auto",
    fit_to_width: true,
    orientation: "auto",
    jpg_optimize: true,
    jpg_quality: 90,
    jpg_background: "#FFFFFF",
    merge_output_name: "merged.pdf",
  };

  // DOM refs
  const el = {
    engineStatus: document.getElementById("engineStatus"),
    engineStatusText: document.getElementById("engineStatusText"),
    toolList: document.getElementById("toolList"),
    activeRouteBadges: document.getElementById("activeRouteBadges"),
    activeToolTitle: document.getElementById("activeToolTitle"),
    activeToolDesc: document.getElementById("activeToolDesc"),
    acceptHint: document.getElementById("acceptHint"),
    dropzone: document.getElementById("dropzone"),
    fileInput: document.getElementById("fileInput"),
    dropzoneTitle: document.getElementById("dropzoneTitle"),
    dropzoneMeta: document.getElementById("dropzoneMeta"),
    queueSection: document.getElementById("queueSection"),
    queueSummary: document.getElementById("queueSummary"),
    addMoreBtn: document.getElementById("addMoreBtn"),
    clearAllBtn: document.getElementById("clearAllBtn"),
    fileList: document.getElementById("fileList"),
    reorderHint: document.getElementById("reorderHint"),
    optionsSection: document.getElementById("optionsSection"),
    optionsContainer: document.getElementById("optionsContainer"),
    errorBanner: document.getElementById("errorBanner"),
    errorText: document.getElementById("errorText"),
    dismissErrorBtn: document.getElementById("dismissErrorBtn"),
    actionNote: document.getElementById("actionNote"),
    convertBtn: document.getElementById("convertBtn"),
    btnSpinner: document.getElementById("btnSpinner"),
    convertBtnLabel: document.getElementById("convertBtnLabel"),
    resultPanel: document.getElementById("resultPanel"),
    resultFilename: document.getElementById("resultFilename"),
    resultSummary: document.getElementById("resultSummary"),
    resultSize: document.getElementById("resultSize"),
    resultDuration: document.getElementById("resultDuration"),
    resultFormat: document.getElementById("resultFormat"),
    downloadLink: document.getElementById("downloadLink"),
    previewLink: document.getElementById("previewLink"),
    convertAnotherBtn: document.getElementById("convertAnotherBtn"),
    historySection: document.getElementById("historySection"),
    historyList: document.getElementById("historyList"),
    downloadAllLink: document.getElementById("downloadAllLink"),
    saveFolderBtn: document.getElementById("saveFolderBtn"),
    clearHistoryBtn: document.getElementById("clearHistoryBtn"),
  };

  function getActiveTool() {
    return TOOLS.find((t) => t.id === activeToolId) || TOOLS[0];
  }

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes < 0) return "—";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function escapeHtml(str) {
    const div = document.createElement("div");
    div.textContent = String(str);
    return div.innerHTML;
  }

  function showError(msg) {
    el.errorText.textContent = msg;
    el.errorBanner.classList.remove("hidden");
  }

  function clearError() {
    el.errorBanner.classList.add("hidden");
    el.errorText.textContent = "";
  }

  function hideResult() {
    el.resultPanel.classList.add("hidden");
  }

  // Health check
  async function checkHealth() {
    try {
      const res = await fetch("api/health");
      if (!res.ok) throw new Error("Health check failed");
      const data = await res.json();
      if (data.libreoffice_available) {
        el.engineStatus.classList.add("ready");
        el.engineStatusText.textContent = "All engines ready";
      } else {
        el.engineStatus.classList.add("warn");
        el.engineStatusText.textContent = "LibreOffice missing";
      }
    } catch {
      el.engineStatus.classList.add("warn");
      el.engineStatusText.textContent = "Server unreachable";
    }
  }

  // Render left tool rail
  function renderToolList() {
    const filtered =
      activeCategory === "all"
        ? TOOLS
        : TOOLS.filter((t) => t.category === activeCategory);

    el.toolList.innerHTML = filtered
      .map(
        (tool) => `
        <button
          type="button"
          class="tool-item ${tool.id === activeToolId ? "active" : ""}"
          data-tool-id="${tool.id}"
          aria-pressed="${tool.id === activeToolId}"
        >
          <span class="tool-icon ${tool.iconTone}" aria-hidden="true">${ICONS[tool.icon]}</span>
          <span class="tool-item-body">
            <span class="tool-item-title">${escapeHtml(tool.title)}</span>
            <span class="tool-item-sub">${escapeHtml(tool.shortSub)}</span>
          </span>
        </button>
      `
      )
      .join("");

    el.toolList.querySelectorAll(".tool-item").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (isConverting) return;
        selectTool(btn.dataset.toolId);
      });
    });
  }

  function selectTool(toolId) {
    activeToolId = toolId;
    selectedFiles = [];
    clearError();
    hideResult();
    renderToolList();
    renderWorkbench();
  }

  function renderWorkbench() {
    const tool = getActiveTool();
    el.activeRouteBadges.innerHTML = `
      <span class="format-badge ${tool.fromTone}">${escapeHtml(tool.fromLabel)}</span>
      <span class="route-arrow" aria-hidden="true">&rarr;</span>
      <span class="format-badge ${tool.toTone}">${escapeHtml(tool.toLabel)}</span>
    `;
    el.activeToolTitle.textContent = tool.title;
    el.activeToolDesc.textContent = tool.description;
    el.acceptHint.textContent = tool.hint;

    el.fileInput.accept = tool.accept;
    el.fileInput.multiple = tool.multiple;
    el.fileInput.value = "";

    el.dropzoneTitle.textContent = tool.dropTitle;
    el.dropzoneMeta.textContent = `Accepted: ${tool.extensions.join(", ")} · max 50 MB per file`;
    el.convertBtnLabel.textContent = tool.buttonLabel;

    renderOptions();
    renderQueue();
    updateActionBar();
  }

  function renderOptions() {
    const tool = getActiveTool();
    let html = "";

    if (tool.id === "pdf-to-word") {
      html = `
        <div class="field">
          <label for="optPageRange">Page range <span class="field-hint">Optional</span></label>
          <input
            id="optPageRange"
            class="text-input mono"
            type="text"
            placeholder="All pages (e.g. 1-3, 5)"
            value="${escapeHtml(optionsState.page_range)}"
          />
          <p class="field-hint">Leave blank to convert the entire PDF.</p>
        </div>
      `;
    } else if (tool.id === "pdf-to-excel") {
      html = `
        <div class="field">
          <label for="optExcelMode">Extraction mode</label>
          <select id="optExcelMode" class="select-input">
            <option value="auto" ${optionsState.excel_mode === "auto" ? "selected" : ""}>Auto-detect (tables, then text rows)</option>
            <option value="tables" ${optionsState.excel_mode === "tables" ? "selected" : ""}>Bordered tables only</option>
            <option value="lines" ${optionsState.excel_mode === "lines" ? "selected" : ""}>All text lines as rows</option>
          </select>
        </div>
      `;
    } else if (tool.id === "excel-to-pdf") {
      html = `
        <div class="field">
          <label for="optOrientation">Page orientation</label>
          <select id="optOrientation" class="select-input">
            <option value="auto" ${optionsState.orientation === "auto" ? "selected" : ""}>Auto (landscape for wide sheets)</option>
            <option value="portrait" ${optionsState.orientation === "portrait" ? "selected" : ""}>Portrait</option>
            <option value="landscape" ${optionsState.orientation === "landscape" ? "selected" : ""}>Landscape</option>
          </select>
        </div>
        <div class="field">
          <label>Scaling</label>
          <label class="checkbox-row" for="optFitWidth">
            <input id="optFitWidth" type="checkbox" ${optionsState.fit_to_width ? "checked" : ""} />
            Fit all columns onto 1 page wide
          </label>
        </div>
      `;
    } else if (tool.id === "jpg-to-png") {
      html = `
        <div class="field">
          <label>Compression</label>
          <label class="checkbox-row" for="optJpgOptimize">
            <input id="optJpgOptimize" type="checkbox" ${optionsState.jpg_optimize ? "checked" : ""} />
            Optimize PNG file size (lossless)
          </label>
        </div>
      `;
    } else if (tool.id === "png-to-jpg") {
      const swatches = [
        { hex: "#FFFFFF", label: "White" },
        { hex: "#F5F3EF", label: "Warm Paper" },
        { hex: "#E5E7EB", label: "Light Gray" },
        { hex: "#16202A", label: "Dark Slate" },
        { hex: "#000000", label: "Black" },
      ];
      html = `
        <div class="field">
          <label for="optQuality">
            <span>JPEG quality</span>
            <span class="mono" id="qualityReadout">${optionsState.jpg_quality}%</span>
          </label>
          <input
            id="optQuality"
            class="range-input"
            type="range"
            min="50"
            max="100"
            step="1"
            value="${optionsState.jpg_quality}"
          />
          <p class="field-hint">Higher quality preserves more detail with a larger file.</p>
        </div>
        <div class="field">
          <label>Background fill for transparency</label>
          <div class="swatch-row">
            ${swatches
              .map(
                (s) => `
              <button
                type="button"
                class="swatch-btn ${optionsState.jpg_background.toUpperCase() === s.hex ? "active" : ""}"
                style="background:${s.hex};"
                data-hex="${s.hex}"
                title="${s.label}"
                aria-label="Set background to ${s.label}"
              ></button>`
              )
              .join("")}
            <label class="color-picker-wrap" title="Pick custom color">
              <input
                type="color"
                id="optBgPicker"
                class="color-picker-input"
                value="${escapeHtml(optionsState.jpg_background)}"
              />
              <span id="bgHexReadout">${escapeHtml(optionsState.jpg_background.toUpperCase())}</span>
            </label>
          </div>
        </div>
      `;
    } else if (tool.id === "merge-pdf") {
      html = `
        <div class="field">
          <label for="optMergeName">Output filename</label>
          <input
            id="optMergeName"
            class="text-input mono"
            type="text"
            value="${escapeHtml(optionsState.merge_output_name)}"
            placeholder="merged.pdf"
          />
        </div>
      `;
    }

    if (!html) {
      el.optionsSection.classList.add("hidden");
      el.optionsContainer.innerHTML = "";
      return;
    }

    el.optionsContainer.innerHTML = html;
    el.optionsSection.classList.remove("hidden");

    // Bind option listeners
    const pageRange = document.getElementById("optPageRange");
    if (pageRange) {
      pageRange.addEventListener("input", (e) => {
        optionsState.page_range = e.target.value;
      });
    }

    const excelMode = document.getElementById("optExcelMode");
    if (excelMode) {
      excelMode.addEventListener("change", (e) => {
        optionsState.excel_mode = e.target.value;
      });
    }

    const orientation = document.getElementById("optOrientation");
    if (orientation) {
      orientation.addEventListener("change", (e) => {
        optionsState.orientation = e.target.value;
      });
    }

    const fitWidth = document.getElementById("optFitWidth");
    if (fitWidth) {
      fitWidth.addEventListener("change", (e) => {
        optionsState.fit_to_width = e.target.checked;
      });
    }

    const jpgOpt = document.getElementById("optJpgOptimize");
    if (jpgOpt) {
      jpgOpt.addEventListener("change", (e) => {
        optionsState.jpg_optimize = e.target.checked;
      });
    }

    const quality = document.getElementById("optQuality");
    if (quality) {
      const readout = document.getElementById("qualityReadout");
      quality.addEventListener("input", (e) => {
        optionsState.jpg_quality = Number(e.target.value);
        if (readout) readout.textContent = `${optionsState.jpg_quality}%`;
      });
    }

    const bgPicker = document.getElementById("optBgPicker");
    const bgHex = document.getElementById("bgHexReadout");
    const syncBg = (hex) => {
      optionsState.jpg_background = hex.toUpperCase();
      if (bgPicker) bgPicker.value = hex;
      if (bgHex) bgHex.textContent = hex.toUpperCase();
      el.optionsContainer.querySelectorAll(".swatch-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.hex.toUpperCase() === hex.toUpperCase());
      });
    };
    if (bgPicker) {
      bgPicker.addEventListener("input", (e) => syncBg(e.target.value));
    }
    el.optionsContainer.querySelectorAll(".swatch-btn").forEach((btn) => {
      btn.addEventListener("click", () => syncBg(btn.dataset.hex));
    });

    const mergeName = document.getElementById("optMergeName");
    if (mergeName) {
      mergeName.addEventListener("input", (e) => {
        optionsState.merge_output_name = e.target.value;
      });
    }
  }

  function hasValidExtension(filename, tool) {
    const lower = filename.toLowerCase();
    return tool.extensions.some((ext) => lower.endsWith(ext));
  }

  async function inspectPdfItem(item) {
    const fd = new FormData();
    fd.append("file", item.file);
    try {
      const res = await fetch("api/inspect-pdf", { method: "POST", body: fd });
      if (!res.ok) return;
      const data = await res.json();
      item.pages = data.pages;
    } catch {
      item.pages = null;
    } finally {
      item.inspecting = false;
      renderQueue();
      updateActionBar();
    }
  }

  function addFiles(fileList) {
    const tool = getActiveTool();
    const incoming = Array.from(fileList || []);
    if (!incoming.length) return;

    clearError();
    hideResult();

    const rejected = [];
    const accepted = [];

    for (const file of incoming) {
      if (!hasValidExtension(file.name, tool)) {
        rejected.push(`"${file.name}" has an unsupported format (expected ${tool.extensions.join(", ")}).`);
        continue;
      }
      if (file.size === 0) {
        rejected.push(`"${file.name}" is empty.`);
        continue;
      }
      if (file.size > MAX_BYTES) {
        rejected.push(`"${file.name}" exceeds the 50 MB limit.`);
        continue;
      }
      accepted.push(file);
    }

    if (rejected.length) {
      showError(rejected[0]);
    }

    if (!accepted.length) return;

    const makeItem = (file) => ({
      id: `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      file,
      pages: null,
      inspecting: file.name.toLowerCase().endsWith(".pdf"),
    });

    if (tool.multiple) {
      const newItems = accepted.map(makeItem);
      selectedFiles = [...selectedFiles, ...newItems];
      if (tool.id === "merge-pdf") {
        newItems.forEach((item) => inspectPdfItem(item));
      }
    } else {
      const item = makeItem(accepted[0]);
      selectedFiles = [item];
      if (item.inspecting) inspectPdfItem(item);
    }

    renderQueue();
    updateActionBar();
  }

  function moveFile(fromIdx, toIdx) {
    if (toIdx < 0 || toIdx >= selectedFiles.length || fromIdx === toIdx) return;
    const copy = [...selectedFiles];
    const [moved] = copy.splice(fromIdx, 1);
    copy.splice(toIdx, 0, moved);
    selectedFiles = copy;
    renderQueue();
  }

  function renderQueue() {
    const tool = getActiveTool();
    if (!selectedFiles.length) {
      el.queueSection.classList.add("hidden");
      el.dropzone.classList.remove("compact");
      el.fileList.innerHTML = "";
      return;
    }

    el.queueSection.classList.remove("hidden");
    el.dropzone.classList.add("compact");
    el.addMoreBtn.classList.toggle("hidden", !tool.multiple);
    el.reorderHint.classList.toggle("hidden", tool.id !== "merge-pdf" || selectedFiles.length < 2);

    const totalSize = selectedFiles.reduce((acc, item) => acc + item.file.size, 0);
    const totalPages = selectedFiles.reduce((acc, item) => acc + (item.pages || 0), 0);
    const countLabel = selectedFiles.length === 1 ? "1 file" : `${selectedFiles.length} files`;
    const pagesSuffix =
      totalPages > 0 && selectedFiles.every((i) => i.pages !== null)
        ? ` · ${totalPages} ${totalPages === 1 ? "page" : "pages"} total`
        : "";
    el.queueSummary.textContent = `${countLabel} selected · ${formatBytes(totalSize)}${pagesSuffix}`;

    const isMerge = tool.id === "merge-pdf";
    el.fileList.innerHTML = selectedFiles
      .map((item, idx) => {
        const metaParts = [formatBytes(item.file.size)];
        if (item.pages !== null) {
          metaParts.push(`${item.pages} ${item.pages === 1 ? "page" : "pages"}`);
        } else if (item.inspecting) {
          metaParts.push("counting pages…");
        }
        return `
          <li
            class="file-row ${isMerge ? "draggable" : ""}"
            data-index="${idx}"
            draggable="${isMerge ? "true" : "false"}"
          >
            ${isMerge ? `<span class="drag-handle" aria-hidden="true">${ICONS.grip}</span>` : ""}
            ${isMerge ? `<span class="file-order">${idx + 1}</span>` : ""}
            <div class="file-info">
              <span class="file-name">${escapeHtml(item.file.name)}</span>
              <span class="file-meta">${escapeHtml(metaParts.join(" · "))}</span>
            </div>
            <div class="file-controls">
              ${
                isMerge
                  ? `
                <button type="button" class="icon-btn move-up" data-index="${idx}" ${idx === 0 ? "disabled" : ""} aria-label="Move ${escapeHtml(item.file.name)} up">${ICONS.up}</button>
                <button type="button" class="icon-btn move-down" data-index="${idx}" ${idx === selectedFiles.length - 1 ? "disabled" : ""} aria-label="Move ${escapeHtml(item.file.name)} down">${ICONS.down}</button>
              `
                  : ""
              }
              <button type="button" class="icon-btn danger remove-file" data-index="${idx}" aria-label="Remove ${escapeHtml(item.file.name)}">${ICONS.close}</button>
            </div>
          </li>
        `;
      })
      .join("");

    // Bind row buttons & drag-and-drop
    el.fileList.querySelectorAll(".remove-file").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.index);
        selectedFiles.splice(idx, 1);
        renderQueue();
        updateActionBar();
      });
    });

    el.fileList.querySelectorAll(".move-up").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.index);
        moveFile(idx, idx - 1);
      });
    });

    el.fileList.querySelectorAll(".move-down").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.index);
        moveFile(idx, idx + 1);
      });
    });

    if (isMerge) {
      el.fileList.querySelectorAll(".file-row").forEach((row) => {
        row.addEventListener("dragstart", (e) => {
          dragIndex = Number(row.dataset.index);
          row.classList.add("dragging");
          e.dataTransfer.effectAllowed = "move";
        });
        row.addEventListener("dragend", () => {
          dragIndex = null;
          el.fileList.querySelectorAll(".file-row").forEach((r) => {
            r.classList.remove("dragging", "drag-target");
          });
        });
        row.addEventListener("dragover", (e) => {
          e.preventDefault();
          if (dragIndex === null || Number(row.dataset.index) === dragIndex) return;
          row.classList.add("drag-target");
        });
        row.addEventListener("dragleave", () => {
          row.classList.remove("drag-target");
        });
        row.addEventListener("drop", (e) => {
          e.preventDefault();
          const targetIdx = Number(row.dataset.index);
          if (dragIndex !== null && dragIndex !== targetIdx) {
            moveFile(dragIndex, targetIdx);
          }
          dragIndex = null;
        });
      });
    }
  }

  function updateActionBar() {
    const tool = getActiveTool();
    if (isConverting) {
      el.convertBtn.disabled = true;
      return;
    }

    if (selectedFiles.length === 0) {
      el.convertBtn.disabled = true;
      el.actionNote.textContent =
        tool.minFiles > 1
          ? `Add at least ${tool.minFiles} PDF files to merge.`
          : "Select a file to begin.";
    } else if (selectedFiles.length < tool.minFiles) {
      el.convertBtn.disabled = true;
      const needed = tool.minFiles - selectedFiles.length;
      el.actionNote.textContent = `Add ${needed} more PDF file to enable merging.`;
    } else {
      el.convertBtn.disabled = false;
      el.actionNote.textContent =
        tool.id === "merge-pdf"
          ? `Ready to merge ${selectedFiles.length} PDF files in listed order.`
          : `Ready to convert ${selectedFiles.length === 1 ? selectedFiles[0].file.name : `${selectedFiles.length} files`}.`;
    }
  }

  function setConvertingState(converting) {
    isConverting = converting;
    el.btnSpinner.classList.toggle("hidden", !converting);
    el.convertBtn.disabled = converting;
    const tool = getActiveTool();

    if (converting) {
      const start = Date.now();
      el.convertBtnLabel.textContent = "Processing…";
      el.actionNote.textContent = "Working on your file… 0.0s";
      timerHandle = setInterval(() => {
        const elapsed = ((Date.now() - start) / 1000).toFixed(1);
        el.actionNote.textContent = `Working on your file… ${elapsed}s`;
      }, 100);
    } else {
      if (timerHandle) {
        clearInterval(timerHandle);
        timerHandle = null;
      }
      el.convertBtnLabel.textContent = tool.buttonLabel;
      updateActionBar();
    }
  }

  async function runConversion() {
    const tool = getActiveTool();
    if (isConverting || selectedFiles.length < tool.minFiles) return;

    clearError();
    hideResult();
    setConvertingState(true);

    const fd = new FormData();
    if (tool.multiple) {
      selectedFiles.forEach((item) => fd.append(tool.fieldName, item.file));
    } else {
      fd.append(tool.fieldName, selectedFiles[0].file);
    }

    if (tool.id === "pdf-to-word") {
      fd.append("page_range", optionsState.page_range || "");
    } else if (tool.id === "pdf-to-excel") {
      fd.append("mode", optionsState.excel_mode);
    } else if (tool.id === "excel-to-pdf") {
      fd.append("fit_to_width", String(optionsState.fit_to_width));
      fd.append("orientation", optionsState.orientation);
    } else if (tool.id === "jpg-to-png") {
      fd.append("optimize", String(optionsState.jpg_optimize));
    } else if (tool.id === "png-to-jpg") {
      fd.append("quality", String(optionsState.jpg_quality));
      fd.append("background", optionsState.jpg_background);
    } else if (tool.id === "merge-pdf") {
      fd.append("output_name", optionsState.merge_output_name || "merged.pdf");
    }

    try {
      const res = await fetch(tool.endpoint, {
        method: "POST",
        headers: {
          "X-Response-Mode": "link",
        },
        body: fd,
      });

      if (!res.ok) {
        let message = `Conversion failed (HTTP ${res.status}).`;
        try {
          const err = await res.json();
          if (err.detail) message = err.detail;
        } catch {
          // keep fallback message
        }
        throw new Error(message);
      }

      const data = await res.json();
      const outName = data.filename || "converted";
      const summary = data.summary || "Conversion complete";
      const sizeBytes = Number(data.size) || 0;
      const elapsedMs = Number(data.elapsed_ms) || 0;
      const ext = data.format || (outName.includes(".") ? outName.split(".").pop().toUpperCase() : tool.toLabel);
      const downloadUrl = data.download_url;
      const previewUrl = data.preview_url;

      currentResultUrl = downloadUrl;

      el.resultFilename.textContent = outName;
      el.resultSummary.textContent = summary;
      el.resultSize.textContent = formatBytes(sizeBytes);
      el.resultDuration.textContent = elapsedMs < 1000 ? `${elapsedMs} ms` : `${(elapsedMs / 1000).toFixed(2)} s`;
      el.resultFormat.textContent = ext;
      el.downloadLink.href = downloadUrl;
      el.downloadLink.setAttribute("download", outName);

      if (data.can_preview && previewUrl) {
        el.previewLink.href = previewUrl;
        el.previewLink.classList.remove("hidden");
      } else {
        el.previewLink.removeAttribute("href");
        el.previewLink.classList.add("hidden");
      }

      el.resultPanel.classList.remove("hidden");

      historyItems.unshift({
        id: `${Date.now()}`,
        token: data.token,
        toolTitle: tool.title,
        filename: outName,
        summary,
        sizeLabel: formatBytes(sizeBytes),
        downloadUrl,
      });
      if (historyItems.length > 8) {
        const removed = historyItems.pop();
        if (removed && removed.token) {
          fetch(`api/download/${encodeURIComponent(removed.token)}`, { method: "DELETE" }).catch(() => {});
        }
      }
      renderHistory();
      el.resultPanel.scrollIntoView({ behavior: "smooth", block: "nearest" });
    } catch (err) {
      showError(err.message || "Something went wrong during conversion.");
    } finally {
      setConvertingState(false);
    }
  }

  function renderHistory() {
    if (!historyItems.length) {
      el.historySection.classList.add("hidden");
      el.historyList.innerHTML = "";
      return;
    }
    el.historySection.classList.remove("hidden");
    el.historyList.innerHTML = historyItems
      .map(
        (item) => `
        <li class="history-item">
          <div class="history-item-left">
            <span class="history-name mono">${escapeHtml(item.filename)}</span>
            <span class="history-meta">${escapeHtml(item.toolTitle)} · ${escapeHtml(item.sizeLabel)} · ${escapeHtml(item.summary)}</span>
          </div>
          <a class="history-dl" href="${escapeHtml(item.downloadUrl)}" download="${escapeHtml(item.filename)}">Download</a>
        </li>
      `
      )
      .join("");
  }

  // Event wiring
  document.querySelectorAll(".filter-tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      activeCategory = tab.dataset.category;
      document.querySelectorAll(".filter-tab").forEach((t) => {
        const active = t === tab;
        t.classList.toggle("active", active);
        t.setAttribute("aria-selected", String(active));
      });
      renderToolList();
    });
  });

  el.dropzone.addEventListener("click", () => el.fileInput.click());
  el.dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      el.fileInput.click();
    }
  });
  el.addMoreBtn.addEventListener("click", () => el.fileInput.click());
  el.clearAllBtn.addEventListener("click", () => {
    selectedFiles = [];
    el.fileInput.value = "";
    clearError();
    hideResult();
    renderQueue();
    updateActionBar();
  });

  el.fileInput.addEventListener("change", (e) => {
    addFiles(e.target.files);
    el.fileInput.value = "";
  });

  ["dragenter", "dragover"].forEach((evtName) => {
    el.dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    el.dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.remove("dragover");
    });
  });

  el.dropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files) {
      addFiles(e.dataTransfer.files);
    }
  });

  el.convertBtn.addEventListener("click", runConversion);
  el.dismissErrorBtn.addEventListener("click", clearError);
  el.convertAnotherBtn.addEventListener("click", () => {
    selectedFiles = [];
    el.fileInput.value = "";
    hideResult();
    clearError();
    renderQueue();
    updateActionBar();
  });

  el.clearHistoryBtn.addEventListener("click", () => {
    historyItems.forEach((item) => {
      if (item && item.token) {
        fetch(`api/download/${encodeURIComponent(item.token)}`, { method: "DELETE" }).catch(() => {});
      }
    });
    historyItems.length = 0;
    hideResult();
    renderHistory();
  });

  function deduplicateFilename(filename, used) {
    if (!used.has(filename)) {
      used.add(filename);
      return filename;
    }
    const dot = filename.lastIndexOf(".");
    const stem = dot > 0 ? filename.slice(0, dot) : filename;
    const ext = dot > 0 ? filename.slice(dot) : "";
    let counter = 2;
    while (used.has(`${stem}_${counter}${ext}`)) {
      counter += 1;
    }
    const unique = `${stem}_${counter}${ext}`;
    used.add(unique);
    return unique;
  }

  async function saveAllToFolder() {
    if (!historyItems.length) return;
    clearError();
    const originalLabel = el.saveFolderBtn.textContent;
    try {
      const dirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
      el.saveFolderBtn.disabled = true;
      el.saveFolderBtn.textContent = "Saving…";
      const usedNames = new Set();
      let savedCount = 0;

      for (const item of historyItems) {
        const res = await fetch(item.downloadUrl);
        if (!res.ok) continue;
        const targetName = deduplicateFilename(item.filename, usedNames);
        const fileHandle = await dirHandle.getFileHandle(targetName, { create: true });
        const writable = await fileHandle.createWritable();
        await writable.write(await res.blob());
        await writable.close();
        savedCount += 1;
      }

      if (savedCount === 0) {
        showError("No files were saved — links may have expired. Please convert again.");
      } else {
        el.saveFolderBtn.textContent = `Saved ${savedCount} ${savedCount === 1 ? "file" : "files"}`;
        setTimeout(() => {
          el.saveFolderBtn.textContent = originalLabel;
        }, 2500);
      }
    } catch (err) {
      if (err && err.name === "AbortError") {
        // User closed the folder picker
        return;
      }
      if (err && err.name === "SecurityError") {
        showError("Direct folder picking is blocked in this viewer. Use 'Download all (ZIP)' to save all files in one folder.");
      } else {
        showError(err && err.message ? err.message : "Could not save files to folder. Use 'Download all (ZIP)' instead.");
      }
      el.saveFolderBtn.textContent = originalLabel;
    } finally {
      el.saveFolderBtn.disabled = false;
    }
  }

  el.saveFolderBtn.addEventListener("click", saveAllToFolder);

  // Boot
  if (typeof window.showDirectoryPicker === "function") {
    el.saveFolderBtn.classList.remove("hidden");
  }
  renderToolList();
  renderWorkbench();
  checkHealth();
})();
