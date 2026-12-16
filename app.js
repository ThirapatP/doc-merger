(() => {
  "use strict";

  // Relative worker path so it works on both GitHub Pages subpaths and localhost
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = "./vendor/pdf.worker.min.js";
  }

  const SPREADSHEET_EXTS = new Set([".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv"]);
  const OFFICE_EXTS = new Set([
    ...SPREADSHEET_EXTS,
    ".docx",
    ".doc",
    ".odt",
    ".rtf",
    ".pptx",
    ".ppt",
    ".odp",
    ".txt",
  ]);
  const IMAGE_EXTS = new Set([".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif"]);

  const A4_W = 595.28;
  const A4_H = 841.89;

  // Each slot owns its own label and orientation ("auto" | "portrait" | "landscape")
  const state = {
    slots: [], // [{ id, label, orientation, doc: null | DocRecord }]
    useLocalLibreOffice: false,
    idCounter: 1,
    activeSlotIdForPicker: null,
    activePagesModalSlotId: null,
    activeZoomTarget: null,
    dragKind: null,
    dragId: null,
  };

  const dom = {
    engineStatus: document.getElementById("engineStatus"),
    btnClearAll: document.getElementById("btnClearAll"),
    multiFileInput: document.getElementById("multiFileInput"),
    slotFileInput: document.getElementById("slotFileInput"),
    btnPickMulti: document.getElementById("btnPickMulti"),
    btnAddSlotTop: document.getElementById("btnAddSlotTop"),
    btnAddSlotBottom: document.getElementById("btnAddSlotBottom"),
    btnAllAuto: document.getElementById("btnAllAuto"),
    btnAllPortrait: document.getElementById("btnAllPortrait"),
    btnAllLandscape: document.getElementById("btnAllLandscape"),
    slotsList: document.getElementById("slotsList"),
    outputFilename: document.getElementById("outputFilename"),
    btnToggleSettings: document.getElementById("btnToggleSettings"),
    settingsPopover: document.getElementById("settingsPopover"),
    imageSizeMode: document.getElementById("imageSizeMode"),
    excelFitMode: document.getElementById("excelFitMode"),
    addPageNumbers: document.getElementById("addPageNumbers"),
    btnPreviewMerged: document.getElementById("btnPreviewMerged"),
    btnMergeDownload: document.getElementById("btnMergeDownload"),
    btnMergeLabel: document.getElementById("btnMergeLabel"),
    pagesModal: document.getElementById("pagesModal"),
    pagesModalBackdrop: document.getElementById("pagesModalBackdrop"),
    pagesModalTitle: document.getElementById("pagesModalTitle"),
    modalPagesGrid: document.getElementById("modalPagesGrid"),
    btnRestoreSlotPages: document.getElementById("btnRestoreSlotPages"),
    btnClosePagesModal: document.getElementById("btnClosePagesModal"),
    zoomModal: document.getElementById("zoomModal"),
    zoomModalBackdrop: document.getElementById("zoomModalBackdrop"),
    zoomModalTitle: document.getElementById("zoomModalTitle"),
    zoomModalSubtitle: document.getElementById("zoomModalSubtitle"),
    zoomLoading: document.getElementById("zoomLoading"),
    zoomCanvas: document.getElementById("zoomCanvas"),
    btnZoomRotateLeft: document.getElementById("btnZoomRotateLeft"),
    btnZoomRotateRight: document.getElementById("btnZoomRotateRight"),
    btnCloseZoomModal: document.getElementById("btnCloseZoomModal"),
    busyOverlay: document.getElementById("busyOverlay"),
    busyTitle: document.getElementById("busyTitle"),
    busyMessage: document.getElementById("busyMessage"),
    busyProgressBar: document.getElementById("busyProgressBar"),
    toastContainer: document.getElementById("toastContainer"),
  };

  function nextId(prefix) {
    return `${prefix}_${state.idCounter++}`;
  }

  function createEmptySlot(label = "", orientation = "auto") {
    return {
      id: nextId("slot"),
      label,
      orientation,
      doc: null,
    };
  }

  function createDefaultInitialSlots() {
    return [
      createEmptySlot("", "auto"),
      createEmptySlot("", "auto"),
      createEmptySlot("", "auto"),
    ];
  }

  function getExtension(filename) {
    const idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.slice(idx).toLowerCase() : "";
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function defaultOutputName() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `เอกสารรวม_${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  }

  function orientationLabel(orient) {
    if (orient === "portrait") return "แนวตั้ง";
    if (orient === "landscape") return "แนวนอน";
    return "ตามต้นฉบับ";
  }

  function showToast(message, type = "info", duration = 3400) {
    const el = document.createElement("div");
    el.className = `toast toast-${type}`;
    el.textContent = message;
    dom.toastContainer.appendChild(el);
    setTimeout(() => {
      el.style.opacity = "0";
      el.style.transition = "opacity 0.25s ease";
      setTimeout(() => el.remove(), 260);
    }, duration);
  }

  function setBusy(visible, title = "", message = "", percent = 15) {
    if (!visible) {
      dom.busyOverlay.classList.add("hidden");
      return;
    }
    dom.busyTitle.textContent = title;
    dom.busyMessage.textContent = message;
    dom.busyProgressBar.style.width = `${Math.max(6, Math.min(100, percent))}%`;
    dom.busyOverlay.classList.remove("hidden");
  }

  // Detect whether local LibreOffice server is available; otherwise run 100% in browser (GitHub Pages mode)
  async function checkHealth() {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 1400);
    try {
      const res = await fetch("./api/health", { signal: controller.signal });
      clearTimeout(timer);
      if (res.ok) {
        const data = await res.json();
        if (data && data.ok && data.libreoffice) {
          state.useLocalLibreOffice = true;
          dom.engineStatus.className = "status-pill status-ok";
          dom.engineStatus.querySelector(".status-text").textContent = "พร้อมใช้งาน (โหมดในเครื่อง • LibreOffice)";
          return;
        }
      }
    } catch {
      clearTimeout(timer);
    }

    state.useLocalLibreOffice = false;
    dom.engineStatus.className = "status-pill status-ok";
    dom.engineStatus.querySelector(".status-text").textContent = "พร้อมใช้งาน (ทำงานบนเบราว์เซอร์ 100%)";
  }

  // Server-side LibreOffice conversion (used when running locally via start.bat)
  async function convertOfficeViaServer(rawBytes, filename, fitMode, orientation = "auto") {
    const url = `./api/convert?fit=${encodeURIComponent(fitMode)}&orientation=${encodeURIComponent(
      orientation
    )}`;
    const res = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/octet-stream",
        "X-Filename": encodeURIComponent(filename),
      },
      body: rawBytes,
    });
    if (!res.ok) {
      let msg = `แปลงไฟล์ไม่สำเร็จ (HTTP ${res.status})`;
      try {
        const err = await res.json();
        if (err.error) msg = err.error;
      } catch {
        // ignore
      }
      throw new Error(msg);
    }
    return new Uint8Array(await res.arrayBuffer());
  }

  // Decode CSV bytes with UTF-8 -> Thai Windows-874 fallback
  function decodeCsvBytes(rawBytes) {
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(rawBytes);
    } catch {
      try {
        return new TextDecoder("windows-874").decode(rawBytes);
      } catch {
        return new TextDecoder("utf-8").decode(rawBytes);
      }
    }
  }

  // 100% Client-Side Spreadsheet (.xlsx, .xls, .xlsm, .ods, .csv) -> PDF Bytes (for GitHub Pages)
  async function convertSpreadsheetInBrowser(rawBytes, filename, fitMode, orientation = "auto") {
    if (!window.XLSX || !window.html2canvas || !window.PDFLib) {
      throw new Error("ไม่พบไลบรารีแปลงไฟล์ Excel ในเบราว์เซอร์");
    }

    const ext = getExtension(filename);
    const workbook =
      ext === ".csv"
        ? window.XLSX.read(decodeCsvBytes(rawBytes), { type: "string" })
        : window.XLSX.read(rawBytes, { type: "array", cellNF: true });

    const { PDFDocument } = window.PDFLib;
    const outPdf = await PDFDocument.create();
    const sheetNames = workbook.SheetNames || [];
    let pagesAdded = 0;

    for (let sIdx = 0; sIdx < sheetNames.length; sIdx++) {
      const sheetName = sheetNames[sIdx];
      const sheet = workbook.Sheets[sheetName];
      if (!sheet || !sheet["!ref"]) continue;

      const range = window.XLSX.utils.decode_range(sheet["!ref"]);

      // Trim completely empty trailing rows and columns
      let maxR = range.s.r;
      let maxC = range.s.c;
      let hasAnyContent = false;
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = window.XLSX.utils.encode_cell({ r, c });
          const cell = sheet[addr];
          if (cell && cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== "") {
            hasAnyContent = true;
            if (r > maxR) maxR = r;
            if (c > maxC) maxC = c;
          }
        }
      }
      if (!hasAnyContent) continue;

      // Expand bounds to include merged regions intersecting active data
      const merges = sheet["!merges"] || [];
      const masterMap = new Map();
      const skipSet = new Set();
      for (const m of merges) {
        if (m.s.r > maxR && m.s.c > maxC) continue;
        if (m.e.r > maxR && m.s.r <= maxR) maxR = Math.min(range.e.r, m.e.r);
        if (m.e.c > maxC && m.s.c <= maxC) maxC = Math.min(range.e.c, m.e.c);
        const key = `${m.s.r},${m.s.c}`;
        masterMap.set(key, {
          rowspan: m.e.r - m.s.r + 1,
          colspan: m.e.c - m.s.c + 1,
        });
        for (let rr = m.s.r; rr <= m.e.r; rr++) {
          for (let cc = m.s.c; cc <= m.e.c; cc++) {
            if (rr !== m.s.r || cc !== m.s.c) {
              skipSet.add(`${rr},${cc}`);
            }
          }
        }
      }

      const colCount = maxC - range.s.c + 1;
      const isLandscape =
        orientation === "landscape"
          ? true
          : orientation === "portrait"
          ? false
          : colCount >= 7;

      const pageW = isLandscape ? A4_H : A4_W;
      const pageH = isLandscape ? A4_W : A4_H;
      const stageWidthPx = isLandscape
        ? Math.max(1140, colCount * 82)
        : Math.max(780, colCount * 74);

      const fontSizePx = colCount >= 14 ? 10 : colCount >= 9 ? 11.5 : 13;

      // Build offscreen DOM table for crisp native Thai text shaping
      const host = document.createElement("div");
      host.className = "excel-render-host";
      host.style.width = `${stageWidthPx}px`;

      if (sheetNames.length > 1) {
        const titleEl = document.createElement("div");
        titleEl.className = "excel-render-sheet-title";
        titleEl.textContent = sheetName;
        host.appendChild(titleEl);
      }

      const table = document.createElement("table");
      table.className = "excel-render-table";
      table.style.fontSize = `${fontSizePx}px`;

      // Apply approximate Excel column widths if available
      const colsMeta = sheet["!cols"] || [];
      const colgroup = document.createElement("colgroup");
      let totalWeight = 0;
      const weights = [];
      for (let c = range.s.c; c <= maxC; c++) {
        const cm = colsMeta[c];
        const w = cm && (cm.wch || cm.wpx / 7) ? Math.max(4, Math.min(48, cm.wch || cm.wpx / 7)) : 12;
        weights.push(w);
        totalWeight += w;
      }
      for (const w of weights) {
        const col = document.createElement("col");
        col.style.width = `${((w / totalWeight) * 100).toFixed(2)}%`;
        colgroup.appendChild(col);
      }
      table.appendChild(colgroup);

      const tbody = document.createElement("tbody");
      for (let r = range.s.r; r <= maxR; r++) {
        const tr = document.createElement("tr");
        for (let c = range.s.c; c <= maxC; c++) {
          const key = `${r},${c}`;
          if (skipSet.has(key)) continue;

          const td = document.createElement("td");
          const span = masterMap.get(key);
          if (span) {
            if (span.rowspan > 1) td.rowSpan = span.rowspan;
            if (span.colspan > 1) td.colSpan = span.colspan;
          }

          const addr = window.XLSX.utils.encode_cell({ r, c });
          const cell = sheet[addr];
          if (cell) {
            const formatted = window.XLSX.utils.format_cell(cell);
            td.textContent = formatted;
            if (cell.t === "n") {
              td.classList.add("num");
            }
          } else {
            td.innerHTML = "&nbsp;";
          }
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      table.appendChild(tbody);
      host.appendChild(table);
      document.body.appendChild(host);

      try {
        // Measure row bottom positions (relative to host) before rasterizing for clean multi-page slicing
        const hostRect = host.getBoundingClientRect();
        const rowBottomsPx = Array.from(tbody.querySelectorAll("tr")).map((tr) => {
          const rr = tr.getBoundingClientRect();
          return Math.round(rr.bottom - hostRect.top);
        });

        const renderScale = 2;
        const fullCanvas = await window.html2canvas(host, {
          scale: renderScale,
          backgroundColor: "#ffffff",
          logging: false,
          useCORS: true,
        });

        const margin = 22;
        const availW = pageW - margin * 2;
        const availH = pageH - margin * 2;

        if (fitMode === "single_page") {
          const pngBlob = await new Promise((resolve) =>
            fullCanvas.toBlob(resolve, "image/png")
          );
          const pngBytes = new Uint8Array(await pngBlob.arrayBuffer());
          const img = await outPdf.embedPng(pngBytes);

          const scale = Math.min(availW / img.width, availH / img.height);
          const drawW = img.width * scale;
          const drawH = img.height * scale;

          const pdfPage = outPdf.addPage([pageW, pageH]);
          pdfPage.drawImage(img, {
            x: (pageW - drawW) / 2,
            y: pageH - margin - drawH,
            width: drawW,
            height: drawH,
          });
          pagesAdded++;
        } else {
          // Multi-page slicing aligned to table row boundaries so no text line gets cut in half
          const pxPerPt = fullCanvas.width / availW;
          const maxSlicePx = Math.floor(availH * pxPerPt);
          const rowBottomsScaled = rowBottomsPx.map((y) => Math.round(y * renderScale));

          let yStart = 0;
          while (yStart < fullCanvas.height - 2) {
            let yEnd = Math.min(fullCanvas.height, yStart + maxSlicePx);

            if (yEnd < fullCanvas.height) {
              // Find the lowest row bottom that fits within [yStart + 40, yEnd]
              let bestBreak = -1;
              for (const rb of rowBottomsScaled) {
                if (rb > yStart + 40 && rb <= yEnd) {
                  bestBreak = rb;
                }
              }
              if (bestBreak > yStart) {
                yEnd = bestBreak;
              }
            }

            const sliceH = Math.max(1, yEnd - yStart);
            const sliceCanvas = document.createElement("canvas");
            sliceCanvas.width = fullCanvas.width;
            sliceCanvas.height = sliceH;
            const sCtx = sliceCanvas.getContext("2d");
            sCtx.fillStyle = "#ffffff";
            sCtx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
            sCtx.drawImage(
              fullCanvas,
              0,
              yStart,
              fullCanvas.width,
              sliceH,
              0,
              0,
              fullCanvas.width,
              sliceH
            );

            const pngBlob = await new Promise((resolve) =>
              sliceCanvas.toBlob(resolve, "image/png")
            );
            const pngBytes = new Uint8Array(await pngBlob.arrayBuffer());
            const img = await outPdf.embedPng(pngBytes);

            const scale = Math.min(availW / img.width, availH / img.height);
            const drawW = img.width * scale;
            const drawH = img.height * scale;

            const pdfPage = outPdf.addPage([pageW, pageH]);
            pdfPage.drawImage(img, {
              x: (pageW - drawW) / 2,
              y: pageH - margin - drawH,
              width: drawW,
              height: drawH,
            });
            pagesAdded++;
            yStart = yEnd;
          }
        }
      } finally {
        host.remove();
      }
    }

    if (pagesAdded === 0) {
      throw new Error("ไม่พบข้อมูลในไฟล์ Excel นี้");
    }

    return await outPdf.save();
  }

  // Unified Office/Excel conversion dispatcher (LibreOffice locally OR SheetJS in browser on GitHub Pages)
  async function convertOfficeDocument(rawBytes, filename, fitMode, orientation = "auto") {
    const ext = getExtension(filename);

    if (state.useLocalLibreOffice) {
      return await convertOfficeViaServer(rawBytes, filename, fitMode, orientation);
    }

    if (SPREADSHEET_EXTS.has(ext)) {
      return await convertSpreadsheetInBrowser(rawBytes, filename, fitMode, orientation);
    }

    if (ext === ".txt") {
      return await convertTextInBrowser(rawBytes, orientation);
    }

    throw new Error(
      `บนเว็บออนไลน์รองรับ Excel, CSV, PDF และรูปภาพครับ (สำหรับไฟล์ ${ext} กรุณาบันทึกเป็น PDF ก่อน หรือเปิดผ่าน start.bat ในเครื่อง)`
    );
  }

  // Plain text (.txt) fallback in browser
  async function convertTextInBrowser(rawBytes, orientation = "auto") {
    const text = decodeCsvBytes(rawBytes);
    const isLandscape = orientation === "landscape";
    const pageW = isLandscape ? A4_H : A4_W;
    const pageH = isLandscape ? A4_W : A4_H;

    const host = document.createElement("div");
    host.className = "excel-render-host";
    host.style.width = isLandscape ? "1060px" : "760px";
    host.style.whiteSpace = "pre-wrap";
    host.style.fontSize = "13px";
    host.style.lineHeight = "1.6";
    host.textContent = text;
    document.body.appendChild(host);

    try {
      const canvas = await window.html2canvas(host, {
        scale: 2,
        backgroundColor: "#ffffff",
        logging: false,
      });
      const { PDFDocument } = window.PDFLib;
      const outPdf = await PDFDocument.create();
      const pngBlob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
      const img = await outPdf.embedPng(new Uint8Array(await pngBlob.arrayBuffer()));
      const margin = 28;
      const availW = pageW - margin * 2;
      const availH = pageH - margin * 2;
      const scale = Math.min(availW / img.width, availH / img.height);
      const p = outPdf.addPage([pageW, pageH]);
      p.drawImage(img, {
        x: margin,
        y: pageH - margin - img.height * scale,
        width: img.width * scale,
        height: img.height * scale,
      });
      return await outPdf.save();
    } finally {
      host.remove();
    }
  }

  async function processImageFile(file) {
    const blobUrl = URL.createObjectURL(file);
    try {
      const img = await new Promise((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => reject(new Error("ไม่สามารถอ่านรูปภาพนี้ได้"));
        el.src = blobUrl;
      });

      const width = img.naturalWidth || img.width;
      const height = img.naturalHeight || img.height;

      const canvas = document.createElement("canvas");
      canvas.width = width;
      canvas.height = height;
      const ctx = canvas.getContext("2d");

      const keepPng = file.type === "image/png" || getExtension(file.name) === ".png";
      if (!keepPng) {
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, width, height);
      }
      ctx.drawImage(img, 0, 0, width, height);

      const targetMime = keepPng ? "image/png" : "image/jpeg";
      const outBlob = await new Promise((resolve) =>
        canvas.toBlob(resolve, targetMime, keepPng ? undefined : 0.92)
      );
      const imageBytes = new Uint8Array(await outBlob.arrayBuffer());

      const maxThumb = 360;
      const scale = Math.min(1, maxThumb / Math.max(width, height));
      const tCanvas = document.createElement("canvas");
      tCanvas.width = Math.max(1, Math.round(width * scale));
      tCanvas.height = Math.max(1, Math.round(height * scale));
      const tCtx = tCanvas.getContext("2d");
      tCtx.fillStyle = "#ffffff";
      tCtx.fillRect(0, 0, tCanvas.width, tCanvas.height);
      tCtx.drawImage(canvas, 0, 0, tCanvas.width, tCanvas.height);
      const thumbUrl = tCanvas.toDataURL("image/jpeg", 0.82);

      return { imageBytes, imageMime: targetMime, width, height, thumbUrl };
    } finally {
      URL.revokeObjectURL(blobUrl);
    }
  }

  async function renderPdfPageThumb(pdfJsDoc, pageIndex0, targetWidth = 300) {
    const page = await pdfJsDoc.getPage(pageIndex0 + 1);
    const vp1 = page.getViewport({ scale: 1 });
    const scale = Math.min(1.8, Math.max(0.35, targetWidth / vp1.width));
    const vp = page.getViewport({ scale });

    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.floor(vp.width));
    canvas.height = Math.max(1, Math.floor(vp.height));
    const ctx = canvas.getContext("2d", { alpha: false });
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return canvas.toDataURL("image/jpeg", 0.82);
  }

  async function loadFileIntoDocRecord(file, fitMode, slotOrientation) {
    const ext = getExtension(file.name);

    if (ext === ".pdf" || file.type === "application/pdf") {
      const rawBytes = new Uint8Array(await file.arrayBuffer());
      const pdfJsDoc = await window.pdfjsLib.getDocument({ data: rawBytes.slice() }).promise;
      const pages = [];
      for (let p = 0; p < pdfJsDoc.numPages; p++) {
        const thumbUrl = await renderPdfPageThumb(pdfJsDoc, p, 300);
        pages.push({
          id: nextId("p"),
          sourcePageIndex: p,
          rotation: 0,
          thumbUrl,
        });
      }
      return {
        name: file.name,
        ext: ".pdf",
        size: file.size,
        kind: "pdf",
        rawBytes,
        pdfBytes: rawBytes,
        pdfJsDoc,
        totalSourcePages: pdfJsDoc.numPages,
        fitMode: "default",
        convertedOrientation: "auto",
        pages,
      };
    }

    if (OFFICE_EXTS.has(ext)) {
      const isSheet = SPREADSHEET_EXTS.has(ext);
      const rawBytes = new Uint8Array(await file.arrayBuffer());
      const pdfBytes = await convertOfficeDocument(
        rawBytes,
        file.name,
        fitMode,
        isSheet ? slotOrientation : "auto"
      );
      const pdfJsDoc = await window.pdfjsLib.getDocument({ data: pdfBytes.slice() }).promise;
      const pages = [];
      for (let p = 0; p < pdfJsDoc.numPages; p++) {
        const thumbUrl = await renderPdfPageThumb(pdfJsDoc, p, 300);
        pages.push({
          id: nextId("p"),
          sourcePageIndex: p,
          rotation: 0,
          thumbUrl,
        });
      }
      return {
        name: file.name,
        ext,
        size: file.size,
        kind: isSheet ? "excel" : "office",
        rawBytes,
        pdfBytes,
        pdfJsDoc,
        totalSourcePages: pdfJsDoc.numPages,
        fitMode,
        convertedOrientation: isSheet ? slotOrientation : "auto",
        pages,
      };
    }

    if (IMAGE_EXTS.has(ext) || file.type.startsWith("image/")) {
      const processed = await processImageFile(file);
      return {
        name: file.name,
        ext: ext || ".jpg",
        size: file.size,
        kind: "image",
        rawBytes: null,
        pdfBytes: null,
        pdfJsDoc: null,
        imageBytes: processed.imageBytes,
        imageMime: processed.imageMime,
        totalSourcePages: 1,
        fitMode: "default",
        convertedOrientation: "auto",
        pages: [
          {
            id: nextId("p"),
            sourcePageIndex: 0,
            rotation: 0,
            thumbUrl: processed.thumbUrl,
          },
        ],
      };
    }

    throw new Error(`ไม่รองรับนามสกุลไฟล์ "${ext || file.name}"`);
  }

  async function assignFilesToSlot(slotId, fileList) {
    const incoming = Array.from(fileList || []);
    if (incoming.length === 0) return;

    const fitMode = dom.excelFitMode.value;
    let startIdx = state.slots.findIndex((s) => s.id === slotId);
    if (startIdx === -1) startIdx = state.slots.length;

    let okCount = 0;
    const errors = [];

    for (let i = 0; i < incoming.length; i++) {
      const file = incoming[i];
      let targetSlot;

      if (i === 0 && startIdx < state.slots.length) {
        targetSlot = state.slots[startIdx];
      } else {
        targetSlot = state.slots.find((s, idx) => idx > startIdx && !s.doc);
        if (!targetSlot) {
          targetSlot = createEmptySlot("", "auto");
          state.slots.push(targetSlot);
        }
      }

      const pct = Math.round(((i + 0.3) / incoming.length) * 100);
      setBusy(true, `กำลังนำเข้าไฟล์ (${i + 1}/${incoming.length})`, file.name, pct);

      try {
        targetSlot.doc = await loadFileIntoDocRecord(file, fitMode, targetSlot.orientation);
        okCount++;
      } catch (err) {
        errors.push(`${file.name}: ${err.message || err}`);
      }
    }

    setBusy(false);
    renderSlots();

    if (okCount > 0) {
      showToast(`เพิ่มไฟล์เข้าช่องเรียบร้อยแล้ว (${okCount} ไฟล์)`, "success");
    }
    errors.forEach((e) => showToast(e, "error", 5500));
  }

  async function addMultipleFiles(fileList) {
    const incoming = Array.from(fileList || []);
    if (incoming.length === 0) return;

    const fitMode = dom.excelFitMode.value;
    let okCount = 0;
    const errors = [];

    for (let i = 0; i < incoming.length; i++) {
      const file = incoming[i];
      let targetSlot = state.slots.find((s) => !s.doc);
      if (!targetSlot) {
        targetSlot = createEmptySlot("", "auto");
        state.slots.push(targetSlot);
      }

      const pct = Math.round(((i + 0.3) / incoming.length) * 100);
      setBusy(true, `กำลังนำเข้าไฟล์ (${i + 1}/${incoming.length})`, file.name, pct);

      try {
        targetSlot.doc = await loadFileIntoDocRecord(file, fitMode, targetSlot.orientation);
        okCount++;
      } catch (err) {
        errors.push(`${file.name}: ${err.message || err}`);
      }
    }

    setBusy(false);
    renderSlots();

    if (okCount > 0) {
      showToast(`เพิ่มแล้ว ${okCount} ไฟล์ลงในช่อง`, "success");
    }
    errors.forEach((e) => showToast(e, "error", 5500));
  }

  async function reconvertExcelSlot(slot, newFit, newOrient) {
    const doc = slot.doc;
    if (!doc || !doc.rawBytes || doc.kind !== "excel") return;

    const pdfBytes = await convertOfficeDocument(doc.rawBytes, doc.name, newFit, newOrient);
    const pdfJsDoc = await window.pdfjsLib.getDocument({ data: pdfBytes.slice() }).promise;
    const pages = [];
    for (let p = 0; p < pdfJsDoc.numPages; p++) {
      const thumbUrl = await renderPdfPageThumb(pdfJsDoc, p, 300);
      pages.push({
        id: nextId("p"),
        sourcePageIndex: p,
        rotation: 0,
        thumbUrl,
      });
    }
    doc.pdfBytes = pdfBytes;
    doc.pdfJsDoc = pdfJsDoc;
    doc.totalSourcePages = pdfJsDoc.numPages;
    doc.fitMode = newFit;
    doc.convertedOrientation = newOrient;
    doc.pages = pages;
  }

  async function toggleSlotExcelFit(slotId) {
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot || !slot.doc || !slot.doc.rawBytes) return;

    const doc = slot.doc;
    const newFit = doc.fitMode === "single_page" ? "default" : "single_page";
    setBusy(
      true,
      "กำลังแปลงไฟล์ Excel ใหม่...",
      `${doc.name} (${newFit === "single_page" ? "ย่อชีตพอดี 1 หน้า" : "แบ่งหน้าปกติ"})`,
      50
    );

    try {
      await reconvertExcelSlot(slot, newFit, slot.orientation);
      renderSlots();
      showToast(`แปลง "${doc.name}" ใหม่แล้ว (${doc.pages.length} หน้า)`, "success");
    } catch (err) {
      showToast(`แปลงไฟล์ไม่สำเร็จ: ${err.message}`, "error", 5000);
    } finally {
      setBusy(false);
    }
  }

  async function setSlotOrientation(slotId, newOrientation) {
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot || slot.orientation === newOrientation) return;

    slot.orientation = newOrientation;

    if (slot.doc && slot.doc.kind === "excel" && slot.doc.convertedOrientation !== newOrientation) {
      setBusy(
        true,
        `กำลังจัดหน้า Excel เป็น${orientationLabel(newOrientation)}...`,
        slot.doc.name,
        50
      );
      try {
        await reconvertExcelSlot(slot, slot.doc.fitMode, newOrientation);
        showToast(
          `ปรับ "${slot.doc.name}" เป็น${orientationLabel(newOrientation)}แล้ว (${slot.doc.pages.length} หน้า)`,
          "success",
          2600
        );
      } catch (err) {
        showToast(`แปลงไฟล์ไม่สำเร็จ: ${err.message}`, "error", 5000);
      } finally {
        setBusy(false);
      }
    }
    renderSlots();
  }

  async function setAllSlotsOrientation(newOrientation) {
    const excelNeedReconvert = [];
    for (const s of state.slots) {
      s.orientation = newOrientation;
      if (s.doc && s.doc.kind === "excel" && s.doc.convertedOrientation !== newOrientation) {
        excelNeedReconvert.push(s);
      }
    }

    if (excelNeedReconvert.length > 0) {
      for (let i = 0; i < excelNeedReconvert.length; i++) {
        const s = excelNeedReconvert[i];
        setBusy(
          true,
          `กำลังปรับหน้า Excel เป็น${orientationLabel(newOrientation)} (${i + 1}/${excelNeedReconvert.length})`,
          s.doc.name,
          Math.round(((i + 0.4) / excelNeedReconvert.length) * 100)
        );
        try {
          await reconvertExcelSlot(s, s.doc.fitMode, newOrientation);
        } catch (err) {
          showToast(`${s.doc.name}: ${err.message}`, "error", 5000);
        }
      }
      setBusy(false);
    }

    renderSlots();
    showToast(`ตั้งค่าทุกช่องเป็น "${orientationLabel(newOrientation)}" แล้ว`, "info", 2200);
  }

  // Slot list actions
  function moveSlot(slotId, delta) {
    const idx = state.slots.findIndex((s) => s.id === slotId);
    const nextIdx = idx + delta;
    if (idx === -1 || nextIdx < 0 || nextIdx >= state.slots.length) return;
    const [item] = state.slots.splice(idx, 1);
    state.slots.splice(nextIdx, 0, item);
    renderSlots();
  }

  function reorderSlot(fromSlotId, toSlotId, placeAfter) {
    if (fromSlotId === toSlotId) return;
    const fromIdx = state.slots.findIndex((s) => s.id === fromSlotId);
    if (fromIdx === -1) return;
    const [moved] = state.slots.splice(fromIdx, 1);
    let toIdx = state.slots.findIndex((s) => s.id === toSlotId);
    if (toIdx === -1) toIdx = state.slots.length;
    if (placeAfter) toIdx += 1;
    state.slots.splice(toIdx, 0, moved);
    renderSlots();
  }

  function clearFileInSlot(slotId) {
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot) return;
    slot.doc = null;
    renderSlots();
  }

  function deleteSlot(slotId) {
    if (state.slots.length <= 1) {
      state.slots[0].doc = null;
      renderSlots();
      return;
    }
    state.slots = state.slots.filter((s) => s.id !== slotId);
    renderSlots();
  }

  function clearAllSlots() {
    state.slots = createDefaultInitialSlots();
    renderSlots();
    showToast("ล้างเอกสารทุกช่องแล้ว", "info");
  }

  function rotateSlotAllPages(slotId, delta) {
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot || !slot.doc) return;
    slot.doc.pages.forEach((p) => {
      p.rotation = (p.rotation + delta + 360) % 360;
    });
    renderSlots();
  }

  // Render Slots
  function renderSlots() {
    dom.slotsList.innerHTML = "";
    const frag = document.createDocumentFragment();

    let filledFilesCount = 0;
    let totalPagesCount = 0;

    state.slots.forEach((slot, idx) => {
      const slotNumber = idx + 1;
      const isFilled = Boolean(slot.doc);

      const card = document.createElement("div");
      card.className = `slot-card ${isFilled ? "is-filled" : "is-empty"}`;
      card.dataset.slotId = slot.id;
      card.draggable = true;

      const header = document.createElement("div");
      header.className = "slot-header";

      const hLeft = document.createElement("div");
      hLeft.className = "slot-header-left";

      const grip = document.createElement("span");
      grip.className = "drag-grip";
      grip.textContent = "⋮⋮";
      grip.title = "ลากเพื่อสลับลำดับช่อง";

      const numBadge = document.createElement("span");
      numBadge.className = "slot-number-badge";
      numBadge.textContent = `ช่องที่ ${slotNumber}`;

      const labelInput = document.createElement("input");
      labelInput.type = "text";
      labelInput.className = "slot-label-input";
      labelInput.placeholder = "ตั้งชื่อช่อง (ไม่บังคับ)";
      labelInput.value = slot.label || "";
      labelInput.addEventListener("click", (e) => e.stopPropagation());
      labelInput.addEventListener("mousedown", (e) => e.stopPropagation());
      labelInput.addEventListener("input", () => {
        slot.label = labelInput.value;
      });

      hLeft.append(grip, numBadge, labelInput);

      const hRight = document.createElement("div");
      hRight.className = "slot-header-right";

      const orientGroup = document.createElement("div");
      orientGroup.className = "slot-orient-group";
      orientGroup.setAttribute("role", "radiogroup");
      orientGroup.setAttribute("aria-label", `ทิศทางหน้ากระดาษ ช่องที่ ${slotNumber}`);

      const orientOptions = [
        { val: "auto", text: "อัตโนมัติ", icon: "" },
        { val: "portrait", text: "แนวตั้ง", icon: "orient-portrait" },
        { val: "landscape", text: "แนวนอน", icon: "orient-landscape" },
      ];

      for (const opt of orientOptions) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `slot-orient-btn${slot.orientation === opt.val ? " active" : ""}`;
        btn.dataset.orient = opt.val;
        btn.setAttribute("aria-checked", String(slot.orientation === opt.val));
        if (opt.icon) {
          btn.innerHTML = `<span class="orient-icon ${opt.icon}" aria-hidden="true"></span>${opt.text}`;
        } else {
          btn.textContent = opt.text;
        }
        btn.addEventListener("click", (e) => {
          e.stopPropagation();
          setSlotOrientation(slot.id, opt.val);
        });
        orientGroup.appendChild(btn);
      }

      const orderBtns = document.createElement("div");
      orderBtns.className = "slot-order-btns";

      const btnUp = document.createElement("button");
      btnUp.className = "btn btn-secondary btn-icon";
      btnUp.type = "button";
      btnUp.textContent = "▲";
      btnUp.title = "ย้ายช่องขึ้น";
      btnUp.disabled = idx === 0;
      btnUp.addEventListener("click", (e) => {
        e.stopPropagation();
        moveSlot(slot.id, -1);
      });

      const btnDown = document.createElement("button");
      btnDown.className = "btn btn-secondary btn-icon";
      btnDown.type = "button";
      btnDown.textContent = "▼";
      btnDown.title = "ย้ายช่องลง";
      btnDown.disabled = idx === state.slots.length - 1;
      btnDown.addEventListener("click", (e) => {
        e.stopPropagation();
        moveSlot(slot.id, 1);
      });

      const btnDelSlot = document.createElement("button");
      btnDelSlot.className = "btn btn-ghost btn-danger-ghost btn-icon";
      btnDelSlot.type = "button";
      btnDelSlot.textContent = "✕";
      btnDelSlot.title = "ลบช่องนี้";
      btnDelSlot.addEventListener("click", (e) => {
        e.stopPropagation();
        deleteSlot(slot.id);
      });

      orderBtns.append(btnUp, btnDown, btnDelSlot);
      hRight.append(orientGroup, orderBtns);
      header.append(hLeft, hRight);
      card.appendChild(header);

      if (!isFilled) {
        const body = document.createElement("div");
        body.className = "slot-drop-body";
        body.tabIndex = 0;
        body.setAttribute("role", "button");

        const txt = document.createElement("div");
        txt.className = "drop-body-text";
        txt.innerHTML = `
          <strong>คลิกเพื่อเลือกไฟล์ หรือลากไฟล์มาวางในช่องนี้</strong>
          <span class="badge badge-excel">Excel</span>
          <span class="badge badge-pdf">PDF</span>
          <span class="badge badge-image">รูปภาพ</span>
        `;

        const btnPick = document.createElement("button");
        btnPick.className = "btn btn-sm btn-secondary";
        btnPick.type = "button";
        btnPick.textContent = "เลือกไฟล์";
        btnPick.addEventListener("click", (e) => {
          e.stopPropagation();
          openPickerForSlot(slot.id);
        });

        body.append(txt, btnPick);
        body.addEventListener("click", () => openPickerForSlot(slot.id));
        body.addEventListener("keydown", (e) => {
          if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            openPickerForSlot(slot.id);
          }
        });
        card.appendChild(body);
      } else {
        const doc = slot.doc;
        filledFilesCount++;
        totalPagesCount += doc.pages.length;

        const body = document.createElement("div");
        body.className = "slot-filled-body";

        const left = document.createElement("div");
        left.className = "filled-info-left";

        const firstPage = doc.pages[0];
        const thumbBox = document.createElement("div");
        thumbBox.className = "slot-thumb-box";
        thumbBox.title = "คลิกเพื่อดูตัวอย่าง";
        if (firstPage && firstPage.thumbUrl) {
          const img = document.createElement("img");
          img.className = "slot-thumb-img";
          img.src = firstPage.thumbUrl;
          img.alt = "";
          img.style.transform = `rotate(${firstPage.rotation}deg)`;
          thumbBox.appendChild(img);
        }
        thumbBox.addEventListener("click", (e) => {
          e.stopPropagation();
          if (doc.pages.length > 1) openPagesModal(slot.id);
          else if (firstPage) openZoomModal(slot.id, firstPage.id);
        });

        const info = document.createElement("div");
        info.className = "slot-info";

        const nameRow = document.createElement("div");
        nameRow.className = "slot-filename-row";

        const badgeMap = {
          pdf: ["badge-pdf", "PDF"],
          excel: ["badge-excel", "EXCEL"],
          image: ["badge-image", "รูปภาพ"],
          office: ["badge-office", "OFFICE"],
        };
        const [bClass, bText] = badgeMap[doc.kind] || ["badge-office", "FILE"];
        const badge = document.createElement("span");
        badge.className = `badge ${bClass}`;
        badge.textContent = bText;

        const nameEl = document.createElement("span");
        nameEl.className = "slot-filename";
        nameEl.textContent = doc.name;
        nameEl.title = doc.name;

        nameRow.append(badge, nameEl);

        const meta = document.createElement("div");
        meta.className = "slot-meta";
        const pageInfo =
          doc.pages.length < doc.totalSourcePages
            ? `เลือกใช้ ${doc.pages.length} / ${doc.totalSourcePages} หน้า`
            : `${doc.pages.length} หน้า`;
        meta.innerHTML = `<strong>${pageInfo}</strong><span>•</span><span>${formatBytes(doc.size)}</span>`;
        if (doc.kind === "excel") {
          meta.innerHTML += `<span>•</span><span>${
            doc.fitMode === "single_page" ? "พอดี 1 หน้า" : "แบ่งหน้าปกติ"
          }</span>`;
        }

        info.append(nameRow, meta);
        left.append(thumbBox, info);

        const actions = document.createElement("div");
        actions.className = "slot-file-actions";

        if (doc.kind === "excel") {
          const btnFit = document.createElement("button");
          btnFit.className = "btn btn-sm btn-secondary";
          btnFit.type = "button";
          btnFit.textContent = doc.fitMode === "single_page" ? "แบ่งหน้าปกติ" : "ย่อพอดี 1 หน้า";
          btnFit.addEventListener("click", (e) => {
            e.stopPropagation();
            toggleSlotExcelFit(slot.id);
          });
          actions.appendChild(btnFit);
        }

        if (doc.kind === "image") {
          const btnRot = document.createElement("button");
          btnRot.className = "btn btn-sm btn-secondary";
          btnRot.type = "button";
          btnRot.textContent = "↻ หมุนรูป";
          btnRot.addEventListener("click", (e) => {
            e.stopPropagation();
            rotateSlotAllPages(slot.id, 90);
          });
          actions.appendChild(btnRot);
        } else {
          const btnManage = document.createElement("button");
          btnManage.className = "btn btn-sm btn-secondary";
          btnManage.type = "button";
          btnManage.textContent = "จัดการหน้า";
          btnManage.addEventListener("click", (e) => {
            e.stopPropagation();
            openPagesModal(slot.id);
          });
          actions.appendChild(btnManage);
        }

        const btnReplace = document.createElement("button");
        btnReplace.className = "btn btn-sm btn-ghost";
        btnReplace.type = "button";
        btnReplace.textContent = "เปลี่ยนไฟล์";
        btnReplace.addEventListener("click", (e) => {
          e.stopPropagation();
          openPickerForSlot(slot.id);
        });

        const btnClearFile = document.createElement("button");
        btnClearFile.className = "btn btn-sm btn-ghost btn-danger-ghost";
        btnClearFile.type = "button";
        btnClearFile.textContent = "เอาไฟล์ออก";
        btnClearFile.addEventListener("click", (e) => {
          e.stopPropagation();
          clearFileInSlot(slot.id);
        });

        actions.append(btnReplace, btnClearFile);
        body.append(left, actions);
        card.appendChild(body);
      }

      card.addEventListener("dragstart", (e) => {
        if (document.activeElement === labelInput) {
          e.preventDefault();
          return;
        }
        state.dragKind = "slot";
        state.dragId = slot.id;
        card.classList.add("dragging");
        e.dataTransfer.effectAllowed = "move";
        e.dataTransfer.setData("text/plain", slot.id);
      });

      card.addEventListener("dragend", () => {
        state.dragKind = null;
        state.dragId = null;
        card.classList.remove("dragging");
        clearSlotDragClasses();
      });

      card.addEventListener("dragover", (e) => {
        if (state.dragKind === "slot" && state.dragId !== slot.id) {
          e.preventDefault();
          e.dataTransfer.dropEffect = "move";
          const rect = card.getBoundingClientRect();
          const isAfter = e.clientY > rect.top + rect.height / 2;
          card.classList.toggle("drag-over-before", !isAfter);
          card.classList.toggle("drag-over-after", isAfter);
        } else if (!state.dragKind && isExternalFileEvent(e)) {
          e.preventDefault();
          e.stopPropagation();
          e.dataTransfer.dropEffect = "copy";
          card.classList.add("slot-drag-over");
        }
      });

      card.addEventListener("dragleave", () => {
        card.classList.remove("drag-over-before", "drag-over-after", "slot-drag-over");
      });

      card.addEventListener("drop", (e) => {
        if (state.dragKind === "slot") {
          e.preventDefault();
          e.stopPropagation();
          const rect = card.getBoundingClientRect();
          const isAfter = e.clientY > rect.top + rect.height / 2;
          const fromId = state.dragId;
          clearSlotDragClasses();
          if (fromId && fromId !== slot.id) {
            reorderSlot(fromId, slot.id, isAfter);
          }
          return;
        }
        if (!state.dragKind && e.dataTransfer && e.dataTransfer.files.length > 0) {
          e.preventDefault();
          e.stopPropagation();
          clearSlotDragClasses();
          assignFilesToSlot(slot.id, e.dataTransfer.files);
        }
      });

      frag.appendChild(card);
    });

    dom.slotsList.appendChild(frag);

    const hasPages = totalPagesCount > 0;
    dom.btnClearAll.disabled = filledFilesCount === 0;
    dom.btnMergeDownload.disabled = !hasPages;
    dom.btnPreviewMerged.disabled = !hasPages;
    dom.btnMergeLabel.textContent = hasPages
      ? `รวมเป็น PDF เดียว (${filledFilesCount} ไฟล์ • ${totalPagesCount} หน้า)`
      : "รวมเป็น PDF เดียว";
  }

  function clearSlotDragClasses() {
    dom.slotsList
      .querySelectorAll(".drag-over-before, .drag-over-after, .slot-drag-over")
      .forEach((el) =>
        el.classList.remove("drag-over-before", "drag-over-after", "slot-drag-over")
      );
  }

  function openPickerForSlot(slotId) {
    state.activeSlotIdForPicker = slotId;
    dom.slotFileInput.value = "";
    dom.slotFileInput.click();
  }

  // Slot Page Manager Modal
  function openPagesModal(slotId) {
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot || !slot.doc) return;
    state.activePagesModalSlotId = slotId;
    dom.pagesModal.classList.remove("hidden");
    renderPagesModal();
  }

  function closePagesModal() {
    state.activePagesModalSlotId = null;
    dom.pagesModal.classList.add("hidden");
    renderSlots();
  }

  function renderPagesModal() {
    const slot = state.slots.find((s) => s.id === state.activePagesModalSlotId);
    if (!slot || !slot.doc) {
      closePagesModal();
      return;
    }

    const doc = slot.doc;
    dom.pagesModalTitle.textContent = `จัดการหน้า — ${doc.name}`;
    const missing = Math.max(0, doc.totalSourcePages - doc.pages.length);
    dom.btnRestoreSlotPages.classList.toggle("hidden", missing === 0);
    if (missing > 0) {
      dom.btnRestoreSlotPages.textContent = `กู้คืน ${missing} หน้าที่ลบ`;
    }

    dom.modalPagesGrid.innerHTML = "";
    const frag = document.createDocumentFragment();

    doc.pages.forEach((page, idx) => {
      const card = document.createElement("div");
      card.className = "mini-page-card";
      card.draggable = true;

      const top = document.createElement("div");
      top.className = "mini-page-top";

      const label = document.createElement("span");
      label.textContent = `หน้า ${idx + 1}`;

      const btns = document.createElement("div");
      btns.className = "mini-page-btns";

      const bLeft = document.createElement("button");
      bLeft.className = "icon-btn";
      bLeft.type = "button";
      bLeft.title = "หมุนซ้าย 90°";
      bLeft.textContent = "↺";
      bLeft.addEventListener("click", (e) => {
        e.stopPropagation();
        page.rotation = (page.rotation + 270) % 360;
        renderPagesModal();
      });

      const bRight = document.createElement("button");
      bRight.className = "icon-btn";
      bRight.type = "button";
      bRight.title = "หมุนขวา 90°";
      bRight.textContent = "↻";
      bRight.addEventListener("click", (e) => {
        e.stopPropagation();
        page.rotation = (page.rotation + 90) % 360;
        renderPagesModal();
      });

      const bDel = document.createElement("button");
      bDel.className = "icon-btn danger";
      bDel.type = "button";
      bDel.title = "ลบหน้านี้";
      bDel.textContent = "✕";
      bDel.addEventListener("click", (e) => {
        e.stopPropagation();
        if (doc.pages.length <= 1) {
          showToast("ต้องเหลืออย่างน้อย 1 หน้า (หากต้องการเอาไฟล์ออกให้กด เอาไฟล์ออก ที่ช่อง)", "info");
          return;
        }
        doc.pages.splice(idx, 1);
        renderPagesModal();
      });

      btns.append(bLeft, bRight, bDel);
      top.append(label, btns);

      const stage = document.createElement("div");
      stage.className = "mini-page-stage";
      stage.title = "คลิกเพื่อดูขยาย";
      stage.addEventListener("click", () => openZoomModal(slot.id, page.id));

      const img = document.createElement("img");
      img.src = page.thumbUrl || "";
      img.style.transform = `rotate(${page.rotation}deg)`;
      if (page.rotation === 90 || page.rotation === 270) {
        img.style.maxWidth = "76%";
        img.style.maxHeight = "76%";
      }
      stage.appendChild(img);

      if (page.rotation !== 0) {
        const rb = document.createElement("span");
        rb.className = "rot-badge";
        rb.textContent = `${page.rotation}°`;
        stage.appendChild(rb);
      }

      card.append(top, stage);

      card.addEventListener("dragstart", (e) => {
        state.dragKind = "modal-page";
        state.dragId = page.id;
        card.classList.add("dragging");
        e.dataTransfer.effectAllowed = "move";
      });

      card.addEventListener("dragend", () => {
        state.dragKind = null;
        state.dragId = null;
        card.classList.remove("dragging");
        dom.modalPagesGrid
          .querySelectorAll(".drag-over-before, .drag-over-after")
          .forEach((el) => el.classList.remove("drag-over-before", "drag-over-after"));
      });

      card.addEventListener("dragover", (e) => {
        if (state.dragKind !== "modal-page" || state.dragId === page.id) return;
        e.preventDefault();
        const rect = card.getBoundingClientRect();
        const isAfter = e.clientX > rect.left + rect.width / 2;
        card.classList.toggle("drag-over-before", !isAfter);
        card.classList.toggle("drag-over-after", isAfter);
      });

      card.addEventListener("dragleave", () => {
        card.classList.remove("drag-over-before", "drag-over-after");
      });

      card.addEventListener("drop", (e) => {
        if (state.dragKind !== "modal-page") return;
        e.preventDefault();
        e.stopPropagation();
        const rect = card.getBoundingClientRect();
        const isAfter = e.clientX > rect.left + rect.width / 2;
        const fromIdx = doc.pages.findIndex((p) => p.id === state.dragId);
        if (fromIdx === -1) return;
        const [moved] = doc.pages.splice(fromIdx, 1);
        let toIdx = doc.pages.findIndex((p) => p.id === page.id);
        if (toIdx === -1) toIdx = doc.pages.length;
        if (isAfter) toIdx += 1;
        doc.pages.splice(toIdx, 0, moved);
        renderPagesModal();
      });

      frag.appendChild(card);
    });

    dom.modalPagesGrid.appendChild(frag);
  }

  async function restoreAllPagesInActiveModal() {
    const slot = state.slots.find((s) => s.id === state.activePagesModalSlotId);
    if (!slot || !slot.doc) return;
    const doc = slot.doc;
    const existing = new Set(doc.pages.map((p) => p.sourcePageIndex));
    for (let p = 0; p < doc.totalSourcePages; p++) {
      if (!existing.has(p)) {
        const thumbUrl = doc.pdfJsDoc ? await renderPdfPageThumb(doc.pdfJsDoc, p, 300) : "";
        doc.pages.push({
          id: nextId("p"),
          sourcePageIndex: p,
          rotation: 0,
          thumbUrl,
        });
      }
    }
    doc.pages.sort((a, b) => a.sourcePageIndex - b.sourcePageIndex);
    renderPagesModal();
    showToast("กู้คืนหน้าทั้งหมดของไฟล์นี้แล้ว", "success");
  }

  // Zoom Modal
  async function openZoomModal(slotId, pageId) {
    state.activeZoomTarget = { slotId, pageId };
    dom.zoomModal.classList.remove("hidden");
    await renderZoomModal();
  }

  function closeZoomModal() {
    state.activeZoomTarget = null;
    dom.zoomModal.classList.add("hidden");
  }

  async function renderZoomModal() {
    if (!state.activeZoomTarget) return;
    const { slotId, pageId } = state.activeZoomTarget;
    const slot = state.slots.find((s) => s.id === slotId);
    if (!slot || !slot.doc) return closeZoomModal();
    const doc = slot.doc;
    const pageIdx = doc.pages.findIndex((p) => p.id === pageId);
    if (pageIdx === -1) return closeZoomModal();
    const page = doc.pages[pageIdx];

    dom.zoomModalTitle.textContent = doc.name;
    dom.zoomModalSubtitle.textContent = `หน้า ${pageIdx + 1} / ${doc.pages.length} • ${orientationLabel(
      slot.orientation
    )}${page.rotation ? ` • หมุน ${page.rotation}°` : ""}`;

    dom.zoomLoading.classList.remove("hidden");
    const canvas = dom.zoomCanvas;
    const ctx = canvas.getContext("2d");

    try {
      if (doc.pdfJsDoc) {
        const pdfPage = await doc.pdfJsDoc.getPage(page.sourcePageIndex + 1);
        const totalRot = ((pdfPage.rotate || 0) + page.rotation) % 360;
        const baseVp = pdfPage.getViewport({ scale: 1, rotation: totalRot });
        const scale = Math.min(2.2, 1100 / Math.max(baseVp.width, baseVp.height));
        const vp = pdfPage.getViewport({ scale, rotation: totalRot });

        canvas.width = Math.max(1, Math.floor(vp.width));
        canvas.height = Math.max(1, Math.floor(vp.height));
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await pdfPage.render({ canvasContext: ctx, viewport: vp }).promise;
      } else if (doc.imageBytes) {
        const blob = new Blob([doc.imageBytes], { type: doc.imageMime });
        const url = URL.createObjectURL(blob);
        try {
          const img = await new Promise((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = reject;
            el.src = url;
          });
          const rot = page.rotation;
          const swapped = rot === 90 || rot === 270;
          const scale = Math.min(1, 1200 / Math.max(img.width, img.height));
          const drawW = Math.round(img.width * scale);
          const drawH = Math.round(img.height * scale);

          canvas.width = swapped ? drawH : drawW;
          canvas.height = swapped ? drawW : drawH;
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.save();
          ctx.translate(canvas.width / 2, canvas.height / 2);
          ctx.rotate((rot * Math.PI) / 180);
          ctx.drawImage(img, -drawW / 2, -drawH / 2, drawW, drawH);
          ctx.restore();
        } finally {
          URL.revokeObjectURL(url);
        }
      }
    } finally {
      dom.zoomLoading.classList.add("hidden");
    }
  }

  function rotateZoomTarget(delta) {
    if (!state.activeZoomTarget) return;
    const { slotId, pageId } = state.activeZoomTarget;
    const slot = state.slots.find((s) => s.id === slotId);
    const page = slot?.doc?.pages.find((p) => p.id === pageId);
    if (!page) return;
    page.rotation = (page.rotation + delta + 360) % 360;
    renderZoomModal();
    if (state.activePagesModalSlotId === slotId) renderPagesModal();
    renderSlots();
  }

  // Merge all filled slots in order into a single PDF
  async function buildMergedPdfBytes() {
    const filledSlots = state.slots.filter((s) => s.doc && s.doc.pages.length > 0);
    if (filledSlots.length === 0) {
      throw new Error("กรุณาใส่ไฟล์อย่างน้อย 1 ช่องก่อนรวมเป็น PDF");
    }

    const { PDFDocument, StandardFonts, rgb, degrees } = window.PDFLib;
    const outDoc = await PDFDocument.create();
    const imageMode = dom.imageSizeMode.value;
    const shouldNumber = dom.addPageNumbers.checked;

    const totalPages = filledSlots.reduce((acc, s) => acc + s.doc.pages.length, 0);
    let donePages = 0;

    for (const slot of filledSlots) {
      const doc = slot.doc;
      const effOrient = slot.orientation || "auto";

      if (doc.kind === "image") {
        const embedded =
          doc.imageMime === "image/png"
            ? await outDoc.embedPng(doc.imageBytes)
            : await outDoc.embedJpg(doc.imageBytes);

        const imgW = embedded.width;
        const imgH = embedded.height;

        for (const item of doc.pages) {
          donePages++;
          setBusy(
            true,
            "กำลังรวมไฟล์ PDF...",
            `กำลังเพิ่มหน้า ${donePages} / ${totalPages} (${doc.name})`,
            Math.round((donePages / totalPages) * 90)
          );

          const rot = ((item.rotation || 0) % 360 + 360) % 360;
          const isRot90 = rot === 90 || rot === 270;
          const effImgW = isRot90 ? imgH : imgW;
          const effImgH = isRot90 ? imgW : imgH;

          let pageW = A4_W;
          let pageH = A4_H;
          let margin = imageMode === "a4-fill" ? 0 : 24;

          if (effOrient === "portrait") {
            pageW = A4_W;
            pageH = A4_H;
          } else if (effOrient === "landscape") {
            pageW = A4_H;
            pageH = A4_W;
          } else if (imageMode === "original") {
            pageW = effImgW;
            pageH = effImgH;
            margin = 0;
          } else if (effImgW > effImgH) {
            pageW = A4_H;
            pageH = A4_W;
          }

          const page = outDoc.addPage([pageW, pageH]);
          const availW = Math.max(10, pageW - margin * 2);
          const availH = Math.max(10, pageH - margin * 2);
          const scale = Math.min(availW / effImgW, availH / effImgH);
          const drawW = imgW * scale;
          const drawH = imgH * scale;

          if (rot === 0) {
            page.drawImage(embedded, {
              x: (pageW - drawW) / 2,
              y: (pageH - drawH) / 2,
              width: drawW,
              height: drawH,
            });
          } else if (rot === 90) {
            page.drawImage(embedded, {
              x: (pageW - drawH) / 2,
              y: (pageH + drawW) / 2,
              width: drawW,
              height: drawH,
              rotate: degrees(-90),
            });
          } else if (rot === 180) {
            page.drawImage(embedded, {
              x: (pageW + drawW) / 2,
              y: (pageH + drawH) / 2,
              width: drawW,
              height: drawH,
              rotate: degrees(180),
            });
          } else if (rot === 270) {
            page.drawImage(embedded, {
              x: (pageW + drawH) / 2,
              y: (pageH - drawW) / 2,
              width: drawW,
              height: drawH,
              rotate: degrees(90),
            });
          }
        }
      } else {
        const srcDoc = await PDFDocument.load(doc.pdfBytes, { ignoreEncryption: true });
        for (const item of doc.pages) {
          donePages++;
          setBusy(
            true,
            "กำลังรวมไฟล์ PDF...",
            `กำลังเพิ่มหน้า ${donePages} / ${totalPages} (${doc.name})`,
            Math.round((donePages / totalPages) * 90)
          );

          const srcPage = srcDoc.getPage(item.sourcePageIndex);
          const { width: rawW, height: rawH } = srcPage.getSize();
          const baseRot = ((srcPage.getRotation().angle || 0) % 360 + 360) % 360;
          const totalRot = (baseRot + (item.rotation || 0)) % 360;
          const isSwapped = totalRot === 90 || totalRot === 270;
          const effW = isSwapped ? rawH : rawW;
          const effH = isSwapped ? rawW : rawH;
          const currentlyLandscape = effW > effH;

          const needsPortraitRefit = effOrient === "portrait" && currentlyLandscape;
          const needsLandscapeRefit = effOrient === "landscape" && !currentlyLandscape;

          if (!needsPortraitRefit && !needsLandscapeRefit) {
            const [copied] = await outDoc.copyPages(srcDoc, [item.sourcePageIndex]);
            if (item.rotation) {
              const existingAngle = copied.getRotation().angle || 0;
              copied.setRotation(degrees((existingAngle + item.rotation) % 360));
            }
            outDoc.addPage(copied);
          } else {
            const targetW = effOrient === "landscape" ? A4_H : A4_W;
            const targetH = effOrient === "landscape" ? A4_W : A4_H;
            const margin = 16;
            const embeddedPage = await outDoc.embedPage(srcPage);
            const newPage = outDoc.addPage([targetW, targetH]);

            const availW = targetW - margin * 2;
            const availH = targetH - margin * 2;
            const scale = Math.min(availW / effW, availH / effH);
            const drawW = rawW * scale;
            const drawH = rawH * scale;

            if (totalRot === 0) {
              newPage.drawPage(embeddedPage, {
                x: (targetW - drawW) / 2,
                y: (targetH - drawH) / 2,
                width: drawW,
                height: drawH,
              });
            } else if (totalRot === 90) {
              newPage.drawPage(embeddedPage, {
                x: (targetW - drawH) / 2,
                y: (targetH + drawW) / 2,
                width: drawW,
                height: drawH,
                rotate: degrees(-90),
              });
            } else if (totalRot === 180) {
              newPage.drawPage(embeddedPage, {
                x: (targetW + drawW) / 2,
                y: (targetH + drawH) / 2,
                width: drawW,
                height: drawH,
                rotate: degrees(180),
              });
            } else if (totalRot === 270) {
              newPage.drawPage(embeddedPage, {
                x: (targetW + drawH) / 2,
                y: (targetH - drawW) / 2,
                width: drawW,
                height: drawH,
                rotate: degrees(90),
              });
            }
          }
        }
      }
    }

    if (shouldNumber) {
      const font = await outDoc.embedFont(StandardFonts.Helvetica);
      const outPages = outDoc.getPages();
      const totalOut = outPages.length;
      const fontSize = 10;

      for (let i = 0; i < totalOut; i++) {
        const p = outPages[i];
        const label = `${i + 1} / ${totalOut}`;
        const textW = font.widthOfTextAtSize(label, fontSize);
        const { width, height } = p.getSize();
        const rot = ((p.getRotation().angle || 0) % 360 + 360) % 360;
        const pad = 16;

        let x, y, textRot;
        if (rot === 90) {
          x = width - pad;
          y = (height - textW) / 2;
          textRot = degrees(90);
        } else if (rot === 180) {
          x = (width + textW) / 2;
          y = height - pad;
          textRot = degrees(180);
        } else if (rot === 270) {
          x = pad;
          y = (height + textW) / 2;
          textRot = degrees(270);
        } else {
          x = (width - textW) / 2;
          y = pad;
          textRot = degrees(0);
        }

        if (rot === 0) {
          p.drawRectangle({
            x: x - 6,
            y: y - 3,
            width: textW + 12,
            height: fontSize + 6,
            color: rgb(1, 1, 1),
            opacity: 0.85,
          });
        }
        p.drawText(label, {
          x,
          y,
          size: fontSize,
          font,
          color: rgb(0.25, 0.28, 0.35),
          rotate: textRot,
        });
      }
    }

    setBusy(true, "กำลังบันทึกไฟล์ PDF...", "ใกล้เสร็จแล้ว...", 96);
    return await outDoc.save();
  }

  async function handleMergeDownload() {
    try {
      const pdfBytes = await buildMergedPdfBytes();
      const rawName = (dom.outputFilename.value || "").trim() || defaultOutputName();
      const finalName = rawName.toLowerCase().endsWith(".pdf") ? rawName : `${rawName}.pdf`;

      const blob = new Blob([pdfBytes], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = finalName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);

      showToast(
        `รวมและดาวน์โหลด "${finalName}" สำเร็จ! (${formatBytes(pdfBytes.length)})`,
        "success",
        4500
      );
    } catch (err) {
      showToast(`เกิดข้อผิดพลาด: ${err.message}`, "error", 5500);
    } finally {
      setBusy(false);
    }
  }

  async function handlePreviewMerged() {
    try {
      const pdfBytes = await buildMergedPdfBytes();
      const blob = new Blob([pdfBytes], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      window.open(url, "_blank", "noopener");
    } catch (err) {
      showToast(`ไม่สามารถสร้างตัวอย่างได้: ${err.message}`, "error", 5000);
    } finally {
      setBusy(false);
    }
  }

  function isExternalFileEvent(e) {
    return (
      !state.dragKind &&
      e.dataTransfer &&
      Array.from(e.dataTransfer.types || []).includes("Files")
    );
  }

  function init() {
    dom.outputFilename.value = defaultOutputName();
    state.slots = createDefaultInitialSlots();

    dom.btnPickMulti.addEventListener("click", () => {
      dom.multiFileInput.value = "";
      dom.multiFileInput.click();
    });

    dom.multiFileInput.addEventListener("change", () => {
      if (dom.multiFileInput.files?.length) {
        addMultipleFiles(dom.multiFileInput.files);
      }
    });

    dom.slotFileInput.addEventListener("change", () => {
      if (dom.slotFileInput.files?.length && state.activeSlotIdForPicker) {
        assignFilesToSlot(state.activeSlotIdForPicker, dom.slotFileInput.files);
      }
      state.activeSlotIdForPicker = null;
    });

    const addEmptySlot = () => {
      state.slots.push(createEmptySlot("", "auto"));
      renderSlots();
    };
    dom.btnAddSlotTop.addEventListener("click", addEmptySlot);
    dom.btnAddSlotBottom.addEventListener("click", addEmptySlot);
    dom.btnClearAll.addEventListener("click", clearAllSlots);

    dom.btnAllAuto.addEventListener("click", () => setAllSlotsOrientation("auto"));
    dom.btnAllPortrait.addEventListener("click", () => setAllSlotsOrientation("portrait"));
    dom.btnAllLandscape.addEventListener("click", () => setAllSlotsOrientation("landscape"));

    // Settings popover
    dom.btnToggleSettings.addEventListener("click", (e) => {
      e.stopPropagation();
      const isHidden = dom.settingsPopover.classList.toggle("hidden");
      dom.btnToggleSettings.setAttribute("aria-expanded", String(!isHidden));
    });
    document.addEventListener("click", (e) => {
      if (
        !dom.settingsPopover.classList.contains("hidden") &&
        !dom.settingsPopover.contains(e.target) &&
        e.target !== dom.btnToggleSettings
      ) {
        dom.settingsPopover.classList.add("hidden");
        dom.btnToggleSettings.setAttribute("aria-expanded", "false");
      }
    });

    dom.btnMergeDownload.addEventListener("click", handleMergeDownload);
    dom.btnPreviewMerged.addEventListener("click", handlePreviewMerged);

    // Modals
    dom.btnClosePagesModal.addEventListener("click", closePagesModal);
    dom.pagesModalBackdrop.addEventListener("click", closePagesModal);
    dom.btnRestoreSlotPages.addEventListener("click", restoreAllPagesInActiveModal);

    dom.btnCloseZoomModal.addEventListener("click", closeZoomModal);
    dom.zoomModalBackdrop.addEventListener("click", closeZoomModal);
    dom.btnZoomRotateLeft.addEventListener("click", () => rotateZoomTarget(-90));
    dom.btnZoomRotateRight.addEventListener("click", () => rotateZoomTarget(90));

    window.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        if (!dom.zoomModal.classList.contains("hidden")) closeZoomModal();
        else if (!dom.pagesModal.classList.contains("hidden")) closePagesModal();
      }
    });

    // Window-level drop fallback
    window.addEventListener("dragover", (e) => {
      if (!isExternalFileEvent(e)) return;
      e.preventDefault();
    });
    window.addEventListener("drop", (e) => {
      if (!isExternalFileEvent(e)) return;
      e.preventDefault();
      if (e.dataTransfer?.files?.length) {
        addMultipleFiles(e.dataTransfer.files);
      }
    });

    checkHealth();
    renderSlots();
  }

  init();
})();
