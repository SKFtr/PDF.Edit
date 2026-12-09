/* ==========================================================================
   PDF Studio Pro v2 — Complete Client-Side PDF Editor (script.js)
   All Requested Upgrades Included:
   1. Exact 1:1 Text Placement (Bengali & English) using font-metric ascent/descent
      & floating drag handle (zero upward drift on PDF download).
   2. Left Panel Mouse Drag-and-Drop up/down reordering + '+ PDF' direct append.
   3. 100+ Pages & 100+ PDFs Merging with chunked processing & lazy thumbnails.
   4. Delete / Close Opened File button for an instant fresh workspace.
   5. Organize Modal with '+ Add PDF from Storage' multi-source page assembly
      and mouse drag-and-drop page cards.
   6. Mouse-Resizable Markup Shapes (Rectangle, Square, Circle, Arrow, Parallel Line)
      + Mouse-Resizable Symbols.
   7. Design-Faithful PDF to Word (.docx): Reconstructs Tables (grid/column/row
      clustering with bordered Word Table cells), multi-column tab alignments,
      font sizes, bold styles, and embedded vector/scanned regions.
   8. Custom SVG Pencil Cursor when drawing with Pencil.
   9. Universal Eraser Tool that erases ANY edit (Pencil strokes, Text boxes,
      Markup Shapes, Symbols, and Signatures) by clicking or dragging across them.
   10. Removed redundant View/Move button (click any active tool button to toggle
      off, or drag/resize/edit placed items directly anytime).
   ========================================================================== */

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

const { PDFDocument, StandardFonts, rgb, degrees, LineCapStyle } = window.PDFLib;

/* ==================== APPLICATION STATE ==================== */
const state = {
  pdfBytes: null,
  originalPdfBytes: null, // Pristine copy of opened PDF for instant Reset Doc
  undoStack: [],          // Full non-destructive history across edits, erase, clear & rotations
  textWeightMode: 'vector-regular', // 'vector-regular' | '300'
  pdfJsDoc: null,
  fileName: 'document.pdf',
  currentPage: 1,
  totalPages: 0,
  scale: 1.15,

  // Active tool mode: null (direct manipulation) | 'text' | 'pencil' | 'markup' | 'symbol' | 'eraser' | 'crop'
  mode: null,

  activeColor: '#000000',
  activeShape: 'rectangle', // 'rectangle' | 'square' | 'circle' | 'arrow' | 'parallel'
  activeSymbol: '✓',
  textBold: false,
  textItalic: false,
  textBg: false,
  selectedObjectId: null,
  lastFocusedTextEl: null,

  // Per-page annotations keyed by 1-based page index:
  // pageEdits[p] = { strokes: [...], objects: [...] }
  pageEdits: {},

  // 100+ PDF Merge Queue: [{ id, name, bytes, pageCount }]
  mergeQueue: [],

  // Image to PDF Queue: [{ id, name, dataUrl, type }]
  imageQueue: [],

  // Multi-source Organize Modal state:
  // organizeSources: [{ pdfBytes, pdfJsDoc, name }]
  // organizePages: [{ sourceIdx, pageIndex (0-based), extraRotation: 0 }]
  organizeSources: [],
  organizePages: [],

  // Signature Modal state
  activeSigTab: 'upload',
  uploadedSigRawImg: null,

  // Crop rectangle normalized [0..1]
  cropRect: null,

  // IntersectionObserver for lazy rendering 100+ thumbnails smoothly
  thumbObserver: null
};

/* ==================== DOM REFERENCES ==================== */
const els = {
  openPdfInput: document.getElementById('openPdfInput'),
  sidebarAddPdfInput: document.getElementById('sidebarAddPdfInput'),
  fileNameLabel: document.getElementById('fileNameLabel'),
  activeModeBadge: document.getElementById('activeModeBadge'),
  welcomeScreen: document.getElementById('welcomeScreen'),
  pageWrapper: document.getElementById('pageWrapper'),
  pdfCanvas: document.getElementById('pdfCanvas'),
  drawCanvas: document.getElementById('drawCanvas'),
  objectLayer: document.getElementById('objectLayer'),
  cropLayer: document.getElementById('cropLayer'),
  cropBox: document.getElementById('cropBox'),
  thumbnailSidebar: document.getElementById('thumbnailSidebar'),
  thumbnailList: document.getElementById('thumbnailList'),
  pageNumberInput: document.getElementById('pageNumberInput'),
  pageCountSpan: document.getElementById('pageCountSpan'),
  zoomPercentSpan: document.getElementById('zoomPercentSpan'),

  // Inspector inputs
  activeColorPicker: document.getElementById('activeColorPicker'),
  objRotationInput: document.getElementById('objRotationInput'),
  objRotationSlider: document.getElementById('objRotationSlider'),
  btnObjRotLeft: document.getElementById('btnObjRotLeft'),
  btnObjRotRight: document.getElementById('btnObjRotRight'),
  btnObjRotReset: document.getElementById('btnObjRotReset'),
  shapeStrokeInput: document.getElementById('shapeStrokeInput'),
  shapeFillToggle: document.getElementById('shapeFillToggle'),
  textFontSelect: document.getElementById('textFontSelect'),
  textWeightSelect: document.getElementById('textWeightSelect'),
  textSizeInput: document.getElementById('textSizeInput'),
  btnTextBold: document.getElementById('btnTextBold'),
  btnTextItalic: document.getElementById('btnTextItalic'),
  btnTextBg: document.getElementById('btnTextBg'),
  brushSizeRange: document.getElementById('brushSizeRange'),
  brushSizeVal: document.getElementById('brushSizeVal'),
  highlighterToggle: document.getElementById('highlighterToggle'),
  customSymbolInput: document.getElementById('customSymbolInput'),
  symbolSizeInput: document.getElementById('symbolSizeInput'),

  loadingOverlay: document.getElementById('loadingOverlay'),
  loadingMessage: document.getElementById('loadingMessage'),
  toastContainer: document.getElementById('toastContainer')
};

/* ==================== UTILITIES ==================== */
function showToast(msg) {
  const div = document.createElement('div');
  div.className = 'toast';
  div.textContent = msg;
  els.toastContainer.appendChild(div);
  setTimeout(() => div.remove(), 3500);
}

function setLoading(isLoading, msg = 'Processing PDF...') {
  els.loadingMessage.textContent = msg;
  els.loadingOverlay.classList.toggle('hidden', !isLoading);
}

function uid() {
  return 'id_' + Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
}

function ensurePageEditSlot(pageNum) {
  if (!state.pageEdits[pageNum]) {
    state.pageEdits[pageNum] = { strokes: [], objects: [] };
  }
  return state.pageEdits[pageNum];
}

function clonePageEdits(pageEditsObj) {
  return JSON.parse(JSON.stringify(pageEditsObj || {}));
}

function pushUndoSnapshot(includePdfBytes = false) {
  if (!state.pdfBytes) return;
  syncDomTextObjectsToState();
  state.undoStack.push({
    pdfBytes: includePdfBytes ? new Uint8Array(state.pdfBytes) : null,
    currentPage: state.currentPage,
    pageEdits: clonePageEdits(state.pageEdits)
  });
  if (state.undoStack.length > 45) {
    state.undoStack.shift();
  }
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function hexToRgba(hex, alpha = 0.18) {
  const clean = hex.replace('#', '');
  const num = parseInt(clean, 16);
  const r = (num >> 16) & 255;
  const g = (num >> 8) & 255;
  const b = num & 255;
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/* ==================== DELETE / CLOSE OPENED FILE FOR FRESH WORKSPACE ==================== */
function closeCurrentFileForFreshPage() {
  if (state.thumbObserver) {
    state.thumbObserver.disconnect();
  }
  if (state.pdfJsDoc) {
    try { state.pdfJsDoc.destroy(); } catch (_) {}
  }
  state.pdfBytes = null;
  state.originalPdfBytes = null;
  state.undoStack = [];
  state.pdfJsDoc = null;
  state.fileName = 'document.pdf';
  state.currentPage = 1;
  state.totalPages = 0;
  state.pageEdits = {};
  state.selectedObjectId = null;
  state.lastFocusedTextEl = null;

  setMode(null);

  els.objectLayer.innerHTML = '';
  const pCtx = els.pdfCanvas.getContext('2d');
  pCtx.clearRect(0, 0, els.pdfCanvas.width, els.pdfCanvas.height);
  const dCtx = els.drawCanvas.getContext('2d');
  dCtx.clearRect(0, 0, els.drawCanvas.width, els.drawCanvas.height);

  els.fileNameLabel.textContent = 'No file loaded';
  els.pageCountSpan.textContent = '0';
  els.pageNumberInput.value = '1';
  els.thumbnailList.innerHTML =
    '<div class="empty-hint">Open a PDF or convert images. Drag thumbnails up/down with your mouse to reorder or merge pages.</div>';

  els.pageWrapper.classList.add('hidden');
  els.welcomeScreen.classList.remove('hidden');
  showToast('Workspace cleared! Ready for a fresh PDF.');
}

document.getElementById('btnCloseFile').addEventListener('click', () => {
  if (!state.pdfBytes) {
    showToast('Workspace is already fresh.');
    return;
  }
  closeCurrentFileForFreshPage();
});

/* ==================== LOAD & RENDER PDF (WITH LAZY THUMBNAILS FOR 100+ PAGES) ==================== */
async function loadPdfFromBytes(uint8Array, fileName = 'document.pdf', resetEdits = true) {
  try {
    setLoading(true, 'Loading PDF document...');
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.catch(() => {});
    }

    state.pdfBytes = new Uint8Array(uint8Array);
    const pdfJsCopy = new Uint8Array(uint8Array);

    if (state.pdfJsDoc) {
      try { await state.pdfJsDoc.destroy(); } catch (_) {}
    }

    const loadingTask = pdfjsLib.getDocument({ data: pdfJsCopy });
    state.pdfJsDoc = await loadingTask.promise;
    state.totalPages = state.pdfJsDoc.numPages;
    state.fileName = fileName;

    if (resetEdits) {
      state.originalPdfBytes = new Uint8Array(uint8Array);
      state.undoStack = [];
      state.pageEdits = {};
      state.currentPage = 1;
    } else if (state.currentPage > state.totalPages) {
      state.currentPage = Math.max(1, state.totalPages);
    }

    els.fileNameLabel.textContent = `${state.fileName} (${state.totalPages} pages)`;
    els.pageCountSpan.textContent = state.totalPages;
    els.welcomeScreen.classList.add('hidden');
    els.pageWrapper.classList.remove('hidden');

    await renderCurrentPage();
    setupLazyThumbnails();
  } catch (err) {
    console.error(err);
    showToast('Failed to open PDF: ' + err.message);
  } finally {
    setLoading(false);
  }
}

async function renderCurrentPage() {
  if (!state.pdfJsDoc) return;

  const page = await state.pdfJsDoc.getPage(state.currentPage);
  const dpr = window.devicePixelRatio || 1;
  const viewport = page.getViewport({ scale: state.scale });

  const cssWidth = Math.floor(viewport.width);
  const cssHeight = Math.floor(viewport.height);

  els.pageWrapper.style.width = cssWidth + 'px';
  els.pageWrapper.style.height = cssHeight + 'px';

  els.pdfCanvas.width = Math.floor(cssWidth * dpr);
  els.pdfCanvas.height = Math.floor(cssHeight * dpr);
  els.pdfCanvas.style.width = cssWidth + 'px';
  els.pdfCanvas.style.height = cssHeight + 'px';

  const ctx = els.pdfCanvas.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  await page.render({ canvasContext: ctx, viewport }).promise;

  els.drawCanvas.width = Math.floor(cssWidth * dpr);
  els.drawCanvas.height = Math.floor(cssHeight * dpr);
  els.drawCanvas.style.width = cssWidth + 'px';
  els.drawCanvas.style.height = cssHeight + 'px';

  els.pageNumberInput.value = state.currentPage;
  els.zoomPercentSpan.textContent = Math.round(state.scale * 100) + '%';

  redrawStrokes();
  renderPlacedObjects();
  highlightActiveThumbnail();
  if (state.pageEdits[state.currentPage]) {
    scheduleActiveThumbnailRefresh();
  }
}

/* ==================== LEFT PANEL: LAZY THUMBNAILS + MOUSE DRAG-AND-DROP REORDER ==================== */
let draggedThumbPage = null;

// Cache base un-annotated thumbnail images per page so live edit updates on the left sidebar are instant!
const baseThumbCache = {};
let thumbUpdateTimer = null;

function scheduleActiveThumbnailRefresh() {
  if (!state.pdfJsDoc) return;
  const pNum = state.currentPage;
  if (thumbUpdateTimer) clearTimeout(thumbUpdateTimer);
  thumbUpdateTimer = setTimeout(() => {
    refreshSingleThumbnail(pNum);
  }, 90);
}

async function refreshSingleThumbnail(pNum) {
  if (!state.pdfJsDoc || pNum < 1 || pNum > state.totalPages) return;
  const item = els.thumbnailList.querySelector(`.thumb-item[data-page="${pNum}"]`);
  if (!item) return;

  try {
    // Ensure base PDF thumbnail canvas exists in cache
    let baseCanvas = baseThumbCache[pNum];
    if (!baseCanvas) {
      const page = await state.pdfJsDoc.getPage(pNum);
      const vp = page.getViewport({ scale: 0.24 });
      baseCanvas = document.createElement('canvas');
      baseCanvas.width = Math.max(1, Math.round(vp.width));
      baseCanvas.height = Math.max(1, Math.round(vp.height));
      await page.render({ canvasContext: baseCanvas.getContext('2d'), viewport: vp }).promise;
      baseThumbCache[pNum] = baseCanvas;
    }

    const tw = baseCanvas.width;
    const th = baseCanvas.height;
    const outCanvas = document.createElement('canvas');
    outCanvas.width = tw;
    outCanvas.height = th;
    const ctx = outCanvas.getContext('2d');

    // 1. Draw base PDF page
    ctx.drawImage(baseCanvas, 0, 0);

    // 2. Composite live edits (Pencil strokes, Text, Shapes, Symbols, Signatures + Object Rotation!)
    const edits = state.pageEdits[pNum];
    if (edits) {
      // Draw freehand strokes
      if (edits.strokes && edits.strokes.length > 0) {
        for (const stroke of edits.strokes) {
          if (stroke.points.length < 2) continue;
          ctx.save();
          ctx.strokeStyle = stroke.color || '#000000';
          ctx.globalAlpha = stroke.isHighlighter ? 0.35 : 1.0;
          ctx.lineWidth = Math.max(1, stroke.widthNorm * tw);
          ctx.lineCap = 'round';
          ctx.lineJoin = 'round';
          ctx.beginPath();
          ctx.moveTo(stroke.points[0].x * tw, stroke.points[0].y * th);
          for (let i = 1; i < stroke.points.length; i++) {
            ctx.lineTo(stroke.points[i].x * tw, stroke.points[i].y * th);
          }
          ctx.stroke();
          ctx.restore();
        }
      }

      // Draw placed objects with their custom rotation
      if (edits.objects && edits.objects.length > 0) {
        for (const obj of edits.objects) {
          const rotRad = ((obj.rotation || 0) * Math.PI) / 180;
          if (obj.type === 'text') {
            if (!obj.text || !obj.text.trim()) continue;
            const fontPx = Math.max(3, obj.fontSizeNorm * th);
            const lines = obj.text.replace(/\r\n/g, '\n').split('\n');
            const lh = fontPx * 1.25;
            const estW = (obj.lastWNorm || 0.18) * tw;
            const estH = lines.length * lh;
            const ox = obj.xNorm * tw;
            const oy = obj.yNorm * th;
            const cx = ox + estW / 2;
            const cy = oy + estH / 2;

            ctx.save();
            ctx.translate(cx, cy);
            if (rotRad) ctx.rotate(rotRad);
            ctx.translate(-estW / 2, -estH / 2);

            if (obj.bgFill) {
              ctx.fillStyle = '#ffffff';
              ctx.fillRect(0, 0, estW, estH);
            }
            ctx.font = `${obj.italic ? 'italic' : 'normal'} ${obj.bold ? '700' : '400'} ${fontPx}px ${obj.fontFamily || 'sans-serif'}`;
            ctx.fillStyle = obj.color || '#000000';
            ctx.textBaseline = 'top';
            lines.forEach((ln, idx) => {
              ctx.fillText(ln, 1, idx * lh);
            });
            ctx.restore();
          } else if (obj.type === 'shape') {
            const ox = obj.xNorm * tw;
            const oy = obj.yNorm * th;
            const ow = obj.wNorm * tw;
            const oh = obj.hNorm * th;
            const sw = Math.max(1, obj.strokeNorm * tw);

            ctx.save();
            ctx.translate(ox + ow / 2, oy + oh / 2);
            if (rotRad) ctx.rotate(rotRad);
            ctx.translate(-ow / 2, -oh / 2);
            ctx.strokeStyle = obj.color || '#000000';
            ctx.lineWidth = sw;

            if (obj.shape === 'rectangle' || obj.shape === 'square') {
              if (obj.fill) {
                ctx.fillStyle = hexToRgba(obj.color || '#000000', 0.18);
                ctx.fillRect(0, 0, ow, oh);
              }
              ctx.strokeRect(0, 0, ow, oh);
            } else if (obj.shape === 'circle') {
              ctx.beginPath();
              ctx.ellipse(ow / 2, oh / 2, Math.max(1, ow / 2), Math.max(1, oh / 2), 0, 0, Math.PI * 2);
              if (obj.fill) {
                ctx.fillStyle = hexToRgba(obj.color || '#000000', 0.18);
                ctx.fill();
              }
              ctx.stroke();
            } else if (obj.shape === 'arrow') {
              const midY = oh / 2;
              const hl = Math.min(Math.max(sw * 3, 4), Math.max(4, ow * 0.35));
              const hh = Math.min(Math.max(sw * 2, 3), Math.max(3, oh * 0.45));
              ctx.beginPath();
              ctx.moveTo(0, midY);
              ctx.lineTo(Math.max(0, ow - hl * 0.7), midY);
              ctx.stroke();
              ctx.fillStyle = obj.color || '#000000';
              ctx.beginPath();
              ctx.moveTo(ow, midY);
              ctx.lineTo(ow - hl, midY - hh);
              ctx.lineTo(ow - hl, midY + hh);
              ctx.closePath();
              ctx.fill();
            } else if (obj.shape === 'parallel') {
              const off = Math.max(1.5, oh * 0.28);
              ctx.beginPath();
              ctx.moveTo(0, off);
              ctx.lineTo(ow, off);
              ctx.moveTo(0, oh - off);
              ctx.lineTo(ow, oh - off);
              ctx.stroke();
            }
            ctx.restore();
          } else if (obj.type === 'symbol') {
            const ox = obj.xNorm * tw;
            const oy = obj.yNorm * th;
            const ow = obj.wNorm * tw;
            const oh = obj.hNorm * th;
            ctx.save();
            ctx.translate(ox + ow / 2, oy + oh / 2);
            if (rotRad) ctx.rotate(rotRad);
            ctx.font = `600 ${Math.max(4, Math.min(ow, oh) * 0.85)}px 'Inter', 'Noto Sans Bengali', sans-serif`;
            ctx.fillStyle = obj.color || '#000000';
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(obj.symbol, 0, 0);
            ctx.restore();
          } else if (obj.type === 'signature' && obj.dataUrl) {
            try {
              const sigImg = await loadImageAsync(obj.dataUrl);
              const ox = obj.xNorm * tw;
              const oy = obj.yNorm * th;
              const ow = obj.wNorm * tw;
              const oh = obj.hNorm * th;
              ctx.save();
              ctx.translate(ox + ow / 2, oy + oh / 2);
              if (rotRad) ctx.rotate(rotRad);
              ctx.drawImage(sigImg, -ow / 2, -oh / 2, ow, oh);
              ctx.restore();
            } catch (_) {}
          }
        }
      }
    }

    const previewBox = item.querySelector('.thumb-preview-box');
    if (previewBox) {
      previewBox.innerHTML = '';
      previewBox.appendChild(outCanvas);
    }
    item.dataset.rendered = 'true';
  } catch (_) {}
}

function setupLazyThumbnails() {
  Object.keys(baseThumbCache).forEach((k) => delete baseThumbCache[k]);
  if (state.thumbObserver) {
    state.thumbObserver.disconnect();
  }
  els.thumbnailList.innerHTML = '';
  if (!state.pdfJsDoc) return;

  state.thumbObserver = new IntersectionObserver(
    (entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const item = entry.target;
        if (item.dataset.rendered === 'true') return;
        const pNum = Number(item.dataset.page);
        refreshSingleThumbnail(pNum);
      });
    },
    { root: els.thumbnailList, rootMargin: '240px' }
  );

  for (let p = 1; p <= state.totalPages; p++) {
    const item = document.createElement('div');
    item.className = 'thumb-item' + (p === state.currentPage ? ' active' : '');
    item.dataset.page = p;
    item.draggable = true;

    const previewBox = document.createElement('div');
    previewBox.className = 'thumb-preview-box';
    previewBox.innerHTML = `<span style="color:#64748b;font-size:11px;">Page ${p}</span>`;

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';
    footer.innerHTML = `<span><span class="thumb-grip">☰</span>Page ${p}</span>`;

    const delBtn = document.createElement('button');
    delBtn.className = 'thumb-del-btn';
    delBtn.title = 'Remove this page';
    delBtn.textContent = '🗑';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      removeSinglePage(p);
    });

    footer.appendChild(delBtn);
    item.append(previewBox, footer);

    item.addEventListener('click', () => {
      syncDomTextObjectsToState();
      state.currentPage = p;
      renderCurrentPage();
    });

    item.addEventListener('dragstart', (e) => {
      draggedThumbPage = p;
      item.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', String(p));
    });

    item.addEventListener('dragend', () => {
      draggedThumbPage = null;
      item.classList.remove('dragging');
      document.querySelectorAll('.thumb-item').forEach((el) => {
        el.classList.remove('drag-over-top', 'drag-over-bottom');
      });
    });

    item.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (draggedThumbPage === null || draggedThumbPage === p) return;
      const rect = item.getBoundingClientRect();
      const isTopHalf = e.clientY < rect.top + rect.height / 2;
      item.classList.toggle('drag-over-top', isTopHalf);
      item.classList.toggle('drag-over-bottom', !isTopHalf);
    });

    item.addEventListener('dragleave', () => {
      item.classList.remove('drag-over-top', 'drag-over-bottom');
    });

    item.addEventListener('drop', async (e) => {
      e.preventDefault();
      item.classList.remove('drag-over-top', 'drag-over-bottom');
      if (draggedThumbPage === null || draggedThumbPage === p) return;
      const rect = item.getBoundingClientRect();
      const insertBefore = e.clientY < rect.top + rect.height / 2;
      await reorderSidebarPage(draggedThumbPage, p, insertBefore);
    });

    els.thumbnailList.appendChild(item);
    state.thumbObserver.observe(item);
  }
}

async function reorderSidebarPage(fromPage1, targetPage1, insertBefore) {
  if (!state.pdfBytes || fromPage1 === targetPage1) return;
  try {
    setLoading(true, `Moving Page ${fromPage1}...`);
    pushUndoSnapshot(true);

    const oldEdits = clonePageEdits(state.pageEdits);
    const srcDoc = await PDFDocument.load(state.pdfBytes);
    const total = srcDoc.getPageCount();
    const order = [];
    for (let i = 0; i < total; i++) order.push(i);

    const fromIdx = fromPage1 - 1;
    order.splice(fromIdx, 1);

    let targetIdx = order.indexOf(targetPage1 - 1);
    if (!insertBefore) targetIdx += 1;
    order.splice(targetIdx, 0, fromIdx);

    const outDoc = await PDFDocument.create();
    const copied = await outDoc.copyPages(srcDoc, order);
    copied.forEach((pg) => outDoc.addPage(pg));

    // Remap pageEdits to new page positions so edits NEVER get permanently baked on reorder!
    const remappedEdits = {};
    order.forEach((oldZeroIdx, newZeroIdx) => {
      if (oldEdits[oldZeroIdx + 1]) {
        remappedEdits[newZeroIdx + 1] = oldEdits[oldZeroIdx + 1];
      }
    });

    const saved = await outDoc.save();
    state.pageEdits = remappedEdits;
    state.currentPage = targetIdx + 1;
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(`Moved Page ${fromPage1} to position ${state.currentPage}.`);
  } catch (err) {
    console.error(err);
    showToast('Reorder failed: ' + err.message);
  } finally {
    setLoading(false);
  }
}

// Left Sidebar '+ PDF' button: Append 1 or many PDFs (100+ pages) directly into workspace
els.sidebarAddPdfInput.addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (files.length === 0) return;
  try {
    setLoading(true, `Merging ${files.length} PDF(s) into workspace...`);
    const outDoc = await PDFDocument.create();

    if (state.pdfBytes) {
      pushUndoSnapshot(true);
      const curDoc = await PDFDocument.load(state.pdfBytes);
      const curPages = await outDoc.copyPages(curDoc, curDoc.getPageIndices());
      curPages.forEach((pg) => outDoc.addPage(pg));
    }

    for (let i = 0; i < files.length; i++) {
      setLoading(true, `Appending ${files[i].name} (${i + 1}/${files.length})...`);
      const buf = await files[i].arrayBuffer();
      const addDoc = await PDFDocument.load(buf);
      const addPages = await outDoc.copyPages(addDoc, addDoc.getPageIndices());
      addPages.forEach((pg) => outDoc.addPage(pg));
    }

    const saved = await outDoc.save();
    const newName = state.pdfBytes ? state.fileName : files[0].name;
    await loadPdfFromBytes(saved, newName, false);
    showToast(`Added ${files.length} PDF(s)! Total pages: ${state.totalPages}`);
  } catch (err) {
    console.error(err);
    showToast('Failed to add PDF: ' + err.message);
  } finally {
    e.target.value = '';
    setLoading(false);
  }
});

function highlightActiveThumbnail() {
  document.querySelectorAll('.thumb-item').forEach((el) => {
    el.classList.toggle('active', Number(el.dataset.page) === state.currentPage);
  });
}

/* ==================== ULTRA-CRISP VECTOR & 648-DPI STEM-DARKENED PDF EXPORT ==================== */
/**
 * Converts hex color (#RRGGBB) to integer { r, g, b } (0..255) and PDFLib rgb() (0..1).
 */
function parseHexColor(hex) {
  const clean = (hex || '#000000').replace('#', '').trim();
  const full =
    clean.length === 3
      ? clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]
      : clean.padEnd(6, '0').slice(0, 6);
  const num = parseInt(full, 16) || 0;
  const r = (num >> 16) & 255;
  const g = (num >> 8) & 255;
  const b = num & 255;
  return { r, g, b, pdfRgb: rgb(r / 255, g / 255, b / 255) };
}

/**
 * Matches optical stem weight of real PDF fonts (like Arial / Calibri / Nirmala UI).
 * Web fonts like Noto Sans Bengali & Inter at 400 look thinner than PDF viewer stem-darkened
 * vector fonts; weight 500 matches native PDF text stroke density without changing bold (700).
 */
function getOpticalNormalWeight(obj) {
  if (obj && obj.bold) return '700';
  const mode = (obj && obj.weightMode) || state.textWeightMode || 'vector-regular';
  return mode === '300' ? '300' : '400';
}

/**
 * Maps a normalized visual point (u, v) in [0..1] (top-left origin of rotated viewport)
 * to exact PDF page CropBox coordinates (bottom-left origin) across 0°, 90°, 180°, 270°.
 */
function visualPointToPdf(u, v, box, rot) {
  const bx = box.x;
  const by = box.y;
  const bw = box.width;
  const bh = box.height;
  if (rot === 0) {
    return { x: bx + u * bw, y: by + (1 - v) * bh };
  } else if (rot === 90) {
    return { x: bx + v * bw, y: by + u * bh };
  } else if (rot === 180) {
    return { x: bx + (1 - u) * bw, y: by + v * bh };
  } else {
    return { x: bx + (1 - v) * bw, y: by + (1 - u) * bh };
  }
}

/**
 * Rotates a visual point (pxPt, pyPt) around visual center (cxPt, cyPt) by thetaDeg clockwise
 * (matching CSS `transform: rotate(thetaDeg)` around `50% 50%`), then maps to PDF page coordinates.
 */
function rotatedVisualPointToPdf(pxPt, pyPt, cxPt, cyPt, thetaDeg, baseW, baseH, box, pageRot) {
  const rad = ((thetaDeg || 0) * Math.PI) / 180;
  const dx = pxPt - cxPt;
  const dy = pyPt - cyPt;
  const rx = cxPt + dx * Math.cos(rad) - dy * Math.sin(rad);
  const ry = cyPt + dx * Math.sin(rad) + dy * Math.cos(rad);
  return visualPointToPdf(rx / baseW, ry / baseH, box, pageRot);
}

/**
 * Maps an unrotated visual rectangle [xPt, yPt, wPt, hPt] rotated by `thetaDeg` CW around its center
 * (or optional custom pivot `pivotCxPt, pivotCyPt`) to exact `pdfPage.drawImage` parameters
 * across ALL page rotations (0°, 90°, 180°, 270°) and ALL custom object angles (-360°..360°)!
 */
function rotatedVisualRectToPdfImageParams(
  xPt,
  yPt,
  wPt,
  hPt,
  thetaDeg,
  baseW,
  baseH,
  box,
  pageRot,
  pivotCxPt = null,
  pivotCyPt = null
) {
  const cxPt = pivotCxPt !== null ? pivotCxPt : xPt + wPt / 2;
  const cyPt = pivotCyPt !== null ? pivotCyPt : yPt + hPt / 2;

  const bl = rotatedVisualPointToPdf(xPt, yPt + hPt, cxPt, cyPt, thetaDeg, baseW, baseH, box, pageRot);
  const br = rotatedVisualPointToPdf(xPt + wPt, yPt + hPt, cxPt, cyPt, thetaDeg, baseW, baseH, box, pageRot);
  const tl = rotatedVisualPointToPdf(xPt, yPt, cxPt, cyPt, thetaDeg, baseW, baseH, box, pageRot);

  const vxX = br.x - bl.x;
  const vxY = br.y - bl.y;
  const vyX = tl.x - bl.x;
  const vyY = tl.y - bl.y;

  const pdfWidth = Math.hypot(vxX, vxY);
  const pdfHeight = Math.hypot(vyX, vyY);
  const angleDeg = (Math.atan2(vxY, vxX) * 180) / Math.PI;

  return {
    x: bl.x,
    y: bl.y,
    width: pdfWidth,
    height: pdfHeight,
    rotate: degrees(angleDeg)
  };
}

function visualRectToPdfImageParams(xNorm, yNorm, wNorm, hNorm, box, rot, thetaDeg = 0) {
  const visW = rot === 90 || rot === 270 ? box.height : box.width;
  const visH = rot === 90 || rot === 270 ? box.width : box.height;
  return rotatedVisualRectToPdfImageParams(
    xNorm * visW,
    yNorm * visH,
    wNorm * visW,
    hNorm * visH,
    thetaDeg,
    visW,
    visH,
    box,
    rot
  );
}

/**
 * Compensates for sRGB alpha-compositing edge darkening on transparent PNG glyphs.
 */
function applyPdfInkCrispnessShader(ctx, width, height, targetHexColor, edgeGamma = 1.42) {
  const { r: tr, g: tg, b: tb } = parseHexColor(targetHexColor);
  const imgData = ctx.getImageData(0, 0, width, height);
  const d = imgData.data;

  for (let i = 0; i < d.length; i += 4) {
    const a = d[i + 3];
    if (a === 0) continue;

    d[i] = tr;
    d[i + 1] = tg;
    d[i + 2] = tb;

    if (edgeGamma === 1.0) {
      d[i + 3] = a >= 245 ? 255 : a;
    } else {
      d[i + 3] = Math.round(Math.pow(a / 255, edgeGamma) * 255);
    }
  }

  ctx.putImageData(imgData, 0, 0);
}

/**
 * Draws Markup Shapes (Rectangle, Square, Circle/Ellipse, Arrow, Parallel Lines) as 100% Native
 * PDF Vector Graphics supporting ANY custom object rotation angle AND any page rotation!
 */
function drawMarkupShapeNativeVector(pdfPage, obj, baseW, baseH, box, pageRot) {
  const { pdfRgb } = parseHexColor(obj.color);
  const sw = Math.max(1.0, obj.strokeNorm * baseW);
  const theta = obj.rotation || 0;

  const xPt = obj.xNorm * baseW;
  const yPt = obj.yNorm * baseH;
  const wPt = Math.max(2, obj.wNorm * baseW);
  const hPt = Math.max(2, obj.hNorm * baseH);
  const cxPt = xPt + wPt / 2;
  const cyPt = yPt + hPt / 2;

  const mapPt = (lx, ly) =>
    rotatedVisualPointToPdf(xPt + lx, yPt + ly, cxPt, cyPt, theta, baseW, baseH, box, pageRot);

  if (obj.shape === 'rectangle' || obj.shape === 'square') {
    const pBL = mapPt(0, hPt);
    const pBR = mapPt(wPt, hPt);
    const pTL = mapPt(0, 0);
    const pdfW = Math.hypot(pBR.x - pBL.x, pBR.y - pBL.y);
    const pdfH = Math.hypot(pTL.x - pBL.x, pTL.y - pBL.y);
    const ang = (Math.atan2(pBR.y - pBL.y, pBR.x - pBL.x) * 180) / Math.PI;

    const opts = {
      x: pBL.x,
      y: pBL.y,
      width: pdfW,
      height: pdfH,
      rotate: degrees(ang),
      borderColor: pdfRgb,
      borderWidth: sw,
      borderOpacity: 1
    };
    if (obj.fill) {
      opts.color = pdfRgb;
      opts.opacity = 0.18;
    }
    pdfPage.drawRectangle(opts);
  } else if (obj.shape === 'circle') {
    const pCenter = mapPt(wPt / 2, hPt / 2);
    const pRight = mapPt(wPt, hPt / 2);
    const pTop = mapPt(wPt / 2, 0);
    const rx = Math.hypot(pRight.x - pCenter.x, pRight.y - pCenter.y);
    const ry = Math.hypot(pTop.x - pCenter.x, pTop.y - pCenter.y);

    if (((Math.round(theta) % 180) + 180) % 180 === 0 && Math.abs(theta - Math.round(theta)) < 0.01) {
      // Axis-aligned ellipse
      const is90Page = pageRot === 90 || pageRot === 270;
      const opts = {
        x: pCenter.x,
        y: pCenter.y,
        xScale: is90Page ? ry : rx,
        yScale: is90Page ? rx : ry,
        borderColor: pdfRgb,
        borderWidth: sw,
        borderOpacity: 1
      };
      if (obj.fill) {
        opts.color = pdfRgb;
        opts.opacity = 0.18;
      }
      pdfPage.drawEllipse(opts);
    } else {
      // Arbitrary custom-rotated ellipse approximated via smooth 64-segment vector SVG polygon
      const segs = 64;
      let dPath = '';
      for (let s = 0; s < segs; s++) {
        const a = (s / segs) * Math.PI * 2;
        const lx = wPt / 2 + (wPt / 2) * Math.cos(a);
        const ly = hPt / 2 + (hPt / 2) * Math.sin(a);
        const pt = mapPt(lx, ly);
        dPath += (s === 0 ? 'M ' : ' L ') + `${pt.x.toFixed(3)} ${(-pt.y).toFixed(3)}`;
      }
      dPath += ' Z';
      const svgOpts = {
        x: 0,
        y: 0,
        borderColor: pdfRgb,
        borderWidth: sw,
        borderOpacity: 1
      };
      if (obj.fill) {
        svgOpts.color = pdfRgb;
        svgOpts.opacity = 0.18;
      }
      pdfPage.drawSvgPath(dPath, svgOpts);
    }
  } else if (obj.shape === 'arrow') {
    const headLen = Math.min(Math.max(sw * 4, 10), Math.max(10, wPt * 0.35));
    const headHalfH = Math.min(Math.max(sw * 2.6, 6.5), Math.max(6.5, hPt * 0.45));
    const midY = hPt / 2;

    const startPt = mapPt(0, midY);
    const shaftEndPt = mapPt(Math.max(0, wPt - headLen * 0.7), midY);
    const tipPt = mapPt(wPt, midY);
    const wing1Pt = mapPt(wPt - headLen, midY - headHalfH);
    const wing2Pt = mapPt(wPt - headLen, midY + headHalfH);

    pdfPage.drawLine({
      start: startPt,
      end: shaftEndPt,
      thickness: sw,
      color: pdfRgb,
      opacity: 1,
      lineCap: LineCapStyle.Round
    });

    const svgTri = `M ${tipPt.x.toFixed(3)} ${(-tipPt.y).toFixed(3)} L ${wing1Pt.x.toFixed(3)} ${(-wing1Pt.y).toFixed(3)} L ${wing2Pt.x.toFixed(3)} ${(-wing2Pt.y).toFixed(3)} Z`;
    pdfPage.drawSvgPath(svgTri, {
      x: 0,
      y: 0,
      color: pdfRgb,
      opacity: 1,
      borderWidth: 0
    });
  } else if (obj.shape === 'parallel') {
    const offPt = Math.max(3, hPt * 0.28);
    const a1 = mapPt(0, offPt);
    const a2 = mapPt(wPt, offPt);
    const b1 = mapPt(0, hPt - offPt);
    const b2 = mapPt(wPt, hPt - offPt);

    pdfPage.drawLine({
      start: a1,
      end: a2,
      thickness: sw,
      color: pdfRgb,
      opacity: 1,
      lineCap: LineCapStyle.Round
    });
    pdfPage.drawLine({
      start: b1,
      end: b2,
      thickness: sw,
      color: pdfRgb,
      opacity: 1,
      lineCap: LineCapStyle.Round
    });
  }
}

/**
 * True Native PDF Font Weight Engine with Full Custom Object Rotation Support (`obj.rotation`):
 * - Pure English / Numbers / Punctuation -> 100% Native PDF Vector Fonts (`pdfPage.drawText`)
 *   rotated around the exact text box center by `pageRot - obj.rotation`!
 * - Bengali (`বাংলা`) / Mixed Script / Extra-Slim Light (300) -> 648-DPI localized patch
 *   rotated around the exact text box center!
 */
async function embedUltraCrispTextObject(pdfDoc, pdfPage, obj, baseW, baseH, box, pageRot) {
  if (!obj.text || !obj.text.trim()) return;

  const fontSizePt = Math.max(4, obj.fontSizeNorm * baseH);
  const lines = obj.text.replace(/\r\n/g, '\n').split('\n');
  const lineHeightPt = fontSizePt * 1.25;

  const padXPt = (obj.padXNorm !== undefined ? obj.padXNorm : 4 / 680) * baseW;
  const padYPt = (obj.padYNorm !== undefined ? obj.padYNorm : 2 / 960) * baseH;
  const boxXPt = obj.xNorm * baseW;
  const boxYPt = obj.yNorm * baseH;
  const thetaDeg = obj.rotation || 0;

  const weightMode = obj.weightMode || 'vector-regular';
  const isPureWinAnsiLatin = /^[\x20-\x7E\u00A0-\u00FF\r\n]+$/.test(obj.text);

  if (isPureWinAnsiLatin && (weightMode === 'vector-regular' || obj.bold)) {
    const fam = obj.fontFamily || '';
    let stdFontName = StandardFonts.Helvetica;
    if (/Courier/i.test(fam)) {
      stdFontName = obj.bold
        ? obj.italic
          ? StandardFonts.CourierBoldOblique
          : StandardFonts.CourierBold
        : obj.italic
        ? StandardFonts.CourierOblique
        : StandardFonts.Courier;
    } else if (/Times|Georgia|serif/i.test(fam) && !/sans-serif/i.test(fam)) {
      stdFontName = obj.bold
        ? obj.italic
          ? StandardFonts.TimesRomanBoldItalic
          : StandardFonts.TimesRomanBold
        : obj.italic
        ? StandardFonts.TimesRomanItalic
        : StandardFonts.TimesRoman;
    } else {
      stdFontName = obj.bold
        ? obj.italic
          ? StandardFonts.HelveticaBoldOblique
          : StandardFonts.HelveticaBold
        : obj.italic
        ? StandardFonts.HelveticaOblique
        : StandardFonts.Helvetica;
    }

    const pdfFont = await pdfDoc.embedFont(stdFontName);
    const { pdfRgb } = parseHexColor(obj.color || '#000000');

    let maxLineWPt = 10;
    lines.forEach((ln) => {
      const w = pdfFont.widthOfTextAtSize(ln, fontSizePt);
      if (w > maxLineWPt) maxLineWPt = w;
    });

    const contentWPt = obj.lastWNorm ? Math.max(maxLineWPt + padXPt * 2, obj.lastWNorm * baseW) : maxLineWPt + padXPt * 2;
    const contentHPt = lines.length * lineHeightPt + padYPt * 2;
    const cxPt = boxXPt + contentWPt / 2;
    const cyPt = boxYPt + contentHPt / 2;

    if (obj.bgFill) {
      const bgParams = rotatedVisualRectToPdfImageParams(
        boxXPt,
        boxYPt,
        maxLineWPt + padXPt * 2,
        contentHPt,
        thetaDeg,
        baseW,
        baseH,
        box,
        pageRot,
        cxPt,
        cyPt
      );
      pdfPage.drawRectangle({
        x: bgParams.x,
        y: bgParams.y,
        width: bgParams.width,
        height: bgParams.height,
        rotate: bgParams.rotate,
        color: rgb(1, 1, 1),
        opacity: 1,
        borderWidth: 0
      });
    }

    const ascentPt = pdfFont.heightAtSize(fontSizePt, { descender: false });
    const fullHeightPt = pdfFont.heightAtSize(fontSizePt, { descender: true });
    const halfLeadingPt = (lineHeightPt - fullHeightPt) / 2;
    const firstBaselineOffsetPt = padYPt + halfLeadingPt + ascentPt;
    const pdfTextAngle = pageRot - thetaDeg;

    lines.forEach((ln, idx) => {
      if (!ln) return;
      const lxPt = boxXPt + padXPt;
      const lyPt = boxYPt + firstBaselineOffsetPt + idx * lineHeightPt;
      const pt = rotatedVisualPointToPdf(lxPt, lyPt, cxPt, cyPt, thetaDeg, baseW, baseH, box, pageRot);
      pdfPage.drawText(ln, {
        x: pt.x,
        y: pt.y,
        size: fontSizePt,
        font: pdfFont,
        color: pdfRgb,
        rotate: degrees(pdfTextAngle)
      });
    });
    return;
  }

  // Bengali / Mixed Script / Extra-Slim Light (300) Path
  const weight = obj.bold ? '700' : '300';
  const style = obj.italic ? 'italic' : 'normal';
  const edgeGamma = obj.bold ? 1.0 : weightMode === '300' ? 1.58 : 1.44;

  const measureCanvas = document.createElement('canvas');
  measureCanvas.width = 16;
  measureCanvas.height = 16;
  const mCtx = measureCanvas.getContext('2d');
  mCtx.font = `${style} ${weight} ${fontSizePt}px ${obj.fontFamily}`;

  let maxLineWPt = 12;
  lines.forEach((ln) => {
    const w = mCtx.measureText(ln).width;
    if (w > maxLineWPt) maxLineWPt = w;
  });

  const textIntrinsicWPt = maxLineWPt + padXPt * 2;
  const contentWPt = obj.lastWNorm ? Math.max(textIntrinsicWPt, obj.lastWNorm * baseW) : textIntrinsicWPt;
  const contentHPt = lines.length * lineHeightPt + padYPt * 2;
  const cxPt = boxXPt + contentWPt / 2;
  const cyPt = boxYPt + contentHPt / 2;

  if (obj.bgFill) {
    const bgParams = rotatedVisualRectToPdfImageParams(
      boxXPt,
      boxYPt,
      textIntrinsicWPt,
      contentHPt,
      thetaDeg,
      baseW,
      baseH,
      box,
      pageRot,
      cxPt,
      cyPt
    );
    pdfPage.drawRectangle({
      x: bgParams.x,
      y: bgParams.y,
      width: bgParams.width,
      height: bgParams.height,
      rotate: bgParams.rotate,
      color: rgb(1, 1, 1),
      opacity: 1,
      borderWidth: 0
    });
  }

  const bleedPt = Math.max(8, Math.ceil(fontSizePt * 0.85));
  const patchXPt = boxXPt - bleedPt;
  const patchYPt = boxYPt - bleedPt;
  const patchWPt = textIntrinsicWPt + bleedPt * 2;
  const patchHPt = contentHPt + bleedPt * 2;

  const TARGET_SCALE = 9.0;
  const maxDimPt = Math.max(patchWPt, patchHPt, 1);
  const scale = Math.min(TARGET_SCALE, 4096 / maxDimPt);

  const canvasW = Math.max(4, Math.round(patchWPt * scale));
  const canvasH = Math.max(4, Math.round(patchHPt * scale));
  const scaleX = canvasW / patchWPt;
  const scaleY = canvasH / patchHPt;

  const offCanvas = document.createElement('canvas');
  offCanvas.width = canvasW;
  offCanvas.height = canvasH;
  const ctx = offCanvas.getContext('2d', { willReadFrequently: true });

  ctx.save();
  ctx.scale(scaleX, scaleY);
  ctx.font = `${style} ${weight} ${fontSizePt}px ${obj.fontFamily}`;
  ctx.textBaseline = 'alphabetic';
  ctx.fillStyle = obj.color || '#000000';

  const sampleMetrics = ctx.measureText('Agকক্ষ');
  const ascentPt = sampleMetrics.actualBoundingBoxAscent || fontSizePt * 0.82;
  const descentPt = sampleMetrics.actualBoundingBoxDescent || fontSizePt * 0.22;
  const halfLeadingPt = (lineHeightPt - (ascentPt + descentPt)) / 2;
  const firstBaselineOffsetPt = padYPt + halfLeadingPt + ascentPt;

  lines.forEach((ln, idx) => {
    ctx.fillText(ln, bleedPt + padXPt, bleedPt + firstBaselineOffsetPt + idx * lineHeightPt);
  });
  ctx.restore();

  applyPdfInkCrispnessShader(ctx, canvasW, canvasH, obj.color || '#000000', edgeGamma);

  const pngImage = await pdfDoc.embedPng(offCanvas.toDataURL('image/png'));
  const drawParams = rotatedVisualRectToPdfImageParams(
    patchXPt,
    patchYPt,
    patchWPt,
    patchHPt,
    thetaDeg,
    baseW,
    baseH,
    box,
    pageRot,
    cxPt,
    cyPt
  );
  pdfPage.drawImage(pngImage, drawParams);
}

async function embedUltraCrispSymbolObject(pdfDoc, pdfPage, obj, baseW, baseH, box, rot) {
  const boxWPt = Math.max(6, obj.wNorm * baseW);
  const boxHPt = Math.max(6, obj.hNorm * baseH);
  const scale = Math.min(9.0, 2048 / Math.max(boxWPt, boxHPt, 1));

  const canvasW = Math.max(8, Math.round(boxWPt * scale));
  const canvasH = Math.max(8, Math.round(boxHPt * scale));
  const offCanvas = document.createElement('canvas');
  offCanvas.width = canvasW;
  offCanvas.height = canvasH;
  const ctx = offCanvas.getContext('2d', { willReadFrequently: true });

  const fontPx = Math.min(canvasW, canvasH) * 0.86;
  ctx.font = `600 ${fontPx}px 'Inter', 'Noto Sans Bengali', sans-serif`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = obj.color || '#000000';
  ctx.fillText(obj.symbol, canvasW / 2, canvasH / 2);

  const symStr = obj.symbol || '';
  const isMulticolorEmoji = /[\u{1F300}-\u{1FAFF}]/u.test(symStr);
  if (!isMulticolorEmoji) {
    applyPdfInkCrispnessShader(ctx, canvasW, canvasH, obj.color || '#000000', 1.0);
  }

  const pngImage = await pdfDoc.embedPng(offCanvas.toDataURL('image/png'));
  const drawParams = visualRectToPdfImageParams(
    obj.xNorm,
    obj.yNorm,
    obj.wNorm,
    obj.hNorm,
    box,
    rot,
    obj.rotation || 0
  );
  pdfPage.drawImage(pngImage, drawParams);
}

async function buildEditedPdfBytes() {
  if (!state.pdfBytes) return null;

  syncDomTextObjectsToState();
  if (document.fonts && document.fonts.ready) {
    try { await document.fonts.ready; } catch (_) {}
  }

  const pdfDoc = await PDFDocument.load(state.pdfBytes);
  const pages = pdfDoc.getPages();

  for (let p = 1; p <= pages.length; p++) {
    const edits = state.pageEdits[p];
    if (!edits || (edits.strokes.length === 0 && edits.objects.length === 0)) {
      continue;
    }

    const pdfJsPage = await state.pdfJsDoc.getPage(p);
    const baseVp = pdfJsPage.getViewport({ scale: 1.0 });
    const baseW = baseVp.width;
    const baseH = baseVp.height;

    const pdfPage = pages[p - 1];
    const box = pdfPage.getCropBox();
    const rot = ((pdfPage.getRotation().angle % 360) + 360) % 360;
    const visW = rot === 90 || rot === 270 ? box.height : box.width;

    // 1. Native PDF Vector Freehand Pencil & Highlighter Strokes
    for (const stroke of edits.strokes) {
      if (stroke.points.length < 2) continue;
      const { pdfRgb } = parseHexColor(stroke.color);
      const thickness = Math.max(0.75, stroke.widthNorm * visW);
      const opacity = stroke.isHighlighter ? 0.36 : 1.0;

      for (let i = 1; i < stroke.points.length; i++) {
        const ptA = visualPointToPdf(stroke.points[i - 1].x, stroke.points[i - 1].y, box, rot);
        const ptB = visualPointToPdf(stroke.points[i].x, stroke.points[i].y, box, rot);
        pdfPage.drawLine({
          start: ptA,
          end: ptB,
          thickness,
          color: pdfRgb,
          opacity,
          lineCap: LineCapStyle.Round
        });
      }
    }

    // 2. Placed Objects (All supporting custom `obj.rotation`!)
    for (const obj of edits.objects) {
      if (obj.type === 'text') {
        await embedUltraCrispTextObject(pdfDoc, pdfPage, obj, baseW, baseH, box, rot);
      } else if (obj.type === 'shape') {
        drawMarkupShapeNativeVector(pdfPage, obj, baseW, baseH, box, rot);
      } else if (obj.type === 'symbol') {
        await embedUltraCrispSymbolObject(pdfDoc, pdfPage, obj, baseW, baseH, box, rot);
      } else if (obj.type === 'signature') {
        const sigPng = await pdfDoc.embedPng(obj.dataUrl);
        const drawParams = visualRectToPdfImageParams(
          obj.xNorm,
          obj.yNorm,
          obj.wNorm,
          obj.hNorm,
          box,
          rot,
          obj.rotation || 0
        );
        pdfPage.drawImage(sigPng, drawParams);
      }
    }
  }

  return await pdfDoc.save();
}

function loadImageAsync(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = reject;
    img.src = src;
  });
}

async function commitAnnotationsIfAny() {
  const hasEdits = Object.values(state.pageEdits).some(
    (e) => e && (e.strokes.length > 0 || e.objects.length > 0)
  );
  if (hasEdits) {
    state.pdfBytes = await buildEditedPdfBytes();
    state.pageEdits = {};
  }
}

/* ==================== MODE SWITCHING (NO REDUNDANT VIEW/MOVE BUTTON) ==================== */
const MODE_LABELS = {
  text: 'Text Mode (Click page to type)',
  pencil: 'Pencil Mode (Draw with pencil)',
  markup: 'Markup Shape Mode (Drag on page)',
  symbol: 'Symbol Mode (Click page to stamp)',
  eraser: 'Universal Eraser (Click/drag any edit)',
  crop: 'Crop Mode (Drag area to keep)'
};

function setMode(newMode) {
  // Clicking the currently active mode button toggles back to Direct Manipulation (null)
  state.mode = newMode;
  document.querySelectorAll('.mode-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.mode === newMode);
  });

  els.activeModeBadge.textContent = newMode ? MODE_LABELS[newMode] || newMode : 'Direct Manipulation';

  // Pencil & Eraser cursors and pointer layers
  els.drawCanvas.classList.toggle('pencil-active', newMode === 'pencil');
  els.drawCanvas.classList.remove('eraser-active');

  els.objectLayer.classList.toggle('passthrough', newMode === 'pencil' || newMode === 'crop');
  els.objectLayer.classList.toggle('eraser-mode', newMode === 'eraser');
  els.objectLayer.classList.toggle('markup-mode', newMode === 'markup');
  els.objectLayer.classList.toggle('text-mode', newMode === 'text');
  els.cropLayer.classList.toggle('hidden', newMode !== 'crop');

  if (newMode === 'crop') {
    initDefaultCropBox();
  }
}

document.querySelectorAll('.mode-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    if (!state.pdfJsDoc) {
      showToast('Please open a PDF or create a fresh blank page first.');
      return;
    }
    const targetMode = btn.dataset.mode;
    setMode(state.mode === targetMode ? null : targetMode);
  });
});

// Press Escape anytime to exit active tool back to Direct Manipulation
window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && state.mode !== null) {
    setMode(null);
  }
});

/* ==================== PENCIL (WITH PENCIL CURSOR) & UNIVERSAL ERASER ==================== */
let isDrawing = false;
let currentStroke = null;
let isErasing = false;

els.drawCanvas.addEventListener('pointerdown', (e) => {
  if (state.mode !== 'pencil' || !state.pdfJsDoc) return;
  pushUndoSnapshot(false);
  isDrawing = true;
  const rect = els.drawCanvas.getBoundingClientRect();
  const brushPx = Number(els.brushSizeRange.value);

  currentStroke = {
    color: state.activeColor,
    widthNorm: brushPx / rect.width,
    isHighlighter: els.highlighterToggle.checked,
    points: [
      {
        x: (e.clientX - rect.left) / rect.width,
        y: (e.clientY - rect.top) / rect.height
      }
    ]
  };
  ensurePageEditSlot(state.currentPage).strokes.push(currentStroke);
  redrawStrokes();
});

window.addEventListener('pointermove', (e) => {
  if (isDrawing && currentStroke) {
    const rect = els.drawCanvas.getBoundingClientRect();
    const x = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
    const y = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
    currentStroke.points.push({ x, y });
    redrawStrokes();
  }
  if (isErasing && state.mode === 'eraser') {
    eraseAtClientPoint(e.clientX, e.clientY);
  }
});

window.addEventListener('pointerup', () => {
  const wasDrawingOrErasing = isDrawing || isErasing;
  isDrawing = false;
  currentStroke = null;
  isErasing = false;
  if (wasDrawingOrErasing) {
    scheduleActiveThumbnailRefresh();
  }
});

let eraserSnapshotPushed = false;

// Universal Eraser on objectLayer: erases placed objects AND pencil strokes (even after rotation)!
els.objectLayer.addEventListener('pointerdown', (e) => {
  if (!state.pdfJsDoc) return;
  if (state.mode === 'eraser') {
    isErasing = true;
    eraserSnapshotPushed = false;
    eraseAtClientPoint(e.clientX, e.clientY);
    e.stopPropagation();
    e.preventDefault();
  }
});

function eraseAtClientPoint(clientX, clientY) {
  const edits = state.pageEdits[state.currentPage];
  if (!edits) return;

  const rect = els.objectLayer.getBoundingClientRect();
  if (clientX < rect.left || clientX > rect.right || clientY < rect.top || clientY > rect.bottom) {
    return;
  }

  const xNorm = (clientX - rect.left) / rect.width;
  const yNorm = (clientY - rect.top) / rect.height;
  const padPx = Math.max(10, Number(els.brushSizeRange.value) * 1.8);
  const radiusNormX = Math.max(12, Number(els.brushSizeRange.value) * 2.2) / rect.width;
  const radiusNormY = Math.max(12, Number(els.brushSizeRange.value) * 2.2) / rect.height;

  // 1. Check DOM Placed Objects via direct hit AND bounding-box overlap (100% reliable after rotation)
  const hitIds = new Set();
  const domTarget = document.elementFromPoint(clientX, clientY);
  const placedWrap = domTarget ? domTarget.closest('.placed-obj') : null;
  if (placedWrap && placedWrap.dataset.id) {
    hitIds.add(placedWrap.dataset.id);
  }

  els.objectLayer.querySelectorAll('.placed-obj').forEach((el) => {
    const b = el.getBoundingClientRect();
    if (
      clientX >= b.left - padPx * 0.4 &&
      clientX <= b.right + padPx * 0.4 &&
      clientY >= b.top - padPx * 0.4 &&
      clientY <= b.bottom + padPx * 0.4
    ) {
      if (el.dataset.id) hitIds.add(el.dataset.id);
    }
  });

  let removedObj = false;
  if (hitIds.size > 0) {
    if (!eraserSnapshotPushed) {
      pushUndoSnapshot(false);
      eraserSnapshotPushed = true;
    }
    const beforeLen = edits.objects.length;
    edits.objects = edits.objects.filter((o) => !hitIds.has(o.id));
    removedObj = edits.objects.length !== beforeLen;
  }

  if (removedObj) {
    renderPlacedObjects();
  }

  // 2. Check Freehand Pencil / Highlighter Strokes within eraser radius
  const beforeStrokes = edits.strokes.length;
  const remainingStrokes = edits.strokes.filter((stroke) => {
    for (let i = 0; i < stroke.points.length; i++) {
      const pt = stroke.points[i];
      const dx = (pt.x - xNorm) / radiusNormX;
      const dy = (pt.y - yNorm) / radiusNormY;
      if (dx * dx + dy * dy <= 1.0) {
        return false; // Erase this stroke
      }
      if (i > 0) {
        const prev = stroke.points[i - 1];
        const midX = (pt.x + prev.x) / 2;
        const midY = (pt.y + prev.y) / 2;
        const mdx = (midX - xNorm) / radiusNormX;
        const mdy = (midY - yNorm) / radiusNormY;
        if (mdx * mdx + mdy * mdy <= 1.0) {
          return false;
        }
      }
    }
    return true;
  });

  if (remainingStrokes.length !== beforeStrokes) {
    if (!eraserSnapshotPushed) {
      pushUndoSnapshot(false);
      eraserSnapshotPushed = true;
    }
    edits.strokes = remainingStrokes;
    redrawStrokes();
  }
}

function redrawStrokes() {
  const dpr = window.devicePixelRatio || 1;
  const cssW = els.drawCanvas.width / dpr;
  const cssH = els.drawCanvas.height / dpr;
  const ctx = els.drawCanvas.getContext('2d');

  ctx.save();
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, cssW, cssH);

  const edits = state.pageEdits[state.currentPage];
  if (edits && edits.strokes) {
    for (const stroke of edits.strokes) {
      if (stroke.points.length < 2) continue;
      ctx.save();
      ctx.strokeStyle = stroke.color;
      ctx.globalAlpha = stroke.isHighlighter ? 0.35 : 1.0;
      ctx.lineWidth = stroke.widthNorm * cssW;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.beginPath();
      ctx.moveTo(stroke.points[0].x * cssW, stroke.points[0].y * cssH);
      for (let i = 1; i < stroke.points.length; i++) {
        ctx.lineTo(stroke.points[i].x * cssW, stroke.points[i].y * cssH);
      }
      ctx.stroke();
      ctx.restore();
    }
  }
  ctx.restore();
}

/* ==================== DRAG-TO-DRAW MARKUP SHAPES + CLICK TEXT/SYMBOLS ==================== */
let creatingShapeObj = null;
let shapeCreateStart = null;

els.objectLayer.addEventListener('pointerdown', (e) => {
  if (!state.pdfJsDoc || state.mode !== 'markup') return;
  if (e.target !== els.objectLayer) return;
  pushUndoSnapshot(false);

  const rect = els.objectLayer.getBoundingClientRect();
  const startX = (e.clientX - rect.left) / rect.width;
  const startY = (e.clientY - rect.top) / rect.height;
  const strokePx = Number(els.shapeStrokeInput.value) || 3;

  shapeCreateStart = { x: startX, y: startY, layerW: rect.width, layerH: rect.height };
  creatingShapeObj = {
    id: uid(),
    type: 'shape',
    shape: state.activeShape,
    xNorm: startX,
    yNorm: startY,
    wNorm: 0.02,
    hNorm: 0.02,
    color: state.activeColor,
    strokeNorm: strokePx / rect.width,
    fill: els.shapeFillToggle.checked,
    rotation: 0
  };

  ensurePageEditSlot(state.currentPage).objects.push(creatingShapeObj);
  renderPlacedObjects(creatingShapeObj.id);
});

window.addEventListener('pointermove', (e) => {
  if (!creatingShapeObj || !shapeCreateStart) return;
  const rect = els.objectLayer.getBoundingClientRect();
  const curX = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const curY = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));

  let dx = curX - shapeCreateStart.x;
  let dy = curY - shapeCreateStart.y;

  if (creatingShapeObj.shape === 'square') {
    const sidePx = Math.max(Math.abs(dx * rect.width), Math.abs(dy * rect.height), 24);
    const wNorm = sidePx / rect.width;
    const hNorm = sidePx / rect.height;
    creatingShapeObj.xNorm = dx >= 0 ? shapeCreateStart.x : Math.max(0, shapeCreateStart.x - wNorm);
    creatingShapeObj.yNorm = dy >= 0 ? shapeCreateStart.y : Math.max(0, shapeCreateStart.y - hNorm);
    creatingShapeObj.wNorm = wNorm;
    creatingShapeObj.hNorm = hNorm;
  } else {
    creatingShapeObj.xNorm = Math.min(shapeCreateStart.x, curX);
    creatingShapeObj.yNorm = Math.min(shapeCreateStart.y, curY);
    creatingShapeObj.wNorm = Math.max(0.03, Math.abs(dx));
    creatingShapeObj.hNorm = Math.max(0.025, Math.abs(dy));
  }
  renderPlacedObjects(creatingShapeObj.id);
});

window.addEventListener('pointerup', () => {
  if (creatingShapeObj) {
    // Ensure a clean usable minimum size if the user just clicked instead of dragging
    if (creatingShapeObj.wNorm < 0.035 && creatingShapeObj.hNorm < 0.035) {
      const rect = els.objectLayer.getBoundingClientRect();
      creatingShapeObj.wNorm = 0.16;
      creatingShapeObj.hNorm =
        creatingShapeObj.shape === 'square'
          ? (0.16 * rect.width) / rect.height
          : creatingShapeObj.shape === 'arrow' || creatingShapeObj.shape === 'parallel'
          ? 0.06
          : 0.11;
      renderPlacedObjects(creatingShapeObj.id);
    }
    creatingShapeObj = null;
    shapeCreateStart = null;
    setMode(null);
    scheduleActiveThumbnailRefresh();
  }
});

els.objectLayer.addEventListener('click', (e) => {
  if (!state.pdfJsDoc) return;
  if (e.target !== els.objectLayer) return;
  if (state.mode === 'eraser' || state.mode === 'markup') return;

  const rect = els.objectLayer.getBoundingClientRect();
  const xNorm = (e.clientX - rect.left) / rect.width;
  const yNorm = (e.clientY - rect.top) / rect.height;

  if (state.mode === 'text') {
    addTextBoxObject(xNorm, yNorm, '');
    setMode(null);
  } else if (state.mode === 'symbol') {
    addSymbolObject(xNorm, yNorm);
  } else {
    selectObject(null);
  }
});

function addTextBoxObject(xNorm = 0.15, yNorm = 0.15, initialText = 'এখানে লিখুন / Type here') {
  if (!state.pdfJsDoc) {
    showToast('Open a PDF first to add text.');
    return;
  }
  pushUndoSnapshot(false);
  const rect = els.objectLayer.getBoundingClientRect();
  const fontSizePx = Number(els.textSizeInput.value) || 20;

  const obj = {
    id: uid(),
    type: 'text',
    xNorm: Math.min(0.85, Math.max(0.01, xNorm)),
    yNorm: Math.min(0.9, Math.max(0.01, yNorm)),
    text: initialText,
    fontFamily: els.textFontSelect.value,
    weightMode: els.textWeightSelect ? els.textWeightSelect.value : state.textWeightMode,
    fontSizeNorm: fontSizePx / rect.height,
    padXNorm: 4 / rect.width,
    padYNorm: 2 / rect.height,
    color: state.activeColor,
    bold: state.textBold,
    italic: state.textItalic,
    bgFill: state.textBg,
    rotation: 0
  };

  ensurePageEditSlot(state.currentPage).objects.push(obj);
  renderPlacedObjects(obj.id, true);
  scheduleActiveThumbnailRefresh();
}

function addSymbolObject(xNorm = 0.3, yNorm = 0.3) {
  if (!state.pdfJsDoc) return;
  pushUndoSnapshot(false);
  const rect = els.objectLayer.getBoundingClientRect();
  const sym = els.customSymbolInput.value || state.activeSymbol || '✓';
  const sizePx = Number(els.symbolSizeInput.value) || 38;
  const wNorm = (sizePx * 1.2) / rect.width;
  const hNorm = (sizePx * 1.2) / rect.height;

  const obj = {
    id: uid(),
    type: 'symbol',
    xNorm: Math.max(0.01, Math.min(0.92, xNorm - wNorm / 2)),
    yNorm: Math.max(0.01, Math.min(0.92, yNorm - hNorm / 2)),
    wNorm,
    hNorm,
    symbol: sym,
    color: state.activeColor,
    rotation: 0
  };

  ensurePageEditSlot(state.currentPage).objects.push(obj);
  renderPlacedObjects(obj.id);
  scheduleActiveThumbnailRefresh();
}

function addMarkupShapeQuick(shapeType) {
  if (!state.pdfJsDoc) {
    showToast('Open a PDF first to place markup shapes.');
    return;
  }
  pushUndoSnapshot(false);
  const rect = els.objectLayer.getBoundingClientRect();
  const strokePx = Number(els.shapeStrokeInput.value) || 3;
  const wNorm = 0.2;
  const hNorm =
    shapeType === 'square'
      ? (0.2 * rect.width) / rect.height
      : shapeType === 'arrow' || shapeType === 'parallel'
      ? 0.065
      : 0.13;

  const obj = {
    id: uid(),
    type: 'shape',
    shape: shapeType,
    xNorm: 0.32,
    yNorm: 0.32,
    wNorm,
    hNorm,
    color: state.activeColor,
    strokeNorm: strokePx / rect.width,
    fill: els.shapeFillToggle.checked,
    rotation: 0
  };

  ensurePageEditSlot(state.currentPage).objects.push(obj);
  setMode(null);
  renderPlacedObjects(obj.id);
}

async function addSignatureObject(dataUrl) {
  if (!state.pdfJsDoc) return;
  pushUndoSnapshot(false);
  let wNorm = 0.24;
  let hNorm = 0.095;
  let aspectRatio = 2.5; // naturalWidth / naturalHeight — strictly locked during resizing!

  try {
    const sigImg = await loadImageAsync(dataUrl);
    const natW = sigImg.naturalWidth || 250;
    const natH = sigImg.naturalHeight || 100;
    aspectRatio = natW / natH;

    const layerW = els.objectLayer.clientWidth || 600;
    const layerH = els.objectLayer.clientHeight || 840;
    let targetPxW = layerW * 0.24;
    let targetPxH = targetPxW / aspectRatio;

    // If tall picture, fit proportionally without EVER squashing/flattening the aspect ratio!
    if (targetPxH > layerH * 0.38) {
      targetPxH = layerH * 0.38;
      targetPxW = targetPxH * aspectRatio;
    }

    wNorm = targetPxW / layerW;
    hNorm = targetPxH / layerH;
  } catch (_) {}

  const obj = {
    id: uid(),
    type: 'signature',
    xNorm: 0.32,
    yNorm: 0.68,
    wNorm,
    hNorm,
    aspectRatio,
    rotation: 0,
    dataUrl
  };
  ensurePageEditSlot(state.currentPage).objects.push(obj);
  setMode(null);
  renderPlacedObjects(obj.id);
  scheduleActiveThumbnailRefresh();
  showToast('Signature placed with locked aspect ratio! Drag corner to scale or top ↻ handle to rotate.');
}

function syncDomTextObjectsToState() {
  const edits = state.pageEdits[state.currentPage];
  if (!edits) return;
  const layerW = els.objectLayer.clientWidth || 600;
  const layerH = els.objectLayer.clientHeight || 800;
  document.querySelectorAll('.placed-text-content').forEach((el) => {
    const id = el.dataset.objId;
    const found = edits.objects.find((o) => o.id === id);
    if (found) {
      found.text = el.innerText;
      found.padXNorm = 4 / layerW;
      found.padYNorm = 2 / layerH;
      found.lastWNorm = (el.offsetWidth || 80) / layerW;
      found.lastHNorm = (el.offsetHeight || 24) / layerH;
    }
  });
}

function syncRotationControlsWithSelected(id) {
  if (!els.objRotationInput || !els.objRotationSlider) return;
  const edits = state.pageEdits[state.currentPage];
  const obj = edits && id ? edits.objects.find((o) => o.id === id) : null;
  const deg = obj ? Math.round(obj.rotation || 0) : 0;
  els.objRotationInput.value = deg;
  const sliderVal = Math.max(-180, Math.min(180, ((deg + 180) % 360 + 360) % 360 - 180));
  els.objRotationSlider.value = sliderVal;
}

function selectObject(id) {
  state.selectedObjectId = id;
  document.querySelectorAll('.placed-obj').forEach((el) => {
    el.classList.toggle('selected', el.dataset.id === id);
  });
  syncRotationControlsWithSelected(id);
}

function createShapeSvgElement(obj, pxW, pxH) {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('class', 'placed-shape-svg');
  svg.setAttribute('viewBox', `0 0 ${Math.max(10, pxW)} ${Math.max(10, pxH)}`);

  const sw = Math.max(1.5, obj.strokeNorm * (els.objectLayer.clientWidth || 600));
  const fillVal = obj.fill ? hexToRgba(obj.color, 0.18) : 'none';

  if (obj.shape === 'rectangle' || obj.shape === 'square') {
    const r = document.createElementNS(ns, 'rect');
    r.setAttribute('x', '0');
    r.setAttribute('y', '0');
    r.setAttribute('width', Math.max(4, pxW));
    r.setAttribute('height', Math.max(4, pxH));
    r.setAttribute('stroke', obj.color);
    r.setAttribute('stroke-width', sw);
    r.setAttribute('fill', fillVal);
    svg.appendChild(r);
  } else if (obj.shape === 'circle') {
    const el = document.createElementNS(ns, 'ellipse');
    el.setAttribute('cx', pxW / 2);
    el.setAttribute('cy', pxH / 2);
    el.setAttribute('rx', Math.max(2, pxW / 2));
    el.setAttribute('ry', Math.max(2, pxH / 2));
    el.setAttribute('stroke', obj.color);
    el.setAttribute('stroke-width', sw);
    el.setAttribute('fill', fillVal);
    svg.appendChild(el);
  } else if (obj.shape === 'arrow') {
    const midY = pxH / 2;
    const headLen = Math.min(Math.max(sw * 4, 14), Math.max(14, pxW * 0.35));
    const headHalfH = Math.min(Math.max(sw * 2.6, 9), Math.max(9, pxH * 0.45));

    const line = document.createElementNS(ns, 'line');
    line.setAttribute('x1', '0');
    line.setAttribute('y1', midY);
    line.setAttribute('x2', Math.max(0, pxW - headLen * 0.7));
    line.setAttribute('y2', midY);
    line.setAttribute('stroke', obj.color);
    line.setAttribute('stroke-width', sw);
    line.setAttribute('stroke-linecap', 'round');

    const poly = document.createElementNS(ns, 'polygon');
    poly.setAttribute(
      'points',
      `${pxW},${midY} ${pxW - headLen},${midY - headHalfH} ${pxW - headLen},${midY + headHalfH}`
    );
    poly.setAttribute('fill', obj.color);
    svg.append(line, poly);
  } else if (obj.shape === 'parallel') {
    const offset = Math.max(4, pxH * 0.28);
    const l1 = document.createElementNS(ns, 'line');
    l1.setAttribute('x1', '0');
    l1.setAttribute('y1', offset);
    l1.setAttribute('x2', pxW);
    l1.setAttribute('y2', offset);
    l1.setAttribute('stroke', obj.color);
    l1.setAttribute('stroke-width', sw);
    l1.setAttribute('stroke-linecap', 'round');

    const l2 = document.createElementNS(ns, 'line');
    l2.setAttribute('x1', '0');
    l2.setAttribute('y1', pxH - offset);
    l2.setAttribute('x2', pxW);
    l2.setAttribute('y2', pxH - offset);
    l2.setAttribute('stroke', obj.color);
    l2.setAttribute('stroke-width', sw);
    l2.setAttribute('stroke-linecap', 'round');
    svg.append(l1, l2);
  }

  return svg;
}

function renderPlacedObjects(focusId = null, focusEditable = false) {
  if (!creatingShapeObj) {
    syncDomTextObjectsToState();
  }
  els.objectLayer.innerHTML = '';
  const edits = state.pageEdits[state.currentPage];
  if (!edits) return;

  const layerW = els.objectLayer.clientWidth || parseFloat(els.pageWrapper.style.width) || 600;
  const layerH = els.objectLayer.clientHeight || parseFloat(els.pageWrapper.style.height) || 800;

  edits.objects.forEach((obj) => {
    const wrap = document.createElement('div');
    wrap.className = 'placed-obj' + (obj.id === focusId ? ' selected' : '');
    wrap.dataset.id = obj.id;
    wrap.style.left = obj.xNorm * layerW + 'px';
    wrap.style.top = obj.yNorm * layerH + 'px';
    wrap.style.transform = `rotate(${obj.rotation || 0}deg)`;

    // Delete / Erase button on hover
    const delBtn = document.createElement('button');
    delBtn.className = 'obj-delete-btn';
    delBtn.textContent = '✕';
    delBtn.title = 'Erase / Delete';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      pushUndoSnapshot(false);
      edits.objects = edits.objects.filter((o) => o.id !== obj.id);
      if (state.selectedObjectId === obj.id) state.selectedObjectId = null;
      renderPlacedObjects();
      scheduleActiveThumbnailRefresh();
    });
    wrap.appendChild(delBtn);

    // Interactive Green Rotation Handle + Stem for EVERY object (Text, Shapes, Symbols, Signatures)
    const rotStem = document.createElement('div');
    rotStem.className = 'obj-rotate-stem';
    const rotHandle = document.createElement('div');
    rotHandle.className = 'obj-rotate-handle';
    rotHandle.textContent = '↻';
    rotHandle.title = 'Drag to rotate freely (Hold Shift to snap 15°)';
    wrap.append(rotStem, rotHandle);
    makeRotatable(wrap, obj, rotHandle);

    if (obj.type === 'text') {
      const dragBar = document.createElement('div');
      dragBar.className = 'obj-drag-bar';
      dragBar.title = 'Drag to move text box';
      wrap.appendChild(dragBar);

      const content = document.createElement('div');
      content.className = 'placed-text-content';
      content.contentEditable = 'true';
      content.dataset.objId = obj.id;
      content.innerText = obj.text;
      content.style.fontFamily = obj.fontFamily;
      content.style.fontSize = obj.fontSizeNorm * layerH + 'px';
      content.style.color = obj.color;
      content.style.fontWeight = obj.bold ? '700' : getOpticalNormalWeight(obj);
      content.style.fontStyle = obj.italic ? 'italic' : 'normal';
      content.style.backgroundColor = obj.bgFill ? '#ffffff' : 'transparent';

      content.addEventListener('focus', () => {
        if (state.mode === 'eraser') return;
        selectObject(obj.id);
        state.lastFocusedTextEl = content;
      });
      content.addEventListener('input', () => {
        obj.text = content.innerText;
        obj.padXNorm = 4 / layerW;
        obj.padYNorm = 2 / layerH;
        obj.lastWNorm = (content.offsetWidth || 80) / layerW;
        obj.lastHNorm = (content.offsetHeight || 24) / layerH;
        scheduleActiveThumbnailRefresh();
      });

      wrap.appendChild(content);
      makeDraggable(wrap, obj, dragBar);

      // Measure initial unrotated offsetWidth/offsetHeight once mounted
      requestAnimationFrame(() => {
        if (content.offsetWidth > 0) {
          obj.lastWNorm = content.offsetWidth / layerW;
          obj.lastHNorm = content.offsetHeight / layerH;
        }
      });

      if (focusId === obj.id && focusEditable) {
        setTimeout(() => {
          content.focus();
          document.execCommand('selectAll', false, null);
        }, 20);
      }
    } else if (obj.type === 'shape') {
      const pxW = obj.wNorm * layerW;
      const pxH = obj.hNorm * layerH;
      wrap.style.width = pxW + 'px';
      wrap.style.height = pxH + 'px';

      wrap.appendChild(createShapeSvgElement(obj, pxW, pxH));

      const resizeHandle = document.createElement('div');
      resizeHandle.className = 'obj-resize-handle';
      wrap.appendChild(resizeHandle);

      makeDraggable(wrap, obj, wrap);
      makeResizable(wrap, obj, resizeHandle, obj.shape === 'square' ? 1.0 : null);
    } else if (obj.type === 'symbol') {
      const pxW = obj.wNorm * layerW;
      const pxH = obj.hNorm * layerH;
      wrap.style.width = pxW + 'px';
      wrap.style.height = pxH + 'px';

      const symEl = document.createElement('div');
      symEl.className = 'placed-symbol-content';
      symEl.textContent = obj.symbol;
      symEl.style.fontSize = Math.min(pxW, pxH) * 0.86 + 'px';
      symEl.style.color = obj.color;
      wrap.appendChild(symEl);

      const resizeHandle = document.createElement('div');
      resizeHandle.className = 'obj-resize-handle';
      wrap.appendChild(resizeHandle);

      makeDraggable(wrap, obj, wrap);
      makeResizable(wrap, obj, resizeHandle, 1.0, (nw, nh) => {
        symEl.style.fontSize = Math.min(nw, nh) * 0.86 + 'px';
      });
    } else if (obj.type === 'signature') {
      const pxW = obj.wNorm * layerW;
      // Enforce true picture aspectRatio so signature NEVER looks flat or stretched!
      const lockedAspect = obj.aspectRatio || (pxW / Math.max(16, obj.hNorm * layerH));
      const pxH = pxW / lockedAspect;
      obj.hNorm = pxH / layerH;

      wrap.style.width = pxW + 'px';
      wrap.style.height = pxH + 'px';

      const img = document.createElement('img');
      img.className = 'placed-sig-img';
      img.src = obj.dataUrl;
      if (!obj.aspectRatio) {
        img.onload = () => {
          if (img.naturalWidth && img.naturalHeight) {
            obj.aspectRatio = img.naturalWidth / img.naturalHeight;
            const fixedH = (obj.wNorm * layerW) / obj.aspectRatio;
            obj.hNorm = fixedH / layerH;
            wrap.style.height = fixedH + 'px';
          }
        };
      }
      wrap.appendChild(img);

      const resizeHandle = document.createElement('div');
      resizeHandle.className = 'obj-resize-handle';
      wrap.appendChild(resizeHandle);

      makeDraggable(wrap, obj, wrap);
      makeResizable(wrap, obj, resizeHandle, lockedAspect);
    }

    wrap.addEventListener('pointerdown', () => {
      if (state.mode === 'eraser') return;
      selectObject(obj.id);
    });

    els.objectLayer.appendChild(wrap);
  });

  if (focusId) {
    syncRotationControlsWithSelected(focusId);
  }
}

function makeRotatable(containerEl, obj, handleEl) {
  let rotating = false;
  let centerClientX = 0;
  let centerClientY = 0;
  let startPointerAngle = 0;
  let origRotation = 0;

  handleEl.addEventListener('pointerdown', (e) => {
    if (state.mode === 'eraser') return;
    pushUndoSnapshot(false);
    selectObject(obj.id);
    rotating = true;

    const r = containerEl.getBoundingClientRect();
    centerClientX = r.left + r.width / 2;
    centerClientY = r.top + r.height / 2;
    startPointerAngle = (Math.atan2(e.clientY - centerClientY, e.clientX - centerClientX) * 180) / Math.PI;
    origRotation = obj.rotation || 0;

    e.stopPropagation();
    e.preventDefault();
  });

  window.addEventListener('pointermove', (e) => {
    if (!rotating) return;
    const curAngle = (Math.atan2(e.clientY - centerClientY, e.clientX - centerClientX) * 180) / Math.PI;
    let newRot = origRotation + (curAngle - startPointerAngle);
    if (e.shiftKey) {
      newRot = Math.round(newRot / 15) * 15;
    } else {
      newRot = Math.round(newRot);
    }
    // Normalize into [-180, 180] for clean display
    newRot = ((((newRot + 180) % 360) + 360) % 360) - 180;
    obj.rotation = newRot;
    containerEl.style.transform = `rotate(${newRot}deg)`;
    syncRotationControlsWithSelected(obj.id);
  });

  window.addEventListener('pointerup', () => {
    if (rotating) {
      rotating = false;
      scheduleActiveThumbnailRefresh();
    }
  });
}

function makeDraggable(containerEl, obj, handleEl) {
  let dragging = false;
  let moved = false;
  let startX = 0;
  let startY = 0;
  let origLeft = 0;
  let origTop = 0;

  handleEl.addEventListener('pointerdown', (e) => {
    if (state.mode === 'eraser') return;
    if (
      e.target.classList.contains('obj-delete-btn') ||
      e.target.classList.contains('obj-resize-handle') ||
      e.target.classList.contains('obj-rotate-handle')
    ) {
      return;
    }
    dragging = true;
    moved = false;
    startX = e.clientX;
    startY = e.clientY;
    origLeft = parseFloat(containerEl.style.left) || 0;
    origTop = parseFloat(containerEl.style.top) || 0;
    e.stopPropagation();
  });

  window.addEventListener('pointermove', (e) => {
    if (!dragging) return;
    if (!moved && (Math.abs(e.clientX - startX) > 2 || Math.abs(e.clientY - startY) > 2)) {
      pushUndoSnapshot(false);
      moved = true;
    }
    const layerW = els.objectLayer.clientWidth;
    const layerH = els.objectLayer.clientHeight;
    const nx = Math.max(-20, Math.min(layerW - 14, origLeft + (e.clientX - startX)));
    const ny = Math.max(-20, Math.min(layerH - 14, origTop + (e.clientY - startY)));
    containerEl.style.left = nx + 'px';
    containerEl.style.top = ny + 'px';
    obj.xNorm = nx / layerW;
    obj.yNorm = ny / layerH;
  });

  window.addEventListener('pointerup', () => {
    if (dragging) {
      dragging = false;
      if (moved) scheduleActiveThumbnailRefresh();
    }
  });
}

/**
 * Mouse Resizer with Locked Aspect Ratio Support (`lockedAspectRatio = width / height`)
 * and Rotation-Aware Local Axis Projection!
 * For signatures/pictures, `lockedAspectRatio` guarantees the image NEVER flattens or stretches
 * no matter how large or small the user drags it!
 */
function makeResizable(containerEl, obj, handleEl, lockedAspectRatio = null, onLiveResize = null) {
  let resizing = false;
  let startX = 0;
  let startY = 0;
  let origW = 0;
  let origH = 0;

  handleEl.addEventListener('pointerdown', (e) => {
    if (state.mode === 'eraser') return;
    pushUndoSnapshot(false);
    resizing = true;
    startX = e.clientX;
    startY = e.clientY;
    origW = parseFloat(containerEl.style.width) || 80;
    origH = parseFloat(containerEl.style.height) || 80;
    e.stopPropagation();
  });

  window.addEventListener('pointermove', (e) => {
    if (!resizing) return;
    const layerW = els.objectLayer.clientWidth;
    const layerH = els.objectLayer.clientHeight;

    // Project mouse delta onto the object's local rotated axes so resizing works smoothly at any angle!
    const rad = ((obj.rotation || 0) * Math.PI) / 180;
    const rawDx = e.clientX - startX;
    const rawDy = e.clientY - startY;
    const localDx = rawDx * Math.cos(rad) + rawDy * Math.sin(rad);
    const localDy = -rawDx * Math.sin(rad) + rawDy * Math.cos(rad);

    let nw = Math.max(18, origW + localDx);
    let nh = Math.max(18, origH + localDy);

    const activeAspect = obj.type === 'signature' ? (obj.aspectRatio || lockedAspectRatio) : lockedAspectRatio;
    if (activeAspect && activeAspect > 0) {
      // Scale uniformly along diagonal so large or small resizing keeps exact original proportions!
      const scaleByW = nw / Math.max(1, origW);
      const scaleByH = nh / Math.max(1, origH);
      const uniformScale = Math.max(0.15, (scaleByW + scaleByH) / 2);
      nw = Math.max(18, origW * uniformScale);
      nh = Math.max(12, nw / activeAspect);
    }

    containerEl.style.width = nw + 'px';
    containerEl.style.height = nh + 'px';
    obj.wNorm = nw / layerW;
    obj.hNorm = nh / layerH;

    if (obj.type === 'shape') {
      const oldSvg = containerEl.querySelector('svg');
      if (oldSvg) oldSvg.replaceWith(createShapeSvgElement(obj, nw, nh));
    }
    if (onLiveResize) onLiveResize(nw, nh);
  });

  window.addEventListener('pointerup', () => {
    if (resizing) {
      resizing = false;
      scheduleActiveThumbnailRefresh();
    }
  });
}

/* ==================== CROP & ROTATE PDF ==================== */
function initDefaultCropBox() {
  state.cropRect = { x: 0.1, y: 0.1, w: 0.8, h: 0.8 };
  updateCropBoxDom();
}

function updateCropBoxDom() {
  if (!state.cropRect) return;
  const W = els.pageWrapper.clientWidth;
  const H = els.pageWrapper.clientHeight;
  els.cropBox.style.left = state.cropRect.x * W + 'px';
  els.cropBox.style.top = state.cropRect.y * H + 'px';
  els.cropBox.style.width = state.cropRect.w * W + 'px';
  els.cropBox.style.height = state.cropRect.h * H + 'px';
}

let cropSelecting = false;
let cropStart = { x: 0, y: 0 };

els.cropLayer.addEventListener('pointerdown', (e) => {
  if (e.target.closest('.crop-actions-bar')) return;
  const rect = els.cropLayer.getBoundingClientRect();
  cropSelecting = true;
  cropStart = {
    x: Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width)),
    y: Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height))
  };
  state.cropRect = { x: cropStart.x, y: cropStart.y, w: 0.02, h: 0.02 };
  updateCropBoxDom();
});

window.addEventListener('pointermove', (e) => {
  if (!cropSelecting) return;
  const rect = els.cropLayer.getBoundingClientRect();
  const cx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const cy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
  state.cropRect = {
    x: Math.min(cropStart.x, cx),
    y: Math.min(cropStart.y, cy),
    w: Math.max(0.04, Math.abs(cx - cropStart.x)),
    h: Math.max(0.04, Math.abs(cy - cropStart.y))
  };
  updateCropBoxDom();
});

window.addEventListener('pointerup', () => {
  cropSelecting = false;
});

document.getElementById('btnApplyCrop').addEventListener('click', async () => {
  if (!state.pdfBytes || !state.cropRect) return;
  try {
    setLoading(true, 'Cropping PDF page...');
    pushUndoSnapshot(true);
    // Remap current page live edits into cropped sub-rectangle instead of flattening!
    const cr = state.cropRect;
    const curEdits = state.pageEdits[state.currentPage];
    if (curEdits) {
      curEdits.strokes.forEach((st) => {
        st.points = st.points.map((pt) => ({
          x: (pt.x - cr.x) / cr.w,
          y: (pt.y - cr.y) / cr.h
        }));
        st.widthNorm = st.widthNorm / cr.w;
      });
      curEdits.objects.forEach((ob) => {
        ob.xNorm = (ob.xNorm - cr.x) / cr.w;
        ob.yNorm = (ob.yNorm - cr.y) / cr.h;
        if (ob.type === 'text') {
          ob.fontSizeNorm = ob.fontSizeNorm / cr.h;
          if (ob.padXNorm) ob.padXNorm = ob.padXNorm / cr.w;
          if (ob.padYNorm) ob.padYNorm = ob.padYNorm / cr.h;
        } else {
          ob.wNorm = ob.wNorm / cr.w;
          ob.hNorm = ob.hNorm / cr.h;
          if (ob.strokeNorm) ob.strokeNorm = ob.strokeNorm / cr.w;
        }
      });
    }

    const pdfDoc = await PDFDocument.load(state.pdfBytes);
    const page = pdfDoc.getPages()[state.currentPage - 1];
    const box = page.getCropBox();
    const rot = ((page.getRotation().angle % 360) + 360) % 360;

    const u = state.cropRect.x;
    const du = state.cropRect.w;
    const dv = state.cropRect.h;
    const v = 1 - state.cropRect.y - dv;

    let newX, newY, newW, newH;
    if (rot === 0) {
      newX = box.x + u * box.width;
      newY = box.y + v * box.height;
      newW = du * box.width;
      newH = dv * box.height;
    } else if (rot === 90) {
      newX = box.x + (1 - v - dv) * box.width;
      newY = box.y + u * box.height;
      newW = dv * box.width;
      newH = du * box.height;
    } else if (rot === 180) {
      newX = box.x + (1 - u - du) * box.width;
      newY = box.y + (1 - v - dv) * box.height;
      newW = du * box.width;
      newH = dv * box.height;
    } else {
      newX = box.x + v * box.width;
      newY = box.y + (1 - u - du) * box.height;
      newW = dv * box.width;
      newH = du * box.height;
    }

    page.setCropBox(newX, newY, newW, newH);
    page.setMediaBox(newX, newY, newW, newH);

    const saved = await pdfDoc.save();
    setMode(null);
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(`Page ${state.currentPage} cropped!`);
  } catch (err) {
    showToast('Crop failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});

document.getElementById('btnCancelCrop').addEventListener('click', () => setMode(null));

function transformPointByRotation(u, v, deltaAngle) {
  const d = ((deltaAngle % 360) + 360) % 360;
  if (d === 90) return { x: 1 - v, y: u };
  if (d === 270) return { x: v, y: 1 - u };
  if (d === 180) return { x: 1 - u, y: 1 - v };
  return { x: u, y: v };
}

/**
 * Non-destructively rotates all live edits (Text boxes, Pencil strokes, Markup shapes,
 * Symbols, Signatures) on a page when the page is rotated, keeping them 100% live,
 * editable, erasable, undoable, and clearable!
 */
function rotateSinglePageEditsInPlace(pageNum, deltaAngle, oldAspectWOverH) {
  const edits = state.pageEdits[pageNum];
  if (!edits) return;
  const d = ((deltaAngle % 360) + 360) % 360;
  if (d === 0) return;

  const swappedAxes = d === 90 || d === 270;
  // oldAspect = oldW / oldH. When 90°/270° rotates the page, newW = oldH and newH = oldW!
  // To preserve exact physical size in PDF points (wPt = wNorm * W, hPt = hNorm * H) while
  // visually rotating the object's orientation by +deltaAngle (`obj.rotation += deltaAngle`):
  //   new_wNorm = (old_wNorm * oldW) / newW = old_wNorm * (oldW / oldH) = old_wNorm * oldAspectWOverH
  //   new_hNorm = (old_hNorm * oldH) / newH = old_hNorm * (oldH / oldW) = old_hNorm / oldAspectWOverH
  const invAspect = swappedAxes ? 1 / oldAspectWOverH : 1;

  // 1. Transform freehand pencil & highlighter strokes (points rotate visually with the page!)
  edits.strokes.forEach((stroke) => {
    stroke.points = stroke.points.map((pt) => transformPointByRotation(pt.x, pt.y, d));
    if (swappedAxes) {
      stroke.widthNorm = stroke.widthNorm * oldAspectWOverH;
    }
  });

  // 2. Visually rotate EVERY live object (Text, Signatures, Shapes, Symbols) by deltaAngle
  //    around its page-mapped center while keeping it 100% non-permanent, editable & erasable!
  edits.objects.forEach((obj) => {
    const rawNewRot = (obj.rotation || 0) + deltaAngle;
    obj.rotation = ((((rawNewRot + 180) % 360) + 360) % 360) - 180;

    if (obj.type === 'text') {
      const oldW = obj.lastWNorm || 0.14;
      const oldH = obj.lastHNorm || obj.fontSizeNorm * 1.4;
      const centerOld = { x: obj.xNorm + oldW / 2, y: obj.yNorm + oldH / 2 };
      const centerNew = transformPointByRotation(centerOld.x, centerOld.y, d);

      const newW = swappedAxes ? oldW * oldAspectWOverH : oldW;
      const newH = swappedAxes ? oldH * invAspect : oldH;

      obj.xNorm = centerNew.x - newW / 2;
      obj.yNorm = centerNew.y - newH / 2;

      if (swappedAxes) {
        obj.fontSizeNorm = obj.fontSizeNorm * invAspect;
        if (obj.padXNorm !== undefined) obj.padXNorm = obj.padXNorm * oldAspectWOverH;
        if (obj.padYNorm !== undefined) obj.padYNorm = obj.padYNorm * invAspect;
        obj.lastWNorm = newW;
        obj.lastHNorm = newH;
      }
    } else {
      const oldW = obj.wNorm || 0.15;
      const oldH = obj.hNorm || 0.1;
      const centerOld = { x: obj.xNorm + oldW / 2, y: obj.yNorm + oldH / 2 };
      const centerNew = transformPointByRotation(centerOld.x, centerOld.y, d);

      const newW = swappedAxes ? oldW * oldAspectWOverH : oldW;
      const newH = swappedAxes ? oldH * invAspect : oldH;

      obj.xNorm = centerNew.x - newW / 2;
      obj.yNorm = centerNew.y - newH / 2;
      obj.wNorm = newW;
      obj.hNorm = newH;

      if (obj.type === 'shape' && swappedAxes) {
        obj.strokeNorm = obj.strokeNorm * oldAspectWOverH;
      }
    }
  });
}

async function rotatePages(deltaAngle, allPages = false) {
  if (!state.pdfBytes) {
    showToast('Open a PDF first to rotate.');
    return;
  }
  try {
    setLoading(true, 'Rotating PDF (keeping edits live & erasable)...');
    syncDomTextObjectsToState();
    pushUndoSnapshot(true);

    const aspects = {};
    for (let p = 1; p <= state.totalPages; p++) {
      if (allPages || p === state.currentPage) {
        const jsPage = await state.pdfJsDoc.getPage(p);
        const vp = jsPage.getViewport({ scale: 1.0 });
        aspects[p] = vp.width / vp.height;
      }
    }

    // Rotate ONLY the base PDF pages — NEVER bake/flatten state.pageEdits!
    const pdfDoc = await PDFDocument.load(state.pdfBytes);
    const pages = pdfDoc.getPages();

    if (allPages) {
      pages.forEach((p, idx) => {
        p.setRotation(degrees((p.getRotation().angle + deltaAngle + 360) % 360));
        rotateSinglePageEditsInPlace(idx + 1, deltaAngle, aspects[idx + 1] || 0.707);
      });
    } else {
      const p = pages[state.currentPage - 1];
      p.setRotation(degrees((p.getRotation().angle + deltaAngle + 360) % 360));
      rotateSinglePageEditsInPlace(
        state.currentPage,
        deltaAngle,
        aspects[state.currentPage] || 0.707
      );
    }

    const saved = await pdfDoc.save();
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(
      allPages
        ? 'All pages rotated! Edits remain live, undoable & erasable.'
        : `Page ${state.currentPage} rotated! Edits remain live, undoable & erasable.`
    );
  } catch (err) {
    showToast('Rotate error: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnRotateLeft').addEventListener('click', () => rotatePages(-90, false));
document.getElementById('btnRotateRight').addEventListener('click', () => rotatePages(90, false));
document.getElementById('btnRotateAllRight').addEventListener('click', () => rotatePages(90, true));

/* ==================== ORGANIZE MODAL (WITH "+ ADD PDF FROM STORAGE" & DRAG REORDER) ==================== */
async function removeSinglePage(pageNumber1Based) {
  if (!state.pdfBytes) return;
  if (state.totalPages <= 1) {
    closeCurrentFileForFreshPage();
    return;
  }
  try {
    setLoading(true, `Removing page ${pageNumber1Based}...`);
    pushUndoSnapshot(true);

    const oldEdits = clonePageEdits(state.pageEdits);
    const pdfDoc = await PDFDocument.load(state.pdfBytes);
    pdfDoc.removePage(pageNumber1Based - 1);
    const saved = await pdfDoc.save();

    // Shift remaining pageEdits without baking them permanently
    const shiftedEdits = {};
    for (let p = 1; p <= state.totalPages; p++) {
      if (p < pageNumber1Based && oldEdits[p]) {
        shiftedEdits[p] = oldEdits[p];
      } else if (p > pageNumber1Based && oldEdits[p]) {
        shiftedEdits[p - 1] = oldEdits[p];
      }
    }
    state.pageEdits = shiftedEdits;

    if (state.currentPage > pdfDoc.getPageCount()) {
      state.currentPage = pdfDoc.getPageCount();
    }
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(`Removed page ${pageNumber1Based}.`);
  } catch (err) {
    showToast('Error removing page: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnDeleteCurrentPage').addEventListener('click', () => {
  if (state.pdfBytes) removeSinglePage(state.currentPage);
});

// Open Organize Modal — Works BOTH when a PDF is already open OR from scratch via "+ Add PDF from Storage"
document.getElementById('btnOpenOrganize').addEventListener('click', async () => {
  state.organizeSources = [];
  state.organizePages = [];

  if (state.pdfBytes) {
    syncDomTextObjectsToState();
    state.organizeSources.push({
      name: state.fileName,
      pdfBytes: new Uint8Array(state.pdfBytes),
      pdfJsDoc: state.pdfJsDoc,
      isCurrentWorkspace: true
    });
    for (let i = 0; i < state.totalPages; i++) {
      state.organizePages.push({ sourceIdx: 0, pageIndex: i, extraRotation: 0 });
    }
  }

  renderOrganizeGrid();
  openModal('organizeModal');
});

// Add PDF(s) from Storage inside Organize Modal
document.getElementById('organizeAddPdfInput').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  if (files.length === 0) return;

  try {
    setLoading(true, `Loading ${files.length} PDF(s) from storage...`);
    for (const f of files) {
      const buf = await f.arrayBuffer();
      const bytes = new Uint8Array(buf);
      const jsDoc = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;
      const sourceIdx = state.organizeSources.length;
      state.organizeSources.push({ name: f.name, pdfBytes: bytes, pdfJsDoc: jsDoc });

      for (let p = 0; p < jsDoc.numPages; p++) {
        state.organizePages.push({ sourceIdx, pageIndex: p, extraRotation: 0 });
      }
    }
    renderOrganizeGrid();
    showToast(`Added ${files.length} PDF(s) to Organize view!`);
  } catch (err) {
    console.error(err);
    showToast('Could not read PDF: ' + err.message);
  } finally {
    e.target.value = '';
    setLoading(false);
  }
});

let orgDragIdx = null;
let orgObserver = null;

function renderOrganizeGrid() {
  if (orgObserver) orgObserver.disconnect();
  const grid = document.getElementById('organizeGrid');
  grid.innerHTML = '';
  document.getElementById('organizePageCountBadge').textContent =
    `${state.organizePages.length} Pages`;

  if (state.organizePages.length === 0) {
    grid.innerHTML =
      '<div class="empty-hint" style="grid-column:1/-1;padding:30px;">No pages loaded yet. Click <strong>+ Add PDF from Storage</strong> above to select PDF files.</div>';
    return;
  }

  orgObserver = new IntersectionObserver(
    (entries) => {
      entries.forEach(async (entry) => {
        if (!entry.isIntersecting) return;
        const card = entry.target;
        if (card.dataset.rendered === 'true') return;
        card.dataset.rendered = 'true';
        const idx = Number(card.dataset.idx);
        const item = state.organizePages[idx];
        if (!item) return;
        try {
          const src = state.organizeSources[item.sourceIdx];
          const page = await src.pdfJsDoc.getPage(item.pageIndex + 1);
          const vp = page.getViewport({ scale: 0.23 });
          const c = document.createElement('canvas');
          c.width = vp.width;
          c.height = vp.height;
          c.style.transform = `rotate(${item.extraRotation}deg)`;
          await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
          const box = card.querySelector('.org-thumb-box');
          if (box) {
            box.innerHTML = '';
            box.appendChild(c);
          }
        } catch (_) {}
      });
    },
    { root: grid.parentElement, rootMargin: '200px' }
  );

  state.organizePages.forEach((item, idx) => {
    const srcName = state.organizeSources[item.sourceIdx]?.name || 'PDF';
    const card = document.createElement('div');
    card.className = 'org-card';
    card.dataset.idx = idx;
    card.draggable = true;

    const thumbBox = document.createElement('div');
    thumbBox.className = 'org-thumb-box';
    thumbBox.innerHTML = `<span style="color:#64748b;font-size:11px;">Page ${idx + 1}</span>`;

    const label = document.createElement('div');
    label.style.fontSize = '11px';
    label.style.textAlign = 'center';
    label.innerHTML = `<strong>#${idx + 1}</strong> <span style="color:#94a3b8;">(p.${item.pageIndex + 1})</span><br/><span style="color:#64748b;font-size:10px;display:inline-block;max-width:125px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${srcName}</span>`;

    const ctrls = document.createElement('div');
    ctrls.className = 'org-controls';

    const btnLeft = document.createElement('button');
    btnLeft.className = 'mini-btn';
    btnLeft.textContent = '←';
    btnLeft.disabled = idx === 0;
    btnLeft.onclick = () => {
      [state.organizePages[idx - 1], state.organizePages[idx]] = [
        state.organizePages[idx],
        state.organizePages[idx - 1]
      ];
      renderOrganizeGrid();
    };

    const btnRot = document.createElement('button');
    btnRot.className = 'mini-btn';
    btnRot.textContent = '⟳';
    btnRot.onclick = () => {
      item.extraRotation = (item.extraRotation + 90) % 360;
      const canv = thumbBox.querySelector('canvas');
      if (canv) canv.style.transform = `rotate(${item.extraRotation}deg)`;
    };

    const btnDel = document.createElement('button');
    btnDel.className = 'mini-btn danger-mini';
    btnDel.textContent = '🗑';
    btnDel.onclick = () => {
      state.organizePages.splice(idx, 1);
      renderOrganizeGrid();
    };

    const btnRight = document.createElement('button');
    btnRight.className = 'mini-btn';
    btnRight.textContent = '→';
    btnRight.disabled = idx === state.organizePages.length - 1;
    btnRight.onclick = () => {
      [state.organizePages[idx + 1], state.organizePages[idx]] = [
        state.organizePages[idx],
        state.organizePages[idx + 1]
      ];
      renderOrganizeGrid();
    };

    ctrls.append(btnLeft, btnRot, btnDel, btnRight);
    card.append(thumbBox, label, ctrls);

    // Drag-and-drop card reordering
    card.addEventListener('dragstart', (e) => {
      orgDragIdx = idx;
      card.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
    });
    card.addEventListener('dragend', () => {
      orgDragIdx = null;
      card.classList.remove('dragging');
      grid.querySelectorAll('.org-card').forEach((c) => c.classList.remove('drag-over'));
    });
    card.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (orgDragIdx !== null && orgDragIdx !== idx) card.classList.add('drag-over');
    });
    card.addEventListener('dragleave', () => card.classList.remove('drag-over'));
    card.addEventListener('drop', (e) => {
      e.preventDefault();
      card.classList.remove('drag-over');
      if (orgDragIdx === null || orgDragIdx === idx) return;
      const [moved] = state.organizePages.splice(orgDragIdx, 1);
      state.organizePages.splice(idx, 0, moved);
      renderOrganizeGrid();
    });

    grid.appendChild(card);
    orgObserver.observe(card);
  });
}

document.getElementById('btnApplyOrganize').addEventListener('click', async () => {
  if (state.organizePages.length === 0) {
    closeModal('organizeModal');
    closeCurrentFileForFreshPage();
    return;
  }

  try {
    setLoading(true, `Building organized PDF (${state.organizePages.length} pages)...`);
    if (state.pdfBytes) pushUndoSnapshot(true);

    const oldWorkspaceEdits = clonePageEdits(state.pageEdits);
    const outDoc = await PDFDocument.create();
    const loadedSrcDocs = [];

    for (let s = 0; s < state.organizeSources.length; s++) {
      loadedSrcDocs.push(await PDFDocument.load(state.organizeSources[s].pdfBytes));
    }

    const newPageEdits = {};
    for (let i = 0; i < state.organizePages.length; i++) {
      const item = state.organizePages[i];
      const srcInfo = state.organizeSources[item.sourceIdx];
      const [copied] = await outDoc.copyPages(loadedSrcDocs[item.sourceIdx], [item.pageIndex]);

      let oldAspect = 0.707;
      if (srcInfo?.isCurrentWorkspace && oldWorkspaceEdits[item.pageIndex + 1]) {
        try {
          const jsPg = await srcInfo.pdfJsDoc.getPage(item.pageIndex + 1);
          const vp = jsPg.getViewport({ scale: 1.0 });
          oldAspect = vp.width / vp.height;
        } catch (_) {}
        newPageEdits[i + 1] = JSON.parse(JSON.stringify(oldWorkspaceEdits[item.pageIndex + 1]));
      }

      if (item.extraRotation !== 0) {
        copied.setRotation(degrees((copied.getRotation().angle + item.extraRotation) % 360));
      }
      outDoc.addPage(copied);

      if (item.extraRotation !== 0 && newPageEdits[i + 1]) {
        state.pageEdits[i + 1] = newPageEdits[i + 1];
        rotateSinglePageEditsInPlace(i + 1, item.extraRotation, oldAspect);
        newPageEdits[i + 1] = state.pageEdits[i + 1];
      }
    }

    const saved = await outDoc.save();
    const outName = state.organizeSources[0]?.name || 'organized.pdf';
    const hadOriginal = state.originalPdfBytes ? new Uint8Array(state.originalPdfBytes) : new Uint8Array(saved);

    for (let s = 1; s < state.organizeSources.length; s++) {
      try { await state.organizeSources[s].pdfJsDoc.destroy(); } catch (_) {}
    }
    state.organizeSources = [];
    state.organizePages = [];

    closeModal('organizeModal');
    state.pageEdits = newPageEdits;
    state.originalPdfBytes = hadOriginal;
    state.currentPage = 1;
    await loadPdfFromBytes(saved, outName, false);
    showToast(`Organized PDF ready (${state.totalPages} pages)!`);
  } catch (err) {
    console.error(err);
    showToast('Organize error: ' + err.message);
  } finally {
    setLoading(false);
  }
});

/* ==================== MERGE 100+ PDFs / 100+ PAGES (WITH MOUSE DRAG REORDER) ==================== */
document.getElementById('btnOpenMerge').addEventListener('click', () => {
  renderMergeList();
  openModal('mergeModal');
});
document.getElementById('btnWelcomeMerge').addEventListener('click', () => {
  renderMergeList();
  openModal('mergeModal');
});

async function enqueueMergeFiles(fileList) {
  const files = Array.from(fileList || []).filter(
    (f) => f.type === 'application/pdf' || f.name.toLowerCase().endsWith('.pdf')
  );
  if (files.length === 0) return;

  try {
    setLoading(true, `Reading ${files.length} PDF file(s)...`);
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      if (i % 5 === 0) {
        setLoading(true, `Indexing PDF ${i + 1} of ${files.length} (${f.name})...`);
        await new Promise((r) => setTimeout(r, 0));
      }
      const buf = await f.arrayBuffer();
      const bytes = new Uint8Array(buf);
      let pageCount = 1;
      try {
        const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
        pageCount = doc.getPageCount();
      } catch (_) {}
      state.mergeQueue.push({ id: uid(), name: f.name, bytes, pageCount });
    }
    renderMergeList();
  } finally {
    setLoading(false);
  }
}

document.getElementById('mergeFilesInput').addEventListener('change', async (e) => {
  await enqueueMergeFiles(e.target.files);
  e.target.value = '';
});

// Drag & Drop external PDF files onto Merge upload zone
const mergeDropZone = document.getElementById('mergeDropZone');
mergeDropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  mergeDropZone.classList.add('dragover');
});
mergeDropZone.addEventListener('dragleave', () => mergeDropZone.classList.remove('dragover'));
mergeDropZone.addEventListener('drop', async (e) => {
  e.preventDefault();
  mergeDropZone.classList.remove('dragover');
  if (e.dataTransfer?.files?.length) {
    await enqueueMergeFiles(e.dataTransfer.files);
  }
});

document.getElementById('btnClearMergeQueue').addEventListener('click', () => {
  state.mergeQueue = [];
  renderMergeList();
});

let mergeDragIdx = null;

function renderMergeList() {
  const ul = document.getElementById('mergeFileList');
  ul.innerHTML = '';

  const includeCurrent =
    document.getElementById('mergeIncludeCurrent').checked && state.pdfBytes;
  const currentPages = includeCurrent ? state.totalPages : 0;
  const queuedPages = state.mergeQueue.reduce((acc, f) => acc + (f.pageCount || 0), 0);
  const totalFiles = state.mergeQueue.length + (includeCurrent ? 1 : 0);

  document.getElementById('mergeCountSummary').textContent =
    `${totalFiles} PDF(s) queued — ${currentPages + queuedPages} total pages`;

  state.mergeQueue.forEach((item, idx) => {
    const li = document.createElement('li');
    li.className = 'file-order-item';
    li.draggable = true;

    const left = document.createElement('div');
    left.className = 'file-item-left';
    left.innerHTML = `<span class="thumb-grip">☰</span><span>${idx + 1}. ${item.name}</span><span class="mode-pill">${item.pageCount}p</span>`;

    const acts = document.createElement('div');
    acts.className = 'file-item-actions';

    const up = document.createElement('button');
    up.className = 'mini-btn';
    up.textContent = '↑';
    up.disabled = idx === 0;
    up.onclick = () => {
      [state.mergeQueue[idx - 1], state.mergeQueue[idx]] = [
        state.mergeQueue[idx],
        state.mergeQueue[idx - 1]
      ];
      renderMergeList();
    };

    const dn = document.createElement('button');
    dn.className = 'mini-btn';
    dn.textContent = '↓';
    dn.disabled = idx === state.mergeQueue.length - 1;
    dn.onclick = () => {
      [state.mergeQueue[idx + 1], state.mergeQueue[idx]] = [
        state.mergeQueue[idx],
        state.mergeQueue[idx + 1]
      ];
      renderMergeList();
    };

    const rm = document.createElement('button');
    rm.className = 'mini-btn danger-mini';
    rm.textContent = '✕';
    rm.onclick = () => {
      state.mergeQueue.splice(idx, 1);
      renderMergeList();
    };

    acts.append(up, dn, rm);
    li.append(left, acts);

    // Mouse Drag-and-Drop Reordering in Merge Queue
    li.addEventListener('dragstart', (e) => {
      mergeDragIdx = idx;
      li.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
    });
    li.addEventListener('dragend', () => {
      mergeDragIdx = null;
      li.classList.remove('dragging');
      ul.querySelectorAll('.file-order-item').forEach((el) => el.classList.remove('drag-over'));
    });
    li.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (mergeDragIdx !== null && mergeDragIdx !== idx) li.classList.add('drag-over');
    });
    li.addEventListener('dragleave', () => li.classList.remove('drag-over'));
    li.addEventListener('drop', (e) => {
      e.preventDefault();
      li.classList.remove('drag-over');
      if (mergeDragIdx === null || mergeDragIdx === idx) return;
      const [moved] = state.mergeQueue.splice(mergeDragIdx, 1);
      state.mergeQueue.splice(idx, 0, moved);
      renderMergeList();
    });

    ul.appendChild(li);
  });
}

document.getElementById('mergeIncludeCurrent').addEventListener('change', renderMergeList);

async function performMerge(openInEditor = true) {
  const includeCurrent = document.getElementById('mergeIncludeCurrent').checked && state.pdfBytes;
  const totalSources = (includeCurrent ? 1 : 0) + state.mergeQueue.length;
  if (totalSources < 2) {
    showToast('Select at least 2 PDF files (or 1 file + open PDF) to merge.');
    return;
  }

  try {
    setLoading(true, 'Merging PDFs (supports 100+ files & pages)...');
    const mergedPdf = await PDFDocument.create();

    if (includeCurrent) {
      const currentEdited = await buildEditedPdfBytes();
      const curDoc = await PDFDocument.load(currentEdited);
      const copied = await mergedPdf.copyPages(curDoc, curDoc.getPageIndices());
      copied.forEach((p) => mergedPdf.addPage(p));
    }

    for (let i = 0; i < state.mergeQueue.length; i++) {
      const item = state.mergeQueue[i];
      setLoading(
        true,
        `Merging file ${i + 1}/${state.mergeQueue.length}: ${item.name} (${mergedPdf.getPageCount()} pages so far)...`
      );
      await new Promise((r) => setTimeout(r, 0));
      const doc = await PDFDocument.load(item.bytes);
      const indices = doc.getPageIndices();
      // Copy in batches of 50 pages so 500+ page PDFs never freeze the browser
      for (let b = 0; b < indices.length; b += 50) {
        const chunk = indices.slice(b, b + 50);
        const copied = await mergedPdf.copyPages(doc, chunk);
        copied.forEach((p) => mergedPdf.addPage(p));
      }
    }

    const mergedBytes = await mergedPdf.save();
    const totalMergedPages = mergedPdf.getPageCount();
    closeModal('mergeModal');
    state.mergeQueue = [];

    if (openInEditor) {
      await loadPdfFromBytes(mergedBytes, 'merged-document.pdf', true);
      showToast(`Merged ${totalMergedPages} pages into editor!`);
    } else {
      downloadBlob(new Blob([mergedBytes], { type: 'application/pdf' }), 'merged-document.pdf');
      showToast(`Merged PDF (${totalMergedPages} pages) downloaded!`);
    }
  } catch (err) {
    console.error(err);
    showToast('Merge failed: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnMergeOpen').addEventListener('click', () => performMerge(true));
document.getElementById('btnMergeDownload').addEventListener('click', () => performMerge(false));

/* ==================== JPEG, JPG, PNG TO PDF (WITH DRAG REORDER) ==================== */
document.getElementById('btnOpenImgToPdf').addEventListener('click', () => {
  renderImgQueue();
  openModal('imgToPdfModal');
});
document.getElementById('btnWelcomeImg').addEventListener('click', () => {
  renderImgQueue();
  openModal('imgToPdfModal');
});

document.getElementById('imgFilesInput').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  for (const f of files) {
    const dataUrl = await readFileAsDataURL(f);
    state.imageQueue.push({ id: uid(), name: f.name, dataUrl, type: f.type });
  }
  e.target.value = '';
  renderImgQueue();
});

function readFileAsDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

let imgDragIdx = null;

function renderImgQueue() {
  const ul = document.getElementById('imgFileList');
  ul.innerHTML = '';
  state.imageQueue.forEach((img, idx) => {
    const li = document.createElement('li');
    li.className = 'file-order-item';
    li.draggable = true;
    li.innerHTML = `<div class="file-item-left"><span class="thumb-grip">☰</span><span>${idx + 1}. ${img.name}</span></div>`;

    const acts = document.createElement('div');
    acts.className = 'file-item-actions';

    const up = document.createElement('button');
    up.className = 'mini-btn';
    up.textContent = '↑';
    up.disabled = idx === 0;
    up.onclick = () => {
      [state.imageQueue[idx - 1], state.imageQueue[idx]] = [
        state.imageQueue[idx],
        state.imageQueue[idx - 1]
      ];
      renderImgQueue();
    };

    const rm = document.createElement('button');
    rm.className = 'mini-btn danger-mini';
    rm.textContent = '✕';
    rm.onclick = () => {
      state.imageQueue.splice(idx, 1);
      renderImgQueue();
    };

    acts.append(up, rm);
    li.appendChild(acts);

    li.addEventListener('dragstart', () => {
      imgDragIdx = idx;
      li.classList.add('dragging');
    });
    li.addEventListener('dragend', () => {
      imgDragIdx = null;
      li.classList.remove('dragging');
    });
    li.addEventListener('dragover', (e) => e.preventDefault());
    li.addEventListener('drop', (e) => {
      e.preventDefault();
      if (imgDragIdx === null || imgDragIdx === idx) return;
      const [moved] = state.imageQueue.splice(imgDragIdx, 1);
      state.imageQueue.splice(idx, 0, moved);
      renderImgQueue();
    });

    ul.appendChild(li);
  });
}

async function convertImagesToPdf(openInEditor = true) {
  if (state.imageQueue.length === 0) {
    showToast('Please select at least one JPEG, JPG, or PNG image.');
    return;
  }

  try {
    setLoading(true, 'Converting images to PDF...');
    const pdfDoc = await PDFDocument.create();
    const sizeOpt = document.getElementById('imgPageSize').value;
    const margin = Number(document.getElementById('imgPageMargin').value) || 0;

    for (const item of state.imageQueue) {
      const htmlImg = await loadImageAsync(item.dataUrl);
      const normCanvas = document.createElement('canvas');
      normCanvas.width = htmlImg.naturalWidth;
      normCanvas.height = htmlImg.naturalHeight;
      const nCtx = normCanvas.getContext('2d');

      let embedded;
      if (item.type === 'image/png') {
        nCtx.drawImage(htmlImg, 0, 0);
        embedded = await pdfDoc.embedPng(normCanvas.toDataURL('image/png'));
      } else {
        nCtx.fillStyle = '#ffffff';
        nCtx.fillRect(0, 0, normCanvas.width, normCanvas.height);
        nCtx.drawImage(htmlImg, 0, 0);
        embedded = await pdfDoc.embedJpg(normCanvas.toDataURL('image/jpeg', 0.92));
      }

      let pageW, pageH;
      if (sizeOpt === 'fit') {
        pageW = embedded.width + margin * 2;
        pageH = embedded.height + margin * 2;
      } else if (sizeOpt === 'a4-l') {
        pageW = 841.89;
        pageH = 595.28;
      } else {
        pageW = 595.28;
        pageH = 841.89;
      }

      const page = pdfDoc.addPage([pageW, pageH]);
      const availW = pageW - margin * 2;
      const availH = pageH - margin * 2;
      const ratio = Math.min(availW / embedded.width, availH / embedded.height);
      const drawW = sizeOpt === 'fit' ? embedded.width : embedded.width * ratio;
      const drawH = sizeOpt === 'fit' ? embedded.height : embedded.height * ratio;

      page.drawImage(embedded, {
        x: (pageW - drawW) / 2,
        y: (pageH - drawH) / 2,
        width: drawW,
        height: drawH
      });
    }

    const outBytes = await pdfDoc.save();
    closeModal('imgToPdfModal');
    state.imageQueue = [];

    if (openInEditor) {
      await loadPdfFromBytes(outBytes, 'images-converted.pdf', true);
      showToast('Images converted to PDF!');
    } else {
      downloadBlob(new Blob([outBytes], { type: 'application/pdf' }), 'images-converted.pdf');
      showToast('Converted PDF downloaded!');
    }
  } catch (err) {
    showToast('Image conversion failed: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnImgOpen').addEventListener('click', () => convertImagesToPdf(true));
document.getElementById('btnImgDownload').addEventListener('click', () => convertImagesToPdf(false));

/* ==================== DESIGN & TABLE-AWARE PDF TO WORD (.DOCX) ==================== */
/**
 * Reconstructs exact PDF layout in Microsoft Word (.docx):
 * - Extracts X, Y, width, fontSize, and bold metadata for every text span on each page,
 *   plus any user-added Bengali/English text boxes.
 * - Clusters items into visual rows by Y coordinate, merges adjacent words within the
 *   same cell/phrase, and detects multi-column Tables whenever consecutive rows share
 *   aligned X column boundaries!
 * - Emits native Word `Table` / `TableRow` / `TableCell` blocks with proportional column
 *   widths (in DXA twips) and clean borders for tabular regions, indented paragraphs
 *   matching original left margins & vertical spacing for prose/headings, and high-res
 *   page snapshots for purely scanned/image pages.
 */
document.getElementById('btnPdfToWord').addEventListener('click', async () => {
  if (!state.pdfBytes) {
    showToast('Open a PDF file first to convert to Word.');
    return;
  }

  try {
    setLoading(true, 'Analyzing PDF layout & tables for Word (.docx)...');
    syncDomTextObjectsToState();

    const latestBytes = await buildEditedPdfBytes();
    const tempDoc = await pdfjsLib.getDocument({ data: new Uint8Array(latestBytes) }).promise;
    const baseName = state.fileName.replace(/\.pdf$/i, '') || 'converted';

    if (!window.docx) {
      throw new Error('DOCX library failed to load. Check internet connection.');
    }

    const {
      Document,
      Packer,
      Paragraph,
      TextRun,
      Table,
      TableRow,
      TableCell,
      WidthType,
      BorderStyle,
      ImageRun
    } = window.docx;

    const docSections = [];

    for (let p = 1; p <= tempDoc.numPages; p++) {
      setLoading(true, `Reconstructing layout & tables (Page ${p}/${tempDoc.numPages})...`);
      const page = await tempDoc.getPage(p);
      const vp = page.getViewport({ scale: 1.0 });
      const pageW = vp.width || 595.28;
      const pageH = vp.height || 841.89;

      const textContent = await page.getTextContent();
      const rawItems = [];

      for (const item of textContent.items) {
        if (!item.str || !item.str.trim()) continue;
        // Convert PDF bottom-left coordinates into top-down viewport coordinates
        const tx = pdfjsLib.Util.transform(vp.transform, item.transform);
        const x = tx[4];
        const y = tx[5];
        const fontSize = Math.max(8, Math.hypot(tx[0], tx[1]) || 11);
        const w = item.width ? item.width * (vp.scale || 1) : item.str.length * fontSize * 0.52;
        const isBold = /bold|black|heavy|semibold/i.test(item.fontName || '');

        rawItems.push({
          str: item.str,
          x: Math.max(0, x),
          y: Math.max(0, y),
          w: Math.max(4, w),
          fontSize,
          bold: isBold
        });
      }

      // Include live user-added Bengali/English text annotations directly as editable Word text
      const userTextObjs = (state.pageEdits[p]?.objects || []).filter(
        (o) => o.type === 'text' && o.text && o.text.trim()
      );
      for (const uo of userTextObjs) {
        const fSize = Math.max(9, Math.round(uo.fontSizeNorm * pageH * 0.75));
        const lines = uo.text.replace(/\r\n/g, '\n').split('\n');
        lines.forEach((ln, lIdx) => {
          if (!ln.trim()) return;
          rawItems.push({
            str: ln,
            x: uo.xNorm * pageW,
            y: uo.yNorm * pageH + (lIdx + 0.85) * fSize * 1.25,
            w: ln.length * fSize * 0.55,
            fontSize: fSize,
            bold: !!uo.bold
          });
        });
      }

      const sectionChildren = [];

      if (rawItems.length === 0) {
        // Scanned page or pure vector graphic page -> embed crisp full-page visual
        const snapVp = page.getViewport({ scale: 1.75 });
        const c = document.createElement('canvas');
        c.width = snapVp.width;
        c.height = snapVp.height;
        await page.render({ canvasContext: c.getContext('2d'), viewport: snapVp }).promise;
        const dataUrl = c.toDataURL('image/jpeg', 0.9);
        const arrBuf = await (await fetch(dataUrl)).arrayBuffer();

        sectionChildren.push(
          new Paragraph({
            children: [
              new ImageRun({
                data: arrBuf,
                transformation: { width: Math.round(pageW * 0.88), height: Math.round(pageH * 0.88) }
              })
            ]
          })
        );
      } else {
        // 1. Group raw items into horizontal rows (top-to-bottom)
        rawItems.sort((a, b) => a.y - b.y || a.x - b.x);
        const rows = [];
        for (const it of rawItems) {
          const tol = Math.max(4.5, it.fontSize * 0.48);
          let row = rows.find((r) => Math.abs(r.y - it.y) <= tol);
          if (!row) {
            row = { y: it.y, maxFont: it.fontSize, items: [] };
            rows.push(row);
          }
          row.items.push(it);
          if (it.fontSize > row.maxFont) row.maxFont = it.fontSize;
        }
        rows.sort((a, b) => a.y - b.y);

        // 2. Within each row, merge words that belong to the same column/phrase (small X gap),
        //    and keep separate segments when separated by a distinct column gap (> 18pt)
        rows.forEach((row) => {
          row.items.sort((a, b) => a.x - b.x);
          const segments = [];
          for (const it of row.items) {
            const last = segments[segments.length - 1];
            const colGapThreshold = Math.max(16, row.maxFont * 1.45);
            if (last && it.x - (last.x + last.w) < colGapThreshold) {
              const needsSpace =
                it.x - (last.x + last.w) > 1.5 &&
                !last.text.endsWith(' ') &&
                !it.str.startsWith(' ');
              last.text += (needsSpace ? ' ' : '') + it.str;
              last.w = Math.max(last.w, it.x + it.w - last.x);
              last.bold = last.bold || it.bold;
              last.fontSize = Math.max(last.fontSize, it.fontSize);
            } else {
              segments.push({
                x: it.x,
                w: it.w,
                text: it.str.trim(),
                fontSize: it.fontSize,
                bold: it.bold
              });
            }
          }
          row.segments = segments;
        });

        // 3. Detect Table Blocks vs Regular Positioned Paragraphs
        //    Consecutive rows with >= 2 columns (or rows fitting established column anchors
        //    within close vertical proximity) are grouped into a structured Word Table!
        const usableDxa = 9600; // ~6.67 inches printable width in twips (1 pt = 20 dxa)
        const leftMarginPt = Math.max(20, Math.min(...rows.map((r) => r.segments[0]?.x || 36)));

        let rIdx = 0;
        let prevBottomY = leftMarginPt;

        while (rIdx < rows.length) {
          const curRow = rows[rIdx];

          if (curRow.segments.length >= 2) {
            // Candidate table start: collect contiguous multi-column / table-continuation rows
            const tableRows = [curRow];
            let look = rIdx + 1;
            while (look < rows.length) {
              const nextRow = rows[look];
              const vGap = nextRow.y - tableRows[tableRows.length - 1].y;
              if (vGap > 52) break; // Large vertical gap ends the table
              if (nextRow.segments.length >= 2) {
                tableRows.push(nextRow);
                look++;
              } else if (
                nextRow.segments.length === 1 &&
                tableRows.length >= 2 &&
                vGap < 26 &&
                look + 1 < rows.length &&
                rows[look + 1].segments.length >= 2 &&
                rows[look + 1].y - nextRow.y < 32
              ) {
                // Single-cell wrapped row inside an active multi-row table
                tableRows.push(nextRow);
                look++;
              } else {
                break;
              }
            }

            if (tableRows.length >= 2) {
              // Build unified column X anchors across all rows in this table
              const colAnchors = [];
              const COL_SNAP_TOL = 28;
              tableRows.forEach((tr) => {
                tr.segments.forEach((seg) => {
                  const existing = colAnchors.find((c) => Math.abs(c.x - seg.x) <= COL_SNAP_TOL);
                  if (!existing) {
                    colAnchors.push({ x: seg.x, maxRight: seg.x + seg.w });
                  } else {
                    existing.x = Math.min(existing.x, seg.x);
                    existing.maxRight = Math.max(existing.maxRight, seg.x + seg.w);
                  }
                });
              });
              colAnchors.sort((a, b) => a.x - b.x);

              const numCols = Math.min(12, Math.max(2, colAnchors.length));
              const activeAnchors = colAnchors.slice(0, numCols);

              // Compute proportional column widths in DXA
              const tableLeft = activeAnchors[0].x;
              const tableRight = Math.max(
                pageW - leftMarginPt,
                ...activeAnchors.map((a) => a.maxRight)
              );
              const totalSpanPt = Math.max(120, tableRight - tableLeft);

              const colWidthsDxa = activeAnchors.map((anc, cIdx) => {
                const nextX =
                  cIdx < activeAnchors.length - 1 ? activeAnchors[cIdx + 1].x : tableRight;
                const spanPt = Math.max(32, nextX - anc.x);
                return Math.max(720, Math.round((spanPt / totalSpanPt) * usableDxa));
              });

              const cellBorders = {
                top: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                bottom: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                left: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
                right: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' }
              };

              const docxTableRows = tableRows.map((tr, trIdx) => {
                const bucketTexts = Array.from({ length: numCols }, () => []);
                let bucketBold = trIdx === 0;
                let bucketSize = tr.maxFont;

                tr.segments.forEach((seg) => {
                  // Assign segment to nearest column anchor
                  let bestCol = 0;
                  let bestDist = Infinity;
                  activeAnchors.forEach((anc, cIdx) => {
                    const dist = Math.abs(seg.x - anc.x);
                    if (dist < bestDist) {
                      bestDist = dist;
                      bestCol = cIdx;
                    }
                  });
                  bucketTexts[bestCol].push(seg.text);
                  if (seg.bold) bucketBold = true;
                });

                const cells = bucketTexts.map(
                  (texts, cIdx) =>
                    new TableCell({
                      width: { size: colWidthsDxa[cIdx], type: WidthType.DXA },
                      borders: cellBorders,
                      margins: { top: 70, bottom: 70, left: 100, right: 100 },
                      children: [
                        new Paragraph({
                          spacing: { after: 0, before: 0 },
                          children: [
                            new TextRun({
                              text: texts.join(' '),
                              bold: bucketBold,
                              size: Math.max(16, Math.min(36, Math.round(bucketSize * 1.85))),
                              font: 'Nirmala UI'
                            })
                          ]
                        })
                      ]
                    })
                );

                return new TableRow({ children: cells });
              });

              sectionChildren.push(
                new Table({
                  columnWidths: colWidthsDxa,
                  width: { size: usableDxa, type: WidthType.DXA },
                  rows: docxTableRows
                })
              );

              prevBottomY = tableRows[tableRows.length - 1].y + 14;
              rIdx = look;
              continue;
            }
          }

          // Regular Paragraph (or single-line key/value row): preserve left indent & vertical spacing
          const spaceBeforeDxa = Math.max(
            0,
            Math.min(480, Math.round((curRow.y - prevBottomY - curRow.maxFont) * 14))
          );
          const firstSegX = curRow.segments[0]?.x || leftMarginPt;
          const leftIndentDxa = Math.max(
            0,
            Math.min(5400, Math.round((firstSegX - leftMarginPt) * 18))
          );

          const runs = [];
          curRow.segments.forEach((seg, sIdx) => {
            if (sIdx > 0) {
              runs.push(new TextRun({ text: '\t', font: 'Nirmala UI' }));
            }
            runs.push(
              new TextRun({
                text: seg.text,
                bold: seg.bold,
                size: Math.max(16, Math.min(56, Math.round(seg.fontSize * 1.9))),
                font: 'Nirmala UI'
              })
            );
          });

          sectionChildren.push(
            new Paragraph({
              indent: leftIndentDxa > 80 ? { left: leftIndentDxa } : undefined,
              spacing: { before: spaceBeforeDxa, after: 80 },
              children: runs
            })
          );

          prevBottomY = curRow.y;
          rIdx++;
        }
      }

      docSections.push({
        properties: {
          page: {
            size: {
              width: Math.round(pageW * 20),
              height: Math.round(pageH * 20)
            },
            margin: { top: 720, right: 720, bottom: 720, left: 720 }
          }
        },
        children: sectionChildren
      });
    }

    const wordDoc = new Document({ sections: docSections });
    const blob = await Packer.toBlob(wordDoc);
    downloadBlob(blob, `${baseName}.docx`);
    showToast('Design & Table-preserved Word (.docx) downloaded!');
  } catch (err) {
    console.error(err);
    showToast('PDF to Word failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});


/* ==================== WISE DOCUMENT-AWARE PDF TO EXCEL (.XLSX) ENGINE ==================== */
let externalExcelPdfFile = null; // Optional external { name, bytes } chosen inside the Excel modal

function refreshPdfToExcelModalState() {
  const labelEl = document.getElementById('excelSourceFileLabel');
  const promptEl = document.getElementById('excelUploadPrompt');
  if (!labelEl) return;

  if (externalExcelPdfFile) {
    labelEl.textContent = `Selected File: ${externalExcelPdfFile.name} (${externalExcelPdfFile.pageCount || '?'} pages)`;
    if (promptEl) promptEl.textContent = '✓ Custom PDF Selected (Click to choose a different PDF)';
  } else if (state.pdfBytes) {
    labelEl.textContent = `Active Workspace PDF: ${state.fileName} (${state.totalPages} pages — includes live edits)`;
    if (promptEl) promptEl.textContent = '+ Or Select Another PDF File from Storage';
  } else {
    labelEl.textContent = 'No PDF currently open — please choose a PDF file below';
    if (promptEl) promptEl.textContent = '+ Click to Select a PDF File from Storage';
  }
}

document.getElementById('btnOpenPdfToExcel').addEventListener('click', () => {
  externalExcelPdfFile = null;
  const inp = document.getElementById('excelExternalPdfInput');
  if (inp) inp.value = '';
  refreshPdfToExcelModalState();
  openModal('pdfToExcelModal');
});

document.getElementById('btnWelcomeExcel')?.addEventListener('click', () => {
  externalExcelPdfFile = null;
  const inp = document.getElementById('excelExternalPdfInput');
  if (inp) inp.value = '';
  refreshPdfToExcelModalState();
  openModal('pdfToExcelModal');
});

document.getElementById('excelExternalPdfInput').addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  try {
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let pageCount = 1;
    try {
      const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
      pageCount = doc.getPageCount();
    } catch (_) {}
    externalExcelPdfFile = { name: file.name, bytes, pageCount };
    refreshPdfToExcelModalState();
  } catch (err) {
    showToast('Failed to read PDF: ' + err.message);
  }
});

/**
 * Parses cell text wisely into typed Excel value + number format + natural horizontal alignment:
 * - Protects leading-zero IDs/Account/Phone numbers (`01711...`, `00358001`) strictly as Text (`@`)
 * - Converts international (`32,099.00`) & South Asian Lakh/Crore (`12,50,000.00`) numbers to real summable Numbers
 * - Converts `Tk`, `BDT`, `৳`, `$`, `€`, `£` currency strings into summable Numbers with custom currency `numFmt`
 * - Converts accounting negatives `(1,250.00)` and percentages `14.5%`
 */
function parseSmartExcelValue(rawText, enableSmartNumbers = true) {
  const text = (rawText || '').trim();
  if (!text || !enableSmartNumbers) {
    return { value: text, numFmt: null, isNumeric: false };
  }

  // 1. Protect multi-digit leading-zero identifiers (NID, account no, phone, voucher code like 00358001)
  if (/^0\d+$/.test(text)) {
    return { value: text, numFmt: '@', isNumeric: false };
  }

  // 2. Percentages (e.g., 15%, 12.50%)
  const pctMatch = text.match(/^([+-]?\d+(?:\.\d+)?)\s*%$/);
  if (pctMatch) {
    const num = parseFloat(pctMatch[1]) / 100;
    const hasDec = pctMatch[1].includes('.');
    return { value: num, numFmt: hasDec ? '0.00%' : '0%', isNumeric: true };
  }

  // 3. Currency-prefixed or suffixed amounts (Tk32,099.00, Tk. 500, BDT 1,25,000.00, ৳ 2,500, $99.95)
  const currMatch = text.match(
    /^(?:(Tk\.?|BDT|৳|\$|€|£)\s*)?(\(?[+-]?(?:\d{1,3}(?:,\d{2,3})+|\d+)(?:\.\d+)?\)?)(?:\s*(Tk\.?|BDT|৳|\$|€|£))?$/i
  );
  if (currMatch && currMatch[2]) {
    const symRaw = (currMatch[1] || currMatch[3] || '').trim();
    let numStr = currMatch[2].trim();
    let isParenNeg = false;
    if (numStr.startsWith('(') && numStr.endsWith(')')) {
      isParenNeg = true;
      numStr = numStr.slice(1, -1);
    }

    // Double check leading zero without decimal when no currency symbol (already handled above, but guard `00`)
    const cleanDigits = numStr.replace(/,/g, '');
    if (/^0\d+$/.test(cleanDigits)) {
      return { value: text, numFmt: '@', isNumeric: false };
    }

    const parsed = parseFloat(cleanDigits);
    if (!Number.isNaN(parsed) && Number.isFinite(parsed)) {
      const finalVal = isParenNeg ? -Math.abs(parsed) : parsed;
      const decPart = cleanDigits.includes('.') ? cleanDigits.split('.')[1] : '';
      const hasCommas = numStr.includes(',');
      const decZeros = decPart.length > 0 ? '.' + '0'.repeat(Math.min(4, decPart.length)) : '';

      let baseFmt = hasCommas || Math.abs(finalVal) >= 1000 ? `#,##0${decZeros}` : `0${decZeros}`;
      if (symRaw) {
        if (/^\$$/.test(symRaw)) {
          baseFmt = `$#,##0${decZeros || '.00'}`;
        } else if (/^৳$/.test(symRaw)) {
          baseFmt = `"৳"#,##0${decZeros}`;
        } else if (/^tk/i.test(symRaw)) {
          baseFmt = `"Tk"#,##0${decZeros}`;
        } else {
          baseFmt = `"${symRaw.replace(/"/g, '')} "#,##0${decZeros}`;
        }
      }
      if (isParenNeg) {
        baseFmt = `${baseFmt};(${baseFmt})`;
      }
      return { value: finalVal, numFmt: baseFmt, isNumeric: true };
    }
  }

  return { value: text, numFmt: null, isNumeric: false };
}

/**
 * Inspects PDF.js vector drawing operators on a page to detect horizontal/vertical table rules & cell boxes
 * so we know with certainty which rows sit inside drawn PDF table borders/grids!
 */
async function extractPdfPageVectorGridHints(page, vp) {
  const horizY = [];
  const vertX = [];
  try {
    const opList = await page.getOperatorList();
    const OPS = pdfjsLib.OPS;
    let ctm = vp.transform.slice();
    const ctmStack = [];

    const txPt = (x, y) => [
      ctm[0] * x + ctm[2] * y + ctm[4],
      ctm[1] * x + ctm[3] * y + ctm[5]
    ];

    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      const args = opList.argsArray[i];
      if (fn === OPS.save) {
        ctmStack.push(ctm.slice());
      } else if (fn === OPS.restore) {
        if (ctmStack.length > 0) ctm = ctmStack.pop();
      } else if (fn === OPS.transform && args && args.length === 6) {
        const m = args;
        ctm = [
          ctm[0] * m[0] + ctm[2] * m[1],
          ctm[1] * m[0] + ctm[3] * m[1],
          ctm[0] * m[2] + ctm[2] * m[3],
          ctm[1] * m[2] + ctm[3] * m[3],
          ctm[0] * m[4] + ctm[2] * m[5] + ctm[4],
          ctm[1] * m[4] + ctm[3] * m[5] + ctm[5]
        ];
      } else if (fn === OPS.constructPath && args && args.length >= 2) {
        const subOps = args[0];
        const coords = args[1];
        let pIdx = 0;
        let curX = 0;
        let curY = 0;
        for (let s = 0; s < subOps.length; s++) {
          const sop = subOps[s];
          if (sop === OPS.moveTo) {
            curX = coords[pIdx++];
            curY = coords[pIdx++];
          } else if (sop === OPS.lineTo) {
            const nx = coords[pIdx++];
            const ny = coords[pIdx++];
            const [x1, y1] = txPt(curX, curY);
            const [x2, y2] = txPt(nx, ny);
            if (Math.abs(y1 - y2) < 2.5 && Math.abs(x2 - x1) > 18) {
              horizY.push((y1 + y2) / 2);
            } else if (Math.abs(x1 - x2) < 2.5 && Math.abs(y2 - y1) > 12) {
              vertX.push((x1 + x2) / 2);
            }
            curX = nx;
            curY = ny;
          } else if (sop === OPS.rectangle) {
            const rx = coords[pIdx++];
            const ry = coords[pIdx++];
            const rw = coords[pIdx++];
            const rh = coords[pIdx++];
            const [x1, y1] = txPt(rx, ry);
            const [x2, y2] = txPt(rx + rw, ry + rh);
            if (Math.abs(x2 - x1) > 14 && Math.abs(y2 - y1) > 10) {
              horizY.push(y1, y2);
              vertX.push(x1, x2);
            }
          } else if (sop === OPS.curveTo) {
            pIdx += 6;
          } else if (sop === OPS.curveTo2 || sop === OPS.curveTo3) {
            pIdx += 4;
          }
        }
      }
    }
  } catch (_) {}

  return { horizY, vertX, hasGridLines: horizY.length >= 3 && vertX.length >= 2 };
}

/**
 * Analyzes a single PDF page into structured rows, master column slots, table flags, and image fallback.
 */
async function analyzePdfPageForExcel(page, pageNum, includeWorkspaceEdits = false) {
  const vp = page.getViewport({ scale: 1.0 });
  const pageW = vp.width || 595.28;
  const pageH = vp.height || 841.89;

  const [textContent, vectorHints] = await Promise.all([
    page.getTextContent(),
    extractPdfPageVectorGridHints(page, vp)
  ]);

  const rawItems = [];
  for (const item of textContent.items) {
    if (!item.str || !item.str.trim()) continue;
    const tx = pdfjsLib.Util.transform(vp.transform, item.transform);
    const x = tx[4];
    const y = tx[5];
    const fontSize = Math.max(7.5, Math.hypot(tx[0], tx[1]) || 10.5);
    const w = item.width
      ? Math.abs(item.width * (vp.scale || 1))
      : item.str.trim().length * fontSize * 0.52;
    const isBold = /bold|black|heavy|semibold|demi/i.test(item.fontName || '');

    rawItems.push({
      str: item.str,
      x: Math.max(0, x),
      y: Math.max(0, y),
      w: Math.max(3, w),
      fontSize,
      bold: isBold,
      colorHex: 'FF0F172A'
    });
  }

  // Merge live user-added Bengali/English text annotations from workspace if converting open document
  if (includeWorkspaceEdits && state.pageEdits[pageNum]?.objects) {
    const userTexts = state.pageEdits[pageNum].objects.filter(
      (o) => o.type === 'text' && o.text && o.text.trim()
    );
    for (const uo of userTexts) {
      const fSize = Math.max(8.5, Math.round(uo.fontSizeNorm * pageH * 0.78));
      const cleanHex = 'FF' + (uo.color || '#000000').replace('#', '').toUpperCase().padStart(6, '0');
      const lines = uo.text.replace(/\r\n/g, '\n').split('\n');
      lines.forEach((ln, lIdx) => {
        if (!ln.trim()) return;
        rawItems.push({
          str: ln,
          x: uo.xNorm * pageW,
          y: uo.yNorm * pageH + (lIdx + 0.85) * fSize * 1.25,
          w: ln.trim().length * fSize * 0.54,
          fontSize: fSize,
          bold: !!uo.bold,
          colorHex: cleanHex
        });
      });
    }
  }

  // Scanned / pure image page fallback
  if (rawItems.length === 0) {
    const snapVp = page.getViewport({ scale: 1.6 });
    const c = document.createElement('canvas');
    c.width = Math.round(snapVp.width);
    c.height = Math.round(snapVp.height);
    await page.render({ canvasContext: c.getContext('2d'), viewport: snapVp }).promise;
    return {
      pageNum,
      pageW,
      pageH,
      isScannedImage: true,
      snapshotDataUrl: c.toDataURL('image/png'),
      snapW: c.width,
      snapH: c.height,
      rows: [],
      slots: []
    };
  }

  // 1. Cluster raw text spans into horizontal visual rows
  rawItems.sort((a, b) => a.y - b.y || a.x - b.x);
  const rows = [];
  for (const it of rawItems) {
    let bestRow = null;
    let bestDy = Infinity;
    for (const r of rows) {
      const tol = Math.max(4.2, Math.min(r.maxFont, it.fontSize) * 0.5);
      const dy = Math.abs(r.avgY - it.y);
      if (dy <= tol && dy < bestDy) {
        bestDy = dy;
        bestRow = r;
      }
    }
    if (!bestRow) {
      rows.push({
        avgY: it.y,
        y: it.y,
        maxFont: it.fontSize,
        items: [it]
      });
    } else {
      const n = bestRow.items.length;
      bestRow.avgY = (bestRow.avgY * n + it.y) / (n + 1);
      bestRow.y = bestRow.avgY;
      if (it.fontSize > bestRow.maxFont) bestRow.maxFont = it.fontSize;
      bestRow.items.push(it);
    }
  }
  rows.sort((a, b) => a.y - b.y);

  // 2. Merge adjacent word spans within the same visual cell, keeping distinct columns & boxed digits separate!
  rows.forEach((row) => {
    row.items.sort((a, b) => a.x - b.x);
    const segments = [];
    for (const it of row.items) {
      const last = segments[segments.length - 1];
      if (last) {
        const gap = it.x - (last.x + last.w);
        // Check if there is a vertical vector line drawn right between `last` and `it`!
        const hasVectorDividerBetween = vectorHints.vertX.some(
          (vx) => vx > last.x + last.w - 2 && vx < it.x + 2
        );
        const isSeparateDigitBox =
          /^\d$/.test(last.text.trim()) &&
          /^\d$/.test(it.str.trim()) &&
          gap > Math.max(5.5, row.maxFont * 0.6);
        const colGapThreshold = Math.max(12.5, row.maxFont * 1.18);

        if (!hasVectorDividerBetween && !isSeparateDigitBox && gap < colGapThreshold) {
          const needsSpace =
            gap > 1.3 && !last.text.endsWith(' ') && !it.str.startsWith(' ');
          last.text += (needsSpace ? ' ' : '') + it.str;
          last.w = Math.max(last.w, it.x + it.w - last.x);
          last.bold = last.bold || it.bold;
          last.fontSize = Math.max(last.fontSize, it.fontSize);
          continue;
        }
      }
      segments.push({
        x: it.x,
        w: it.w,
        text: it.str.trim(),
        fontSize: it.fontSize,
        bold: it.bold,
        colorHex: it.colorHex || 'FF0F172A'
      });
    }
    row.segments = segments.filter((s) => s.text.length > 0);
  });

  const validRows = rows.filter((r) => r.segments.length > 0);

  // 3. Build Harmonized Master Column Grid across the page (handling left, center & right-aligned numbers!)
  const multiRows = validRows.filter((r) => r.segments.length >= 2);
  const maxSegCount = multiRows.reduce((m, r) => Math.max(m, r.segments.length), 1);
  const slots = [];

  if (multiRows.length === 0) {
    slots.push({ minX: 36, maxX: pageW - 36, center: pageW / 2, maxChars: 42 });
  } else {
    // Anchor finest multi-column tables first
    const orderedMulti = multiRows.slice().sort((a, b) => b.segments.length - a.segments.length);
    for (const r of orderedMulti) {
      const usedInRow = new Set();
      const isDenseRow = r.segments.length >= Math.max(2, Math.round(maxSegCount * 0.72));

      for (const seg of r.segments) {
        const sx1 = seg.x;
        const sx2 = seg.x + seg.w;
        let bestIdx = -1;
        let bestScore = -1e9;

        for (let idx = 0; idx < slots.length; idx++) {
          if (usedInRow.has(idx)) continue;
          const sl = slots[idx];
          const overlap = Math.max(0, Math.min(sx2, sl.maxX) - Math.max(sx1, sl.minX));
          const minW = Math.max(1, Math.min(seg.w, sl.maxX - sl.minX));
          const overlapRatio = overlap / minW;
          const leftDiff = Math.abs(sx1 - sl.minX);
          const rightDiff = Math.abs(sx2 - sl.maxX);

          if (overlapRatio >= 0.32 || leftDiff <= 20 || rightDiff <= 20) {
            const score = overlapRatio * 100 - Math.min(leftDiff, rightDiff);
            if (score > bestScore) {
              bestScore = score;
              bestIdx = idx;
            }
          }
        }

        if (bestIdx >= 0) {
          usedInRow.add(bestIdx);
          const sl = slots[bestIdx];
          if (isDenseRow || seg.w <= (sl.maxX - sl.minX) * 1.45) {
            sl.minX = Math.min(sl.minX, sx1);
            sl.maxX = Math.max(sl.maxX, sx2);
            sl.center = (sl.minX + sl.maxX) / 2;
            sl.maxChars = Math.max(sl.maxChars, seg.text.length);
          }
        } else if (slots.length < 20) {
          slots.push({
            minX: sx1,
            maxX: sx2,
            center: (sx1 + sx2) / 2,
            maxChars: seg.text.length
          });
          usedInRow.add(slots.length - 1);
        }
      }
    }
    slots.sort((a, b) => a.minX - b.minX);
  }

  // 4. Classify Table Blocks, Header Rows & Summary Rows
  for (let i = 0; i < validRows.length; i++) {
    const r = validRows[i];
    const prev = validRows[i - 1];
    const next = validRows[i + 1];
    const nearPrev = prev && r.y - prev.y < Math.max(42, r.maxFont * 3.4);
    const nearNext = next && next.y - r.y < Math.max(42, r.maxFont * 3.4);

    const nearVectorRule = vectorHints.horizY.some((hy) => Math.abs(hy - r.y) < 18);

    r.isTableMember =
      (r.segments.length >= 2 &&
        ((prev && prev.segments.length >= 2 && nearPrev) ||
          (next && next.segments.length >= 2 && nearNext) ||
          nearVectorRule)) ||
      (r.segments.length >= 3);

    const joinedUpper = r.segments.map((s) => s.text).join(' ');
    r.isSummaryRow =
      /\b(TOTAL|SUB\s*TOTAL|SUBTOTAL|GRAND\s*TOTAL|BALANCE\s*DUE|NET\s*AMOUNT|NET\s*PAYABLE|AMOUNT\s*DUE)\b/i.test(
        joinedUpper
      ) || /(মোট|সর্বমোট|বকেয়া)/.test(joinedUpper);
  }

  // Mark the first row of each contiguous table block as Table Header if non-summary & mostly non-numeric labels
  for (let i = 0; i < validRows.length; i++) {
    const r = validRows[i];
    const prev = validRows[i - 1];
    if (r.isTableMember && (!prev || !prev.isTableMember) && !r.isSummaryRow) {
      const numericCount = r.segments.filter((s) => /^[\d,.\s৳$%+-]+$/.test(s.text)).length;
      if (r.segments.some((s) => s.bold) || numericCount <= Math.floor(r.segments.length / 2)) {
        r.isTableHeader = true;
      }
    }
  }

  return {
    pageNum,
    pageW,
    pageH,
    isScannedImage: false,
    rows: validRows,
    slots
  };
}

function safeMergeExcelCells(sheet, mergedSet, r1, c1, r2, c2) {
  if (r2 < r1 || c2 < c1) return false;
  if (r1 === r2 && c1 === c2) return false;
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      if (mergedSet.has(`${r},${c}`)) return false;
    }
  }
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      mergedSet.add(`${r},${c}`);
    }
  }
  sheet.mergeCells(r1, c1, r2, c2);
  return true;
}

/**
 * Renders an analyzed page (or list of analyzed pages) onto an ExcelJS Worksheet with
 * wise column widths, merged banners, bordered tables, summable currencies, and Bengali/English typography.
 */
async function populateExcelWorksheetFromAnalyses(
  workbook,
  sheet,
  analyses,
  options = { smartNumbers: true, visualStyle: true, addPageDividers: false }
) {
  const mergedSet = new Set();
  let excelRowCursor = 1;

  // Pick unified column slots (from the richest page in `analyses`)
  let masterSlots = [{ minX: 36, maxX: 559, center: 298, maxChars: 40 }];
  let refPageW = 595.28;
  for (const an of analyses) {
    if (!an.isScannedImage && an.slots.length > masterSlots.length) {
      masterSlots = an.slots.map((s) => ({ ...s }));
      refPageW = an.pageW;
    } else if (!an.isScannedImage && an.slots.length === masterSlots.length && an.rows.length > 0) {
      masterSlots = an.slots.map((s) => ({ ...s }));
      refPageW = an.pageW;
    }
  }

  const numCols = Math.max(1, masterSlots.length);
  const colCharTracker = Array.from({ length: numCols }, (_, i) =>
    Math.max(4, Math.min(45, masterSlots[i]?.maxChars || 10))
  );

  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  const headerBorder = {
    top: { style: 'thin', color: { argb: 'FF94A3B8' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'medium', color: { argb: 'FF6366F1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  const summaryBorder = {
    top: { style: 'medium', color: { argb: 'FF475569' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'double', color: { argb: 'FF1E293B' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  for (let aIdx = 0; aIdx < analyses.length; aIdx++) {
    const an = analyses[aIdx];

    if (options.addPageDividers && analyses.length > 1) {
      if (excelRowCursor > 1) excelRowCursor++;
      const divRow = sheet.getRow(excelRowCursor);
      const cell = divRow.getCell(1);
      cell.value = `— Page ${an.pageNum} —`;
      cell.font = { name: 'Nirmala UI', size: 10, bold: true, color: { argb: 'FF4F46E5' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      safeMergeExcelCells(sheet, mergedSet, excelRowCursor, 1, excelRowCursor, numCols);
      divRow.height = 20;
      excelRowCursor++;
    }

    // Scanned / Image-Only Page -> Embed crisp page image directly into worksheet!
    if (an.isScannedImage && an.snapshotDataUrl) {
      const imgId = workbook.addImage({
        base64: an.snapshotDataUrl,
        extension: 'png'
      });
      sheet.addImage(imgId, {
        tl: { col: 0, row: excelRowCursor - 1 },
        ext: { width: Math.round(an.pageW * 1.05), height: Math.round(an.pageH * 1.05) }
      });
      excelRowCursor += Math.max(28, Math.round(an.pageH / 20));
      continue;
    }

    let prevPdfY = null;
    let zebraCounter = 0;

    for (let rIdx = 0; rIdx < an.rows.length; rIdx++) {
      const row = an.rows[rIdx];

      // Insert 1 breathing spacer row when PDF has a clear vertical section break (> 2.45x font height)
      if (
        prevPdfY !== null &&
        !row.isTableMember &&
        row.y - prevPdfY > Math.max(28, row.maxFont * 2.45)
      ) {
        excelRowCursor++;
        zebraCounter = 0;
      }
      if (!row.isTableMember) {
        zebraCounter = 0;
      } else if (!row.isTableHeader) {
        zebraCounter++;
      }

      const exRow = sheet.getRow(excelRowCursor);
      const excelFontSize = Math.max(9, Math.min(20, Math.round(row.maxFont * 0.96)));
      exRow.height = Math.max(19, Math.round(excelFontSize * 1.75));

      if (row.segments.length === 1 && numCols >= 1) {
        const seg = row.segments[0];
        const segCenter = seg.x + seg.w / 2;
        const isCenteredOnPage = Math.abs(segCenter - an.pageW / 2) < an.pageW * 0.14;
        const isRightOnPage = seg.x > an.pageW * 0.56;

        // Check if this single segment belongs inside a specific narrow column of an active table
        let targetStartCol = 1;
        let targetEndCol = numCols;

        if (row.isTableMember && seg.w < an.pageW * 0.42 && numCols > 1) {
          let bestC = 0;
          let bestDist = Infinity;
          masterSlots.forEach((sl, cIdx) => {
            const d = Math.abs(seg.x - sl.minX);
            if (d < bestDist) {
              bestDist = d;
              bestC = cIdx;
            }
          });
          targetStartCol = bestC + 1;
          targetEndCol = targetStartCol;
          for (let c2 = bestC + 1; c2 < numCols; c2++) {
            if (seg.x + seg.w > masterSlots[c2].minX + 10) {
              targetEndCol = c2 + 1;
            } else {
              break;
            }
          }
        } else if (!isCenteredOnPage && seg.x > masterSlots[0].minX + 45 && numCols > 1) {
          // Indented single-segment row -> start at its matching horizontal column
          for (let cIdx = 0; cIdx < numCols; cIdx++) {
            if (seg.x >= masterSlots[cIdx].minX - 18) {
              targetStartCol = cIdx + 1;
            }
          }
        }

        const parsed = parseSmartExcelValue(seg.text, options.smartNumbers);
        const cell = exRow.getCell(targetStartCol);
        cell.value = parsed.value;
        if (parsed.numFmt) cell.numFmt = parsed.numFmt;

        const hAlign = parsed.isNumeric
          ? 'right'
          : isCenteredOnPage
          ? 'center'
          : isRightOnPage
          ? 'right'
          : 'left';

        cell.font = {
          name: 'Nirmala UI',
          size: excelFontSize,
          bold: !!(seg.bold || row.isSummaryRow || (isCenteredOnPage && excelFontSize >= 12)),
          color: { argb: seg.colorHex || 'FF0F172A' }
        };
        cell.alignment = { horizontal: hAlign, vertical: 'middle', wrapText: true };

        if (targetEndCol > targetStartCol) {
          safeMergeExcelCells(
            sheet,
            mergedSet,
            excelRowCursor,
            targetStartCol,
            excelRowCursor,
            targetEndCol
          );
        } else {
          colCharTracker[targetStartCol - 1] = Math.max(
            colCharTracker[targetStartCol - 1],
            Math.min(46, seg.text.length + 3)
          );
        }
      } else {
        // Multi-segment row: map segments monotonically left-to-right onto masterSlots!
        const assignments = [];
        let prevColZero = -1;

        for (let sIdx = 0; sIdx < row.segments.length; sIdx++) {
          const seg = row.segments[sIdx];
          const sx1 = seg.x;
          const sx2 = seg.x + seg.w;
          const remaining = row.segments.length - 1 - sIdx;
          const minAllowed = prevColZero + 1;
          const maxAllowed = Math.max(minAllowed, numCols - 1 - remaining);

          let bestC = Math.min(minAllowed, numCols - 1);
          let bestScore = -1e9;

          for (let c = minAllowed; c <= Math.min(maxAllowed, numCols - 1); c++) {
            const sl = masterSlots[c];
            const overlap = Math.max(0, Math.min(sx2, sl.maxX) - Math.max(sx1, sl.minX));
            const leftD = Math.abs(sx1 - sl.minX);
            const rightD = Math.abs(sx2 - sl.maxX);
            const score = overlap * 3.2 - Math.min(leftD, rightD);
            if (score > bestScore) {
              bestScore = score;
              bestC = c;
            }
          }

          prevColZero = bestC;
          assignments.push({ col1: bestC + 1, seg });
        }

        // Populate cells & smart-merge wide labels across unoccupied intermediate columns
        for (let a = 0; a < assignments.length; a++) {
          const { col1, seg } = assignments[a];
          const nextAssignedCol1 =
            a + 1 < assignments.length ? assignments[a + 1].col1 : numCols + 1;

          let endCol1 = col1;
          if (nextAssignedCol1 > col1 + 1) {
            for (let candidate = col1 + 1; candidate < nextAssignedCol1; candidate++) {
              const candSlot = masterSlots[candidate - 1];
              if (candSlot && seg.x + seg.w > candSlot.minX + 6) {
                endCol1 = candidate;
              } else if (row.isSummaryRow && a === 0 && assignments.length === 2) {
                // Merge summary label cleanly right up to the summary amount column
                endCol1 = nextAssignedCol1 - 1;
              }
            }
          }

          const parsed = parseSmartExcelValue(seg.text, options.smartNumbers && !row.isTableHeader);
          const cell = exRow.getCell(col1);
          cell.value = parsed.value;
          if (parsed.numFmt) cell.numFmt = parsed.numFmt;

          const isSingleBoxChar = seg.text.length === 1 && numCols >= 8;
          const hAlign = isSingleBoxChar
            ? 'center'
            : row.isTableHeader
            ? parsed.isNumeric
              ? 'right'
              : 'center'
            : parsed.isNumeric
            ? 'right'
            : row.isSummaryRow && a === 0
            ? 'right'
            : 'left';

          cell.font = {
            name: 'Nirmala UI',
            size: Math.max(9, Math.min(18, Math.round(seg.fontSize * 0.96))),
            bold: !!(seg.bold || row.isTableHeader || row.isSummaryRow),
            color: {
              argb: row.isTableHeader ? 'FF1E1B4B' : seg.colorHex || 'FF0F172A'
            }
          };

          cell.alignment = {
            horizontal: hAlign,
            vertical: 'middle',
            wrapText: true
          };

          if (endCol1 > col1) {
            safeMergeExcelCells(sheet, mergedSet, excelRowCursor, col1, excelRowCursor, endCol1);
          } else {
            colCharTracker[col1 - 1] = Math.max(
              colCharTracker[col1 - 1],
              Math.min(48, seg.text.length + 3)
            );
          }

          if (!options.visualStyle && !row.isTableMember && a > 0) {
            // Subtle form underline when visual style is off is skipped
          } else if (options.visualStyle && !row.isTableMember && assignments.length === 2 && a === 1) {
            cell.border = {
              bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } }
            };
          }
        }

        // Apply full table row borders & fills across all columns `1..numCols` when inside a table or summary row
        if (options.visualStyle && (row.isTableMember || row.isSummaryRow)) {
          for (let c = 1; c <= numCols; c++) {
            const cCell = exRow.getCell(c);
            if (row.isTableHeader) {
              cCell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFEDE9FE' }
              };
              cCell.border = headerBorder;
            } else if (row.isSummaryRow) {
              cCell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFF1F5F9' }
              };
              cCell.border = summaryBorder;
              if (!cCell.font) {
                cCell.font = { name: 'Nirmala UI', size: excelFontSize, bold: true };
              }
            } else {
              if (zebraCounter % 2 === 0) {
                cCell.fill = {
                  type: 'pattern',
                  pattern: 'solid',
                  fgColor: { argb: 'FFF8FAFC' }
                };
              }
              cCell.border = thinBorder;
            }
          }
        }
      }

      prevPdfY = row.y;
      excelRowCursor++;
    }
  }

  // Configure proportional & content-aware Excel column widths
  for (let c = 0; c < numCols; c++) {
    const sl = masterSlots[c];
    const pdfSpanChars = sl ? Math.round(((sl.maxX - sl.minX) / Math.max(1, refPageW)) * 95) : 12;
    const isDigitGrid = numCols >= 10 && colCharTracker[c] <= 5;
    const finalWidth = isDigitGrid
      ? 5.5
      : Math.max(7, Math.min(48, Math.max(colCharTracker[c], pdfSpanChars)));
    sheet.getColumn(c + 1).width = finalWidth;
  }

  sheet.views = [{ showGridLines: true }];
  sheet.pageSetup = {
    paperSize: 9, // A4
    orientation: refPageW > 650 ? 'landscape' : 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0
  };
}

/**
 * Fallback zero-dependency SpreadsheetML XML generator in case ExcelJS CDN is unreachable.
 */
function buildFallbackSpreadsheetXml(analyses, smartNumbers) {
  let xml = `<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n`;
  xml += `<Styles><Style ss:ID="Default"><Font ss:FontName="Nirmala UI" ss:Size="10"/></Style><Style ss:ID="Bold"><Font ss:FontName="Nirmala UI" ss:Size="10" ss:Bold="1"/></Style></Styles>\n`;

  analyses.forEach((an) => {
    xml += `<Worksheet ss:Name="Page ${an.pageNum}"><Table>\n`;
    an.rows.forEach((r) => {
      xml += `<Row>`;
      r.segments.forEach((seg) => {
        const parsed = parseSmartExcelValue(seg.text, smartNumbers);
        const type = parsed.isNumeric ? 'Number' : 'String';
        const valStr = String(parsed.value)
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');
        const st = seg.bold || r.isTableHeader || r.isSummaryRow ? ' ss:StyleID="Bold"' : '';
        xml += `<Cell${st}><Data ss:Type="${type}">${valStr}</Data></Cell>`;
      });
      xml += `</Row>\n`;
    });
    xml += `</Table></Worksheet>\n`;
  });
  xml += `</Workbook>`;
  return new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8' });
}

document.getElementById('btnConfirmPdfToExcel').addEventListener('click', async () => {
  const useExternal = !!externalExcelPdfFile;
  if (!useExternal && !state.pdfBytes) {
    showToast('Please open a PDF or select a PDF file from storage first.');
    return;
  }

  const sheetMode = document.getElementById('excelSheetMode')?.value || 'wise-auto';
  const smartNumbers = document.getElementById('excelSmartNumbers')?.checked !== false;
  const visualStyle = document.getElementById('excelVisualStyle')?.checked !== false;

  try {
    setLoading(true, 'Wisely analyzing PDF structure, tables & numbers for Excel...');
    let sourceBytes;
    let baseName;

    if (useExternal) {
      sourceBytes = new Uint8Array(externalExcelPdfFile.bytes);
      baseName = externalExcelPdfFile.name.replace(/\.pdf$/i, '') || 'document';
    } else {
      syncDomTextObjectsToState();
      const baked = await buildEditedPdfBytes();
      sourceBytes = new Uint8Array(baked);
      baseName = state.fileName.replace(/\.pdf$/i, '') || 'document';
    }

    const tempDoc = await pdfjsLib.getDocument({ data: sourceBytes }).promise;
    const pageAnalyses = [];

    for (let p = 1; p <= tempDoc.numPages; p++) {
      setLoading(true, `Analyzing layout, vector grids & tables (Page ${p}/${tempDoc.numPages})...`);
      const page = await tempDoc.getPage(p);
      const analysis = await analyzePdfPageForExcel(page, p, !useExternal);
      pageAnalyses.push(analysis);
    }

    try { await tempDoc.destroy(); } catch (_) {}

    if (!window.ExcelJS) {
      const fallbackBlob = buildFallbackSpreadsheetXml(pageAnalyses, smartNumbers);
      closeModal('pdfToExcelModal');
      downloadBlob(fallbackBlob, `${baseName}.xls`);
      showToast('Excel file downloaded!');
      return;
    }

    setLoading(true, 'Building styled Excel (.xlsx) workbook...');
    const workbook = new window.ExcelJS.Workbook();
    workbook.creator = 'PDF Studio Pro';
    workbook.created = new Date();

    if (sheetMode === 'single-sheet') {
      const sheet = workbook.addWorksheet('All Pages', {
        views: [{ showGridLines: true }]
      });
      await populateExcelWorksheetFromAnalyses(workbook, sheet, pageAnalyses, {
        smartNumbers,
        visualStyle,
        addPageDividers: pageAnalyses.length > 1
      });
    } else if (sheetMode === 'per-page') {
      for (const an of pageAnalyses) {
        const sheet = workbook.addWorksheet(`Page ${an.pageNum}`);
        await populateExcelWorksheetFromAnalyses(workbook, sheet, [an], {
          smartNumbers,
          visualStyle,
          addPageDividers: false
        });
      }
    } else {
      // 'wise-auto':
      // Check if multiple pages share a compatible multi-column table structure (>= 2 pages with >= 2 table rows & similar column counts)
      const tabularPages = pageAnalyses.filter(
        (an) =>
          !an.isScannedImage &&
          an.slots.length >= 2 &&
          an.rows.filter((r) => r.isTableMember).length >= 2
      );

      if (pageAnalyses.length > 1 && tabularPages.length >= 2) {
        // Create a unified 'Master Data' continuous sheet first + exact Page-by-Page sheets!
        const masterSheet = workbook.addWorksheet('Master Data');
        await populateExcelWorksheetFromAnalyses(workbook, masterSheet, pageAnalyses, {
          smartNumbers,
          visualStyle,
          addPageDividers: true
        });
      }

      for (const an of pageAnalyses) {
        const sheetName = pageAnalyses.length === 1 ? 'Document Sheet' : `Page ${an.pageNum}`;
        const sheet = workbook.addWorksheet(sheetName);
        await populateExcelWorksheetFromAnalyses(workbook, sheet, [an], {
          smartNumbers,
          visualStyle,
          addPageDividers: false
        });
      }
    }

    const buffer = await workbook.xlsx.writeBuffer();
    closeModal('pdfToExcelModal');
    downloadBlob(
      new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      }),
      `${baseName}.xlsx`
    );
    showToast('Document-wise Excel (.xlsx) exported!');
  } catch (err) {
    console.error(err);
    showToast('PDF to Excel failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});



/* ==================== WISE DOCUMENT-AWARE PDF TO EXCEL (.XLSX) ENGINE ==================== */
let externalExcelPdfFile = null;

function refreshPdfToExcelModalState() {
  const labelEl = document.getElementById('excelSourceFileLabel');
  const promptEl = document.getElementById('excelUploadPrompt');
  if (!labelEl) return;

  if (externalExcelPdfFile) {
    labelEl.textContent = `Selected File: ${externalExcelPdfFile.name} (${externalExcelPdfFile.pageCount || '?'} pages)`;
    if (promptEl) promptEl.textContent = '✓ Custom PDF Selected (Click to choose a different PDF)';
  } else if (state.pdfBytes) {
    labelEl.textContent = `Active Workspace PDF: ${state.fileName} (${state.totalPages} pages — includes live edits)`;
    if (promptEl) promptEl.textContent = '+ Or Select Another PDF File from Storage';
  } else {
    labelEl.textContent = 'No PDF currently open — please choose a PDF file below';
    if (promptEl) promptEl.textContent = '+ Click to Select a PDF File from Storage';
  }
}

document.getElementById('btnOpenPdfToExcel')?.addEventListener('click', () => {
  externalExcelPdfFile = null;
  const inp = document.getElementById('excelExternalPdfInput');
  if (inp) inp.value = '';
  refreshPdfToExcelModalState();
  openModal('pdfToExcelModal');
});

document.getElementById('btnWelcomeExcel')?.addEventListener('click', () => {
  externalExcelPdfFile = null;
  const inp = document.getElementById('excelExternalPdfInput');
  if (inp) inp.value = '';
  refreshPdfToExcelModalState();
  openModal('pdfToExcelModal');
});

document.getElementById('excelExternalPdfInput')?.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  try {
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let pageCount = 1;
    try {
      const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
      pageCount = doc.getPageCount();
    } catch (_) {}
    externalExcelPdfFile = { name: file.name, bytes, pageCount };
    refreshPdfToExcelModalState();
  } catch (err) {
    showToast('Failed to read PDF: ' + err.message);
  }
});

function parseSmartExcelValue(rawText, enableSmartNumbers = true) {
  const text = (rawText || '').trim();
  if (!text || !enableSmartNumbers) {
    return { value: text, numFmt: null, isNumeric: false };
  }

  // Preserve multi-digit leading-zero identifiers (IDs, account numbers, phone numbers) strictly as text
  if (/^0\d+$/.test(text)) {
    return { value: text, numFmt: '@', isNumeric: false };
  }

  const pctMatch = text.match(/^([+-]?\d+(?:\.\d+)?)\s*%$/);
  if (pctMatch) {
    const num = parseFloat(pctMatch[1]) / 100;
    const hasDec = pctMatch[1].includes('.');
    return { value: num, numFmt: hasDec ? '0.00%' : '0%', isNumeric: true };
  }

  const currMatch = text.match(
    /^(?:(Tk\.?|BDT|৳|\$|€|£)\s*)?(\(?[+-]?(?:\d{1,3}(?:,\d{2,3})+|\d+)(?:\.\d+)?\)?)(?:\s*(Tk\.?|BDT|৳|\$|€|£))?$/i
  );
  if (currMatch && currMatch[2]) {
    const symRaw = (currMatch[1] || currMatch[3] || '').trim();
    let numStr = currMatch[2].trim();
    let isParenNeg = false;
    if (numStr.startsWith('(') && numStr.endsWith(')')) {
      isParenNeg = true;
      numStr = numStr.slice(1, -1);
    }

    const cleanDigits = numStr.replace(/,/g, '');
    if (/^0\d+$/.test(cleanDigits)) {
      return { value: text, numFmt: '@', isNumeric: false };
    }

    const parsed = parseFloat(cleanDigits);
    if (!Number.isNaN(parsed) && Number.isFinite(parsed)) {
      const finalVal = isParenNeg ? -Math.abs(parsed) : parsed;
      const decPart = cleanDigits.includes('.') ? cleanDigits.split('.')[1] : '';
      const hasCommas = numStr.includes(',');
      const decZeros = decPart.length > 0 ? '.' + '0'.repeat(Math.min(4, decPart.length)) : '';

      let baseFmt = hasCommas || Math.abs(finalVal) >= 1000 ? `#,##0${decZeros}` : `0${decZeros}`;
      if (symRaw) {
        if (/^\$$/.test(symRaw)) {
          baseFmt = `$#,##0${decZeros || '.00'}`;
        } else if (/^৳$/.test(symRaw)) {
          baseFmt = `"৳"#,##0${decZeros}`;
        } else if (/^tk/i.test(symRaw)) {
          baseFmt = `"Tk"#,##0${decZeros}`;
        } else {
          baseFmt = `"${symRaw.replace(/"/g, '')} "#,##0${decZeros}`;
        }
      }
      if (isParenNeg) {
        baseFmt = `${baseFmt};(${baseFmt})`;
      }
      return { value: finalVal, numFmt: baseFmt, isNumeric: true };
    }
  }

  return { value: text, numFmt: null, isNumeric: false };
}

async function extractPdfPageVectorGridHints(page, vp) {
  const horizY = [];
  const vertX = [];
  try {
    const opList = await page.getOperatorList();
    const OPS = pdfjsLib.OPS;
    let ctm = vp.transform.slice();
    const ctmStack = [];

    const txPt = (x, y) => [
      ctm[0] * x + ctm[2] * y + ctm[4],
      ctm[1] * x + ctm[3] * y + ctm[5]
    ];

    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      const args = opList.argsArray[i];
      if (fn === OPS.save) {
        ctmStack.push(ctm.slice());
      } else if (fn === OPS.restore) {
        if (ctmStack.length > 0) ctm = ctmStack.pop();
      } else if (fn === OPS.transform && args && args.length === 6) {
        const m = args;
        ctm = [
          ctm[0] * m[0] + ctm[2] * m[1],
          ctm[1] * m[0] + ctm[3] * m[1],
          ctm[0] * m[2] + ctm[2] * m[3],
          ctm[1] * m[2] + ctm[3] * m[3],
          ctm[0] * m[4] + ctm[2] * m[5] + ctm[4],
          ctm[1] * m[4] + ctm[3] * m[5] + ctm[5]
        ];
      } else if (fn === OPS.constructPath && args && args.length >= 2) {
        const subOps = args[0];
        const coords = args[1];
        let pIdx = 0;
        let curX = 0;
        let curY = 0;
        for (let s = 0; s < subOps.length; s++) {
          const sop = subOps[s];
          if (sop === OPS.moveTo) {
            curX = coords[pIdx++];
            curY = coords[pIdx++];
          } else if (sop === OPS.lineTo) {
            const nx = coords[pIdx++];
            const ny = coords[pIdx++];
            const [x1, y1] = txPt(curX, curY);
            const [x2, y2] = txPt(nx, ny);
            if (Math.abs(y1 - y2) < 2.5 && Math.abs(x2 - x1) > 18) {
              horizY.push((y1 + y2) / 2);
            } else if (Math.abs(x1 - x2) < 2.5 && Math.abs(y2 - y1) > 12) {
              vertX.push((x1 + x2) / 2);
            }
            curX = nx;
            curY = ny;
          } else if (sop === OPS.rectangle) {
            const rx = coords[pIdx++];
            const ry = coords[pIdx++];
            const rw = coords[pIdx++];
            const rh = coords[pIdx++];
            const [x1, y1] = txPt(rx, ry);
            const [x2, y2] = txPt(rx + rw, ry + rh);
            if (Math.abs(x2 - x1) > 14 && Math.abs(y2 - y1) > 10) {
              horizY.push(y1, y2);
              vertX.push(x1, x2);
            }
          } else if (sop === OPS.curveTo) {
            pIdx += 6;
          } else if (sop === OPS.curveTo2 || sop === OPS.curveTo3) {
            pIdx += 4;
          }
        }
      }
    }
  } catch (_) {}

  return { horizY, vertX };
}

async function analyzePdfPageForExcel(page, pageNum, includeWorkspaceEdits = false) {
  const vp = page.getViewport({ scale: 1.0 });
  const pageW = vp.width || 595.28;
  const pageH = vp.height || 841.89;

  const [textContent, vectorHints] = await Promise.all([
    page.getTextContent(),
    extractPdfPageVectorGridHints(page, vp)
  ]);

  const rawItems = [];
  for (const item of textContent.items) {
    if (!item.str || !item.str.trim()) continue;
    const tx = pdfjsLib.Util.transform(vp.transform, item.transform);
    const x = tx[4];
    const y = tx[5];
    const fontSize = Math.max(7.5, Math.hypot(tx[0], tx[1]) || 10.5);
    const w = item.width
      ? Math.abs(item.width * (vp.scale || 1))
      : item.str.trim().length * fontSize * 0.52;
    const isBold = /bold|black|heavy|semibold|demi/i.test(item.fontName || '');

    rawItems.push({
      str: item.str,
      x: Math.max(0, x),
      y: Math.max(0, y),
      w: Math.max(3, w),
      fontSize,
      bold: isBold,
      colorHex: 'FF0F172A'
    });
  }

  if (includeWorkspaceEdits && state.pageEdits[pageNum]?.objects) {
    const userTexts = state.pageEdits[pageNum].objects.filter(
      (o) => o.type === 'text' && o.text && o.text.trim()
    );
    for (const uo of userTexts) {
      const fSize = Math.max(8.5, Math.round(uo.fontSizeNorm * pageH * 0.78));
      const cleanHex = 'FF' + (uo.color || '#000000').replace('#', '').toUpperCase().padStart(6, '0');
      const lines = uo.text.replace(/\r\n/g, '\n').split('\n');
      lines.forEach((ln, lIdx) => {
        if (!ln.trim()) return;
        rawItems.push({
          str: ln,
          x: uo.xNorm * pageW,
          y: uo.yNorm * pageH + (lIdx + 0.85) * fSize * 1.25,
          w: ln.trim().length * fSize * 0.54,
          fontSize: fSize,
          bold: !!uo.bold,
          colorHex: cleanHex
        });
      });
    }
  }

  if (rawItems.length === 0) {
    const snapVp = page.getViewport({ scale: 1.6 });
    const c = document.createElement('canvas');
    c.width = Math.round(snapVp.width);
    c.height = Math.round(snapVp.height);
    await page.render({ canvasContext: c.getContext('2d'), viewport: snapVp }).promise;
    return {
      pageNum,
      pageW,
      pageH,
      isScannedImage: true,
      snapshotDataUrl: c.toDataURL('image/png'),
      rows: [],
      slots: []
    };
  }

  rawItems.sort((a, b) => a.y - b.y || a.x - b.x);
  const rows = [];
  for (const it of rawItems) {
    let bestRow = null;
    let bestDy = Infinity;
    for (const r of rows) {
      const tol = Math.max(4.2, Math.min(r.maxFont, it.fontSize) * 0.5);
      const dy = Math.abs(r.avgY - it.y);
      if (dy <= tol && dy < bestDy) {
        bestDy = dy;
        bestRow = r;
      }
    }
    if (!bestRow) {
      rows.push({ avgY: it.y, y: it.y, maxFont: it.fontSize, items: [it] });
    } else {
      const n = bestRow.items.length;
      bestRow.avgY = (bestRow.avgY * n + it.y) / (n + 1);
      bestRow.y = bestRow.avgY;
      if (it.fontSize > bestRow.maxFont) bestRow.maxFont = it.fontSize;
      bestRow.items.push(it);
    }
  }
  rows.sort((a, b) => a.y - b.y);

  rows.forEach((row) => {
    row.items.sort((a, b) => a.x - b.x);
    const segments = [];
    for (const it of row.items) {
      const last = segments[segments.length - 1];
      if (last) {
        const gap = it.x - (last.x + last.w);
        const hasVectorDividerBetween = vectorHints.vertX.some(
          (vx) => vx > last.x + last.w - 2 && vx < it.x + 2
        );
        const isSeparateDigitBox =
          /^\d$/.test(last.text.trim()) &&
          /^\d$/.test(it.str.trim()) &&
          gap > Math.max(5.5, row.maxFont * 0.6);
        const colGapThreshold = Math.max(12.5, row.maxFont * 1.18);

        if (!hasVectorDividerBetween && !isSeparateDigitBox && gap < colGapThreshold) {
          const needsSpace =
            gap > 1.3 && !last.text.endsWith(' ') && !it.str.startsWith(' ');
          last.text += (needsSpace ? ' ' : '') + it.str;
          last.w = Math.max(last.w, it.x + it.w - last.x);
          last.bold = last.bold || it.bold;
          last.fontSize = Math.max(last.fontSize, it.fontSize);
          continue;
        }
      }
      segments.push({
        x: it.x,
        w: it.w,
        text: it.str.trim(),
        fontSize: it.fontSize,
        bold: it.bold,
        colorHex: it.colorHex || 'FF0F172A'
      });
    }
    row.segments = segments.filter((s) => s.text.length > 0);
  });

  const validRows = rows.filter((r) => r.segments.length > 0);
  const multiRows = validRows.filter((r) => r.segments.length >= 2);
  const maxSegCount = multiRows.reduce((m, r) => Math.max(m, r.segments.length), 1);
  const slots = [];

  if (multiRows.length === 0) {
    slots.push({ minX: 36, maxX: pageW - 36, center: pageW / 2, maxChars: 42 });
  } else {
    const orderedMulti = multiRows.slice().sort((a, b) => b.segments.length - a.segments.length);
    for (const r of orderedMulti) {
      const usedInRow = new Set();
      const isDenseRow = r.segments.length >= Math.max(2, Math.round(maxSegCount * 0.72));

      for (const seg of r.segments) {
        const sx1 = seg.x;
        const sx2 = seg.x + seg.w;
        let bestIdx = -1;
        let bestScore = -1e9;

        for (let idx = 0; idx < slots.length; idx++) {
          if (usedInRow.has(idx)) continue;
          const sl = slots[idx];
          const overlap = Math.max(0, Math.min(sx2, sl.maxX) - Math.max(sx1, sl.minX));
          const minW = Math.max(1, Math.min(seg.w, sl.maxX - sl.minX));
          const overlapRatio = overlap / minW;
          const leftDiff = Math.abs(sx1 - sl.minX);
          const rightDiff = Math.abs(sx2 - sl.maxX);

          if (overlapRatio >= 0.32 || leftDiff <= 20 || rightDiff <= 20) {
            const score = overlapRatio * 100 - Math.min(leftDiff, rightDiff);
            if (score > bestScore) {
              bestScore = score;
              bestIdx = idx;
            }
          }
        }

        if (bestIdx >= 0) {
          usedInRow.add(bestIdx);
          const sl = slots[bestIdx];
          if (isDenseRow || seg.w <= (sl.maxX - sl.minX) * 1.45) {
            sl.minX = Math.min(sl.minX, sx1);
            sl.maxX = Math.max(sl.maxX, sx2);
            sl.center = (sl.minX + sl.maxX) / 2;
            sl.maxChars = Math.max(sl.maxChars, seg.text.length);
          }
        } else if (slots.length < 20) {
          slots.push({
            minX: sx1,
            maxX: sx2,
            center: (sx1 + sx2) / 2,
            maxChars: seg.text.length
          });
          usedInRow.add(slots.length - 1);
        }
      }
    }
    slots.sort((a, b) => a.minX - b.minX);
  }

  for (let i = 0; i < validRows.length; i++) {
    const r = validRows[i];
    const prev = validRows[i - 1];
    const next = validRows[i + 1];
    const nearPrev = prev && r.y - prev.y < Math.max(42, r.maxFont * 3.4);
    const nearNext = next && next.y - r.y < Math.max(42, r.maxFont * 3.4);
    const nearVectorRule = vectorHints.horizY.some((hy) => Math.abs(hy - r.y) < 18);

    r.isTableMember =
      (r.segments.length >= 2 &&
        ((prev && prev.segments.length >= 2 && nearPrev) ||
          (next && next.segments.length >= 2 && nearNext) ||
          nearVectorRule)) ||
      (r.segments.length >= 3);

    const joinedUpper = r.segments.map((s) => s.text).join(' ');
    r.isSummaryRow =
      /\b(TOTAL|SUB\s*TOTAL|SUBTOTAL|GRAND\s*TOTAL|BALANCE\s*DUE|NET\s*AMOUNT|NET\s*PAYABLE|AMOUNT\s*DUE)\b/i.test(
        joinedUpper
      ) || /(মোট|সর্বমোট|বকেয়া)/.test(joinedUpper);
  }

  for (let i = 0; i < validRows.length; i++) {
    const r = validRows[i];
    const prev = validRows[i - 1];
    if (r.isTableMember && (!prev || !prev.isTableMember) && !r.isSummaryRow) {
      const numericCount = r.segments.filter((s) => /^[\d,.\s৳$%+-]+$/.test(s.text)).length;
      if (r.segments.some((s) => s.bold) || numericCount <= Math.floor(r.segments.length / 2)) {
        r.isTableHeader = true;
      }
    }
  }

  return { pageNum, pageW, pageH, isScannedImage: false, rows: validRows, slots };
}

function safeMergeExcelCells(sheet, mergedSet, r1, c1, r2, c2) {
  if (r2 < r1 || c2 < c1 || (r1 === r2 && c1 === c2)) return false;
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      if (mergedSet.has(`${r},${c}`)) return false;
    }
  }
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      mergedSet.add(`${r},${c}`);
    }
  }
  sheet.mergeCells(r1, c1, r2, c2);
  return true;
}

async function populateExcelWorksheetFromAnalyses(
  workbook,
  sheet,
  analyses,
  options = { smartNumbers: true, visualStyle: true, addPageDividers: false }
) {
  const mergedSet = new Set();
  let excelRowCursor = 1;

  let masterSlots = [{ minX: 36, maxX: 559, center: 298, maxChars: 40 }];
  let refPageW = 595.28;
  for (const an of analyses) {
    if (!an.isScannedImage && an.slots.length > masterSlots.length) {
      masterSlots = an.slots.map((s) => ({ ...s }));
      refPageW = an.pageW;
    } else if (!an.isScannedImage && an.slots.length === masterSlots.length && an.rows.length > 0) {
      masterSlots = an.slots.map((s) => ({ ...s }));
      refPageW = an.pageW;
    }
  }

  const numCols = Math.max(1, masterSlots.length);
  const colCharTracker = Array.from({ length: numCols }, (_, i) =>
    Math.max(4, Math.min(45, masterSlots[i]?.maxChars || 10))
  );

  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  const headerBorder = {
    top: { style: 'thin', color: { argb: 'FF94A3B8' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'medium', color: { argb: 'FF6366F1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  const summaryBorder = {
    top: { style: 'medium', color: { argb: 'FF475569' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'double', color: { argb: 'FF1E293B' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
  };

  for (let aIdx = 0; aIdx < analyses.length; aIdx++) {
    const an = analyses[aIdx];

    if (options.addPageDividers && analyses.length > 1) {
      if (excelRowCursor > 1) excelRowCursor++;
      const divRow = sheet.getRow(excelRowCursor);
      const cell = divRow.getCell(1);
      cell.value = `— Page ${an.pageNum} —`;
      cell.font = { name: 'Nirmala UI', size: 10, bold: true, color: { argb: 'FF4F46E5' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      safeMergeExcelCells(sheet, mergedSet, excelRowCursor, 1, excelRowCursor, numCols);
      divRow.height = 20;
      excelRowCursor++;
    }

    if (an.isScannedImage && an.snapshotDataUrl) {
      const imgId = workbook.addImage({ base64: an.snapshotDataUrl, extension: 'png' });
      sheet.addImage(imgId, {
        tl: { col: 0, row: excelRowCursor - 1 },
        ext: { width: Math.round(an.pageW * 1.05), height: Math.round(an.pageH * 1.05) }
      });
      excelRowCursor += Math.max(28, Math.round(an.pageH / 20));
      continue;
    }

    let prevPdfY = null;
    let zebraCounter = 0;

    for (let rIdx = 0; rIdx < an.rows.length; rIdx++) {
      const row = an.rows[rIdx];

      if (
        prevPdfY !== null &&
        !row.isTableMember &&
        row.y - prevPdfY > Math.max(28, row.maxFont * 2.45)
      ) {
        excelRowCursor++;
        zebraCounter = 0;
      }
      if (!row.isTableMember) {
        zebraCounter = 0;
      } else if (!row.isTableHeader) {
        zebraCounter++;
      }

      const exRow = sheet.getRow(excelRowCursor);
      const excelFontSize = Math.max(9, Math.min(20, Math.round(row.maxFont * 0.96)));
      exRow.height = Math.max(19, Math.round(excelFontSize * 1.75));

      if (row.segments.length === 1 && numCols >= 1) {
        const seg = row.segments[0];
        const segCenter = seg.x + seg.w / 2;
        const isCenteredOnPage = Math.abs(segCenter - an.pageW / 2) < an.pageW * 0.14;
        const isRightOnPage = seg.x > an.pageW * 0.56;

        let targetStartCol = 1;
        let targetEndCol = numCols;

        if (row.isTableMember && seg.w < an.pageW * 0.42 && numCols > 1) {
          let bestC = 0;
          let bestDist = Infinity;
          masterSlots.forEach((sl, cIdx) => {
            const d = Math.abs(seg.x - sl.minX);
            if (d < bestDist) {
              bestDist = d;
              bestC = cIdx;
            }
          });
          targetStartCol = bestC + 1;
          targetEndCol = targetStartCol;
          for (let c2 = bestC + 1; c2 < numCols; c2++) {
            if (seg.x + seg.w > masterSlots[c2].minX + 10) {
              targetEndCol = c2 + 1;
            } else {
              break;
            }
          }
        } else if (!isCenteredOnPage && seg.x > masterSlots[0].minX + 45 && numCols > 1) {
          for (let cIdx = 0; cIdx < numCols; cIdx++) {
            if (seg.x >= masterSlots[cIdx].minX - 18) {
              targetStartCol = cIdx + 1;
            }
          }
        }

        const parsed = parseSmartExcelValue(seg.text, options.smartNumbers);
        const cell = exRow.getCell(targetStartCol);
        cell.value = parsed.value;
        if (parsed.numFmt) cell.numFmt = parsed.numFmt;

        const hAlign = parsed.isNumeric
          ? 'right'
          : isCenteredOnPage
          ? 'center'
          : isRightOnPage
          ? 'right'
          : 'left';

        cell.font = {
          name: 'Nirmala UI',
          size: excelFontSize,
          bold: !!(seg.bold || row.isSummaryRow || (isCenteredOnPage && excelFontSize >= 12)),
          color: { argb: seg.colorHex || 'FF0F172A' }
        };
        cell.alignment = { horizontal: hAlign, vertical: 'middle', wrapText: true };

        if (targetEndCol > targetStartCol) {
          safeMergeExcelCells(sheet, mergedSet, excelRowCursor, targetStartCol, excelRowCursor, targetEndCol);
        } else {
          colCharTracker[targetStartCol - 1] = Math.max(
            colCharTracker[targetStartCol - 1],
            Math.min(46, seg.text.length + 3)
          );
        }
      } else {
        const assignments = [];
        let prevColZero = -1;

        for (let sIdx = 0; sIdx < row.segments.length; sIdx++) {
          const seg = row.segments[sIdx];
          const sx1 = seg.x;
          const sx2 = seg.x + seg.w;
          const remaining = row.segments.length - 1 - sIdx;
          const minAllowed = prevColZero + 1;
          const maxAllowed = Math.max(minAllowed, numCols - 1 - remaining);

          let bestC = Math.min(minAllowed, numCols - 1);
          let bestScore = -1e9;

          for (let c = minAllowed; c <= Math.min(maxAllowed, numCols - 1); c++) {
            const sl = masterSlots[c];
            const overlap = Math.max(0, Math.min(sx2, sl.maxX) - Math.max(sx1, sl.minX));
            const leftD = Math.abs(sx1 - sl.minX);
            const rightD = Math.abs(sx2 - sl.maxX);
            const score = overlap * 3.2 - Math.min(leftD, rightD);
            if (score > bestScore) {
              bestScore = score;
              bestC = c;
            }
          }

          prevColZero = bestC;
          assignments.push({ col1: bestC + 1, seg });
        }

        for (let a = 0; a < assignments.length; a++) {
          const { col1, seg } = assignments[a];
          const nextAssignedCol1 =
            a + 1 < assignments.length ? assignments[a + 1].col1 : numCols + 1;

          let endCol1 = col1;
          if (nextAssignedCol1 > col1 + 1) {
            for (let candidate = col1 + 1; candidate < nextAssignedCol1; candidate++) {
              const candSlot = masterSlots[candidate - 1];
              if (candSlot && seg.x + seg.w > candSlot.minX + 6) {
                endCol1 = candidate;
              } else if (row.isSummaryRow && a === 0 && assignments.length === 2) {
                endCol1 = nextAssignedCol1 - 1;
              }
            }
          }

          const parsed = parseSmartExcelValue(seg.text, options.smartNumbers && !row.isTableHeader);
          const cell = exRow.getCell(col1);
          cell.value = parsed.value;
          if (parsed.numFmt) cell.numFmt = parsed.numFmt;

          const isSingleBoxChar = seg.text.length === 1 && numCols >= 8;
          const hAlign = isSingleBoxChar
            ? 'center'
            : row.isTableHeader
            ? parsed.isNumeric
              ? 'right'
              : 'center'
            : parsed.isNumeric
            ? 'right'
            : row.isSummaryRow && a === 0
            ? 'right'
            : 'left';

          cell.font = {
            name: 'Nirmala UI',
            size: Math.max(9, Math.min(18, Math.round(seg.fontSize * 0.96))),
            bold: !!(seg.bold || row.isTableHeader || row.isSummaryRow),
            color: { argb: row.isTableHeader ? 'FF1E1B4B' : seg.colorHex || 'FF0F172A' }
          };

          cell.alignment = { horizontal: hAlign, vertical: 'middle', wrapText: true };

          if (endCol1 > col1) {
            safeMergeExcelCells(sheet, mergedSet, excelRowCursor, col1, excelRowCursor, endCol1);
          } else {
            colCharTracker[col1 - 1] = Math.max(
              colCharTracker[col1 - 1],
              Math.min(48, seg.text.length + 3)
            );
          }

          if (options.visualStyle && !row.isTableMember && assignments.length === 2 && a === 1) {
            cell.border = { bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } } };
          }
        }

        if (options.visualStyle && (row.isTableMember || row.isSummaryRow)) {
          for (let c = 1; c <= numCols; c++) {
            const cCell = exRow.getCell(c);
            if (row.isTableHeader) {
              cCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE9FE' } };
              cCell.border = headerBorder;
            } else if (row.isSummaryRow) {
              cCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
              cCell.border = summaryBorder;
              if (!cCell.font) {
                cCell.font = { name: 'Nirmala UI', size: excelFontSize, bold: true };
              }
            } else {
              if (zebraCounter % 2 === 0) {
                cCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
              }
              cCell.border = thinBorder;
            }
          }
        }
      }

      prevPdfY = row.y;
      excelRowCursor++;
    }
  }

  for (let c = 0; c < numCols; c++) {
    const sl = masterSlots[c];
    const pdfSpanChars = sl ? Math.round(((sl.maxX - sl.minX) / Math.max(1, refPageW)) * 95) : 12;
    const isDigitGrid = numCols >= 10 && colCharTracker[c] <= 5;
    sheet.getColumn(c + 1).width = isDigitGrid
      ? 5.5
      : Math.max(7, Math.min(48, Math.max(colCharTracker[c], pdfSpanChars)));
  }

  sheet.views = [{ showGridLines: true }];
  sheet.pageSetup = {
    paperSize: 9,
    orientation: refPageW > 650 ? 'landscape' : 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0
  };
}

function buildFallbackSpreadsheetXml(analyses, smartNumbers) {
  let xml = `<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n`;
  xml += `<Styles><Style ss:ID="Default"><Font ss:FontName="Nirmala UI" ss:Size="10"/></Style><Style ss:ID="Bold"><Font ss:FontName="Nirmala UI" ss:Size="10" ss:Bold="1"/></Style></Styles>\n`;

  analyses.forEach((an) => {
    xml += `<Worksheet ss:Name="Page ${an.pageNum}"><Table>\n`;
    an.rows.forEach((r) => {
      xml += `<Row>`;
      r.segments.forEach((seg) => {
        const parsed = parseSmartExcelValue(seg.text, smartNumbers);
        const type = parsed.isNumeric ? 'Number' : 'String';
        const valStr = String(parsed.value)
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');
        const st = seg.bold || r.isTableHeader || r.isSummaryRow ? ' ss:StyleID="Bold"' : '';
        xml += `<Cell${st}><Data ss:Type="${type}">${valStr}</Data></Cell>`;
      });
      xml += `</Row>\n`;
    });
    xml += `</Table></Worksheet>\n`;
  });
  xml += `</Workbook>`;
  return new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8' });
}

document.getElementById('btnConfirmPdfToExcel')?.addEventListener('click', async () => {
  const useExternal = !!externalExcelPdfFile;
  if (!useExternal && !state.pdfBytes) {
    showToast('Please open a PDF or select a PDF file from storage first.');
    return;
  }

  const sheetMode = document.getElementById('excelSheetMode')?.value || 'wise-auto';
  const smartNumbers = document.getElementById('excelSmartNumbers')?.checked !== false;
  const visualStyle = document.getElementById('excelVisualStyle')?.checked !== false;

  try {
    setLoading(true, 'Wisely analyzing PDF structure, tables & numbers for Excel...');
    let sourceBytes;
    let baseName;

    if (useExternal) {
      sourceBytes = new Uint8Array(externalExcelPdfFile.bytes);
      baseName = externalExcelPdfFile.name.replace(/\.pdf$/i, '') || 'document';
    } else {
      syncDomTextObjectsToState();
      const baked = await buildEditedPdfBytes();
      sourceBytes = new Uint8Array(baked);
      baseName = state.fileName.replace(/\.pdf$/i, '') || 'document';
    }

    const tempDoc = await pdfjsLib.getDocument({ data: sourceBytes }).promise;
    const pageAnalyses = [];

    for (let p = 1; p <= tempDoc.numPages; p++) {
      setLoading(true, `Analyzing layout, vector grids & tables (Page ${p}/${tempDoc.numPages})...`);
      const page = await tempDoc.getPage(p);
      const analysis = await analyzePdfPageForExcel(page, p, !useExternal);
      pageAnalyses.push(analysis);
    }

    try { await tempDoc.destroy(); } catch (_) {}

    if (!window.ExcelJS) {
      const fallbackBlob = buildFallbackSpreadsheetXml(pageAnalyses, smartNumbers);
      closeModal('pdfToExcelModal');
      downloadBlob(fallbackBlob, `${baseName}.xls`);
      showToast('Excel file downloaded!');
      return;
    }

    setLoading(true, 'Building styled Excel (.xlsx) workbook...');
    const workbook = new window.ExcelJS.Workbook();
    workbook.creator = 'PDF Studio Pro';
    workbook.created = new Date();

    if (sheetMode === 'single-sheet') {
      const sheet = workbook.addWorksheet('All Pages', { views: [{ showGridLines: true }] });
      await populateExcelWorksheetFromAnalyses(workbook, sheet, pageAnalyses, {
        smartNumbers,
        visualStyle,
        addPageDividers: pageAnalyses.length > 1
      });
    } else if (sheetMode === 'per-page') {
      for (const an of pageAnalyses) {
        const sheet = workbook.addWorksheet(`Page ${an.pageNum}`);
        await populateExcelWorksheetFromAnalyses(workbook, sheet, [an], {
          smartNumbers,
          visualStyle,
          addPageDividers: false
        });
      }
    } else {
      const tabularPages = pageAnalyses.filter(
        (an) =>
          !an.isScannedImage &&
          an.slots.length >= 2 &&
          an.rows.filter((r) => r.isTableMember).length >= 2
      );

      if (pageAnalyses.length > 1 && tabularPages.length >= 2) {
        const masterSheet = workbook.addWorksheet('Master Data');
        await populateExcelWorksheetFromAnalyses(workbook, masterSheet, pageAnalyses, {
          smartNumbers,
          visualStyle,
          addPageDividers: true
        });
      }

      for (const an of pageAnalyses) {
        const sheetName = pageAnalyses.length === 1 ? 'Document Sheet' : `Page ${an.pageNum}`;
        const sheet = workbook.addWorksheet(sheetName);
        await populateExcelWorksheetFromAnalyses(workbook, sheet, [an], {
          smartNumbers,
          visualStyle,
          addPageDividers: false
        });
      }
    }

    const buffer = await workbook.xlsx.writeBuffer();
    closeModal('pdfToExcelModal');
    downloadBlob(
      new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      }),
      `${baseName}.xlsx`
    );
    showToast('Document-wise Excel (.xlsx) exported!');
  } catch (err) {
    console.error(err);
    showToast('PDF to Excel failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});


/* ==================== SIGNATURE (FULL-HD PICTURE UPLOAD & 4X RETINA DRAW PAD) ==================== */
const sigUploadCanvas = document.getElementById('sigUploadPreviewCanvas');
const sigPadCanvas = document.getElementById('sigPadCanvas');
const sigRemoveBgCheckbox = document.getElementById('sigRemoveBg');
const sigEnhanceInkCheckbox = document.getElementById('sigEnhanceInk');

document.getElementById('btnOpenSign').addEventListener('click', () => {
  if (!state.pdfJsDoc) {
    showToast('Open a PDF first before placing a signature.');
    return;
  }
  openModal('signModal');
});

document.querySelectorAll('[data-sigtab]').forEach((btn) => {
  btn.addEventListener('click', () => {
    state.activeSigTab = btn.dataset.sigtab;
    document.querySelectorAll('[data-sigtab]').forEach((b) =>
      b.classList.toggle('active', b === btn)
    );
    document.getElementById('sigTabUpload').classList.toggle('hidden', state.activeSigTab !== 'upload');
    document.getElementById('sigTabDraw').classList.toggle('hidden', state.activeSigTab !== 'draw');
  });
});

document.getElementById('sigImageInput').addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  const dataUrl = await readFileAsDataURL(file);
  state.uploadedSigRawImg = await loadImageAsync(dataUrl);
  renderUploadedSignaturePreview();
});

sigRemoveBgCheckbox.addEventListener('change', renderUploadedSignaturePreview);
sigEnhanceInkCheckbox.addEventListener('change', renderUploadedSignaturePreview);

/**
 * Processes signature image pixels in-place: removes white/grey paper background
 * and sharpens/darkens pen ink contrast so camera-scanned signatures match crisp PDF ink.
 */
function processSignatureImageData(ctx, w, h, removeBg, enhanceInk) {
  if (!removeBg && !enhanceInk) return;
  const imgData = ctx.getImageData(0, 0, w, h);
  const d = imgData.data;

  for (let i = 0; i < d.length; i += 4) {
    if (d[i + 3] === 0) continue;
    const r = d[i];
    const g = d[i + 1];
    const b = d[i + 2];
    const lum = 0.299 * r + 0.587 * g + 0.114 * b;

    if (removeBg) {
      if (lum > 218) {
        d[i + 3] = 0;
        continue;
      } else if (lum > 165) {
        const edgeAlpha = (218 - lum) / 53;
        d[i + 3] = Math.round(Math.pow(edgeAlpha, 0.72) * d[i + 3]);
      }
    }

    if (enhanceInk && d[i + 3] > 0) {
      if (lum < 195) {
        const darkenFactor = lum < 95 ? 0.18 : Math.max(0.18, ((lum - 95) / 100) * 0.62);
        d[i] = Math.round(r * darkenFactor);
        d[i + 1] = Math.round(g * darkenFactor);
        d[i + 2] = Math.round(b * darkenFactor);
        if (lum < 145) {
          d[i + 3] = Math.min(255, Math.round(d[i + 3] * 1.25));
        }
      }
    }
  }
  ctx.putImageData(imgData, 0, 0);
}

function renderUploadedSignaturePreview() {
  const ctx = sigUploadCanvas.getContext('2d', { willReadFrequently: true });
  ctx.clearRect(0, 0, sigUploadCanvas.width, sigUploadCanvas.height);
  if (!state.uploadedSigRawImg) return;

  const img = state.uploadedSigRawImg;
  const ratio = Math.min(
    (sigUploadCanvas.width - 16) / img.naturalWidth,
    (sigUploadCanvas.height - 16) / img.naturalHeight
  );
  const w = img.naturalWidth * ratio;
  const h = img.naturalHeight * ratio;
  const x = (sigUploadCanvas.width - w) / 2;
  const y = (sigUploadCanvas.height - h) / 2;

  ctx.drawImage(img, x, y, w, h);
  processSignatureImageData(
    ctx,
    sigUploadCanvas.width,
    sigUploadCanvas.height,
    sigRemoveBgCheckbox.checked,
    sigEnhanceInkCheckbox.checked
  );
}

/**
 * Builds Full-Resolution (up to 2400px native HD) auto-cropped signature PNG from uploaded image
 * so it never suffers low-resolution preview downscaling.
 */
function buildFullResUploadedSignatureDataUrl() {
  const img = state.uploadedSigRawImg;
  const MAX_DIM = 2400;
  const scale = Math.min(1, MAX_DIM / Math.max(img.naturalWidth, img.naturalHeight, 1));
  const w = Math.max(16, Math.round(img.naturalWidth * scale));
  const h = Math.max(16, Math.round(img.naturalHeight * scale));

  const fullCanvas = document.createElement('canvas');
  fullCanvas.width = w;
  fullCanvas.height = h;
  const ctx = fullCanvas.getContext('2d', { willReadFrequently: true });
  ctx.drawImage(img, 0, 0, w, h);

  processSignatureImageData(
    ctx,
    w,
    h,
    sigRemoveBgCheckbox.checked,
    sigEnhanceInkCheckbox.checked
  );

  return trimTransparentCanvasToDataUrl(fullCanvas);
}

function trimTransparentCanvasToDataUrl(sourceCanvas) {
  const w = sourceCanvas.width;
  const h = sourceCanvas.height;
  const ctx = sourceCanvas.getContext('2d', { willReadFrequently: true });
  const d = ctx.getImageData(0, 0, w, h).data;

  let minX = w, minY = h, maxX = 0, maxY = 0;
  let found = false;
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      if (d[(y * w + x) * 4 + 3] > 12) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
        found = true;
      }
    }
  }
  if (!found) return sourceCanvas.toDataURL('image/png');

  const pad = Math.round(Math.max(w, h) * 0.025);
  const cx = Math.max(0, minX - pad);
  const cy = Math.max(0, minY - pad);
  const cw = Math.min(w - cx, maxX - minX + 1 + pad * 2);
  const ch = Math.min(h - cy, maxY - minY + 1 + pad * 2);

  const trimmed = document.createElement('canvas');
  trimmed.width = cw;
  trimmed.height = ch;
  trimmed.getContext('2d').drawImage(sourceCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
  return trimmed.toDataURL('image/png');
}

// 4x Super-Sampled Retina Signature Drawing Pad (1680x640 internal resolution on 420x160 CSS box)
let sigDrawing = false;
let sigHasStrokes = false;
let sigLastPt = null;
const sigPadCtx = sigPadCanvas.getContext('2d');

function getSigPadCoords(e) {
  const r = sigPadCanvas.getBoundingClientRect();
  const scaleX = sigPadCanvas.width / r.width;
  const scaleY = sigPadCanvas.height / r.height;
  return {
    x: (e.clientX - r.left) * scaleX,
    y: (e.clientY - r.top) * scaleY
  };
}

sigPadCanvas.addEventListener('pointerdown', (e) => {
  sigDrawing = true;
  sigHasStrokes = true;
  const pt = getSigPadCoords(e);
  sigLastPt = pt;
  sigPadCtx.strokeStyle = document.getElementById('sigInkColor').value;
  sigPadCtx.lineWidth = 10.5;
  sigPadCtx.lineCap = 'round';
  sigPadCtx.lineJoin = 'round';
  sigPadCtx.beginPath();
  sigPadCtx.moveTo(pt.x, pt.y);
});

sigPadCanvas.addEventListener('pointermove', (e) => {
  if (!sigDrawing || !sigLastPt) return;
  const pt = getSigPadCoords(e);
  const midX = (sigLastPt.x + pt.x) / 2;
  const midY = (sigLastPt.y + pt.y) / 2;
  sigPadCtx.quadraticCurveTo(sigLastPt.x, sigLastPt.y, midX, midY);
  sigPadCtx.stroke();
  sigPadCtx.beginPath();
  sigPadCtx.moveTo(midX, midY);
  sigLastPt = pt;
});

window.addEventListener('pointerup', () => {
  sigDrawing = false;
  sigLastPt = null;
});

document.getElementById('btnClearSigPad').addEventListener('click', () => {
  sigPadCtx.clearRect(0, 0, sigPadCanvas.width, sigPadCanvas.height);
  sigHasStrokes = false;
});

document.getElementById('btnInsertSignature').addEventListener('click', () => {
  if (state.activeSigTab === 'upload') {
    if (!state.uploadedSigRawImg) {
      showToast('Please upload a signature picture first.');
      return;
    }
    const hdDataUrl = buildFullResUploadedSignatureDataUrl();
    addSignatureObject(hdDataUrl);
    closeModal('signModal');
  } else {
    if (!sigHasStrokes) {
      showToast('Please draw your signature on the pad first.');
      return;
    }
    const hdPadUrl = trimTransparentCanvasToDataUrl(sigPadCanvas);
    addSignatureObject(hdPadUrl);
    closeModal('signModal');
  }
});

/* ==================== INSPECTOR CONTROLS, SHAPES & BENGALI HELPER ==================== */
function updateSelectedObjectStyle() {
  const edits = state.pageEdits[state.currentPage];
  if (!edits || !state.selectedObjectId) return;
  const obj = edits.objects.find((o) => o.id === state.selectedObjectId);
  if (!obj) return;

  const layerW = els.objectLayer.clientWidth || 600;
  const layerH = els.objectLayer.clientHeight || 800;

  if (obj.type === 'text') {
    obj.color = state.activeColor;
    obj.fontFamily = els.textFontSelect.value;
    obj.weightMode = els.textWeightSelect ? els.textWeightSelect.value : state.textWeightMode;
    obj.fontSizeNorm = (Number(els.textSizeInput.value) || 20) / layerH;
    obj.bold = state.textBold;
    obj.italic = state.textItalic;
    obj.bgFill = state.textBg;
    renderPlacedObjects(obj.id);
  } else if (obj.type === 'shape') {
    obj.color = state.activeColor;
    obj.strokeNorm = (Number(els.shapeStrokeInput.value) || 3) / layerW;
    obj.fill = els.shapeFillToggle.checked;
    renderPlacedObjects(obj.id);
  } else if (obj.type === 'symbol') {
    obj.color = state.activeColor;
    obj.symbol = els.customSymbolInput.value || state.activeSymbol;
    renderPlacedObjects(obj.id);
  }
  scheduleActiveThumbnailRefresh();
}


function applySelectedObjectRotation(newAngleDeg, pushUndo = true) {
  const edits = state.pageEdits[state.currentPage];
  if (!edits || !state.selectedObjectId) {
    showToast('Select a text box, signature, shape, or symbol on the page first to rotate it.');
    return;
  }
  const obj = edits.objects.find((o) => o.id === state.selectedObjectId);
  if (!obj) return;
  if (pushUndo) pushUndoSnapshot(false);

  const normDeg = ((((Number(newAngleDeg) || 0) + 180) % 360) + 360) % 360 - 180;
  obj.rotation = normDeg;

  const domEl = els.objectLayer.querySelector(`.placed-obj[data-id="${obj.id}"]`);
  if (domEl) {
    domEl.style.transform = `rotate(${normDeg}deg)`;
  }
  syncRotationControlsWithSelected(obj.id);
  scheduleActiveThumbnailRefresh();
}

if (els.objRotationInput) {
  els.objRotationInput.addEventListener('change', (e) => {
    applySelectedObjectRotation(Number(e.target.value) || 0, true);
  });
}
if (els.objRotationSlider) {
  let sliderUndoPushed = false;
  els.objRotationSlider.addEventListener('pointerdown', () => {
    sliderUndoPushed = false;
  });
  els.objRotationSlider.addEventListener('input', (e) => {
    applySelectedObjectRotation(Number(e.target.value) || 0, !sliderUndoPushed);
    sliderUndoPushed = true;
  });
}
if (els.btnObjRotLeft) {
  els.btnObjRotLeft.addEventListener('click', () => {
    const edits = state.pageEdits[state.currentPage];
    const obj = edits?.objects.find((o) => o.id === state.selectedObjectId);
    if (!obj) {
      showToast('Select an item on the page first to rotate it.');
      return;
    }
    applySelectedObjectRotation((obj.rotation || 0) - 90, true);
  });
}
if (els.btnObjRotRight) {
  els.btnObjRotRight.addEventListener('click', () => {
    const edits = state.pageEdits[state.currentPage];
    const obj = edits?.objects.find((o) => o.id === state.selectedObjectId);
    if (!obj) {
      showToast('Select an item on the page first to rotate it.');
      return;
    }
    applySelectedObjectRotation((obj.rotation || 0) + 90, true);
  });
}
if (els.btnObjRotReset) {
  els.btnObjRotReset.addEventListener('click', () => {
    applySelectedObjectRotation(0, true);
  });
}

els.activeColorPicker.addEventListener('input', (e) => {
  state.activeColor = e.target.value;
  updateSelectedObjectStyle();
});

document.querySelectorAll('.swatch').forEach((sw) => {
  sw.addEventListener('click', () => {
    document.querySelectorAll('.swatch').forEach((s) => s.classList.remove('active'));
    sw.classList.add('active');
    state.activeColor = sw.dataset.color;
    els.activeColorPicker.value = state.activeColor;
    updateSelectedObjectStyle();
  });
});

// Markup Shape selector buttons
document.querySelectorAll('#shapeGrid .shape-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('#shapeGrid .shape-btn').forEach((b) => b.classList.remove('active'));
    btn.classList.add('active');
    state.activeShape = btn.dataset.shape;
    if (state.pdfJsDoc) {
      setMode('markup');
    } else {
      showToast('Open a PDF first to draw markup shapes.');
    }
  });
  btn.addEventListener('dblclick', () => {
    addMarkupShapeQuick(btn.dataset.shape);
  });
});

els.shapeStrokeInput.addEventListener('change', updateSelectedObjectStyle);
els.shapeFillToggle.addEventListener('change', updateSelectedObjectStyle);

els.textFontSelect.addEventListener('change', updateSelectedObjectStyle);
if (els.textWeightSelect) {
  els.textWeightSelect.addEventListener('change', (e) => {
    state.textWeightMode = e.target.value;
    updateSelectedObjectStyle();
  });
}
els.textSizeInput.addEventListener('change', updateSelectedObjectStyle);

els.btnTextBold.addEventListener('click', () => {
  state.textBold = !state.textBold;
  els.btnTextBold.classList.toggle('active', state.textBold);
  updateSelectedObjectStyle();
});

els.btnTextItalic.addEventListener('click', () => {
  state.textItalic = !state.textItalic;
  els.btnTextItalic.classList.toggle('active', state.textItalic);
  updateSelectedObjectStyle();
});

els.btnTextBg.addEventListener('click', () => {
  state.textBg = !state.textBg;
  els.btnTextBg.classList.toggle('active', state.textBg);
  updateSelectedObjectStyle();
});

document.getElementById('btnInsertTextNow').addEventListener('click', () => {
  setMode(null);
  addTextBoxObject(0.18, 0.2, 'বাংলা বা English লিখুন');
});

document.querySelectorAll('#bengaliChips .chip').forEach((chip) => {
  chip.addEventListener('click', () => {
    const snippet = chip.dataset.insert;
    if (!state.pdfJsDoc) {
      showToast('Open a PDF first to insert Bengali text.');
      return;
    }
    if (state.lastFocusedTextEl && document.body.contains(state.lastFocusedTextEl)) {
      state.lastFocusedTextEl.innerText += snippet;
      const id = state.lastFocusedTextEl.dataset.objId;
      const obj = state.pageEdits[state.currentPage]?.objects.find((o) => o.id === id);
      if (obj) obj.text = state.lastFocusedTextEl.innerText;
      state.lastFocusedTextEl.focus();
    } else {
      addTextBoxObject(0.2, 0.25, snippet);
    }
  });
});

els.brushSizeRange.addEventListener('input', () => {
  els.brushSizeVal.textContent = els.brushSizeRange.value;
});

document.querySelectorAll('.sym-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.sym-btn').forEach((b) => b.classList.remove('active'));
    btn.classList.add('active');
    state.activeSymbol = btn.dataset.sym;
    els.customSymbolInput.value = state.activeSymbol;
    if (state.pdfJsDoc) setMode('symbol');
  });
  btn.addEventListener('dblclick', () => {
    if (state.pdfJsDoc) {
      setMode(null);
      addSymbolObject(0.35, 0.35);
    }
  });
});

els.symbolSizeInput.addEventListener('change', () => {
  const edits = state.pageEdits[state.currentPage];
  if (!edits || !state.selectedObjectId) return;
  const obj = edits.objects.find((o) => o.id === state.selectedObjectId && o.type === 'symbol');
  if (!obj) return;
  const rect = els.objectLayer.getBoundingClientRect();
  const px = Number(els.symbolSizeInput.value) || 36;
  obj.wNorm = (px * 1.2) / rect.width;
  obj.hNorm = (px * 1.2) / rect.height;
  renderPlacedObjects(obj.id);
});
els.customSymbolInput.addEventListener('input', updateSelectedObjectStyle);

/* ==================== NAVIGATION, ZOOM, UNDO & DOWNLOAD ==================== */
els.openPdfInput.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  const buf = await file.arrayBuffer();
  await loadPdfFromBytes(new Uint8Array(buf), file.name, true);
  e.target.value = '';
});

document.getElementById('btnWelcomeSample').addEventListener('click', async () => {
  const doc = await PDFDocument.create();
  doc.addPage([595.28, 841.89]);
  const bytes = await doc.save();
  await loadPdfFromBytes(bytes, 'fresh-a4.pdf', true);
  showToast('Created fresh blank A4 PDF!');
});

document.getElementById('btnToggleSidebar').addEventListener('click', () => {
  els.thumbnailSidebar.classList.toggle('collapsed');
});

document.getElementById('btnPrevPage').addEventListener('click', () => {
  if (state.pdfJsDoc && state.currentPage > 1) {
    syncDomTextObjectsToState();
    state.currentPage--;
    renderCurrentPage();
  }
});

document.getElementById('btnNextPage').addEventListener('click', () => {
  if (state.pdfJsDoc && state.currentPage < state.totalPages) {
    syncDomTextObjectsToState();
    state.currentPage++;
    renderCurrentPage();
  }
});

els.pageNumberInput.addEventListener('change', () => {
  if (!state.pdfJsDoc) return;
  const val = Math.max(1, Math.min(state.totalPages, Number(els.pageNumberInput.value) || 1));
  syncDomTextObjectsToState();
  state.currentPage = val;
  renderCurrentPage();
});

document.getElementById('btnZoomIn').addEventListener('click', () => {
  if (!state.pdfJsDoc) return;
  syncDomTextObjectsToState();
  state.scale = Math.min(2.8, +(state.scale + 0.2).toFixed(2));
  renderCurrentPage();
});

document.getElementById('btnZoomOut').addEventListener('click', () => {
  if (!state.pdfJsDoc) return;
  syncDomTextObjectsToState();
  state.scale = Math.max(0.45, +(state.scale - 0.2).toFixed(2));
  renderCurrentPage();
});

document.getElementById('btnZoomFit').addEventListener('click', () => {
  if (!state.pdfJsDoc) return;
  syncDomTextObjectsToState();
  state.scale = 1.15;
  renderCurrentPage();
});

document.getElementById('btnUndoPage').addEventListener('click', async () => {
  if (!state.pdfJsDoc) return;

  if (state.undoStack.length > 0) {
    const snap = state.undoStack.pop();
    state.pageEdits = snap.pageEdits || {};
    state.currentPage = snap.currentPage || 1;

    if (snap.pdfBytes) {
      await loadPdfFromBytes(new Uint8Array(snap.pdfBytes), state.fileName, false);
    } else {
      await renderCurrentPage();
      scheduleActiveThumbnailRefresh();
    }
    showToast('Undid last action.');
    return;
  }

  const edits = state.pageEdits[state.currentPage];
  if (!edits) {
    showToast('Nothing left to undo.');
    return;
  }
  if (state.mode === 'pencil' && edits.strokes.length > 0) {
    edits.strokes.pop();
    redrawStrokes();
  } else if (edits.objects.length > 0) {
    edits.objects.pop();
    renderPlacedObjects();
  } else if (edits.strokes.length > 0) {
    edits.strokes.pop();
    redrawStrokes();
  }
  scheduleActiveThumbnailRefresh();
});

document.getElementById('btnResetDoc').addEventListener('click', async () => {
  if (!state.originalPdfBytes) {
    showToast('No document loaded to reset.');
    return;
  }
  pushUndoSnapshot(true);
  state.pageEdits = {};
  state.currentPage = 1;
  await loadPdfFromBytes(new Uint8Array(state.originalPdfBytes), state.fileName, false);
  showToast('Document & rotations reset back to original!');
});

document.getElementById('btnClearPage').addEventListener('click', () => {
  if (!state.pdfJsDoc) return;
  pushUndoSnapshot(false);
  state.pageEdits[state.currentPage] = { strokes: [], objects: [] };
  redrawStrokes();
  renderPlacedObjects();
  scheduleActiveThumbnailRefresh();
  showToast(`Cleared all edits on Page ${state.currentPage}.`);
});

document.getElementById('btnDownloadPdf').addEventListener('click', async () => {
  if (!state.pdfBytes) {
    showToast('No PDF is currently open.');
    return;
  }
  try {
    setLoading(true, 'Generating final edited PDF...');
    const finalBytes = await buildEditedPdfBytes();
    const outName = state.fileName.replace(/\.pdf$/i, '') + '-edited.pdf';
    downloadBlob(new Blob([finalBytes], { type: 'application/pdf' }), outName);
    showToast('Edited PDF downloaded!');
  } catch (err) {
    console.error(err);
    showToast('Export failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});

/* ==================== MODAL HELPERS ==================== */
function openModal(id) {
  document.getElementById(id).classList.remove('hidden');
}

function closeModal(id) {
  document.getElementById(id).classList.add('hidden');
}

document.querySelectorAll('[data-close]').forEach((btn) => {
  btn.addEventListener('click', () => closeModal(btn.dataset.close));
});
