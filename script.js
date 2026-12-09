/* ==========================================================================
   PDF Studio Pro — Complete Client-Side PDF Editor (script.js)
   Features:
   1. PDF View (Zoom, Thumbnails, Page Navigation)
   2. Merge Multiple PDFs
   3. Organize (Reorder, Rotate & Remove Pages)
   4. JPEG, JPG, PNG to PDF Converter
   5. PDF to Word (.docx export supporting English & Bengali + scanned pages)
   6. Sign (Input Picture with White-BG Removal OR Draw Signature)
   7. Input Text in both Bengali (বাংলা) & English
   8. Color Pencil, Highlighter & Symbol Stamps
   9. Interactive Visual Crop & Rotate PDF
   ========================================================================== */

// Configure PDF.js Worker
if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

const { PDFDocument, rgb, degrees } = window.PDFLib;

/* ==================== APPLICATION STATE ==================== */
const state = {
  pdfBytes: null,          // Current working Uint8Array of the PDF
  pdfJsDoc: null,          // Loaded PDF.js document proxy
  fileName: 'document.pdf',
  currentPage: 1,
  totalPages: 0,
  scale: 1.15,
  mode: 'select',          // 'select' | 'text' | 'pencil' | 'symbol' | 'crop'
  activeColor: '#e11d48',
  activeSymbol: '✓',
  textBold: false,
  textItalic: false,
  textBg: false,
  selectedObjectId: null,
  lastFocusedTextEl: null,

  // Per-page annotations keyed by 1-based page number:
  // pageEdits[pageNum] = { strokes: [...], objects: [...] }
  // Coordinates stored normalized [0..1] relative to current rendered page viewport
  pageEdits: {},

  // Modal state lists
  mergeQueue: [],          // [{ name, bytes }]
  imageQueue: [],          // [{ name, dataUrl, type }]
  organizePages: [],       // [{ origIndex (0-based), extraRotation: 0 }]

  // Signature state
  activeSigTab: 'upload',
  uploadedSigRawImg: null,

  // Crop state (normalized [0..1])
  cropRect: null
};

/* ==================== DOM ELEMENTS ==================== */
const els = {
  openPdfInput: document.getElementById('openPdfInput'),
  fileNameLabel: document.getElementById('fileNameLabel'),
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

  // Properties
  activeColorPicker: document.getElementById('activeColorPicker'),
  textFontSelect: document.getElementById('textFontSelect'),
  textSizeInput: document.getElementById('textSizeInput'),
  btnTextBold: document.getElementById('btnTextBold'),
  btnTextItalic: document.getElementById('btnTextItalic'),
  btnTextBg: document.getElementById('btnTextBg'),
  brushSizeRange: document.getElementById('brushSizeRange'),
  brushSizeVal: document.getElementById('brushSizeVal'),
  highlighterToggle: document.getElementById('highlighterToggle'),
  customSymbolInput: document.getElementById('customSymbolInput'),
  symbolSizeInput: document.getElementById('symbolSizeInput'),

  // Modals & Helpers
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
  setTimeout(() => div.remove(), 3400);
}

function setLoading(isLoading, msg = 'Processing PDF...') {
  els.loadingMessage.textContent = msg;
  els.loadingOverlay.classList.toggle('hidden', !isLoading);
}

function uid() {
  return 'obj_' + Math.random().toString(36).slice(2, 10);
}

function ensurePageEditSlot(pageNum) {
  if (!state.pageEdits[pageNum]) {
    state.pageEdits[pageNum] = { strokes: [], objects: [] };
  }
  return state.pageEdits[pageNum];
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

/* ==================== LOAD & RENDER PDF ==================== */
async function loadPdfFromBytes(uint8Array, fileName = 'document.pdf', resetEdits = true) {
  try {
    setLoading(true, 'Loading PDF document...');
    // Keep separate copies because PDF.js worker may transfer/detach ArrayBuffers
    state.pdfBytes = new Uint8Array(uint8Array);
    const pdfJsCopy = new Uint8Array(uint8Array);

    const loadingTask = pdfjsLib.getDocument({ data: pdfJsCopy });
    state.pdfJsDoc = await loadingTask.promise;
    state.totalPages = state.pdfJsDoc.numPages;
    state.fileName = fileName;

    if (resetEdits) {
      state.pageEdits = {};
      state.currentPage = 1;
    } else if (state.currentPage > state.totalPages) {
      state.currentPage = state.totalPages;
    }

    els.fileNameLabel.textContent = `${state.fileName} (${state.totalPages}p)`;
    els.pageCountSpan.textContent = state.totalPages;
    els.welcomeScreen.classList.add('hidden');
    els.pageWrapper.classList.remove('hidden');

    await renderCurrentPage();
    await renderThumbnails();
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

  // High-DPI Base PDF Canvas
  els.pdfCanvas.width = Math.floor(cssWidth * dpr);
  els.pdfCanvas.height = Math.floor(cssHeight * dpr);
  els.pdfCanvas.style.width = cssWidth + 'px';
  els.pdfCanvas.style.height = cssHeight + 'px';

  const ctx = els.pdfCanvas.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  await page.render({ canvasContext: ctx, viewport }).promise;

  // Sync Draw Canvas size
  els.drawCanvas.width = Math.floor(cssWidth * dpr);
  els.drawCanvas.height = Math.floor(cssHeight * dpr);
  els.drawCanvas.style.width = cssWidth + 'px';
  els.drawCanvas.style.height = cssHeight + 'px';

  els.pageNumberInput.value = state.currentPage;
  els.zoomPercentSpan.textContent = Math.round(state.scale * 100) + '%';

  redrawStrokes();
  renderPlacedObjects();
  highlightActiveThumbnail();
}

async function renderThumbnails() {
  els.thumbnailList.innerHTML = '';
  if (!state.pdfJsDoc) return;

  for (let p = 1; p <= state.totalPages; p++) {
    const page = await state.pdfJsDoc.getPage(p);
    const vp = page.getViewport({ scale: 0.24 });
    const item = document.createElement('div');
    item.className = 'thumb-item' + (p === state.currentPage ? ' active' : '');
    item.dataset.page = p;

    const c = document.createElement('canvas');
    c.width = vp.width;
    c.height = vp.height;
    await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';
    footer.innerHTML = `<span>Page ${p}</span>`;

    const delBtn = document.createElement('button');
    delBtn.className = 'thumb-del-btn';
    delBtn.title = 'Remove this page';
    delBtn.textContent = '🗑';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      removeSinglePage(p);
    });

    footer.appendChild(delBtn);
    item.appendChild(c);
    item.appendChild(footer);

    item.addEventListener('click', () => {
      state.currentPage = p;
      renderCurrentPage();
    });

    els.thumbnailList.appendChild(item);
  }
}

function highlightActiveThumbnail() {
  document.querySelectorAll('.thumb-item').forEach((el) => {
    el.classList.toggle('active', Number(el.dataset.page) === state.currentPage);
  });
}

/* ==================== BAKE ANNOTATIONS INTO PDF-LIB ==================== */
/**
 * Renders all strokes, Bengali/English text boxes, colored symbols, and picture
 * signatures on each edited page onto a high-DPI transparent canvas and embeds
 * them cleanly into the working PDFDocument respecting page rotation & CropBox.
 */
async function buildEditedPdfBytes() {
  if (!state.pdfBytes) return null;

  // Sync any active contenteditable text boxes back into state first
  syncDomTextObjectsToState();

  const pdfDoc = await PDFDocument.load(state.pdfBytes);
  const pages = pdfDoc.getPages();
  const RENDER_MULTIPLIER = 2.5; // High-DPI crisp output for Bengali/English text & drawings

  for (let p = 1; p <= pages.length; p++) {
    const edits = state.pageEdits[p];
    if (!edits || (edits.strokes.length === 0 && edits.objects.length === 0)) {
      continue;
    }

    const pdfJsPage = await state.pdfJsDoc.getPage(p);
    const baseVp = pdfJsPage.getViewport({ scale: 1.0 });
    const offW = Math.round(baseVp.width * RENDER_MULTIPLIER);
    const offH = Math.round(baseVp.height * RENDER_MULTIPLIER);

    const offCanvas = document.createElement('canvas');
    offCanvas.width = offW;
    offCanvas.height = offH;
    const ctx = offCanvas.getContext('2d');

    // 1. Draw Freehand Pencil & Highlighter Strokes
    for (const stroke of edits.strokes) {
      if (stroke.points.length < 2) continue;
      ctx.save();
      ctx.strokeStyle = stroke.color;
      ctx.globalAlpha = stroke.isHighlighter ? 0.35 : 1.0;
      ctx.lineWidth = stroke.widthNorm * offW;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.beginPath();
      ctx.moveTo(stroke.points[0].x * offW, stroke.points[0].y * offH);
      for (let i = 1; i < stroke.points.length; i++) {
        ctx.lineTo(stroke.points[i].x * offW, stroke.points[i].y * offH);
      }
      ctx.stroke();
      ctx.restore();
    }

    // 2. Draw Placed Objects (Text EN/বাংলা, Symbols, Signatures)
    for (const obj of edits.objects) {
      const x = obj.xNorm * offW;
      const y = obj.yNorm * offH;

      if (obj.type === 'text') {
        if (!obj.text || !obj.text.trim()) continue;
        ctx.save();
        const pxSize = obj.fontSizeNorm * offH;
        const weight = obj.bold ? '700' : '400';
        const style = obj.italic ? 'italic' : 'normal';
        ctx.font = `${style} ${weight} ${pxSize}px ${obj.fontFamily}`;
        ctx.textBaseline = 'top';

        const lines = obj.text.split('\n');
        const lineHeight = pxSize * 1.35;
        const padX = 6 * (offW / baseVp.width);
        const padY = 3 * (offH / baseVp.height);

        if (obj.bgFill) {
          let maxW = 0;
          lines.forEach((ln) => {
            const m = ctx.measureText(ln).width;
            if (m > maxW) maxW = m;
          });
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(x, y, maxW + padX * 2, lines.length * lineHeight + padY * 2);
        }

        ctx.fillStyle = obj.color;
        lines.forEach((ln, idx) => {
          ctx.fillText(ln, x + padX, y + padY + idx * lineHeight);
        });
        ctx.restore();
      } else if (obj.type === 'symbol') {
        ctx.save();
        const pxSize = obj.sizeNorm * offH;
        ctx.font = `${pxSize}px 'Inter', 'Noto Sans Bengali', sans-serif`;
        ctx.textBaseline = 'top';
        ctx.fillStyle = obj.color;
        ctx.fillText(obj.symbol, x, y);
        ctx.restore();
      } else if (obj.type === 'signature') {
        const img = await loadImageAsync(obj.dataUrl);
        const w = obj.wNorm * offW;
        const h = obj.hNorm * offH;
        ctx.drawImage(img, x, y, w, h);
      }
    }

    // Embed overlay PNG onto the PDF page respecting CropBox & Rotation
    const pngDataUrl = offCanvas.toDataURL('image/png');
    const pngImage = await pdfDoc.embedPng(pngDataUrl);

    const pdfPage = pages[p - 1];
    const box = pdfPage.getCropBox();
    const rot = ((pdfPage.getRotation().angle % 360) + 360) % 360;

    if (rot === 0) {
      pdfPage.drawImage(pngImage, {
        x: box.x,
        y: box.y,
        width: box.width,
        height: box.height,
        rotate: degrees(0)
      });
    } else if (rot === 90) {
      pdfPage.drawImage(pngImage, {
        x: box.x + box.width,
        y: box.y,
        width: box.height,
        height: box.width,
        rotate: degrees(90)
      });
    } else if (rot === 180) {
      pdfPage.drawImage(pngImage, {
        x: box.x + box.width,
        y: box.y + box.height,
        width: box.width,
        height: box.height,
        rotate: degrees(180)
      });
    } else if (rot === 270) {
      pdfPage.drawImage(pngImage, {
        x: box.x,
        y: box.y + box.height,
        width: box.height,
        height: box.width,
        rotate: degrees(270)
      });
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

/**
 * Commits current annotations into state.pdfBytes before structural changes
 * (like Rotate, Crop, or Organize Pages) so edits never drift or disappear.
 */
async function commitAnnotationsIfAny() {
  const hasEdits = Object.values(state.pageEdits).some(
    (e) => e && (e.strokes.length > 0 || e.objects.length > 0)
  );
  if (hasEdits) {
    state.pdfBytes = await buildEditedPdfBytes();
    state.pageEdits = {};
  }
}

/* ==================== MODE SWITCHING ==================== */
function setMode(newMode) {
  state.mode = newMode;
  document.querySelectorAll('.mode-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.mode === newMode);
  });

  // Configure pointer layers
  els.drawCanvas.classList.toggle('drawing-active', newMode === 'pencil');
  els.objectLayer.classList.toggle('passthrough', newMode === 'pencil' || newMode === 'crop');
  els.cropLayer.classList.toggle('hidden', newMode !== 'crop');

  if (newMode === 'crop') {
    initDefaultCropBox();
  }
}

document.querySelectorAll('.mode-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    if (!state.pdfJsDoc && btn.dataset.mode !== 'select') {
      showToast('Please open a PDF or create one first.');
      return;
    }
    setMode(btn.dataset.mode);
  });
});

/* ==================== FREEHAND PENCIL & HIGHLIGHTER ==================== */
let isDrawing = false;
let currentStroke = null;

els.drawCanvas.addEventListener('pointerdown', (e) => {
  if (state.mode !== 'pencil' || !state.pdfJsDoc) return;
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
  if (!isDrawing || !currentStroke) return;
  const rect = els.drawCanvas.getBoundingClientRect();
  const x = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const y = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
  currentStroke.points.push({ x, y });
  redrawStrokes();
});

window.addEventListener('pointerup', () => {
  isDrawing = false;
  currentStroke = null;
});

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

/* ==================== PLACED OBJECTS: TEXT (EN/বাংলা), SYMBOLS, SIGNATURES ==================== */
els.objectLayer.addEventListener('click', (e) => {
  if (!state.pdfJsDoc) return;
  if (e.target !== els.objectLayer) return;

  const rect = els.objectLayer.getBoundingClientRect();
  const xNorm = (e.clientX - rect.left) / rect.width;
  const yNorm = (e.clientY - rect.top) / rect.height;

  if (state.mode === 'text') {
    addTextBoxObject(xNorm, yNorm, '');
    setMode('select');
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
  const rect = els.objectLayer.getBoundingClientRect();
  const fontSizePx = Number(els.textSizeInput.value) || 20;

  const obj = {
    id: uid(),
    type: 'text',
    xNorm: Math.min(0.85, Math.max(0.02, xNorm)),
    yNorm: Math.min(0.88, Math.max(0.02, yNorm)),
    text: initialText,
    fontFamily: els.textFontSelect.value,
    fontSizeNorm: fontSizePx / rect.height,
    color: state.activeColor,
    bold: state.textBold,
    italic: state.textItalic,
    bgFill: state.textBg
  };

  ensurePageEditSlot(state.currentPage).objects.push(obj);
  renderPlacedObjects(obj.id, true);
}

function addSymbolObject(xNorm = 0.3, yNorm = 0.3) {
  if (!state.pdfJsDoc) return;
  const rect = els.objectLayer.getBoundingClientRect();
  const sym = els.customSymbolInput.value || state.activeSymbol || '✓';
  const sizePx = Number(els.symbolSizeInput.value) || 32;

  const obj = {
    id: uid(),
    type: 'symbol',
    xNorm: Math.max(0.01, xNorm - 0.02),
    yNorm: Math.max(0.01, yNorm - 0.02),
    symbol: sym,
    sizeNorm: sizePx / rect.height,
    color: state.activeColor
  };

  ensurePageEditSlot(state.currentPage).objects.push(obj);
  renderPlacedObjects(obj.id);
}

function addSignatureObject(dataUrl) {
  if (!state.pdfJsDoc) return;
  const obj = {
    id: uid(),
    type: 'signature',
    xNorm: 0.32,
    yNorm: 0.68,
    wNorm: 0.28,
    hNorm: 0.11,
    dataUrl
  };
  ensurePageEditSlot(state.currentPage).objects.push(obj);
  setMode('select');
  renderPlacedObjects(obj.id);
  showToast('Signature added! Drag to position or resize from corner.');
}

function syncDomTextObjectsToState() {
  const edits = state.pageEdits[state.currentPage];
  if (!edits) return;
  document.querySelectorAll('.placed-text-content').forEach((el) => {
    const id = el.dataset.objId;
    const found = edits.objects.find((o) => o.id === id);
    if (found) {
      found.text = el.innerText;
    }
  });
}

function selectObject(id) {
  state.selectedObjectId = id;
  document.querySelectorAll('.placed-obj').forEach((el) => {
    el.classList.toggle('selected', el.dataset.id === id);
  });
}

function renderPlacedObjects(focusId = null, focusEditable = false) {
  syncDomTextObjectsToState();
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

    // Delete button
    const delBtn = document.createElement('button');
    delBtn.className = 'obj-delete-btn';
    delBtn.textContent = '✕';
    delBtn.title = 'Delete';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      edits.objects = edits.objects.filter((o) => o.id !== obj.id);
      renderPlacedObjects();
    });
    wrap.appendChild(delBtn);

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
      content.style.fontSize = Math.round(obj.fontSizeNorm * layerH) + 'px';
      content.style.color = obj.color;
      content.style.fontWeight = obj.bold ? '700' : '400';
      content.style.fontStyle = obj.italic ? 'italic' : 'normal';
      content.style.backgroundColor = obj.bgFill ? '#ffffff' : 'transparent';

      content.addEventListener('focus', () => {
        selectObject(obj.id);
        state.lastFocusedTextEl = content;
      });
      content.addEventListener('input', () => {
        obj.text = content.innerText;
      });

      wrap.appendChild(content);
      makeDraggable(wrap, obj, dragBar);

      if (focusId === obj.id && focusEditable) {
        setTimeout(() => {
          content.focus();
          document.execCommand('selectAll', false, null);
        }, 20);
      }
    } else if (obj.type === 'symbol') {
      const symEl = document.createElement('div');
      symEl.className = 'placed-symbol-content';
      symEl.textContent = obj.symbol;
      symEl.style.fontSize = Math.round(obj.sizeNorm * layerH) + 'px';
      symEl.style.color = obj.color;
      wrap.appendChild(symEl);
      makeDraggable(wrap, obj, wrap);
    } else if (obj.type === 'signature') {
      wrap.style.width = obj.wNorm * layerW + 'px';
      wrap.style.height = obj.hNorm * layerH + 'px';

      const img = document.createElement('img');
      img.className = 'placed-sig-img';
      img.src = obj.dataUrl;
      wrap.appendChild(img);

      const resizeHandle = document.createElement('div');
      resizeHandle.className = 'obj-resize-handle';
      wrap.appendChild(resizeHandle);

      makeDraggable(wrap, obj, wrap);
      makeResizable(wrap, obj, resizeHandle);
    }

    wrap.addEventListener('pointerdown', () => selectObject(obj.id));
    els.objectLayer.appendChild(wrap);
  });
}

function makeDraggable(containerEl, obj, handleEl) {
  let dragging = false;
  let startX = 0;
  let startY = 0;
  let origLeft = 0;
  let origTop = 0;

  handleEl.addEventListener('pointerdown', (e) => {
    if (e.target.classList.contains('obj-delete-btn') || e.target.classList.contains('obj-resize-handle')) {
      return;
    }
    dragging = true;
    startX = e.clientX;
    startY = e.clientY;
    origLeft = parseFloat(containerEl.style.left) || 0;
    origTop = parseFloat(containerEl.style.top) || 0;
    e.stopPropagation();
  });

  window.addEventListener('pointermove', (e) => {
    if (!dragging) return;
    const layerW = els.objectLayer.clientWidth;
    const layerH = els.objectLayer.clientHeight;
    const nx = Math.max(0, Math.min(layerW - 30, origLeft + (e.clientX - startX)));
    const ny = Math.max(0, Math.min(layerH - 20, origTop + (e.clientY - startY)));
    containerEl.style.left = nx + 'px';
    containerEl.style.top = ny + 'px';
    obj.xNorm = nx / layerW;
    obj.yNorm = ny / layerH;
  });

  window.addEventListener('pointerup', () => {
    dragging = false;
  });
}

function makeResizable(containerEl, obj, handleEl) {
  let resizing = false;
  let startX = 0;
  let startY = 0;
  let origW = 0;
  let origH = 0;

  handleEl.addEventListener('pointerdown', (e) => {
    resizing = true;
    startX = e.clientX;
    startY = e.clientY;
    origW = parseFloat(containerEl.style.width) || 120;
    origH = parseFloat(containerEl.style.height) || 60;
    e.stopPropagation();
  });

  window.addEventListener('pointermove', (e) => {
    if (!resizing) return;
    const layerW = els.objectLayer.clientWidth;
    const layerH = els.objectLayer.clientHeight;
    const nw = Math.max(40, origW + (e.clientX - startX));
    const nh = Math.max(24, origH + (e.clientY - startY));
    containerEl.style.width = nw + 'px';
    containerEl.style.height = nh + 'px';
    obj.wNorm = nw / layerW;
    obj.hNorm = nh / layerH;
  });

  window.addEventListener('pointerup', () => {
    resizing = false;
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

// Allow dragging a fresh crop marquee on cropLayer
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
    await commitAnnotationsIfAny();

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
    setMode('select');
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(`Page ${state.currentPage} cropped!`);
  } catch (err) {
    console.error(err);
    showToast('Crop failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});

document.getElementById('btnCancelCrop').addEventListener('click', () => setMode('select'));

async function rotatePages(deltaAngle, allPages = false) {
  if (!state.pdfBytes) {
    showToast('Open a PDF first to rotate.');
    return;
  }
  try {
    setLoading(true, 'Rotating PDF...');
    await commitAnnotationsIfAny();

    const pdfDoc = await PDFDocument.load(state.pdfBytes);
    const pages = pdfDoc.getPages();

    if (allPages) {
      pages.forEach((p) => {
        const cur = p.getRotation().angle;
        p.setRotation(degrees((cur + deltaAngle + 360) % 360));
      });
    } else {
      const p = pages[state.currentPage - 1];
      const cur = p.getRotation().angle;
      p.setRotation(degrees((cur + deltaAngle + 360) % 360));
    }

    const saved = await pdfDoc.save();
    await loadPdfFromBytes(saved, state.fileName, false);
    showToast(allPages ? 'All pages rotated!' : `Page ${state.currentPage} rotated!`);
  } catch (err) {
    showToast('Rotate error: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnRotateLeft').addEventListener('click', () => rotatePages(-90, false));
document.getElementById('btnRotateRight').addEventListener('click', () => rotatePages(90, false));
document.getElementById('btnRotateAllRight').addEventListener('click', () => rotatePages(90, true));

/* ==================== ORGANIZE & REMOVE PAGES ==================== */
async function removeSinglePage(pageNumber1Based) {
  if (!state.pdfBytes) return;
  if (state.totalPages <= 1) {
    showToast('Cannot delete the only page in the PDF.');
    return;
  }
  try {
    setLoading(true, `Removing page ${pageNumber1Based}...`);
    await commitAnnotationsIfAny();
    const pdfDoc = await PDFDocument.load(state.pdfBytes);
    pdfDoc.removePage(pageNumber1Based - 1);
    const saved = await pdfDoc.save();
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

// Organize Modal
document.getElementById('btnOpenOrganize').addEventListener('click', async () => {
  if (!state.pdfJsDoc) {
    showToast('Please open a PDF first to organize pages.');
    return;
  }
  await commitAnnotationsIfAny();
  await loadPdfFromBytes(state.pdfBytes, state.fileName, false);

  state.organizePages = [];
  for (let i = 0; i < state.totalPages; i++) {
    state.organizePages.push({ origIndex: i, extraRotation: 0 });
  }
  await renderOrganizeGrid();
  openModal('organizeModal');
});

async function renderOrganizeGrid() {
  const grid = document.getElementById('organizeGrid');
  grid.innerHTML = '';

  for (let idx = 0; idx < state.organizePages.length; idx++) {
    const item = state.organizePages[idx];
    const page = await state.pdfJsDoc.getPage(item.origIndex + 1);
    const vp = page.getViewport({ scale: 0.25 });

    const card = document.createElement('div');
    card.className = 'org-card';

    const c = document.createElement('canvas');
    c.width = vp.width;
    c.height = vp.height;
    c.style.transform = `rotate(${item.extraRotation}deg)`;
    await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;

    const label = document.createElement('div');
    label.style.fontSize = '12px';
    label.textContent = `Page ${idx + 1} (orig #${item.origIndex + 1})`;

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

    const btnRot = document.createElement('button');
    btnRot.className = 'mini-btn';
    btnRot.textContent = '⟳';
    btnRot.onclick = () => {
      item.extraRotation = (item.extraRotation + 90) % 360;
      renderOrganizeGrid();
    };

    const btnDel = document.createElement('button');
    btnDel.className = 'mini-btn';
    btnDel.style.color = '#f87171';
    btnDel.textContent = '🗑';
    btnDel.onclick = () => {
      if (state.organizePages.length <= 1) {
        showToast('At least one page must remain.');
        return;
      }
      state.organizePages.splice(idx, 1);
      renderOrganizeGrid();
    };

    ctrls.append(btnLeft, btnRot, btnDel, btnRight);
    card.append(c, label, ctrls);
    grid.appendChild(card);
  }
}

document.getElementById('btnApplyOrganize').addEventListener('click', async () => {
  try {
    setLoading(true, 'Rebuilding organized PDF...');
    const srcDoc = await PDFDocument.load(state.pdfBytes);
    const outDoc = await PDFDocument.create();

    const indices = state.organizePages.map((p) => p.origIndex);
    const copiedPages = await outDoc.copyPages(srcDoc, indices);

    copiedPages.forEach((p, idx) => {
      const extra = state.organizePages[idx].extraRotation;
      if (extra !== 0) {
        p.setRotation(degrees((p.getRotation().angle + extra) % 360));
      }
      outDoc.addPage(p);
    });

    const saved = await outDoc.save();
    closeModal('organizeModal');
    state.currentPage = 1;
    await loadPdfFromBytes(saved, state.fileName, true);
    showToast('Pages reorganized!');
  } catch (err) {
    showToast('Organize error: ' + err.message);
  } finally {
    setLoading(false);
  }
});

/* ==================== MERGE PDFs ==================== */
document.getElementById('btnOpenMerge').addEventListener('click', () => {
  renderMergeList();
  openModal('mergeModal');
});

document.getElementById('mergeFilesInput').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files || []);
  for (const f of files) {
    const buf = await f.arrayBuffer();
    state.mergeQueue.push({ name: f.name, bytes: new Uint8Array(buf) });
  }
  e.target.value = '';
  renderMergeList();
});

function renderMergeList() {
  const ul = document.getElementById('mergeFileList');
  ul.innerHTML = '';
  state.mergeQueue.forEach((item, idx) => {
    const li = document.createElement('li');
    li.className = 'file-order-item';
    li.innerHTML = `<span>${idx + 1}. ${item.name}</span>`;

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
    rm.className = 'mini-btn';
    rm.textContent = '✕';
    rm.onclick = () => {
      state.mergeQueue.splice(idx, 1);
      renderMergeList();
    };

    acts.append(up, dn, rm);
    li.appendChild(acts);
    ul.appendChild(li);
  });
}

async function performMerge(openInEditor = true) {
  const includeCurrent = document.getElementById('mergeIncludeCurrent').checked && state.pdfBytes;
  const totalSources = (includeCurrent ? 1 : 0) + state.mergeQueue.length;
  if (totalSources < 2) {
    showToast('Add at least 2 PDFs to merge.');
    return;
  }

  try {
    setLoading(true, 'Merging PDF documents...');
    const mergedPdf = await PDFDocument.create();

    if (includeCurrent) {
      const currentEdited = await buildEditedPdfBytes();
      const curDoc = await PDFDocument.load(currentEdited);
      const copied = await mergedPdf.copyPages(curDoc, curDoc.getPageIndices());
      copied.forEach((p) => mergedPdf.addPage(p));
    }

    for (const item of state.mergeQueue) {
      const doc = await PDFDocument.load(item.bytes);
      const copied = await mergedPdf.copyPages(doc, doc.getPageIndices());
      copied.forEach((p) => mergedPdf.addPage(p));
    }

    const mergedBytes = await mergedPdf.save();
    closeModal('mergeModal');
    state.mergeQueue = [];

    if (openInEditor) {
      await loadPdfFromBytes(mergedBytes, 'merged-document.pdf', true);
      showToast('PDFs merged and loaded in editor!');
    } else {
      downloadBlob(new Blob([mergedBytes], { type: 'application/pdf' }), 'merged-document.pdf');
      showToast('Merged PDF downloaded!');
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

/* ==================== JPEG, JPG, PNG TO PDF ==================== */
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
    state.imageQueue.push({ name: f.name, dataUrl, type: f.type });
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

function renderImgQueue() {
  const ul = document.getElementById('imgFileList');
  ul.innerHTML = '';
  state.imageQueue.forEach((img, idx) => {
    const li = document.createElement('li');
    li.className = 'file-order-item';
    li.innerHTML = `<span>${idx + 1}. ${img.name}</span>`;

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
    rm.className = 'mini-btn';
    rm.textContent = '✕';
    rm.onclick = () => {
      state.imageQueue.splice(idx, 1);
      renderImgQueue();
    };

    acts.append(up, rm);
    li.appendChild(acts);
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
      // Normalize image via HTML Image + Canvas so progressive JPEGs or RGBA PNGs always embed cleanly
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
    console.error(err);
    showToast('Image conversion failed: ' + err.message);
  } finally {
    setLoading(false);
  }
}

document.getElementById('btnImgOpen').addEventListener('click', () => convertImagesToPdf(true));
document.getElementById('btnImgDownload').addEventListener('click', () => convertImagesToPdf(false));

/* ==================== PDF TO WORD (.DOCX) ==================== */
document.getElementById('btnPdfToWord').addEventListener('click', async () => {
  if (!state.pdfBytes) {
    showToast('Open a PDF file first to convert to Word.');
    return;
  }

  try {
    setLoading(true, 'Extracting text & building Word (.docx) file...');
    // First bake any user text/annotations so we extract from latest PDF
    const latestBytes = await buildEditedPdfBytes();
    const tempDoc = await pdfjsLib.getDocument({ data: new Uint8Array(latestBytes) }).promise;

    const extractedPages = [];
    for (let p = 1; p <= tempDoc.numPages; p++) {
      const page = await tempDoc.getPage(p);
      const content = await page.getTextContent();

      // Group text items into horizontal lines by Y position
      const lineBuckets = [];
      for (const item of content.items) {
        if (!item.str) continue;
        const x = item.transform[4];
        const y = item.transform[5];
        const fontSize = Math.abs(item.transform[0]) || 12;

        let bucket = lineBuckets.find((b) => Math.abs(b.y - y) < 4.5);
        if (!bucket) {
          bucket = { y, fontSize, items: [] };
          lineBuckets.push(bucket);
        }
        bucket.items.push({ x, str: item.str });
      }

      // Sort top-to-bottom (descending Y), and items left-to-right (ascending X)
      lineBuckets.sort((a, b) => b.y - a.y);
      const lines = lineBuckets.map((b) => {
        b.items.sort((i1, i2) => i1.x - i2.x);
        return {
          text: b.items.map((i) => i.str).join(' '),
          fontSize: b.fontSize
        };
      });

      // Also include user-added Bengali/English text boxes if they were raster-baked
      const userTexts = (state.pageEdits[p]?.objects || [])
        .filter((o) => o.type === 'text' && o.text && o.text.trim())
        .map((o) => ({ text: o.text.trim(), fontSize: 13 }));

      let snapshotDataUrl = null;
      if (lines.length === 0 && userTexts.length === 0) {
        // Scanned / image-based PDF page -> render high-res snapshot for Word
        const vp = page.getViewport({ scale: 1.5 });
        const c = document.createElement('canvas');
        c.width = vp.width;
        c.height = vp.height;
        await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
        snapshotDataUrl = c.toDataURL('image/jpeg', 0.88);
      }

      extractedPages.push({
        pageNum: p,
        lines: [...lines, ...userTexts],
        snapshotDataUrl
      });
    }

    const baseName = state.fileName.replace(/\.pdf$/i, '') || 'converted';

    if (window.docx) {
      const { Document, Packer, Paragraph, TextRun, PageBreak, ImageRun } = window.docx;
      const children = [];

      for (let i = 0; i < extractedPages.length; i++) {
        const pg = extractedPages[i];
        if (pg.lines.length > 0) {
          pg.lines.forEach((ln) => {
            children.push(
              new Paragraph({
                spacing: { after: 140 },
                children: [
                  new TextRun({
                    text: ln.text,
                    size: Math.max(18, Math.min(48, Math.round(ln.fontSize * 2))),
                    font: 'Nirmala UI' // Native Windows/Office Bengali + English font
                  })
                ]
              })
            );
          });
        } else if (pg.snapshotDataUrl) {
          const resp = await fetch(pg.snapshotDataUrl);
          const arrBuf = await resp.arrayBuffer();
          children.push(
            new Paragraph({
              children: [
                new ImageRun({
                  data: arrBuf,
                  transformation: { width: 540, height: 740 }
                })
              ]
            })
          );
        }

        if (i < extractedPages.length - 1) {
          children.push(new Paragraph({ children: [new PageBreak()] }));
        }
      }

      const wordDoc = new Document({
        sections: [{ properties: {}, children }]
      });

      const blob = await Packer.toBlob(wordDoc);
      downloadBlob(blob, `${baseName}.docx`);
      showToast('Converted to Microsoft Word (.docx)!');
    } else {
      // Fallback UTF-8 Word-compatible .doc
      let html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta charset="utf-8"><style>body{font-family:'Nirmala UI','Noto Sans Bengali',Calibri,sans-serif;}</style></head><body>`;
      extractedPages.forEach((pg, idx) => {
        pg.lines.forEach((ln) => {
          html += `<p>${ln.text.replace(/</g, '&lt;')}</p>`;
        });
        if (pg.snapshotDataUrl) {
          html += `<p><img src="${pg.snapshotDataUrl}" width="540" /></p>`;
        }
        if (idx < extractedPages.length - 1) {
          html += `<br clear="all" style="page-break-before:always" />`;
        }
      });
      html += `</body></html>`;
      downloadBlob(new Blob(['\ufeff', html], { type: 'application/msword' }), `${baseName}.doc`);
      showToast('Converted to Word (.doc)!');
    }
  } catch (err) {
    console.error(err);
    showToast('PDF to Word failed: ' + err.message);
  } finally {
    setLoading(false);
  }
});

/* ==================== SIGNATURE (PICTURE UPLOAD & DRAW PAD) ==================== */
const sigUploadCanvas = document.getElementById('sigUploadPreviewCanvas');
const sigPadCanvas = document.getElementById('sigPadCanvas');
const sigRemoveBgCheckbox = document.getElementById('sigRemoveBg');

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

function renderUploadedSignaturePreview() {
  const ctx = sigUploadCanvas.getContext('2d');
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

  if (sigRemoveBgCheckbox.checked) {
    const imgData = ctx.getImageData(0, 0, sigUploadCanvas.width, sigUploadCanvas.height);
    const d = imgData.data;
    for (let i = 0; i < d.length; i += 4) {
      const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      if (lum > 225) {
        d[i + 3] = 0; // Transparent white background
      } else if (lum > 185) {
        d[i + 3] = Math.round(((225 - lum) / 40) * d[i + 3]); // Smooth anti-aliased edge
      }
    }
    ctx.putImageData(imgData, 0, 0);
  }
}

// Draw Signature Pad
let sigDrawing = false;
let sigHasStrokes = false;
const sigPadCtx = sigPadCanvas.getContext('2d');

sigPadCanvas.addEventListener('pointerdown', (e) => {
  sigDrawing = true;
  sigHasStrokes = true;
  const r = sigPadCanvas.getBoundingClientRect();
  sigPadCtx.strokeStyle = document.getElementById('sigInkColor').value;
  sigPadCtx.lineWidth = 2.6;
  sigPadCtx.lineCap = 'round';
  sigPadCtx.lineJoin = 'round';
  sigPadCtx.beginPath();
  sigPadCtx.moveTo(e.clientX - r.left, e.clientY - r.top);
});

sigPadCanvas.addEventListener('pointermove', (e) => {
  if (!sigDrawing) return;
  const r = sigPadCanvas.getBoundingClientRect();
  sigPadCtx.lineTo(e.clientX - r.left, e.clientY - r.top);
  sigPadCtx.stroke();
});

window.addEventListener('pointerup', () => {
  sigDrawing = false;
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
    addSignatureObject(sigUploadCanvas.toDataURL('image/png'));
    closeModal('signModal');
  } else {
    if (!sigHasStrokes) {
      showToast('Please draw your signature on the pad first.');
      return;
    }
    addSignatureObject(sigPadCanvas.toDataURL('image/png'));
    closeModal('signModal');
  }
});

/* ==================== INSPECTOR CONTROLS & BENGALI HELPER ==================== */
function updateSelectedObjectStyle() {
  const edits = state.pageEdits[state.currentPage];
  if (!edits || !state.selectedObjectId) return;
  const obj = edits.objects.find((o) => o.id === state.selectedObjectId);
  if (!obj) return;

  const layerH = els.objectLayer.clientHeight || 800;
  if (obj.type === 'text') {
    obj.color = state.activeColor;
    obj.fontFamily = els.textFontSelect.value;
    obj.fontSizeNorm = (Number(els.textSizeInput.value) || 20) / layerH;
    obj.bold = state.textBold;
    obj.italic = state.textItalic;
    obj.bgFill = state.textBg;
    renderPlacedObjects(obj.id);
  } else if (obj.type === 'symbol') {
    obj.color = state.activeColor;
    obj.symbol = els.customSymbolInput.value || state.activeSymbol;
    obj.sizeNorm = (Number(els.symbolSizeInput.value) || 32) / layerH;
    renderPlacedObjects(obj.id);
  }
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

els.textFontSelect.addEventListener('change', updateSelectedObjectStyle);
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
  addTextBoxObject(0.18, 0.2, 'বাংলা বা English লিখুন');
});

// Quick Bengali Snippets & Digits insertion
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
    setMode('symbol');
  });
  btn.addEventListener('dblclick', () => {
    if (state.pdfJsDoc) addSymbolObject(0.35, 0.35);
  });
});

els.symbolSizeInput.addEventListener('change', updateSelectedObjectStyle);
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
  doc.addPage([595.28, 841.89]); // Standard A4
  const bytes = await doc.save();
  await loadPdfFromBytes(bytes, 'blank-a4.pdf', true);
  showToast('Created blank A4 PDF!');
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

document.getElementById('btnUndoPage').addEventListener('click', () => {
  const edits = state.pageEdits[state.currentPage];
  if (!edits) return;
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
});

document.getElementById('btnClearPage').addEventListener('click', () => {
  if (!state.pdfJsDoc) return;
  state.pageEdits[state.currentPage] = { strokes: [], objects: [] };
  redrawStrokes();
  renderPlacedObjects();
  showToast(`Cleared edits on Page ${state.currentPage}.`);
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
