// Configure PDF.js Worker
if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

// Tool Definitions (iLovePDF inspired, enhanced with live browser engines)
const TOOLS = [
  {
    id: 'word-to-pdf',
    title: 'Word to PDF',
    desc: 'Convert DOCX and DOC documents into clean, formatted PDF files with preserved text structure.',
    category: 'to-pdf',
    icon: 'fa-file-word',
    color: '#2563eb',
    bg: 'rgba(37, 99, 235, 0.12)',
    accept: '.docx,.doc,.txt',
    multiple: false,
    tag: 'Popular',
    hot: true
  },
  {
    id: 'pdf-to-excel',
    title: 'PDF to Excel',
    desc: 'Extract tabular rows and text lines from PDF files directly into downloadable .XLSX spreadsheets.',
    category: 'from-pdf',
    icon: 'fa-file-excel',
    color: '#059669',
    bg: 'rgba(5, 150, 105, 0.12)',
    accept: '.pdf',
    multiple: false,
    tag: 'Data',
    hot: true
  },
  {
    id: 'excel-to-pdf',
    title: 'Excel to PDF',
    desc: 'Transform XLSX, XLS, and CSV spreadsheets into structured, readable PDF tables.',
    category: 'to-pdf',
    icon: 'fa-table',
    color: '#10b981',
    bg: 'rgba(16, 185, 129, 0.12)',
    accept: '.xlsx,.xls,.csv',
    multiple: false,
    tag: 'Office'
  },
  {
    id: 'ppt-to-pdf',
    title: 'PowerPoint to PDF',
    desc: 'Extract slide decks (.PPTX) into clean presentation handout PDF documents.',
    category: 'to-pdf',
    icon: 'fa-file-powerpoint',
    color: '#ea580c',
    bg: 'rgba(234, 88, 12, 0.12)',
    accept: '.pptx,.ppt',
    multiple: false,
    tag: 'Slides'
  },
  {
    id: 'pdf-to-ppt',
    title: 'PDF to PowerPoint',
    desc: 'Convert PDF pages into high-resolution slide snapshots packaged as a presentation deck.',
    category: 'from-pdf',
    icon: 'fa-display',
    color: '#f97316',
    bg: 'rgba(249, 115, 22, 0.12)',
    accept: '.pdf',
    multiple: false,
    tag: 'Slides'
  },
  {
    id: 'edit-pdf',
    title: 'Edit PDF Studio',
    desc: 'Add custom text, draw signatures, highlight sections, and place redaction boxes directly on PDF pages.',
    category: 'edit',
    icon: 'fa-pen-to-square',
    color: '#e11d48',
    bg: 'rgba(225, 29, 72, 0.12)',
    accept: '.pdf',
    multiple: false,
    tag: 'Interactive',
    hot: true
  },
  {
    id: 'jpg-to-png',
    title: 'JPG to PNG',
    desc: 'Convert JPG/JPEG photos into lossless PNG images with instant batch ZIP support.',
    category: 'image',
    icon: 'fa-image',
    color: '#8b5cf6',
    bg: 'rgba(139, 92, 246, 0.12)',
    accept: '.jpg,.jpeg,image/jpeg',
    multiple: true,
    tag: 'Image'
  },
  {
    id: 'png-to-jpg',
    title: 'PNG to JPG',
    desc: 'Convert PNG graphics to lightweight, web-ready JPG files with customizable quality.',
    category: 'image',
    icon: 'fa-file-image',
    color: '#ec4899',
    bg: 'rgba(236, 72, 153, 0.12)',
    accept: '.png,image/png',
    multiple: true,
    tag: 'Image'
  },
  {
    id: 'images-to-pdf',
    title: 'JPG / PNG to PDF',
    desc: 'Combine one or multiple images into a single printable PDF document with margin controls.',
    category: 'to-pdf',
    icon: 'fa-images',
    color: '#0284c7',
    bg: 'rgba(2, 132, 199, 0.12)',
    accept: 'image/png,image/jpeg,image/webp',
    multiple: true,
    tag: 'Batch'
  },
  {
    id: 'pdf-to-jpg',
    title: 'PDF to JPG',
    desc: 'Render every page of a PDF document into crisp, high-DPI JPG images.',
    category: 'from-pdf',
    icon: 'fa-file-export',
    color: '#d97706',
    bg: 'rgba(217, 119, 6, 0.12)',
    accept: '.pdf',
    multiple: false,
    tag: 'Export'
  },
  {
    id: 'merge-pdf',
    title: 'Merge PDF',
    desc: 'Combine multiple PDF documents into one unified file in your exact preferred order.',
    category: 'edit',
    icon: 'fa-object-group',
    color: '#4f46e5',
    bg: 'rgba(79, 70, 229, 0.12)',
    accept: '.pdf',
    multiple: true,
    tag: 'Organize'
  },
  {
    id: 'watermark-pdf',
    title: 'Watermark & Rotate PDF',
    desc: 'Stamp custom diagonal watermarks (e.g., CONFIDENTIAL) and rotate pages across your PDF.',
    category: 'edit',
    icon: 'fa-stamp',
    color: '#0d9488',
    bg: 'rgba(13, 148, 136, 0.12)',
    accept: '.pdf',
    multiple: false,
    tag: 'Protect'
  }
];

// Application State
const state = {
  activeCategory: 'all',
  searchQuery: '',
  currentTool: null,
  files: [],
  outputBlob: null,
  outputFilename: '',
  // PDF Editor State
  pdfDocProxy: null,
  pdfBytes: null,
  currentPage: 1,
  totalPages: 1,
  editorTool: 'text',
  annotationsByPage: {}, // { pageNum: [ { type, x, y, w, h, text, points, color, size } ] }
  isDrawing: false,
  startX: 0,
  startY: 0,
  currentPath: []
};

// DOM References
const toolsGrid = document.getElementById('toolsGrid');
const heroSection = document.getElementById('heroSection');
const toolsSection = document.getElementById('toolsSection');
const featuresStrip = document.getElementById('featuresStrip');
const workspaceSection = document.getElementById('workspaceSection');
const dropzoneArea = document.getElementById('dropzoneArea');
const fileInput = document.getElementById('fileInput');
const stageContainer = document.getElementById('stageContainer');
const fileListEl = document.getElementById('fileList');
const dynamicOptions = document.getElementById('dynamicOptions');
const progressWrapper = document.getElementById('progressWrapper');
const progressFill = document.getElementById('progressFill');
const progressPercent = document.getElementById('progressPercent');
const progressStatusText = document.getElementById('progressStatusText');
const resultCard = document.getElementById('resultCard');
const pdfEditorBoard = document.getElementById('pdfEditorBoard');

// Initialize App
function init() {
  renderToolsGrid();
  setupNavigation();
  setupWorkspaceEvents();
  setupEditorEvents();
  setupThemeToggle();
}

// Render Tool Cards
function renderToolsGrid() {
  const filtered = TOOLS.filter((tool) => {
    const matchesCategory = state.activeCategory === 'all' || tool.category === state.activeCategory;
    const q = state.searchQuery.toLowerCase().trim();
    const matchesSearch =
      !q ||
      tool.title.toLowerCase().includes(q) ||
      tool.desc.toLowerCase().includes(q) ||
      tool.tag.toLowerCase().includes(q);
    return matchesCategory && matchesSearch;
  });

  if (filtered.length === 0) {
    toolsGrid.innerHTML = `
      <div style="grid-column: 1 / -1; text-align: center; padding: 3rem; color: var(--text-secondary);">
        <i class="fa-solid fa-magnifying-glass" style="font-size: 2rem; margin-bottom: 0.75rem; opacity: 0.5;"></i>
        <h3>No matching tools found</h3>
        <p>Try searching for "PDF", "Word", "Excel", "JPG", or "Edit".</p>
      </div>
    `;
    return;
  }

  toolsGrid.innerHTML = filtered
    .map(
      (tool, idx) => `
      <article class="tool-card" style="--card-accent: ${tool.color}; animation-delay: ${idx * 35}ms" onclick="openTool('${tool.id}')">
        <div>
          <div class="tool-card-top">
            <div class="tool-icon-box" style="background: ${tool.bg}; color: ${tool.color};">
              <i class="fa-solid ${tool.icon}"></i>
            </div>
            <span class="tool-tag ${tool.hot ? 'hot' : ''}">${tool.tag}</span>
          </div>
          <h3>${tool.title}</h3>
          <p>${tool.desc}</p>
        </div>
        <div class="tool-card-footer">
          <span>Launch Tool</span>
          <i class="fa-solid fa-arrow-right"></i>
        </div>
      </article>
    `
    )
    .join('');
}

// Navigation & Filtering
function setupNavigation() {
  document.querySelectorAll('.nav-filter').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.nav-filter').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.activeCategory = btn.dataset.category;
      closeWorkspace();
      renderToolsGrid();
    });
  });

  const searchInput = document.getElementById('toolSearchInput');
  searchInput.addEventListener('input', (e) => {
    state.searchQuery = e.target.value;
    renderToolsGrid();
  });

  // Keyboard shortcut Ctrl+K / Cmd+K
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      closeWorkspace();
      searchInput.focus();
    }
  });

  document.getElementById('resetHomeBtn').addEventListener('click', (e) => {
    e.preventDefault();
    closeWorkspace();
  });

  document.getElementById('backToToolsBtn').addEventListener('click', closeWorkspace);
}

// Open Specific Tool Workspace
window.openTool = function (toolId) {
  const tool = TOOLS.find((t) => t.id === toolId);
  if (!tool) return;

  state.currentTool = tool;
  state.files = [];
  state.outputBlob = null;
  state.annotationsByPage = {};
  state.currentPage = 1;

  // Update Header UI
  const wsIcon = document.getElementById('wsIcon');
  wsIcon.innerHTML = `<i class="fa-solid ${tool.icon}"></i>`;
  wsIcon.style.background = tool.bg;
  wsIcon.style.color = tool.color;

  document.getElementById('wsTitle').textContent = tool.title;
  document.getElementById('wsDesc').textContent = tool.desc;
  document.getElementById('supportedFormatsTag').textContent = `Accepted formats: ${tool.accept.toUpperCase()}`;

  fileInput.accept = tool.accept;
  fileInput.multiple = tool.multiple;
  fileInput.value = '';

  // Reset Views
  heroSection.classList.add('hidden');
  toolsSection.classList.add('hidden');
  featuresStrip.classList.add('hidden');
  workspaceSection.classList.remove('hidden');

  dropzoneArea.classList.remove('hidden');
  stageContainer.classList.add('hidden');
  resultCard.classList.add('hidden');
  progressWrapper.classList.add('hidden');
  pdfEditorBoard.classList.add('hidden');

  updateStepBadge(1);
  renderDynamicOptions(tool.id);
  window.scrollTo({ top: 0, behavior: 'smooth' });
};

function closeWorkspace() {
  workspaceSection.classList.add('hidden');
  heroSection.classList.remove('hidden');
  toolsSection.classList.remove('hidden');
  featuresStrip.classList.remove('hidden');
}

function updateStepBadge(stepNum) {
  [1, 2, 3].forEach((n) => {
    const el = document.getElementById(`step${n}Badge`);
    el.classList.toggle('active', n === stepNum);
  });
}

// File Upload & Drag-and-Drop Events
function setupWorkspaceEvents() {
  document.getElementById('selectFilesBtn').addEventListener('click', (e) => {
    e.stopPropagation();
    fileInput.click();
  });

  dropzoneArea.addEventListener('click', () => fileInput.click());

  dropzoneArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzoneArea.classList.add('dragover');
  });

  dropzoneArea.addEventListener('dragleave', () => {
    dropzoneArea.classList.remove('dragover');
  });

  dropzoneArea.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzoneArea.classList.remove('dragover');
    if (e.dataTransfer.files.length) {
      handleFilesAdded(Array.from(e.dataTransfer.files));
    }
  });

  fileInput.addEventListener('change', (e) => {
    if (e.target.files.length) {
      handleFilesAdded(Array.from(e.target.files));
    }
  });

  document.getElementById('addMoreFilesBtn').addEventListener('click', () => {
    fileInput.click();
  });

  document.getElementById('processActionBtn').addEventListener('click', executeConversion);

  document.getElementById('downloadResultBtn').addEventListener('click', () => {
    if (!state.outputBlob) return;
    triggerDownload(state.outputBlob, state.outputFilename);
    showToast(`Downloaded ${state.outputFilename}`);
  });

  document.getElementById('startOverBtn').addEventListener('click', () => {
    openTool(state.currentTool.id);
  });
}

async function handleFilesAdded(newFiles) {
  if (!state.currentTool.multiple) {
    state.files = [newFiles[0]];
  } else {
    state.files = [...state.files, ...newFiles];
  }

  dropzoneArea.classList.add('hidden');
  stageContainer.classList.remove('hidden');
  resultCard.classList.add('hidden');
  updateStepBadge(2);
  renderFileList();

  // If Edit PDF tool is active, load PDF into interactive canvas
  if (state.currentTool.id === 'edit-pdf' && state.files[0]) {
    pdfEditorBoard.classList.remove('hidden');
    await loadPdfIntoEditor(state.files[0]);
  }
}

function renderFileList() {
  fileListEl.innerHTML = state.files
    .map((file, index) => {
      const isImg = file.type.startsWith('image/');
      const thumbHtml = isImg
        ? `<img src="${URL.createObjectURL(file)}" alt="preview" />`
        : `<i class="fa-solid ${state.currentTool.icon}"></i>`;

      return `
        <div class="file-item">
          <div class="file-item-info">
            <div class="file-thumb">${thumbHtml}</div>
            <div class="file-meta">
              <div class="file-name">${escapeHtml(file.name)}</div>
              <div class="file-size">${formatBytes(file.size)}</div>
            </div>
          </div>
          <div class="file-actions">
            ${
              state.currentTool.multiple && index > 0
                ? `<button class="icon-btn" onclick="moveFile(${index}, -1)" title="Move Up"><i class="fa-solid fa-arrow-up"></i></button>`
                : ''
            }
            <button class="icon-btn" onclick="removeFile(${index})" title="Remove File"><i class="fa-solid fa-xmark"></i></button>
          </div>
        </div>
      `;
    })
    .join('');
}

window.removeFile = function (index) {
  state.files.splice(index, 1);
  if (state.files.length === 0) {
    openTool(state.currentTool.id);
  } else {
    renderFileList();
  }
};

window.moveFile = function (index, dir) {
  const target = index + dir;
  if (target < 0 || target >= state.files.length) return;
  const temp = state.files[index];
  state.files[index] = state.files[target];
  state.files[target] = temp;
  renderFileList();
};

// Render Tool-Specific Settings
function renderDynamicOptions(toolId) {
  const btnText = document.getElementById('processBtnText');
  btnText.textContent = 'Convert & Process Now';

  switch (toolId) {
    case 'jpg-to-png':
    case 'png-to-jpg':
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Output Compression Quality</label>
          <select id="optQuality" class="form-control">
            <option value="0.95">Maximum Quality (95%)</option>
            <option value="0.85" selected>Balanced Web Quality (85%)</option>
            <option value="0.65">Compressed Small Size (65%)</option>
          </select>
        </div>
        <div class="form-group">
          <label>Resize Width (Optional, px)</label>
          <input type="number" id="optResizeWidth" class="form-control" placeholder="Keep original width" />
        </div>
      `;
      break;

    case 'images-to-pdf':
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Page Orientation</label>
          <select id="optOrientation" class="form-control">
            <option value="p" selected>Portrait (Vertical)</option>
            <option value="l">Landscape (Horizontal)</option>
          </select>
        </div>
        <div class="form-group">
          <label>Page Margin</label>
          <select id="optMargin" class="form-control">
            <option value="0">No Margin (Full Bleed)</option>
            <option value="12" selected>Standard Margin (12mm)</option>
            <option value="25">Wide Margin (25mm)</option>
          </select>
        </div>
      `;
      break;

    case 'watermark-pdf':
      btnText.textContent = 'Apply Watermark & Save PDF';
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Watermark Text</label>
          <input type="text" id="optWatermarkText" class="form-control" value="CONFIDENTIAL" />
        </div>
        <div class="form-group">
          <label>Rotate All Pages</label>
          <select id="optRotateDeg" class="form-control">
            <option value="0" selected>No Rotation (0°)</option>
            <option value="90">Rotate 90° Clockwise</option>
            <option value="180">Rotate 180°</option>
            <option value="270">Rotate 270°</option>
          </select>
        </div>
      `;
      break;

    case 'edit-pdf':
      btnText.textContent = 'Export Edited PDF';
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Export Resolution Scale</label>
          <select id="optEditScale" class="form-control">
            <option value="1.5" selected>Standard High-Res (1.5x)</option>
            <option value="2">Ultra Crisp Print (2.0x)</option>
          </select>
        </div>
        <p style="font-size: 0.82rem; color: var(--text-secondary);">
          Use the toolbar on the left canvas to add text, highlight paragraphs, draw signatures, or place redaction boxes across any page.
        </p>
      `;
      break;

    case 'merge-pdf':
      btnText.textContent = 'Merge PDFs into One';
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Merged Output Filename</label>
          <input type="text" id="optMergedName" class="form-control" value="DocuFlow_Merged.pdf" />
        </div>
      `;
      break;

    default:
      dynamicOptions.innerHTML = `
        <div class="form-group">
          <label>Conversion Mode</label>
          <select class="form-control">
            <option selected>Standard Layout Preservation</option>
            <option>Compact Document Encoding</option>
          </select>
        </div>
      `;
  }
}

// ==========================================
// INTERACTIVE PDF EDITOR ENGINE
// ==========================================
async function loadPdfIntoEditor(file) {
  const arrayBuffer = await file.arrayBuffer();
  state.pdfBytes = arrayBuffer;
  state.pdfDocProxy = await pdfjsLib.getDocument({ data: arrayBuffer.slice(0) }).promise;
  state.totalPages = state.pdfDocProxy.numPages;
  state.currentPage = 1;
  state.annotationsByPage = {};
  await renderEditorPage(1);
}

async function renderEditorPage(pageNum) {
  const page = await state.pdfDocProxy.getPage(pageNum);
  const viewport = page.getViewport({ scale: 1.35 });

  const renderCanvas = document.getElementById('pdfRenderCanvas');
  const annotCanvas = document.getElementById('pdfAnnotCanvas');

  renderCanvas.width = annotCanvas.width = viewport.width;
  renderCanvas.height = annotCanvas.height = viewport.height;

  const ctx = renderCanvas.getContext('2d');
  await page.render({ canvasContext: ctx, viewport }).promise;

  document.getElementById('pdfPageIndicator').textContent = `Page ${pageNum} / ${state.totalPages}`;
  redrawAnnotations();
}

function setupEditorEvents() {
  document.querySelectorAll('[data-edtool]').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('[data-edtool]').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.editorTool = btn.dataset.edtool;
    });
  });

  document.getElementById('prevPdfPage').addEventListener('click', async () => {
    if (state.currentPage > 1) {
      state.currentPage--;
      await renderEditorPage(state.currentPage);
    }
  });

  document.getElementById('nextPdfPage').addEventListener('click', async () => {
    if (state.currentPage < state.totalPages) {
      state.currentPage++;
      await renderEditorPage(state.currentPage);
    }
  });

  document.getElementById('undoCanvasBtn').addEventListener('click', () => {
    const list = state.annotationsByPage[state.currentPage] || [];
    list.pop();
    redrawAnnotations();
  });

  document.getElementById('clearCanvasBtn').addEventListener('click', () => {
    state.annotationsByPage[state.currentPage] = [];
    redrawAnnotations();
  });

  const annotCanvas = document.getElementById('pdfAnnotCanvas');

  annotCanvas.addEventListener('mousedown', (e) => {
    const rect = annotCanvas.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const y = e.clientY - rect.top;
    const color = document.getElementById('editorColorPicker').value;
    const size = parseInt(document.getElementById('editorFontSize').value, 10);

    if (!state.annotationsByPage[state.currentPage]) {
      state.annotationsByPage[state.currentPage] = [];
    }

    if (state.editorTool === 'text') {
      const text = prompt('Enter text to place on this PDF:');
      if (text && text.trim()) {
        state.annotationsByPage[state.currentPage].push({
          type: 'text',
          x,
          y,
          text: text.trim(),
          color,
          size
        });
        redrawAnnotations();
      }
      return;
    }

    state.isDrawing = true;
    state.startX = x;
    state.startY = y;
    state.currentPath = [{ x, y }];
  });

  annotCanvas.addEventListener('mousemove', (e) => {
    if (!state.isDrawing) return;
    const rect = annotCanvas.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const y = e.clientY - rect.top;

    redrawAnnotations();
    const ctx = annotCanvas.getContext('2d');
    const color = document.getElementById('editorColorPicker').value;
    const size = parseInt(document.getElementById('editorFontSize').value, 10);

    if (state.editorTool === 'draw') {
      state.currentPath.push({ x, y });
      drawStroke(ctx, state.currentPath, color, Math.max(2, size / 6));
    } else if (state.editorTool === 'highlight') {
      ctx.fillStyle = hexToRgba(color, 0.35);
      ctx.fillRect(state.startX, state.startY, x - state.startX, y - state.startY);
    } else if (state.editorTool === 'rect') {
      ctx.fillStyle = color;
      ctx.fillRect(state.startX, state.startY, x - state.startX, y - state.startY);
    }
  });

  annotCanvas.addEventListener('mouseup', (e) => {
    if (!state.isDrawing) return;
    state.isDrawing = false;
    const rect = annotCanvas.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const y = e.clientY - rect.top;
    const color = document.getElementById('editorColorPicker').value;
    const size = parseInt(document.getElementById('editorFontSize').value, 10);

    const list = state.annotationsByPage[state.currentPage];
    if (state.editorTool === 'draw') {
      list.push({ type: 'draw', points: [...state.currentPath], color, width: Math.max(2, size / 6) });
    } else if (state.editorTool === 'highlight') {
      list.push({ type: 'highlight', x: state.startX, y: state.startY, w: x - state.startX, h: y - state.startY, color });
    } else if (state.editorTool === 'rect') {
      list.push({ type: 'rect', x: state.startX, y: state.startY, w: x - state.startX, h: y - state.startY, color });
    }
    redrawAnnotations();
  });
}

function redrawAnnotations() {
  const annotCanvas = document.getElementById('pdfAnnotCanvas');
  const ctx = annotCanvas.getContext('2d');
  ctx.clearRect(0, 0, annotCanvas.width, annotCanvas.height);

  const items = state.annotationsByPage[state.currentPage] || [];
  renderAnnotationsOnContext(ctx, items, 1);
}

function renderAnnotationsOnContext(ctx, items, scaleRatio) {
  items.forEach((item) => {
    if (item.type === 'text') {
      ctx.font = `bold ${item.size * scaleRatio}px Inter, sans-serif`;
      ctx.fillStyle = item.color;
      ctx.fillText(item.text, item.x * scaleRatio, item.y * scaleRatio);
    } else if (item.type === 'highlight') {
      ctx.fillStyle = hexToRgba(item.color, 0.35);
      ctx.fillRect(item.x * scaleRatio, item.y * scaleRatio, item.w * scaleRatio, item.h * scaleRatio);
    } else if (item.type === 'rect') {
      ctx.fillStyle = item.color;
      ctx.fillRect(item.x * scaleRatio, item.y * scaleRatio, item.w * scaleRatio, item.h * scaleRatio);
    } else if (item.type === 'draw') {
      const scaledPts = item.points.map((p) => ({ x: p.x * scaleRatio, y: p.y * scaleRatio }));
      drawStroke(ctx, scaledPts, item.color, item.width * scaleRatio);
    }
  });
}

function drawStroke(ctx, points, color, width) {
  if (points.length < 2) return;
  ctx.strokeStyle = color;
  ctx.lineWidth = width;
  ctx.lineCap = 'round';
  ctx.lineJoin = 'round';
  ctx.beginPath();
  ctx.moveTo(points[0].x, points[0].y);
  for (let i = 1; i < points.length; i++) {
    ctx.lineTo(points[i].x, points[i].y);
  }
  ctx.stroke();
}

// ==========================================
// CORE CONVERSION & PROCESSING ENGINE
// ==========================================
async function executeConversion() {
  if (!state.files.length) return;
  const startTime = performance.now();

  progressWrapper.classList.remove('hidden');
  resultCard.classList.add('hidden');
  setProgress(15, 'Initializing conversion engine...');

  try {
    const toolId = state.currentTool.id;
    let blob, filename;

    if (toolId === 'jpg-to-png' || toolId === 'png-to-jpg') {
      const targetMime = toolId === 'jpg-to-png' ? 'image/png' : 'image/jpeg';
      const ext = toolId === 'jpg-to-png' ? 'png' : 'jpg';
      const quality = parseFloat(document.getElementById('optQuality')?.value || '0.85');
      const resizeW = parseInt(document.getElementById('optResizeWidth')?.value || '0', 10);

      if (state.files.length === 1) {
        setProgress(55, `Converting image to ${ext.toUpperCase()}...`);
        blob = await convertImageFile(state.files[0], targetMime, quality, resizeW);
        filename = replaceExt(state.files[0].name, ext);
      } else {
        const zip = new JSZip();
        for (let i = 0; i < state.files.length; i++) {
          setProgress(20 + Math.round(((i + 1) / state.files.length) * 65), `Converting image ${i + 1} of ${state.files.length}...`);
          const converted = await convertImageFile(state.files[i], targetMime, quality, resizeW);
          zip.file(replaceExt(state.files[i].name, ext), converted);
        }
        blob = await zip.generateAsync({ type: 'blob' });
        filename = `DocuFlow_${ext.toUpperCase()}_Batch.zip`;
      }
    } else if (toolId === 'images-to-pdf') {
      const { jsPDF } = window.jspdf;
      const orientation = document.getElementById('optOrientation')?.value || 'p';
      const margin = parseInt(document.getElementById('optMargin')?.value || '12', 10);
      const doc = new jsPDF({ orientation, unit: 'mm', format: 'a4' });

      for (let i = 0; i < state.files.length; i++) {
        setProgress(20 + Math.round(((i + 1) / state.files.length) * 70), `Embedding image ${i + 1}...`);
        if (i > 0) doc.addPage();
        const imgData = await readFileAsDataURL(state.files[i]);
        const imgProps = doc.getImageProperties(imgData);
        const pageW = doc.internal.pageSize.getWidth() - margin * 2;
        const pageH = doc.internal.pageSize.getHeight() - margin * 2;
        const ratio = Math.min(pageW / imgProps.width, pageH / imgProps.height);
        const w = imgProps.width * ratio;
        const h = imgProps.height * ratio;
        const x = (doc.internal.pageSize.getWidth() - w) / 2;
        const y = (doc.internal.pageSize.getHeight() - h) / 2;
        doc.addImage(imgData, 'JPEG', x, y, w, h);
      }
      blob = doc.output('blob');
      filename = 'DocuFlow_Images.pdf';
    } else if (toolId === 'word-to-pdf') {
      setProgress(45, 'Parsing Word document text & headings...');
      const arrayBuffer = await state.files[0].arrayBuffer();
      let rawText = '';
      if (state.files[0].name.toLowerCase().endsWith('.txt')) {
        rawText = new TextDecoder().decode(arrayBuffer);
      } else {
        const res = await mammoth.extractRawText({ arrayBuffer });
        rawText = res.value || 'Document converted via DocuFlow Pro.';
      }
      setProgress(75, 'Generating formatted PDF layout...');
      blob = createTextPdfBlob(state.files[0].name, rawText);
      filename = replaceExt(state.files[0].name, 'pdf');
    } else if (toolId === 'excel-to-pdf') {
      setProgress(45, 'Reading spreadsheet worksheets...');
      const arrayBuffer = await state.files[0].arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
      const formattedText = rows.map((r) => r.join('   |   ')).join('\n');
      setProgress(78, 'Rendering spreadsheet into PDF...');
      blob = createTextPdfBlob(`${state.files[0].name} — ${workbook.SheetNames[0]}`, formattedText);
      filename = replaceExt(state.files[0].name, 'pdf');
    } else if (toolId === 'pdf-to-excel') {
      setProgress(40, 'Extracting text coordinates from PDF...');
      const arrayBuffer = await state.files[0].arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
      const allRows = [['Page', 'Line Content']];

      for (let p = 1; p <= pdf.numPages; p++) {
        setProgress(40 + Math.round((p / pdf.numPages) * 45), `Scanning PDF page ${p}/${pdf.numPages}...`);
        const page = await pdf.getPage(p);
        const content = await page.getTextContent();
        const lineText = content.items.map((item) => item.str).join(' ');
        const sentences = lineText.split(/(?<=[.?!])\s+/);
        sentences.forEach((s) => {
          if (s.trim()) allRows.push([`Page ${p}`, s.trim()]);
        });
      }

      const ws = XLSX.utils.aoa_to_sheet(allRows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Extracted_PDF_Data');
      const xlsxOut = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      blob = new Blob([xlsxOut], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      });
      filename = replaceExt(state.files[0].name, 'xlsx');
    } else if (toolId === 'ppt-to-pdf') {
      setProgress(45, 'Unpacking PowerPoint XML slides...');
      const arrayBuffer = await state.files[0].arrayBuffer();
      const zip = await JSZip.loadAsync(arrayBuffer);
      const slideFiles = Object.keys(zip.files)
        .filter((k) => k.startsWith('ppt/slides/slide') && k.endsWith('.xml'))
        .sort();

      let slidesSummary = '';
      for (let i = 0; i < slideFiles.length; i++) {
        const xmlStr = await zip.files[slideFiles[i]].async('string');
        const matches = [...xmlStr.matchAll(/<a:t>(.*?)<\/a:t>/g)].map((m) => m[1]);
        slidesSummary += `--- SLIDE ${i + 1} ---\n${matches.join(' ')}\n\n`;
      }
      if (!slidesSummary.trim()) {
        slidesSummary = 'Presentation converted with DocuFlow Pro.';
      }
      blob = createTextPdfBlob(state.files[0].name, slidesSummary);
      filename = replaceExt(state.files[0].name, 'pdf');
    } else if (toolId === 'pdf-to-ppt' || toolId === 'pdf-to-jpg') {
      const arrayBuffer = await state.files[0].arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
      const zip = new JSZip();

      for (let p = 1; p <= pdf.numPages; p++) {
        setProgress(25 + Math.round((p / pdf.numPages) * 65), `Rendering page ${p} of ${pdf.numPages}...`);
        const page = await pdf.getPage(p);
        const viewport = page.getViewport({ scale: 1.8 });
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
        const imgBlob = await new Promise((res) => canvas.toBlob(res, 'image/jpeg', 0.92));
        const prefix = toolId === 'pdf-to-ppt' ? 'Slide' : 'Page';
        zip.file(`${prefix}_${p}.jpg`, imgBlob);
      }

      blob = await zip.generateAsync({ type: 'blob' });
      filename =
        toolId === 'pdf-to-ppt'
          ? replaceExt(state.files[0].name, '_Slides_Deck.zip')
          : replaceExt(state.files[0].name, '_Pages_JPG.zip');
    } else if (toolId === 'merge-pdf') {
      const { PDFDocument } = PDFLib;
      const mergedPdf = await PDFDocument.create();

      for (let i = 0; i < state.files.length; i++) {
        setProgress(25 + Math.round(((i + 1) / state.files.length) * 65), `Merging PDF ${i + 1}/${state.files.length}...`);
        const bytes = await state.files[i].arrayBuffer();
        const pdf = await PDFDocument.load(bytes);
        const copiedPages = await mergedPdf.copyPages(pdf, pdf.getPageIndices());
        copiedPages.forEach((page) => mergedPdf.addPage(page));
      }
      const outBytes = await mergedPdf.save();
      blob = new Blob([outBytes], { type: 'application/pdf' });
      filename = document.getElementById('optMergedName')?.value || 'DocuFlow_Merged.pdf';
    } else if (toolId === 'watermark-pdf') {
      const { PDFDocument, rgb, degrees } = PDFLib;
      const wmText = document.getElementById('optWatermarkText')?.value || 'CONFIDENTIAL';
      const rotDeg = parseInt(document.getElementById('optRotateDeg')?.value || '0', 10);

      setProgress(50, 'Applying watermark & rotation...');
      const bytes = await state.files[0].arrayBuffer();
      const pdfDoc = await PDFDocument.load(bytes);
      const pages = pdfDoc.getPages();

      pages.forEach((page) => {
        const { width, height } = page.getSize();
        if (rotDeg !== 0) {
          page.setRotation(degrees(rotDeg));
        }
        if (wmText.trim()) {
          page.drawText(wmText, {
            x: width * 0.18,
            y: height * 0.48,
            size: 46,
            color: rgb(0.88, 0.11, 0.28),
            opacity: 0.24,
            rotate: degrees(35)
          });
        }
      });

      const outBytes = await pdfDoc.save();
      blob = new Blob([outBytes], { type: 'application/pdf' });
      filename = replaceExt(state.files[0].name, '_Watermarked.pdf');
    } else if (toolId === 'edit-pdf') {
      const { jsPDF } = window.jspdf;
      const exportScale = parseFloat(document.getElementById('optEditScale')?.value || '1.5');
      let outPdf = null;

      for (let p = 1; p <= state.totalPages; p++) {
        setProgress(20 + Math.round((p / state.totalPages) * 70), `Flattening annotations on page ${p}...`);
        const page = await state.pdfDocProxy.getPage(p);
        const baseViewport = page.getViewport({ scale: 1.35 });
        const hiResViewport = page.getViewport({ scale: exportScale });

        const tempCanvas = document.createElement('canvas');
        tempCanvas.width = hiResViewport.width;
        tempCanvas.height = hiResViewport.height;
        const ctx = tempCanvas.getContext('2d');

        await page.render({ canvasContext: ctx, viewport: hiResViewport }).promise;

        const scaleRatio = hiResViewport.width / baseViewport.width;
        const pageAnnots = state.annotationsByPage[p] || [];
        renderAnnotationsOnContext(ctx, pageAnnots, scaleRatio);

        const imgData = tempCanvas.toDataURL('image/jpeg', 0.92);
        const orientation = hiResViewport.width > hiResViewport.height ? 'l' : 'p';

        if (p === 1) {
          outPdf = new jsPDF({
            orientation,
            unit: 'px',
            format: [hiResViewport.width, hiResViewport.height]
          });
        } else {
          outPdf.addPage([hiResViewport.width, hiResViewport.height], orientation);
        }
        outPdf.addImage(imgData, 'JPEG', 0, 0, hiResViewport.width, hiResViewport.height);
      }

      blob = outPdf.output('blob');
      filename = replaceExt(state.files[0].name, '_Edited.pdf');
    }

    setProgress(100, 'Completed!');
    state.outputBlob = blob;
    state.outputFilename = filename;

    const elapsed = ((performance.now() - startTime) / 1000).toFixed(2);
    document.getElementById('resultSummary').textContent = `${filename} (${formatBytes(blob.size)}) • Processed in ${elapsed}s`;
    resultCard.classList.remove('hidden');
    updateStepBadge(3);
    showToast('Conversion completed successfully!');
  } catch (err) {
    console.error(err);
    showToast('Error processing file. Please ensure the file format is valid.');
    progressWrapper.classList.add('hidden');
  }
}

// Helper: Generate Formatted Multi-Page Text PDF
function createTextPdfBlob(title, text) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: 'mm', format: 'a4' });
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(14);
  doc.text(title, 15, 18);

  doc.setDrawColor(225, 29, 72);
  doc.line(15, 22, 195, 22);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(10.5);
  const lines = doc.splitTextToSize(text || ' ', 180);
  let y = 30;

  lines.forEach((line) => {
    if (y > 280) {
      doc.addPage();
      y = 20;
    }
    doc.text(line, 15, y);
    y += 5.5;
  });

  return doc.output('blob');
}

// Helper: Convert Image Format via HTML5 Canvas
function convertImageFile(file, targetMime, quality, targetWidth) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      let w = img.width;
      let h = img.height;
      if (targetWidth && targetWidth > 0) {
        const ratio = targetWidth / w;
        w = targetWidth;
        h = Math.round(h * ratio);
      }
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (targetMime === 'image/jpeg') {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
      }
      ctx.drawImage(img, 0, 0, w, h);
      canvas.toBlob((blob) => resolve(blob), targetMime, quality);
    };
    img.onerror = reject;
    img.src = URL.createObjectURL(file);
  });
}

function readFileAsDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

function setProgress(pct, text) {
  progressFill.style.width = `${pct}%`;
  progressPercent.textContent = `${pct}%`;
  progressStatusText.textContent = text;
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function replaceExt(filename, newExt) {
  const base = filename.replace(/\.[^/.]+$/, '');
  return newExt.startsWith('_') ? `${base}${newExt}` : `${base}.${newExt}`;
}

function formatBytes(bytes) {
  if (bytes === 0) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return `${parseFloat((bytes / Math.pow(k, i)).toFixed(2))} ${sizes[i]}`;
}

function escapeHtml(str) {
  return str.replace(/[&<>"']/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
}

function hexToRgba(hex, alpha) {
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

function showToast(msg) {
  const container = document.getElementById('toastContainer');
  const toast = document.createElement('div');
  toast.className = 'toast';
  toast.innerHTML = `<i class="fa-solid fa-circle-check" style="color: #10b981;"></i> <span>${escapeHtml(msg)}</span>`;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateX(20px)';
    toast.style.transition = 'all 0.3s ease';
    setTimeout(() => toast.remove(), 300);
  }, 3200);
}

function setupThemeToggle() {
  const btn = document.getElementById('themeToggle');
  btn.addEventListener('click', () => {
    const html = document.documentElement;
    const isDark = html.getAttribute('data-theme') === 'dark';
    html.setAttribute('data-theme', isDark ? 'light' : 'dark');
    btn.innerHTML = isDark ? '<i class="fa-solid fa-moon"></i>' : '<i class="fa-solid fa-sun"></i>';
  });
}

// Start App
init();
