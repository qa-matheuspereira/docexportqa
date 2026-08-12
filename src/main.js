import {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  WidthType,
  AlignmentType,
  HeadingLevel,
  BorderStyle,
  ImageRun,
  PageBreak,
  ShadingType,
  VerticalAlign,
  convertInchesToTwip,
  ExternalHyperlink,
  TextDirection,
} from 'docx';
import { saveAs } from 'file-saver';

// =============================
// State
// =============================
let testCases = [];
let caseIdCounter = 0;

const GROQ_API_URL = 'https://api.groq.com/openai/v1/chat/completions';
const GROQ_MODEL = 'llama-3.1-8b-instant';
const GROQ_API_KEY = import.meta.env.VITE_GROQ_API_KEY || '';

// =============================
// DOM Helpers
// =============================
const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => document.querySelectorAll(sel);

function showToast(message, type = 'info') {
  const toast = $('#toast');
  toast.textContent = message;
  toast.className = `toast ${type}`;
  requestAnimationFrame(() => {
    toast.classList.add('show');
  });
  setTimeout(() => {
    toast.classList.remove('show');
    setTimeout(() => toast.classList.add('hidden'), 350);
  }, 3000);
}

function showLoading(show) {
  const overlay = $('#loading-overlay');
  if (show) {
    overlay.classList.remove('hidden');
  } else {
    overlay.classList.add('hidden');
  }
}

// =============================
// Groq API
// =============================
async function parseTestCaseWithGroq(rawText) {
  const apiKey = GROQ_API_KEY;

  const systemPrompt = `Você é um assistente especializado em extrair informações de casos de teste de QA.
O usuário vai colar um texto bruto contendo um caso de teste. Extraia as seguintes informações:
- title: O título ou identificador do caso de teste
- description: A descrição do que o teste verifica
- steps: Os passos para executar o teste (manter a formatação com numeração)

Responda APENAS com um JSON válido no seguinte formato, sem markdown, sem explicações:
{"title":"...","description":"...","steps":"..."}

Se algum campo não estiver claro no texto, faça sua melhor interpretação.
Mantenha os steps exatamente como estão no texto original, preservando a numeração.`;

  const response = await fetch(GROQ_API_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({
      model: GROQ_MODEL,
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: rawText },
      ],
      temperature: 0.1,
      max_tokens: 1024,
    }),
  });

  if (!response.ok) {
    const errBody = await response.text();
    throw new Error(`Groq API error ${response.status}: ${errBody}`);
  }

  const data = await response.json();
  const content = data.choices?.[0]?.message?.content?.trim();

  if (!content) {
    throw new Error('Resposta vazia da IA');
  }

  let jsonStr = content;
  const jsonMatch = content.match(/\{[\s\S]*\}/);
  if (jsonMatch) {
    jsonStr = jsonMatch[0];
  }

  try {
    return JSON.parse(jsonStr);
  } catch {
    throw new Error('Não foi possível interpretar a resposta da IA');
  }
}

// =============================
// Modal Management
// =============================
function openPasteModal() {
  const modal = $('#paste-modal');
  const input = $('#paste-input');
  input.value = '';
  modal.classList.remove('hidden');
  setTimeout(() => input.focus(), 100);
}

function closePasteModal() {
  $('#paste-modal').classList.add('hidden');
}

// =============================
// Test Case Management
// =============================
function createTestCaseFromParsed(parsed) {
  caseIdCounter++;
  const tc = {
    id: caseIdCounter,
    title: parsed.title || '',
    description: parsed.description || '',
    steps: parsed.steps || '',
    expectedResult: '',
    obtainedResult: '',
    url: '',
    evidences: [],
  };
  testCases.push(tc);
  renderTestCase(tc);
  showToast(`Caso #${tc.id} criado — preencha os campos restantes`, 'success');

  setTimeout(() => {
    const card = document.getElementById(`tc-${tc.id}`);
    if (card) card.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }, 100);
}

function removeTestCase(id) {
  testCases = testCases.filter((tc) => tc.id !== id);
  const el = document.getElementById(`tc-${id}`);
  if (el) {
    el.style.animation = 'slideIn 0.2s ease reverse forwards';
    setTimeout(() => {
      el.remove();
      updateNumbers();
      if (testCases.length === 0) renderEmptyState();
    }, 200);
  }
}

function updateNumbers() {
  const cards = $$('.test-case-card');
  cards.forEach((card, idx) => {
    const num = card.querySelector('.test-case-number');
    if (num) num.textContent = idx + 1;
  });
}

function renderEmptyState() {
  const container = $('#test-cases-container');
  container.innerHTML = `
    <div class="empty-state">
      <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
        <path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/>
        <rect x="8" y="2" width="8" height="4" rx="1" ry="1"/>
        <line x1="12" y1="11" x2="12" y2="17"/>
        <line x1="9" y1="14" x2="15" y2="14"/>
      </svg>
      <p>Nenhum caso de teste adicionado</p>
      <p class="hint">Clique em "Novo Caso" para colar um caso de teste</p>
    </div>
  `;
}

function renderTestCase(tc) {
  const container = $('#test-cases-container');
  const empty = container.querySelector('.empty-state');
  if (empty) empty.remove();

  const card = document.createElement('div');
  card.className = 'test-case-card';
  card.id = `tc-${tc.id}`;

  card.innerHTML = `
    <div class="test-case-header">
      <div class="test-case-header-left">
        <div class="test-case-number">${testCases.indexOf(tc) + 1}</div>
        <span class="test-case-title-preview">${escapeHtml(tc.title || 'Novo Caso de Teste')}</span>
      </div>
      <div class="test-case-header-right">
        <button class="btn btn-icon btn-danger" data-action="remove" title="Remover caso">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <polyline points="3,6 5,6 21,6"/>
            <path d="M19,6v14a2,2,0,0,1-2,2H7a2,2,0,0,1-2-2V6m3,0V4a2,2,0,0,1,2-2h4a2,2,0,0,1,2,2v2"/>
          </svg>
        </button>
        <svg class="collapse-icon" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="6,9 12,15 18,9"/>
        </svg>
      </div>
    </div>
    <div class="test-case-body">
      <div class="prefilled-separator">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <polygon points="13,2 3,14 12,14 11,22 21,10 12,10"/>
        </svg>
        Preenchido pela IA
      </div>

      <div class="form-group">
        <label>Título <span class="prefilled-badge">IA</span></label>
        <input type="text" data-field="title" value="${escapeAttr(tc.title)}" readonly />
      </div>
      <div class="form-group">
        <label>Descrição <span class="prefilled-badge">IA</span></label>
        <textarea data-field="description" rows="2" readonly>${escapeHtml(tc.description)}</textarea>
      </div>
      <div class="form-group">
        <label>Steps <span class="prefilled-badge">IA</span></label>
        <textarea data-field="steps" rows="4" readonly>${escapeHtml(tc.steps)}</textarea>
      </div>

      <div class="prefilled-separator">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
          <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
        </svg>
        Preencher manualmente
      </div>

      <div class="form-row">
        <div class="form-group">
          <label>Resultado Esperado</label>
          <textarea data-field="expectedResult" rows="2" placeholder="O que deveria acontecer..."></textarea>
        </div>
        <div class="form-group">
          <label>Resultado Obtido</label>
          <textarea data-field="obtainedResult" rows="2" placeholder="O que de fato aconteceu..."></textarea>
        </div>
      </div>

      <div class="form-group">
        <label>URL</label>
        <input type="text" data-field="url" placeholder="https://app.example.com/feature" />
      </div>

      <div class="evidence-section">
        <label>Evidências</label>
        <div class="evidence-dropzone" data-action="upload">
          <div class="dropzone-icon">
            <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
              <rect x="3" y="3" width="18" height="18" rx="2" ry="2"/>
              <circle cx="8.5" cy="8.5" r="1.5"/>
              <polyline points="21,15 16,10 5,21"/>
            </svg>
          </div>
          <p class="dropzone-text"><strong>Clique</strong> ou arraste imagens aqui</p>
          <p class="dropzone-hint">PNG, JPG, GIF — sem limite de quantidade</p>
          <input type="file" multiple accept="image/*" style="display:none" data-input="evidence" />
        </div>
        <div class="evidence-grid" data-container="evidence-grid"></div>
      </div>
    </div>
  `;

  container.appendChild(card);
  setupCardEvents(card, tc);
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = str || '';
  return div.innerHTML;
}

function escapeAttr(str) {
  return (str || '').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function setupCardEvents(card, tc) {
  const header = card.querySelector('.test-case-header');
  header.addEventListener('click', (e) => {
    if (e.target.closest('[data-action="remove"]')) return;
    card.classList.toggle('collapsed');
  });

  card.querySelector('[data-action="remove"]').addEventListener('click', (e) => {
    e.stopPropagation();
    removeTestCase(tc.id);
  });

  card.querySelectorAll('[data-field]').forEach((el) => {
    const field = el.dataset.field;
    if (el.hasAttribute('readonly')) return;
    const event = el.tagName === 'SELECT' ? 'change' : 'input';
    el.addEventListener(event, () => {
      tc[field] = el.value;
    });
  });

  const dropzone = card.querySelector('[data-action="upload"]');
  const fileInput = card.querySelector('[data-input="evidence"]');
  const grid = card.querySelector('[data-container="evidence-grid"]');

  dropzone.addEventListener('click', () => fileInput.click());
  dropzone.addEventListener('dragover', (e) => { e.preventDefault(); dropzone.classList.add('dragover'); });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
  dropzone.addEventListener('drop', (e) => { e.preventDefault(); dropzone.classList.remove('dragover'); handleFiles(e.dataTransfer.files, tc, grid); });
  fileInput.addEventListener('change', () => { handleFiles(fileInput.files, tc, grid); fileInput.value = ''; });
}

function handleFiles(files, tc, grid) {
  Array.from(files).forEach((file) => {
    if (!file.type.startsWith('image/')) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const evidence = { file, dataUrl: e.target.result, name: file.name };
      tc.evidences.push(evidence);
      renderEvidenceThumb(evidence, tc, grid);
    };
    reader.readAsDataURL(file);
  });
}

function renderEvidenceThumb(evidence, tc, grid) {
  const thumb = document.createElement('div');
  thumb.className = 'evidence-thumb';
  thumb.innerHTML = `
    <img src="${evidence.dataUrl}" alt="${escapeAttr(evidence.name)}" />
    <button class="remove-evidence" title="Remover">&times;</button>
    <span class="evidence-name">${escapeHtml(evidence.name)}</span>
  `;
  thumb.querySelector('.remove-evidence').addEventListener('click', () => {
    const idx = tc.evidences.indexOf(evidence);
    if (idx > -1) tc.evidences.splice(idx, 1);
    thumb.remove();
  });
  grid.appendChild(thumb);
}

// =============================
// Process Paste
// =============================
async function processPaste() {
  const rawText = $('#paste-input').value.trim();
  if (!rawText) {
    showToast('Cole o texto do caso de teste primeiro', 'error');
    return;
  }
  closePasteModal();
  showLoading(true);
  try {
    const parsed = await parseTestCaseWithGroq(rawText);
    showLoading(false);
    createTestCaseFromParsed(parsed);
  } catch (err) {
    showLoading(false);
    console.error(err);
    showToast('Erro ao processar: ' + err.message, 'error');
  }
}

// =============================
// DOCX Builder Helpers (matching CT001.docx format)
// =============================

// Border style matching the base document: #E6E6E6, thin single line
const CELL_BORDER = {
  style: BorderStyle.SINGLE,
  size: 6,
  color: 'E6E6E6',
};

const TABLE_CELL_BORDERS = {
  top: CELL_BORDER,
  bottom: CELL_BORDER,
  left: CELL_BORDER,
  right: CELL_BORDER,
};

// Label cell (left column): bold text, #F5F5F5 background
function makeLabelCell(text) {
  return new TableCell({
    width: { size: 25, type: WidthType.PERCENTAGE },
    children: [
      new Paragraph({
        children: [new TextRun({ text, bold: true, font: 'Calibri', size: 22 })],
      }),
    ],
    borders: TABLE_CELL_BORDERS,
    shading: { type: ShadingType.SOLID, color: 'F5F5F5', fill: 'F5F5F5' },
    verticalAlign: VerticalAlign.CENTER,
  });
}

// Value cell (right column): normal text, white background, supports multiline
function makeValueCell(text) {
  const lines = (text || '-').split('\n');
  const paragraphs = lines.map((line) =>
    new Paragraph({
      children: [new TextRun({ text: line, font: 'Calibri', size: 22 })],
    })
  );

  return new TableCell({
    width: { size: 75, type: WidthType.PERCENTAGE },
    children: paragraphs,
    borders: TABLE_CELL_BORDERS,
    verticalAlign: VerticalAlign.CENTER,
  });
}

// Value cell with hyperlink (for URL and Title)
function makeHyperlinkValueCell(text, url) {
  return new TableCell({
    width: { size: 75, type: WidthType.PERCENTAGE },
    children: [
      new Paragraph({
        children: [
          new ExternalHyperlink({
            children: [
              new TextRun({
                text: text || '-',
                style: 'Hyperlink',
                font: 'Calibri',
                size: 22,
                color: '0563C1',
                underline: { type: 'single' },
              }),
            ],
            link: url || '#',
          }),
        ],
      }),
    ],
    borders: TABLE_CELL_BORDERS,
    verticalAlign: VerticalAlign.CENTER,
  });
}

// Build a single test case table (2 columns: Label | Value)
function buildTestCaseTable(tc, qaName) {
  const rows = [];

  // Row: Título (with hyperlink if URL exists)
  if (tc.url) {
    rows.push(new TableRow({ children: [makeLabelCell('Título'), makeHyperlinkValueCell(tc.title || '-', tc.url)] }));
  } else {
    rows.push(new TableRow({ children: [makeLabelCell('Título'), makeValueCell(tc.title)] }));
  }

  // Row: Descrição
  rows.push(new TableRow({ children: [makeLabelCell('Descrição'), makeValueCell(tc.description)] }));

  // Row: Steps
  rows.push(new TableRow({ children: [makeLabelCell('Steps'), makeValueCell(tc.steps)] }));

  // Row: Resultado Esperado
  rows.push(new TableRow({ children: [makeLabelCell('Resultado Esperado'), makeValueCell(tc.expectedResult)] }));

  // Row: Resultado Obtido
  rows.push(new TableRow({ children: [makeLabelCell('Resultado Obtido'), makeValueCell(tc.obtainedResult)] }));

  // Row: URL (with hyperlink)
  if (tc.url) {
    rows.push(new TableRow({ children: [makeLabelCell('URL'), makeHyperlinkValueCell(tc.url, tc.url)] }));
  } else {
    rows.push(new TableRow({ children: [makeLabelCell('URL'), makeValueCell('-')] }));
  }

  // Row: QA
  rows.push(new TableRow({ children: [makeLabelCell('QA'), makeValueCell(qaName)] }));

  return new Table({
    rows,
    width: { size: 100, type: WidthType.PERCENTAGE },
    columnWidths: [2293, 6913], // matching base doc proportions (~25%/75%)
  });
}

// =============================
// DOCX Generation (matching CT001.docx format exactly)
// =============================
async function generateDocx() {
  const qaName = $('#qa-name').value.trim() || 'QA';
  const reportTitle = $('#report-title').value.trim() || '';

  if (testCases.length === 0) {
    showToast('Adicione pelo menos um caso de teste', 'error');
    return;
  }

  showToast('Gerando relatório...', 'info');

  try {
    const allChildren = [];

    for (let i = 0; i < testCases.length; i++) {
      const tc = testCases[i];

      // Page break before each test case (except the first)
      if (i > 0) {
        allChildren.push(new Paragraph({ children: [new PageBreak()] }));
      }

      // Test case table
      allChildren.push(buildTestCaseTable(tc, qaName));

      // Evidences right after the table (same page flow)
      if (tc.evidences.length > 0) {
        for (const ev of tc.evidences) {
          try {
            const base64Data = ev.dataUrl.split(',')[1];
            const binaryString = atob(base64Data);
            const bytes = new Uint8Array(binaryString.length);
            for (let j = 0; j < binaryString.length; j++) {
              bytes[j] = binaryString.charCodeAt(j);
            }

            const dimensions = await getImageDimensions(ev.dataUrl);

            // Max width: ~5400000 EMU = ~5.66 inches (matching base doc second image)
            // Max height: ~3550000 EMU = ~3.72 inches
            const maxWidthPx = 566;
            const maxHeightPx = 372;

            let width = dimensions.width;
            let height = dimensions.height;

            const scaleW = maxWidthPx / width;
            const scaleH = maxHeightPx / height;
            const scale = Math.min(scaleW, scaleH, 1);

            width = Math.round(width * scale);
            height = Math.round(height * scale);

            allChildren.push(
              new Paragraph({
                children: [
                  new ImageRun({
                    data: bytes.buffer,
                    transformation: { width, height },
                    type: getImageType(ev.name),
                  }),
                ],
                spacing: { before: 200, after: 100 },
              })
            );
          } catch (err) {
            console.error('Error embedding image:', ev.name, err);
            allChildren.push(
              new Paragraph({
                children: [new TextRun({ text: `[Erro ao carregar imagem: ${ev.name}]`, color: 'ef4444', size: 20 })],
                spacing: { after: 200 },
              })
            );
          }
        }
      }
    }

    // Document: Portrait, matching base doc margins (1417/1701 twips)
    const doc = new Document({
      sections: [
        {
          properties: {
            page: {
              size: {
                width: 11906,
                height: 16838,
              },
              margin: {
                top: 1417,
                right: 1701,
                bottom: 1417,
                left: 1701,
              },
            },
          },
          children: allChildren,
        },
      ],
    });

    const blob = await Packer.toBlob(doc);

    // Use first test case title for filename if available
    const firstTitle = testCases[0]?.title?.split(' - ')?.[0] || 'relatorio';
    const safeTitle = firstTitle.replace(/[^a-zA-Z0-9]/g, '_');
    const filename = `${safeTitle}.docx`;
    saveAs(blob, filename);
    showToast(`"${filename}" gerado com sucesso!`, 'success');
  } catch (err) {
    console.error(err);
    showToast('Erro ao gerar relatório: ' + err.message, 'error');
  }
}

function getImageDimensions(dataUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight });
    img.onerror = () => resolve({ width: 800, height: 500 });
    img.src = dataUrl;
  });
}

function getImageType(filename) {
  const ext = filename.split('.').pop().toLowerCase();
  if (ext === 'png') return 'png';
  if (ext === 'gif') return 'gif';
  return 'jpg';
}

// =============================
// Init
// =============================
function init() {
  renderEmptyState();

  $('#btn-add-case').addEventListener('click', openPasteModal);
  $('#modal-close').addEventListener('click', closePasteModal);
  $('#modal-cancel').addEventListener('click', closePasteModal);
  $('#modal-process').addEventListener('click', processPaste);
  $('#paste-modal').addEventListener('click', (e) => { if (e.target === e.currentTarget) closePasteModal(); });
  $('#paste-input').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); processPaste(); }
  });

  $('#btn-generate').addEventListener('click', generateDocx);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (!$('#paste-modal').classList.contains('hidden')) closePasteModal();
    }
  });
}

document.addEventListener('DOMContentLoaded', init);
