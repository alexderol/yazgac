// ===================== Genel durum =====================

// Electron dışında (düz tarayıcıda) da açılabilsin diye basit bir yedek API.
// Not: preload "api" adını window üzerinde kilitli tanımlar; aynı adla const kullanılamaz.
const bridge = window.api || {
  openFile: async () => null,
  saveFile: async () => null,
  confirm: async (msg) => (window.confirm(msg) ? 1 : 2),
  message: async (o) => (window.confirm(o.message) ? 0 : 1),
  sqlRun: async () => ({ error: 'SQL Server erişimi yalnızca masaüstü uygulamada çalışır' }),
  sqlTest: async () => ({ error: 'SQL Server erişimi yalnızca masaüstü uygulamada çalışır' }),
  sqlTables: async () => ({ error: 'SQL Server erişimi yalnızca masaüstü uygulamada çalışır' }),
  setTitle: (t) => { document.title = t; },
  onMenu: () => {},
  onOpenPath: () => {},
  onRequestClose: () => {},
  closeNow: () => {},
};

// Yazı tipleri ve boyutlar (her iki editörde ortak)
const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Segoe UI', 'Courier New', 'Comic Sans MS'];
const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];
const LIGHT_FONTS = ['Calibri', 'Segoe UI']; // "ince" (Light) yüzü olan yazı tipleri
const DEFAULT_FONT = 'Calibri', DEFAULT_SIZE = 11;

// Renk paleti (4 satır × 10)
const PALETTE = [
  '#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff',
  '#c0392b', '#e74c3c', '#e67e22', '#f1c40f', '#2ecc71', '#1abc9c', '#3498db', '#2f6fed', '#9b59b6', '#e84393',
  '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#cfe2f3', '#d9d2e9', '#ead1dc', '#e8f0fe', '#fdeee2',
  '#85200c', '#b45f06', '#bf9000', '#38761d', '#134f5c', '#0b5394', '#351c75', '#741b47', '#1b4fbf', '#5a6270',
];

// Renkli tablo stilleri (Word tabloları ve Excel aralıkları için ortak)
const TABLE_STYLES = {
  blue: { name: 'Mavi', head: '#2f6fed', stripe: '#e8f0fe', border: '#9db4e8' },
  green: { name: 'Yeşil', head: '#2e9e5b', stripe: '#e6f5ec', border: '#9fd3b3' },
  orange: { name: 'Turuncu', head: '#e0762a', stripe: '#fdeee2', border: '#f0bb95' },
  red: { name: 'Kırmızı', head: '#d1434b', stripe: '#fbe7e8', border: '#eaa5a9' },
  purple: { name: 'Mor', head: '#7a4fd3', stripe: '#efe9fb', border: '#c2b0ea' },
  gray: { name: 'Gri', head: '#5a6270', stripe: '#eef0f3', border: '#b9bec6' },
  plain: { name: 'Sade (yalnızca çizgiler)', head: null, stripe: null, border: '#999999' },
};

// Word'ün adlı vurgu renkleri
const HIGHLIGHT_NAMES = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};

const state = {
  mode: 'start',       // 'start' | 'word' | 'excel'
  path: null,
  dirty: false,
  sheets: [],          // excel: [{name, data, colW, rowH, fmt, queries, validations}]
  connections: [],     // excel: SQL Server bağlantıları (sorgular sayfalarda)
  activeSheet: 0,
  sel: { r: 0, c: 0 }, // etkin hücre (çoklu seçimin çapası)
  range: null,         // {r1,c1,r2,c2} çoklu seçim; null => yalnızca etkin hücre
  rangeEnd: null,      // Shift+ok ile hareket eden köşe
  view: { rows: 0, cols: 0 }, // kaydırmayla büyüyen ızgara boyutu
  zoom: { word: 1, excel: 1 },
};

const $ = (sel) => document.querySelector(sel);
const screens = { start: $('#start'), word: $('#word'), excel: $('#excel') };
const editor = $('#editor');
const grid = $('#grid');
const gridWrap = $('#gridWrap');
const sheetTabs = $('#sheetTabs');
const formulaInput = $('#formulaInput');
const menuEl = $('#menu');
const paletteEl = $('#palette');
const dropInd = $('#dropIndicator');
const fillHandle = $('#fillHandle');

const MIN_ROWS = 50, MIN_COLS = 20;
const MAX_ROWS = 5000, MAX_COLS = 256;
const DEF_COL_W = 96, DEF_ROW_H = 26, ROW_HEAD_W = 46;
const MIN_COL_W = 24, MAX_COL_W = 1200, MIN_ROW_H = 20, MAX_ROW_H = 600;
const ZOOM_MIN = 0.3, ZOOM_MAX = 3;
const MAX_OP_CELLS = 40000; // tek seferde biçimlenecek/doldurulacak en çok hücre

function showStatus(msg, ms = 2000) {
  const el = $('#status');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(showStatus._t);
  showStatus._t = setTimeout(() => el.classList.remove('show'), ms);
}

function fileName() {
  if (!state.path) return state.mode === 'word' ? 'Yeni Belge' : state.mode === 'excel' ? 'Yeni Tablo' : '';
  return state.path.split(/[\\/]/).pop();
}

function updateTitle() {
  const name = fileName();
  const title = name ? `${state.dirty ? '• ' : ''}${name} — Yazgaç` : 'Yazgaç';
  bridge.setTitle(title);
}

function setDirty(v) {
  state.dirty = v;
  updateTitle();
}

function showScreen(mode) {
  if (find.open) closeFind(false);
  state.mode = mode;
  Object.entries(screens).forEach(([k, el]) => el.classList.toggle('hidden', k !== mode));
  updateTitle();
  applyZoom();
  if (mode === 'excel') { ensureFilled(); refreshXlToolbar(); }
  if (mode === 'word') refreshToolbar();
}

// Kaydedilmemiş değişiklik varsa sor. true => devam et
async function confirmDiscard() {
  if (!state.dirty) return true;
  const r = await bridge.confirm(`"${fileName()}" dosyasında kaydedilmemiş değişiklikler var. Kaydedilsin mi?`);
  if (r === 2) return false;
  if (r === 0) {
    const ok = await save(false);
    return ok;
  }
  return true;
}

// ===================== Yardımcılar =====================

// 'rgb(1, 2, 3)' / '#abc' / 'red' => '#rrggbb'; saydam veya boş => null
const colorCtx = document.createElement('canvas').getContext('2d');
function toHex(color) {
  if (!color) return null;
  const s = String(color).trim().toLowerCase();
  if (!s || s === 'transparent' || s === 'inherit' || s === 'initial' || s === 'none' || s === 'auto') return null;
  const m = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/);
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return null;
    return '#' + [m[1], m[2], m[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('');
  }
  if (/^#[0-9a-f]{6}$/.test(s)) return s;
  if (/^#[0-9a-f]{3}$/.test(s)) return '#' + s[1] + s[1] + s[2] + s[2] + s[3] + s[3];
  if (/^[0-9a-f]{6}$/.test(s)) return '#' + s;
  colorCtx.fillStyle = '#000000';
  colorCtx.fillStyle = s;
  const out = colorCtx.fillStyle;
  return /^#[0-9a-f]{6}$/.test(out) ? out : null;
}

function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function fillSelect(sel, items, styler) {
  items.forEach((v) => {
    const o = document.createElement('option');
    o.value = v;
    o.textContent = v;
    if (styler) styler(o, v);
    sel.appendChild(o);
  });
}
function setSelectValue(sel, v) {
  sel.value = String(v);
  if (sel.value !== String(v)) sel.value = '';
}

// Sayı ayrıştırma: "1,5" ve "1.5" kabul; "1.234,56" => 1234.56. Sayı değilse null
function parseNum(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v === null || v === undefined) return null;
  let s = String(v).trim();
  if (s === '' || s.startsWith('=')) return null;
  s = s.replace(/\s/g, '');
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
  if (!/^[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?%?$/i.test(s)) return null;
  const pct = s.endsWith('%');
  const n = Number(pct ? s.slice(0, -1) : s);
  return isFinite(n) ? (pct ? n / 100 : n) : null;
}
function isNumeric(v) { return parseNum(v) !== null; }
function isFormula(v) { return typeof v === 'string' && v.length > 1 && v[0] === '='; }

function fmtNum(n) {
  if (!isFinite(n)) return '#SAYI!';
  let s = String(Math.round(n * 1e10) / 1e10);
  if (/e/i.test(s)) s = n.toPrecision(10).replace(/\.?0+$/, '');
  return s.replace('.', ',');
}

// ===================== Küçük metin diyaloğu (prompt yerine) =====================
// Electron, window.prompt'u desteklemez; kendi diyaloğumuzu kullanıyoruz.
const promptDlg = $('#promptDlg');
function askText(label, value = '') {
  return new Promise((resolve) => {
    $('#promptLabel').textContent = label;
    const input = $('#promptInput');
    input.value = value;
    const onClose = () => {
      promptDlg.removeEventListener('close', onClose);
      resolve(promptDlg.returnValue === 'ok' ? input.value : null);
    };
    promptDlg.addEventListener('close', onClose);
    promptDlg.returnValue = '';
    promptDlg.showModal();
    input.select();
  });
}

// ===================== Renk paleti =====================

let paletteOwner = null;
let popupSuppress = null; // kapanan açılır pencerenin sahibi; aynı düğmeye tıklama yeniden açmasın

function showPalette(x, y, onPick, opts = {}) {
  paletteEl.innerHTML = '';
  if (opts.title) {
    const t = document.createElement('div');
    t.className = 'pal-title';
    t.textContent = opts.title;
    paletteEl.appendChild(t);
  }
  const wrap = document.createElement('div');
  wrap.className = 'pal-grid';
  PALETTE.forEach((hex) => {
    const sw = document.createElement('button');
    sw.type = 'button';
    sw.className = 'sw';
    sw.style.background = hex;
    sw.title = hex;
    if (opts.current && opts.current.toLowerCase() === hex) sw.classList.add('cur');
    sw.addEventListener('click', () => { hidePopups(); onPick(hex); });
    wrap.appendChild(sw);
  });
  paletteEl.appendChild(wrap);
  const none = document.createElement('button');
  none.type = 'button';
  none.className = 'pal-btn';
  none.textContent = opts.noneLabel || 'Renk yok';
  none.addEventListener('click', () => { hidePopups(); onPick(null); });
  paletteEl.appendChild(none);
  const custom = document.createElement('button');
  custom.type = 'button';
  custom.className = 'pal-btn';
  custom.textContent = 'Özel renk…';
  custom.addEventListener('click', () => {
    hidePopups();
    const inp = $('#colorInput');
    inp.value = opts.current || '#000000';
    const onInput = () => { inp.removeEventListener('change', onInput); onPick(inp.value); };
    inp.addEventListener('change', onInput);
    inp.click();
  });
  paletteEl.appendChild(custom);
  paletteOwner = opts.owner || null;
  paletteEl.classList.remove('hidden');
  paletteEl.style.left = '0px'; paletteEl.style.top = '0px';
  const rc = paletteEl.getBoundingClientRect();
  paletteEl.style.left = `${Math.max(4, Math.min(x, window.innerWidth - rc.width - 4))}px`;
  paletteEl.style.top = `${Math.max(4, Math.min(y, window.innerHeight - rc.height - 4))}px`;
}

function hidePalette() { paletteEl.classList.add('hidden'); paletteOwner = null; }

// ===================== Yakınlaştırma =====================

function applyZoom() {
  editor.style.zoom = state.zoom.word;
  grid.style.zoom = state.zoom.excel;
  document.querySelectorAll('#word .zoom-label').forEach((b) => { b.textContent = `${Math.round(state.zoom.word * 100)}%`; });
  document.querySelectorAll('#excel .zoom-label').forEach((b) => { b.textContent = `${Math.round(state.zoom.excel * 100)}%`; });
  if (state.mode === 'excel') { positionFillHandle(); positionDvArrow(); }
}

function setZoom(z) {
  if (state.mode === 'start') return;
  z = Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, Math.round(z * 100) / 100));
  state.zoom[state.mode] = z;
  applyZoom();
  if (state.mode === 'excel') ensureFilled();
  showStatus(`Yakınlaştırma: ${Math.round(z * 100)}%`, 800);
}

function zoomStep(dir) {
  const z = state.zoom[state.mode] || 1;
  setZoom(dir > 0 ? z + 0.1 : z - 0.1);
}

// Ctrl + fare tekerleği ile yakınlaştır/uzaklaştır
document.addEventListener('wheel', (e) => {
  if (!e.ctrlKey || state.mode === 'start') return;
  e.preventDefault();
  zoomStep(e.deltaY < 0 ? 1 : -1);
}, { passive: false });

// ===================== Dosya işlemleri =====================
async function openFile() {
  if (!(await confirmDiscard())) return;
  const res = await bridge.openFile();
  showOpened(res);
}

// Ana süreçten gelen okunmuş belgeyi (diyalogdan ya da komut satırı / çift tık ile) editöre yükler
function showOpened(res) {
  if (!res) return;
  if (res.error) { showStatus(res.error, 4000); return; }
  state.path = res.path;
  if (res.type === 'word') {
    let html = res.html || '';
    if (res.xml) {
      try { html = docxToHtml(res.xml, res.numbering); } catch (err) { console.warn('docx ayrıştırma başarısız, mammoth çıktısı kullanılıyor', err); }
    }
    editor.innerHTML = html || '<p><br></p>';
    editor.querySelectorAll('table').forEach((t) => { if (!t.classList.contains('wtbl')) decorateForeignTable(t); });
    showScreen('word');
    editor.focus();
  } else {
    state.connections = (res.connections || []).map((c) => ({ ...c }));
    loadSheets(res.sheets);
    showScreen('excel');
  }
  setDirty(false);
  showStatus(`Açıldı: ${fileName()}`);
  if (res.type === 'excel') scheduleAutoRefresh();
}

async function newWord() {
  if (!(await confirmDiscard())) return;
  state.path = null;
  editor.innerHTML = '<p><br></p>';
  showScreen('word');
  setDirty(false);
  editor.focus();
}

async function newExcel() {
  if (!(await confirmDiscard())) return;
  state.path = null;
  state.connections = [];
  loadSheets([{ name: 'Sayfa1', data: [] }]);
  showScreen('excel');
  setDirty(false);
}

async function save(saveAs) {
  if (state.mode === 'start') return false;
  const payload = { type: state.mode, path: state.path, saveAs };
  if (state.mode === 'word') payload.blocks = htmlToBlocks(editor);
  else { payload.sheets = trimmedSheets(); payload.connections = state.connections.map((c) => ({ ...c, mashup: undefined })); }
  const res = await bridge.saveFile(payload);
  if (!res) return false;
  if (res.error) { showStatus(res.error, 4000); return false; }
  state.path = res.path;
  setDirty(false);
  showStatus(`Kaydedildi: ${fileName()}`);
  return true;
}

async function goHome() {
  if (!(await confirmDiscard())) return;
  state.path = null;
  setDirty(false);
  showScreen('start');
}

// ===================== Word editörü: HTML => bloklar =====================

const SIZE_KEYWORDS = { 'xx-small': 7, 'x-small': 8, small: 10, medium: 11, large: 14, 'x-large': 18, 'xx-large': 24, 'xxx-large': 36 };
const FONT_TAG_SIZES = { 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36 };

function cssSizeToPt(v) {
  if (!v) return null;
  const s = String(v).trim();
  if (SIZE_KEYWORDS[s]) return SIZE_KEYWORDS[s];
  const m = s.match(/^([\d.]+)(pt|px|em|rem)$/);
  if (!m) return null;
  const n = parseFloat(m[1]);
  if (m[2] === 'pt') return Math.round(n);
  if (m[2] === 'px') return Math.round(n * 0.75);
  return Math.round(n * DEFAULT_SIZE);
}

function firstFamily(v) {
  if (!v) return null;
  const f = String(v).split(',')[0].replace(/["']/g, '').trim();
  return f || null;
}

const BLANK_FMT = { bold: false, italic: false, underline: false, strike: false, light: false, font: null, size: null, color: null, fill: null };

// Düzenleyicinin HTML içeriğini basit paragraf/tablo bloklarına çevirir.
function htmlToBlocks(root) {
  const blocks = [];

  // Bir öğenin kendi run biçimini üst biçimle birleştirir
  function runFmt(el, fmt) {
    const tag = el.tagName.toLowerCase();
    const cs = el.style || {};
    const f = { ...fmt };
    if (tag === 'b' || tag === 'strong') f.bold = true;
    if (tag === 'i' || tag === 'em') f.italic = true;
    if (tag === 'u') f.underline = true;
    if (tag === 's' || tag === 'strike' || tag === 'del') f.strike = true;
    if (tag === 'mark') f.fill = f.fill || '#ffff00';
    if (tag === 'font') {
      if (el.getAttribute('face')) f.font = firstFamily(el.getAttribute('face'));
      if (el.getAttribute('color')) f.color = toHex(el.getAttribute('color'));
      if (el.getAttribute('size') && FONT_TAG_SIZES[el.getAttribute('size')]) f.size = FONT_TAG_SIZES[el.getAttribute('size')];
    }
    const fw = cs.fontWeight;
    if (fw) {
      const n = fw === 'bold' || fw === 'bolder' ? 700 : fw === 'normal' ? 400 : fw === 'lighter' ? 300 : Number(fw);
      if (!isNaN(n)) { f.bold = n >= 600; f.light = n <= 300; }
    }
    if (cs.fontStyle) f.italic = cs.fontStyle === 'italic' || cs.fontStyle === 'oblique';
    const td = cs.textDecoration || cs.textDecorationLine;
    if (td) {
      if (td.includes('underline')) f.underline = true;
      if (td.includes('line-through')) f.strike = true;
      if (td === 'none') { f.underline = false; f.strike = false; }
    }
    if (cs.fontFamily) f.font = firstFamily(cs.fontFamily);
    if (cs.fontSize) { const pt = cssSizeToPt(cs.fontSize); if (pt) f.size = pt; }
    if (cs.color) f.color = toHex(cs.color);
    if (cs.backgroundColor) f.fill = toHex(cs.backgroundColor);
    return f;
  }

  function cleanRun(r) {
    const out = { text: r.text, bold: !!r.bold, italic: !!r.italic, underline: !!r.underline, strike: !!r.strike };
    if (r.light && !r.bold) out.light = true;
    if (r.font && r.font.toLowerCase() !== DEFAULT_FONT.toLowerCase()) out.font = r.font;
    if (r.size && r.size !== DEFAULT_SIZE) out.size = r.size;
    if (r.color && r.color !== '#222222' && r.color !== '#000000') out.color = r.color;
    if (r.fill && r.fill !== '#ffffff') out.fill = r.fill;
    return out;
  }

  function collectRuns(node, fmt, runs) {
    const kids = [...node.childNodes];
    kids.forEach((ch, idx) => {
      if (ch.nodeType === Node.TEXT_NODE) {
        const text = ch.textContent.replace(/ /g, ' ');
        if (text) runs.push({ text, ...fmt });
        return;
      }
      if (ch.nodeType !== Node.ELEMENT_NODE) return;
      const tag = ch.tagName.toLowerCase();
      if (tag === 'br') { runs.push({ text: '\n', ...fmt }); return; }
      if (tag === 'table') return; // iç içe tablo desteklenmiyor
      const isBlock = /^(p|div|h[1-6]|li|ul|ol|blockquote)$/.test(tag);
      collectRuns(ch, runFmt(ch, fmt), runs);
      if (isBlock && idx < kids.length - 1) runs.push({ text: '\n', ...fmt });
    });
  }

  // Kapsayıcının kendi satır içi stilini başlangıç biçimi olarak al (dolgu hariç: o hücreye/paragrafa aittir)
  function baseFmt(el) {
    const f = runFmt(el, { ...BLANK_FMT });
    f.fill = null;
    return f;
  }

  // Son run'daki tek sondaki satır sonu yalnızca yer tutucudur (<p>metin<br></p>); kaldır
  function trimTrailingBreak(runs) {
    const last = runs[runs.length - 1];
    if (last && last.text.endsWith('\n')) {
      last.text = last.text.slice(0, -1);
      if (!last.text) runs.pop();
    }
    return runs;
  }

  function pushBlock(el, opts) {
    const runs = [];
    collectRuns(el, baseFmt(el), runs);
    blocks.push({ runs: trimTrailingBreak(runs.filter((r) => r.text !== '')).map(cleanRun), ...opts });
  }

  function alignOf(el) {
    const a = (el.style && el.style.textAlign) || el.getAttribute('align') || '';
    if (a === 'center' || a === 'right' || a === 'justify') return a;
    return 'left';
  }

  function tableBlock(table) {
    const rows = [];
    let header = table.dataset.header !== '0';
    [...table.rows].forEach((tr) => {
      const cells = [...tr.cells].map((td) => {
        const runs = trimTrailingBreak([]);
        collectRuns(td, baseFmt(td), runs);
        trimTrailingBreak(runs);
        // Satır sonlarına göre paragraflara ayır
        const paras = [{ runs: [], align: alignOf(td) }];
        runs.forEach((r) => {
          const parts = r.text.split('\n');
          parts.forEach((p, i) => {
            if (i > 0) paras.push({ runs: [], align: alignOf(td) });
            if (p) paras[paras.length - 1].runs.push(cleanRun({ ...r, text: p }));
          });
        });
        const cell = { paras, fill: toHex(td.style.backgroundColor) };
        const span = Number(td.getAttribute('colspan') || 1);
        if (span > 1) cell.colspan = span;
        return cell;
      });
      if (cells.length) rows.push(cells);
    });
    if (!rows.length) return;
    if (table.dataset.header === undefined) header = false;
    const firstTd = table.querySelector('td, th');
    const border = (firstTd && toHex(firstTd.style.borderColor || firstTd.style.borderTopColor)) || toHex(table.dataset.border) || '#999999';
    blocks.push({ table: { rows, border, header, style: table.dataset.style || null } });
  }

  function walk(node, inherited) {
    node.childNodes.forEach((ch) => {
      if (ch.nodeType === Node.TEXT_NODE) {
        if (ch.textContent.trim()) {
          // Blok dışında kalan serbest metin
          blocks.push({ runs: [cleanRun({ ...BLANK_FMT, text: ch.textContent })], ...inherited });
        }
        return;
      }
      if (ch.nodeType !== Node.ELEMENT_NODE) return;
      const tag = ch.tagName.toLowerCase();
      if (tag === 'h1' || tag === 'h2' || tag === 'h3') {
        pushBlock(ch, { heading: Number(tag[1]), align: alignOf(ch), ...(inherited.list ? { list: inherited.list } : {}) });
      } else if (tag === 'ul' || tag === 'ol') {
        walk(ch, { list: tag === 'ul' ? 'bullet' : 'number' });
      } else if (tag === 'li') {
        // li içinde blok var mı?
        const hasBlock = [...ch.children].some((c) => /^(p|div|h[1-6]|ul|ol)$/i.test(c.tagName));
        if (hasBlock) walk(ch, inherited);
        else pushBlock(ch, { align: alignOf(ch), list: inherited.list });
      } else if (tag === 'table') {
        tableBlock(ch);
      } else if (tag === 'p' || tag === 'div' || tag === 'blockquote' || /^h[4-6]$/.test(tag)) {
        const hasBlock = [...ch.children].some((c) => /^(p|div|h[1-6]|ul|ol|table)$/i.test(c.tagName));
        if (hasBlock) walk(ch, { ...inherited, align: alignOf(ch) });
        else pushBlock(ch, { align: alignOf(ch), ...(inherited.list ? { list: inherited.list } : {}) });
      } else if (tag === 'br') {
        blocks.push({ runs: [] });
      } else {
        // span, b, i, a vs. doğrudan kökte: tek paragraf olarak al
        pushBlock(ch, { align: inherited.align || 'left', ...(inherited.list ? { list: inherited.list } : {}) });
      }
    });
  }

  walk(root, {});

  // Satır sonları (\n) içeren run'ları ayrı paragraflara böl
  const out = [];
  blocks.forEach((b) => {
    if (b.table || !b.runs.some((r) => r.text.includes('\n'))) { out.push(b); return; }
    let cur = { ...b, runs: [] };
    b.runs.forEach((r) => {
      const parts = r.text.split('\n');
      parts.forEach((p, i) => {
        if (i > 0) { out.push(cur); cur = { ...b, runs: [] }; }
        if (p) cur.runs.push({ ...r, text: p });
      });
    });
    out.push(cur);
  });
  return out;
}

// ===================== Word editörü: .docx XML => HTML =====================

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wChildren = (el, name) => (el ? [...el.children].filter((c) => c.localName === name) : []);
const wChild = (el, name) => wChildren(el, name)[0] || null;
const wVal = (el) => (el ? (el.getAttributeNS(W_NS, 'val') ?? el.getAttribute('w:val')) : null);
const wAttr = (el, name) => (el ? (el.getAttributeNS(W_NS, name) ?? el.getAttribute('w:' + name)) : null);
const wOn = (el) => !!el && !['0', 'false', 'off'].includes((wVal(el) || '').toLowerCase());

function parseNumbering(numXml) {
  const map = {};
  if (!numXml) return map;
  const doc = new DOMParser().parseFromString(numXml, 'application/xml');
  const abstracts = {};
  [...doc.getElementsByTagNameNS(W_NS, 'abstractNum')].forEach((a) => {
    const lvl = wChildren(a, 'lvl').find((l) => wAttr(l, 'ilvl') === '0') || wChild(a, 'lvl');
    const fmt = wVal(wChild(lvl, 'numFmt')) || 'decimal';
    abstracts[wAttr(a, 'abstractNumId')] = fmt === 'bullet' ? 'bullet' : 'number';
  });
  [...doc.getElementsByTagNameNS(W_NS, 'num')].forEach((n) => {
    const ab = wVal(wChild(n, 'abstractNumId'));
    map[wAttr(n, 'numId')] = abstracts[ab] || 'number';
  });
  return map;
}

function docxToHtml(xml, numXml) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('XML ayrıştırılamadı');
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  if (!body) throw new Error('w:body yok');
  const numMap = parseNumbering(numXml);

  function runStyle(rPr) {
    if (!rPr) return { css: [], tags: [] };
    const css = [], tags = [];
    if (wOn(wChild(rPr, 'b'))) tags.push('b');
    if (wOn(wChild(rPr, 'i'))) tags.push('i');
    const u = wChild(rPr, 'u');
    if (u && (wVal(u) || 'single') !== 'none') tags.push('u');
    if (wOn(wChild(rPr, 'strike')) || wOn(wChild(rPr, 'dstrike'))) tags.push('s');
    const color = wVal(wChild(rPr, 'color'));
    if (color && color !== 'auto') css.push(`color:${toHex(color) || '#' + color}`);
    const sz = wVal(wChild(rPr, 'sz'));
    if (sz && Number(sz) / 2 !== DEFAULT_SIZE) css.push(`font-size:${Number(sz) / 2}pt`);
    const fonts = wChild(rPr, 'rFonts');
    let font = wAttr(fonts, 'ascii') || wAttr(fonts, 'hAnsi');
    if (font) {
      if (/ Light$/i.test(font)) { font = font.replace(/ Light$/i, ''); css.push('font-weight:300'); }
      if (font.toLowerCase() !== DEFAULT_FONT.toLowerCase()) css.push(`font-family:'${font.replace(/'/g, '')}'`);
    }
    const hl = wVal(wChild(rPr, 'highlight'));
    const shd = wChild(rPr, 'shd');
    const fill = wAttr(shd, 'fill');
    if (hl && hl !== 'none' && HIGHLIGHT_NAMES[hl]) css.push(`background-color:${HIGHLIGHT_NAMES[hl]}`);
    else if (fill && fill !== 'auto') css.push(`background-color:${toHex(fill) || '#' + fill}`);
    return { css, tags };
  }

  function runsHtml(container) {
    let html = '';
    [...container.children].forEach((ch) => {
      const n = ch.localName;
      if (n === 'r') {
        const { css, tags } = runStyle(wChild(ch, 'rPr'));
        let inner = '';
        [...ch.children].forEach((k) => {
          if (k.localName === 't') inner += escapeHtml(k.textContent);
          else if (k.localName === 'br') inner += '<br>';
          else if (k.localName === 'tab') inner += '&emsp;';
          else if (k.localName === 'sym') inner += '';
        });
        if (!inner) return;
        tags.forEach((t) => { inner = `<${t}>${inner}</${t}>`; });
        if (css.length) inner = `<span style="${css.join(';')}">${inner}</span>`;
        html += inner;
      } else if (n === 'hyperlink' || n === 'ins' || n === 'smartTag' || n === 'sdt' || n === 'sdtContent' || n === 'fldSimple') {
        html += runsHtml(n === 'sdt' ? (wChild(ch, 'sdtContent') || ch) : ch);
      }
    });
    return html;
  }

  function paragraphInfo(p) {
    const pPr = wChild(p, 'pPr');
    const style = wVal(wChild(pPr, 'pStyle')) || '';
    let heading = 0;
    const hm = style.match(/^(?:Heading|Balk|Baslik)(\d)$/i);
    if (hm) heading = Math.min(3, Number(hm[1]));
    else if (/^Title$/i.test(style)) heading = 1;
    const jc = wVal(wChild(pPr, 'jc')) || '';
    const align = jc === 'center' ? 'center' : (jc === 'right' || jc === 'end') ? 'right' : jc === 'both' ? 'justify' : '';
    const numPr = wChild(pPr, 'numPr');
    const numId = numPr ? wVal(wChild(numPr, 'numId')) : null;
    const list = numId && numId !== '0' ? (numMap[numId] || 'number') : null;
    return { heading, align, list };
  }

  function paragraphHtml(p) {
    const { heading, align } = paragraphInfo(p);
    const inner = runsHtml(p) || '<br>';
    const tag = heading ? `h${heading}` : 'p';
    const st = align ? ` style="text-align:${align}"` : '';
    return `<${tag}${st}>${inner}</${tag}>`;
  }

  function tableHtml(tbl) {
    const tblPr = wChild(tbl, 'tblPr');
    const borders = wChild(tblPr, 'tblBorders');
    let border = '#999999';
    if (borders) {
      const first = [...borders.children].find((b) => wAttr(b, 'color') && wAttr(b, 'color') !== 'auto');
      if (first) border = toHex(wAttr(first, 'color')) || border;
    }
    let html = `<table class="wtbl" data-border="${border}" style="border-collapse:collapse;width:100%">`;
    let header = false;
    wChildren(tbl, 'tr').forEach((tr, ri) => {
      const trPr = wChild(tr, 'trPr');
      if (ri === 0 && trPr && wChild(trPr, 'tblHeader')) header = true;
      html += '<tr>';
      wChildren(tr, 'tc').forEach((tc) => {
        const tcPr = wChild(tc, 'tcPr');
        const fill = wAttr(wChild(tcPr, 'shd'), 'fill');
        const span = Number(wVal(wChild(tcPr, 'gridSpan')) || 1);
        const css = [`border:1px solid ${border}`, 'padding:4px 8px'];
        if (fill && fill !== 'auto') css.push(`background-color:${toHex(fill) || '#' + fill}`);
        const paras = wChildren(tc, 'p').map((p) => runsHtml(p));
        const inner = paras.join('<br>') || '<br>';
        html += `<td${span > 1 ? ` colspan="${span}"` : ''} style="${css.join(';')}">${inner}</td>`;
      });
      html += '</tr>';
    });
    html += '</table>';
    return html.replace('<table ', `<table data-header="${header ? 1 : 0}" `);
  }

  let out = '';
  let listOpen = null; // 'bullet' | 'number'
  const closeList = () => { if (listOpen) { out += listOpen === 'bullet' ? '</ul>' : '</ol>'; listOpen = null; } };
  function walkBody(container) {
    [...container.children].forEach((ch) => {
      const n = ch.localName;
      if (n === 'p') {
        const info = paragraphInfo(ch);
        if (info.list) {
          if (listOpen !== info.list) { closeList(); listOpen = info.list; out += listOpen === 'bullet' ? '<ul>' : '<ol>'; }
          const st = info.align ? ` style="text-align:${info.align}"` : '';
          out += `<li${st}>${runsHtml(ch) || '<br>'}</li>`;
        } else {
          closeList();
          out += paragraphHtml(ch);
        }
      } else if (n === 'tbl') {
        closeList();
        out += tableHtml(ch) + '<p><br></p>';
      } else if (n === 'sdt') {
        walkBody(wChild(ch, 'sdtContent') || ch);
      }
    });
  }
  walkBody(body);
  closeList();
  return out || '<p><br></p>';
}

// mammoth gibi dış kaynaklardan gelen düz tablolara düzenlenebilir görünüm ver
function decorateForeignTable(t) {
  t.classList.add('wtbl');
  t.style.borderCollapse = 'collapse';
  [...t.querySelectorAll('td, th')].forEach((td) => {
    if (!td.style.border) td.style.border = '1px solid #999999';
    if (!td.style.padding) td.style.padding = '4px 8px';
  });
}

// ===================== Word editörü: araç çubuğu =====================

function exec(cmd) {
  editor.focus();
  document.execCommand('styleWithCSS', false, false);
  document.execCommand(cmd, false, null);
  setDirty(true);
  refreshToolbar();
}

function selectionElement() {
  const s = window.getSelection();
  if (!s.rangeCount) return null;
  const n = s.anchorNode;
  if (!n) return null;
  const el = n.nodeType === Node.TEXT_NODE ? n.parentElement : n;
  return el && editor.contains(el) ? el : null;
}

function refreshToolbar() {
  document.querySelectorAll('#word [data-cmd]').forEach((btn) => {
    const cmd = btn.dataset.cmd;
    if (['undo', 'redo'].includes(cmd)) return;
    let on = false;
    try { on = document.queryCommandState(cmd); } catch { /* yoksay */ }
    btn.classList.toggle('active', on);
  });
  // Paragraf stili
  let block = 'p';
  try {
    const v = (document.queryCommandValue('formatBlock') || '').toLowerCase();
    if (/^h[1-3]$/.test(v)) block = v;
  } catch { /* yoksay */ }
  $('#blockStyle').value = block;

  // Yazı tipi / boyut / ince / renkler
  const el = selectionElement();
  if (el) {
    const cs = getComputedStyle(el);
    const fam = firstFamily(cs.fontFamily) || '';
    setSelectValue($('#wFont'), FONTS.find((f) => f.toLowerCase() === fam.toLowerCase()) || '');
    const pt = Math.round(parseFloat(cs.fontSize) * 0.75);
    setSelectValue($('#wSize'), FONT_SIZES.includes(pt) ? pt : '');
    $('[data-wlight]').classList.toggle('active', Number(cs.fontWeight) <= 300);
    $('#wColor .bar').style.background = cs.color;
    // Arka plan: en yakın dolgulu ata
    let bg = null, p = el;
    while (p && p !== editor) { bg = toHex(p.style.backgroundColor); if (bg) break; p = p.parentElement; }
    $('#wFill .bar').style.background = bg || '#fff2cc';
  }
}

// Seçili metne satır içi stil uygula: aralıktaki her metin düğümünü stil verilen bir span ile sarar
// (execCommand'ın aynı özellikteki önceki stilleri silmesi sorununu önler)
function wordApplySpan(styles) {
  editor.focus();
  const s = window.getSelection();
  if (!s.rangeCount || s.isCollapsed) { showStatus('Önce metni seçin'); return; }
  const range = s.getRangeAt(0);
  if (!editor.contains(range.commonAncestorContainer)) return;
  // Sınırlardaki metin düğümlerini böl
  if (range.startContainer.nodeType === Node.TEXT_NODE && range.startOffset > 0 && range.startOffset < range.startContainer.length) {
    const after = range.startContainer.splitText(range.startOffset);
    range.setStart(after, 0);
  }
  if (range.endContainer.nodeType === Node.TEXT_NODE && range.endOffset > 0 && range.endOffset < range.endContainer.length) {
    range.endContainer.splitText(range.endOffset);
  }
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes = [];
  while (walker.nextNode()) {
    const n = walker.currentNode;
    if (n.textContent === '' || !range.intersectsNode(n)) continue;
    // Yalnızca sınır dışı kalan tam düğümleri at
    if (n === range.startContainer && range.startOffset >= n.length) continue;
    if (n === range.endContainer && range.endOffset === 0) continue;
    nodes.push(n);
  }
  if (!nodes.length) return;
  const wrapped = nodes.map((n) => {
    const parent = n.parentElement;
    if (parent && parent.tagName === 'SPAN' && parent.childNodes.length === 1 && parent !== editor) {
      Object.assign(parent.style, styles);
      return parent;
    }
    const span = document.createElement('span');
    Object.assign(span.style, styles);
    n.replaceWith(span);
    span.appendChild(n);
    return span;
  });
  const nr = document.createRange();
  nr.setStartBefore(wrapped[0]);
  nr.setEndAfter(wrapped[wrapped.length - 1]);
  s.removeAllRanges();
  s.addRange(nr);
  setDirty(true);
  refreshToolbar();
}

function wordCss(cmd, value) {
  editor.focus();
  document.execCommand('styleWithCSS', false, true);
  document.execCommand(cmd, false, value);
  setDirty(true);
  refreshToolbar();
}

$('#blockStyle').addEventListener('change', (e) => {
  editor.focus();
  document.execCommand('formatBlock', false, e.target.value);
  setDirty(true);
  refreshToolbar();
});

fillSelect($('#wFont'), FONTS, (o, v) => { o.style.fontFamily = `"${v}"`; });
fillSelect($('#wSize'), FONT_SIZES);
$('#wFont').addEventListener('change', (e) => { if (e.target.value) wordCss('fontName', e.target.value); });
$('#wSize').addEventListener('change', (e) => { if (e.target.value) wordApplySpan({ fontSize: `${e.target.value}pt` }); });
$('[data-wlight]').addEventListener('click', () => {
  const el = selectionElement();
  const isLight = el && Number(getComputedStyle(el).fontWeight) <= 300;
  wordApplySpan({ fontWeight: isLight ? '400' : '300' });
});
$('#wColor').addEventListener('click', (e) => {
  if (popupSuppress === 'wColor') { popupSuppress = null; return; }
  const rc = e.currentTarget.getBoundingClientRect();
  const el = selectionElement();
  showPalette(rc.left, rc.bottom + 2, (hex) => wordCss('foreColor', hex || '#222222'), { owner: 'wColor', title: 'Yazı rengi', noneLabel: 'Varsayılan', current: el ? toHex(getComputedStyle(el).color) : null });
});
$('#wFill').addEventListener('click', (e) => {
  if (popupSuppress === 'wFill') { popupSuppress = null; return; }
  const rc = e.currentTarget.getBoundingClientRect();
  showPalette(rc.left, rc.bottom + 2, (hex) => wordCss('hiliteColor', hex || 'transparent'), { owner: 'wFill', title: 'Vurgu rengi', noneLabel: 'Vurgu yok' });
});

editor.addEventListener('input', () => setDirty(true));
editor.addEventListener('keyup', refreshToolbar);
editor.addEventListener('mouseup', refreshToolbar);
editor.addEventListener('paste', (e) => {
  // Düz metin yapıştır (dış biçimlendirme karmaşasını engelle)
  e.preventDefault();
  const text = (e.clipboardData || window.clipboardData).getData('text/plain');
  document.execCommand('insertText', false, text);
});

// ===================== Word editörü: tablolar =====================

function caretCell() {
  const el = selectionElement();
  return el ? el.closest('#editor td, #editor th') : null;
}

function placeCaret(el, selectAll = false) {
  const range = document.createRange();
  range.selectNodeContents(el);
  if (!selectAll) range.collapse(true);
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(range);
  editor.focus();
}

function applyWordTableStyle(table, key, header) {
  const st = TABLE_STYLES[key] || TABLE_STYLES.plain;
  if (header === undefined) header = table.dataset.header !== '0';
  table.classList.add('wtbl');
  table.dataset.style = key;
  table.dataset.header = header ? '1' : '0';
  table.dataset.border = st.border;
  table.style.borderCollapse = 'collapse';
  if (!table.style.width) table.style.width = '100%';
  [...table.rows].forEach((tr, i) => {
    [...tr.cells].forEach((td) => {
      td.style.border = `1px solid ${st.border}`;
      td.style.padding = '4px 8px';
      if (i === 0 && header && st.head) {
        td.style.backgroundColor = st.head;
        td.style.color = '#ffffff';
        td.style.fontWeight = 'bold';
      } else {
        const dataIdx = header ? i - 1 : i;
        td.style.backgroundColor = st.stripe && dataIdx % 2 === 1 ? st.stripe : '';
        td.style.color = '';
        td.style.fontWeight = '';
      }
    });
  });
  setDirty(true);
}

function buildTableHtml(rows, cols) {
  let html = '<table class="wtbl" id="__newtbl" style="border-collapse:collapse;width:100%">';
  for (let r = 0; r < rows; r++) {
    html += '<tr>';
    for (let c = 0; c < cols; c++) html += '<td style="border:1px solid #999;padding:4px 8px"><br></td>';
    html += '</tr>';
  }
  return html + '</table><p><br></p>';
}

const tableDlg = $('#tableDlg');
fillSelect($('#tblStyle'), Object.keys(TABLE_STYLES), (o, k) => { o.textContent = TABLE_STYLES[k].name; });

function insertWordTable() {
  editor.focus();
  const s = window.getSelection();
  const saved = s.rangeCount ? s.getRangeAt(0).cloneRange() : null;
  const onClose = () => {
    tableDlg.removeEventListener('close', onClose);
    if (tableDlg.returnValue !== 'ok') { editor.focus(); return; }
    const rows = Math.max(1, Math.min(50, Number($('#tblRows').value) || 3));
    const cols = Math.max(1, Math.min(20, Number($('#tblCols').value) || 3));
    const styleKey = $('#tblStyle').value || 'blue';
    const header = $('#tblHeader').checked;
    editor.focus();
    if (saved) { s.removeAllRanges(); s.addRange(saved); }
    // İmleç bir tablo hücresindeyse tabloyu tablonun ardına ekle
    const inCell = caretCell();
    if (inCell) {
      const tbl = inCell.closest('table');
      const after = document.createElement('p');
      after.innerHTML = '<br>';
      tbl.after(after);
      placeCaret(after);
    }
    document.execCommand('insertHTML', false, buildTableHtml(rows, cols));
    const t = $('#__newtbl');
    if (t) {
      t.removeAttribute('id');
      applyWordTableStyle(t, styleKey, header);
      placeCaret(t.rows[0].cells[0]);
    }
    setDirty(true);
  };
  tableDlg.addEventListener('close', onClose);
  tableDlg.returnValue = '';
  tableDlg.showModal();
}

function wordTableItems(td) {
  const table = td.closest('table');
  const tr = td.parentElement;
  const ri = tr.rowIndex, ci = td.cellIndex;
  const restyle = () => { if (table.dataset.style) applyWordTableStyle(table, table.dataset.style); else decorateForeignTable(table); setDirty(true); };
  const newRow = (ref) => {
    const n = document.createElement('tr');
    [...ref.cells].forEach((cell) => {
      const nc = document.createElement('td');
      nc.setAttribute('style', cell.getAttribute('style') || '');
      nc.style.backgroundColor = ''; nc.style.color = ''; nc.style.fontWeight = '';
      if (cell.colSpan > 1) nc.colSpan = cell.colSpan;
      nc.innerHTML = '<br>';
      n.appendChild(nc);
    });
    return n;
  };
  const items = [
    { label: 'Üste satır ekle', action: () => { const n = newRow(tr); tr.before(n); restyle(); placeCaret(n.cells[Math.min(ci, n.cells.length - 1)]); } },
    { label: 'Alta satır ekle', action: () => { const n = newRow(tr); tr.after(n); restyle(); placeCaret(n.cells[Math.min(ci, n.cells.length - 1)]); } },
    { label: 'Sola sütun ekle', action: () => { [...table.rows].forEach((row) => { const ref = row.cells[Math.min(ci, row.cells.length - 1)]; const nc = ref.cloneNode(false); nc.innerHTML = '<br>'; ref.before(nc); }); restyle(); placeCaret(tr.cells[ci]); } },
    { label: 'Sağa sütun ekle', action: () => { [...table.rows].forEach((row) => { const ref = row.cells[Math.min(ci, row.cells.length - 1)]; const nc = ref.cloneNode(false); nc.innerHTML = '<br>'; ref.after(nc); }); restyle(); placeCaret(tr.cells[ci + 1]); } },
    { sep: true },
    { label: 'Satırı sil', disabled: table.rows.length <= 1, action: () => { const next = tr.nextElementSibling || tr.previousElementSibling; tr.remove(); restyle(); if (next) placeCaret(next.cells[Math.min(ci, next.cells.length - 1)]); } },
    { label: 'Sütunu sil', disabled: tr.cells.length <= 1, action: () => { [...table.rows].forEach((row) => { if (row.cells[ci]) row.cells[ci].remove(); }); restyle(); const cell = tr.cells[Math.min(ci, tr.cells.length - 1)]; if (cell) placeCaret(cell); } },
    { sep: true },
  ];
  Object.entries(TABLE_STYLES).forEach(([k, st]) => {
    items.push({ label: `Stil: ${st.name}`, hint: table.dataset.style === k ? '✓' : '', action: () => applyWordTableStyle(table, k) });
  });
  items.push({ label: table.dataset.header === '0' ? 'Başlık satırını aç' : 'Başlık satırını kapat', action: () => applyWordTableStyle(table, table.dataset.style || 'plain', table.dataset.header === '0') });
  items.push({ sep: true });
  items.push({ label: 'Hücre rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    showPalette(rc.left, rc.bottom, (hex) => { td.style.backgroundColor = hex || ''; setDirty(true); }, { title: 'Hücre dolgu rengi', current: toHex(td.style.backgroundColor) });
  } });
  items.push({ label: 'Satır rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    showPalette(rc.left, rc.bottom, (hex) => { [...tr.cells].forEach((c) => { c.style.backgroundColor = hex || ''; }); setDirty(true); }, { title: 'Satır dolgu rengi' });
  } });
  items.push({ label: 'Hücre yazı rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    showPalette(rc.left, rc.bottom, (hex) => { td.style.color = hex || ''; setDirty(true); }, { title: 'Hücre yazı rengi', noneLabel: 'Varsayılan' });
  } });
  items.push({ sep: true });
  items.push({ label: 'Tabloyu sil', action: () => { const p = document.createElement('p'); p.innerHTML = '<br>'; table.replaceWith(p); placeCaret(p); setDirty(true); } });
  return items;
}

function openWordTableMenu(btn) {
  const rc = btn.getBoundingClientRect();
  const td = caretCell();
  const items = [{ label: 'Tablo ekle…', hint: 'satır × sütun, renkli stil', action: insertWordTable }];
  if (td) { items.push({ sep: true }); items.push(...wordTableItems(td)); }
  else {
    items.push({ sep: true });
    ['blue', 'green', 'orange', 'gray'].forEach((k) => {
      items.push({ label: `Hızlı: 3×3 ${TABLE_STYLES[k].name} tablo`, action: () => {
        editor.focus();
        document.execCommand('insertHTML', false, buildTableHtml(3, 3));
        const t = $('#__newtbl');
        if (t) { t.removeAttribute('id'); applyWordTableStyle(t, k, true); placeCaret(t.rows[0].cells[0]); }
      } });
    });
  }
  showMenu(items, rc.left, rc.bottom + 2, 'wtable');
}

editor.addEventListener('contextmenu', (e) => {
  const td = e.target.closest('td, th');
  if (!td) return;
  e.preventDefault();
  placeCaretAtPoint(e);
  showMenu(wordTableItems(td), e.clientX, e.clientY);
});

function placeCaretAtPoint(e) {
  const s = window.getSelection();
  if (s.rangeCount && !s.isCollapsed) return; // seçimi bozma
  const pos = document.caretPositionFromPoint ? document.caretPositionFromPoint(e.clientX, e.clientY) : null;
  if (pos) {
    const range = document.createRange();
    range.setStart(pos.offsetNode, pos.offset);
    range.collapse(true);
    s.removeAllRanges();
    s.addRange(range);
  } else if (document.caretRangeFromPoint) {
    const range = document.caretRangeFromPoint(e.clientX, e.clientY);
    if (range) { s.removeAllRanges(); s.addRange(range); }
  }
}

// Tabloda Tab ile hücreler arası geçiş, son hücrede yeni satır
editor.addEventListener('keydown', (e) => {
  if (e.key !== 'Tab') return;
  const td = caretCell();
  if (!td) return;
  e.preventDefault();
  const tr = td.parentElement;
  const table = td.closest('table');
  let next;
  if (e.shiftKey) {
    next = td.previousElementSibling || (tr.previousElementSibling && tr.previousElementSibling.cells[tr.previousElementSibling.cells.length - 1]);
  } else {
    next = td.nextElementSibling || (tr.nextElementSibling && tr.nextElementSibling.cells[0]);
    if (!next) {
      const n = document.createElement('tr');
      [...tr.cells].forEach((cell) => { const nc = cell.cloneNode(false); nc.innerHTML = '<br>'; n.appendChild(nc); });
      tr.after(n);
      if (table.dataset.style) applyWordTableStyle(table, table.dataset.style);
      next = n.cells[0];
      setDirty(true);
    }
  }
  if (next) placeCaret(next, true);
});

// ===================== Excel editörü: veri modeli =====================

function colName(c) {
  let s = '';
  c += 1;
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}
function colIndex(name) {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function toNumMap(obj) {
  const out = {};
  Object.entries(obj || {}).forEach(([k, v]) => { const n = Number(v); if (n > 0) out[Number(k)] = Math.round(n); });
  return out;
}

function loadSheets(sheets) {
  state.sheets = (sheets && sheets.length ? sheets : [{ name: 'Sayfa1', data: [] }]).map((s) => ({
    name: s.name,
    data: (s.data || []).map((row) => row.map((v) => (v === null || v === undefined ? '' : String(v)))),
    colW: toNumMap(s.colWidths),
    rowH: toNumMap(s.rowHeights),
    fmt: { ...(s.fmt || {}) },
    queries: (s.queries || []).map((q) => ({ ...q, ref: q.ref ? { ...q.ref } : null })),
    validations: (s.validations || []).filter((v) => v && v.ref).map((v) => ({ ...v, ref: { ...v.ref } })),
  }));
  state.activeSheet = 0;
  state.sel = { r: 0, c: 0 };
  state.range = null;
  state.rangeEnd = null;
  state.view = { rows: MIN_ROWS, cols: MIN_COLS };
  invalidateCalc();
  resetHistory();
  renderTabs();
  renderGrid();
}

// ===================== Excel: geri al / yinele =====================
// Her işlemden önce sayfaların anlık görüntüsü alınır. Aynı hücrede yazmaya devam etmek,
// bir sürükleme (genişlik/yükseklik) ya da aynı anda yapılan toplu değişiklik (yapıştır,
// doldur, tümünü değiştir) tek adım sayılır.
const HISTORY_MAX = 60;
const history = { undo: [], redo: [], lastKey: null, burst: false, typing: false, restoring: false };

function xlSnapshot() {
  return { sheets: structuredClone(state.sheets), activeSheet: state.activeSheet, sel: { ...state.sel } };
}

function beginOp(key = null) {
  if (state.mode !== 'excel' || history.restoring) return;
  if (history.burst) { history.burstCount++; return; }
  if (key && key === history.lastKey) return;
  history.lastKey = key;
  history.undo.push(xlSnapshot());
  if (history.undo.length > HISTORY_MAX) history.undo.shift();
  history.redo = [];
  history.burst = true;
  history.burstCount = 1;
  queueMicrotask(() => {
    history.burst = false;
    if (history.burstCount > 1) history.lastKey = null; // toplu işlem: sonraki yazma ayrı adım olsun
  });
  updateUndoButtons();
}

function endOpGroup() { history.lastKey = null; }

function resetHistory() {
  history.undo = [];
  history.redo = [];
  history.lastKey = null;
  updateUndoButtons();
}

function updateUndoButtons() {
  const u = $('#xlUndo'), r = $('#xlRedo');
  if (u) u.disabled = history.undo.length === 0;
  if (r) r.disabled = history.redo.length === 0;
}

function xlRestore(snap) {
  history.restoring = true;
  state.sheets = structuredClone(snap.sheets);
  state.activeSheet = Math.min(snap.activeSheet, state.sheets.length - 1);
  state.range = null;
  state.rangeEnd = null;
  invalidateCalc();
  setDirty(true);
  renderTabs();
  renderGrid();
  selectCell(snap.sel.r, snap.sel.c);
  history.restoring = false;
  history.lastKey = null;
  updateUndoButtons();
  if (find.open) runFind(find.idx >= 0 ? find.idx : null);
}

function xlUndo() {
  if (!history.undo.length) { showStatus('Geri alınacak işlem yok', 1000); return; }
  const snap = history.undo.pop();
  history.redo.push(xlSnapshot());
  xlRestore(snap);
}

function xlRedo() {
  if (!history.redo.length) { showStatus('Yinelenecek işlem yok', 1000); return; }
  const snap = history.redo.pop();
  history.undo.push(xlSnapshot());
  xlRestore(snap);
}

function sheet() { return state.sheets[state.activeSheet]; }
function currentData() { return sheet().data; }

function usedDims() {
  const data = currentData();
  let cols = 0;
  data.forEach((row) => { if (row.length > cols) cols = row.length; });
  return { rows: data.length, cols };
}

function dims() {
  const used = usedDims();
  return {
    rows: Math.min(MAX_ROWS, Math.max(state.view.rows, used.rows + 5)),
    cols: Math.min(MAX_COLS, Math.max(state.view.cols, used.cols + 3)),
  };
}

function colWidth(c) { return sheet().colW[c] || DEF_COL_W; }
function rowHeight(r) { return sheet().rowH[r] || DEF_ROW_H; }

function getCell(r, c) {
  const data = currentData();
  return (data[r] && data[r][c]) || '';
}

function setCell(r, c, v) {
  const data = currentData();
  v = v === null || v === undefined ? '' : String(v);
  const old = (data[r] && data[r][c]) || '';
  if (old === v) return;
  beginOp(history.typing ? `cell:${r},${c}` : null);
  while (data.length <= r) data.push([]);
  while (data[r].length <= c) data[r].push('');
  data[r][c] = v; setDirty(true); invalidateCalc();
}

// --- Hücre biçimleri: sheet.fmt["r,c"] = {b,i,u,s,light,font,size,color,fill,align,border} ---

function fmtKey(r, c) { return `${r},${c}`; }
function getFmt(r, c) { return sheet().fmt[fmtKey(r, c)] || null; }

function setFmt(r, c, patch) {
  beginOp();
  const sh = sheet();
  const k = fmtKey(r, c);
  const cur = { ...(sh.fmt[k] || {}) };
  Object.entries(patch).forEach(([p, v]) => {
    if (v === null || v === undefined || v === false || v === '') delete cur[p]; else cur[p] = v;
  });
  if (Object.keys(cur).length) sh.fmt[k] = cur; else delete sh.fmt[k];
  setDirty(true);
}

function replaceFmt(r, c, f) {
  beginOp();
  const sh = sheet();
  const k = fmtKey(r, c);
  if (f && Object.keys(f).length) sh.fmt[k] = { ...f }; else delete sh.fmt[k];
  setDirty(true);
}

// Biçim anahtarlarını yeni konumlara taşır; fn(r,c) => [r2,c2] ya da null (silindi)
function remapFmt(sh, fn) {
  const out = {};
  Object.entries(sh.fmt).forEach(([k, v]) => {
    const [r, c] = k.split(',').map(Number);
    const to = fn(r, c);
    if (to) out[fmtKey(to[0], to[1])] = v;
  });
  sh.fmt = out;
}

function maxFmtIndex(sh, which) {
  let m = -1;
  Object.keys(sh.fmt).forEach((k) => { const v = Number(k.split(',')[which]); if (v > m) m = v; });
  return m;
}

// --- Satır / sütun yapısal işlemleri ---

// Haritadaki (ör. sütun genişlikleri) indeksleri ekleme/silmeye göre kaydırır
function shiftMap(map, at, n) {
  const out = {};
  Object.entries(map).forEach(([k, v]) => {
    const i = Number(k);
    if (n > 0) out[i >= at ? i + n : i] = v;              // ekleme
    else if (i < at) out[i] = v;                          // silme: öncekiler sabit
    else if (i >= at - n) out[i + n] = v;                 // silinenlerden sonrakiler kayar
  });
  return out;
}

// order[yeniIndeks] = eskiIndeks
function permuteMap(map, order) {
  const out = {};
  order.forEach((oldIdx, newIdx) => { if (map[oldIdx] != null) out[newIdx] = map[oldIdx]; });
  return out;
}

function insertRows(at, n = 1) {
  beginOp();
  const sh = sheet();
  if (at < sh.data.length) sh.data.splice(at, 0, ...Array.from({ length: n }, () => []));
  sh.rowH = shiftMap(sh.rowH, at, n);
  remapFmt(sh, (r, c) => [r >= at ? r + n : r, c]);
  shiftQueries(sh, 'r', at, n);
  state.view.rows = Math.min(MAX_ROWS, Math.max(state.view.rows, at + n + 5));
  setDirty(true); invalidateCalc();
}

function deleteRows(at, n = 1) {
  beginOp();
  const sh = sheet();
  if (at < sh.data.length) sh.data.splice(at, n);
  sh.rowH = shiftMap(sh.rowH, at, -n);
  remapFmt(sh, (r, c) => (r < at ? [r, c] : r >= at + n ? [r - n, c] : null));
  shiftQueries(sh, 'r', at, -n);
  setDirty(true); invalidateCalc();
}

function insertCols(at, n = 1) {
  beginOp();
  const sh = sheet();
  sh.data.forEach((row) => { if (row.length > at) row.splice(at, 0, ...Array.from({ length: n }, () => '')); });
  sh.colW = shiftMap(sh.colW, at, n);
  remapFmt(sh, (r, c) => [r, c >= at ? c + n : c]);
  shiftQueries(sh, 'c', at, n);
  state.view.cols = Math.min(MAX_COLS, Math.max(state.view.cols, at + n + 3));
  setDirty(true); invalidateCalc();
}

function deleteCols(at, n = 1) {
  beginOp();
  const sh = sheet();
  sh.data.forEach((row) => { if (row.length > at) row.splice(at, n); });
  sh.colW = shiftMap(sh.colW, at, -n);
  remapFmt(sh, (r, c) => (c < at ? [r, c] : c >= at + n ? [r, c - n] : null));
  shiftQueries(sh, 'c', at, -n);
  setDirty(true); invalidateCalc();
}

function clearRows(at, n) {
  beginOp();
  const data = currentData();
  for (let r = at; r < at + n && r < data.length; r++) data[r] = [];
  setDirty(true); invalidateCalc();
}

function clearCols(at, n) {
  beginOp();
  currentData().forEach((row) => { for (let c = at; c < at + n && c < row.length; c++) row[c] = ''; });
  setDirty(true); invalidateCalc();
}

// [from, from+count) bloğunu `to` boşluğuna taşır (to: 0..toplam). Yeni başlangıç indeksini döndürür, taşıma olmazsa -1.
function moveCols(from, count, to) {
  if (to >= from && to <= from + count) return -1;
  beginOp();
  const sh = sheet();
  const keys = Object.keys(sh.colW).map((k) => Number(k) + 1);
  const n = Math.max(dims().cols, from + count, to, maxFmtIndex(sh, 1) + 1, ...keys);
  const order = [];
  for (let i = 0; i < n; i++) if (i < from || i >= from + count) order.push(i);
  const insertAt = to > from ? to - count : to;
  const block = Array.from({ length: count }, (_, i) => from + i);
  order.splice(insertAt, 0, ...block);
  sh.data.forEach((row) => {
    if (row.length === 0) return;
    const next = order.map((o) => (row[o] === undefined ? '' : row[o]));
    row.length = 0;
    row.push(...next);
  });
  sh.colW = permuteMap(sh.colW, order);
  const inv = [];
  order.forEach((o, i) => { inv[o] = i; });
  remapFmt(sh, (r, c) => [r, inv[c] === undefined ? c : inv[c]]);
  setDirty(true); invalidateCalc();
  return insertAt;
}

function moveRows(from, count, to) {
  if (to >= from && to <= from + count) return -1;
  beginOp();
  const sh = sheet();
  const keys = Object.keys(sh.rowH).map((k) => Number(k) + 1);
  const n = Math.max(dims().rows, from + count, to, maxFmtIndex(sh, 0) + 1, ...keys);
  const order = [];
  for (let i = 0; i < n; i++) if (i < from || i >= from + count) order.push(i);
  const insertAt = to > from ? to - count : to;
  const block = Array.from({ length: count }, (_, i) => from + i);
  order.splice(insertAt, 0, ...block);
  sh.data = order.map((o) => sh.data[o] || []);
  sh.rowH = permuteMap(sh.rowH, order);
  const inv = [];
  order.forEach((o, i) => { inv[o] = i; });
  remapFmt(sh, (r, c) => [inv[r] === undefined ? r : inv[r], c]);
  setDirty(true); invalidateCalc();
  return insertAt;
}

// ===================== Excel editörü: formül hesaplama =====================

const calcCache = new Map();
let calcDirty = false;
function invalidateCalc() { calcCache.clear(); calcDirty = true; }

class CalcError extends Error { constructor(code) { super(code); this.code = code; } }
const ERR = (code) => ({ err: code });
const isErr = (v) => !!v && typeof v === 'object' && 'err' in v;
const isRange = (v) => !!v && typeof v === 'object' && 'cells' in v;

const FUNC_ALIASES = {
  TOPLA: 'SUM', ORTALAMA: 'AVERAGE', MİN: 'MIN', MAK: 'MAX', MAKS: 'MAX', SAY: 'COUNT', BAĞ_DEĞ_DOLU_SAY: 'COUNTA',
  YUVARLA: 'ROUND', MUTLAK: 'ABS', KAREKÖK: 'SQRT', ÇARPIM: 'PRODUCT', EĞER: 'IF', UZUNLUK: 'LEN', BİRLEŞTİR: 'CONCAT',
  BUGÜN: 'TODAY', KUVVET: 'POWER', MOD: 'MOD', TAMSAYI: 'INT', VE: 'AND', YADA: 'OR', DEĞİL: 'NOT',
};

// Tüm değerleri (aralıklar dahil) düz listeye aç
function flatten(args) {
  const out = [];
  args.forEach((a) => {
    if (isRange(a)) a.cells.forEach((row) => row.forEach((v) => out.push(v)));
    else out.push(a);
  });
  return out;
}
function nums(args) {
  const out = [];
  flatten(args).forEach((v) => {
    if (isErr(v)) throw new CalcError(v.err);
    if (typeof v === 'number') out.push(v);
    else if (typeof v === 'boolean') out.push(v ? 1 : 0);
    else if (typeof v === 'string') { const n = parseNum(v); if (n !== null) out.push(n); }
  });
  return out;
}
function scalar(v) {
  if (isRange(v)) {
    if (v.cells.length === 1 && v.cells[0].length === 1) return v.cells[0][0];
    throw new CalcError('#DEĞER!');
  }
  return v;
}
function toNum(v) {
  v = scalar(v);
  if (isErr(v)) throw new CalcError(v.err);
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = parseNum(v);
  if (n === null) throw new CalcError('#DEĞER!');
  return n;
}
function toStr(v) {
  v = scalar(v);
  if (isErr(v)) throw new CalcError(v.err);
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return fmtNum(v);
  if (typeof v === 'boolean') return v ? 'DOĞRU' : 'YANLIŞ';
  return String(v);
}
function truthy(v) {
  v = scalar(v);
  if (isErr(v)) throw new CalcError(v.err);
  if (typeof v === 'string') { const n = parseNum(v); return n !== null ? n !== 0 : v !== ''; }
  return !!v;
}

const FUNCS = {
  SUM: (a) => nums(a).reduce((x, y) => x + y, 0),
  AVERAGE: (a) => { const n = nums(a); if (!n.length) throw new CalcError('#SAYI/0!'); return n.reduce((x, y) => x + y, 0) / n.length; },
  MIN: (a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
  MAX: (a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (a) => nums(a).length,
  COUNTA: (a) => flatten(a).filter((v) => v !== null && v !== undefined && v !== '').length,
  PRODUCT: (a) => nums(a).reduce((x, y) => x * y, 1),
  ROUND: (a) => { const v = toNum(a[0]); const d = a.length > 1 ? toNum(a[1]) : 0; const m = 10 ** d; return Math.round(v * m) / m; },
  INT: (a) => Math.floor(toNum(a[0])),
  ABS: (a) => Math.abs(toNum(a[0])),
  SQRT: (a) => { const v = toNum(a[0]); if (v < 0) throw new CalcError('#SAYI!'); return Math.sqrt(v); },
  POWER: (a) => toNum(a[0]) ** toNum(a[1]),
  MOD: (a) => { const d = toNum(a[1]); if (d === 0) throw new CalcError('#SAYI/0!'); return toNum(a[0]) - d * Math.floor(toNum(a[0]) / d); },
  IF: (a) => (truthy(a[0]) ? (a.length > 1 ? scalar(a[1]) : true) : (a.length > 2 ? scalar(a[2]) : false)),
  AND: (a) => flatten(a).every((v) => truthy(v)),
  OR: (a) => flatten(a).some((v) => truthy(v)),
  NOT: (a) => !truthy(a[0]),
  LEN: (a) => toStr(a[0]).length,
  CONCAT: (a) => flatten(a).map((v) => toStr(v)).join(''),
  CONCATENATE: (a) => flatten(a).map((v) => toStr(v)).join(''),
  TODAY: () => { const d = new Date(); return `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`; },
};

function tokenize(src) {
  const toks = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === ' ' || ch === '\t') { i++; continue; }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(src[i + 1] || ''))) {
      let j = i;
      while (j < src.length && /[0-9.]/.test(src[j])) j++;
      if (/[eE]/.test(src[j] || '') && /[0-9+-]/.test(src[j + 1] || '')) { j += 2; while (j < src.length && /[0-9]/.test(src[j])) j++; }
      toks.push({ t: 'num', v: parseFloat(src.slice(i, j)) });
      i = j; continue;
    }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < src.length) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      toks.push({ t: 'str', v: s });
      i = j + 1; continue;
    }
    if (/[A-Za-z_$À-ɏİıŞşĞğ]/.test(ch)) {
      let j = i;
      while (j < src.length && /[A-Za-z0-9_$.À-ɏİıŞşĞğ]/.test(src[j])) j++;
      const w = src.slice(i, j);
      i = j;
      let k = i;
      while (src[k] === ' ') k++;
      if (src[k] === '(') { toks.push({ t: 'fn', v: w.toUpperCase() }); i = k; continue; }
      if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(w)) { toks.push({ t: 'ref', v: w.toUpperCase() }); continue; }
      const up = w.toUpperCase();
      if (up === 'DOĞRU' || up === 'TRUE') { toks.push({ t: 'bool', v: true }); continue; }
      if (up === 'YANLIŞ' || up === 'FALSE') { toks.push({ t: 'bool', v: false }); continue; }
      throw new CalcError('#AD?');
    }
    const two = src.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') { toks.push({ t: 'op', v: two }); i += 2; continue; }
    if ('+-*/^&=<>():;,%'.includes(ch)) { toks.push({ t: 'op', v: ch }); i++; continue; }
    throw new CalcError('#HATA!');
  }
  return toks;
}

function refToRC(ref) {
  const m = ref.match(/^\$?([A-Z]{1,3})\$?(\d+)$/);
  return { r: Number(m[2]) - 1, c: colIndex(m[1]) };
}

function evaluate(src, stack) {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const isOp = (v) => toks[p] && toks[p].t === 'op' && toks[p].v === v;
  const next = () => toks[p++];

  function parseCompare() {
    let left = parseConcat();
    while (peek() && peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) {
      const op = next().v;
      const right = parseConcat();
      const a = scalar(left), b = scalar(right);
      if (isErr(a)) return a; if (isErr(b)) return b;
      let res;
      if (typeof a === 'number' || typeof b === 'number' || a === null || b === null || a === '' || b === '') {
        const x = toNum(a), y = toNum(b);
        res = op === '=' ? x === y : op === '<>' ? x !== y : op === '<' ? x < y : op === '>' ? x > y : op === '<=' ? x <= y : x >= y;
      } else {
        const x = toStr(a).toLowerCase(), y = toStr(b).toLowerCase();
        res = op === '=' ? x === y : op === '<>' ? x !== y : op === '<' ? x < y : op === '>' ? x > y : op === '<=' ? x <= y : x >= y;
      }
      left = res;
    }
    return left;
  }
  function parseConcat() {
    let left = parseAdd();
    while (isOp('&')) { next(); const right = parseAdd(); left = toStr(left) + toStr(right); }
    return left;
  }
  function parseAdd() {
    let left = parseMul();
    while (isOp('+') || isOp('-')) {
      const op = next().v;
      const right = parseMul();
      left = op === '+' ? toNum(left) + toNum(right) : toNum(left) - toNum(right);
    }
    return left;
  }
  function parseMul() {
    let left = parsePow();
    while (isOp('*') || isOp('/')) {
      const op = next().v;
      const right = parsePow();
      if (op === '*') left = toNum(left) * toNum(right);
      else { const d = toNum(right); if (d === 0) throw new CalcError('#SAYI/0!'); left = toNum(left) / d; }
    }
    return left;
  }
  function parsePow() {
    let left = parseUnary();
    while (isOp('^')) { next(); const right = parseUnary(); left = toNum(left) ** toNum(right); }
    return left;
  }
  function parseUnary() {
    if (isOp('-')) { next(); return -toNum(parseUnary()); }
    if (isOp('+')) { next(); return toNum(parseUnary()); }
    let v = parsePrimary();
    while (isOp('%')) { next(); v = toNum(v) / 100; }
    return v;
  }
  function parsePrimary() {
    const t = next();
    if (!t) throw new CalcError('#HATA!');
    if (t.t === 'num' || t.t === 'str' || t.t === 'bool') return t.v;
    if (t.t === 'ref') {
      const a = refToRC(t.v);
      if (isOp(':')) {
        next();
        const t2 = next();
        if (!t2 || t2.t !== 'ref') throw new CalcError('#HATA!');
        const b = refToRC(t2.v);
        const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > 200000) throw new CalcError('#DEĞER!');
        const cells = [];
        for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(cellValue(r, c, stack)); cells.push(row); }
        return { cells };
      }
      return cellValue(a.r, a.c, stack);
    }
    if (t.t === 'fn') {
      next(); // '('
      const args = [];
      if (!isOp(')')) {
        for (;;) {
          args.push(parseCompare());
          if (isOp(';') || isOp(',')) { next(); continue; }
          break;
        }
      }
      if (!isOp(')')) throw new CalcError('#HATA!');
      next();
      const name = FUNC_ALIASES[t.v] || t.v;
      const fn = FUNCS[name];
      if (!fn) throw new CalcError('#AD?');
      return fn(args);
    }
    if (t.t === 'op' && t.v === '(') {
      const v = parseCompare();
      if (!isOp(')')) throw new CalcError('#HATA!');
      next();
      return v;
    }
    throw new CalcError('#HATA!');
  }

  const v = parseCompare();
  if (p < toks.length) throw new CalcError('#HATA!');
  return scalar(v);
}

// Hücrenin hesaplanmış değeri: number | string | boolean | null | {err}
function cellValue(r, c, stack) {
  const raw = getCell(r, c);
  if (isFormula(raw)) return calcValue(r, c, stack);
  if (raw === '') return null;
  const n = parseNum(raw);
  return n === null ? raw : n;
}

function calcValue(r, c, stack = new Set()) {
  const k = fmtKey(r, c);
  if (calcCache.has(k)) return calcCache.get(k);
  if (stack.has(k)) return ERR('#DÖNGÜ!');
  stack.add(k);
  let v;
  try { v = evaluate(getCell(r, c).slice(1), stack); } catch (e) { v = ERR(e instanceof CalcError ? e.code : '#HATA!'); }
  stack.delete(k);
  if (typeof v === 'number' && !isFinite(v)) v = ERR('#SAYI!');
  calcCache.set(k, v);
  return v;
}

function formatValue(v) {
  if (v === null || v === undefined) return '';
  if (isErr(v)) return v.err;
  if (typeof v === 'number') return fmtNum(v);
  if (typeof v === 'boolean') return v ? 'DOĞRU' : 'YANLIŞ';
  return String(v);
}

// Hücrenin görünen metni ve sayısal değeri (istatistik için)
function displayNumber(r, c) {
  const raw = getCell(r, c);
  if (isFormula(raw)) { const v = calcValue(r, c); return typeof v === 'number' ? v : null; }
  return parseNum(raw);
}

// Formüldeki göreli başvuruları (dr, dc) kadar kaydırır; $ sabitleri korur
function shiftFormula(raw, dr, dc) {
  if (!isFormula(raw) || (dr === 0 && dc === 0)) return raw;
  let out = '', i = 0, inStr = false;
  const re = /(?<![A-Za-z0-9_.À-ɏ])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/g;
  // Tırnak içini koru
  const parts = raw.split(/("[^"]*")/);
  parts.forEach((part) => {
    if (part.startsWith('"')) { out += part; return; }
    out += part.replace(re, (m, d1, col, d2, row) => {
      let c = colIndex(col), r = Number(row) - 1;
      if (!d1) c += dc;
      if (!d2) r += dr;
      if (r < 0 || c < 0 || c >= 16384) return '#BAŞV!';
      return `${d1}${colName(c)}${d2}${r + 1}`;
    });
  });
  void i; void inStr;
  return out;
}

// Dosyaya yazılacak formül: Türkçe işlev adları İngilizce'ye, ';' ayırıcı ','ya
function toFileFormula(raw) {
  const parts = raw.split(/("[^"]*")/);
  return parts.map((part) => {
    if (part.startsWith('"')) return part;
    return part
      .replace(/([A-Za-z_À-ɏİıŞşĞğ]+)(?=\s*\()/g, (m) => FUNC_ALIASES[m.toUpperCase()] || m)
      .replace(/;/g, ',');
  }).join('');
}

// ===================== Excel editörü: çizim =====================

function applyCellStyle(td, f, numeric) {
  const s = td.style;
  s.fontWeight = f && f.b ? 'bold' : f && f.light ? '300' : '';
  s.fontStyle = f && f.i ? 'italic' : '';
  s.textDecoration = f ? [f.u ? 'underline' : '', f.s ? 'line-through' : ''].filter(Boolean).join(' ') : '';
  s.fontFamily = f && f.font ? `"${f.font}"` : '';
  s.fontSize = f && f.size ? `${f.size}pt` : '';
  s.color = f && f.color ? f.color : '';
  s.backgroundColor = f && f.fill ? f.fill : '';
  s.textAlign = f && f.align ? f.align : numeric ? 'right' : '';
  s.borderColor = f && f.border ? '#8a9099' : '';
}

function renderCellContent(td, r, c, editing = false) {
  const raw = getCell(r, c);
  const f = getFmt(r, c);
  let show = raw;
  let numeric = isNumeric(raw);
  const fx = isFormula(raw);
  if (fx) {
    if (editing) { show = raw; numeric = false; }
    else { const v = calcValue(r, c); show = formatValue(v); numeric = typeof v === 'number'; }
  }
  if (td.textContent !== show) td.textContent = show;
  td.classList.toggle('fx', fx);
  applyCellStyle(td, f, numeric);
}

function renderGridOnly() {
  const { rows, cols } = dims();
  const frag = document.createDocumentFragment();
  if (calcDirty) { calcCache.clear(); calcDirty = false; }

  const thead = document.createElement('thead');
  const hr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'row-head corner';
  corner.style.width = `${ROW_HEAD_W}px`;
  hr.appendChild(corner);
  let total = ROW_HEAD_W;
  for (let c = 0; c < cols; c++) {
    const th = document.createElement('th');
    th.className = 'col-head';
    th.textContent = colName(c);
    th.dataset.c = c;
    const w = colWidth(c);
    th.style.width = `${w}px`;
    total += w;
    const rs = document.createElement('div');
    rs.className = 'rs-col';
    rs.title = 'Sürükle: genişlik · Çift tık: sığdır';
    th.appendChild(rs);
    hr.appendChild(th);
  }
  thead.appendChild(hr);
  frag.appendChild(thead);

  const tbody = document.createElement('tbody');
  const qrefs = sheetQueries(sheet()).filter((q) => q.ref).map((q) => ({ ...q.ref, h: q.headers }));
  const dvrefs = sheetValidations(sheet()).filter((v) => isListValidation(v)).map((v) => v.ref);
  for (let r = 0; r < rows; r++) {
    const tr = document.createElement('tr');
    tr.style.height = `${rowHeight(r)}px`;
    const rh = document.createElement('th');
    rh.className = 'row-head';
    rh.textContent = r + 1;
    rh.dataset.r = r;
    const rs = document.createElement('div');
    rs.className = 'rs-row';
    rs.title = 'Sürükle: yükseklik · Çift tık: sıfırla';
    rh.appendChild(rs);
    tr.appendChild(rh);
    for (let c = 0; c < cols; c++) {
      const td = document.createElement('td');
      td.contentEditable = 'true';
      td.dataset.r = r;
      td.dataset.c = c;
      renderCellContent(td, r, c);
      if (qrefs.length) {
        const g = qrefs.find((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
        if (g) { td.classList.add('qry'); if (g.h && r === g.r1) td.classList.add('qry-head'); }
      }
      if (dvrefs.length && dvrefs.some((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2)) td.classList.add('dv');
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  frag.appendChild(tbody);
  grid.style.width = `${total}px`;
  grid.innerHTML = '';
  grid.appendChild(frag);
  highlightSel();
  if (find.open) excelMarkMatches();
}

// Izgara görünür alanı doldurmuyorsa (büyük pencere, küçük zoom) satır/sütun ekle
function ensureFilled() {
  if (state.mode !== 'excel' || gridWrap.clientHeight === 0) return;
  for (let i = 0; i < 6; i++) {
    const d = dims();
    const needRows = gridWrap.scrollHeight < gridWrap.clientHeight + 120 && d.rows < MAX_ROWS;
    const needCols = gridWrap.scrollWidth < gridWrap.clientWidth + 120 && d.cols < MAX_COLS;
    if (!needRows && !needCols) break;
    if (needRows) state.view.rows = Math.min(MAX_ROWS, d.rows + 30);
    if (needCols) state.view.cols = Math.min(MAX_COLS, d.cols + 10);
    renderGridOnly();
  }
}

function renderGrid() {
  renderGridOnly();
  ensureFilled();
}

// Tüm formül hücrelerini yeniden hesapla ve çiz (düzenlenen hücre hariç)
function recalcAll() {
  calcCache.clear();
  calcDirty = false;
  const active = document.activeElement;
  currentData().forEach((row, r) => row.forEach((v, c) => {
    if (!isFormula(v)) return;
    const td = cellEl(r, c);
    if (td && td !== active) renderCellContent(td, r, c);
  }));
  updateStats();
}

function refreshCell(r, c) {
  const td = cellEl(r, c);
  if (td) renderCellContent(td, r, c, editing && td === document.activeElement && isFormula(getCell(r, c)));
}

// Kaydırma sona yaklaşınca ızgarayı büyüt (sonsuz tablo hissi)
gridWrap.addEventListener('scroll', () => {
  hidePopups();
  const d = dims();
  let grow = false;
  if (gridWrap.scrollTop + gridWrap.clientHeight >= gridWrap.scrollHeight - 200 && d.rows < MAX_ROWS) {
    state.view.rows = Math.min(MAX_ROWS, d.rows + 30); grow = true;
  }
  if (gridWrap.scrollLeft + gridWrap.clientWidth >= gridWrap.scrollWidth - 200 && d.cols < MAX_COLS) {
    state.view.cols = Math.min(MAX_COLS, d.cols + 10); grow = true;
  }
  if (grow) renderGridOnly();
});

window.addEventListener('resize', () => { ensureFilled(); positionFillHandle(); positionDvArrow(); });
document.addEventListener('mouseup', endOpGroup);

function renderTabs() {
  updateDataButton();
  sheetTabs.innerHTML = '';
  state.sheets.forEach((s, i) => {
    const b = document.createElement('button');
    b.textContent = s.name;
    b.classList.toggle('active', i === state.activeSheet);
    b.addEventListener('click', () => {
      state.activeSheet = i;
      state.sel = { r: 0, c: 0 };
      state.range = null;
      state.rangeEnd = null;
      invalidateCalc();
      renderTabs();
      renderGrid();
      refreshXlToolbar();
      if (find.open) runFind(null);
    });
    sheetTabs.appendChild(b);
  });
}

function cellEl(r, c) {
  const tb = grid.tBodies[0];
  const tr = tb && tb.rows[r];
  return tr ? tr.cells[c + 1] || null : null;
}
function colHead(c) { return grid.tHead ? grid.tHead.rows[0].cells[c + 1] || null : null; }
function rowHead(r) { return cellEl(r, -1); }

// ===================== Excel editörü: seçim =====================

function normRange(a, b) {
  return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}

// Etkin seçim alanı (çoklu seçim yoksa tek hücre)
function selRange() {
  return state.range || { r1: state.sel.r, c1: state.sel.c, r2: state.sel.r, c2: state.sel.c };
}
function isMulti() {
  const g = state.range;
  return !!g && (g.r1 !== g.r2 || g.c1 !== g.c2);
}
function inRange(r, c) {
  const g = selRange();
  return r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
}
function rangeSize(g) { return (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1); }
function rangeName(g) {
  return g.r1 === g.r2 && g.c1 === g.c2 ? `${colName(g.c1)}${g.r1 + 1}` : `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`;
}

function updateStats() {
  const g = selRange();
  const name = rangeName(g);
  if (!isMulti()) { $('#cellInfo').textContent = name; return; }
  let sum = 0, cnt = 0, total = 0;
  const limit = Math.min(g.r2, Math.max(usedDims().rows - 1, g.r1));
  for (let r = g.r1; r <= limit && total < MAX_OP_CELLS; r++) {
    for (let c = g.c1; c <= g.c2; c++) {
      total++;
      const n = displayNumber(r, c);
      if (n !== null) { sum += n; cnt++; }
    }
  }
  let info = `${name} (${g.r2 - g.r1 + 1}×${g.c2 - g.c1 + 1})`;
  const short = (n) => fmtNum(Math.round(n * 10000) / 10000);
  if (cnt) info += ` · Toplam ${short(sum)} · Ort ${short(sum / cnt)} · Sayı ${cnt}`;
  $('#cellInfo').textContent = info;
}

function highlightSel() {
  grid.querySelectorAll('th.hl').forEach((th) => th.classList.remove('hl'));
  grid.querySelectorAll('td.rsel').forEach((td) => td.classList.remove('rsel'));
  const g = selRange();
  for (let c = g.c1; c <= g.c2; c++) { const th = colHead(c); if (th) th.classList.add('hl'); }
  for (let r = g.r1; r <= g.r2; r++) { const th = rowHead(r); if (th) th.classList.add('hl'); }
  if (isMulti()) {
    for (let r = g.r1; r <= g.r2; r++) {
      for (let c = g.c1; c <= g.c2; c++) { const td = cellEl(r, c); if (td) td.classList.add('rsel'); }
    }
  }
  const { r, c } = state.sel;
  $('#cellName').textContent = rangeName(g);
  updateStats();
  if (document.activeElement !== formulaInput) formulaInput.value = getCell(r, c);
  positionFillHandle();
  positionDvArrow();
  refreshXlToolbar();
}

// Doldurma tutamacını seçimin sağ alt köşesine yerleştir
function positionFillHandle() {
  if (state.mode !== 'excel') { fillHandle.classList.add('hidden'); dvArrow.classList.add('hidden'); return; }
  const g = selRange();
  const td = cellEl(g.r2, g.c2);
  if (!td) { fillHandle.classList.add('hidden'); return; }
  const tr = td.getBoundingClientRect();
  const wr = gridWrap.getBoundingClientRect();
  fillHandle.style.left = `${tr.right - wr.left + gridWrap.scrollLeft - 5}px`;
  fillHandle.style.top = `${tr.bottom - wr.top + gridWrap.scrollTop - 5}px`;
  fillHandle.classList.remove('hidden');
}

// Hücreyi yapışkan başlıkların altında kalmayacak şekilde görünür yap
function scrollCellIntoView(td) {
  if (!td) return;
  const z = state.zoom.excel;
  const headH = (grid.tHead ? grid.tHead.offsetHeight : DEF_ROW_H) * z;
  const headW = ROW_HEAD_W * z;
  const tr = td.getBoundingClientRect();
  const wr = gridWrap.getBoundingClientRect();
  if (tr.top < wr.top + headH) gridWrap.scrollTop -= (wr.top + headH - tr.top);
  else if (tr.bottom > wr.bottom) gridWrap.scrollTop += tr.bottom - wr.bottom;
  if (tr.left < wr.left + headW) gridWrap.scrollLeft -= (wr.left + headW - tr.left);
  else if (tr.right > wr.right) gridWrap.scrollLeft += tr.right - wr.right;
}

// Gerekirse ızgarayı (r, c) görünecek kadar büyüt
function growFor(r, c) {
  const d = dims();
  let grow = false;
  if (r >= d.rows - 2 && d.rows < MAX_ROWS) { state.view.rows = Math.min(MAX_ROWS, Math.max(d.rows, r + 2) + 20); grow = true; }
  if (c >= d.cols - 2 && d.cols < MAX_COLS) { state.view.cols = Math.min(MAX_COLS, Math.max(d.cols, c + 2) + 5); grow = true; }
  if (grow) renderGridOnly();
}

let editing = false; // etkin hücrede yazma başladı mı (yapıştırma davranışı için)

function selectCell(r, c, focus = true, keepRange = false) {
  const old = { ...state.sel };
  growFor(r, c);
  const { rows, cols } = dims();
  r = Math.max(0, Math.min(rows - 1, r));
  c = Math.max(0, Math.min(cols - 1, c));
  state.sel = { r, c };
  if (!keepRange) { state.range = null; state.rangeEnd = null; }
  if (old.r !== r || old.c !== c) {
    editing = false;
    endOpGroup();
    const otd = cellEl(old.r, old.c);
    if (otd && otd !== document.activeElement) renderCellContent(otd, old.r, old.c);
  }
  if (calcDirty) recalcAll();
  highlightSel();
  const td = cellEl(r, c);
  if (td && focus) {
    td.focus({ preventScroll: true });
    // İmleci sona taşı
    const range = document.createRange();
    range.selectNodeContents(td);
    range.collapse(false);
    const s = window.getSelection();
    s.removeAllRanges();
    s.addRange(range);
    scrollCellIntoView(td);
  }
}

// Çoklu seçimi çapadan (state.sel) verilen hücreye kadar uzat
function extendTo(r, c) {
  growFor(r, c);
  const { rows, cols } = dims();
  r = Math.max(0, Math.min(rows - 1, r));
  c = Math.max(0, Math.min(cols - 1, c));
  if (r === state.sel.r && c === state.sel.c) { state.range = null; state.rangeEnd = null; }
  else { state.range = normRange(state.sel, { r, c }); state.rangeEnd = { r, c }; }
  highlightSel();
  scrollCellIntoView(cellEl(r, c));
}

function setRange(g, anchor) {
  state.range = { ...g };
  state.rangeEnd = { r: g.r2, c: g.c2 };
  if (anchor) selectCell(anchor.r, anchor.c, true, true); else highlightSel();
}

function selectWholeRows(r, extend) {
  const { cols } = dims();
  if (extend) {
    const a = state.sel.r;
    state.range = { r1: Math.min(a, r), c1: 0, r2: Math.max(a, r), c2: cols - 1 };
    state.rangeEnd = { r, c: cols - 1 };
    highlightSel();
    return;
  }
  state.range = { r1: r, c1: 0, r2: r, c2: cols - 1 };
  state.rangeEnd = { r, c: cols - 1 };
  selectCell(r, state.sel.c, true, true);
}

function selectWholeCols(c, extend) {
  const { rows } = dims();
  if (extend) {
    const a = state.sel.c;
    state.range = { r1: 0, c1: Math.min(a, c), r2: rows - 1, c2: Math.max(a, c) };
    state.rangeEnd = { r: rows - 1, c };
    highlightSel();
    return;
  }
  state.range = { r1: 0, c1: c, r2: rows - 1, c2: c };
  state.rangeEnd = { r: rows - 1, c };
  selectCell(state.sel.r, c, true, true);
}

// Seçimdeki satır aralığı: r seçimin içindeyse tüm seçim, değilse tek satır
function rowSpan(r) {
  const g = selRange();
  return r >= g.r1 && r <= g.r2 ? { start: g.r1, n: g.r2 - g.r1 + 1 } : { start: r, n: 1 };
}
function colSpan(c) {
  const g = selRange();
  return c >= g.c1 && c <= g.c2 ? { start: g.c1, n: g.c2 - g.c1 + 1 } : { start: c, n: 1 };
}

// (r, c) etrafındaki dolu bölge (boş satır/sütunla çevrili blok)
function regionAround(r, c) {
  const data = currentData();
  const filled = (rr, cc) => !!(data[rr] && data[rr][cc] !== undefined && data[rr][cc] !== '');
  const g = { r1: r, c1: c, r2: r, c2: c };
  let changed = true, guard = 0;
  while (changed && guard++ < 10000) {
    changed = false;
    const rowHas = (rr) => { for (let cc = g.c1; cc <= g.c2; cc++) if (filled(rr, cc)) return true; return false; };
    const colHas = (cc) => { for (let rr = g.r1; rr <= g.r2; rr++) if (filled(rr, cc)) return true; return false; };
    if (g.r1 > 0 && rowHas(g.r1 - 1)) { g.r1--; changed = true; }
    if (rowHas(g.r2 + 1)) { g.r2++; changed = true; }
    if (g.c1 > 0 && colHas(g.c1 - 1)) { g.c1--; changed = true; }
    if (colHas(g.c2 + 1)) { g.c2++; changed = true; }
  }
  return g;
}

function commitCell(td) {
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const v = td.textContent.replace(/\n/g, '');
  if (td.textContent !== v) td.textContent = v;
  history.typing = true;
  try { setCell(r, c, v); } finally { history.typing = false; }
  editing = true;
  if (state.sel.r === r && state.sel.c === c) formulaInput.value = v;
}

function clearRange(g = selRange()) {
  const data = currentData();
  for (let r = g.r1; r <= g.r2 && r < data.length; r++) {
    for (let c = g.c1; c <= g.c2 && c < data[r].length; c++) {
      if (data[r][c] !== '') { data[r][c] = ''; invalidateCalc(); refreshCell(r, c); }
    }
  }
  setDirty(true);
  recalcAll();
  formulaInput.value = getCell(state.sel.r, state.sel.c);
}

// Seçimin metin hali: formüller hesaplanmış değerleriyle (dış programlar için)
function rangeTSV(g = selRange()) {
  const lines = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const cells = [];
    for (let c = g.c1; c <= g.c2; c++) {
      const raw = getCell(r, c);
      cells.push(isFormula(raw) ? formatValue(calcValue(r, c)) : raw);
    }
    lines.push(cells.join('\t'));
  }
  return lines.join('\n');
}

// Metni (r0, c0)'dan başlayarak tabloya dağıt
function pasteText(text, r0, c0) {
  const lines = text.replace(/\r/g, '').split('\n');
  if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
  const single = lines.length === 1 && !lines[0].includes('\t');
  if (single && isMulti()) {
    // Tek değer, çoklu seçim: tüm seçime yaz
    const g = selRange();
    if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return; }
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) setCell(r, c, lines[0]);
    renderGrid();
    setRange(g, { r: g.r1, c: g.c1 });
    return;
  }
  lines.forEach((line, i) => line.split('\t').forEach((v, j) => setCell(r0 + i, c0 + j, v)));
  renderGrid();
  const rows = lines.length, cols = Math.max(...lines.map((l) => l.split('\t').length));
  if (rows > 1 || cols > 1) setRange({ r1: r0, c1: c0, r2: r0 + rows - 1, c2: c0 + cols - 1 }, { r: r0, c: c0 });
  else selectCell(r0, c0);
}

// ===================== Excel editörü: iç pano (biçimli kopyala/yapıştır) =====================

let clip = null;     // { tsv, r1, c1, rows: [[{v, f}]] , cut }
let fmtClip = null;  // kopyalanan biçim (biçim fırçası)

function snapshotRange(g, tsv) {
  const rows = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const row = [];
    for (let c = g.c1; c <= g.c2; c++) row.push({ v: getCell(r, c), f: getFmt(r, c) ? { ...getFmt(r, c) } : null });
    rows.push(row);
  }
  return { tsv, r1: g.r1, c1: g.c1, rows };
}

function copySelection(cut = false) {
  const g = selRange();
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return null; }
  const tsv = rangeTSV(g);
  clip = snapshotRange(g, tsv);
  clip.cut = cut;
  return tsv;
}

function pasteSnapshot(snap, r0, c0, valuesOnly = false) {
  const h = snap.rows.length, w = snap.rows[0].length;
  const g = selRange();
  // Tek hücre kopyalandıysa ve çoklu seçim varsa: seçimin tamamını doldur
  const tile = h === 1 && w === 1 && isMulti();
  const target = tile ? g : { r1: r0, c1: c0, r2: r0 + h - 1, c2: c0 + w - 1 };
  if (rangeSize(target) > MAX_OP_CELLS) { showStatus('Hedef alan çok büyük'); return; }
  for (let r = target.r1; r <= target.r2; r++) {
    for (let c = target.c1; c <= target.c2; c++) {
      const src = snap.rows[(r - target.r1) % h][(c - target.c1) % w];
      let v = src.v;
      if (isFormula(v)) {
        if (valuesOnly) {
          const sr = snap.r1 + ((r - target.r1) % h), sc = snap.c1 + ((c - target.c1) % w);
          v = formatValue(calcValue(sr, sc));
        } else v = shiftFormula(v, r - (snap.r1 + ((r - target.r1) % h)), c - (snap.c1 + ((c - target.c1) % w)));
      }
      setCell(r, c, v);
      if (!valuesOnly) replaceFmt(r, c, src.f);
    }
  }
  renderGrid();
  setRange(target, { r: target.r1, c: target.c1 });
  if (snap.cut) {
    // Kesilen kaynağı temizle (hedefle çakışmayan hücreler)
    const sg = { r1: snap.r1, c1: snap.c1, r2: snap.r1 + h - 1, c2: snap.c1 + w - 1 };
    for (let r = sg.r1; r <= sg.r2; r++) for (let c = sg.c1; c <= sg.c2; c++) {
      if (r >= target.r1 && r <= target.r2 && c >= target.c1 && c <= target.c2) continue;
      setCell(r, c, '');
      replaceFmt(r, c, null);
    }
    snap.cut = false;
    renderGrid();
    setRange(target, { r: target.r1, c: target.c1 });
  }
}

function pasteAt(text, r, c, valuesOnly = false) {
  if (clip && clip.tsv === text) pasteSnapshot(clip, r, c, valuesOnly);
  else pasteText(text, r, c);
}

// ===================== Excel editörü: doldurma (seri) =====================

// src: kaynak ham değerler (eksen boyunca), count: üretilecek adet, dir: +1 ileri / -1 geri
// srcPos: kaynak ilk indeks (satır ya da sütun), döndürülen her öğe: { v, srcIdx }
function fillSeries(src, count, dir, srcPos) {
  const n = src.length;
  const out = [];
  const allNum = n > 0 && src.every((v) => v !== '' && !isFormula(v) && parseNum(v) !== null);
  const numsArr = allNum ? src.map(parseNum) : null;
  const step = allNum && n >= 2 ? (numsArr[n - 1] - numsArr[0]) / (n - 1) : 0;
  const textInc = n === 1 && !isFormula(src[0]) && /^(.*?)(\d+)$/.exec(src[0]);
  for (let k = 0; k < count; k++) {
    let srcIdx, v;
    if (allNum && n >= 2) {
      srcIdx = dir > 0 ? n - 1 : 0;
      v = fmtNum(dir > 0 ? numsArr[n - 1] + step * (k + 1) : numsArr[0] - step * (k + 1));
    } else if (textInc && !allNum) {
      srcIdx = 0;
      const base = Number(textInc[2]) + (k + 1) * dir;
      v = base >= 0 ? textInc[1] + String(base).padStart(textInc[2].length, '0') : src[0];
    } else {
      srcIdx = dir > 0 ? k % n : (n - 1) - (k % n);
      v = src[srcIdx];
      if (isFormula(v)) {
        const destPos = dir > 0 ? srcPos + n + k : srcPos - 1 - k;
        v = { formula: v, shift: destPos - (srcPos + srcIdx) };
      }
    }
    out.push({ v, srcIdx });
  }
  return out;
}

// src aralığını dest aralığına doldur (dest, src'nin altında/üstünde ya da sağında/solunda)
function fillRange(src, dest) {
  if (rangeSize(dest) > MAX_OP_CELLS) { showStatus('Doldurma alanı çok büyük'); return; }
  const vertical = dest.c1 === src.c1 && dest.c2 === src.c2;
  if (vertical) {
    const dir = dest.r1 > src.r2 ? 1 : -1;
    const count = dest.r2 - dest.r1 + 1;
    for (let c = src.c1; c <= src.c2; c++) {
      const vals = [];
      for (let r = src.r1; r <= src.r2; r++) vals.push(getCell(r, c));
      const series = fillSeries(vals, count, dir, src.r1);
      series.forEach((item, k) => {
        const r = dir > 0 ? dest.r1 + k : dest.r2 - k;
        const v = typeof item.v === 'object' ? shiftFormula(item.v.formula, item.v.shift, 0) : item.v;
        setCell(r, c, v);
        replaceFmt(r, c, getFmt(src.r1 + item.srcIdx, c));
      });
    }
  } else {
    const dir = dest.c1 > src.c2 ? 1 : -1;
    const count = dest.c2 - dest.c1 + 1;
    for (let r = src.r1; r <= src.r2; r++) {
      const vals = [];
      for (let c = src.c1; c <= src.c2; c++) vals.push(getCell(r, c));
      const series = fillSeries(vals, count, dir, src.c1);
      series.forEach((item, k) => {
        const c = dir > 0 ? dest.c1 + k : dest.c2 - k;
        const v = typeof item.v === 'object' ? shiftFormula(item.v.formula, 0, item.v.shift) : item.v;
        setCell(r, c, v);
        replaceFmt(r, c, getFmt(r, src.c1 + item.srcIdx));
      });
    }
  }
  renderGrid();
  const all = { r1: Math.min(src.r1, dest.r1), c1: Math.min(src.c1, dest.c1), r2: Math.max(src.r2, dest.r2), c2: Math.max(src.c2, dest.c2) };
  setRange(all, { r: src.r1, c: src.c1 });
  showStatus('Dolduruldu', 900);
}

// Ctrl+D / Ctrl+R: üstten/soldan kopyala (seri yok, formüller kaydırılır)
function fillFrom(direction) {
  const g = selRange();
  const vertical = direction === 'down';
  let src, dest;
  if (vertical) {
    if (g.r2 > g.r1) { src = { ...g, r2: g.r1 }; dest = { ...g, r1: g.r1 + 1 }; }
    else if (g.r1 > 0) { src = { ...g, r1: g.r1 - 1, r2: g.r1 - 1 }; dest = g; }
    else return;
  } else {
    if (g.c2 > g.c1) { src = { ...g, c2: g.c1 }; dest = { ...g, c1: g.c1 + 1 }; }
    else if (g.c1 > 0) { src = { ...g, c1: g.c1 - 1, c2: g.c1 - 1 }; dest = g; }
    else return;
  }
  if (rangeSize(dest) > MAX_OP_CELLS) { showStatus('Alan çok büyük'); return; }
  for (let r = dest.r1; r <= dest.r2; r++) {
    for (let c = dest.c1; c <= dest.c2; c++) {
      const sr = vertical ? src.r1 : r, sc = vertical ? c : src.c1;
      const v = getCell(sr, sc);
      setCell(r, c, isFormula(v) ? shiftFormula(v, r - sr, c - sc) : v);
      replaceFmt(r, c, getFmt(sr, sc));
    }
  }
  renderGrid();
  const all = { r1: Math.min(src.r1, dest.r1), c1: Math.min(src.c1, dest.c1), r2: dest.r2, c2: dest.c2 };
  setRange(all, { r: all.r1, c: all.c1 });
  showStatus(vertical ? 'Aşağı dolduruldu' : 'Sağa dolduruldu', 900);
}

// Tutamaca çift tık: komşu sütunun dolu olduğu yere kadar aşağı doldur
function fillDownToNeighbor() {
  const g = selRange();
  const data = currentData();
  const filled = (r, c) => !!(data[r] && data[r][c] !== undefined && data[r][c] !== '');
  const probe = [g.c1 - 1, g.c2 + 1].filter((c) => c >= 0);
  let last = g.r2;
  probe.forEach((c) => { let r = g.r2 + 1; while (filled(r, c)) r++; if (r - 1 > last) last = r - 1; });
  if (last <= g.r2) { showStatus('Komşu sütunda devam eden veri yok'); return; }
  fillRange(g, { r1: g.r2 + 1, c1: g.c1, r2: last, c2: g.c2 });
}

// Tutamaç sürükleme
fillHandle.addEventListener('mousedown', (e) => {
  if (e.button !== 0) return;
  e.preventDefault();
  e.stopPropagation();
  const src = { ...selRange() };
  let dest = null;
  document.body.classList.add('filling');
  const clearPrev = () => grid.querySelectorAll('td.fillprev').forEach((td) => td.classList.remove('fillprev'));
  const move = (ev) => {
    const el = document.elementFromPoint(ev.clientX, ev.clientY);
    const td = el && el.closest ? el.closest('#grid td') : null;
    if (!td) return;
    const tr = Number(td.dataset.r), tc = Number(td.dataset.c);
    const dv = tr > src.r2 ? tr - src.r2 : tr < src.r1 ? src.r1 - tr : 0;
    const dh = tc > src.c2 ? tc - src.c2 : tc < src.c1 ? src.c1 - tc : 0;
    let nd = null;
    if (dv === 0 && dh === 0) nd = null;
    else if (dv >= dh) nd = tr > src.r2 ? { r1: src.r2 + 1, r2: tr, c1: src.c1, c2: src.c2 } : { r1: tr, r2: src.r1 - 1, c1: src.c1, c2: src.c2 };
    else nd = tc > src.c2 ? { r1: src.r1, r2: src.r2, c1: src.c2 + 1, c2: tc } : { r1: src.r1, r2: src.r2, c1: tc, c2: src.c1 - 1 };
    dest = nd;
    clearPrev();
    if (dest && rangeSize(dest) <= MAX_OP_CELLS) {
      for (let r = dest.r1; r <= dest.r2; r++) for (let c = dest.c1; c <= dest.c2; c++) { const cell = cellEl(r, c); if (cell) cell.classList.add('fillprev'); }
    }
    // kenara yaklaşınca kaydır
    const wr = gridWrap.getBoundingClientRect();
    if (ev.clientY > wr.bottom - 30) gridWrap.scrollTop += 24;
    if (ev.clientX > wr.right - 30) gridWrap.scrollLeft += 24;
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    document.body.classList.remove('filling');
    clearPrev();
    if (dest) fillRange(src, dest);
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
});
fillHandle.addEventListener('dblclick', (e) => { e.preventDefault(); fillDownToNeighbor(); });

// ===================== Excel editörü: biçimlendirme =====================

function forEachSel(fn) {
  const g = selRange();
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return false; }
  for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c);
  return true;
}

function applyFmt(patch) {
  if (!forEachSel((r, c) => { setFmt(r, c, patch); refreshCell(r, c); })) return;
  refreshXlToolbar();
}

function toggleFmt(key) {
  const cur = getFmt(state.sel.r, state.sel.c) || {};
  const patch = { [key]: !cur[key] };
  if (key === 'b' && patch.b) patch.light = false;
  if (key === 'light' && patch.light) patch.b = false;
  applyFmt(patch);
}

function clearFmtSel() {
  if (!forEachSel((r, c) => { replaceFmt(r, c, null); refreshCell(r, c); })) return;
  refreshXlToolbar();
  showStatus('Biçim temizlendi', 900);
}

function applyTableStyle(key) {
  let g = selRange();
  if (!isMulti()) {
    g = regionAround(state.sel.r, state.sel.c);
    if (g.r1 === g.r2 && g.c1 === g.c2) { showStatus('Önce tablo alanını seçin'); return; }
  }
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return; }
  const st = TABLE_STYLES[key];
  for (let r = g.r1; r <= g.r2; r++) {
    const isHead = st && r === g.r1 && st.head && g.r2 > g.r1;
    for (let c = g.c1; c <= g.c2; c++) {
      if (!st) { setFmt(r, c, { fill: null, border: null, color: null, b: null }); refreshCell(r, c); continue; }
      const stripe = st.stripe && !isHead && (r - g.r1) % 2 === 0 && r !== g.r1;
      setFmt(r, c, {
        fill: isHead ? st.head : stripe ? st.stripe : null,
        color: isHead ? '#ffffff' : null,
        b: isHead ? true : null,
        border: true,
      });
      refreshCell(r, c);
    }
  }
  setRange(g, { r: g.r1, c: g.c1 });
  showStatus(st ? `Tablo stili: ${st.name}` : 'Tablo stili kaldırıldı', 1200);
}

function refreshXlToolbar() {
  if (state.mode !== 'excel') return;
  const f = getFmt(state.sel.r, state.sel.c) || {};
  setSelectValue($('#xlFont'), f.font || DEFAULT_FONT);
  setSelectValue($('#xlSize'), f.size || DEFAULT_SIZE);
  document.querySelectorAll('#excel [data-fmt]').forEach((b) => {
    const k = b.dataset.fmt;
    let on = false;
    if (k === 'al') on = f.align === 'left';
    else if (k === 'ac') on = f.align === 'center';
    else if (k === 'ar') on = f.align === 'right';
    else on = !!f[k];
    b.classList.toggle('active', on);
  });
  $('#xlColor .bar').style.background = f.color || '#222222';
  $('#xlFill .bar').style.background = f.fill || '#fff2cc';
}

fillSelect($('#xlFont'), FONTS, (o, v) => { o.style.fontFamily = `"${v}"`; });
fillSelect($('#xlSize'), FONT_SIZES);
$('#xlFont').addEventListener('change', (e) => { const v = e.target.value; applyFmt({ font: v && v !== DEFAULT_FONT ? v : null }); });
$('#xlSize').addEventListener('change', (e) => { const v = Number(e.target.value); applyFmt({ size: v && v !== DEFAULT_SIZE ? v : null }); });
$('#xlColor').addEventListener('click', (e) => {
  if (popupSuppress === 'xlColor') { popupSuppress = null; return; }
  const rc = e.currentTarget.getBoundingClientRect();
  const f = getFmt(state.sel.r, state.sel.c) || {};
  showPalette(rc.left, rc.bottom + 2, (hex) => applyFmt({ color: hex }), { owner: 'xlColor', title: 'Yazı rengi', noneLabel: 'Varsayılan', current: f.color });
});
$('#xlFill').addEventListener('click', (e) => {
  if (popupSuppress === 'xlFill') { popupSuppress = null; return; }
  const rc = e.currentTarget.getBoundingClientRect();
  const f = getFmt(state.sel.r, state.sel.c) || {};
  showPalette(rc.left, rc.bottom + 2, (hex) => applyFmt({ fill: hex }), { owner: 'xlFill', title: 'Dolgu rengi', noneLabel: 'Dolgu yok', current: f.fill });
});

// ===================== Excel editörü: otomatik toplam =====================

const AUTO_FUNCS = [
  { key: 'SUM', label: 'Toplam', tr: 'TOPLA' },
  { key: 'AVERAGE', label: 'Ortalama', tr: 'ORTALAMA' },
  { key: 'COUNT', label: 'Say', tr: 'SAY' },
  { key: 'MIN', label: 'En küçük', tr: 'MİN' },
  { key: 'MAX', label: 'En büyük', tr: 'MAK' },
];

function autoFunc(fnKey) {
  const g = selRange();
  const fn = AUTO_FUNCS.find((f) => f.key === fnKey) || AUTO_FUNCS[0];
  const data = currentData();
  const numericAt = (r, c) => displayNumber(r, c) !== null;
  const results = [];

  if (isMulti() && g.r2 > g.r1) {
    // Her sütunun altına yaz (altındaki ilk boş hücreye)
    for (let c = g.c1; c <= g.c2; c++) {
      let r = g.r2 + 1;
      while (getCell(r, c) !== '' && r < MAX_ROWS) r++;
      setCell(r, c, `=${fn.key}(${colName(c)}${g.r1 + 1}:${colName(c)}${g.r2 + 1})`);
      setFmt(r, c, { b: true });
      results.push({ r, c });
    }
  } else if (isMulti()) {
    // Tek satır: sağına yaz
    let c = g.c2 + 1;
    while (getCell(g.r1, c) !== '' && c < MAX_COLS) c++;
    setCell(g.r1, c, `=${fn.key}(${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r1 + 1})`);
    setFmt(g.r1, c, { b: true });
    results.push({ r: g.r1, c });
  } else {
    // Tek hücre: üstteki (yoksa soldaki) sayı bloğunu bul
    const { r, c } = state.sel;
    let top = r - 1;
    while (top >= 0 && numericAt(top, c)) top--;
    if (top < r - 1) {
      setCell(r, c, `=${fn.key}(${colName(c)}${top + 2}:${colName(c)}${r})`);
    } else {
      let left = c - 1;
      while (left >= 0 && numericAt(r, left)) left--;
      if (left < c - 1) setCell(r, c, `=${fn.key}(${colName(left + 1)}${r + 1}:${colName(c - 1)}${r + 1})`);
      else { setCell(r, c, `=${fn.key}()`); showStatus('Parantez içine aralık yazın, örn. A1:A5', 3000); }
    }
    setFmt(r, c, { b: true });
    results.push({ r, c });
  }
  void data;
  renderGrid();
  if (results.length === 1) {
    const { r, c } = results[0];
    selectCell(r, c);
    if (getCell(r, c).endsWith('()')) {
      // İmleci parantez içine al
      const td = cellEl(r, c);
      if (td && td.firstChild) {
        const range = document.createRange();
        range.setStart(td.firstChild, td.textContent.length - 1);
        range.collapse(true);
        const s = window.getSelection(); s.removeAllRanges(); s.addRange(range);
      }
    }
  } else {
    const rr = Math.min(...results.map((x) => x.r)), rr2 = Math.max(...results.map((x) => x.r));
    setRange({ r1: rr, c1: results[0].c, r2: rr2, c2: results[results.length - 1].c }, results[0]);
  }
  showStatus(`${fn.label} eklendi`, 1200);
}

// ===================== Excel editörü: olaylar =====================

grid.addEventListener('focusin', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  if (state.sel.r !== r || state.sel.c !== c) { editing = false; }
  state.sel = { r, c };
  rememberDvValue(r, c);
  highlightSel();
});

grid.addEventListener('focusout', (e) => {
  endOpGroup();
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  enforceValidation(r, c);
  renderCellContent(td, r, c);
  if (calcDirty) recalcAll();
});

grid.addEventListener('input', (e) => {
  const td = e.target.closest('td');
  if (td) commitCell(td);
});

grid.addEventListener('keydown', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const arrows = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  const ctrl = e.ctrlKey || e.metaKey;

  if (e.shiftKey && arrows[e.key]) {
    e.preventDefault();
    const end = state.rangeEnd || { r, c };
    extendTo(end.r + arrows[e.key][0], end.c + arrows[e.key][1]);
    return;
  }
  if (e.altKey && (e.key === '=' || e.key === '+')) { e.preventDefault(); autoFunc('SUM'); return; }
  if (e.altKey && e.key === 'ArrowDown') { e.preventDefault(); if (!openDropdown(r, c)) showStatus('Bu hücrede açılır liste yok. Sağ tık > Açılır liste ekle…', 2500); return; }
  if (ctrl && !e.shiftKey && !e.altKey) {
    const k = e.key.toLowerCase();
    if (k === 'b') { e.preventDefault(); toggleFmt('b'); return; }
    if (k === 'i') { e.preventDefault(); toggleFmt('i'); return; }
    if (k === 'u') { e.preventDefault(); toggleFmt('u'); return; }
    if (k === 'd') { e.preventDefault(); fillFrom('down'); return; }
    if (k === 'r') { e.preventDefault(); fillFrom('right'); return; }
    if (k === 'a') {
      // Ctrl+A: dolu alanı seç
      const used = usedDims();
      if (used.rows && used.cols) {
        e.preventDefault();
        state.sel = { r: 0, c: 0 };
        state.range = { r1: 0, c1: 0, r2: used.rows - 1, c2: used.cols - 1 };
        state.rangeEnd = { r: used.rows - 1, c: used.cols - 1 };
        highlightSel();
      }
      return;
    }
  }
  if (!editing && isFormula(getCell(r, c)) && (e.key === 'F2' || e.key === 'Backspace' || (e.key.length === 1 && !ctrl && !e.altKey))) {
    // Formül hücresi: ilk tuşta ham formülü göster ve imleci sona al; tuş sonra normal işlenir
    beginEditFormula(td, r, c);
  }
  if (e.key === 'Enter') { e.preventDefault(); commitCell(td); selectCell(e.shiftKey ? r - 1 : r + 1, c); }
  else if (e.key === 'Tab') { e.preventDefault(); commitCell(td); selectCell(r, e.shiftKey ? c - 1 : c + 1); }
  else if (e.key === 'ArrowDown') { e.preventDefault(); selectCell(r + 1, c); }
  else if (e.key === 'ArrowUp') { e.preventDefault(); selectCell(r - 1, c); }
  else if (e.key === 'ArrowLeft' && (isMulti() || isCaretAtStart(td))) { e.preventDefault(); selectCell(r, c - 1); }
  else if (e.key === 'ArrowRight' && (isMulti() || isCaretAtEnd(td))) { e.preventDefault(); selectCell(r, c + 1); }
  else if (e.key === 'Escape') { td.textContent = getCell(r, c); editing = false; selectCell(r, c); }
  else if ((e.key === 'Delete' || e.key === 'Backspace') && isMulti()) { e.preventDefault(); clearRange(); }
  else if (e.key === 'Delete' && !editing && td.textContent !== '') { e.preventDefault(); setCell(r, c, ''); refreshCell(r, c); recalcAll(); formulaInput.value = ''; }
  else if (e.key === 'F2') { e.preventDefault(); editing = true; }
});

function beginEditFormula(td, r, c) {
  renderCellContent(td, r, c, true);
  editing = true;
  const range = document.createRange();
  range.selectNodeContents(td);
  range.collapse(false);
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(range);
}

// Formül hücresine çift tık: formülü düzenle
grid.addEventListener('dblclick', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  if (isFormula(getCell(r, c)) && !editing) beginEditFormula(td, r, c);
});

function isCaretAtStart(td) {
  const s = window.getSelection();
  if (!s.rangeCount) return true;
  const range = s.getRangeAt(0).cloneRange();
  range.selectNodeContents(td);
  range.setEnd(s.anchorNode, s.anchorOffset);
  return range.toString().length === 0;
}
function isCaretAtEnd(td) {
  const s = window.getSelection();
  if (!s.rangeCount) return true;
  const range = s.getRangeAt(0).cloneRange();
  range.selectNodeContents(td);
  range.setStart(s.focusNode, s.focusOffset);
  return range.toString().length === 0;
}

// Kopyala / kes: hücre(ler)i biçimleriyle iç panoya al, dışa metin ver
grid.addEventListener('copy', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const textSel = window.getSelection().toString();
  if (!isMulti() && editing && textSel && textSel !== td.textContent) return; // hücre içi parça: doğal kopyalama
  e.preventDefault();
  const tsv = copySelection(false);
  if (tsv !== null) e.clipboardData.setData('text/plain', tsv);
});
grid.addEventListener('cut', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const textSel = window.getSelection().toString();
  if (!isMulti() && editing && textSel && textSel !== td.textContent) return;
  e.preventDefault();
  const tsv = copySelection(true);
  if (tsv === null) return;
  e.clipboardData.setData('text/plain', tsv);
  clearRange();
  showStatus('Kesildi; yapıştırınca kaynak temizlenir', 1500);
});

// Yapıştır: iç pano eşleşiyorsa biçimli, değilse metni dağıt
grid.addEventListener('paste', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const text = (e.clipboardData || window.clipboardData).getData('text/plain');
  e.preventDefault();
  if (!text) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const single = !text.includes('\n') && !text.includes('\t');
  if (single && editing && !isMulti() && !(clip && clip.tsv === text)) {
    document.execCommand('insertText', false, text);
    return;
  }
  pasteAt(text, r, c);
});

// --- Fare: hücre sürükleyerek seçim, başlık tıklama/sürükleme, boyutlandırma ---

let dragSel = null; // {r, c, active}

grid.addEventListener('mousedown', (e) => {
  if (e.button !== 0) return;
  const handle = e.target.closest('.rs-col, .rs-row');
  if (handle) { e.preventDefault(); startResize(handle, e); return; }

  const th = e.target.closest('th');
  if (th) {
    if (th.dataset.c !== undefined) { e.preventDefault(); startHeaderDrag('col', Number(th.dataset.c), e); }
    else if (th.dataset.r !== undefined) { e.preventDefault(); startHeaderDrag('row', Number(th.dataset.r), e); }
    return;
  }

  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  if (e.shiftKey) { e.preventDefault(); extendTo(r, c); return; }
  if (state.sel.r !== r || state.sel.c !== c) editing = false;
  state.sel = { r, c };
  state.range = null;
  state.rangeEnd = null;
  highlightSel();
  dragSel = { r, c, active: false };
});

document.addEventListener('mousemove', (e) => {
  if (!dragSel) return;
  const td = e.target.closest && e.target.closest('#grid td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  if (!dragSel.active) {
    if (r === dragSel.r && c === dragSel.c) return;
    dragSel.active = true;
    grid.classList.add('nosel');
    window.getSelection().removeAllRanges();
  }
  extendTo(r, c);
});

document.addEventListener('mouseup', () => {
  if (dragSel) { grid.classList.remove('nosel'); dragSel = null; }
});

// Sütun genişliği / satır yüksekliği
function setColWidth(c, w) {
  w = Math.max(MIN_COL_W, Math.min(MAX_COL_W, Math.round(w)));
  const sh = sheet();
  if ((sh.colW[c] || DEF_COL_W) !== w) beginOp(`colw:${c}`);
  if (w === DEF_COL_W) delete sh.colW[c]; else sh.colW[c] = w;
  const th = colHead(c);
  if (th) th.style.width = `${w}px`;
  let total = ROW_HEAD_W;
  for (let i = 0; i < dims().cols; i++) total += colWidth(i);
  grid.style.width = `${total}px`;
  positionFillHandle();
}

function setRowHeight(r, h) {
  h = Math.max(MIN_ROW_H, Math.min(MAX_ROW_H, Math.round(h)));
  const sh = sheet();
  if ((sh.rowH[r] || DEF_ROW_H) !== h) beginOp(`rowh:${r}`);
  if (h === DEF_ROW_H) delete sh.rowH[r]; else sh.rowH[r] = h;
  const tb = grid.tBodies[0];
  const tr = tb && tb.rows[r];
  if (tr) tr.style.height = `${h}px`;
  positionFillHandle();
}

function startResize(handle, e) {
  const isCol = handle.classList.contains('rs-col');
  const th = handle.parentElement;
  const idx = Number(isCol ? th.dataset.c : th.dataset.r);
  const span = isCol ? colSpan(idx) : rowSpan(idx);
  const targets = Array.from({ length: span.n }, (_, i) => span.start + i);
  const start = isCol ? e.clientX : e.clientY;
  const startSize = isCol ? colWidth(idx) : rowHeight(idx);
  const z = state.zoom.excel;
  let size = startSize;
  document.body.classList.add(isCol ? 'col-resizing' : 'row-resizing');

  const move = (ev) => {
    const d = ((isCol ? ev.clientX : ev.clientY) - start) / z;
    size = Math.round(startSize + d);
    targets.forEach((t) => (isCol ? setColWidth(t, size) : setRowHeight(t, size)));
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    document.body.classList.remove('col-resizing', 'row-resizing');
    if (size !== startSize) { setDirty(true); ensureFilled(); }
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
}

// Çift tık: sütunu içeriğe sığdır / satır yüksekliğini sıfırla
grid.addEventListener('dblclick', (e) => {
  const handle = e.target.closest('.rs-col, .rs-row');
  if (!handle) return;
  e.preventDefault();
  const th = handle.parentElement;
  if (handle.classList.contains('rs-col')) {
    const c = Number(th.dataset.c);
    const span = colSpan(c);
    for (let i = 0; i < span.n; i++) autofitCol(span.start + i);
  } else {
    const r = Number(th.dataset.r);
    const span = rowSpan(r);
    for (let i = 0; i < span.n; i++) setRowHeight(span.start + i, DEF_ROW_H);
  }
  setDirty(true);
  ensureFilled();
});

const measureCtx = document.createElement('canvas').getContext('2d');
function autofitCol(c) {
  const sample = cellEl(0, 0);
  const cs = sample ? getComputedStyle(sample) : null;
  let w = 0;
  currentData().forEach((row, r) => {
    const v = row[c];
    if (!v) return;
    const f = getFmt(r, c) || {};
    const size = f.size ? `${f.size}pt` : (cs ? cs.fontSize : '13px');
    const fam = f.font ? `"${f.font}"` : (cs ? cs.fontFamily : 'sans-serif');
    measureCtx.font = `${f.b ? 'bold' : 'normal'} ${size} ${fam}`;
    const text = isFormula(v) ? formatValue(calcValue(r, c)) : String(v);
    w = Math.max(w, measureCtx.measureText(text).width);
  });
  setColWidth(c, w ? Math.ceil(w) + 16 : DEF_COL_W);
}

// Başlık: tıkla => satır/sütun seç, sürükle => taşı
function startHeaderDrag(kind, idx, e) {
  const isCol = kind === 'col';
  const startX = e.clientX, startY = e.clientY;
  const shift = e.shiftKey;
  let moving = false;
  let block = null;   // {start, n}
  let target = null;  // hedef boşluk indeksi

  const headers = () => (isCol
    ? [...grid.tHead.rows[0].cells].slice(1)
    : [...grid.tBodies[0].rows].map((tr) => tr.cells[0]));

  const gapAt = (x, y) => {
    const hs = headers();
    for (const h of hs) {
      const rc = h.getBoundingClientRect();
      if (isCol ? x < rc.left + rc.width / 2 : y < rc.top + rc.height / 2) {
        return { gap: Number(isCol ? h.dataset.c : h.dataset.r), pos: isCol ? rc.left : rc.top };
      }
    }
    const last = hs[hs.length - 1].getBoundingClientRect();
    return { gap: hs.length, pos: isCol ? last.right : last.bottom };
  };

  const move = (ev) => {
    if (!moving) {
      if (Math.abs(ev.clientX - startX) + Math.abs(ev.clientY - startY) < 5) return;
      moving = true;
      block = isCol ? colSpan(idx) : rowSpan(idx);
      document.body.classList.add('hdr-moving');
      for (let i = 0; i < block.n; i++) {
        const h = isCol ? colHead(block.start + i) : rowHead(block.start + i);
        if (h) h.classList.add('moving');
      }
      dropInd.classList.remove('hidden');
    }
    // Kenara yaklaşınca otomatik kaydır
    const wr = gridWrap.getBoundingClientRect();
    if (isCol) {
      if (ev.clientX > wr.right - 30) gridWrap.scrollLeft += 24;
      else if (ev.clientX < wr.left + ROW_HEAD_W + 30) gridWrap.scrollLeft -= 24;
    } else if (ev.clientY > wr.bottom - 30) gridWrap.scrollTop += 24;
    else if (ev.clientY < wr.top + DEF_ROW_H + 30) gridWrap.scrollTop -= 24;

    const g = gapAt(ev.clientX, ev.clientY);
    target = g.gap;
    const valid = !(target >= block.start && target <= block.start + block.n);
    dropInd.classList.toggle('invalid', !valid);
    if (isCol) {
      dropInd.style.left = `${g.pos - 1}px`; dropInd.style.top = `${wr.top}px`;
      dropInd.style.width = '3px'; dropInd.style.height = `${wr.height}px`;
    } else {
      dropInd.style.left = `${wr.left}px`; dropInd.style.top = `${g.pos - 1}px`;
      dropInd.style.width = `${wr.width}px`; dropInd.style.height = '3px';
    }
  };

  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    if (!moving) {
      if (isCol) selectWholeCols(idx, shift); else selectWholeRows(idx, shift);
      return;
    }
    document.body.classList.remove('hdr-moving');
    dropInd.classList.add('hidden');
    grid.querySelectorAll('th.moving').forEach((h) => h.classList.remove('moving'));
    if (target == null) return;
    const at = isCol ? moveCols(block.start, block.n, target) : moveRows(block.start, block.n, target);
    if (at < 0) return;
    renderGrid();
    const d = dims();
    if (isCol) {
      state.sel = { r: state.sel.r, c: at };
      state.range = { r1: 0, c1: at, r2: d.rows - 1, c2: at + block.n - 1 };
    } else {
      state.sel = { r: at, c: state.sel.c };
      state.range = { r1: at, c1: 0, r2: at + block.n - 1, c2: d.cols - 1 };
    }
    state.rangeEnd = { r: state.range.r2, c: state.range.c2 };
    selectCell(state.sel.r, state.sel.c, true, true);
    showStatus(isCol ? 'Sütun taşındı' : 'Satır taşındı', 1200);
  };

  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
}

// Formül çubuğu
formulaInput.addEventListener('input', () => {
  const { r, c } = state.sel;
  history.typing = true;
  try { setCell(r, c, formulaInput.value); } finally { history.typing = false; }
  const td = cellEl(r, c);
  if (td) { td.textContent = formulaInput.value; applyCellStyle(td, getFmt(r, c), isNumeric(formulaInput.value)); }
});
formulaInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); selectCell(state.sel.r + 1, state.sel.c); }
  if (e.key === 'Escape') { selectCell(state.sel.r, state.sel.c); }
});
formulaInput.addEventListener('focus', () => rememberDvValue(state.sel.r, state.sel.c));
formulaInput.addEventListener('blur', () => { enforceValidation(state.sel.r, state.sel.c); if (calcDirty) recalcAll(); refreshCell(state.sel.r, state.sel.c); });

// ===================== Açılır menü / bağlam menüsü =====================

let menuOwner = null;

function showMenu(items, x, y, owner = null, opts = {}) {
  hidePalette();
  menuEl.innerHTML = '';
  menuEl.style.minWidth = opts.minWidth ? `${opts.minWidth}px` : '';
  menuEl.classList.toggle('dv-menu', !!opts.list);
  items.forEach((it) => {
    if (it.sep) { const s = document.createElement('div'); s.className = 'menu-sep'; menuEl.appendChild(s); return; }
    const d = document.createElement('div');
    d.className = 'menu-item' + (it.disabled ? ' disabled' : '');
    const label = document.createElement('span');
    label.textContent = it.label;
    d.appendChild(label);
    if (it.hint) { const h = document.createElement('span'); h.className = 'hint'; h.textContent = it.hint; d.appendChild(h); }
    if (it.swatch) { const sw = document.createElement('span'); sw.className = 'menu-swatch'; sw.style.background = it.swatch; d.prepend(sw); }
    d.addEventListener('click', () => { hideMenu(); it.action(); });
    menuEl.appendChild(d);
  });
  menuOwner = owner;
  menuEl.classList.remove('hidden');
  menuEl.style.left = '0px'; menuEl.style.top = '0px';
  const rc = menuEl.getBoundingClientRect();
  menuEl.style.left = `${Math.max(4, Math.min(x, window.innerWidth - rc.width - 4))}px`;
  menuEl.style.top = `${Math.max(4, Math.min(y, window.innerHeight - rc.height - 4))}px`;
  if (opts.focus != null) menuFocus(opts.focus);
}

// Menüde klavyeyle gezinme (ok tuşları, Enter; açılır listede harfe göre atlama)
function menuFocus(idx) {
  const items = [...menuEl.querySelectorAll('.menu-item:not(.disabled)')];
  items.forEach((d, i) => d.classList.toggle('focus', i === idx));
  if (items[idx]) items[idx].scrollIntoView({ block: 'nearest' });
}
document.addEventListener('keydown', (e) => {
  if (menuEl.classList.contains('hidden')) return;
  const items = [...menuEl.querySelectorAll('.menu-item:not(.disabled)')];
  if (!items.length) return;
  const cur = items.findIndex((d) => d.classList.contains('focus'));
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault(); e.stopPropagation();
    menuFocus((cur + (e.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length);
  } else if ((e.key === 'Enter' || (e.key === ' ' && menuEl.classList.contains('dv-menu'))) && cur >= 0) {
    e.preventDefault(); e.stopPropagation();
    items[cur].click();
  } else if (e.key === 'Tab') hideMenu();
  else if (menuEl.classList.contains('dv-menu') && e.key.length === 1 && !e.ctrlKey && !e.altKey && !e.metaKey) {
    e.preventDefault(); e.stopPropagation();
    const k = e.key.toLocaleLowerCase('tr');
    const starts = (d) => d.textContent.toLocaleLowerCase('tr').startsWith(k);
    let j = items.findIndex((d, i) => i > cur && starts(d));
    if (j < 0) j = items.findIndex(starts);
    if (j >= 0) menuFocus(j);
  }
}, true);

function hideMenu() {
  menuEl.classList.add('hidden');
  menuOwner = null;
}
function hidePopups() { hideMenu(); hidePalette(); }

document.addEventListener('mousedown', (e) => {
  const menuOpen = !menuEl.classList.contains('hidden');
  const palOpen = !paletteEl.classList.contains('hidden');
  if (!menuOpen && !palOpen) return;
  if (menuEl.contains(e.target) || paletteEl.contains(e.target)) return;
  const btn = e.target.closest('[data-xl-menu], [data-wmenu], #wColor, #wFill, #xlColor, #xlFill, #dvArrow');
  const owner = btn ? (btn.dataset.xlMenu || btn.dataset.wmenu || btn.id) : null;
  const openOwner = menuOpen ? menuOwner : paletteOwner;
  popupSuppress = owner && owner === openOwner ? owner : null;
  hidePopups();
});
window.addEventListener('blur', hidePopups);
window.addEventListener('resize', hidePopups);

function afterStructChange(r, c) {
  renderGrid();
  selectCell(r, c, true, false);
}

function rowItems(r) {
  const span = rowSpan(r);
  const n = span.n, s = span.start, e = s + n - 1;
  const used = usedDims();
  const label = (one, many) => (n > 1 ? many.replace('%n', n) : one);
  const moveTo = (to) => {
    const at = moveRows(s, n, to);
    if (at < 0) return;
    renderGrid();
    selectWholeRows(at, false);
    if (n > 1) { state.range.r2 = at + n - 1; highlightSel(); }
  };
  return [
    { label: label('Üste satır ekle', 'Üste %n satır ekle'), action: () => { insertRows(s, n); afterStructChange(s, state.sel.c); } },
    { label: label('Alta satır ekle', 'Alta %n satır ekle'), action: () => { insertRows(e + 1, n); afterStructChange(e + 1, state.sel.c); } },
    { label: 'En başa satır ekle', action: () => { insertRows(0, 1); afterStructChange(0, state.sel.c); } },
    { label: 'En sona satır ekle', hint: `${used.rows + 1}. satır`, action: () => { insertRows(used.rows, 1); afterStructChange(used.rows, state.sel.c); } },
    { sep: true },
    { label: 'Yukarı taşı', disabled: s === 0, action: () => moveTo(s - 1) },
    { label: 'Aşağı taşı', action: () => moveTo(e + 2) },
    { sep: true },
    { label: 'Satır yüksekliği…', hint: `${rowHeight(r)} px`, action: async () => {
      const v = await askText(label('Satır yüksekliği (piksel):', '%n satır için yükseklik (piksel):'), String(rowHeight(r)));
      const h = Number(v);
      if (v === null || !h) return;
      for (let i = s; i <= e; i++) setRowHeight(i, h);
      setDirty(true); ensureFilled();
    } },
    { label: 'Yüksekliği sıfırla', action: () => { for (let i = s; i <= e; i++) setRowHeight(i, DEF_ROW_H); setDirty(true); ensureFilled(); } },
    { sep: true },
    { label: label('Satırı temizle', '%n satırı temizle'), action: () => { clearRows(s, n); renderGrid(); } },
    { label: label('Satırı sil', '%n satırı sil'), action: () => { deleteRows(s, n); afterStructChange(s, state.sel.c); } },
  ];
}

function colItems(c) {
  const span = colSpan(c);
  const n = span.n, s = span.start, e = s + n - 1;
  const used = usedDims();
  const label = (one, many) => (n > 1 ? many.replace('%n', n) : one);
  const moveTo = (to) => {
    const at = moveCols(s, n, to);
    if (at < 0) return;
    renderGrid();
    selectWholeCols(at, false);
    if (n > 1) { state.range.c2 = at + n - 1; highlightSel(); }
  };
  return [
    { label: label('Sola sütun ekle', 'Sola %n sütun ekle'), action: () => { insertCols(s, n); afterStructChange(state.sel.r, s); } },
    { label: label('Sağa sütun ekle', 'Sağa %n sütun ekle'), action: () => { insertCols(e + 1, n); afterStructChange(state.sel.r, e + 1); } },
    { label: 'En başa sütun ekle', action: () => { insertCols(0, 1); afterStructChange(state.sel.r, 0); } },
    { label: 'En sona sütun ekle', hint: colName(used.cols), action: () => { insertCols(used.cols, 1); afterStructChange(state.sel.r, used.cols); } },
    { sep: true },
    { label: 'Sola taşı', disabled: s === 0, action: () => moveTo(s - 1) },
    { label: 'Sağa taşı', action: () => moveTo(e + 2) },
    { sep: true },
    { label: 'Sütun genişliği…', hint: `${colWidth(c)} px`, action: async () => {
      const v = await askText(label('Sütun genişliği (piksel):', '%n sütun için genişlik (piksel):'), String(colWidth(c)));
      const w = Number(v);
      if (v === null || !w) return;
      for (let i = s; i <= e; i++) setColWidth(i, w);
      setDirty(true); ensureFilled();
    } },
    { label: 'Genişliği içeriğe sığdır', action: () => { for (let i = s; i <= e; i++) autofitCol(i); setDirty(true); ensureFilled(); } },
    { label: 'Genişliği sıfırla', action: () => { for (let i = s; i <= e; i++) setColWidth(i, DEF_COL_W); setDirty(true); ensureFilled(); } },
    { sep: true },
    { label: label('Sütunu topla', '%n sütunu topla'), hint: 'Σ', action: () => {
      const used2 = usedDims();
      setRange({ r1: 0, c1: s, r2: Math.max(0, used2.rows - 1), c2: e }, { r: 0, c: s });
      autoFunc('SUM');
    } },
    { sep: true },
    { label: label('Sütunu temizle', '%n sütunu temizle'), action: () => { clearCols(s, n); renderGrid(); } },
    { label: label('Sütunu sil', '%n sütunu sil'), action: () => { deleteCols(s, n); afterStructChange(state.sel.r, s); } },
  ];
}

function cellItems(r, c) {
  const rs = rowSpan(r), cs = colSpan(c);
  const lbl = (n, one, many) => (n > 1 ? many.replace('%n', n) : one);
  const q = queryAt(r, c);
  const items = q ? [
    { label: `⟳ "${q.name}" sorgusunu güncelle`, hint: 'Alt+F5', action: () => refreshQuery(q, state.activeSheet) },
    { label: 'Sorguyu düzenle…', action: () => openQueryDialog(q, state.activeSheet) },
    { sep: true },
  ] : [];
  const dv = validationAt(r, c);
  if (isListValidation(dv)) items.push({ label: 'Listeden seç…', hint: 'Alt+↓', action: () => openDropdown(r, c) });
  items.push({ label: isListValidation(dv) ? 'Açılır listeyi düzenle…' : 'Açılır liste ekle…', action: () => openValidationDialog() });
  if (dv) items.push({ label: 'Açılır listeyi kaldır', action: () => removeValidation() });
  items.push({ sep: true });
  items.push(
    { label: 'Kes', hint: 'Ctrl+X', action: async () => { const t = copySelection(true); if (t !== null) { await writeClipboard(t); clearRange(); } } },
    { label: 'Kopyala', hint: 'Ctrl+C', action: async () => { const t = copySelection(false); if (t !== null) await writeClipboard(t); } },
    { label: 'Yapıştır', hint: 'Ctrl+V', action: async () => {
      try {
        const text = await navigator.clipboard.readText();
        if (text) pasteAt(text, selRange().r1, selRange().c1);
      } catch { showStatus('Pano okunamadı'); }
    } },
    { label: 'Yalnızca değerleri yapıştır', disabled: !clip, action: () => { if (clip) pasteSnapshot(clip, selRange().r1, selRange().c1, true); } },
    { sep: true },
    { label: 'Biçimi kopyala', action: () => { fmtClip = getFmt(state.sel.r, state.sel.c) ? { ...getFmt(state.sel.r, state.sel.c) } : {}; showStatus('Biçim kopyalandı; hedefi seçip "Biçimi yapıştır"', 2000); } },
    { label: 'Biçimi yapıştır', disabled: !fmtClip, action: () => { if (fmtClip && forEachSel((rr, cc) => { replaceFmt(rr, cc, fmtClip); refreshCell(rr, cc); })) refreshXlToolbar(); } },
    { sep: true },
    { label: 'Aşağı doldur', hint: 'Ctrl+D', action: () => fillFrom('down') },
    { label: 'Sağa doldur', hint: 'Ctrl+R', action: () => fillFrom('right') },
    { label: 'Toplam ekle', hint: 'Alt+=', action: () => autoFunc('SUM') },
    { sep: true },
    { label: lbl(rs.n, 'Üste satır ekle', 'Üste %n satır ekle'), action: () => { insertRows(rs.start, rs.n); afterStructChange(rs.start, c); } },
    { label: lbl(rs.n, 'Alta satır ekle', 'Alta %n satır ekle'), action: () => { insertRows(rs.start + rs.n, rs.n); afterStructChange(rs.start + rs.n, c); } },
    { label: lbl(cs.n, 'Sola sütun ekle', 'Sola %n sütun ekle'), action: () => { insertCols(cs.start, cs.n); afterStructChange(r, cs.start); } },
    { label: lbl(cs.n, 'Sağa sütun ekle', 'Sağa %n sütun ekle'), action: () => { insertCols(cs.start + cs.n, cs.n); afterStructChange(r, cs.start + cs.n); } },
    { sep: true },
    { label: lbl(rs.n, 'Satırı sil', '%n satırı sil'), action: () => { deleteRows(rs.start, rs.n); afterStructChange(rs.start, c); } },
    { label: lbl(cs.n, 'Sütunu sil', '%n sütunu sil'), action: () => { deleteCols(cs.start, cs.n); afterStructChange(r, cs.start); } },
    { sep: true },
    { label: 'İçeriği temizle', hint: 'Delete', action: () => clearRange() },
    { label: 'Biçimi temizle', action: clearFmtSel },
  );
  return items;
}

async function writeClipboard(text) {
  try { await navigator.clipboard.writeText(text); } catch { showStatus('Panoya yazılamadı'); }
}

grid.addEventListener('contextmenu', (e) => {
  e.preventDefault();
  const th = e.target.closest('th');
  if (th && th.dataset.c !== undefined) {
    const c = Number(th.dataset.c);
    if (!(state.range && c >= state.range.c1 && c <= state.range.c2)) selectWholeCols(c, false);
    showMenu(colItems(c), e.clientX, e.clientY);
    return;
  }
  if (th && th.dataset.r !== undefined) {
    const r = Number(th.dataset.r);
    if (!(state.range && r >= state.range.r1 && r <= state.range.r2)) selectWholeRows(r, false);
    showMenu(rowItems(r), e.clientX, e.clientY);
    return;
  }
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  if (!inRange(r, c)) selectCell(r, c);
  showMenu(cellItems(r, c), e.clientX, e.clientY);
});

function openToolbarMenu(kind, btn) {
  const rc = btn.getBoundingClientRect();
  let items;
  if (kind === 'row') items = rowItems(state.sel.r);
  else if (kind === 'col') items = colItems(state.sel.c);
  else if (kind === 'sum') {
    items = AUTO_FUNCS.map((f) => ({ label: f.label, hint: `=${f.tr}(…)`, action: () => autoFunc(f.key) }));
    items.push({ sep: true });
    items.push({ label: 'Kullanım', hint: 'seçim altına / sağına yazar', disabled: true, action: () => {} });
  } else if (kind === 'table') {
    items = Object.entries(TABLE_STYLES).map(([k, st]) => ({ label: st.name, swatch: st.head || st.border, action: () => applyTableStyle(k) }));
    items.push({ sep: true });
    items.push({ label: 'Tablo biçimini kaldır', action: () => applyTableStyle(null) });
    items.push({ sep: true });
    items.push({ label: 'Nasıl?', hint: 'alanı seçin ya da içindeki bir hücreye tıklayın', disabled: true, action: () => {} });
  } else if (kind === 'data') items = dataMenuItems();
  else return;
  showMenu(items, rc.left, rc.bottom + 2, kind);
}

// ===================== Sayfa işlemleri =====================

async function excelAction(action) {
  switch (action) {
    case 'add-sheet': {
      beginOp();
      let n = state.sheets.length + 1;
      while (state.sheets.some((s) => s.name === `Sayfa${n}`)) n++;
      state.sheets.push({ name: `Sayfa${n}`, data: [], colW: {}, rowH: {}, fmt: {}, queries: [], validations: [] });
      state.activeSheet = state.sheets.length - 1;
      state.sel = { r: 0, c: 0 };
      state.range = null;
      invalidateCalc();
      setDirty(true); renderTabs(); renderGrid();
      break;
    }
    case 'rename-sheet': {
      const name = await askText('Sayfa adı:', state.sheets[state.activeSheet].name);
      if (name && name.trim()) { beginOp(); state.sheets[state.activeSheet].name = name.trim().slice(0, 31); setDirty(true); renderTabs(); }
      break;
    }
    case 'del-sheet':
      if (state.sheets.length <= 1) { showStatus('Son sayfa silinemez'); break; }
      if (!window.confirm(`"${state.sheets[state.activeSheet].name}" sayfası silinsin mi?`)) break;
      beginOp();
      state.sheets.splice(state.activeSheet, 1);
      state.activeSheet = Math.max(0, state.activeSheet - 1);
      state.sel = { r: 0, c: 0 };
      state.range = null;
      invalidateCalc();
      setDirty(true); renderTabs(); renderGrid();
      break;
    case 'clear-fmt':
      clearFmtSel();
      break;
    case 'dropdown':
      openValidationDialog();
      break;
    case 'undo':
      xlUndo();
      break;
    case 'redo':
      xlRedo();
      break;
    default:
      break;
  }
}

// Kayıt için boş satır/sütunları kırp, özel boyutları, biçimleri ve formül sonuçlarını ekle
function trimmedSheets() {
  const saveIdx = state.activeSheet;
  const out = state.sheets.map((s, idx) => {
    const rows = s.data.map((row) => {
      let end = row.length;
      while (end > 0 && (row[end - 1] === '' || row[end - 1] == null)) end--;
      return row.slice(0, end).map((v) => (isFormula(v) ? toFileFormula(v) : v));
    });
    let end = rows.length;
    while (end > 0 && rows[end - 1].length === 0) end--;
    const colWidths = {};
    Object.entries(s.colW).forEach(([k, v]) => { if (v && v !== DEF_COL_W && Number(k) < MAX_COLS) colWidths[k] = v; });
    const rowHeights = {};
    Object.entries(s.rowH).forEach(([k, v]) => { if (v && v !== DEF_ROW_H && Number(k) < MAX_ROWS) rowHeights[k] = v; });
    const fmt = {};
    Object.entries(s.fmt).forEach(([k, v]) => { const [r, c] = k.split(',').map(Number); if (r < MAX_ROWS && c < MAX_COLS && Object.keys(v).length) fmt[k] = v; });
    // Formül sonuçları (bu sayfayı geçici olarak etkinleştirip hesapla)
    const calc = {};
    state.activeSheet = idx;
    calcCache.clear();
    s.data.forEach((row, r) => row.forEach((v, c) => {
      if (!isFormula(v)) return;
      const res = calcValue(r, c);
      if (typeof res === 'number' || typeof res === 'string' || typeof res === 'boolean') calc[fmtKey(r, c)] = res;
    }));
    const queries = sheetQueries(s).filter((q) => q.ref).map((q) => ({ ...q, ref: { ...q.ref } }));
    const validations = sheetValidations(s).filter((v) => v.ref && v.ref.r1 < MAX_ROWS && v.ref.c1 < MAX_COLS)
      .map((v) => ({ ...v, ref: { ...v.ref, r2: Math.min(v.ref.r2, MAX_ROWS - 1), c2: Math.min(v.ref.c2, MAX_COLS - 1) } }));
    return { name: s.name, data: rows.slice(0, end), colWidths, rowHeights, fmt, calc, queries, validations };
  });
  state.activeSheet = saveIdx;
  calcCache.clear();
  return out;
}

// ===================== Veri doğrulama: açılır liste =====================
// sheet.validations: [{ ref:{r1,c1,r2,c2}, type:'list', items:[...] | range:'Sayfa2!A1:A5', allowBlank, strict, raw? }]
// `raw` olanlar Excel'in diğer doğrulama türleridir (sayı, tarih…): gösterilmez, dosyaya olduğu gibi geri yazılır.

const dvDlg = $('#dvDlg');
const dvArrow = $('#dvArrow');
const dvEl = {
  title: $('#dvTitle'), ref: $('#dvRef'), kind: $('#dvKind'), items: $('#dvItems'), range: $('#dvRange'),
  blank: $('#dvBlank'), strict: $('#dvStrict'), remove: $('#dvRemove'), preview: $('#dvPreview'), form: $('#dvForm'),
};
let dvEditing = null; // diyalogda düzenlenen mevcut doğrulama
let dvPrev = null;    // odaklanılan liste hücresinin önceki değeri { r, c, v }

function sheetValidations(sh) { if (!sh.validations) sh.validations = []; return sh.validations; }
function isListValidation(v) { return !!v && v.type === 'list' && !v.raw && !!v.ref; }
function validationAt(r, c, sheetIdx = state.activeSheet) {
  return sheetValidations(state.sheets[sheetIdx]).find((v) => v.ref && r >= v.ref.r1 && r <= v.ref.r2 && c >= v.ref.c1 && c <= v.ref.c2) || null;
}
function rectsIntersect(a, b) { return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2; }
function selectionHasValidation() {
  const g = selRange();
  return sheetValidations(sheet()).some((v) => v.ref && rectsIntersect(v.ref, g));
}
// a − b (kesişiyorlarsa): kalan parçalar (en çok 4 dikdörtgen)
function subtractRect(a, b) {
  if (!rectsIntersect(a, b)) return [a];
  const out = [];
  if (a.r1 < b.r1) out.push({ r1: a.r1, c1: a.c1, r2: b.r1 - 1, c2: a.c2 });
  if (a.r2 > b.r2) out.push({ r1: b.r2 + 1, c1: a.c1, r2: a.r2, c2: a.c2 });
  const r1 = Math.max(a.r1, b.r1), r2 = Math.min(a.r2, b.r2);
  if (a.c1 < b.c1) out.push({ r1, c1: a.c1, r2, c2: b.c1 - 1 });
  if (a.c2 > b.c2) out.push({ r1, c1: b.c2 + 1, r2, c2: a.c2 });
  return out;
}

const quoteSheetName = (n) => (/^[A-Za-z_][\w.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);

// "Sayfa2!A1:B5" / "'Liste Sayfası'!A1" / "=A1:A9" / "$A$1" => { sheetIdx, r1, c1, r2, c2 } ya da null
function parseRangeRef(s, baseSheet = state.activeSheet) {
  const m = /^\s*=?\s*(?:(?:'((?:[^']|'')+)'|([^'!:]+))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)\s*$/.exec(s || '');
  if (!m) return null;
  let sheetIdx = baseSheet;
  const name = m[1] ? m[1].replace(/''/g, "'") : m[2] ? m[2].trim() : null;
  if (name !== null) {
    sheetIdx = state.sheets.findIndex((x) => x.name.toLocaleLowerCase('tr') === name.toLocaleLowerCase('tr'));
    if (sheetIdx < 0) return null;
  }
  const parts = m[3].replace(/\$/g, '').split(':');
  const a = parseCellRef(parts[0]), b = parts[1] ? parseCellRef(parts[1]) : a;
  if (!a || !b) return null;
  return { sheetIdx, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}
function rangeRefText(g, baseSheet = state.activeSheet) {
  return (g.sheetIdx !== baseSheet ? `${quoteSheetName(state.sheets[g.sheetIdx].name)}!` : '') + refText(g);
}

// Listenin seçenekleri: yazılan değerler ya da aralıktaki hesaplanmış değerler (boşlar atılır, tekrarlar tek)
function validationOptions(v) {
  if (!v || v.type !== 'list' || v.raw) return [];
  let vals = [];
  if (v.range) {
    const g = parseRangeRef(v.range);
    if (!g || rangeSize(g) > MAX_OP_CELLS) return [];
    const saved = state.activeSheet;
    if (g.sheetIdx !== saved) { state.activeSheet = g.sheetIdx; calcCache.clear(); }
    try {
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const raw = getCell(r, c);
        vals.push(isFormula(raw) ? formatValue(calcValue(r, c)) : raw);
      }
    } finally { if (g.sheetIdx !== saved) { state.activeSheet = saved; calcCache.clear(); } }
  } else vals = v.items || [];
  const seen = new Set(), out = [];
  vals.forEach((x) => { const t = String(x ?? '').trim(); if (t !== '' && !seen.has(t)) { seen.add(t); out.push(t); } });
  return out;
}

// Etkin hücrenin sağındaki ▾ düğmesi
function positionDvArrow() {
  if (state.mode !== 'excel' || isMulti() || !dvArrow) { if (dvArrow) dvArrow.classList.add('hidden'); return; }
  const { r, c } = state.sel;
  const td = cellEl(r, c);
  if (!td || !isListValidation(validationAt(r, c))) { dvArrow.classList.add('hidden'); return; }
  const tr = td.getBoundingClientRect(), wr = gridWrap.getBoundingClientRect();
  dvArrow.style.left = `${tr.right - wr.left + gridWrap.scrollLeft}px`;
  dvArrow.style.top = `${tr.top - wr.top + gridWrap.scrollTop}px`;
  dvArrow.style.height = `${Math.max(16, tr.height)}px`;
  dvArrow.classList.remove('hidden');
}
dvArrow.addEventListener('mousedown', (e) => e.preventDefault()); // hücre odağı kalsın
dvArrow.addEventListener('click', () => { if (popupSuppress === 'dvArrow') { popupSuppress = null; return; } openDropdown(); });

function openDropdown(r = state.sel.r, c = state.sel.c) {
  const v = validationAt(r, c);
  if (!isListValidation(v)) return false;
  const opts = validationOptions(v);
  const cur = getCell(r, c);
  const td = cellEl(r, c);
  const rc = td ? td.getBoundingClientRect() : { left: 100, bottom: 100, width: 120 };
  const MAX_SHOW = 300;
  const items = opts.slice(0, MAX_SHOW).map((o) => ({ label: o, hint: o === cur ? '✓' : '', action: () => pickOption(r, c, o) }));
  if (!items.length) items.push({ label: 'Liste boş', hint: v.range || '', disabled: true, action: () => {} });
  if (opts.length > MAX_SHOW) items.push({ label: `… ${opts.length - MAX_SHOW} seçenek daha`, disabled: true, action: () => {} });
  items.push({ sep: true });
  if (cur !== '') items.push({ label: 'Temizle', action: () => pickOption(r, c, '') });
  items.push({ label: 'Listeyi düzenle…', action: () => openValidationDialog(v) });
  let focus = opts.findIndex((o) => o === cur);
  if (focus < 0) focus = 0;
  showMenu(items, rc.left, rc.bottom + 1, 'dvArrow', { list: true, minWidth: Math.min(420, Math.max(140, rc.width + 24)), focus });
  return true;
}

function pickOption(r, c, o) {
  dvPrev = null;
  const td = cellEl(r, c);
  if (td && td === document.activeElement && td.textContent !== o) td.textContent = o;
  setCell(r, c, o);
  endOpGroup();
  editing = false;
  refreshCell(r, c);
  recalcAll();
  selectCell(r, c);
}

// Liste dışı değer girişini engelleme: hücreye girilince önceki değer saklanır, çıkışta denetlenir
function rememberDvValue(r, c) {
  const v = validationAt(r, c);
  dvPrev = isListValidation(v) && v.strict !== false ? { r, c, v: getCell(r, c) } : null;
}
function enforceValidation(r, c) {
  if (!dvPrev || dvPrev.r !== r || dvPrev.c !== c) return;
  const prev = dvPrev; dvPrev = null;
  const v = validationAt(r, c);
  if (!isListValidation(v) || v.strict === false) return;
  const val = getCell(r, c);
  if (val === '' || val === prev.v) return;
  const shown = isFormula(val) ? formatValue(calcValue(r, c)) : val;
  const opts = validationOptions(v);
  const key = (s) => String(s).trim().toLocaleLowerCase('tr');
  if (opts.some((o) => key(o) === key(shown))) return;
  const data = currentData();
  if (data[r]) { data[r][c] = prev.v; invalidateCalc(); }
  refreshCell(r, c);
  recalcAll();
  if (state.sel.r === r && state.sel.c === c && document.activeElement !== formulaInput) formulaInput.value = prev.v;
  const list = opts.slice(0, 6).join(', ') + (opts.length > 6 ? '…' : '');
  showStatus(`"${shown}" listede yok; ${refText({ r1: r, c1: c, r2: r, c2: c })} önceki değerine döndü. Seçenekler: ${list || '(boş)'}`, 5000);
}

// ---- Diyalog ----

function dvUpdateKind() {
  const range = dvEl.kind.value === 'range';
  dvDlg.classList.toggle('kind-range', range);
  dvUpdatePreview();
}
function dvItemsFromText(text) {
  const parts = /[;\n]/.test(text) ? text.split(/[;\n]/) : text.split(',');
  const seen = new Set(), out = [];
  parts.forEach((p) => { const t = p.trim(); if (t && !seen.has(t)) { seen.add(t); out.push(t); } });
  return out;
}
function dvFromDialog() {
  const v = { type: 'list', allowBlank: dvEl.blank.checked, strict: dvEl.strict.checked };
  if (dvEl.kind.value === 'range') {
    const g = parseRangeRef(dvEl.range.value);
    if (!g) return { error: 'Kaynak aralığı anlaşılmadı. Örnek: A1:A20 ya da Sayfa2!A1:A20' };
    if (rangeSize(g) > MAX_OP_CELLS) return { error: 'Kaynak aralığı çok büyük' };
    v.range = rangeRefText(g);
  } else {
    v.items = dvItemsFromText(dvEl.items.value);
    if (!v.items.length) return { error: 'En az bir liste değeri yazın (noktalı virgülle ayırın)' };
    const joined = v.items.join(',');
    if (joined.length > 255) return { error: `Liste çok uzun (${joined.length} karakter; Excel sınırı 255). Değerleri bir hücre aralığına yazıp "Hücre aralığından al" seçin.` };
  }
  return { v };
}
function dvUpdatePreview() {
  const res = dvFromDialog();
  if (res.error) { dvEl.preview.textContent = res.error; dvEl.preview.className = 'hint err'; return; }
  const opts = validationOptions(res.v);
  dvEl.preview.className = 'hint';
  dvEl.preview.textContent = opts.length ? `${opts.length} seçenek: ${opts.slice(0, 8).join(' · ')}${opts.length > 8 ? ' · …' : ''}` : 'Aralıkta henüz değer yok (boş hücreler atlanır)';
}

function openValidationDialog(existing = null) {
  hidePopups();
  const g = selRange();
  const v = existing || validationAt(state.sel.r, state.sel.c);
  dvEditing = isListValidation(v) ? v : null;
  dvEl.title.textContent = dvEditing ? 'Açılır listeyi düzenle' : 'Açılır liste ekle';
  dvEl.ref.value = refText(dvEditing && !isMulti() ? dvEditing.ref : g);
  dvEl.kind.value = dvEditing && dvEditing.range ? 'range' : 'items';
  dvEl.items.value = dvEditing && dvEditing.items ? dvEditing.items.join('; ') : '';
  dvEl.range.value = dvEditing && dvEditing.range ? dvEditing.range : '';
  dvEl.blank.checked = dvEditing ? dvEditing.allowBlank !== false : true;
  dvEl.strict.checked = dvEditing ? dvEditing.strict !== false : true;
  dvEl.remove.classList.toggle('hidden', !dvEditing);
  dvUpdateKind();
  dvDlg.returnValue = 'cancel';
  dvDlg.showModal();
  (dvEl.kind.value === 'range' ? dvEl.range : dvEl.items).focus();
}

dvEl.kind.addEventListener('change', dvUpdateKind);
dvEl.items.addEventListener('input', dvUpdatePreview);
dvEl.range.addEventListener('input', dvUpdatePreview);
dvEl.form.addEventListener('submit', (e) => {
  const btn = e.submitter;
  if (!btn || btn.value !== 'ok') return;
  const g = parseRangeRef(dvEl.ref.value);
  if (!g || g.sheetIdx !== state.activeSheet) { e.preventDefault(); showStatus('Uygulanacak hücreler anlaşılmadı. Bu sayfadan bir aralık yazın, örnek: A2:A50', 4000); dvEl.ref.focus(); return; }
  if (rangeSize(g) > 200000) { e.preventDefault(); showStatus('Alan çok büyük', 3000); return; }
  const res = dvFromDialog();
  if (res.error) { e.preventDefault(); showStatus(res.error, 4000); return; }
  if (res.v.range) {
    const src = parseRangeRef(res.v.range);
    if (src.sheetIdx === g.sheetIdx && rectsIntersect(src, g)) { e.preventDefault(); showStatus('Kaynak aralığı, listenin uygulandığı hücrelerle çakışıyor', 4000); return; }
  }
  applyValidation({ ...res.v, ref: { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 } }, dvEditing);
});
dvDlg.addEventListener('close', () => {
  if (dvDlg.returnValue === 'remove' && dvEditing) applyValidation(null, dvEditing);
  dvEditing = null;
  selectCell(state.sel.r, state.sel.c);
});

// v: yeni doğrulama (null => yalnızca kaldır); replace: yerine geçtiği mevcut doğrulama
function applyValidation(v, replace = null) {
  beginOp();
  const sh = sheet();
  const next = [];
  sheetValidations(sh).forEach((o) => {
    if (o === replace) return;
    if (!v || !o.ref || !rectsIntersect(o.ref, v.ref)) { next.push(o); return; }
    subtractRect(o.ref, v.ref).forEach((piece) => next.push({ ...o, ref: piece }));
  });
  if (v) next.push(v);
  sh.validations = next;
  endOpGroup();
  setDirty(true);
  renderGrid();
  if (v) {
    setRange(v.ref, { r: v.ref.r1, c: v.ref.c1 });
    showStatus(`Açılır liste uygulandı: ${refText(v.ref)}`, 2000);
  }
}

// Seçimdeki tüm doğrulamaları kaldır
function removeValidation(g = selRange()) {
  if (!selectionHasValidation()) { showStatus('Seçimde açılır liste yok', 1500); return; }
  beginOp();
  const sh = sheet();
  const next = [];
  sheetValidations(sh).forEach((o) => {
    if (!o.ref || !rectsIntersect(o.ref, g)) { next.push(o); return; }
    subtractRect(o.ref, g).forEach((piece) => next.push({ ...o, ref: piece }));
  });
  sh.validations = next;
  endOpGroup();
  setDirty(true);
  renderGrid();
  highlightSel();
  showStatus(`Açılır liste kaldırıldı: ${refText(g)}`, 1500);
}

// ===================== SQL Server verisi (bağlantılar ve sorgu tabloları) =====================
// Bağlantılar çalışma kitabına (state.connections), sorgular bulundukları sayfaya (sheet.queries) aittir.
// Sorgu: { id, name, connectionId, ref: {r1,c1,r2,c2} | null, headers, kind, tableName, lastRefresh }

const queryDlg = $('#queryDlg'), queriesDlg = $('#queriesDlg'), credDlg = $('#credDlg');
const sessionPwd = {}; // bağlantı id => bu oturum için girilen parola (dosyaya yazılmaz)
let sqlBusy = false;

function sheetQueries(sh) { if (!sh.queries) sh.queries = []; return sh.queries; }
function connOf(q) { return state.connections.find((c) => c.id === q.connectionId) || null; }
function allQueries() {
  const out = [];
  state.sheets.forEach((s, i) => sheetQueries(s).forEach((q) => out.push({ q, sheetIdx: i })));
  return out;
}
function queryAt(r, c, sheetIdx = state.activeSheet) {
  return sheetQueries(state.sheets[sheetIdx]).find((q) => q.ref && r >= q.ref.r1 && r <= q.ref.r2 && c >= q.ref.c1 && c <= q.ref.c2) || null;
}
function nextId(list) { return list.reduce((m, x) => Math.max(m, Number(x.id) || 0), 0) + 1; }
function refText(g) {
  if (!g) return 'konum yok';
  const a = `${colName(g.c1)}${g.r1 + 1}`, b = `${colName(g.c2)}${g.r2 + 1}`;
  return a === b ? a : `${a}:${b}`;
}
function parseCellRef(s) {
  const m = /^\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*$/.exec(s || '');
  if (!m) return null;
  const r = Number(m[2]) - 1, c = colIndex(m[1]);
  if (r < 0 || r >= MAX_ROWS || c < 0 || c >= MAX_COLS) return null;
  return { r, c };
}
function connLabel(c) { return `${c.server || '?'}${c.database ? ' / ' + c.database : ''}`; }

// Satır / sütun ekleme-silme sonrası sorgu ve açılır liste aralıklarını kaydır (n<0: silme)
function shiftQueries(sh, axis, at, n) {
  shiftRefs(sheetQueries(sh), axis, at, n);
  shiftRefs(sheetValidations(sh), axis, at, n);
  sh.validations = sheetValidations(sh).filter((v) => v.ref);
}
function shiftRefs(list, axis, at, n) {
  const [k1, k2] = axis === 'r' ? ['r1', 'r2'] : ['c1', 'c2'];
  list.forEach((q) => {
    if (!q.ref) return;
    let s = q.ref[k1], e = q.ref[k2];
    if (n > 0) {
      if (at <= s) { s += n; e += n; } else if (at <= e) e += n;
    } else {
      const d = -n, del1 = at, del2 = at + d - 1;
      if (s >= del1 && e <= del2) { q.ref = null; return; } // tamamı silindi
      const map = (i) => (i < del1 ? i : i > del2 ? i - d : null);
      let ns = map(s), ne = map(e);
      if (ns === null) ns = del1;
      if (ne === null) ne = del1 - 1;
      if (ne < ns) { q.ref = null; return; }
      s = ns; e = ne;
    }
    q.ref[k1] = s; q.ref[k2] = e;
  });
}

function updateDataButton() {
  const btn = $('#xlDataBtn');
  if (!btn) return;
  const n = allQueries().length;
  btn.textContent = n ? `⟳ Veri (${n}) ▾` : '⟳ Veri ▾';
  btn.classList.toggle('has-queries', n > 0);
}

// ---- Parola ----

function askCredentials(conn) {
  return new Promise((resolve) => {
    $('#credInfo').textContent = `${connLabel(conn)} — "${conn.name}" bağlantısı için SQL Server kullanıcı adı ve parolası gerekiyor.`;
    $('#credUser').value = conn.user || '';
    $('#credPwd').value = '';
    $('#credSave').checked = false;
    const onClose = () => {
      credDlg.removeEventListener('close', onClose);
      if (credDlg.returnValue !== 'ok') { resolve(null); return; }
      resolve({ user: $('#credUser').value.trim(), password: $('#credPwd').value, save: $('#credSave').checked });
      $('#credPwd').value = '';
    };
    credDlg.addEventListener('close', onClose);
    credDlg.returnValue = '';
    credDlg.showModal();
    ($('#credUser').value ? $('#credPwd') : $('#credUser')).focus();
  });
}

// Bağlantı için kullanılacak parolayı döndürür ('' Windows kimlik doğrulaması; null => vazgeçildi)
async function ensurePassword(conn) {
  if (conn.auth !== 'sql') return '';
  if (sessionPwd[conn.id]) return sessionPwd[conn.id];
  if (conn.password) return conn.password;
  const cred = await askCredentials(conn);
  if (!cred) return null;
  if (cred.user && cred.user !== conn.user) { conn.user = cred.user; setDirty(true); }
  sessionPwd[conn.id] = cred.password;
  if (cred.save) { conn.password = cred.password; conn.savePassword = true; setDirty(true); }
  return cred.password;
}

function connRequest(conn, password) {
  return {
    server: conn.server, database: conn.database, auth: conn.auth, user: conn.user, password: password || '',
    encrypt: !!conn.encrypt, command: conn.command, commandType: conn.commandType === 'table' ? 'table' : 'sql',
  };
}

// ---- Güncelleme ----

function setBusy(v) {
  sqlBusy = v;
  const btn = $('#xlDataBtn');
  if (btn) btn.classList.toggle('busy', v);
}

// Sorgu sonucunu sayfaya yazar: eski alanı temizler, başlık + satırları yazar, aralığı günceller
function applyQueryResult(q, sheetIdx, res, opts = {}) {
  const sh = state.sheets[sheetIdx];
  beginOp();
  const old = q.ref;
  if (old) {
    for (let r = old.r1; r <= Math.min(old.r2, MAX_ROWS - 1); r++) {
      const row = sh.data[r];
      if (!row) continue;
      for (let c = old.c1; c <= old.c2 && c < row.length; c++) row[c] = '';
    }
  }
  const r0 = old.r1, c0 = old.c1;
  const put = (rr, cc, v) => {
    while (sh.data.length <= rr) sh.data.push([]);
    const row = sh.data[rr];
    while (row.length <= cc) row.push('');
    row[cc] = v;
  };
  let r = r0;
  const width = Math.max(1, Math.min(res.columns.length, MAX_COLS - c0));
  if (q.headers) {
    res.columns.forEach((col, i) => { if (c0 + i < MAX_COLS) put(r, c0 + i, col.name || `Sütun${i + 1}`); });
    if (opts.newQuery) res.columns.forEach((col, i) => { if (c0 + i < MAX_COLS) sh.fmt[fmtKey(r, c0 + i)] = { ...(sh.fmt[fmtKey(r, c0 + i)] || {}), b: true }; });
    r++;
  }
  let written = 0;
  for (const row of res.rows) {
    if (r >= MAX_ROWS) break;
    for (let i = 0; i < row.length && c0 + i < MAX_COLS; i++) put(r, c0 + i, row[i] == null ? '' : String(row[i]));
    r++; written++;
  }
  q.ref = { r1: r0, c1: c0, r2: Math.max(r0, r - 1), c2: c0 + width - 1 };
  q.lastRefresh = new Date().toISOString();
  endOpGroup();
  invalidateCalc();
  setDirty(true);
  if (sheetIdx === state.activeSheet) {
    state.view.rows = Math.min(MAX_ROWS, Math.max(state.view.rows, q.ref.r2 + 6));
    state.view.cols = Math.min(MAX_COLS, Math.max(state.view.cols, q.ref.c2 + 3));
    renderGrid();
  }
  updateDataButton();
  return written;
}

async function refreshQuery(q, sheetIdx, opts = {}) {
  if (sqlBusy) { showStatus('Bir sorgu zaten çalışıyor, bitmesini bekleyin', 3000); return false; }
  const conn = connOf(q);
  if (!conn) { showStatus(`"${q.name}": bağlantı bulunamadı. Sorguyu düzenleyip bağlantı seçin.`, 5000); return false; }
  if (!conn.server) { showStatus(`"${q.name}": ${conn.reason || 'sunucu adı yok'}. Sorguyu düzenleyin.`, 6000); return false; }
  if (!conn.command || conn.commandType === 'cube') { showStatus(`"${q.name}": ${conn.reason || 'çalıştırılacak SQL komutu yok'}. Sorguyu düzenleyin.`, 6000); return false; }
  const pwd = await ensurePassword(conn);
  if (pwd === null) return false;
  if (!q.ref) {
    const r = sheetIdx === state.activeSheet ? state.sel.r : 0;
    const c = sheetIdx === state.activeSheet ? state.sel.c : 0;
    q.ref = { r1: r, c1: c, r2: r, c2: c };
  }
  const maxRows = Math.max(1, MAX_ROWS - q.ref.r1 - (q.headers ? 1 : 0));
  setBusy(true);
  showStatus(`"${q.name}" güncelleniyor… (${connLabel(conn)})`, 120000);
  let res;
  try {
    res = await bridge.sqlRun(connRequest(conn, pwd), { maxRows, timeout: 120 });
  } finally { setBusy(false); }
  if (!res || res.error) {
    const msg = (res && res.error) || 'bilinmeyen hata';
    if (conn.auth === 'sql' && /login|oturum|password|parola|kullanıcı/i.test(msg)) { delete sessionPwd[conn.id]; if (!conn.savePassword) conn.password = ''; }
    showStatus(`"${q.name}" güncellenemedi: ${msg}`, 10000);
    if (!opts.quiet) bridge.message({ type: 'error', message: `"${q.name}" sorgusu güncellenemedi`, detail: `${connLabel(conn)}\n\n${msg}` });
    return false;
  }
  const n = applyQueryResult(q, sheetIdx, res, opts);
  showStatus(`"${q.name}": ${n} satır güncellendi${res.truncated ? ' (sonuç kırpıldı: tablo sınırına ulaşıldı)' : ''}`, 4000);
  return true;
}

async function refreshAll(opts = {}) {
  let list = allQueries();
  if (opts.onlyOnLoad) list = list.filter(({ q }) => { const c = connOf(q); return c && c.refreshOnLoad; });
  if (!list.length) { if (!opts.onlyOnLoad) showStatus('Güncellenecek sorgu yok. Veri ▾ menüsünden yeni sorgu ekleyin.', 4000); return; }
  let ok = 0;
  const failed = [];
  for (const { q, sheetIdx } of list) {
    if (await refreshQuery(q, sheetIdx, { quiet: true })) ok++; else failed.push(q.name);
  }
  showStatus(failed.length ? `${ok} sorgu güncellendi, ${failed.length} başarısız: ${failed.join(', ')}` : `${ok} sorgu güncellendi`, 6000);
}

function refreshCurrent() {
  const q = queryAt(state.sel.r, state.sel.c);
  if (q) return refreshQuery(q, state.activeSheet);
  const all = allQueries();
  if (all.length === 1) return refreshQuery(all[0].q, all[0].sheetIdx);
  if (!all.length) { showStatus('Bu tabloda SQL sorgusu yok. Veri ▾ menüsünden yeni sorgu ekleyin.', 4000); return undefined; }
  const btn = $('#xlDataBtn');
  const rc = btn.getBoundingClientRect();
  showMenu(dataMenuItems(), rc.left, rc.bottom + 2, 'data');
  return undefined;
}

function scheduleAutoRefresh() {
  const list = allQueries().filter(({ q }) => { const c = connOf(q); return c && c.refreshOnLoad && c.server; });
  if (!list.length) return;
  setTimeout(() => { if (state.mode === 'excel') refreshAll({ onlyOnLoad: true }); }, 500);
}

function dataMenuItems() {
  const all = allQueries();
  const items = [
    { label: 'Açılır liste (veri doğrulama)…', hint: 'seçili hücreler', action: () => openValidationDialog() },
    { label: 'Açılır listeyi kaldır', disabled: !selectionHasValidation(), action: () => removeValidation() },
    { sep: true },
    { label: 'Tümünü güncelle', hint: 'Ctrl+Alt+F5', disabled: !all.length, action: () => refreshAll() },
  ];
  if (all.length) {
    items.push({ sep: true });
    all.slice(0, 12).forEach(({ q, sheetIdx }) => {
      items.push({ label: `⟳ ${q.name}`, hint: `${state.sheets[sheetIdx].name}!${refText(q.ref)}`, action: () => refreshQuery(q, sheetIdx) });
    });
    if (all.length > 12) items.push({ label: `… ${all.length - 12} sorgu daha (Sorguları yönet)`, action: openQueriesDialog });
  }
  items.push({ sep: true });
  items.push({ label: 'Yeni SQL Server sorgusu…', action: () => openQueryDialog(null, state.activeSheet) });
  items.push({ label: 'Sorguları ve bağlantıları yönet…', action: openQueriesDialog });
  return items;
}

// ---- Sorgu düzenleme diyaloğu ----

const qEl = {
  form: $('#queryForm'), title: $('#queryDlgTitle'), name: $('#qName'), conn: $('#qConn'), server: $('#qServer'), db: $('#qDb'),
  auth: $('#qAuth'), user: $('#qUser'), pwd: $('#qPwd'), savePwd: $('#qSavePwd'), encrypt: $('#qEncrypt'),
  test: $('#qTest'), testResult: $('#qTestResult'), cmdType: $('#qCmdType'), table: $('#qTable'), listTables: $('#qListTables'),
  command: $('#qCommand'), commandLabel: $('#qCommandLabel'), sheet: $('#qSheet'), cell: $('#qCell'), headers: $('#qHeaders'), refreshOnLoad: $('#qRefreshOnLoad'),
};

function qUpdateAuth() {
  queryDlg.classList.toggle('no-sqlauth', qEl.auth.value !== 'sql');
}
function qUpdateCmdType() {
  const table = qEl.cmdType.value === 'table';
  qEl.commandLabel.firstChild.textContent = table ? 'Tablo / görünüm adı (ör. dbo.Musteri) ' : 'SQL komutu ';
  qEl.command.placeholder = table ? 'dbo.Tablo ya da "şema"."Tablo"' : 'SELECT * FROM dbo.Tablo WHERE ...';
  qEl.command.rows = table ? 2 : 6;
}
function qFillConn(conn) {
  qEl.server.value = conn ? conn.server || '' : '';
  qEl.db.value = conn ? conn.database || '' : '';
  qEl.auth.value = conn && conn.auth === 'sql' ? 'sql' : 'windows';
  qEl.user.value = conn ? conn.user || '' : '';
  qEl.pwd.value = '';
  qEl.pwd.placeholder = conn && conn.auth === 'sql' && (conn.password || sessionPwd[conn.id]) ? '(parola kayıtlı; değiştirmek için yazın)' : '';
  qEl.savePwd.checked = !!(conn && conn.savePassword && conn.password);
  qEl.encrypt.checked = !!(conn && conn.encrypt);
  qEl.cmdType.value = conn && conn.commandType === 'table' ? 'table' : 'sql';
  qEl.command.value = conn ? conn.command || '' : '';
  qEl.refreshOnLoad.checked = !!(conn && conn.refreshOnLoad);
  qEl.testResult.textContent = conn && !conn.supported && conn.reason ? conn.reason : '';
  qEl.testResult.className = 'hint' + (conn && !conn.supported && conn.reason ? ' err' : '');
  if (conn && conn.mashup && !conn.command) qEl.command.placeholder = 'Power Query kodu SQL\'e dönüştürülemedi; SQL komutunu buraya yazın';
  qUpdateAuth();
  qUpdateCmdType();
}
function qConnFromFields(password) {
  return {
    server: qEl.server.value.trim(), database: qEl.db.value.trim(), auth: qEl.auth.value, user: qEl.user.value.trim(),
    password: password, encrypt: qEl.encrypt.checked, command: qEl.command.value.trim(), commandType: qEl.cmdType.value,
  };
}
function qSelectedConn() {
  const v = qEl.conn.value;
  return v === 'new' ? null : state.connections.find((c) => String(c.id) === v) || null;
}
// Alanlardaki bağlantı için parola: yazılan, oturumda girilen ya da dosyadaki
function qPassword() {
  const conn = qSelectedConn();
  return qEl.pwd.value || (conn && (sessionPwd[conn.id] || conn.password)) || '';
}

qEl.conn.addEventListener('change', () => qFillConn(qSelectedConn()));
qEl.auth.addEventListener('change', qUpdateAuth);
qEl.cmdType.addEventListener('change', qUpdateCmdType);
qEl.table.addEventListener('change', () => {
  if (!qEl.table.value) return;
  qEl.cmdType.value = 'table';
  qUpdateCmdType();
  qEl.command.value = qEl.table.value;
});
qEl.test.addEventListener('click', async () => {
  const c = qConnFromFields(qPassword());
  if (!c.server) { qEl.testResult.textContent = 'Sunucu adı girin'; qEl.testResult.className = 'hint err'; return; }
  qEl.testResult.textContent = 'Bağlanıyor…'; qEl.testResult.className = 'hint';
  qEl.test.disabled = true;
  const res = await bridge.sqlTest(c);
  qEl.test.disabled = false;
  if (res && res.ok) { qEl.testResult.textContent = `Bağlandı: ${res.server}${res.database ? ' / ' + res.database : ''} — ${res.version}`; qEl.testResult.className = 'hint ok'; }
  else { qEl.testResult.textContent = (res && res.error) || 'Bağlanamadı'; qEl.testResult.className = 'hint err'; }
});
qEl.listTables.addEventListener('click', async () => {
  const c = qConnFromFields(qPassword());
  if (!c.server) { qEl.testResult.textContent = 'Sunucu adı girin'; qEl.testResult.className = 'hint err'; return; }
  qEl.listTables.disabled = true;
  qEl.table.innerHTML = '<option value="">Listeleniyor…</option>';
  const res = await bridge.sqlTables(c);
  qEl.listTables.disabled = false;
  qEl.table.innerHTML = '';
  if (!res || res.error) {
    qEl.table.innerHTML = '<option value="">— listelenemedi —</option>';
    qEl.testResult.textContent = (res && res.error) || 'Tablolar listelenemedi'; qEl.testResult.className = 'hint err';
    return;
  }
  const o0 = document.createElement('option'); o0.value = ''; o0.textContent = `— ${res.tables.length} tablo / görünüm; seçince komut yazılır —`;
  qEl.table.appendChild(o0);
  res.tables.forEach((t) => {
    const o = document.createElement('option');
    o.value = `"${t.schema}"."${t.name}"`;
    o.textContent = `${t.schema}.${t.name}${t.type === 'view' ? ' (görünüm)' : ''}`;
    qEl.table.appendChild(o);
  });
});
qEl.form.addEventListener('submit', (e) => {
  const v = e.submitter ? e.submitter.value : 'ok';
  if (v === 'cancel') return;
  if (!qEl.command.value.trim()) { e.preventDefault(); qEl.command.focus(); showStatus(qEl.cmdType.value === 'table' ? 'Tablo adı girin' : 'SQL komutu girin', 3000); return; }
  if (!parseCellRef(qEl.cell.value)) { e.preventDefault(); qEl.cell.focus(); showStatus('Geçerli bir hücre adresi girin (ör. A1)', 3000); }
});

// q: düzenlenecek sorgu (null => yeni). presetConn: yeni sorgu için önceden seçili bağlantı
function openQueryDialog(q, sheetIdx = state.activeSheet, presetConn = null) {
  hidePopups();
  const conn = q ? connOf(q) : presetConn;
  qEl.title.textContent = q ? `Sorguyu düzenle: ${q.name}` : 'Yeni SQL Server sorgusu';
  qEl.name.value = q ? q.name : (presetConn ? presetConn.name : `Sorgu${nextId(allQueries().map((x) => x.q))}`);
  qEl.conn.innerHTML = '';
  const newOpt = document.createElement('option'); newOpt.value = 'new'; newOpt.textContent = 'Yeni bağlantı';
  qEl.conn.appendChild(newOpt);
  state.connections.forEach((c) => {
    const o = document.createElement('option');
    o.value = String(c.id);
    o.textContent = `${c.name} — ${connLabel(c)}`;
    qEl.conn.appendChild(o);
  });
  qEl.conn.value = conn ? String(conn.id) : 'new';
  qFillConn(conn);
  qEl.table.innerHTML = '<option value="">— sunucudan listelemek için "Listele" —</option>';
  qEl.sheet.innerHTML = '';
  state.sheets.forEach((s, i) => { const o = document.createElement('option'); o.value = String(i); o.textContent = s.name; qEl.sheet.appendChild(o); });
  qEl.sheet.value = String(sheetIdx);
  const at = q && q.ref ? { r: q.ref.r1, c: q.ref.c1 } : { r: state.sel.r, c: state.sel.c };
  qEl.cell.value = `${colName(at.c)}${at.r + 1}`;
  qEl.headers.checked = q ? q.headers !== false : true;

  const onClose = () => {
    queryDlg.removeEventListener('close', onClose);
    const rv = queryDlg.returnValue;
    const pwdTyped = qEl.pwd.value;
    qEl.pwd.value = '';
    if (rv !== 'ok' && rv !== 'save') return;
    const fields = qConnFromFields('');
    let target = qSelectedConn();
    beginOp();
    if (!target) {
      target = {
        id: nextId(state.connections), name: qEl.name.value.trim() || 'Bağlantı', description: '',
        server: '', database: '', auth: 'windows', user: '', password: '', savePassword: false, encrypt: false,
        command: '', commandType: 'sql', refreshOnLoad: false, supported: true, reason: '', mashup: null, provider: 'SQLOLEDB.1',
      };
      state.connections.push(target);
    }
    Object.assign(target, {
      server: fields.server, database: fields.database, auth: fields.auth, user: fields.user, encrypt: fields.encrypt,
      command: fields.command, commandType: fields.commandType, refreshOnLoad: qEl.refreshOnLoad.checked, supported: true, reason: '',
    });
    if (target.auth === 'sql') {
      const save = qEl.savePwd.checked;
      if (pwdTyped) { sessionPwd[target.id] = pwdTyped; target.password = save ? pwdTyped : ''; }
      else if (!save) target.password = '';
      target.savePassword = save && !!target.password;
    } else { target.password = ''; target.savePassword = false; delete sessionPwd[target.id]; }
    if (!q || target.name === q.name) target.name = qEl.name.value.trim() || target.name;

    const destIdx = Number(qEl.sheet.value);
    const cell = parseCellRef(qEl.cell.value) || { r: 0, c: 0 };
    let query = q;
    if (!query) {
      query = { id: nextId(allQueries().map((x) => x.q)), name: '', connectionId: target.id, ref: null, headers: true, kind: 'table', tableName: '', lastRefresh: null };
      sheetQueries(state.sheets[destIdx]).push(query);
    } else {
      const curIdx = state.sheets.findIndex((s) => sheetQueries(s).includes(query));
      if (curIdx >= 0 && curIdx !== destIdx) {
        state.sheets[curIdx].queries = sheetQueries(state.sheets[curIdx]).filter((x) => x !== query);
        sheetQueries(state.sheets[destIdx]).push(query);
        query.ref = null;
      }
    }
    query.name = qEl.name.value.trim() || query.name || 'Sorgu';
    query.connectionId = target.id;
    query.headers = qEl.headers.checked;
    if (!query.ref || query.ref.r1 !== cell.r || query.ref.c1 !== cell.c) query.ref = { r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c };
    endOpGroup();
    setDirty(true);
    updateDataButton();
    if (destIdx === state.activeSheet) renderGrid();
    if (rv === 'ok') refreshQuery(query, destIdx, { newQuery: !q });
    else showStatus(`"${query.name}" kaydedildi (güncellemek için Veri ▾ menüsü ya da Alt+F5)`, 4000);
  };
  queryDlg.addEventListener('close', onClose);
  queryDlg.returnValue = '';
  queryDlg.showModal();
  (q ? qEl.command : qEl.name).focus();
}

// ---- Sorgular ve bağlantılar listesi ----

function renderQueryList() {
  const box = $('#queryList');
  box.innerHTML = '';
  const all = allQueries();
  const usedConn = new Set(all.map(({ q }) => q.connectionId));
  const unused = state.connections.filter((c) => !usedConn.has(c.id));
  if (!all.length && !unused.length) {
    box.innerHTML = '<div class="q-empty">Bu çalışma kitabında SQL Server bağlantısı yok.<br>"Yeni sorgu…" ile bir sunucudan veri çekin.</div>';
    return;
  }
  const row = (title, metas, actions, cls = '') => {
    const d = document.createElement('div');
    d.className = `q-row ${cls}`.trim();
    const t = document.createElement('div'); t.className = 'q-title'; t.textContent = title; d.appendChild(t);
    const a = document.createElement('div'); a.className = 'q-actions';
    actions.forEach(([label, tip, act, attrs]) => {
      const b = document.createElement('button'); b.type = 'button'; b.textContent = label; b.title = tip;
      Object.entries(attrs).forEach(([k, v]) => { b.dataset[k] = v; });
      b.dataset.act = act;
      a.appendChild(b);
    });
    d.appendChild(a);
    metas.forEach(([text, err]) => { const m = document.createElement('div'); m.className = 'q-meta' + (err ? ' err' : ''); m.textContent = text; d.appendChild(m); });
    return d;
  };
  if (all.length) {
    const sec = document.createElement('div'); sec.className = 'q-section'; sec.textContent = `Sorgular (${all.length})`; box.appendChild(sec);
    all.forEach(({ q, sheetIdx }) => {
      const c = connOf(q);
      const metas = [[`${state.sheets[sheetIdx].name}!${refText(q.ref)} · ${c ? `${c.name} — ${connLabel(c)}` : 'bağlantı yok'}${c && c.auth === 'sql' ? ` · kullanıcı: ${c.user || '?'}` : ' · Windows kimlik doğrulaması'}`, !c]];
      if (c && c.command) metas.push([(c.commandType === 'table' ? 'Tablo: ' : 'SQL: ') + c.command.replace(/\s+/g, ' ').slice(0, 140), false]);
      if (c && !c.supported && c.reason) metas.push([c.reason, true]);
      metas.push([`${q.lastRefresh ? 'Son güncelleme: ' + new Date(q.lastRefresh).toLocaleString('tr-TR') : 'Bu oturumda güncellenmedi'}${c && c.refreshOnLoad ? ' · açılışta güncellenir' : ''}`, false]);
      box.appendChild(row(q.name, metas, [
        ['⟳ Güncelle', 'Sorguyu şimdi çalıştır', 'refresh', { s: sheetIdx, q: q.id }],
        ['✎ Düzenle', 'Bağlantı, komut ve konumu düzenle', 'edit', { s: sheetIdx, q: q.id }],
        ['✕ Kaldır', 'Sorguyu kaldır (veriler sayfada kalır)', 'delete', { s: sheetIdx, q: q.id }],
      ]));
    });
  }
  if (unused.length) {
    const sec = document.createElement('div'); sec.className = 'q-section'; sec.textContent = `Sorgusu olmayan bağlantılar (${unused.length})`; box.appendChild(sec);
    unused.forEach((c) => {
      const metas = [[`${connLabel(c)} · ${c.auth === 'sql' ? 'kullanıcı: ' + (c.user || '?') : 'Windows kimlik doğrulaması'}`, false]];
      if (c.command) metas.push([(c.commandType === 'table' ? 'Tablo: ' : 'SQL: ') + c.command.replace(/\s+/g, ' ').slice(0, 140), false]);
      if (!c.supported && c.reason) metas.push([c.reason, true]);
      box.appendChild(row(c.name, metas, [
        ['＋ Sorgu', 'Bu bağlantıyla yeni sorgu oluştur', 'new-from', { c: c.id }],
        ['✕ Sil', 'Bağlantıyı sil', 'delete-conn', { c: c.id }],
      ], 'unused'));
    });
  }
}

$('#queryList').addEventListener('click', async (e) => {
  const b = e.target.closest('button[data-act]');
  if (!b) return;
  const act = b.dataset.act;
  if (act === 'delete-conn') {
    const id = Number(b.dataset.c);
    const c = state.connections.find((x) => x.id === id);
    if (c && window.confirm(`"${c.name}" bağlantısı silinsin mi?`)) {
      state.connections = state.connections.filter((x) => x.id !== id);
      delete sessionPwd[id];
      setDirty(true);
      renderQueryList();
    }
    return;
  }
  if (act === 'new-from') {
    const c = state.connections.find((x) => x.id === Number(b.dataset.c));
    queriesDlg.close();
    openQueryDialog(null, state.activeSheet, c);
    return;
  }
  const sheetIdx = Number(b.dataset.s);
  const q = sheetQueries(state.sheets[sheetIdx] || {}).find((x) => x.id === Number(b.dataset.q));
  if (!q) return;
  if (act === 'edit') { queriesDlg.close(); openQueryDialog(q, sheetIdx); }
  else if (act === 'delete') {
    if (!window.confirm(`"${q.name}" sorgusu kaldırılsın mı? Hücrelerdeki veriler silinmez.`)) return;
    beginOp();
    state.sheets[sheetIdx].queries = sheetQueries(state.sheets[sheetIdx]).filter((x) => x !== q);
    endOpGroup();
    setDirty(true);
    updateDataButton();
    if (sheetIdx === state.activeSheet) renderGrid();
    renderQueryList();
  } else if (act === 'refresh') {
    queriesDlg.close();
    if (sheetIdx !== state.activeSheet) { state.activeSheet = sheetIdx; state.sel = { r: 0, c: 0 }; state.range = null; invalidateCalc(); renderTabs(); renderGrid(); }
    await refreshQuery(q, sheetIdx);
  }
});
$('#qlClose').addEventListener('click', () => queriesDlg.close());
$('#qlNew').addEventListener('click', () => { queriesDlg.close(); openQueryDialog(null, state.activeSheet); });
$('#qlRefreshAll').addEventListener('click', () => { queriesDlg.close(); refreshAll(); });

function openQueriesDialog() {
  hidePopups();
  renderQueryList();
  queriesDlg.showModal();
}

// ===================== Olaylar =====================

document.addEventListener('click', (e) => {
  const btn = e.target.closest('button');
  if (!btn) return;
  if (btn.dataset.action) handleAction(btn.dataset.action);
  else if (btn.dataset.cmd) exec(btn.dataset.cmd);
  else if (btn.dataset.xl) excelAction(btn.dataset.xl);
  else if (btn.dataset.fmt) {
    const k = btn.dataset.fmt;
    if (k === 'al' || k === 'ac' || k === 'ar') {
      const want = k === 'al' ? 'left' : k === 'ac' ? 'center' : 'right';
      const cur = (getFmt(state.sel.r, state.sel.c) || {}).align;
      applyFmt({ align: cur === want ? null : want });
    } else toggleFmt(k);
  } else if (btn.dataset.xlMenu) {
    if (popupSuppress === btn.dataset.xlMenu) { popupSuppress = null; return; }
    openToolbarMenu(btn.dataset.xlMenu, btn);
  } else if (btn.dataset.wmenu) {
    if (popupSuppress === btn.dataset.wmenu) { popupSuppress = null; return; }
    openWordTableMenu(btn);
  } else if (btn.dataset.zoom) {
    if (btn.dataset.zoom === 'in') zoomStep(1);
    else if (btn.dataset.zoom === 'out') zoomStep(-1);
    else setZoom(1);
  }
});

// Araç çubuğu butonları editörün odağını çalmasın
document.querySelectorAll('.toolbar button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));

function handleAction(action) {
  switch (action) {
    case 'open': return openFile();
    case 'new-word': return newWord();
    case 'new-excel': return newExcel();
    case 'save': return save(false);
    case 'save-as': return save(true);
    case 'home': return goHome();
    case 'zoom-in': return zoomStep(1);
    case 'zoom-out': return zoomStep(-1);
    case 'zoom-reset': return setZoom(1);
    case 'insert-table': return state.mode === 'word' ? insertWordTable() : undefined;
    case 'undo': return doUndo();
    case 'redo': return doRedo();
    case 'find': return openFind(false);
    case 'replace': return openFind(true);
    case 'find-next': return stepFind(1);
    case 'find-prev': return stepFind(-1);
    case 'refresh-all': return needExcel() && refreshAll();
    case 'refresh-current': return needExcel() && refreshCurrent();
    case 'new-query': return needExcel() && openQueryDialog(null, state.activeSheet);
    case 'manage-queries': return needExcel() && openQueriesDialog();
    case 'dropdown': return needExcel() && openValidationDialog();
    default: return undefined;
  }
}

function needExcel() {
  if (state.mode === 'excel') return true;
  showStatus('Bu komut için önce bir Excel tablosu açın', 3000);
  return false;
}

bridge.onMenu(handleAction);

// Metin kutularında (formül çubuğu, arama) tarayıcının kendi geri alması çalışsın
function inTextInput() {
  const el = document.activeElement;
  return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA');
}
function doUndo() {
  if (state.mode === 'excel' && !inTextInput()) xlUndo(); else document.execCommand('undo');
}
function doRedo() {
  if (state.mode === 'excel' && !inTextInput()) xlRedo(); else document.execCommand('redo');
}

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && (!menuEl.classList.contains('hidden') || !paletteEl.classList.contains('hidden'))) { hidePopups(); return; }
  if (e.key === 'F3') { e.preventDefault(); stepFind(e.shiftKey ? -1 : 1); return; }
  if (e.key === 'F5' && e.altKey && state.mode === 'excel') {
    e.preventDefault();
    if (!window.api) { if (e.ctrlKey) refreshAll(); else refreshCurrent(); } // Electron'da Veri menüsü kısayolu yakalar
    return;
  }
  if (!(e.ctrlKey || e.metaKey)) return;
  const k = e.key.toLowerCase();
  if (state.mode === 'excel' && !inTextInput() && !e.altKey && (k === 'z' || k === 'y')) {
    e.preventDefault();
    if (k === 'y' || e.shiftKey) xlRedo(); else xlUndo();
    return;
  }
  if (k === 'f') { e.preventDefault(); openFind(false); }
  else if (k === 'h') { e.preventDefault(); openFind(true); }
  else if (k === 's') { e.preventDefault(); save(e.shiftKey); }
  else if (k === 'o') { e.preventDefault(); openFile(); }
  else if (k === 'n') { e.preventDefault(); if (e.shiftKey) newExcel(); else newWord(); }
  else if (k === '=' || k === '+') { e.preventDefault(); zoomStep(1); }
  else if (k === '-') { e.preventDefault(); zoomStep(-1); }
  else if (k === '0') { e.preventDefault(); setZoom(1); }
});

bridge.onRequestClose(async () => {
  if (await confirmDiscard()) bridge.closeNow();
});

// Dosyaya çift tıklanarak (ya da komut satırından) açılan belge
bridge.onOpenPath((res) => showOpened(res));

// ===================== Bul / Değiştir (Ctrl+F, Ctrl+H, F3) =====================

const findBar = $('#findBar');
const findInput = $('#findInput');
const replaceInput = $('#replaceInput');
const findCountEl = $('#findCount');
const findCaseBtn = $('#findCase');
const findAllSheets = $('#findAllSheets');

const find = {
  open: false,
  matches: [],      // word: Range[] · excel: [{s, r, c}]
  idx: -1,
  caseSensitive: false,
  wordAnchor: null, // bar açıldığında Word'deki imleç konumu (en yakın eşleşme için)
};

// CSS Custom Highlight API: Word'de DOM'u değiştirmeden eşleşmeleri boyar
const HL_OK = typeof CSS !== 'undefined' && 'highlights' in CSS && typeof Highlight !== 'undefined';
const hlAll = HL_OK ? new Highlight() : null;
const hlCur = HL_OK ? new Highlight() : null;
if (HL_OK) { CSS.highlights.set('yz-find', hlAll); CSS.highlights.set('yz-find-cur', hlCur); }

// Uzunluğu koruyan küçük harfe çevirme; indeksler bozulmaz. Harf duyarsız modda
// I/ı/İ/i hepsi "i" sayılır ki "istanbul" araması Istanbul, İSTANBUL ve ıstanbul'u da bulsun.
function foldCase(s) {
  if (find.caseSensitive) return s;
  return Array.from(s, (ch) => {
    const l = ch.toLocaleLowerCase('tr');
    if (l === 'ı') return 'i';
    return l.length === ch.length ? l : ch;
  }).join('');
}

function replaceInString(raw, q, rep, all) {
  const hay = foldCase(raw), needle = foldCase(q);
  let out = '', i = 0, pos;
  while (needle && (pos = hay.indexOf(needle, i)) !== -1) {
    out += raw.slice(i, pos) + rep;
    i = pos + needle.length;
    if (!all) break;
  }
  return out + raw.slice(i);
}

function findArea() { return state.mode === 'word' ? $('#word .page-wrap') : gridWrap; }

function positionFindBar() {
  if (!find.open) return;
  const top = findArea().getBoundingClientRect().top + 8;
  findBar.style.top = `${Math.round(top)}px`;
}

function clearFindMarks() {
  if (HL_OK) { hlAll.clear(); hlCur.clear(); }
  grid.querySelectorAll('td.fhit, td.fcur').forEach((td) => td.classList.remove('fhit', 'fcur'));
}

function updateFindCount() {
  const n = find.matches.length;
  findCountEl.classList.toggle('none', !!findInput.value && n === 0);
  findCountEl.textContent = !findInput.value ? '' : n === 0 ? 'Sonuç yok' : `${find.idx + 1} / ${n}`;
}

// ---------- Word ----------

function wordTextNodes() {
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes = [];
  let n;
  while ((n = walker.nextNode())) nodes.push(n);
  return nodes;
}

function wordFind(q) {
  const nodes = wordTextNodes();
  const starts = [];
  let text = '';
  nodes.forEach((n) => { starts.push(text.length); text += n.nodeValue; });
  const hay = foldCase(text), needle = foldCase(q);
  const matches = [];
  // En büyük k: starts[k] <= pos (başlangıç) ya da starts[k] < pos (bitiş)
  const locate = (pos, isEnd) => {
    let lo = 0, hi = nodes.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (starts[mid] < pos || (!isEnd && starts[mid] === pos)) lo = mid; else hi = mid - 1;
    }
    return lo;
  };
  let i = 0;
  while (nodes.length && (i = hay.indexOf(needle, i)) !== -1 && matches.length < 5000) {
    const from = i, to = i + needle.length;
    const a = locate(from, false), b = locate(to, true);
    const range = document.createRange();
    range.setStart(nodes[a], from - starts[a]);
    range.setEnd(nodes[b], to - starts[b]);
    matches.push(range);
    i = to;
  }
  return matches;
}

function wordNearestIdx() {
  const anchor = find.wordAnchor;
  if (!anchor) return 0;
  const k = find.matches.findIndex((r) => r.compareBoundaryPoints(Range.START_TO_START, anchor) >= 0);
  return k === -1 ? 0 : k;
}

function wordShowMatch(range) {
  if (HL_OK) {
    hlAll.clear();
    find.matches.forEach((r) => hlAll.add(r));
    hlCur.clear();
    hlCur.add(range);
  }
  const rect = range.getBoundingClientRect();
  const wrap = findArea();
  const wr = wrap.getBoundingClientRect();
  if (rect.top < wr.top + 40 || rect.bottom > wr.bottom - 20) {
    wrap.scrollTop += rect.top - wr.top - wr.height / 2;
  }
}

// Eşleşmeyi seçip execCommand ile değiştir: geri al (Ctrl+Z) çalışır, biçim korunur
function wordReplaceRange(range, text) {
  editor.focus({ preventScroll: true });
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(range);
  document.execCommand('insertText', false, text);
}

// ---------- Excel ----------

function excelFind(q) {
  const needle = foldCase(q);
  const sheets = findAllSheets.checked ? state.sheets.map((_, i) => i) : [state.activeSheet];
  const matches = [];
  for (const si of sheets) {
    const data = state.sheets[si].data;
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      for (let c = 0; c < row.length; c++) {
        const raw = row[c];
        if (raw === '' || raw === null || raw === undefined) continue;
        let hit = foldCase(String(raw)).includes(needle);
        if (!hit && si === state.activeSheet && isFormula(raw)) {
          // formül sonucu da aransın
          try { hit = foldCase(formatValue(calcValue(r, c))).includes(needle); } catch (_) { hit = false; }
        }
        if (hit) matches.push({ s: si, r, c });
        if (matches.length >= 20000) return matches;
      }
    }
  }
  return matches;
}

function excelNearestIdx() {
  const { r, c } = state.sel;
  const k = find.matches.findIndex((m) => m.s === state.activeSheet && (m.r > r || (m.r === r && m.c >= c)));
  return k === -1 ? 0 : k;
}

function switchSheet(i) {
  if (i === state.activeSheet) return;
  state.activeSheet = i;
  state.sel = { r: 0, c: 0 };
  state.range = null;
  state.rangeEnd = null;
  invalidateCalc();
  renderTabs();
  renderGrid();
  refreshXlToolbar();
}

function excelMarkMatches() {
  grid.querySelectorAll('td.fhit, td.fcur').forEach((td) => td.classList.remove('fhit', 'fcur'));
  if (!find.open) return;
  find.matches.forEach((m, i) => {
    if (m.s !== state.activeSheet) return;
    const td = cellEl(m.r, m.c);
    if (td) td.classList.add(i === find.idx ? 'fcur' : 'fhit');
  });
}

function excelShowMatch(m) {
  switchSheet(m.s);
  selectCell(m.r, m.c, false);
  scrollCellIntoView(cellEl(m.r, m.c));
  excelMarkMatches();
}

function excelSetCell(si, r, c, v) {
  if (si === state.activeSheet) { setCell(r, c, v); refreshCell(r, c); return; }
  beginOp();
  const data = state.sheets[si].data;
  while (data.length <= r) data.push([]);
  while (data[r].length <= c) data[r].push('');
  if (data[r][c] !== v) { data[r][c] = v; setDirty(true); }
}

// ---------- Ortak ----------

function showMatch(idx) {
  if (!find.matches.length) { find.idx = -1; clearFindMarks(); updateFindCount(); return; }
  find.idx = ((idx % find.matches.length) + find.matches.length) % find.matches.length;
  const m = find.matches[find.idx];
  if (state.mode === 'word') wordShowMatch(m); else excelShowMatch(m);
  updateFindCount();
}

// prefer: null => imlece / etkin hücreye en yakın eşleşme, sayı => o indeks
function runFind(prefer = null) {
  if (!find.open) return;
  clearFindMarks();
  find.matches = [];
  find.idx = -1;
  const q = findInput.value;
  if (!q) { updateFindCount(); return; }
  find.matches = state.mode === 'word' ? wordFind(q) : excelFind(q);
  if (!find.matches.length) { updateFindCount(); return; }
  let idx;
  if (prefer === null) idx = state.mode === 'word' ? wordNearestIdx() : excelNearestIdx();
  else idx = Math.min(prefer, find.matches.length - 1);
  showMatch(idx);
}

function stepFind(dir) {
  if (!find.open) { openFind(false); return; }
  if (!find.matches.length) { runFind(null); return; }
  showMatch(find.idx + dir);
}

function openFind(withReplace) {
  if (state.mode === 'start') return;
  if (find.open && withReplace === findBar.classList.contains('with-replace')) { findInput.focus(); findInput.select(); return; }
  findBar.classList.toggle('with-replace', withReplace);
  $('#findSheetsLabel').classList.toggle('hidden', state.mode !== 'excel');
  if (!find.open) {
    // Seçili metni arama kutusuna al
    let selText = '';
    if (state.mode === 'word') {
      const s = window.getSelection();
      if (s.rangeCount && editor.contains(s.anchorNode)) {
        find.wordAnchor = s.getRangeAt(0).cloneRange();
        selText = String(s).trim();
      } else find.wordAnchor = null;
    } else if (!isMulti()) {
      selText = String(getCell(state.sel.r, state.sel.c)).trim();
    }
    if (selText && selText.length <= 200 && !selText.includes('\n')) findInput.value = selText;
  }
  find.open = true;
  findBar.classList.remove('hidden');
  positionFindBar();
  if (withReplace && findInput.value) replaceInput.focus(); else findInput.focus();
  (withReplace && findInput.value ? replaceInput : findInput).select();
  runFind(find.idx >= 0 ? find.idx : null);
}

// focusBack: kapatınca odağı belgeye ver ve geçerli eşleşmeyi seç
function closeFind(focusBack = true) {
  if (!find.open) return;
  const cur = find.matches[find.idx];
  find.open = false;
  findBar.classList.add('hidden');
  clearFindMarks();
  find.matches = [];
  find.idx = -1;
  if (!focusBack) return;
  if (state.mode === 'word') {
    editor.focus({ preventScroll: true });
    if (cur) { const s = window.getSelection(); s.removeAllRanges(); s.addRange(cur); }
  } else if (state.mode === 'excel') {
    selectCell(state.sel.r, state.sel.c, true, true);
  }
}

function replaceCurrent() {
  if (!find.matches.length || find.idx < 0) { runFind(null); return; }
  const rep = replaceInput.value;
  const m = find.matches[find.idx];
  if (state.mode === 'word') {
    wordReplaceRange(m, rep);
    findInput.focus();
    runFind(find.idx);
  } else {
    const raw = String(state.sheets[m.s].data[m.r][m.c]);
    const nv = replaceInString(raw, findInput.value, rep, true);
    if (nv === raw) { showMatch(find.idx + 1); return; } // yalnızca formül sonucu eşleşti: değiştirilemez, geç
    excelSetCell(m.s, m.r, m.c, nv);
    runFind(find.idx);
  }
}

function replaceAll() {
  if (!find.matches.length) { runFind(null); return; }
  const rep = replaceInput.value;
  const q = findInput.value;
  let n = 0;
  if (state.mode === 'word') {
    // Sondan başa: öncekilerin konumu değişmesin
    for (let i = find.matches.length - 1; i >= 0; i--) { wordReplaceRange(find.matches[i], rep); n++; }
    findInput.focus();
  } else {
    for (const m of find.matches) {
      const raw = String(state.sheets[m.s].data[m.r][m.c]);
      const nv = replaceInString(raw, q, rep, true);
      if (nv !== raw) { excelSetCell(m.s, m.r, m.c, nv); n++; }
    }
    if (calcDirty) recalcAll();
  }
  runFind(0);
  showStatus(`${n} ${state.mode === 'word' ? 'eşleşme' : 'hücre'} değiştirildi`);
}

// --- olaylar ---
findBar.querySelectorAll('button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
findInput.addEventListener('input', () => runFind(null));
findAllSheets.addEventListener('change', () => runFind(null));
findCaseBtn.addEventListener('click', () => {
  find.caseSensitive = !find.caseSensitive;
  findCaseBtn.setAttribute('aria-pressed', String(find.caseSensitive));
  runFind(find.idx >= 0 ? find.idx : null);
});
$('#findPrev').addEventListener('click', () => stepFind(-1));
$('#findNext').addEventListener('click', () => stepFind(1));
$('#findToggleReplace').addEventListener('click', () => openFind(!findBar.classList.contains('with-replace')));
$('#findClose').addEventListener('click', () => closeFind(true));
$('#replaceOne').addEventListener('click', replaceCurrent);
$('#replaceAll').addEventListener('click', replaceAll);

findBar.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') { e.preventDefault(); closeFind(true); return; }
  if (e.key === 'Enter') {
    e.preventDefault();
    if (e.target === replaceInput) replaceCurrent();
    else stepFind(e.shiftKey ? -1 : 1);
  }
});

// Belge değişince eşleşmeleri yenile (kısa gecikmeyle)
let findRefreshT = null;
function scheduleFindRefresh() {
  if (!find.open) return;
  clearTimeout(findRefreshT);
  findRefreshT = setTimeout(() => { if (find.open && !findBar.contains(document.activeElement)) runFind(find.idx >= 0 ? find.idx : null); }, 250);
}
editor.addEventListener('input', scheduleFindRefresh);
grid.addEventListener('input', scheduleFindRefresh);
window.addEventListener('resize', positionFindBar);

showScreen('start');
