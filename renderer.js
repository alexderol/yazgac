// ===================== Genel durum =====================

// Electron dışında (düz tarayıcıda) da açılabilsin diye basit bir yedek API.
// Not: preload "api" adını window üzerinde kilitli tanımlar; aynı adla const kullanılamaz.
const bridge = window.api || {
  openFile: async () => null,
  saveFile: async () => null,
  pickImage: async () => null, // düz tarayıcıda <input type=file> kullanılır
  openExternal: async (url) => { window.open(url, '_blank', 'noopener'); return { ok: true }; },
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
  printDoc: async () => { window.print(); return { ok: true }; },
  getSettings: async () => ({ yazim: { acik: true, diller: ['tr', 'en-US'] } }),
  setSpell: async () => ({ yazim: { acik: true, diller: ['tr', 'en-US'] } }),
  addToDictionary: async () => false,
  replaceMisspelling: () => {},
  nativeContext: () => {},
  onContextInfo: () => {},
  recoveryWrite: async () => ({ skipped: true }),
  recoveryDelete: async () => false,
  recoveryList: async () => [],
  recoveryGet: async () => ({ error: 'Yalnızca masaüstü uygulamada' }),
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

// Sayfa düzeni: ölçüler twips (1 px = 15 twips = 1/96 inç; 1 cm ≈ 567 twips). w > h => yatay.
const PAGE_A4 = { w: 11906, h: 16838, mt: 1417, mr: 1417, mb: 1417, ml: 1417 };

const state = {
  page: { ...PAGE_A4 }, // word: etkin sayfa düzeni (üstbilgi / altbilgi içerikleri #wHeader / #wFooter içindedir)
  mode: 'start',       // 'start' | 'word' | 'excel'
  path: null,
  dirty: false,
  sheets: [],          // excel: [{name, data, colW, rowH, fmt, merges, queries, validations, hiddenRows, hiddenCols, filter, freeze, condFmts, notes, tabColor, hidden}]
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
const pageSheet = $('#pageSheet');
const wHeader = $('#wHeader');
const wFooter = $('#wFooter');
const pgGuides = $('#pgGuides');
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
  const title = name ? `${state.dirty ? '• ' : ''}${name}${state.recovered ? ' (kurtarıldı)' : ''} — Yazgaç` : 'Yazgaç';
  bridge.setTitle(title);
}

function setDirty(v) {
  state.dirty = v;
  if (!v) state.recovered = false;
  updateTitle();
  recoveryNote(v);
}

function showScreen(mode) {
  if (find.open) closeFind(false);
  state.mode = mode;
  if (mode === 'word' || mode === 'excel') setRibbonTab(mode, 'home'); // dosya açılınca / yeni belgede Giriş sekmesi
  Object.entries(screens).forEach(([k, el]) => el.classList.toggle('hidden', k !== mode));
  updateTitle();
  applyZoom();
  if (mode === 'excel') { ensureFilled(); applyFreezeOffsets(); refreshXlToolbar(); }
  if (mode === 'word') { refreshToolbar(); scheduleWordStats(30); }
  if (mode === 'start') refreshRecoveryBox();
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
  pageSheet.style.zoom = state.zoom.word;
  grid.style.zoom = state.zoom.excel;
  document.querySelectorAll('#word .zoom-label').forEach((b) => { b.textContent = `${Math.round(state.zoom.word * 100)}%`; });
  document.querySelectorAll('#excel .zoom-label').forEach((b) => { b.textContent = `${Math.round(state.zoom.excel * 100)}%`; });
  hideNoteTip();
  if (state.mode === 'word') scheduleGuides();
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
    let doc = { html: res.html || '' };
    if (res.xml) {
      try { doc = docxToHtml(res.xml, res.numbering, { images: res.images, links: res.links, parts: res.parts }); } catch (err) { console.warn('docx ayrıştırma başarısız, mammoth çıktısı kullanılıyor', err); }
    }
    loadWordDoc(doc);
    showScreen('word');
    applyPage();
    editor.focus();
    if (doc.notes && doc.notes.length) { setDirty(false); showStatus(`Açıldı: ${fileName()} (${doc.notes.join('; ')})`, 6000); return; }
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
  loadWordDoc({ html: '' });
  showScreen('word');
  applyPage();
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
  if (state.mode === 'word') {
    clearCellSel();
    payload.blocks = htmlToBlocks(editor);
    payload.page = { ...state.page };
    payload.header = hfBlocks(wHeader);
    payload.footer = hfBlocks(wFooter);
  }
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

const BLANK_FMT = { bold: false, italic: false, underline: false, strike: false, light: false, sup: false, sub: false, link: null, font: null, size: null, color: null, fill: null };

// Bağlantı hedefi: yalnızca http / https / mailto (main.js ve office.js'teki guvenliBaglanti ile aynı kural)
function safeHref(url) {
  let u = String(url == null ? '' : url).trim();
  if (!u || /[\s<>"]/.test(u) || u.length > 2048) return null;
  if (/^www\./i.test(u)) u = 'https://' + u;
  return /^(https?:\/\/[^/?#]+|mailto:[^\s@]+@[^\s@]+)/i.test(u) ? u : null;
}

const IMG_SRC_RE = /^data:image\/(png|jpe?g|gif|bmp|webp);base64,[A-Za-z0-9+/=]+$/i;
const px = (v) => { const m = String(v || '').match(/^(-?[\d.]+)px$/); return m ? parseFloat(m[1]) : null; };
const ptOf = (v) => { const m = String(v || '').match(/^(-?[\d.]+)(pt|px)$/); return m ? parseFloat(m[1]) * (m[2] === 'px' ? 0.75 : 1) : null; };

// <img> => { type, data (base64), w, h (px) }; veri URL'si değilse ya da bozuksa null.
// Word'ün yazamayacağı türler (webp ...) yüklü görüntüden canvas ile PNG'ye çevrilir.
function imgToRun(el) {
  const src = el.getAttribute('src') || '';
  const m = src.match(/^data:image\/(png|jpe?g|gif|bmp|webp);base64,(.+)$/i);
  if (!m || !IMG_SRC_RE.test(src)) return null;
  let type = m[1].toLowerCase().replace('jpeg', 'jpg'), data = m[2];
  const nw = el.naturalWidth || 0, nh = el.naturalHeight || 0;
  let w = px(el.style.width) || Number(el.getAttribute('width')) || nw;
  let h = px(el.style.height) || Number(el.getAttribute('height')) || nh;
  if (!w || !h) { if (!nw || !nh) return null; w = w || nw; h = h || (w * nh) / nw; }
  const maxW = pageContentPx();
  if (w > maxW && !px(el.style.width)) { h = (h * maxW) / w; w = maxW; }
  if (type === 'webp') {
    if (!nw) return null;
    const c = document.createElement('canvas');
    c.width = nw; c.height = nh;
    c.getContext('2d').drawImage(el, 0, 0);
    data = c.toDataURL('image/png').split(',')[1];
    type = 'png';
  }
  return { type, data, w, h };
}

// Paragrafın açıkça yazılmış aralık / girinti değerleri (yalnızca satır içi stil; varsayılanlar yazılmaz)
function spacingOf(el) {
  const st = el.style, o = {};
  const lh = st.lineHeight;
  if (lh && lh !== 'normal') {
    if (/^[\d.]+$/.test(lh)) o.lineMult = parseFloat(lh);
    else { const v = ptOf(lh); if (v > 0) { o.linePt = v; o.lineRule = el.dataset.lr === 'exact' ? 'exact' : 'atLeast'; } }
  }
  const mt = ptOf(st.marginTop), mb = ptOf(st.marginBottom), ml = ptOf(st.marginLeft), ti = ptOf(st.textIndent);
  if (mt != null && mt >= 0) o.before = Math.round(mt * 10) / 10;
  if (mb != null && mb >= 0) o.after = Math.round(mb * 10) / 10;
  if (ml != null && ml > 0) o.indLeft = Math.round(ml * 10) / 10;
  if (ti != null && ti !== 0) o.indFirst = Math.round(ti * 10) / 10;
  return o;
}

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
    if (tag === 'sup') { f.sup = true; f.sub = false; }
    if (tag === 'sub') { f.sub = true; f.sup = false; }
    if (tag === 'a') { const h = safeHref(el.getAttribute('href')); if (h) f.link = h; }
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
    if (cs.verticalAlign === 'super') { f.sup = true; f.sub = false; }
    else if (cs.verticalAlign === 'sub') { f.sub = true; f.sup = false; }
    else if (cs.verticalAlign === 'baseline') { f.sup = false; f.sub = false; }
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
    if (r.sup) out.sup = true;
    if (r.sub) out.sub = true;
    if (r.link) out.link = r.link;
    if (r.img) out.img = r.img;
    if (r.fld) out.fld = r.fld;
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
      if (tag === 'img') { const im = imgToRun(ch); if (im) runs.push({ text: '', img: im, ...fmt }); return; }
      if (ch.dataset && (ch.dataset.fld === 'page' || ch.dataset.fld === 'pages')) { runs.push({ ...runFmt(ch, fmt), text: '', fld: ch.dataset.fld }); return; } // alan çipi (sayfa no)
      if (tag === 'hr' || ch.classList.contains('pgbrk')) return; // paragraf içinde anlamsız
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
    blocks.push({ runs: trimTrailingBreak(runs.filter((r) => r.text !== '' || r.img || r.fld)).map(cleanRun), ...opts });
  }

  function alignOf(el) {
    const a = (el.style && el.style.textAlign) || el.getAttribute('align') || '';
    if (a === 'center' || a === 'right' || a === 'justify') return a;
    return 'left';
  }

  // Hücre içeriği => paragraflar (hizalama, aralık, girinti ve liste dahil; normal paragraf modeliyle aynı alanlar)
  function cellParas(td) {
    const tdFmt = baseFmt(td), tdAlign = alignOf(td);
    const paras = [];
    function emit(el, fmt, opts) {
      const runs = [];
      collectRuns(el, fmt, runs);
      trimTrailingBreak(runs);
      let cur = { ...opts, runs: [] };
      runs.forEach((r) => {
        if (r.img || r.fld) { cur.runs.push(cleanRun(r)); return; }
        r.text.split('\n').forEach((part, i) => {
          if (i > 0) { paras.push(cur); cur = { ...opts, runs: [] }; }
          if (part) cur.runs.push(cleanRun({ ...r, text: part }));
        });
      });
      paras.push(cur);
    }
    let group = [];
    const flushGroup = () => {
      const g = group; group = [];
      if (!g.length) return;
      const tmp = document.createElement('div');
      g.forEach((n) => tmp.appendChild(n.cloneNode(true)));
      if (!tmp.textContent.trim() && !tmp.querySelector('img, br, [data-fld]')) return;
      emit(tmp, tdFmt, { align: tdAlign });
    };
    [...td.childNodes].forEach((n) => {
      if (n.nodeType === Node.ELEMENT_NODE && /^(p|div|h[1-6]|blockquote)$/i.test(n.tagName)) {
        flushGroup();
        const a = alignOf(n);
        emit(n, runFmt(n, tdFmt), { align: a !== 'left' ? a : tdAlign, ...spacingOf(n) });
      } else if (n.nodeType === Node.ELEMENT_NODE && /^(ul|ol)$/i.test(n.tagName)) {
        flushGroup();
        [...n.children].filter((li) => li.tagName === 'LI').forEach((li) => {
          const a = alignOf(li);
          emit(li, runFmt(li, tdFmt), { align: a !== 'left' ? a : tdAlign, ...spacingOf(li), list: n.tagName === 'UL' ? 'bullet' : 'number' });
        });
      } else if (n.nodeType === Node.TEXT_NODE || n.nodeType === Node.ELEMENT_NODE) group.push(n);
    });
    flushGroup();
    if (!paras.length) paras.push({ runs: [], align: tdAlign });
    return paras;
  }

  function tableBlock(table) {
    const rows = [];
    let header = table.dataset.header !== '0';
    [...table.rows].forEach((tr) => {
      const cells = [...tr.cells].map((td) => {
        const cell = { paras: cellParas(td), fill: toHex(td.style.backgroundColor) };
        if (td.colSpan > 1) cell.colspan = td.colSpan;
        if (td.rowSpan > 1) cell.rowspan = td.rowSpan;
        const va = td.style.verticalAlign;
        if (va === 'middle') cell.va = 'center'; else if (va === 'bottom') cell.va = 'bottom';
        return cell;
      });
      rows.push(cells); // hücresiz (yalnızca üstteki birleşik hücrelerin kapladığı) satırlar da korunur
    });
    if (!rows.length) return;
    if (table.dataset.header === undefined) header = false;
    const firstTd = table.querySelector('td, th');
    const border = (firstTd && toHex(firstTd.style.borderColor || firstTd.style.borderTopColor)) || toHex(table.dataset.border) || '#999999';
    const widths = measureCols(table);
    blocks.push({ table: { rows, border, header, style: table.dataset.style || null, cols: widths ? widths.map((w) => Math.round(w * 15)) : null } });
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
      if (ch.classList.contains('pgbrk')) {
        blocks.push({ pageBreak: true });
      } else if (tag === 'hr') {
        blocks.push({ hr: true });
      } else if (tag === 'img') {
        const im = imgToRun(ch);
        if (im) blocks.push({ runs: [cleanRun({ ...BLANK_FMT, text: '', img: im })], align: inherited.align || 'left' });
      } else if (tag === 'h1' || tag === 'h2' || tag === 'h3') {
        pushBlock(ch, { heading: Number(tag[1]), align: alignOf(ch), ...spacingOf(ch), ...(inherited.list ? { list: inherited.list } : {}) });
      } else if (tag === 'ul' || tag === 'ol') {
        walk(ch, { list: tag === 'ul' ? 'bullet' : 'number' });
      } else if (tag === 'li') {
        // li içinde blok var mı?
        const hasBlock = [...ch.children].some((c) => /^(p|div|h[1-6]|ul|ol)$/i.test(c.tagName));
        if (hasBlock) walk(ch, inherited);
        else pushBlock(ch, { align: alignOf(ch), ...spacingOf(ch), list: inherited.list });
      } else if (tag === 'table') {
        tableBlock(ch);
      } else if (tag === 'p' || tag === 'div' || tag === 'blockquote' || /^h[4-6]$/.test(tag)) {
        const hasBlock = [...ch.children].some((c) => /^(p|div|h[1-6]|ul|ol|table|hr)$/i.test(c.tagName) || c.classList.contains('pgbrk'));
        if (hasBlock) walk(ch, { ...inherited, align: alignOf(ch) });
        else pushBlock(ch, { align: alignOf(ch), ...spacingOf(ch), ...(inherited.list ? { list: inherited.list } : {}) });
      } else if (tag === 'br') {
        blocks.push({ runs: [] });
      } else if (ch.dataset && (ch.dataset.fld === 'page' || ch.dataset.fld === 'pages')) {
        blocks.push({ runs: [cleanRun({ ...BLANK_FMT, text: '', fld: ch.dataset.fld })], align: inherited.align || 'left' }); // kökte kalmış alan çipi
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
    if (b.table || b.hr || b.pageBreak || !b.runs.some((r) => r.text.includes('\n'))) { out.push(b); return; }
    let cur = { ...b, runs: [] };
    b.runs.forEach((r) => {
      if (r.img || r.fld) { cur.runs.push(r); return; }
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

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const IMG_MAX_W = 634; // yedek: varsayılan sayfa içerik genişliği (px)
const PB_MARK = '\u0001PB\u0001'; // satır içi sayfa sonu yer tutucusu (paragraf bölünürken kullanılır)
const PGBRK_HTML = '<div class="pgbrk" contenteditable="false" data-pgbrk="1"></div>';

// Sayfa düzeni değerlerini sınırla (twips); geçersiz / eksik olanlar A4 dikey / 2,5 cm'ye döner
function normPage(p) {
  const o = { ...PAGE_A4 };
  if (p && typeof p === 'object') {
    const n = (v, lo, hi) => { v = Math.round(Number(v)); return Number.isFinite(v) && v >= lo && v <= hi ? v : null; };
    o.w = n(p.w, 2000, 60000) || o.w;
    o.h = n(p.h, 2000, 60000) || o.h;
    ['mt', 'mr', 'mb', 'ml'].forEach((k) => { const v = n(p[k], 0, 20000); if (v != null) o[k] = v; });
  }
  if (o.ml + o.mr > o.w - 567) { o.ml = PAGE_A4.ml; o.mr = PAGE_A4.mr; }
  if (o.mt + o.mb > o.h - 567) { o.mt = PAGE_A4.mt; o.mb = PAGE_A4.mb; }
  return o;
}
const pageContentPx = (pg = state.page) => Math.max(48, (pg.w - pg.ml - pg.mr) / 15);

// rels: { images: { rId: dataURL }, links: { rId: url }, parts: { rId: { kind, xml } } } (readWord'den)
// Döndürür: { html, page, header, footer, notes }  (header / footer: HTML ya da null; notes: okunamayan özellikler)
function docxToHtml(xml, numXml, rels) {
  rels = rels || {};
  const relImages = rels.images || {}, relLinks = rels.links || {}, relParts = rels.parts || {};
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('XML ayrıştırılamadı');
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  if (!body) throw new Error('w:body yok');
  const numMap = parseNumbering(numXml);

  // Belgenin SON bölümü (gövdenin doğrudan çocuğu olan w:sectPr): sayfa boyutu, kenar boşlukları, üstbilgi / altbilgi bağlantıları
  const sect = wChildren(body, 'sectPr').pop() || null;
  let page = null;
  if (sect) {
    const sz = wChild(sect, 'pgSz'), mar = wChild(sect, 'pgMar');
    const raw = {};
    if (sz) {
      let w = Number(wAttr(sz, 'w')), h = Number(wAttr(sz, 'h'));
      if (w > 0 && h > 0) { if (wAttr(sz, 'orient') === 'landscape' && w < h) [w, h] = [h, w]; raw.w = w; raw.h = h; }
    }
    if (mar) {
      raw.mt = Math.max(0, Number(wAttr(mar, 'top')));
      raw.mr = Math.max(0, Number(wAttr(mar, 'right') ?? wAttr(mar, 'end')));
      raw.mb = Math.max(0, Number(wAttr(mar, 'bottom')));
      raw.ml = Math.max(0, Number(wAttr(mar, 'left') ?? wAttr(mar, 'start')));
    }
    if (sz || mar) page = normPage(raw);
  }
  const contentW = pageContentPx(page || PAGE_A4);
  const notes = [];
  const refPart = (tag) => {
    if (!sect) return null;
    const refs = wChildren(sect, tag);
    const pick = (type) => refs.find((x) => (wAttr(x, 'type') || 'default') === type);
    const part = (x) => (x ? relParts[x.getAttributeNS(R_NS, 'id')] : null);
    const hasText = (pt) => !!pt && /<w:t[ >]|fldChar|fldSimple/.test(pt.xml);
    if (pick('first') && wChild(sect, 'titlePg') && hasText(part(pick('first')))) notes.push(tag === 'headerReference' ? 'ilk sayfa üstbilgisi okunmadı' : 'ilk sayfa altbilgisi okunmadı');
    if (pick('even') && hasText(part(pick('even')))) notes.push(tag === 'headerReference' ? 'çift sayfa üstbilgisi okunmadı' : 'çift sayfa altbilgisi okunmadı');
    return part(pick('default'));
  };

  function runStyle(rPr, inLink) {
    if (!rPr) return { css: [], tags: [] };
    const css = [], tags = [];
    if (wOn(wChild(rPr, 'b'))) tags.push('b');
    if (wOn(wChild(rPr, 'i'))) tags.push('i');
    const u = wChild(rPr, 'u');
    if (u && (wVal(u) || 'single') !== 'none' && !inLink) tags.push('u'); // köprü zaten altı çizili görünür
    const va = wVal(wChild(rPr, 'vertAlign'));
    if (va === 'superscript') tags.push('sup'); else if (va === 'subscript') tags.push('sub');
    if (wOn(wChild(rPr, 'strike')) || wOn(wChild(rPr, 'dstrike'))) tags.push('s');
    const color = wVal(wChild(rPr, 'color'));
    if (color && color !== 'auto' && !(inLink && color.toUpperCase() === '0563C1')) css.push(`color:${toHex(color) || '#' + color}`);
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

  function imgHtml(src, wPx, hPx) {
    if (!src || !IMG_SRC_RE.test(src)) return '';
    let st = '';
    if (wPx > 0 && hPx > 0) {
      const k = Math.min(1, contentW / wPx);
      st = ` style="width:${Math.round(wPx * k)}px;height:${Math.round(hPx * k)}px"`;
    }
    return `<img src="${src}"${st}>`;
  }

  // w:drawing (inline ve anchor): a:blip r:embed + wp:extent (EMU; 9525 EMU = 1 px)
  function drawingHtml(dr) {
    const blip = dr.getElementsByTagNameNS(A_NS, 'blip')[0];
    if (!blip) return '';
    const id = blip.getAttributeNS(R_NS, 'embed');
    const ext = dr.getElementsByTagNameNS(WP_NS, 'extent')[0];
    const w = ext ? Number(ext.getAttribute('cx')) / 9525 : 0, h = ext ? Number(ext.getAttribute('cy')) / 9525 : 0;
    return imgHtml(relImages[id], w, h);
  }

  // Eski VML resim: w:pict / v:imagedata r:id, boyut v:shape style="width:..pt;height:..pt"
  function pictHtml(pict) {
    const im = [...pict.getElementsByTagName('*')].find((e) => e.localName === 'imagedata');
    if (!im) return '';
    const id = im.getAttributeNS(R_NS, 'id');
    let w = 0, h = 0;
    const shape = im.parentElement;
    const st = (shape && shape.getAttribute('style')) || '';
    const mw = st.match(/(?:^|;)\s*width:\s*([\d.]+)pt/i), mh = st.match(/(?:^|;)\s*height:\s*([\d.]+)pt/i);
    if (mw && mh) { w = parseFloat(mw[1]) * 4 / 3; h = parseFloat(mh[1]) * 4 / 3; }
    return imgHtml(relImages[id], w, h);
  }

  const fieldKind = (instr) => {
    const t = String(instr || '').trim().split(/\s+/)[0].toUpperCase();
    return t === 'PAGE' ? 'page' : t === 'NUMPAGES' ? 'pages' : null;
  };
  const chipHtml = (kind, rPr) => {
    const { css, tags } = runStyle(rPr, false);
    let inner = `<span class="fld" data-fld="${kind}" contenteditable="false">1</span>`;
    tags.forEach((t) => { inner = `<${t}>${inner}</${t}>`; });
    return css.length ? `<span style="${css.join(';')}">${inner}</span>` : inner;
  };

  function runsHtml(container, inLink) {
    let html = '';
    let fld = null; // karmaşık alan: { instr, kind, done, phase }
    [...container.children].forEach((ch) => {
      const n = ch.localName;
      if (n === 'r') {
        const fc = wChild(ch, 'fldChar');
        if (fc) {
          const t = wAttr(fc, 'fldCharType');
          if (t === 'begin') fld = { instr: '', kind: null, done: false, phase: 'instr' };
          else if (t === 'separate' && fld) { fld.phase = 'result'; fld.kind = fieldKind(fld.instr); if (fld.kind) { html += chipHtml(fld.kind, wChild(ch, 'rPr')); fld.done = true; } }
          else if (t === 'end' && fld) { if (!fld.done) { const k = fieldKind(fld.instr); if (k) html += chipHtml(k, wChild(ch, 'rPr')); } fld = null; }
          return;
        }
        if (fld) {
          if (fld.phase === 'instr') { const it = wChild(ch, 'instrText'); if (it) fld.instr += it.textContent; return; }
          if (fld.kind) return; // bilinen alanın eski sonuç metni çip ile değişir
        }
        const { css, tags } = runStyle(wChild(ch, 'rPr'), inLink);
        const wrap = (inner) => {
          if (!inner) return '';
          tags.forEach((t) => { inner = `<${t}>${inner}</${t}>`; });
          if (css.length) inner = `<span style="${css.join(';')}">${inner}</span>`;
          return inner;
        };
        let cur = '';
        [...ch.children].forEach((k) => {
          const kn = k.localName;
          if (kn === 't') cur += escapeHtml(k.textContent);
          else if (kn === 'br') {
            if (wAttr(k, 'type') === 'page') { html += wrap(cur) + PB_MARK; cur = ''; } else cur += '<br>';
          }
          else if (kn === 'tab') cur += '&emsp;';
          else if (kn === 'drawing') cur += drawingHtml(k);
          else if (kn === 'pict') cur += pictHtml(k);
          else if (kn === 'AlternateContent') {
            const choice = [...k.children].find((x) => x.localName === 'Choice');
            const dr = choice && [...choice.children].find((x) => x.localName === 'drawing');
            if (dr) cur += drawingHtml(dr);
          }
        });
        html += wrap(cur);
      } else if (n === 'hyperlink') {
        const id = ch.getAttributeNS(R_NS, 'id');
        const url = id ? safeHref(relLinks[id]) : null; // w:anchor (iç bağlantı) => yalnızca metin
        const inner = runsHtml(ch, true);
        html += url && inner ? `<a href="${escapeHtml(url)}">${inner}</a>` : inner;
      } else if (n === 'fldSimple') {
        const k = fieldKind(wAttr(ch, 'instr'));
        if (k) { const r0 = wChild(ch, 'r'); html += chipHtml(k, r0 ? wChild(r0, 'rPr') : null); } else html += runsHtml(ch, inLink);
      } else if (n === 'ins' || n === 'smartTag' || n === 'sdt' || n === 'sdtContent') {
        html += runsHtml(n === 'sdt' ? (wChild(ch, 'sdtContent') || ch) : ch, inLink);
      }
    });
    return html;
  }

  const tw = (v) => Math.round(Number(v) * 100) / 100; // sayıyı kısalt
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
    // Yalnızca açıkça yazılmış aralık / girinti okunur (stillerden gelenler yok sayılır)
    const css = [];
    let lr = '';
    const sp = wChild(pPr, 'spacing');
    if (sp) {
      const line = Number(wAttr(sp, 'line')), rule = wAttr(sp, 'lineRule') || 'auto';
      if (line > 0) {
        if (rule === 'auto') css.push(`line-height:${tw(line / 240)}`);
        else { css.push(`line-height:${tw(line / 20)}pt`); lr = rule === 'exact' ? 'exact' : 'atLeast'; }
      }
      const before = wAttr(sp, 'before'), after = wAttr(sp, 'after');
      if (before != null && before !== '' && Number(before) >= 0) css.push(`margin-top:${tw(Number(before) / 20)}pt`);
      if (after != null && after !== '' && Number(after) >= 0) css.push(`margin-bottom:${tw(Number(after) / 20)}pt`);
    }
    const ind = wChild(pPr, 'ind');
    if (ind) {
      const left = Number(wAttr(ind, 'left') ?? wAttr(ind, 'start')) || 0;
      const first = Number(wAttr(ind, 'firstLine')) || 0, hang = Number(wAttr(ind, 'hanging')) || 0;
      if (list) { if (left - 720 > 0) css.push(`margin-left:${tw((left - 720) / 20)}pt`); }
      else {
        if (left > 0) css.push(`margin-left:${tw(left / 20)}pt`);
        if (first > 0) css.push(`text-indent:${tw(first / 20)}pt`);
        else if (hang > 0) css.push(`text-indent:-${tw(hang / 20)}pt`);
      }
    }
    const pb = wOn(wChild(pPr, 'pageBreakBefore'));
    const bdr = wChild(wChild(pPr, 'pBdr'), 'bottom');
    const hr = !!bdr && !['none', 'nil'].includes((wVal(bdr) || '').toLowerCase());
    return { heading, align, list, css, lr, pb, hr };
  }

  function pAttrs(info) {
    const css = [...info.css];
    if (info.align) css.unshift(`text-align:${info.align}`);
    return (css.length ? ` style="${css.join(';')}"` : '') + (info.lr ? ` data-lr="${info.lr}"` : '');
  }

  // Bir paragraf => bir ya da daha çok blok (sayfa sonu öncesi / sonrası / yatay çizgi)
  function paragraphHtml(p) {
    const info = paragraphInfo(p);
    const tag = info.heading ? `h${info.heading}` : 'p';
    const wrap = (inner) => `<${tag}${pAttrs(info)}>${inner}</${tag}>`;
    const pre = info.pb ? PGBRK_HTML : '';
    const inner = runsHtml(p);
    if (!inner.includes(PB_MARK)) {
      if (!inner && info.hr) return pre + '<hr>';
      return pre + wrap(inner || '<br>');
    }
    let html = pre;
    inner.split(PB_MARK).forEach((seg, i) => {
      if (i > 0) html += PGBRK_HTML;
      if (seg) html += wrap(seg);
    });
    return html;
  }

  function tableHtml(tbl) {
    const tblPr = wChild(tbl, 'tblPr');
    const borders = wChild(tblPr, 'tblBorders');
    let border = '#999999';
    if (borders) {
      const first = [...borders.children].find((b) => wAttr(b, 'color') && wAttr(b, 'color') !== 'auto');
      if (first) border = toHex(wAttr(first, 'color')) || border;
    }
    // Hücre ızgarası: gridSpan => colspan; vMerge restart / devam => rowspan
    const trs = wChildren(tbl, 'tr');
    const info = trs.map((tr) => {
      let c = Number(wVal(wChild(wChild(tr, 'trPr'), 'gridBefore')) || 0) || 0;
      return wChildren(tr, 'tc').map((tc) => {
        const tcPr = wChild(tc, 'tcPr');
        const cs = Math.max(1, Number(wVal(wChild(tcPr, 'gridSpan')) || 1) || 1);
        const vmEl = wChild(tcPr, 'vMerge');
        const vm = vmEl ? ((wVal(vmEl) || 'continue') === 'restart' ? 'restart' : 'continue') : null;
        const o = { tc, tcPr, c, cs, vm, rs: 1, skip: false };
        c += cs;
        return o;
      });
    });
    const colCount = Math.max(1, ...info.map((row) => row.reduce((m, o) => Math.max(m, o.c + o.cs), 0)));
    info.forEach((row, r) => row.forEach((o) => {
      if (o.vm !== 'restart') return;
      for (let r2 = r + 1; r2 < info.length; r2++) {
        const nx = info[r2].find((x) => x.c === o.c && x.vm === 'continue' && !x.skip);
        if (!nx) break;
        nx.skip = true; o.rs++;
      }
    }));
    const gridCols = wChildren(wChild(tbl, 'tblGrid'), 'gridCol').map((g) => Number(wAttr(g, 'w')) || 0);
    const hasGrid = gridCols.length === colCount && gridCols.every((w) => w > 0);
    // Tablo genişliği: pct (yüzde) / dxa (twips) / otomatik (ızgara toplamı)
    let width = '100%';
    const tw0 = wChild(tblPr, 'tblW');
    const tType = (wAttr(tw0, 'type') || '').toLowerCase(), tVal = String(wAttr(tw0, 'w') ?? '');
    const sumPx = hasGrid ? gridCols.reduce((a, b) => a + b, 0) / 15 : 0;
    if (tType === 'pct' && Number(parseFloat(tVal)) > 0) width = `${Math.min(100, tVal.endsWith('%') ? parseFloat(tVal) : parseFloat(tVal) / 50)}%`;
    else if (tType === 'dxa' && Number(tVal) > 0) width = `${Math.round(Math.min(contentW, Number(tVal) / 15))}px`;
    else if (sumPx > 0) width = `${Math.round(Math.min(contentW, sumPx))}px`;
    let html = `<table class="wtbl" data-border="${border}" style="border-collapse:collapse;width:${width}${hasGrid ? ';table-layout:fixed' : ''}">`;
    if (hasGrid) html += '<colgroup>' + gridCols.map((w) => `<col style="width:${Math.round((w / 15) * 100) / 100}px">`).join('') + '</colgroup>';
    let header = false;
    trs.forEach((tr, ri) => {
      const trPr = wChild(tr, 'trPr');
      if (ri === 0 && trPr && wChild(trPr, 'tblHeader') && wOn(wChild(trPr, 'tblHeader')) !== false) header = true;
      html += '<tr>';
      info[ri].forEach((o) => {
        if (o.skip) return;
        const fill = wAttr(wChild(o.tcPr, 'shd'), 'fill');
        const css = [`border:1px solid ${border}`, 'padding:4px 8px'];
        if (fill && fill !== 'auto') css.push(`background-color:${toHex(fill) || '#' + fill}`);
        const va = wVal(wChild(o.tcPr, 'vAlign'));
        if (va === 'center') css.push('vertical-align:middle'); else if (va === 'bottom') css.push('vertical-align:bottom');
        const inner = bodyHtml(o.tc, 'cell') || '<p><br></p>';
        html += `<td${o.cs > 1 ? ` colspan="${o.cs}"` : ''}${o.rs > 1 ? ` rowspan="${o.rs}"` : ''} style="${css.join(';')}">${inner}</td>`;
      });
      html += '</tr>';
    });
    html += '</table>';
    return html.replace('<table ', `<table data-header="${header ? 1 : 0}" `);
  }

  let out = '';
  let listOpen = null; // 'bullet' | 'number'
  let mode = 'body';   // 'body' | 'cell' | 'hf' (hücre / üstbilgi: sayfa sonu ve iç içe tablo yok)
  const closeList = () => { if (listOpen) { out += listOpen === 'bullet' ? '</ul>' : '</ol>'; listOpen = null; } };
  function walkBody(container) {
    [...container.children].forEach((ch) => {
      const n = ch.localName;
      if (n === 'p') {
        const info = paragraphInfo(ch);
        if (info.list) {
          const inner = runsHtml(ch);
          if (mode === 'body' && (info.pb || inner.includes(PB_MARK))) { closeList(); out += PGBRK_HTML; }
          if (listOpen !== info.list) { closeList(); listOpen = info.list; out += listOpen === 'bullet' ? '<ul>' : '<ol>'; }
          out += `<li${pAttrs(info)}>${inner.split(PB_MARK).join('') || '<br>'}</li>`;
        } else {
          closeList();
          if (mode === 'body') out += paragraphHtml(ch);
          else out += `<p${pAttrs(paragraphInfo(ch))}>${runsHtml(ch).split(PB_MARK).join('') || '<br>'}</p>`;
        }
      } else if (n === 'tbl') {
        closeList();
        if (mode !== 'body') return; // iç içe tablo desteklenmiyor
        // Tablodan sonra paragraf yoksa (ya da bir tablo daha geliyorsa) imleç için boş paragraf ekle;
        // aksi halde her kaydet / aç turunda fazladan boş paragraf birikir
        const nx = ch.nextElementSibling;
        out += tableHtml(ch) + (nx && nx.localName === 'p' ? '' : '<p><br></p>');
      } else if (n === 'sdt') {
        walkBody(wChild(ch, 'sdtContent') || ch);
      }
    });
  }
  // Bir kapsayıcıyı (gövde / hücre / üstbilgi) HTML'e çevirir; iç içe çağrılabilir
  function bodyHtml(container, m) {
    const saved = { out, listOpen, mode };
    out = ''; listOpen = null; mode = m;
    walkBody(container);
    closeList();
    const r = out;
    ({ out, listOpen, mode } = saved);
    return r;
  }

  const bodyOut = bodyHtml(body, 'body');
  const hfHtml = (part) => {
    if (!part) return null;
    try {
      const d = new DOMParser().parseFromString(part.xml, 'application/xml');
      if (d.querySelector('parsererror')) return null;
      const h = bodyHtml(d.documentElement, 'hf');
      return h.includes('data-fld=') || h.replace(/<[^>]*>/g, '').replace(/&nbsp;|\s/g, '') ? h : null; // boş üstbilgi / altbilgi => yok
    } catch (_) { return null; }
  };
  return {
    html: bodyOut || '<p><br></p>',
    page,
    header: hfHtml(refPart('headerReference')),
    footer: hfHtml(refPart('footerReference')),
    notes,
  };
}

// Dışarıdan gelen HTML'e (mammoth çıktısı gibi) karşı güvenlik süzgeci: betik öğeleri, olay öznitelikleri,
// http/https/mailto dışındaki bağlantılar ve data:image dışındaki resim kaynakları kaldırılır.
function sanitizeWordDom(root) {
  root.querySelectorAll('script, iframe, object, embed, link, meta, style, form, input, button, svg, math, base').forEach((e) => e.remove());
  root.querySelectorAll('*').forEach((el) => {
    [...el.attributes].forEach((a) => {
      const n = a.name.toLowerCase();
      if (n.startsWith('on') || (n === 'style' && /url\s*\(|expression|javascript:/i.test(a.value))) el.removeAttribute(a.name);
    });
    const tag = el.tagName.toLowerCase();
    if (tag === 'a') {
      const h = safeHref(el.getAttribute('href'));
      if (h) { el.setAttribute('href', h); el.removeAttribute('target'); }
      else { el.replaceWith(...el.childNodes); }
    } else if (tag === 'img') {
      if (!IMG_SRC_RE.test(el.getAttribute('src') || '')) el.remove();
      else { el.removeAttribute('srcset'); }
    }
  });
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

// Biçim komutları odaktaki alana (gövde / üstbilgi / altbilgi) uygulanır
const wordEds = [editor, wHeader, wFooter];
let curEd = editor;
wordEds.forEach((el) => el.addEventListener('focusin', () => { curEd = el; }));
function activeEd() {
  const s = window.getSelection();
  if (s.rangeCount && s.anchorNode) { const ed = wordEds.find((x) => x.contains(s.anchorNode)); if (ed) return ed; }
  return curEd;
}

function exec(cmd) {
  if (cmd === 'undo') return doUndo();
  if (cmd === 'redo') return doRedo();
  activeEd().focus();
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
  return el && wordEds.some((x) => x.contains(el)) ? el : null;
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
    while (p && !wordEds.includes(p)) { bg = toHex(p.style.backgroundColor); if (bg) break; p = p.parentElement; }
    $('#wFill .bar').style.background = bg || '#fff2cc';
  }
}

// Seçili metne satır içi stil uygula: aralıktaki her metin düğümünü stil verilen bir span ile sarar
// (execCommand'ın aynı özellikteki önceki stilleri silmesi sorununu önler)
function wordApplySpan(styles) {
  const ed = activeEd();
  ed.focus();
  const s = window.getSelection();
  if (!s.rangeCount || s.isCollapsed) { showStatus('Önce metni seçin'); return; }
  const range = s.getRangeAt(0);
  if (!ed.contains(range.commonAncestorContainer)) return;
  // Sınırlardaki metin düğümlerini böl
  if (range.startContainer.nodeType === Node.TEXT_NODE && range.startOffset > 0 && range.startOffset < range.startContainer.length) {
    const after = range.startContainer.splitText(range.startOffset);
    range.setStart(after, 0);
  }
  if (range.endContainer.nodeType === Node.TEXT_NODE && range.endOffset > 0 && range.endOffset < range.endContainer.length) {
    range.endContainer.splitText(range.endOffset);
  }
  const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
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
    if (parent && parent.tagName === 'SPAN' && parent.childNodes.length === 1 && !wordEds.includes(parent) && !parent.dataset.fld) {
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
  activeEd().focus();
  document.execCommand('styleWithCSS', false, true);
  document.execCommand(cmd, false, value);
  setDirty(true);
  refreshToolbar();
}

$('#blockStyle').addEventListener('change', (e) => {
  activeEd().focus();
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

wordEds.forEach((el) => {
  el.addEventListener('input', () => setDirty(true));
  el.addEventListener('keyup', refreshToolbar);
  el.addEventListener('mouseup', refreshToolbar);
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
    for (let c = 0; c < cols; c++) html += '<td style="border:1px solid #999;padding:4px 8px"><p><br></p></td>';
    html += '</tr>';
  }
  return html + '</table><p><br></p>';
}

const tableDlg = $('#tableDlg');
fillSelect($('#tblStyle'), Object.keys(TABLE_STYLES), (o, k) => { o.textContent = TABLE_STYLES[k].name; });

function insertWordTable() {
  if (!needBody()) return;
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

// ---- Izgara yardımcıları (birleşik hücreler: colspan / rowspan) ----
// Tablo => { grid[r][c] = td, cells: Map(td => {r, c, rs, cs}), rows, cols }
function tableGrid(table) {
  const grid = [], cells = new Map();
  const nRows = table.rows.length;
  [...table.rows].forEach((tr, r) => {
    grid[r] = grid[r] || [];
    let c = 0;
    [...tr.cells].forEach((td) => {
      while (grid[r][c]) c++;
      const cs = Math.max(1, td.colSpan || 1), rs = Math.max(1, Math.min(td.rowSpan || 1, nRows - r));
      cells.set(td, { r, c, rs, cs });
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) { (grid[r + i] = grid[r + i] || [])[c + j] = td; }
      c += cs;
    });
  });
  return { grid, cells, rows: nRows, cols: Math.max(0, ...grid.map((g) => g.length)) };
}

// Dikdörtgeni, kısmen kesiştiği hücreleri kapsayana dek genişlet
function expandRect(g, rc) {
  let { r1, c1, r2, c2 } = rc, changed = true;
  while (changed) {
    changed = false;
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const td = g.grid[r] && g.grid[r][c];
        const p = td && g.cells.get(td);
        if (!p) continue;
        if (p.r < r1) { r1 = p.r; changed = true; }
        if (p.c < c1) { c1 = p.c; changed = true; }
        if (p.r + p.rs - 1 > r2) { r2 = p.r + p.rs - 1; changed = true; }
        if (p.c + p.cs - 1 > c2) { c2 = p.c + p.cs - 1; changed = true; }
      }
    }
  }
  return { r1, c1, r2, c2 };
}
function rectCells(g, rc) {
  const set = new Set();
  for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) { const td = g.grid[r] && g.grid[r][c]; if (td) set.add(td); }
  return [...set];
}

const EMPTY_CELL = '<p><br></p>';
const cellHasContent = (td) => !!td.textContent.replace(/\u200b/g, '').trim() || !!td.querySelector('img, [data-fld]');

function newCellLike(ref) {
  const nc = document.createElement('td');
  nc.setAttribute('style', (ref && ref.getAttribute('style')) || '');
  nc.style.backgroundColor = ''; nc.style.color = ''; nc.style.fontWeight = '';
  nc.innerHTML = EMPTY_CELL;
  return nc;
}

// tr satırında (satır indeksi r) başlangıç sütunu >= c olan ilk hücre; yoksa null
function firstOwnCellFrom(g, tr, r, c) {
  return [...tr.cells].find((td) => { const p = g.cells.get(td); return p && p.r === r && p.c >= c; }) || null;
}

function colgroupOf(table) { return table.querySelector(':scope > colgroup'); }
function syncTableWidth(table) {
  const cg = colgroupOf(table);
  if (!cg || !/px$/.test(table.style.width || '')) return;
  const sum = [...cg.children].reduce((a, c) => a + (parseFloat(c.style.width) || 0), 0);
  if (sum > 0) table.style.width = `${Math.round(Math.min(sum, pageContentPx()))}px`;
}

// Sütun genişlikleri (mantıksal px): her ızgara sütununu tek-sütunlu bir hücrenin ölçülen genişliğinden bul
function measureCols(table) {
  const g = tableGrid(table);
  if (!g.cols) return null;
  const z = state.zoom.word || 1;
  const w = new Array(g.cols).fill(0);
  const rect = (td) => td.getBoundingClientRect().width / z;
  g.cells.forEach((p, td) => { if (p.cs === 1) w[p.c] = Math.max(w[p.c], rect(td)); });
  for (let pass = 0; pass < 3; pass++) {
    g.cells.forEach((p, td) => {
      if (p.cs < 2) return;
      const idx = [...Array(p.cs).keys()].map((i) => p.c + i);
      const unknown = idx.filter((i) => !w[i]);
      if (!unknown.length) return;
      const known = idx.reduce((a, i) => a + w[i], 0);
      const left = Math.max(10 * unknown.length, rect(td) - known);
      if (unknown.length === 1 || pass === 2) unknown.forEach((i) => { w[i] = left / unknown.length; });
    });
  }
  if (w.some((v) => !(v > 0))) return null; // gizli tablo ya da ölçülemedi
  return w.map((v) => Math.round(v * 100) / 100);
}

// Tabloya <colgroup> + sabit yerleşim ver (sütun sürükleme ve sütun ekle / sil için)
function ensureColgroup(table) {
  const g = tableGrid(table);
  let cg = colgroupOf(table);
  if (cg && cg.children.length === g.cols) return;
  const w = measureCols(table);
  if (!w) return;
  if (cg) cg.remove();
  cg = document.createElement('colgroup');
  w.forEach((v) => { const col = document.createElement('col'); col.style.width = `${v}px`; cg.appendChild(col); });
  table.prepend(cg);
  table.style.tableLayout = 'fixed';
  table.style.width = `${Math.round(Math.min(w.reduce((a, b) => a + b, 0), pageContentPx()))}px`;
}

// Satır ekle: `split` indeksli satırdan ÖNCE; stil kopyası styleRow satırından
function tblInsertRow(table, split, styleRow) {
  const g = tableGrid(table);
  const tr = document.createElement('tr');
  const seen = new Set();
  const crossing = (c) => { const cur = split < g.rows ? g.grid[split][c] : null; const p = cur && g.cells.get(cur); return p && p.r < split ? cur : null; };
  for (let c = 0; c < g.cols; c++) {
    const cross = crossing(c);
    if (cross) { const p = g.cells.get(cross); if (!seen.has(cross)) { seen.add(cross); cross.rowSpan = p.rs + 1; } c = p.c + p.cs - 1; continue; }
    const ref = (g.grid[styleRow] || [])[c] || (g.grid[styleRow] || []).find(Boolean);
    const nc = newCellLike(ref);
    const rp = ref && g.cells.get(ref);
    if (rp && rp.c === c && rp.cs > 1 && rp.rs === 1) {
      let ok = true;
      for (let k = 1; k < rp.cs; k++) if (crossing(c + k)) ok = false;
      if (ok) { nc.colSpan = rp.cs; c += rp.cs - 1; }
    }
    tr.appendChild(nc);
  }
  const before = table.rows[split];
  if (before) before.before(tr); else (table.tBodies[0] || table).appendChild(tr);
  return tr;
}

// Sütun ekle: `split` indeksli sütundan ÖNCE
function tblInsertCol(table, split, styleCol) {
  const g = tableGrid(table);
  const seen = new Set();
  for (let r = 0; r < g.rows; r++) {
    const cur = split < g.cols ? g.grid[r][split] : null;
    const p = cur && g.cells.get(cur);
    if (p && p.c < split) { if (!seen.has(cur)) { seen.add(cur); cur.colSpan = p.cs + 1; } continue; }
    const row = g.grid[r];
    const ref = row[styleCol] || row.find(Boolean);
    const nc = newCellLike(ref);
    const tr = table.rows[r];
    const before = firstOwnCellFrom(g, tr, r, split);
    if (before) before.before(nc); else tr.appendChild(nc);
  }
  const cg = colgroupOf(table);
  if (cg && cg.children.length === g.cols) {
    const col = document.createElement('col');
    const base = cg.children[Math.min(styleCol, g.cols - 1)];
    col.style.width = `${parseFloat(base && base.style.width) || 96}px`;
    const ref = cg.children[split];
    if (ref) ref.before(col); else cg.appendChild(col);
    syncTableWidth(table);
  }
}

function tblDeleteRow(table, R) {
  const g = tableGrid(table);
  const done = new Set();
  (g.grid[R] || []).forEach((td) => {
    if (!td || done.has(td)) return;
    done.add(td);
    const p = g.cells.get(td);
    if (p.r < R) { td.rowSpan = p.rs - 1; return; }
    if (p.rs > 1 && table.rows[R + 1]) { // altındaki satıra taşı
      const nr = table.rows[R + 1];
      td.rowSpan = p.rs - 1;
      const before = firstOwnCellFrom(g, nr, R + 1, p.c + 1);
      if (before) before.before(td); else nr.appendChild(td);
    }
  });
  table.rows[R].remove();
}

function tblDeleteCol(table, C) {
  const g = tableGrid(table);
  const done = new Set();
  for (let r = 0; r < g.rows; r++) {
    const td = g.grid[r][C];
    if (!td || done.has(td)) continue;
    done.add(td);
    const p = g.cells.get(td);
    if (p.cs > 1) td.colSpan = p.cs - 1; else td.remove();
  }
  const cg = colgroupOf(table);
  if (cg && cg.children.length === g.cols) { cg.children[C].remove(); syncTableWidth(table); }
}

// rc (ızgara koordinatları) içindeki hücreleri tek hücrede birleştir; birleşik hücreyi döndürür
function tblMerge(table, rc) {
  const g = tableGrid(table);
  const r = expandRect(g, rc);
  const list = rectCells(g, r);
  if (list.length < 2) return null;
  const first = g.grid[r.r1][r.c1];
  if (!cellHasContent(first)) first.innerHTML = '';
  list.forEach((td) => {
    if (td === first) return;
    if (cellHasContent(td)) { while (td.firstChild) first.appendChild(td.firstChild); }
    td.remove();
  });
  if (!first.firstChild) first.innerHTML = EMPTY_CELL;
  const cs = r.c2 - r.c1 + 1, rs = r.r2 - r.r1 + 1;
  if (cs > 1) first.colSpan = cs; else first.removeAttribute('colspan');
  if (rs > 1) first.rowSpan = rs; else first.removeAttribute('rowspan');
  return first;
}

// Birleşik hücreyi böl: kapladığı yuvalara boş hücreler ekler
function tblSplit(table, td) {
  const g = tableGrid(table);
  const p = g.cells.get(td);
  if (!p || (p.cs < 2 && p.rs < 2)) return;
  td.removeAttribute('colspan'); td.removeAttribute('rowspan');
  for (let r = p.r; r < p.r + p.rs; r++) {
    for (let c = p.c; c < p.c + p.cs; c++) {
      if (r === p.r && c === p.c) continue;
      const nc = newCellLike(td);
      nc.style.verticalAlign = td.style.verticalAlign;
      const tr = table.rows[r];
      const before = firstOwnCellFrom(g, tr, r, c + 1);
      if (before) before.before(nc); else tr.appendChild(nc);
    }
  }
}

// ---- Geri alma: tablo anlık görüntüsü ----
function swapTable(holder, snap) {
  const n = snap.cloneNode(true);
  holder.node.replaceWith(n);
  holder.node = n;
  clearCellSel();
  const c = n.querySelector('td, th');
  if (c) placeCaret(c);
}
function pushTableHist(holder, before, after) {
  wordHistPush({ undoFn: () => swapTable(holder, before), redoFn: () => swapTable(holder, after) });
}
// fn() tabloyu yerinde değiştirir; işlem geri alınabilir
function tableEdit(table, fn) {
  clearCellSel();
  const holder = { node: table };
  const before = table.cloneNode(true);
  fn();
  pushTableHist(holder, before, holder.node.cloneNode(true));
}

// ---- Fareyle çoklu hücre seçimi ----
let cellSel = null;   // { table, cells: [td], rect }
let cellDrag = null;  // sürükleme durumu
function clearCellSel() {
  if (!cellSel) return;
  cellSel.cells.forEach((td) => td.classList.remove('csel'));
  cellSel = null;
}
function setCellSel(table, a, b) {
  const g = tableGrid(table);
  const pa = g.cells.get(a), pb = g.cells.get(b);
  if (!pa || !pb) return;
  const rc = expandRect(g, { r1: Math.min(pa.r, pb.r), c1: Math.min(pa.c, pb.c), r2: Math.max(pa.r + pa.rs - 1, pb.r + pb.rs - 1), c2: Math.max(pa.c + pa.cs - 1, pb.c + pb.cs - 1) });
  const cells = rectCells(g, rc);
  if (cellSel) cellSel.cells.forEach((td) => td.classList.remove('csel'));
  cells.forEach((td) => td.classList.add('csel'));
  cellSel = { table, cells, rect: rc };
}

function colEdgeAt(e) {
  const td = e.target.closest && e.target.closest('td, th');
  if (!td || !editor.contains(td)) return null;
  const rc = td.getBoundingClientRect();
  const near = 4;
  const table = td.closest('table');
  const g = tableGrid(table), p = g.cells.get(td);
  if (!p) return null;
  if (rc.right - e.clientX <= near && rc.right - e.clientX >= -near) return { table, boundary: p.c + p.cs - 1 };
  if (e.clientX - rc.left <= near && p.c > 0) return { table, boundary: p.c - 1 };
  return null;
}

function startColDrag(e, edge) {
  e.preventDefault();
  const table = edge.table;
  const holder = { node: table };
  const before = table.cloneNode(true);
  ensureColgroup(table);
  const cg = colgroupOf(table);
  if (!cg) return;
  const cols = [...cg.children];
  const w0 = cols.map((c) => parseFloat(c.style.width) || 0);
  const tw0 = w0.reduce((a, b) => a + b, 0);
  const z = state.zoom.word || 1, x0 = e.clientX, b = edge.boundary, MIN = 24;
  const last = b >= cols.length - 1;
  const maxTotal = pageContentPx();
  editor.classList.add('colresizing');
  const move = (ev) => {
    const dx = (ev.clientX - x0) / z;
    if (!last) {
      const d = Math.max(MIN - w0[b], Math.min(dx, w0[b + 1] - MIN));
      cols[b].style.width = `${Math.round((w0[b] + d) * 100) / 100}px`;
      cols[b + 1].style.width = `${Math.round((w0[b + 1] - d) * 100) / 100}px`;
    } else {
      const room = Math.max(0, maxTotal - tw0);
      cols[b].style.width = `${Math.round(Math.max(MIN, Math.min(w0[b] + dx, w0[b] + room)) * 100) / 100}px`;
    }
    table.style.width = `${Math.round([...cg.children].reduce((a, c) => a + (parseFloat(c.style.width) || 0), 0))}px`;
    updateImgBox();
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    editor.classList.remove('colresizing');
    if (table.outerHTML !== before.outerHTML) { pushTableHist(holder, before, table.cloneNode(true)); }
    scheduleGuides();
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
}

editor.addEventListener('mousemove', (e) => {
  if (cellDrag || e.buttons) return;
  editor.classList.toggle('colresize', !!colEdgeAt(e));
});
editor.addEventListener('mousedown', (e) => {
  if (e.button !== 0) return; // sağ tık: hücre seçimi korunur (bağlam menüsü kullanır)
  clearCellSel();
  const edge = colEdgeAt(e);
  if (edge) { startColDrag(e, edge); return; }
  const td = e.target.closest && e.target.closest('td, th');
  if (!td || !editor.contains(td)) return;
  cellDrag = { table: td.closest('table'), anchor: td, active: false };
  const move = (ev) => {
    if (!cellDrag) return;
    const el = document.elementFromPoint(ev.clientX, ev.clientY);
    const t2 = el && el.closest && el.closest('td, th');
    if (!t2 || t2.closest('table') !== cellDrag.table) return;
    if (!cellDrag.active && t2 === cellDrag.anchor) return;
    if (!cellDrag.active) {
      cellDrag.active = true;
      editor.classList.add('cselecting');
      const s = window.getSelection();
      s.removeAllRanges();
      const r = document.createRange(); r.selectNodeContents(cellDrag.anchor); r.collapse(true); s.addRange(r);
    }
    setCellSel(cellDrag.table, cellDrag.anchor, t2);
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    editor.classList.remove('cselecting');
    if (cellDrag && cellDrag.active) {
      const s = window.getSelection();
      const r = document.createRange(); r.selectNodeContents(cellDrag.anchor); r.collapse(true); s.removeAllRanges(); s.addRange(r);
      if (cellSel && cellSel.cells.length < 2) clearCellSel();
    }
    cellDrag = null;
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
});
editor.addEventListener('input', clearCellSel);

// Seçili hücreler varken Delete / Backspace içeriklerini temizler
editor.addEventListener('keydown', (e) => {
  if (!cellSel || (e.key !== 'Delete' && e.key !== 'Backspace') || e.ctrlKey || e.altKey) return;
  e.preventDefault();
  const sel = cellSel;
  tableEdit(sel.table, () => { sel.cells.forEach((td) => { td.innerHTML = EMPTY_CELL; }); });
});

// ---- Tablo menüsü ----
function wordTableItems(td) {
  const table = td.closest('table');
  const g = tableGrid(table);
  const p = g.cells.get(td) || { r: td.parentElement.rowIndex, c: td.cellIndex, rs: 1, cs: 1 };
  const sel = cellSel && cellSel.table === table && cellSel.cells.length > 1 ? cellSel : null;
  const targets = sel ? sel.cells.slice() : [td];
  const restyle = () => { if (table.dataset.style) applyWordTableStyle(table, table.dataset.style); else decorateForeignTable(table); };
  const E = (fn) => tableEdit(table, fn);
  const cellAt = (r, c) => { const t = table.rows[r] && tableGrid(table).grid[r][c]; return t || null; };
  const items = [
    { label: 'Üste satır ekle', action: () => { E(() => { tblInsertRow(table, p.r, p.r); restyle(); }); const n = cellAt(p.r, p.c); if (n) placeCaret(n); } },
    { label: 'Alta satır ekle', action: () => { E(() => { tblInsertRow(table, p.r + p.rs, p.r + p.rs - 1); restyle(); }); const n = cellAt(p.r + p.rs, p.c); if (n) placeCaret(n); } },
    { label: 'Sola sütun ekle', action: () => { E(() => { tblInsertCol(table, p.c, p.c); restyle(); }); const n = cellAt(p.r, p.c); if (n) placeCaret(n); } },
    { label: 'Sağa sütun ekle', action: () => { E(() => { tblInsertCol(table, p.c + p.cs, p.c + p.cs - 1); restyle(); }); const n = cellAt(p.r, p.c + p.cs); if (n) placeCaret(n); } },
    { sep: true },
    { label: 'Satırı sil', disabled: g.rows <= 1, action: () => { E(() => { tblDeleteRow(table, p.r); restyle(); }); const n = cellAt(Math.min(p.r, table.rows.length - 1), p.c) || table.querySelector('td, th'); if (n) placeCaret(n); } },
    { label: 'Sütunu sil', disabled: g.cols <= 1, action: () => { E(() => { tblDeleteCol(table, p.c); restyle(); }); const n = cellAt(p.r, Math.min(p.c, Math.max(0, tableGrid(table).cols - 1))) || table.querySelector('td, th'); if (n) placeCaret(n); } },
    { sep: true },
    { label: 'Hücreleri birleştir', hint: sel ? `${sel.cells.length} hücre` : 'önce fareyle hücreleri seçin', disabled: !sel, action: () => { let m = null; E(() => { m = tblMerge(table, sel.rect); restyle(); }); if (m) placeCaret(m); } },
    { label: 'Hücreyi böl', disabled: !(p.cs > 1 || p.rs > 1), action: () => { E(() => { tblSplit(table, td); restyle(); }); placeCaret(td); } },
    { sep: true },
  ];
  const va = td.style.verticalAlign;
  [['Üste', ''], ['Ortaya', 'middle'], ['Alta', 'bottom']].forEach(([lbl, v]) => {
    items.push({ label: `Dikey hizala: ${lbl}`, hint: (va || '') === v ? '✓' : '', action: () => E(() => { targets.forEach((c) => { c.style.verticalAlign = v; }); }) });
  });
  items.push({ sep: true });
  Object.entries(TABLE_STYLES).forEach(([k, st]) => {
    items.push({ label: `Stil: ${st.name}`, hint: table.dataset.style === k ? '✓' : '', action: () => E(() => applyWordTableStyle(table, k)) });
  });
  items.push({ label: table.dataset.header === '0' ? 'Başlık satırını aç' : 'Başlık satırını kapat', action: () => E(() => applyWordTableStyle(table, table.dataset.style || 'plain', table.dataset.header === '0')) });
  items.push({ sep: true });
  items.push({ label: 'Hücre rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    showPalette(rc.left, rc.bottom, (hex) => E(() => { targets.forEach((c) => { c.style.backgroundColor = hex || ''; }); }), { title: 'Hücre dolgu rengi', current: toHex(td.style.backgroundColor) });
  } });
  items.push({ label: 'Satır rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    const tr = td.parentElement;
    showPalette(rc.left, rc.bottom, (hex) => E(() => { [...tr.cells].forEach((c) => { c.style.backgroundColor = hex || ''; }); }), { title: 'Satır dolgu rengi' });
  } });
  items.push({ label: 'Hücre yazı rengi…', action: () => {
    const rc = td.getBoundingClientRect();
    showPalette(rc.left, rc.bottom, (hex) => E(() => { targets.forEach((c) => { c.style.color = hex || ''; }); }), { title: 'Hücre yazı rengi', noneLabel: 'Varsayılan' });
  } });
  items.push({ sep: true });
  items.push({ label: 'Tabloyu sil', action: () => {
    clearCellSel();
    const para = document.createElement('p'); para.innerHTML = '<br>';
    table.replaceWith(para);
    placeCaret(para);
    const keep = table;
    wordHistPush({ undoFn: () => { para.replaceWith(keep); }, redoFn: () => { keep.replaceWith(para); } });
  } });
  return items;
}

function openWordTableMenu(btn) {
  if (!needBody()) return;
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
  // preventDefault edilmez: ana süreç yerel bağlam bilgisini (yanlış yazılmış kelime + öneriler) gönderir, menü o gelince açılır
  if (!(cellSel && cellSel.cells.includes(td))) { clearCellSel(); placeCaretAtPoint(e); }
  const x = e.clientX, y = e.clientY;
  deferContextMenu((info) => ({ items: [...spellMenuItems(info), ...wordTableItems(td)], x, y }));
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

// Tabloda Tab ile hücreler arası geçiş (okuma sırası), son hücrede yeni satır
editor.addEventListener('keydown', (e) => {
  if (e.key !== 'Tab') return;
  const td = caretCell();
  if (!td) return;
  e.preventDefault();
  const table = td.closest('table');
  const all = [...table.rows].flatMap((tr) => [...tr.cells]);
  const i = all.indexOf(td);
  let next = all[i + (e.shiftKey ? -1 : 1)] || null;
  if (!next && !e.shiftKey) {
    tableEdit(table, () => {
      const g = tableGrid(table);
      tblInsertRow(table, g.rows, g.rows - 1);
      if (table.dataset.style) applyWordTableStyle(table, table.dataset.style);
    });
    next = table.rows[table.rows.length - 1].cells[0];
  }
  if (next) placeCaret(next, true);
});

// ===================== Word editörü: resim, bağlantı, sayfa sonu, aralık, biçim araçları =====================

// ---- Özel geri alma ----
// Tarayıcının yerel geri alma yığını yalnızca yazma / execCommand işlemlerini bilir. Öznitelik ve metin düğümü
// değiştiren işlemler (hizalama, aralık, girinti, resim boyutu, harf dönüşümü) burada tutulur. Yerel bir düzenleme
// (beforeinput) gelince bu yığın temizlenir; böylece sıralama her zaman tutarlı kalır.
const wordHist = { undo: [], redo: [] };
function wordHistClear() { wordHist.undo.length = 0; wordHist.redo.length = 0; }
wordEds.forEach((el) => el.addEventListener('beforeinput', wordHistClear));

function snapNodes(nodes) {
  return nodes.map((n) => (n.nodeType === Node.TEXT_NODE
    ? { n, t: n.data }
    : { n, a: Object.fromEntries([...n.attributes].map((x) => [x.name, x.value])) }));
}
function restoreSnap(snap) {
  snap.forEach((r) => {
    if ('t' in r) { r.n.data = r.t; return; }
    [...r.n.attributes].forEach((a) => { if (!(a.name in r.a)) r.n.removeAttribute(a.name); });
    Object.entries(r.a).forEach(([k, v]) => r.n.setAttribute(k, v));
  });
}
// nodes üzerinde fn() ile değişiklik yapar ve geri alınabilir olarak kaydeder
function wordEdit(nodes, fn) {
  const before = snapNodes(nodes);
  fn();
  wordHist.undo.push({ before, after: snapNodes(nodes) });
  if (wordHist.undo.length > 100) wordHist.undo.shift();
  wordHist.redo.length = 0;
  setDirty(true);
  updateImgBox();
}
// Özel işlem: { undoFn, redoFn } (tablo yapısı, sayfa düzeni, üstbilgi / altbilgi gibi öznitelikle anlatılamayan değişiklikler)
function wordHistPush(entry) {
  wordHist.undo.push(entry);
  if (wordHist.undo.length > 100) wordHist.undo.shift();
  wordHist.redo.length = 0;
  setDirty(true);
  updateImgBox();
}
function wordHistUndo() {
  const e = wordHist.undo.pop();
  if (!e) return false;
  if (e.undoFn) e.undoFn(); else restoreSnap(e.before);
  wordHist.redo.push(e);
  setDirty(true); updateImgBox(); scheduleGuides();
  return true;
}
function wordHistRedo() {
  const e = wordHist.redo.pop();
  if (!e) return false;
  if (e.redoFn) e.redoFn(); else restoreSnap(e.after);
  wordHist.undo.push(e);
  setDirty(true); updateImgBox(); scheduleGuides();
  return true;
}

function needWord() {
  if (state.mode === 'word') return true;
  showStatus('Bu komut için önce bir Word belgesi açın', 3000);
  return false;
}
// Tablo, resim, bağlantı, sayfa sonu ve çizgi yalnızca gövdede (üstbilgi / altbilgide değil)
function needBody() {
  if (!needWord()) return false;
  if (activeEd() !== editor) { showStatus('Bu komut üstbilgi / altbilgide kullanılamaz', 3000); return false; }
  return true;
}

// ---- Seçim yardımcıları ----
function saveWordRange() {
  const s = window.getSelection();
  return s.rangeCount && editor.contains(s.getRangeAt(0).commonAncestorContainer) ? s.getRangeAt(0).cloneRange() : null;
}
function restoreWordRange(r) {
  editor.focus();
  const s = window.getSelection();
  if (r) { s.removeAllRanges(); s.addRange(r); return; }
  if (!s.rangeCount || !editor.contains(s.anchorNode)) {
    const range = document.createRange();
    range.selectNodeContents(editor);
    range.collapse(false);
    s.removeAllRanges(); s.addRange(range);
  }
}

// En üst düzey (editörün doğrudan çocuğu) bloğu
function topBlock(el) {
  let n = el;
  while (n && n.parentElement !== editor) n = n.parentElement;
  return n;
}

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(fr.result);
    fr.onerror = () => reject(fr.error);
    fr.readAsDataURL(file);
  });
}
function loadImage(src) {
  return new Promise((resolve, reject) => {
    const im = new Image();
    im.onload = () => resolve(im);
    im.onerror = () => reject(new Error('Resim okunamadı'));
    im.src = src;
  });
}

// ---- Resim ----

// İmlecin bulunduğu kapsayıcıda resmin sığacağı en büyük genişlik (px)
function imageMaxWidth() {
  const cell = caretCell();
  if (cell) return Math.max(48, cell.clientWidth - 18);
  return pageContentPx();
}

// dataURL'yi (gerekirse küçültüp / PNG'ye çevirip) imlecin olduğu yere ekler
async function insertImageData(dataUrl) {
  if (!IMG_SRC_RE.test(dataUrl)) { showStatus('Desteklenmeyen resim biçimi (png, jpg, gif, bmp, webp)', 4000); return false; }
  let im;
  try { im = await loadImage(dataUrl); } catch (_) { showStatus('Resim açılamadı', 3000); return false; }
  let url = dataUrl;
  const mime = (dataUrl.match(/^data:(image\/[a-z]+)/i) || [])[1].toLowerCase();
  let w = im.naturalWidth, h = im.naturalHeight;
  if (!w || !h) { showStatus('Resim açılamadı', 3000); return false; }
  // Word webp'yi bilmez => PNG'ye çevir; çok büyük resimleri 1600 px genişliğe indir (IPC / dosya boyutu)
  const big = w > 1600 && dataUrl.length > 1.5e6;
  if (mime === 'image/webp' || big) {
    const k0 = big ? 1600 / w : 1;
    const c = document.createElement('canvas');
    c.width = Math.round(w * k0); c.height = Math.round(h * k0);
    c.getContext('2d').drawImage(im, 0, 0, c.width, c.height);
    url = c.toDataURL(mime === 'image/jpeg' ? 'image/jpeg' : 'image/png', 0.9);
    w = c.width; h = c.height;
  }
  const k = Math.min(1, imageMaxWidth() / w);
  const dw = Math.max(8, Math.round(w * k)), dh = Math.max(8, Math.round(h * k));
  editor.focus();
  document.execCommand('insertHTML', false, `<img data-new="1" src="${url}" style="width:${dw}px;height:${dh}px">`);
  const img = editor.querySelector('img[data-new]');
  if (img) {
    img.removeAttribute('data-new');
    selectNode(img);
  }
  setDirty(true);
  return true;
}

function selectNode(node) {
  const range = document.createRange();
  range.selectNode(node);
  const s = window.getSelection();
  s.removeAllRanges(); s.addRange(range);
  updateImgBox();
}

function pickImageWeb() {
  return new Promise((resolve) => {
    const inp = document.createElement('input');
    inp.type = 'file'; inp.accept = 'image/png,image/jpeg,image/gif,image/bmp,image/webp';
    inp.onchange = async () => { const f = inp.files[0]; resolve(f ? { data: await readFileAsDataUrl(f) } : null); };
    inp.addEventListener('cancel', () => resolve(null));
    inp.click();
  });
}

async function pickAndInsertImage() {
  if (!needBody()) return;
  const saved = saveWordRange();
  const res = window.api ? await bridge.pickImage() : await pickImageWeb();
  if (!res) { restoreWordRange(saved); return; }
  if (res.error) { showStatus(res.error, 4000); restoreWordRange(saved); return; }
  restoreWordRange(saved);
  await insertImageData(res.data);
}

async function insertImageFiles(files) {
  for (const f of files) {
    if (!/^image\/(png|jpe?g|gif|bmp|webp)$/i.test(f.type)) { showStatus('Desteklenmeyen resim biçimi (png, jpg, gif, bmp, webp)', 4000); continue; }
    if (f.size > 12 * 1024 * 1024) { showStatus('Resim çok büyük (en çok 12 MB)', 4000); continue; }
    await insertImageData(await readFileAsDataUrl(f));
  }
}

// Seçili resim: seçim tam olarak bir <img> düğümüyse
function selectedImage() {
  const s = window.getSelection();
  if (!s.rangeCount) return null;
  const r = s.getRangeAt(0);
  if (r.startContainer !== r.endContainer || r.endOffset - r.startOffset !== 1) return null;
  const n = r.startContainer.childNodes[r.startOffset];
  return n && n.nodeName === 'IMG' && editor.contains(n) ? n : null;
}

const imgBox = document.createElement('div');
imgBox.id = 'imgBox';
imgBox.className = 'hidden';
['nw', 'ne', 'sw', 'se'].forEach((h) => { const i = document.createElement('i'); i.dataset.h = h; imgBox.appendChild(i); });
document.body.appendChild(imgBox);
let selImg = null;

function updateImgBox() {
  selImg = state.mode === 'word' ? selectedImage() : null;
  if (!selImg) { imgBox.classList.add('hidden'); return; }
  const rc = selImg.getBoundingClientRect();
  imgBox.style.left = `${rc.left}px`; imgBox.style.top = `${rc.top}px`;
  imgBox.style.width = `${rc.width}px`; imgBox.style.height = `${rc.height}px`;
  imgBox.classList.remove('hidden');
}
document.addEventListener('selectionchange', updateImgBox);
window.addEventListener('resize', updateImgBox);
document.querySelector('#word .page-wrap').addEventListener('scroll', updateImgBox);

// Köşe tutamaçlarıyla en-boy oranı korunarak boyutlandırma
imgBox.addEventListener('mousedown', (e) => {
  const h = e.target.dataset && e.target.dataset.h;
  if (!h || !selImg) return;
  e.preventDefault();
  const img = selImg;
  const before = snapNodes([img]);
  const w0 = px(img.style.width) || img.offsetWidth, h0 = px(img.style.height) || img.offsetHeight;
  const ratio = w0 / h0;
  const scale = img.getBoundingClientRect().width / w0 || 1; // görsel px / mantıksal px (yakınlaştırma)
  const sign = h === 'ne' || h === 'se' ? 1 : -1;
  const x0 = e.clientX;
  const maxW = imageMaxWidth();
  const move = (ev) => {
    const w = Math.round(Math.max(16, Math.min(maxW, w0 + (sign * (ev.clientX - x0)) / scale)));
    img.style.width = `${w}px`; img.style.height = `${Math.round(w / ratio)}px`;
    updateImgBox();
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    const after = snapNodes([img]);
    if (JSON.stringify(after[0].a) !== JSON.stringify(before[0].a)) {
      wordHist.undo.push({ before, after });
      wordHist.redo.length = 0;
      setDirty(true);
    }
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
});

function imageBlock(img) {
  let b = img.closest('p, h1, h2, h3, li, td, th');
  if (!b || !editor.contains(b)) {
    // kök düzeyde kalmış resim: paragrafa sar
    b = document.createElement('p');
    img.before(b); b.appendChild(img);
    selectNode(img);
  }
  return b;
}
function imageAlign(img, align) {
  const b = imageBlock(img);
  wordEdit([b], () => { b.style.textAlign = align === 'left' ? '' : align; });
}
function imageOriginal(img) {
  const k = Math.min(1, imageMaxWidth() / img.naturalWidth);
  wordEdit([img], () => {
    img.style.width = `${Math.round(img.naturalWidth * k)}px`;
    img.style.height = `${Math.round(img.naturalHeight * k)}px`;
  });
  if (k < 1) showStatus('Resim sayfa genişliğine sığacak biçimde küçültüldü', 3000);
}
function imageMenuItems(img) {
  return [
    { label: 'Sola hizala', action: () => imageAlign(img, 'left') },
    { label: 'Ortaya hizala', action: () => imageAlign(img, 'center') },
    { label: 'Sağa hizala', action: () => imageAlign(img, 'right') },
    { sep: true },
    { label: 'Özgün boyut', hint: `${img.naturalWidth} × ${img.naturalHeight}`, action: () => imageOriginal(img) },
    { sep: true },
    { label: 'Resmi sil', action: () => { selectNode(img); editor.focus(); document.execCommand('delete'); setDirty(true); } },
  ];
}

// ---- Bağlantı ----
const linkDlg = $('#linkDlg');

function normalizeUrl(raw) {
  let u = String(raw || '').trim();
  if (!u) return null;
  if (/^[^\s@/:]+@[^\s@/:]+\.[^\s@/:]+$/.test(u)) u = 'mailto:' + u;
  else if (!/^[a-z][a-z0-9+.-]*:/i.test(u)) u = 'https://' + u; // şemasız adres (www. dahil)
  return safeHref(u);
}

function currentLink() {
  const el = selectionElement();
  return el ? el.closest('a') : null;
}

function openLinkDialog() {
  if (!needBody()) return;
  editor.focus();
  const saved = saveWordRange();
  if (!saved) { showStatus('Önce belgede bir yere tıklayın', 3000); return; }
  const a = currentLink();
  const selText = saved.collapsed ? '' : saved.toString();
  const textIn = $('#linkText'), urlIn = $('#linkUrl');
  textIn.value = a ? a.textContent : selText;
  textIn.readOnly = !a && !!selText; // metin seçiliyken seçili metin bağlantı olur
  urlIn.value = a ? a.getAttribute('href') || '' : '';
  $('#linkRemove').classList.toggle('hidden', !a);
  const onClose = () => {
    linkDlg.removeEventListener('close', onClose);
    const rv = linkDlg.returnValue;
    restoreWordRange(saved);
    if (rv === 'remove' && a) {
      const r = document.createRange();
      r.selectNodeContents(a);
      const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
      document.execCommand('unlink');
      setDirty(true);
      return;
    }
    if (rv !== 'ok') return;
    const href = normalizeUrl(urlIn.value);
    if (!href) { showStatus('Geçerli bir adres girin (http, https veya e-posta)', 4000); return; }
    const text = textIn.value;
    if (a) {
      const kids = [...a.childNodes];
      const single = kids.length === 1 && kids[0].nodeType === Node.TEXT_NODE;
      const changedText = !!text && text !== a.textContent;
      const nodes = [a];
      if (changedText && single) nodes.push(kids[0]);
      wordEdit(nodes, () => {
        a.setAttribute('href', href);
        if (changedText) { if (single) kids[0].data = text; else a.textContent = text; }
      });
    } else if (!saved.collapsed) {
      document.execCommand('createLink', false, href);
      setDirty(true);
    } else {
      document.execCommand('insertHTML', false, `<a data-new="1" href="${escapeHtml(href)}">${escapeHtml(text || urlIn.value.trim())}</a>`);
      const na = editor.querySelector('a[data-new]');
      if (na) {
        na.removeAttribute('data-new');
        const r = document.createRange();
        r.setStartAfter(na); r.collapse(true);
        const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
      }
      setDirty(true);
    }
  };
  linkDlg.addEventListener('close', onClose);
  linkDlg.returnValue = '';
  linkDlg.showModal();
  (textIn.readOnly || textIn.value ? urlIn : textIn).focus();
}

// Ctrl + tık bağlantıyı varsayılan tarayıcıda açar; düz tık yalnızca imleci koyar
editor.addEventListener('click', (e) => {
  const a = e.target.closest && e.target.closest('a');
  if (a && editor.contains(a)) {
    e.preventDefault();
    if (e.ctrlKey || e.metaKey) {
      const href = safeHref(a.getAttribute('href'));
      if (href) bridge.openExternal(href);
    } else showStatus('Bağlantıyı açmak için Ctrl+tıklayın', 1500);
    return;
  }
  const rule = e.target.closest && e.target.closest('.pgbrk, hr');
  if (rule && editor.contains(rule)) selectNode(rule);
  else if (e.target.tagName === 'IMG') selectNode(e.target);
});

// ---- Sayfa sonu ve yatay çizgi ----
function insertRule(html, what) {
  if (!needBody()) return;
  editor.focus();
  if (!selectionElement()) restoreWordRange(null);
  const cur = selectionElement();
  const host = cur && (cur.closest('td, th') ? cur.closest('table') : cur.closest('li') ? cur.closest('ul, ol') : null);
  if (host) {
    // Tablo / liste içine bölünemez: kapsayıcının hemen ardına ekle
    const p = document.createElement('p');
    p.innerHTML = '<br>';
    topBlock(host).after(p);
    placeCaret(p);
    showStatus(`${what} tablonun / listenin ardına eklendi`, 3000);
  }
  document.execCommand('insertHTML', false, html);
  setDirty(true);
}
const insertPageBreak = () => insertRule(PGBRK_HTML + '<p><br></p>', 'Sayfa sonu');
const insertHr = () => insertRule('<hr><p><br></p>', 'Yatay çizgi');

const isRule = (el) => !!el && (el.tagName === 'HR' || el.classList.contains('pgbrk'));

editor.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey) { e.preventDefault(); insertPageBreak(); return; }
  if ((e.key !== 'Backspace' && e.key !== 'Delete') || e.ctrlKey || e.altKey || e.metaKey) return;
  const s = window.getSelection();
  if (!s.rangeCount) return;
  const r = s.getRangeAt(0);
  // Seçili sayfa sonu / çizgi
  if (!r.collapsed) {
    const n = r.startContainer === r.endContainer && r.endOffset - r.startOffset === 1 ? r.startContainer.childNodes[r.startOffset] : null;
    if (isRule(n)) { e.preventDefault(); document.execCommand('delete'); setDirty(true); }
    return;
  }
  const blk = selectionElement() && selectionElement().closest('p, h1, h2, h3, li');
  if (!blk) return;
  const probe = document.createRange();
  if (e.key === 'Backspace') {
    const prev = blk.previousElementSibling;
    if (!isRule(prev)) return;
    probe.selectNodeContents(blk); probe.setEnd(r.startContainer, r.startOffset);
    if (probe.toString() !== '' || probe.cloneContents().querySelector('img')) return;
    e.preventDefault();
    selectNode(prev);
    document.execCommand('delete');
  } else {
    const next = blk.nextElementSibling;
    if (!isRule(next)) return;
    probe.selectNodeContents(blk); probe.setStart(r.endContainer, r.endOffset);
    if (probe.toString() !== '' || probe.cloneContents().querySelector('img')) return;
    e.preventDefault();
    selectNode(next);
    document.execCommand('delete');
  }
  setDirty(true);
});

// ---- Yapıştırma / bırakma ----
// Pano resmi => resim; bağlantı ya da gömülü resim içeren HTML => süzülmüş biçimde; aksi halde düz metin.
// Uzak (http) resimler gömülmez.
function pasteHtmlToSafe(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  let remote = 0;
  const BLOCK = /^(p|div|li|h[1-6]|tr|blockquote|pre|ul|ol|table|section|article|header|footer)$/;
  function walk(node) {
    let out = '';
    node.childNodes.forEach((ch) => {
      if (ch.nodeType === Node.TEXT_NODE) { out += escapeHtml(ch.textContent.replace(/\s+/g, ' ')); return; }
      if (ch.nodeType !== Node.ELEMENT_NODE) return;
      const tag = ch.tagName.toLowerCase();
      if (/^(script|style|head|title|meta|link|svg|iframe|object)$/.test(tag)) return;
      if (tag === 'br') { out += '<br>'; return; }
      if (tag === 'img') {
        const src = ch.getAttribute('src') || '';
        if (IMG_SRC_RE.test(src)) out += `<img src="${src}">`; else remote++;
        return;
      }
      const inner = walk(ch);
      if (tag === 'a') { const h = safeHref(ch.getAttribute('href')); out += h ? `<a href="${escapeHtml(h)}">${inner}</a>` : inner; }
      else if (tag === 'b' || tag === 'strong') out += `<b>${inner}</b>`;
      else if (tag === 'i' || tag === 'em') out += `<i>${inner}</i>`;
      else if (tag === 'u') out += `<u>${inner}</u>`;
      else if (tag === 's' || tag === 'strike' || tag === 'del') out += `<s>${inner}</s>`;
      else if (tag === 'sup' || tag === 'sub') out += `<${tag}>${inner}</${tag}>`;
      else if (tag === 'td' || tag === 'th') out += inner + ' ';
      else if (BLOCK.test(tag)) out += inner.trim() ? `<p>${inner.trim()}</p>` : '';
      else out += inner;
    });
    return out;
  }
  return { html: walk(doc.body), remote };
}

editor.addEventListener('paste', async (e) => {
  e.preventDefault();
  const cd = e.clipboardData || window.clipboardData;
  const imgs = [...(cd.items || [])].filter((i) => i.kind === 'file' && /^image\//.test(i.type)).map((i) => i.getAsFile()).filter(Boolean);
  if (imgs.length) { await insertImageFiles(imgs); return; }
  const html = cd.getData('text/html');
  if (html && /<a\b[^>]*\bhref|<img\b/i.test(html)) {
    const { html: safe, remote } = pasteHtmlToSafe(html);
    if (safe.replace(/<[^>]*>/g, '').trim() || /<img/.test(safe)) {
      document.execCommand('insertHTML', false, safe);
      if (remote) showStatus(`${remote} uzak resim yapıştırılmadı (yalnızca gömülü resimler alınır)`, 4000);
      return;
    }
  }
  document.execCommand('insertText', false, cd.getData('text/plain'));
});

editor.addEventListener('dragover', (e) => {
  if ([...(e.dataTransfer.items || [])].some((i) => i.kind === 'file' && /^image\//.test(i.type))) e.preventDefault();
});
editor.addEventListener('drop', async (e) => {
  const files = [...(e.dataTransfer.files || [])].filter((f) => /^image\//.test(f.type));
  if (!files.length) return;
  e.preventDefault();
  const pos = document.caretPositionFromPoint ? document.caretPositionFromPoint(e.clientX, e.clientY) : null;
  if (pos && editor.contains(pos.offsetNode)) {
    const r = document.createRange();
    r.setStart(pos.offsetNode, pos.offset); r.collapse(true);
    const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
  }
  await insertImageFiles(files);
});

editor.addEventListener('contextmenu', (e) => {
  if (e.target.tagName !== 'IMG') return;
  e.preventDefault();
  selectNode(e.target);
  showMenu(imageMenuItems(e.target), e.clientX, e.clientY);
});

// ---- Satır aralığı, paragraf boşluğu, girinti ----
const BLOCK_SEL = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, div, td, th';

// Seçimin (ya da imlecin) kapsadığı paragraflar (tablo hücrelerindeki <p> paragrafları dahil; çıplak hücre metni hariç)
function selectedBlocks() {
  const s = window.getSelection();
  if (!s.rangeCount) return [];
  const range = s.getRangeAt(0);
  if (!editor.contains(range.commonAncestorContainer)) return [];
  const leaves = [...editor.querySelectorAll(BLOCK_SEL)].filter((el) => !el.classList.contains('pgbrk') && !el.matches('td, th') && !el.querySelector(BLOCK_SEL));
  if (range.collapsed) {
    const n = range.startContainer.nodeType === Node.TEXT_NODE ? range.startContainer.parentElement : range.startContainer;
    const own = n && n.closest(BLOCK_SEL);
    return own && leaves.includes(own) ? [own] : [];
  }
  return leaves.filter((el) => {
    if (!range.intersectsNode(el)) return false;
    const probe = document.createRange();
    if (el.contains(range.endContainer)) { // seçim bu bloğun en başında bitiyorsa dışarıda say
      probe.selectNodeContents(el); probe.setEnd(range.endContainer, range.endOffset);
      if (probe.toString() === '' && !probe.cloneContents().querySelector('img')) return false;
    }
    if (el.contains(range.startContainer)) { // en sonunda başlıyorsa dışarıda say
      probe.selectNodeContents(el); probe.setStart(range.startContainer, range.startOffset);
      if (probe.toString() === '' && !probe.cloneContents().querySelector('img')) return false;
    }
    return true;
  });
}

function applyPara(mut) {
  const blks = selectedBlocks();
  if (!blks.length) { showStatus('Önce bir paragrafa tıklayın (tablo hücrelerinde desteklenmez)', 3000); return; }
  editor.focus();
  wordEdit(blks, () => blks.forEach(mut));
}

const trNum = (v) => String(v).replace('.', ',');

function openSpacingMenu(btn) {
  const rc = btn.getBoundingClientRect();
  const b = selectedBlocks()[0];
  const st = b ? b.style : null;
  const line = st && /^[\d.]+$/.test(st.lineHeight) ? parseFloat(st.lineHeight) : null;
  const before = st ? ptOf(st.marginTop) : null, after = st ? ptOf(st.marginBottom) : null;
  const first = st ? ptOf(st.textIndent) : null;
  const items = [1, 1.15, 1.5, 2].map((v) => ({
    label: `Satır aralığı: ${trNum(v === 1.15 ? '1.15' : v.toFixed(1))}`,
    hint: line === v ? '✓' : '',
    action: () => applyPara((el) => { el.style.lineHeight = String(v); delete el.dataset.lr; }),
  }));
  items.push({ sep: true });
  items.push(before > 0
    ? { label: 'Paragraftan önceki boşluğu kaldır', action: () => applyPara((el) => { el.style.marginTop = '0pt'; }) }
    : { label: 'Paragraftan önce boşluk ekle (12 pt)', action: () => applyPara((el) => { el.style.marginTop = '12pt'; }) });
  items.push(after > 0
    ? { label: 'Paragraftan sonraki boşluğu kaldır', action: () => applyPara((el) => { el.style.marginBottom = '0pt'; }) }
    : { label: 'Paragraftan sonra boşluk ekle (8 pt)', action: () => applyPara((el) => { el.style.marginBottom = '8pt'; }) });
  items.push({ sep: true });
  items.push(first > 0
    ? { label: 'İlk satır girintisini kaldır', action: () => applyPara((el) => { el.style.textIndent = ''; }) }
    : { label: 'İlk satır girintisi ekle (1,27 cm)', action: () => applyPara((el) => { el.style.textIndent = '36pt'; }) });
  items.push({ sep: true });
  items.push({ label: 'Aralık ve girintiyi varsayılana döndür', action: () => applyPara((el) => {
    ['lineHeight', 'marginTop', 'marginBottom', 'marginLeft', 'textIndent'].forEach((k) => { el.style[k] = ''; });
    delete el.dataset.lr;
  }) });
  showMenu(items, rc.left, rc.bottom + 2, 'spacing');
}

// Girinti: paragraf (liste maddesi dahil) sol girintisi 36 pt (1,27 cm) adımlarla
function changeIndent(dir) {
  applyPara((el) => {
    const cur = ptOf(el.style.marginLeft) || 0;
    const v = Math.max(0, Math.round((cur + dir * 36) * 10) / 10);
    el.style.marginLeft = v ? `${v}pt` : '';
  });
}

// ---- Büyük / küçük harf (tr-TR) ----
const TR = 'tr-TR';
const CASE_FNS = {
  upper: (t) => t.toLocaleUpperCase(TR),
  lower: (t) => t.toLocaleLowerCase(TR),
  title: (t) => t.replace(/[\p{L}\p{N}]+(?:['’][\p{L}\p{N}]+)*/gu, (w) => w.charAt(0).toLocaleUpperCase(TR) + w.slice(1).toLocaleLowerCase(TR)),
  sentence: (t) => t.toLocaleLowerCase(TR).replace(/(^|[.!?…]\s+|\n)(\p{L})/gu, (_m, a, c) => a + c.toLocaleUpperCase(TR)),
};

function changeCase(kind) {
  const s = window.getSelection();
  if (!s.rangeCount || s.isCollapsed) { showStatus('Önce metni seçin'); return; }
  const range = s.getRangeAt(0);
  const ed = activeEd();
  if (!ed.contains(range.commonAncestorContainer)) return;
  const sc = range.startContainer, so = range.startOffset, ec = range.endContainer, eo = range.endOffset;
  const segs = [];
  const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const n = walker.currentNode;
    if (!range.intersectsNode(n) || (n.parentElement && n.parentElement.closest('[data-fld]'))) continue;
    const from = n === sc ? so : 0, to = n === ec ? eo : n.length;
    if (to > from) segs.push({ n, from, to });
  }
  if (!segs.length) return;
  const f = CASE_FNS[kind];
  const olds = segs.map((g) => g.n.data.slice(g.from, g.to));
  const joined = olds.join('');
  const whole = f(joined);
  let news;
  if (whole.length === joined.length) { let p = 0; news = olds.map((o) => { const x = whole.slice(p, p + o.length); p += o.length; return x; }); }
  else news = olds.map(f);
  ed.focus();
  wordEdit(segs.map((g) => g.n), () => {
    segs.forEach((g, i) => { g.n.data = g.n.data.slice(0, g.from) + news[i] + g.n.data.slice(g.to); });
  });
  const r = document.createRange();
  r.setStart(sc, so); r.setEnd(ec, eo);
  s.removeAllRanges(); s.addRange(r);
}

function openCaseMenu(btn) {
  const rc = btn.getBoundingClientRect();
  showMenu([
    { label: 'BÜYÜK HARF', action: () => changeCase('upper') },
    { label: 'küçük harf', action: () => changeCase('lower') },
    { label: 'Her Sözcüğün Baş Harfi Büyük', action: () => changeCase('title') },
    { label: 'Cümle düzeni (İlk harf büyük)', action: () => changeCase('sentence') },
  ], rc.left, rc.bottom + 2, 'case');
}

// ---- Biçimi temizle / biçim boyacısı ----
function clearFormat() {
  const ed = activeEd();
  ed.focus();
  const s = window.getSelection();
  if (!s.rangeCount || s.isCollapsed) { showStatus('Önce metni seçin'); return; }
  document.execCommand('removeFormat');
  // removeFormat satır içi span stillerini (yazı boyutu, ince, renk...) tam silmeyebilir: kalanları temizle
  const range = s.getRangeAt(0);
  ed.querySelectorAll('span[style]').forEach((sp) => {
    if (!range.intersectsNode(sp)) return;
    ['fontSize', 'fontWeight', 'fontFamily', 'color', 'backgroundColor', 'fontStyle', 'textDecoration', 'verticalAlign'].forEach((k) => { sp.style[k] = ''; });
    if (!sp.getAttribute('style')) sp.removeAttribute('style');
    if (!sp.attributes.length) sp.replaceWith(...sp.childNodes);
  });
  setDirty(true);
  refreshToolbar();
}

const painter = { fmt: null };
function captureFormat(el) {
  const cs = getComputedStyle(el);
  const inLink = !!el.closest('a');
  let bg = null, p = el;
  while (p && p !== editor) { bg = toHex(p.style.backgroundColor); if (bg) break; p = p.parentElement; }
  return {
    bold: Number(cs.fontWeight) >= 600,
    light: Number(cs.fontWeight) <= 300,
    italic: cs.fontStyle === 'italic',
    underline: !!el.closest('u') || (!inLink && /underline/.test(cs.textDecorationLine)),
    strike: !!el.closest('s, strike, del') || /line-through/.test(cs.textDecorationLine),
    sup: !!el.closest('sup'), sub: !!el.closest('sub'),
    font: firstFamily(cs.fontFamily),
    size: Math.round(parseFloat(cs.fontSize) * 0.75),
    color: inLink ? null : toHex(cs.color),
    fill: bg,
  };
}
function setPainterUi(on) {
  document.querySelectorAll('[data-wact="painter"]').forEach((b) => b.classList.toggle('active', on));
  editor.classList.toggle('painting', on);
}
function cancelPainter() { painter.fmt = null; setPainterUi(false); }
function togglePainter() {
  if (painter.fmt) { cancelPainter(); showStatus('Biçim boyacısı kapatıldı'); return; }
  const el = selectionElement();
  if (!el) { showStatus('Önce biçimi alınacak metne tıklayın'); return; }
  painter.fmt = captureFormat(el);
  setPainterUi(true);
  showStatus('Biçim alındı: uygulanacak metni seçin (Esc: iptal)', 4000);
}
function applyPainter() {
  const f = painter.fmt;
  if (!f) return;
  cancelPainter();
  editor.focus();
  document.execCommand('removeFormat');
  document.execCommand('styleWithCSS', false, false);
  const want = { bold: f.bold, italic: f.italic, underline: f.underline, strikeThrough: f.strike, superscript: f.sup, subscript: f.sub };
  Object.entries(want).forEach(([cmd, on]) => { let cur = false; try { cur = document.queryCommandState(cmd); } catch (_) { /* yoksay */ } if (on !== cur) document.execCommand(cmd); });
  document.execCommand('styleWithCSS', false, true);
  if (f.font && f.font.toLowerCase() !== DEFAULT_FONT.toLowerCase()) document.execCommand('fontName', false, f.font);
  if (f.color && f.color !== '#222222' && f.color !== '#000000') document.execCommand('foreColor', false, f.color);
  if (f.fill) document.execCommand('hiliteColor', false, f.fill);
  const span = {};
  if (f.size && f.size !== DEFAULT_SIZE) span.fontSize = `${f.size}pt`;
  if (f.light && !f.bold) span.fontWeight = '300';
  if (Object.keys(span).length) wordApplySpan(span);
  setDirty(true);
  refreshToolbar();
  showStatus('Biçim uygulandı');
}
editor.addEventListener('mouseup', () => {
  if (!painter.fmt) return;
  setTimeout(() => {
    const s = window.getSelection();
    if (s.rangeCount && !s.isCollapsed && editor.contains(s.anchorNode)) applyPainter();
  }, 0);
});

// ===================== Word editörü: sayfa düzeni, üstbilgi / altbilgi =====================

// Belgeyi (açma / yeni) editöre yükler: { html, page, header, footer }
function loadWordDoc(d) {
  wordHistClear();
  clearCellSel();
  cancelPainter();
  state.page = normPage(d.page);
  editor.innerHTML = d.html || '<p><br></p>';
  sanitizeWordDom(editor);
  editor.querySelectorAll('table').forEach((t) => { if (!t.classList.contains('wtbl')) decorateForeignTable(t); });
  setHf(wHeader, d.header);
  setHf(wFooter, d.footer);
  curEd = editor;
  wstat.dirty = true;
}

const PAPERS = { A3: [16838, 23811], A4: [11906, 16838], A5: [8392, 11906], Letter: [12240, 15840], Legal: [12240, 20160] };
const MARGIN_PRESETS = [
  { key: 'normal', name: 'Normal', hint: '2,5 cm', v: { mt: 1417, mr: 1417, mb: 1417, ml: 1417 } },
  { key: 'dar', name: 'Dar', hint: '1,27 cm', v: { mt: 720, mr: 720, mb: 720, ml: 720 } },
  { key: 'genis', name: 'Geniş', hint: 'üst/alt 2,54 · yan 5,08 cm', v: { mt: 1440, mr: 2880, mb: 1440, ml: 2880 } },
];
const twCm = (tw) => String(Math.round((tw * 2.54 / 1440) * 100) / 100).replace('.', ',');
const cmTw = (cm) => Math.round((Number(String(cm).replace(',', '.')) * 1440) / 2.54);

function paperName(pg) {
  const a = Math.min(pg.w, pg.h), b = Math.max(pg.w, pg.h);
  const hit = Object.entries(PAPERS).find(([, [pw, ph]]) => Math.abs(pw - a) <= 30 && Math.abs(ph - b) <= 30);
  return hit ? hit[0] : `${twCm(a)}×${twCm(b)} cm`;
}
const marginsOf = (pg) => ({ mt: pg.mt, mr: pg.mr, mb: pg.mb, ml: pg.ml });
function marginPresetOf(pg) {
  const hit = MARGIN_PRESETS.find((m) => ['mt', 'mr', 'mb', 'ml'].every((k) => Math.abs(m.v[k] - pg[k]) <= 3));
  return hit ? hit.key : 'ozel';
}

// Sayfa düzenini ekrana yansıt (CSS değişkenleri) ve şerit etiketlerini güncelle
function applyPage() {
  const pg = state.page;
  const st = pageSheet.style;
  st.setProperty('--pg-w', `${pg.w / 15}px`);
  st.setProperty('--pg-h', `${pg.h / 15}px`);
  st.setProperty('--pg-mt', `${pg.mt / 15}px`);
  st.setProperty('--pg-mr', `${pg.mr / 15}px`);
  st.setProperty('--pg-mb', `${pg.mb / 15}px`);
  st.setProperty('--pg-ml', `${pg.ml / 15}px`);
  const land = pg.w > pg.h;
  const b1 = $('[data-wmenu="paper"]'), b2 = $('[data-wmenu="orient"]'), b3 = $('[data-wmenu="margins"]');
  if (b1) b1.textContent = `📄 Kâğıt: ${paperName(pg)} ▾`;
  if (b2) b2.textContent = `↻ Yön: ${land ? 'Yatay' : 'Dikey'} ▾`;
  if (b3) { const k = marginPresetOf(pg); b3.textContent = `▭ Kenar boşlukları: ${k === 'ozel' ? 'Özel' : MARGIN_PRESETS.find((m) => m.key === k).name} ▾`; }
  updateImgBox();
  scheduleGuides();
}

// Sayfa düzenini değiştir (geri alınabilir)
function setPage(patch) {
  const prev = { ...state.page };
  const next = normPage({ ...prev, ...patch });
  if (['w', 'h', 'mt', 'mr', 'mb', 'ml'].every((k) => prev[k] === next[k])) return;
  state.page = next;
  applyPage();
  wordHistPush({
    undoFn: () => { state.page = { ...prev }; applyPage(); },
    redoFn: () => { state.page = { ...next }; applyPage(); },
  });
}

const marginDlg = $('#marginDlg');
function openMarginDialog() {
  const pg = state.page;
  $('#mgTop').value = twCm(pg.mt); $('#mgBottom').value = twCm(pg.mb);
  $('#mgLeft').value = twCm(pg.ml); $('#mgRight').value = twCm(pg.mr);
  const onClose = () => {
    marginDlg.removeEventListener('close', onClose);
    if (marginDlg.returnValue !== 'ok') return;
    if (['#mgTop', '#mgBottom', '#mgLeft', '#mgRight'].some((id) => $(id).value.trim() === '')) { showStatus('Geçerli bir ölçü girin (cm)', 3000); return; }
    const v = { mt: cmTw($('#mgTop').value), mb: cmTw($('#mgBottom').value), ml: cmTw($('#mgLeft').value), mr: cmTw($('#mgRight').value) };
    if (!Object.values(v).every((x) => Number.isFinite(x) && x >= 0)) { showStatus('Geçerli bir ölçü girin (cm)', 3000); return; }
    const probe = normPage({ ...state.page, ...v });
    if (probe.mt !== v.mt || probe.mb !== v.mb || probe.ml !== v.ml || probe.mr !== v.mr) { showStatus('Kenar boşlukları sayfaya sığmıyor (içerik alanı en az 1 cm olmalı)', 4000); return; }
    setPage(v);
  };
  marginDlg.addEventListener('close', onClose);
  marginDlg.returnValue = '';
  marginDlg.showModal();
  $('#mgTop').select();
}

function openPaperMenu(btn) {
  if (!needWord()) return;
  const rc = btn.getBoundingClientRect();
  const pg = state.page, land = pg.w > pg.h, cur = paperName(pg);
  const items = Object.entries(PAPERS).map(([k, [a, b]]) => ({
    label: k, hint: `${twCm(a)} × ${twCm(b)} cm${cur === k ? '  ✓' : ''}`,
    action: () => setPage(land ? { w: b, h: a } : { w: a, h: b }),
  }));
  showMenu(items, rc.left, rc.bottom + 2, 'paper');
}
function openOrientMenu(btn) {
  if (!needWord()) return;
  const rc = btn.getBoundingClientRect();
  const pg = state.page, a = Math.min(pg.w, pg.h), b = Math.max(pg.w, pg.h), land = pg.w > pg.h;
  showMenu([
    { label: 'Dikey', hint: land ? '' : '✓', action: () => setPage({ w: a, h: b }) },
    { label: 'Yatay', hint: land ? '✓' : '', action: () => setPage({ w: b, h: a }) },
  ], rc.left, rc.bottom + 2, 'orient');
}
function openMarginsMenu(btn) {
  if (!needWord()) return;
  const rc = btn.getBoundingClientRect();
  const cur = marginPresetOf(state.page);
  const items = MARGIN_PRESETS.map((m) => ({ label: m.name, hint: cur === m.key ? `${m.hint}  ✓` : m.hint, action: () => setPage(m.v) }));
  items.push({ sep: true });
  items.push({ label: 'Özel…', hint: cur === 'ozel' ? '✓' : '', action: openMarginDialog });
  showMenu(items, rc.left, rc.bottom + 2, 'margins');
}

// ---- Sayfa sınırı kılavuzları ve sayfa sayısı tahmini ----
// İçerik tek uzun sayfa olarak görünür; sayfa sınırları içeriği itmeyen ince kesikli çizgilerle işaretlenir.
// Tahmin: her elle sayfa sonu bölümünü, sayfanın içerik yüksekliğine (kâğıt - üst/alt boşluk - üstbilgi/altbilgi) bölerek bulunur.
function hfHeightPx(el) {
  return el.classList.contains('hidden') ? 0 : el.offsetHeight + parseFloat(getComputedStyle(el).marginTop || 0) + parseFloat(getComputedStyle(el).marginBottom || 0);
}
function pageBodyPx() {
  const pg = state.page;
  return (pg.h - pg.mt - pg.mb) / 15 - hfHeightPx(wHeader) - hfHeightPx(wFooter);
}
// Sayfa sınırları: [{ y (editör içi px), manual }]
function pageBoundaries() {
  const C = pageBodyPx();
  const out = [];
  const kids = [...editor.children];
  if (!kids.length || C < 60) return out;
  const base = editor.offsetTop;
  const last = kids[kids.length - 1];
  const end = last.offsetTop - base + last.offsetHeight;
  const addSeg = (from, to) => { for (let y = from + C; y < to - 2; y += C) out.push({ y, manual: false }); };
  let segStart = 0;
  kids.forEach((ch) => {
    if (!ch.classList.contains('pgbrk')) return;
    const y = ch.offsetTop - base;
    addSeg(segStart, y);
    out.push({ y: y + ch.offsetHeight / 2, manual: true });
    segStart = y + ch.offsetHeight;
  });
  addSeg(segStart, end);
  return out;
}
function sayfaSayisi() {
  if (state.mode !== 'word') return 1;
  return 1 + pageBoundaries().length;
}

let guidesRaf = 0;
function scheduleGuides() {
  if (guidesRaf) return;
  guidesRaf = requestAnimationFrame(() => { guidesRaf = 0; updateGuides(); });
}
function updateGuides() {
  if (state.mode !== 'word' || !pageSheet.offsetParent) return;
  const bounds = pageBoundaries();
  pgGuides.style.top = `${editor.offsetTop}px`;
  pgGuides.style.left = `${editor.offsetLeft}px`;
  pgGuides.style.width = `${editor.offsetWidth}px`;
  pgGuides.style.height = `${editor.offsetHeight}px`;
  pgGuides.textContent = '';
  bounds.forEach((b, i) => {
    if (b.manual) return;
    const d = document.createElement('div');
    d.className = 'pg-line';
    d.style.top = `${Math.round(b.y)}px`;
    d.dataset.n = String(i + 2);
    pgGuides.appendChild(d);
  });
  const total = String(1 + bounds.length);
  state.pageCount = 1 + bounds.length;
  document.querySelectorAll('.fld[data-fld="pages"]').forEach((el) => { if (el.textContent !== total) el.textContent = total; });
  scheduleWordStats();
}
if (window.ResizeObserver) {
  const ro = new ResizeObserver(() => scheduleGuides());
  wordEds.forEach((el) => ro.observe(el));
}
window.addEventListener('resize', scheduleGuides);
editor.addEventListener('input', scheduleGuides);

// ---- Üstbilgi / altbilgi ----
const fldChipHtml = (kind) => `<span class="fld" data-fld="${kind}" contenteditable="false">1</span>`;
const hfEmpty = (el) => !el.querySelector('[data-fld], img') && !el.textContent.replace(/[\u200b\s]/g, '');

// Boş ve odakta olmayan alan gizlenir (boş sayfa kenarında yer kaplamasın)
function syncHf() {
  [wHeader, wFooter].forEach((el) => {
    const open = el.dataset.open === '1' || el.contains(document.activeElement);
    el.classList.toggle('hidden', hfEmpty(el) && !open);
  });
  scheduleGuides();
}
function setHf(el, html) {
  delete el.dataset.open;
  el.innerHTML = html || '';
  if (html) sanitizeWordDom(el);
  syncHf();
}
[wHeader, wFooter].forEach((el) => {
  el.addEventListener('focusout', () => setTimeout(() => { if (!el.contains(document.activeElement)) { delete el.dataset.open; syncHf(); } }, 0));
  el.addEventListener('input', () => { if (!el.querySelector('p, div, li') && !el.firstChild) el.innerHTML = '<p><br></p>'; scheduleGuides(); });
  el.addEventListener('paste', (e) => { e.preventDefault(); document.execCommand('insertText', false, (e.clipboardData || window.clipboardData).getData('text/plain')); });
  el.addEventListener('dragover', (e) => e.preventDefault());
  el.addEventListener('drop', (e) => e.preventDefault());
  el.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) e.preventDefault(); });
});

function hfBlocks(el) {
  if (hfEmpty(el)) return null;
  const b = htmlToBlocks(el).filter((x) => !x.table && !x.pageBreak && !x.hr);
  return b.length ? b : null;
}

function openHf(el) {
  if (!needWord()) return;
  el.dataset.open = '1';
  el.classList.remove('hidden');
  if (!el.firstChild) el.innerHTML = '<p><br></p>';
  const r = document.createRange();
  r.selectNodeContents(el.lastElementChild || el); r.collapse(false);
  const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
  el.focus();
  el.scrollIntoView({ block: 'nearest' });
  scheduleGuides();
}
function hfSnapshotEdit(el, fn) {
  const before = el.innerHTML;
  fn();
  const after = el.innerHTML;
  if (before === after) return;
  const restore = (html) => () => { el.innerHTML = html; delete el.dataset.open; syncHf(); };
  wordHistPush({ undoFn: restore(before), redoFn: restore(after) });
  syncHf();
}
function removeHf(el) {
  if (hfEmpty(el)) return;
  hfSnapshotEdit(el, () => { el.innerHTML = ''; delete el.dataset.open; });
  syncHf();
}

// Altbilgiye sayfa numarası paragrafı ekle ("Sayfa X" ya da "X / Y"); önceki sayfa numarası paragrafının yerini alır
function insertPageNumber(align, withTotal) {
  if (!needWord()) return;
  hfSnapshotEdit(wFooter, () => {
    [...wFooter.querySelectorAll('.fld')].forEach((chip) => {
      const p = chip.closest('p, div');
      if (!p || p === wFooter) return;
      const rest = p.cloneNode(true);
      rest.querySelectorAll('.fld').forEach((x) => x.remove());
      if (!rest.textContent.replace(/[\s\/]|Sayfa|\u200b/gi, '')) p.remove();
    });
    if (hfEmpty(wFooter)) wFooter.innerHTML = '';
    const html = withTotal ? `${fldChipHtml('page')} / ${fldChipHtml('pages')}` : `Sayfa ${fldChipHtml('page')}`;
    wFooter.insertAdjacentHTML('beforeend', `<p style="text-align:${align}">${html}</p>`);
  });
  syncHf();
  showStatus('Sayfa numarası altbilgiye eklendi');
}
function insertFieldAtCaret(kind) {
  const ed = activeEd();
  if (ed === editor) { showStatus('Önce üstbilgi ya da altbilgi içine tıklayın', 3000); return; }
  ed.focus();
  const s = window.getSelection();
  if (!s.rangeCount || !ed.contains(s.anchorNode)) return;
  hfSnapshotEdit(ed, () => {
    const r = s.getRangeAt(0);
    r.deleteContents();
    const chip = document.createElement('span');
    chip.className = 'fld'; chip.dataset.fld = kind; chip.setAttribute('contenteditable', 'false'); chip.textContent = '1';
    r.insertNode(chip);
    if (chip.parentNode === ed) { const p = document.createElement('p'); chip.replaceWith(p); p.appendChild(chip); }
    const nr = document.createRange();
    nr.setStartAfter(chip); nr.collapse(true);
    s.removeAllRanges(); s.addRange(nr);
  });
  scheduleGuides();
}

function openHfMenu(btn) {
  if (!needWord()) return;
  const rc = btn.getBoundingClientRect();
  const inHf = activeEd() !== editor;
  const items = [
    { label: 'Üstbilgiyi düzenle', action: () => openHf(wHeader) },
    { label: 'Altbilgiyi düzenle', action: () => openHf(wFooter) },
    { sep: true },
    { label: 'Sayfa numarası: altbilgi ortası', hint: 'Sayfa X', action: () => insertPageNumber('center', false) },
    { label: 'Sayfa numarası: altbilgi ortası', hint: 'X / Y', action: () => insertPageNumber('center', true) },
    { label: 'Sayfa numarası: altbilgi sağı', hint: 'Sayfa X', action: () => insertPageNumber('right', false) },
    { label: 'Sayfa numarası: altbilgi sağı', hint: 'X / Y', action: () => insertPageNumber('right', true) },
    { sep: true },
    { label: 'İmlece sayfa numarası alanı ekle', disabled: !inHf, action: () => insertFieldAtCaret('page') },
    { label: 'İmlece toplam sayfa alanı ekle', disabled: !inHf, action: () => insertFieldAtCaret('pages') },
    { sep: true },
    { label: 'Üstbilgiyi kaldır', disabled: hfEmpty(wHeader), action: () => removeHf(wHeader) },
    { label: 'Altbilgiyi kaldır', disabled: hfEmpty(wFooter), action: () => removeHf(wFooter) },
  ];
  showMenu(items, rc.left, rc.bottom + 2, 'hf');
}

// Sayfa kenar boşluğuna çift tıklayınca üstbilgi / altbilgi açılır
pageSheet.addEventListener('dblclick', (e) => {
  if (e.target !== pageSheet) return;
  const r = editor.getBoundingClientRect();
  if (e.clientY < r.top) openHf(wHeader); else if (e.clientY > r.bottom) openHf(wFooter);
});

function wordAction(name) {
  if (!needWord()) return;
  switch (name) {
    case 'image': return pickAndInsertImage();
    case 'link': return openLinkDialog();
    case 'hr': return insertHr();
    case 'pagebreak': return insertPageBreak();
    case 'indent': return changeIndent(1);
    case 'outdent': return changeIndent(-1);
    case 'clearfmt': return clearFormat();
    case 'painter': return togglePainter();
    default: return undefined;
  }
}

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
    merges: normalizeMerges(s.merges),
    ...loadViewState(s),
    queries: (s.queries || []).map((q) => ({ ...q, ref: q.ref ? { ...q.ref } : null })),
    validations: (s.validations || []).filter((v) => v && v.ref).map((v) => ({ ...v, ref: { ...v.ref } })),
    notes: loadNotes(s.notes),
    tabColor: /^#[0-9a-f]{6}$/i.test(s.tabColor || '') ? s.tabColor.toLowerCase() : undefined,
    hidden: s.hidden === 'hidden' || s.hidden === 'veryHidden' ? s.hidden : undefined,
  }));
  state.sheets.forEach(dropCoveredNotes);
  // Etkin sayfa görünür olmalı; hepsi gizliyse ilki gösterilir
  if (state.sheets.every((x) => x.hidden)) delete state.sheets[0].hidden;
  state.activeSheet = Math.max(0, state.sheets.findIndex((x) => !x.hidden));
  state.sel = { r: 0, c: 0 };
  state.range = null;
  state.rangeEnd = null;
  state.view = { rows: MIN_ROWS, cols: MIN_COLS };
  closeFilterPanel();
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
  closeFilterPanel();
  closeNoteEditor(false); hideNoteTip();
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
  const nt = noteExtent();
  return {
    rows: Math.min(MAX_ROWS, Math.max(state.view.rows, used.rows + 5, mergeIndex().maxR + 1, nt.r + 1)),
    cols: Math.min(MAX_COLS, Math.max(state.view.cols, used.cols + 3, mergeIndex().maxC + 1, nt.c + 1)),
  };
}
// Notu olan en uzak satır / sütun (notlar veri alanının dışında olabilir); not yoksa -1
function noteExtent(sh = sheet()) {
  let r = -1, c = -1;
  if (sh.notes) for (const k in sh.notes) { const i = k.indexOf(','); const rr = +k.slice(0, i), cc = +k.slice(i + 1); if (rr > r) r = rr; if (cc > c) c = cc; }
  return { r, c };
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

// ---- Sayı biçimleri: fmt.nf = Excel numFmt kodu METNİ (ör. '#,##0.00 "₺"', '0%', 'dd.mm.yyyy', '@') ----
// Desteklenen alt küme Türkçe yerel ayarla gösterilir (1.234,56); tanınmayan kodlar Genel gibi gösterilir
// ama kod olduğu gibi saklanır ve dosyaya aynen geri yazılır. Hücrenin ham değeri değişmez; yalnızca görüntü.

const NF_PRESETS = {
  number: '0.00', thousands: '#,##0', tl: '#,##0.00 "₺"', usd: '"$"#,##0.00', eur: '#,##0.00 "€"',
  percent: '0.00%', short: 'dd.mm.yyyy', long: 'dd mmmm yyyy dddd', text: '@',
};
const MONTHS_ABBR_TR = ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'];
const DAYS_ABBR_TR = ['Paz', 'Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cmt'];
const nfCache = new Map();

function nfSections(code) {
  const out = [];
  let cur = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { const j = code.indexOf('"', i + 1); const e = j < 0 ? code.length - 1 : j; cur += code.slice(i, e + 1); i = e; }
    else if (ch === '\\' || ch === '_' || ch === '*') { cur += code.slice(i, i + 2); i++; }
    else if (ch === '[') { const j = code.indexOf(']', i); const e = j < 0 ? code.length - 1 : j; cur += code.slice(i, e + 1); i = e; }
    else if (ch === ';') { out.push(cur); cur = ''; }
    else cur += ch;
  }
  out.push(cur);
  return out;
}

// Bir bölümü belirteçlere ayırır; desteklenmeyen öğede hata fırlatır
function nfTokens(sec, date) {
  const out = [];
  for (let i = 0; i < sec.length;) {
    const ch = sec[i];
    if (ch === '"') {
      const j = sec.indexOf('"', i + 1);
      if (j < 0) throw new Error('nf');
      out.push({ lit: sec.slice(i + 1, j) }); i = j + 1;
    } else if (ch === '\\') { out.push({ lit: sec[i + 1] || '' }); i += 2; }
    else if (ch === '_') { out.push({ lit: ' ' }); i += 2; }
    else if (ch === '*') { i += 2; }
    else if (ch === '[') {
      const j = sec.indexOf(']', i);
      if (j < 0) throw new Error('nf');
      const inner = sec.slice(i + 1, j);
      i = j + 1;
      if (inner[0] === '$') {
        if (/^\$-F800$/i.test(inner)) out.push({ longDate: true });
        else { const cur = inner.slice(1).split('-')[0]; if (cur) out.push({ lit: cur }); }
      } else if (!/^(red|black|blue|green|white|cyan|magenta|yellow|color ?\d+)$/i.test(inner)) throw new Error('nf');
    } else if (date && /[ymd]/i.test(ch)) {
      let j = i;
      while (j < sec.length && sec[j].toLowerCase() === ch.toLowerCase()) j++;
      out.push({ d: ch.toLowerCase(), n: j - i }); i = j;
    } else if (!date && (ch === '0' || ch === '#' || ch === '?')) { out.push({ ph: ch }); i++; }
    else if (!date && ch === '.') { out.push({ dot: true }); i++; }
    else if (!date && ch === ',') { out.push({ comma: true }); i++; }
    else if (!date && ch === '%') { out.push({ pct: true }); i++; }
    else if (/[A-Za-z]/.test(ch)) throw new Error('nf');
    else { out.push({ lit: ch }); i++; }
  }
  return out;
}

// Sayı bölümü: { pre, post, minInt, dec, minDec, thousands, pct, scale }
function nfNumSection(toks) {
  let pre = '', post = '', int = '', frac = '', pct = 0, scale = 0, thousands = false, seenDot = false, pending = 0, state = 0;
  for (const t of toks) {
    if (state === 1 && !(t.ph || t.comma || t.dot)) { scale += pending; pending = 0; state = 2; }
    if (state === 0) {
      if (t.lit !== undefined) pre += t.lit;
      else if (t.pct) { pre += '%'; pct++; }
      else if (t.ph) { state = 1; int += t.ph; }
      else if (t.dot) { state = 1; seenDot = true; }
      else throw new Error('nf');
    } else if (state === 1) {
      if (t.ph) { if (pending) { thousands = true; pending = 0; } if (seenDot) frac += t.ph; else int += t.ph; }
      else if (t.comma) { if (seenDot) throw new Error('nf'); pending++; }
      else { if (seenDot) throw new Error('nf'); seenDot = true; scale += pending; pending = 0; }
    } else if (t.lit !== undefined) post += t.lit;
    else if (t.pct) { post += '%'; pct++; }
    else throw new Error('nf');
  }
  if (state === 0) return { literal: pre }; // rakam yok: yalnızca sabit metin
  if (state === 1) scale += pending;
  return {
    pre, post, minInt: (int.match(/0/g) || []).length, dec: frac.length, minDec: (frac.match(/0/g) || []).length, thousands, pct, scale,
  };
}

// => null (Genel / tanınmayan) | { kind:'text' } | { kind:'date', toks } | { kind:'num', secs, n }
function nfParse(code) {
  if (nfCache.has(code)) return nfCache.get(code);
  let p = null;
  try { p = nfParseRaw(code); } catch { p = null; }
  nfCache.set(code, p);
  return p;
}
function nfParseRaw(code) {
  let c = String(code).trim();
  if (!c || /^general$/i.test(c)) return null;
  if (c === '@') return { kind: 'text' };
  if (/^mm-dd-yy$/i.test(c)) c = NF_PRESETS.short; // Excel'in yerleşik kısa tarihi
  const secs = nfSections(c);
  if (secs.length > 4) return null;
  const plain = secs[0].replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, '');
  const letters = plain.match(/[A-Za-z]/g);
  const isDate = !!letters && letters.every((l) => /[ymd]/i.test(l)) && !plain.includes(':');
  if (letters && !isDate) return null; // saat, bilimsel gösterim, "Genel ..." vb.
  if (isDate) {
    const toks = nfTokens(secs[0], true);
    return { kind: 'date', toks: toks.some((t) => t.longDate) ? nfTokens(NF_PRESETS.long, true) : toks };
  }
  const parsed = secs.slice(0, 3).map((s) => (s === '' ? null : nfNumSection(nfTokens(s, false)))); // 4. bölüm (metin) yok sayılır
  if (parsed.every((x) => x === null)) return null;
  return { kind: 'num', secs: parsed, n: Math.min(3, secs.length) };
}
const nfKind = (code) => { const p = code ? nfParse(code) : null; return p ? p.kind : null; };
function nfIsPercent(code) { const p = code ? nfParse(code) : null; return !!p && p.kind === 'num' && !!p.secs[0] && p.secs[0].pct > 0; }

function nfRound(a, dec) {
  const s = String(a);
  if (/e/i.test(s)) return Math.round(a * 10 ** dec) / 10 ** dec;
  return Number(Math.round(Number(`${s}e${dec}`)) + `e-${dec}`);
}

function nfFmtNum(sec, x, abs) {
  if (sec.literal !== undefined) return sec.literal;
  let val = x;
  if (sec.pct) val *= 100 ** sec.pct;
  if (sec.scale) val /= 1000 ** sec.scale;
  const neg = val < 0;
  const rounded = nfRound(Math.abs(val), sec.dec);
  let [ip, dp = ''] = rounded.toFixed(sec.dec).split('.');
  while (dp.length > sec.minDec && dp.endsWith('0')) dp = dp.slice(0, -1);
  if (ip === '0' && sec.minInt === 0) ip = '';
  ip = ip.padStart(sec.minInt, '0');
  if (sec.thousands) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const body = ip + (dp ? ',' + dp : '');
  return (neg && !abs && rounded !== 0 ? '-' : '') + sec.pre + body + sec.post;
}

function nfFmtDate(toks, serial) {
  if (!(serial >= 0 && serial < 2958466)) return null;
  const d = serialDate(serial);
  const Y = d.getUTCFullYear(), M = d.getUTCMonth(), D = d.getUTCDate(), W = d.getUTCDay();
  return toks.map((t) => {
    if (t.lit !== undefined) return t.lit;
    if (t.d === 'y') return t.n <= 2 ? pad2(Y % 100) : String(Y).padStart(4, '0');
    if (t.d === 'm') return t.n === 1 ? String(M + 1) : t.n === 2 ? pad2(M + 1) : t.n === 3 ? MONTHS_ABBR_TR[M] : t.n === 4 ? MONTHS_TR[M] : MONTHS_TR[M][0];
    return t.n === 1 ? String(D) : t.n === 2 ? pad2(D) : t.n === 3 ? DAYS_ABBR_TR[W] : DAYS_TR[W];
  }).join('');
}

// Değeri biçimle (v: sayı | "gg.aa.yyyy" metni | diğer). Uygulanamıyorsa null => Genel gösterim
function nfDisplay(code, v) {
  const p = code ? nfParse(code) : null;
  if (!p || p.kind === 'text' || v === null || v === undefined || v === '') return null;
  if (p.kind === 'date') {
    let serial = null;
    if (typeof v === 'number') serial = v;
    else if (typeof v === 'string') serial = parseDateText(v);
    return serial === null ? null : nfFmtDate(p.toks, serial);
  }
  if (typeof v !== 'number' || !isFinite(v)) return null;
  const { secs, n } = p;
  let sec = secs[0], abs = false;
  if (v < 0 && n >= 2) { if (secs[1] === null) return ''; sec = secs[1]; abs = true; }
  else if (v === 0 && n >= 3) { if (secs[2] === null) return ''; sec = secs[2]; }
  if (!sec) return '';
  return nfFmtNum(sec, v, abs);
}

// Ondalık artır / azalt: yeni kod; uygulanamıyorsa null. current: Genel hücrenin şu anki ondalık sayısı
function nfAdjustDecimals(code, delta, current) {
  if (!code) {
    const d = Math.max(0, Math.min(15, current + delta));
    return d === current ? null : (d > 0 ? '0.' + '0'.repeat(d) : '0');
  }
  const p = nfParse(code);
  if (!p || p.kind !== 'num') return null;
  const parts = code.split(/("[^"]*"|\[[^\]]*\]|\\.|_.|\*.)/);
  let changed = false;
  const out = parts.map((part, i) => {
    if (i % 2 === 1) return part; // tırnak / köşeli parantez / kaçış
    return part.replace(/([0#?][0#?,]*)(?:\.([0#?]*))?/g, (m, int, frac) => {
      frac = frac || '';
      const nf = delta > 0 ? frac + '0' : frac.slice(0, -1);
      if (nf.length > 15 || nf === frac) return m;
      changed = true;
      return int + (nf ? '.' + nf : '');
    });
  }).join('');
  return changed ? out : null;
}
const decimalsOf = (n) => { const s = String(Math.round(n * 1e10) / 1e10); const i = s.indexOf('.'); return /e/i.test(s) || i < 0 ? 0 : s.length - i - 1; };

// ---- Kenarlıklar: fmt.border = true (dört kenar, ince) | { t, r, b, l } (1 ince, 2 kalın) ----

function borderSides(b) {
  if (b === true) return { t: 1, r: 1, b: 1, l: 1 };
  if (b && typeof b === 'object') return { t: +b.t || 0, r: +b.r || 0, b: +b.b || 0, l: +b.l || 0 };
  return { t: 0, r: 0, b: 0, l: 0 };
}
function packBorder(sd) {
  const o = {};
  ['t', 'r', 'b', 'l'].forEach((k) => { if (sd[k]) o[k] = sd[k]; });
  const ks = Object.keys(o);
  if (!ks.length) return null;
  return ks.length === 4 && ks.every((k) => o[k] === 1) ? true : o;
}
const BORDER_COLOR = '#8a9099';
let bordersOn = false; // etkin sayfada hiç kenarlık var mı (yoksa komşu taraması atlanır)

// ---- Birleştirilmiş hücreler: sheet.merges = [{ r1, c1, r2, c2 }] ----
// Kapsanan hücrelerin (sol üst hariç) değeri boştur ve çizimde gizlenir (display:none; <tr>.cells dizini değişmez).
// cellEl(r, c) kapsanan hücre için çapa (sol üst) hücrenin <td>'sini döndürür; seçim her zaman çapadadır.

const MERGE_STRIDE = 512; // MAX_COLS'tan büyük olmalı
const mergeIndexes = new WeakMap(); // sayfa => { list, n, epoch, map, maxR, maxC }
const NO_MERGES = { map: new Map(), maxR: -1, maxC: -1 };
let mergeEpoch = 0;
function touchMerges() { mergeEpoch++; }

function sheetMerges(sh = sheet()) { if (!sh.merges) sh.merges = []; return sh.merges; }

function mergeIndex(sh = sheet()) {
  if (!sh || !sh.merges || !sh.merges.length) return NO_MERGES;
  let ix = mergeIndexes.get(sh);
  if (ix && ix.epoch === mergeEpoch && ix.list === sh.merges && ix.n === sh.merges.length) return ix;
  ix = { list: sh.merges, n: sh.merges.length, epoch: mergeEpoch, map: new Map(), maxR: -1, maxC: -1 };
  sh.merges.forEach((m) => {
    ix.maxR = Math.max(ix.maxR, m.r2); ix.maxC = Math.max(ix.maxC, m.c2);
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) ix.map.set(r * MERGE_STRIDE + c, m);
  });
  mergeIndexes.set(sh, ix);
  return ix;
}

function normalizeMerges(list) {
  const out = [];
  (list || []).forEach((m) => {
    if (!m) return;
    const r1 = Number(m.r1), c1 = Number(m.c1);
    const r2 = Math.min(Number(m.r2), MAX_ROWS - 1), c2 = Math.min(Number(m.c2), MAX_COLS - 1);
    if (![r1, c1, r2, c2].every(Number.isInteger) || r1 < 0 || c1 < 0 || r2 < r1 || c2 < c1 || (r1 === r2 && c1 === c2)) return;
    if (out.some((o) => rectsIntersect(o, { r1, c1, r2, c2 }))) return;
    out.push({ r1, c1, r2, c2 });
  });
  return out;
}

function mergeAt(r, c, sh = sheet()) {
  if (r < 0 || c < 0) return null;
  return mergeIndex(sh).map.get(r * MERGE_STRIDE + c) || null;
}
function blockOf(r, c) { const m = mergeAt(r, c); return m ? { ...m } : { r1: r, c1: c, r2: r, c2: c }; }
function anchorOf(r, c) { const m = mergeAt(r, c); return m ? { r: m.r1, c: m.c1 } : { r, c }; }
function isCovered(r, c, sh = sheet()) { const m = mergeAt(r, c, sh); return !!m && (r !== m.r1 || c !== m.c1); }

// Aralığı kesiştiği tüm birleşmeleri tümüyle kapsayacak şekilde genişlet
function expandRange(g) {
  const out = { ...g };
  const list = sheetMerges();
  if (!list.length) return out;
  for (let guard = 0, changed = true; changed && guard < 50; guard++) {
    changed = false;
    for (const m of list) {
      if (!rectsIntersect(m, out)) continue;
      if (m.r1 < out.r1 || m.c1 < out.c1 || m.r2 > out.r2 || m.c2 > out.c2) {
        out.r1 = Math.min(out.r1, m.r1); out.c1 = Math.min(out.c1, m.c1); out.r2 = Math.max(out.r2, m.r2); out.c2 = Math.max(out.c2, m.c2);
        changed = true;
      }
    }
  }
  return out;
}

// Yapıştırma / doldurma hedefiyle kesişen birleşmeleri kaldır (tek hücre hedefi hariç)
function clearMergesIn(g) {
  if (g.r1 === g.r2 && g.c1 === g.c2) return;
  const sh = sheet();
  const keep = sheetMerges(sh).filter((m) => !rectsIntersect(m, g));
  if (keep.length !== sh.merges.length) { sh.merges = keep; touchMerges(); }
}

// Satır/sütun ekleme (n > 0) ve silme (n < 0): axis 'r' | 'c'. Eklemede kesilen birleşme büyür, silmede küçülür / kalkar.
function shiftMerges(sh, axis, at, n) {
  if (!sh.merges || !sh.merges.length) return;
  const k1 = axis === 'r' ? 'r1' : 'c1', k2 = axis === 'r' ? 'r2' : 'c2';
  const out = [];
  sh.merges.forEach((m) => {
    let a = m[k1], b = m[k2];
    if (n > 0) {
      if (at <= a) { a += n; b += n; } else if (at <= b) b += n;
    } else {
      const cnt = -n;
      const overlap = Math.max(0, Math.min(b, at + cnt - 1) - Math.max(a, at) + 1);
      const len = b - a + 1 - overlap;
      if (len <= 0) return;
      a = a < at ? a : a >= at + cnt ? a - cnt : at;
      b = a + len - 1;
    }
    const nm = { ...m, [k1]: a, [k2]: b };
    if (nm.r1 === nm.r2 && nm.c1 === nm.c2) return;
    out.push(nm);
  });
  sh.merges = out;
  touchMerges();
}

// Taşıma (permütasyon) birleşmeyi bölecek mi? inv[eskiIndeks] = yeniIndeks. Bölmüyorsa yeni birleşme listesini döndürür, bölüyorsa null
function permuteMerges(sh, axis, inv) {
  const k1 = axis === 'r' ? 'r1' : 'c1', k2 = axis === 'r' ? 'r2' : 'c2';
  const out = [];
  for (const m of sh.merges || []) {
    for (let i = m[k1]; i < m[k2]; i++) if (inv[i] === undefined || inv[i + 1] !== inv[i] + 1) return null;
    out.push({ ...m, [k1]: inv[m[k1]], [k2]: inv[m[k2]] });
  }
  return out;
}

// Birleşmenin dış kenarlığı: çevresindeki hücrelerin kenarlıklarının birleşimi
function unionBorder(m) {
  const u = { t: 0, r: 0, b: 0, l: 0 };
  const take = (r, c, k) => { const f = getFmt(r, c); if (f && f.border) { const v = borderSides(f.border)[k]; if (v > u[k]) u[k] = v; } };
  for (let c = m.c1; c <= m.c2; c++) { take(m.r1, c, 't'); take(m.r2, c, 'b'); }
  for (let r = m.r1; r <= m.r2; r++) { take(r, m.c1, 'l'); take(r, m.c2, 'r'); }
  // sol üst hücre dört kenarı da taşıyabilir (dosyadan okunan birleşmelerde çevre toplamı orada tutulur)
  const a = getFmt(m.r1, m.c1);
  if (a && a.border) { const sd = borderSides(a.border); Object.keys(u).forEach((k) => { if (sd[k] > u[k]) u[k] = sd[k]; }); }
  return u;
}
// (r, c) hücresinin k kenarındaki kenarlık düzeyi (birleşme içindeyse yalnızca bloğun dış kenarı sayılır)
function sideOf(r, c, k) {
  const m = mergeAt(r, c);
  if (!m) { const f = getFmt(r, c); return f && f.border ? borderSides(f.border)[k] : 0; }
  if ((k === 't' && r !== m.r1) || (k === 'b' && r !== m.r2) || (k === 'l' && c !== m.c1) || (k === 'r' && c !== m.c2)) return 0;
  return unionBorder(m)[k];
}
// Hücrenin (bloğunun) çizeceği kenarlıklar. Her iç kenarı tek hücre çizer: sağ ve alt kenarı sol/üst hücre
// (komşunun karşı kenarıyla birleştirilerek), üst ve sol kenarı yalnızca tablonun ilk satır/sütunundaki hücreler.
function edgeLevels(r, c) {
  const blk = blockOf(r, c);
  const single = blk.r1 === blk.r2 && blk.c1 === blk.c2;
  const own = single ? borderSides((getFmt(r, c) || {}).border) : unionBorder(blk);
  let right = own.r, bottom = own.b;
  for (let rr = blk.r1; rr <= blk.r2; rr++) right = Math.max(right, sideOf(rr, blk.c2 + 1, 'l'));
  for (let cc = blk.c1; cc <= blk.c2; cc++) bottom = Math.max(bottom, sideOf(blk.r2 + 1, cc, 't'));
  return { right, bottom, left: blk.c1 === 0 ? own.l : 0, top: blk.r1 === 0 ? own.t : 0 };
}

// --- Hücre biçimleri: sheet.fmt["r,c"] = {b,i,u,s,light,font,size,color,fill,align,va,wrap,nf,border} ---

function fmtKey(r, c) { return `${r},${c}`; }
function getFmt(r, c) { return sheet().fmt[fmtKey(r, c)] || null; }

function setFmt(r, c, patch) {
  beginOp();
  const sh = sheet();
  const k = fmtKey(r, c);
  const cur = { ...(sh.fmt[k] || {}) };
  Object.entries(patch).forEach(([p, v]) => {
    if (p === 'border' && v) v = packBorder(borderSides(v));
    if (v === null || v === undefined || v === false || v === '') delete cur[p]; else cur[p] = v;
  });
  if (cur.border) bordersOn = true;
  if (Object.keys(cur).length) sh.fmt[k] = cur; else delete sh.fmt[k];
  setDirty(true);
}

function replaceFmt(r, c, f) {
  beginOp();
  const sh = sheet();
  const k = fmtKey(r, c);
  if (f && Object.keys(f).length) sh.fmt[k] = { ...f }; else delete sh.fmt[k];
  if (f && f.border) bordersOn = true;
  setDirty(true);
}

// ---- Hücre notları: sheet.notes = { "r,c": "metin" } (birleşik hücrede yalnızca çapa hücrenin notu tutulur) ----
function loadNotes(src) {
  const out = {};
  Object.entries(src || {}).forEach(([k, v]) => {
    const m = /^(\d+),(\d+)$/.exec(k);
    if (m && Number(m[1]) < MAX_ROWS && Number(m[2]) < MAX_COLS && typeof v === 'string' && v.trim() !== '') out[k] = v;
  });
  return out;
}
function getNote(r, c, sh = sheet()) { return (sh.notes && sh.notes[fmtKey(r, c)]) || ''; }
// Not yazar / siler (boş metin siler); değişiklik olduysa true döner. Satırı yeniden çizmez, yalnızca işareti günceller.
function setNote(r, c, text) {
  const sh = sheet();
  const k = fmtKey(r, c);
  const old = (sh.notes && sh.notes[k]) || '';
  const v = text == null || String(text).trim() === '' ? '' : String(text);
  if (old === v) return false;
  beginOp();
  if (!sh.notes) sh.notes = {};
  if (v) sh.notes[k] = v; else delete sh.notes[k];
  setDirty(true);
  markNote(r, c);
  return true;
}
function markNote(r, c) {
  const td = cellEl(r, c);
  if (td) td.classList.toggle('nt', !!getNote(r, c));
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
  // Hücre notları biçimle aynı kuralla kayar / silinir / taşınır
  if (sh.notes && Object.keys(sh.notes).length) {
    const nn = {};
    Object.entries(sh.notes).forEach(([k, v]) => {
      const [r, c] = k.split(',').map(Number);
      const to = fn(r, c);
      if (to) nn[fmtKey(to[0], to[1])] = v;
    });
    sh.notes = nn;
  }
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
  shiftMerges(sh, 'r', at, n);
  shiftQueries(sh, 'r', at, n);
  shiftViewState(sh, 'r', at, n);
  state.view.rows = Math.min(MAX_ROWS, Math.max(state.view.rows, at + n + 5));
  setDirty(true); invalidateCalc();
}

function deleteRows(at, n = 1) {
  beginOp();
  const sh = sheet();
  if (at < sh.data.length) sh.data.splice(at, n);
  sh.rowH = shiftMap(sh.rowH, at, -n);
  remapFmt(sh, (r, c) => (r < at ? [r, c] : r >= at + n ? [r - n, c] : null));
  shiftMerges(sh, 'r', at, -n);
  shiftQueries(sh, 'r', at, -n);
  shiftViewState(sh, 'r', at, -n);
  setDirty(true); invalidateCalc();
}

function insertCols(at, n = 1) {
  beginOp();
  const sh = sheet();
  sh.data.forEach((row) => { if (row.length > at) row.splice(at, 0, ...Array.from({ length: n }, () => '')); });
  sh.colW = shiftMap(sh.colW, at, n);
  remapFmt(sh, (r, c) => [r, c >= at ? c + n : c]);
  shiftMerges(sh, 'c', at, n);
  shiftQueries(sh, 'c', at, n);
  shiftViewState(sh, 'c', at, n);
  state.view.cols = Math.min(MAX_COLS, Math.max(state.view.cols, at + n + 3));
  setDirty(true); invalidateCalc();
}

function deleteCols(at, n = 1) {
  beginOp();
  const sh = sheet();
  sh.data.forEach((row) => { if (row.length > at) row.splice(at, n); });
  sh.colW = shiftMap(sh.colW, at, -n);
  remapFmt(sh, (r, c) => (c < at ? [r, c] : c >= at + n ? [r, c - n] : null));
  shiftMerges(sh, 'c', at, -n);
  shiftQueries(sh, 'c', at, -n);
  shiftViewState(sh, 'c', at, -n);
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
  const sh = sheet();
  const keys = Object.keys(sh.colW).map((k) => Number(k) + 1);
  const n = Math.max(dims().cols, from + count, to, maxFmtIndex(sh, 1) + 1, ...keys, mergeIndex(sh).maxC + 1, noteExtent(sh).c + 1);
  const order = [];
  for (let i = 0; i < n; i++) if (i < from || i >= from + count) order.push(i);
  const insertAt = to > from ? to - count : to;
  const block = Array.from({ length: count }, (_, i) => from + i);
  order.splice(insertAt, 0, ...block);
  const inv = [];
  order.forEach((o, i) => { inv[o] = i; });
  const merges = permuteMerges(sh, 'c', inv);
  if (!merges) { showStatus('Birleştirilmiş hücreleri bölecek taşıma yapılamaz', 3000); return -1; }
  beginOp();
  sh.merges = merges; touchMerges();
  sh.data.forEach((row) => {
    if (row.length === 0) return;
    const next = order.map((o) => (row[o] === undefined ? '' : row[o]));
    row.length = 0;
    row.push(...next);
  });
  sh.colW = permuteMap(sh.colW, order);
  permuteViewState(sh, 'c', order);
  remapFmt(sh, (r, c) => [r, inv[c] === undefined ? c : inv[c]]);
  setDirty(true); invalidateCalc();
  return insertAt;
}

function moveRows(from, count, to) {
  if (to >= from && to <= from + count) return -1;
  const sh = sheet();
  const keys = Object.keys(sh.rowH).map((k) => Number(k) + 1);
  const n = Math.max(dims().rows, from + count, to, maxFmtIndex(sh, 0) + 1, ...keys, mergeIndex(sh).maxR + 1, noteExtent(sh).r + 1);
  const order = [];
  for (let i = 0; i < n; i++) if (i < from || i >= from + count) order.push(i);
  const insertAt = to > from ? to - count : to;
  const block = Array.from({ length: count }, (_, i) => from + i);
  order.splice(insertAt, 0, ...block);
  const inv = [];
  order.forEach((o, i) => { inv[o] = i; });
  const merges = permuteMerges(sh, 'r', inv);
  if (!merges) { showStatus('Birleştirilmiş hücreleri bölecek taşıma yapılamaz', 3000); return -1; }
  beginOp();
  sh.merges = merges; touchMerges();
  sh.data = order.map((o) => sh.data[o] || []);
  sh.rowH = permuteMap(sh.rowH, order);
  permuteViewState(sh, 'r', order);
  remapFmt(sh, (r, c) => [inv[r] === undefined ? r : inv[r], c]);
  setDirty(true); invalidateCalc();
  return insertAt;
}

// ===================== Excel editörü: formül hesaplama =====================
// Motor sayfa bilinçlidir: bir hücre (sayfa dizini si, satır r, sütun c) üçlüsüyle adreslenir.
// calcCache anahtarı: `${si}!${r},${c}`; döngü tespiti (stack) aynı anahtarı kullanır, sayfalar arası da çalışır.
// Aralık değeri: { cells: [[...], ...] } (satır × sütun, 2B). Başvurular `A1`, `Sayfa2!A1`, `'Sayfa adı'!A1:B5` olabilir.

const calcCache = new Map();
let calcDirty = false;
let cfCache = null; // koşullu biçim değerlendirme önbelleği (bkz. "Koşullu biçimlendirme")
function invalidateCalc() { calcCache.clear(); calcDirty = true; cfCache = null; }

class CalcError extends Error { constructor(code) { super(code); this.code = code; } }
const ERR = (code) => ({ err: code });
const isErr = (v) => !!v && typeof v === 'object' && 'err' in v;
const isRange = (v) => !!v && typeof v === 'object' && 'cells' in v;

// Türkçe ad => İngilizce (dosyadaki) ad
const FUNC_ALIASES = {
  TOPLA: 'SUM', ORTALAMA: 'AVERAGE', MİN: 'MIN', MAK: 'MAX', MAKS: 'MAX', SAY: 'COUNT', BAĞ_DEĞ_DOLU_SAY: 'COUNTA',
  YUVARLA: 'ROUND', MUTLAK: 'ABS', KAREKÖK: 'SQRT', ÇARPIM: 'PRODUCT', EĞER: 'IF', UZUNLUK: 'LEN', BİRLEŞTİR: 'CONCAT',
  BUGÜN: 'TODAY', KUVVET: 'POWER', MOD: 'MOD', TAMSAYI: 'INT', VE: 'AND', YADA: 'OR', DEĞİL: 'NOT',
  // arama ve koşullu işlevler
  DÜŞEYARA: 'VLOOKUP', YATAYARA: 'HLOOKUP', İNDİS: 'INDEX', KAÇINCI: 'MATCH', ETOPLA: 'SUMIF', EĞERSAY: 'COUNTIF',
  EĞERORTALAMA: 'AVERAGEIF', ÇOKETOPLA: 'SUMIFS', ÇOKEĞERSAY: 'COUNTIFS', EĞERHATA: 'IFERROR',
  // metin, tarih ve bilgi işlevleri
  SOLDAN: 'LEFT', SAĞDAN: 'RIGHT', PARÇAAL: 'MID', BÜYÜKHARF: 'UPPER', KÜÇÜKHARF: 'LOWER', 'YAZIM.DÜZENİ': 'PROPER',
  KIRP: 'TRIM', BUL: 'FIND', MBUL: 'SEARCH', YERİNEKOY: 'SUBSTITUTE', METNEÇEVİR: 'TEXT', SAYIYAÇEVİR: 'VALUE',
  YIL: 'YEAR', AY: 'MONTH', GÜN: 'DAY', TARİH: 'DATE', ŞİMDİ: 'NOW', HAFTANINGÜNÜ: 'WEEKDAY',
  AŞAĞIYUVARLA: 'ROUNDDOWN', YUKARIYUVARLA: 'ROUNDUP', BOŞLUKSAY: 'COUNTBLANK',
  EBOŞSA: 'ISBLANK', ESAYIYSA: 'ISNUMBER', EMETİNSE: 'ISTEXT',
};
// İşlev adı eşleştirme: büyük/küçük harf ve İ/I farkı gözetilmez (indis, İNDİS, INDEX hepsi bulunur)
const normFn = (s) => String(s).toLocaleUpperCase('tr-TR').replace(/İ/g, 'I');
const FUNC_ALIAS_N = {};
Object.entries(FUNC_ALIASES).forEach(([k, v]) => { FUNC_ALIAS_N[normFn(k)] = v; });
const canonFn = (name) => { const n = normFn(name); return FUNC_ALIAS_N[n] || n; };

// Büyük/küçük harf duyarsız karşılaştırma için katlama (İ, I, ı => i)
const ciFold = (s) => String(s).replace(/[İIı]/g, 'i').toLowerCase();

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
// Aralığı 2B diziye çevirir (tek değer => 1×1); hata değerini fırlatır
function asRange(v) {
  if (isRange(v)) return v.cells;
  if (isErr(v)) throw new CalcError(v.err);
  return [[v]];
}
function toNum(v) {
  v = scalar(v);
  if (isErr(v)) throw new CalcError(v.err);
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = parseNum(v);
  if (n === null) {
    const d = parseDateText(v);
    if (d !== null) return d; // tarih metni => gün sayısı (Excel seri numarası)
    throw new CalcError('#DEĞER!');
  }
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

// ---- Tarih: hücrelerde "gg.aa.yyyy" metni; hesaplarda Excel seri numarası (1899-12-30'dan gün sayısı) ----

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const dateSerial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - EXCEL_EPOCH) / 864e5);
const serialDate = (n) => new Date(EXCEL_EPOCH + Math.floor(n) * 864e5);
const pad2 = (n) => String(n).padStart(2, '0');
function serialToText(n) {
  const d = serialDate(n);
  if (isNaN(d)) throw new CalcError('#SAYI!');
  return `${pad2(d.getUTCDate())}.${pad2(d.getUTCMonth() + 1)}.${String(d.getUTCFullYear()).padStart(4, '0')}`;
}
// "gg.aa.yyyy" (ya da gg/aa/yyyy, yyyy-aa-gg; sonda saat olabilir) => seri numara; tarih değilse null
function parseDateText(s) {
  if (typeof s !== 'string') return null;
  const t = s.trim();
  let y, m, d, mt;
  if ((mt = /^(\d{1,2})[./](\d{1,2})[./](\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/.exec(t))) { d = +mt[1]; m = +mt[2]; y = +mt[3]; }
  else if ((mt = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]\d{1,2}:\d{2}(?::\d{2})?)?$/.exec(t))) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else return null;
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCMonth() !== m - 1) return null; // 31.02 gibi
  return dateSerial(y, m, d);
}
const MONTHS_TR = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
const DAYS_TR = ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'];

// METNEÇEVİR(değer; biçim): tarih ("gg.aa.yyyy") ve sayı ("0,00", "#.##0", "%") biçimleri
function textFormat(v, fmt) {
  v = scalar(v);
  if (isErr(v)) throw new CalcError(v.err);
  if (typeof v === 'string' && parseNum(v) === null && parseDateText(v) === null) return v;
  if (/[yYgGdDaAmM]/.test(fmt) && !/[0#]/.test(fmt)) {
    const d = serialDate(toNum(v));
    if (isNaN(d)) throw new CalcError('#SAYI!');
    const Y = d.getUTCFullYear(), M = d.getUTCMonth(), D = d.getUTCDate(), W = d.getUTCDay();
    return fmt.replace(/yyyy|yy|mmmm|aaaa|mmm|aaa|dddd|gggg|ddd|ggg|dd|gg|mm|aa/gi, (tok) => {
      switch (tok.toLowerCase()) {
        case 'yyyy': return String(Y).padStart(4, '0');
        case 'yy': return pad2(Y % 100);
        case 'mmmm': case 'aaaa': return MONTHS_TR[M];
        case 'mmm': case 'aaa': return MONTHS_TR[M].slice(0, 3);
        case 'dddd': case 'gggg': return DAYS_TR[W];
        case 'ddd': case 'ggg': return DAYS_TR[W].slice(0, 3);
        case 'dd': case 'gg': return pad2(D);
        default: return pad2(M + 1); // mm, aa
      }
    });
  }
  const x = toNum(v);
  const f = fmt.replace(/"/g, '');
  const m = /[#0][#0.,]*[#0]|[#0]/.exec(f);
  if (!m) return f.includes('%') ? textFormat(v, f.replace('%', '0%')) : f; // yalnızca "%" => "0%"
  const p = m[0];
  const lastComma = p.lastIndexOf(','), lastDot = p.lastIndexOf('.');
  let dec = ',', thou = '.';
  if (lastComma >= 0 && lastDot > lastComma) { dec = '.'; thou = ','; } // "#,##0.00" (İngilizce yazım)
  else if (lastDot >= 0 && lastComma < 0 && !/^[#0]*\.[#0]{3}$/.test(p)) { dec = '.'; thou = ','; } // "0.00"; "#.##0" binlik kalır
  const di = p.lastIndexOf(dec);
  const intPart = di >= 0 ? p.slice(0, di) : p;
  const decPart = di >= 0 ? p.slice(di + 1) : '';
  const decimals = decPart.length, minDec = (decPart.match(/0/g) || []).length;
  const useThou = intPart.includes(thou), minInt = (intPart.match(/0/g) || []).length;
  const val = f.includes('%') ? x * 100 : x;
  const mult = 10 ** decimals;
  const rounded = Math.round((Math.abs(val) + 1e-12) * mult) / mult;
  let [ip, dp = ''] = rounded.toFixed(decimals).split('.');
  while (dp.length > minDec && dp.endsWith('0')) dp = dp.slice(0, -1);
  ip = ip.padStart(minInt, '0');
  if (useThou) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const body = (val < 0 && rounded !== 0 ? '-' : '') + ip + (dp ? ',' + dp : '');
  return f.slice(0, m.index) + body + f.slice(m.index + p.length);
}

// ---- Ölçütler (EĞERSAY, ETOPLA...) ve arama ----

const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
// Joker: * (herhangi), ? (tek karakter), ~ (kaçış); büyük/küçük harf duyarsız (katlanmış metinle)
function wildcardSource(pat) {
  let re = '';
  for (let i = 0; i < pat.length; i++) {
    const ch = pat[i];
    if (ch === '~' && i + 1 < pat.length) re += escRe(pat[++i]);
    else if (ch === '*') re += '[\\s\\S]*';
    else if (ch === '?') re += '[\\s\\S]';
    else re += escRe(ch);
  }
  return re;
}
const isBlank = (v) => v === null || v === undefined || v === '';

// Ölçüt => (hücreDeğeri) => boolean
function makeCriteria(crit) {
  crit = scalar(crit);
  if (isErr(crit)) throw new CalcError(crit.err);
  if (typeof crit === 'number') return (v) => typeof v === 'number' && v === crit;
  if (typeof crit === 'boolean') return (v) => v === crit;
  let s = crit === null || crit === undefined ? '' : String(crit);
  let op = '=';
  const m = /^(<=|>=|<>|<|>|=)/.exec(s);
  if (m) { op = m[1]; s = s.slice(op.length); }
  const cmp = (c) => (op === '=' ? c === 0 : op === '<>' ? c !== 0 : op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0);
  const n = s === '' ? null : parseNum(s);
  const dn = n === null && s !== '' ? parseDateText(s) : null;
  if (n !== null || dn !== null) {
    const target = n !== null ? n : dn;
    return (v) => {
      if (isErr(v)) return op === '<>';
      let x = null;
      if (typeof v === 'number') x = v;
      else if (typeof v === 'string') { x = parseNum(v); if (x === null) x = parseDateText(v); }
      if (x === null) return op === '<>';
      return cmp(x === target ? 0 : x < target ? -1 : 1);
    };
  }
  if (s === '') {
    if (op === '=') return (v) => isBlank(v);
    if (op === '<>') return (v) => !isBlank(v) && !isErr(v);
    return () => false;
  }
  const f = ciFold(s);
  if (op === '=' || op === '<>') {
    const re = new RegExp('^' + wildcardSource(f) + '$');
    return (v) => {
      let hit = false;
      if (typeof v === 'string') hit = re.test(ciFold(v));
      else if (typeof v === 'boolean') hit = re.test(ciFold(v ? 'DOĞRU' : 'YANLIŞ'));
      return op === '=' ? hit : !hit;
    };
  }
  return (v) => typeof v === 'string' && cmp(ciFold(v) < f ? -1 : ciFold(v) > f ? 1 : 0);
}

// Tam eşleşme (DÜŞEYARA, KAÇINCI): sayı = sayı; metin büyük/küçük harf duyarsız, joker destekli
function eqMatcher(key) {
  if (typeof key === 'number' || typeof key === 'boolean') return (v) => v === key;
  const f = ciFold(toStr(key));
  const re = /[*?~]/.test(f) ? new RegExp('^' + wildcardSource(f) + '$') : null;
  return (v) => typeof v === 'string' && (re ? re.test(ciFold(v)) : ciFold(v) === f);
}
// Sıralı arama için karşılaştırma: a<b => -1; aynı türde değilse null
function cmpLookup(a, b) {
  if (typeof a === 'number' && typeof b === 'number') return a < b ? -1 : a > b ? 1 : 0;
  if (typeof a === 'string' && typeof b === 'string') { const x = ciFold(a), y = ciFold(b); return x < y ? -1 : x > y ? 1 : 0; }
  return null;
}
// type: 0 tam, 1 küçük/eşit en büyük (artan sıralı), -1 büyük/eşit en küçük (azalan sıralı). Bulunamazsa -1
function lookupIndex(key, arr, type) {
  key = scalar(key);
  if (isErr(key)) throw new CalcError(key.err);
  if (isBlank(key)) return -1;
  if (type === 0) { const eq = eqMatcher(key); return arr.findIndex((v) => eq(v)); }
  let best = -1;
  for (let i = 0; i < arr.length; i++) {
    const c = cmpLookup(arr[i], key);
    if (c === null) continue;
    if (type > 0 ? c <= 0 : c >= 0) best = i; else break;
  }
  return best;
}
const blankToZero = (v) => (v === null || v === undefined ? 0 : v);

// Ölçüt aralığı + ölçüt çiftlerini sağlayan hücrelerin (i,j) listesi
function critMatches(pairs, h, w) {
  const preds = pairs.map(([rng, crit]) => ({ cells: asRange(rng), pred: makeCriteria(crit) }));
  preds.forEach((p) => { if (p.cells.length !== h || p.cells[0].length !== w) throw new CalcError('#DEĞER!'); });
  const out = [];
  for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) if (preds.every((p) => p.pred(p.cells[i][j]))) out.push([i, j]);
  return out;
}
// Toplanacak hücre değeri (sayı değilse null); hata değeri yayılır
function sumCell(cells, i, j) {
  const x = cells[i] && cells[i][j];
  if (isErr(x)) throw new CalcError(x.err);
  return typeof x === 'number' ? x : null;
}

const textArg = (a, i, def) => (a.length > i ? toStr(a[i]) : def);
function countArg(v, def) {
  if (v === undefined) return def;
  const n = Math.trunc(toNum(v));
  if (n < 0) throw new CalcError('#DEĞER!');
  return n;
}
function roundDir(a, up) {
  const x = toNum(a[0]); const d = a.length > 1 ? Math.trunc(toNum(a[1])) : 0;
  const m = 10 ** d;
  const p = Math.round(Math.abs(x) * m * 1e8) / 1e8;
  return Math.sign(x) * (up ? Math.ceil(p) : Math.floor(p)) / m;
}
function nowText() { const d = new Date(); return `${pad2(d.getDate())}.${pad2(d.getMonth() + 1)}.${d.getFullYear()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`; }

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
  // EĞER ve EĞERHATA bağımsız değişkenleri hata yakalayarak değerlendirilir (yalnızca seçilen dal hata verir)
  IF: (a) => (truthy(a[0]) ? (a.length > 1 ? scalar(a[1]) : true) : (a.length > 2 ? scalar(a[2]) : false)),
  IFERROR: (a) => { const v = isRange(a[0]) ? scalar(a[0]) : a[0]; return isErr(v) ? scalar(a[1]) : v; },
  AND: (a) => flatten(a).every((v) => truthy(v)),
  OR: (a) => flatten(a).some((v) => truthy(v)),
  NOT: (a) => !truthy(a[0]),
  LEN: (a) => toStr(a[0]).length,
  CONCAT: (a) => flatten(a).map((v) => toStr(v)).join(''),
  CONCATENATE: (a) => flatten(a).map((v) => toStr(v)).join(''),
  TODAY: () => { const d = new Date(); return `${pad2(d.getDate())}.${pad2(d.getMonth() + 1)}.${d.getFullYear()}`; },
  NOW: () => nowText(),

  // --- Arama ---
  VLOOKUP: (a) => {
    const t = asRange(a[1]);
    const col = Math.trunc(toNum(a[2]));
    if (col < 1) throw new CalcError('#DEĞER!');
    if (col > t[0].length) throw new CalcError('#BAŞV!');
    const approx = a.length > 3 ? truthy(a[3]) : true;
    const i = lookupIndex(a[0], t.map((row) => row[0]), approx ? 1 : 0);
    if (i < 0) throw new CalcError('#YOK');
    return blankToZero(t[i][col - 1]);
  },
  HLOOKUP: (a) => {
    const t = asRange(a[1]);
    const row = Math.trunc(toNum(a[2]));
    if (row < 1) throw new CalcError('#DEĞER!');
    if (row > t.length) throw new CalcError('#BAŞV!');
    const approx = a.length > 3 ? truthy(a[3]) : true;
    const j = lookupIndex(a[0], t[0], approx ? 1 : 0);
    if (j < 0) throw new CalcError('#YOK');
    return blankToZero(t[row - 1][j]);
  },
  INDEX: (a) => {
    const t = asRange(a[0]);
    let r = a.length > 1 ? Math.trunc(toNum(a[1])) : 0;
    let c = a.length > 2 ? Math.trunc(toNum(a[2])) : 0;
    if (a.length === 2 && t.length === 1 && t[0].length > 1) { c = r; r = 1; } // tek satırlık dizi: ikinci değer sütun
    if (t[0].length === 1 && c === 0) c = 1;
    if (t.length === 1 && r === 0 && a.length > 2) r = 1;
    if (r < 0 || c < 0 || r > t.length || c > t[0].length) throw new CalcError('#BAŞV!');
    if (r === 0 && c === 0) return { cells: t };
    if (r === 0) return { cells: t.map((row) => [row[c - 1]]) };
    if (c === 0) return { cells: [t[r - 1]] };
    return blankToZero(t[r - 1][c - 1]);
  },
  MATCH: (a) => {
    const type = a.length > 2 ? Math.sign(toNum(a[2])) : 1;
    const i = lookupIndex(a[0], flatten([a[1]]), type);
    if (i < 0) throw new CalcError('#YOK');
    return i + 1;
  },

  // --- Koşullu işlevler ---
  COUNTIF: (a) => { const pred = makeCriteria(a[1]); return flatten([a[0]]).filter((v) => pred(v)).length; },
  SUMIF: (a) => {
    const rng = asRange(a[0]); const sr = a.length > 2 ? asRange(a[2]) : rng;
    return critMatches([[a[0], a[1]]], rng.length, rng[0].length).reduce((s, [i, j]) => s + (sumCell(sr, i, j) || 0), 0);
  },
  AVERAGEIF: (a) => {
    const rng = asRange(a[0]); const sr = a.length > 2 ? asRange(a[2]) : rng;
    const vals = critMatches([[a[0], a[1]]], rng.length, rng[0].length).map(([i, j]) => sumCell(sr, i, j)).filter((x) => x !== null);
    if (!vals.length) throw new CalcError('#SAYI/0!');
    return vals.reduce((s, x) => s + x, 0) / vals.length;
  },
  SUMIFS: (a) => {
    if (a.length < 3 || a.length % 2 === 0) throw new CalcError('#DEĞER!');
    const sr = asRange(a[0]);
    const pairs = [];
    for (let k = 1; k < a.length; k += 2) pairs.push([a[k], a[k + 1]]);
    return critMatches(pairs, sr.length, sr[0].length).reduce((s, [i, j]) => s + (sumCell(sr, i, j) || 0), 0);
  },
  COUNTIFS: (a) => {
    if (a.length < 2 || a.length % 2 === 1) throw new CalcError('#DEĞER!');
    const first = asRange(a[0]);
    const pairs = [];
    for (let k = 0; k < a.length; k += 2) pairs.push([a[k], a[k + 1]]);
    return critMatches(pairs, first.length, first[0].length).length;
  },
  COUNTBLANK: (a) => flatten(a).filter((v) => isBlank(v)).length,

  // --- Metin ---
  LEFT: (a) => toStr(a[0]).slice(0, countArg(a[1], 1)),
  RIGHT: (a) => { const s = toStr(a[0]); const n = countArg(a[1], 1); return n === 0 ? '' : s.slice(-n); },
  MID: (a) => {
    const s = toStr(a[0]); const st = Math.trunc(toNum(a[1])); const n = countArg(a[2], 0);
    if (st < 1) throw new CalcError('#DEĞER!');
    return s.substr(st - 1, n);
  },
  UPPER: (a) => toStr(a[0]).toLocaleUpperCase('tr-TR'),
  LOWER: (a) => toStr(a[0]).toLocaleLowerCase('tr-TR'),
  PROPER: (a) => toStr(a[0]).replace(/\p{L}+/gu, (w) => w[0].toLocaleUpperCase('tr-TR') + w.slice(1).toLocaleLowerCase('tr-TR')),
  TRIM: (a) => toStr(a[0]).trim().replace(/\s+/g, ' '),
  FIND: (a) => {
    const f = toStr(a[0]), s = toStr(a[1]); const st = a.length > 2 ? Math.trunc(toNum(a[2])) : 1;
    if (st < 1 || st > s.length + 1) throw new CalcError('#DEĞER!');
    const i = s.indexOf(f, st - 1);
    if (i < 0) throw new CalcError('#DEĞER!');
    return i + 1;
  },
  SEARCH: (a) => {
    const f = ciFold(toStr(a[0])), s = ciFold(toStr(a[1])); const st = a.length > 2 ? Math.trunc(toNum(a[2])) : 1;
    if (st < 1 || st > s.length + 1) throw new CalcError('#DEĞER!');
    const m = new RegExp(wildcardSource(f)).exec(s.slice(st - 1));
    if (!m) throw new CalcError('#DEĞER!');
    return m.index + st;
  },
  SUBSTITUTE: (a) => {
    const s = toStr(a[0]), oldT = toStr(a[1]), newT = toStr(a[2]);
    if (oldT === '') return s;
    if (a.length > 3) {
      const n = Math.trunc(toNum(a[3]));
      if (n < 1) throw new CalcError('#DEĞER!');
      let idx = -1;
      for (let k = 0; k < n; k++) { idx = s.indexOf(oldT, idx + 1); if (idx < 0) return s; }
      return s.slice(0, idx) + newT + s.slice(idx + oldT.length);
    }
    return s.split(oldT).join(newT);
  },
  TEXT: (a) => textFormat(a[0], toStr(a[1])),
  VALUE: (a) => {
    const v = scalar(a[0]);
    if (isErr(v)) throw new CalcError(v.err);
    if (typeof v === 'number') return v;
    if (isBlank(v)) return 0;
    const s = String(v);
    const n = parseNum(s);
    if (n !== null) return n;
    const d = parseDateText(s);
    if (d !== null) return d;
    throw new CalcError('#DEĞER!');
  },

  // --- Tarih ---
  YEAR: (a) => serialDate(toNum(a[0])).getUTCFullYear(),
  MONTH: (a) => serialDate(toNum(a[0])).getUTCMonth() + 1,
  DAY: (a) => serialDate(toNum(a[0])).getUTCDate(),
  DATE: (a) => serialToText(dateSerial(Math.trunc(toNum(a[0])), Math.trunc(toNum(a[1])), Math.trunc(toNum(a[2])))),
  WEEKDAY: (a) => {
    const dow = serialDate(toNum(a[0])).getUTCDay(); // 0 = Pazar
    const type = a.length > 1 ? Math.trunc(toNum(a[1])) : 1;
    if (type === 1) return dow + 1;
    if (type === 2) return ((dow + 6) % 7) + 1;
    if (type === 3) return (dow + 6) % 7;
    throw new CalcError('#SAYI!');
  },

  // --- Yuvarlama ve bilgi ---
  ROUNDDOWN: (a) => roundDir(a, false),
  ROUNDUP: (a) => roundDir(a, true),
  ISBLANK: (a) => { const v = scalar(a[0]); return v === null || v === undefined; },
  ISNUMBER: (a) => typeof scalar(a[0]) === 'number',
  ISTEXT: (a) => typeof scalar(a[0]) === 'string',
};

// ---- Sayfa adları ----

// Sayfa adından dizin (büyük/küçük harf duyarsız); yoksa -1
function sheetIndexByName(name) {
  const f = ciFold(name);
  return state.sheets.findIndex((s) => ciFold(s.name) === f);
}
const quoteSheetRef = (n) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${String(n).replace(/'/g, "''")}'`);

// Formül metnindeki sayfa önekli başvuruları (tırnak içi metinler hariç) dönüştürür.
// cb(sayfaAdı, başvuruMetni) => yeni metin | null (değişmez)
const SHEET_REF_RE = (() => {
  const pre = "(?:'(?:[^']|'')+'|[A-Za-zÀ-ɏ_][A-Za-z0-9_.À-ɏ]*)!";
  const ref = '\\$?[A-Za-z]{1,3}\\$?\\d+';
  return new RegExp(`(${pre})(${ref}(?::(?:${pre})?${ref})?)`, 'g');
})();
function unquoteSheetPrefix(p) {
  const n = p.slice(0, -1);
  return n.startsWith("'") ? n.slice(1, -1).replace(/''/g, "'") : n;
}
function rewriteSheetRefs(raw, cb) {
  return raw.split(/("[^"]*")/).map((part) => {
    if (part.startsWith('"')) return part;
    return part.replace(SHEET_REF_RE, (m, pre, rest) => {
      const res = cb(unquoteSheetPrefix(pre), rest.replace(/:(?:'(?:[^']|'')+'|[A-Za-zÀ-ɏ_][A-Za-z0-9_.À-ɏ]*)!/, ':'));
      return res === null ? m : res;
    });
  }).join('');
}
// Sayfa yeniden adlandırılınca tüm formüllerdeki (ve açılır liste aralıklarındaki) başvuruları güncelle
function renameSheetRefs(oldName, newName) {
  const f = ciFold(oldName);
  state.sheets.forEach((s) => {
    s.data.forEach((row) => row.forEach((v, c) => {
      if (!isFormula(v)) return;
      const nv = rewriteSheetRefs(v, (n, rest) => (ciFold(n) === f ? `${quoteSheetRef(newName)}!${rest}` : null));
      if (nv !== v) row[c] = nv;
    }));
    (s.validations || []).forEach((dv) => {
      if (!dv || typeof dv.range !== 'string') return;
      const mt = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.*)$/.exec(dv.range);
      if (mt && ciFold((mt[1] || mt[2]).replace(/''/g, "'")) === f) dv.range = `${quoteSheetRef(newName)}!${mt[3]}`;
    });
  });
  invalidateCalc();
}
// Sayfa silinirken ona yapılan başvurular #BAŞV! olur
function dropSheetRefs(name) {
  const f = ciFold(name);
  state.sheets.forEach((s) => {
    s.data.forEach((row) => row.forEach((v, c) => {
      if (!isFormula(v)) return;
      const nv = rewriteSheetRefs(v, (n) => (ciFold(n) === f ? '#BAŞV!' : null));
      if (nv !== v) row[c] = nv;
    }));
  });
  invalidateCalc();
}

// ---- Ayrıştırma ve değerlendirme ----

const ERR_LITERALS = {
  '#BAŞV!': '#BAŞV!', '#REF!': '#BAŞV!', '#YOK': '#YOK', '#N/A': '#YOK', '#DEĞER!': '#DEĞER!', '#VALUE!': '#DEĞER!',
  '#SAYI/0!': '#SAYI/0!', '#DIV/0!': '#SAYI/0!', '#SAYI!': '#SAYI!', '#NUM!': '#SAYI!', '#AD?': '#AD?', '#NAME?': '#AD?',
  '#DÖNGÜ!': '#DÖNGÜ!', '#BOŞ!': '#BOŞ!', '#NULL!': '#BOŞ!',
};
const ERR_LITERAL_RE = /#(?:BAŞV!|REF!|YOK|N\/A|DEĞER!|VALUE!|SAYI\/0!|DIV\/0!|SAYI!|NUM!|AD\?|NAME\?|DÖNGÜ!|BOŞ!|NULL!)/iy;
const REF_RE = /\$?[A-Za-z]{1,3}\$?\d+/y;

function tokenize(src) {
  const toks = [];
  let i = 0;
  // `!` sonrasındaki hücre başvurusunu oku
  const readSheetRef = (sheet) => {
    REF_RE.lastIndex = i;
    const m = REF_RE.exec(src);
    if (!m) throw new CalcError('#AD?');
    i += m[0].length;
    toks.push({ t: 'ref', v: m[0].toUpperCase(), sheet });
  };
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
    if (ch === "'") { // 'Sayfa adı'!A1
      let j = i + 1, s = '';
      while (j < src.length) {
        if (src[j] === "'") { if (src[j + 1] === "'") { s += "'"; j += 2; continue; } break; }
        s += src[j++];
      }
      if (src[j] !== "'" || src[j + 1] !== '!') throw new CalcError('#HATA!');
      i = j + 2;
      readSheetRef(s);
      continue;
    }
    if (ch === '#') {
      ERR_LITERAL_RE.lastIndex = i;
      const m = ERR_LITERAL_RE.exec(src);
      if (!m) throw new CalcError('#HATA!');
      toks.push({ t: 'err', v: ERR_LITERALS[m[0].toUpperCase()] || m[0] });
      i += m[0].length; continue;
    }
    if (/[A-Za-z_$À-ɏİıŞşĞğ]/.test(ch)) {
      let j = i;
      while (j < src.length && /[A-Za-z0-9_$.À-ɏİıŞşĞğ]/.test(src[j])) j++;
      const w = src.slice(i, j);
      i = j;
      if (src[i] === '!') { i++; readSheetRef(w); continue; } // Sayfa2!A1
      let k = i;
      while (src[k] === ' ') k++;
      if (src[k] === '(') { toks.push({ t: 'fn', v: w }); i = k; continue; }
      if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(w)) { toks.push({ t: 'ref', v: w.toUpperCase(), sheet: null }); continue; }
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

// src: '=' olmadan formül metni; si: formülün bulunduğu sayfanın dizini
function evaluate(src, stack, si = state.activeSheet) {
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
      let x, y;
      const da = typeof a === 'string' ? parseDateText(a) : null, db = typeof b === 'string' ? parseDateText(b) : null;
      if (da !== null && db !== null) { x = da; y = db; }
      else if (typeof a === 'number' || typeof b === 'number' || a === null || b === null || a === '' || b === '') { x = toNum(a); y = toNum(b); }
      else { x = ciFold(toStr(a)); y = ciFold(toStr(b)); }
      left = op === '=' ? x === y : op === '<>' ? x !== y : op === '<' ? x < y : op === '>' ? x > y : op === '<=' ? x <= y : x >= y;
    }
    return left;
  }
  function parseConcat() {
    let left = parseAdd();
    while (isOp('&')) { next(); const right = parseAdd(); left = toStr(left) + toStr(right); }
    return left;
  }
  // Tarih metni ± sayı => tarih metni; tarih − tarih => gün farkı; diğer durumlarda sayısal toplama/çıkarma
  function addSub(op, left, right) {
    const a = scalar(left), b = scalar(right);
    const da = typeof a === 'string' ? parseDateText(a) : null, db = typeof b === 'string' ? parseDateText(b) : null;
    if (op === '-' && da !== null && db !== null) return da - db;
    if (da !== null && db === null) return serialToText(op === '+' ? da + toNum(b) : da - toNum(b));
    if (op === '+' && db !== null && da === null && typeof a === 'number') return serialToText(db + a);
    return op === '+' ? toNum(a) + toNum(b) : toNum(a) - toNum(b);
  }
  function parseAdd() {
    let left = parseMul();
    while (isOp('+') || isOp('-')) {
      const op = next().v;
      const right = parseMul();
      left = addSub(op, left, right);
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
  function sheetOf(tok) {
    if (!tok.sheet) return si;
    const k = sheetIndexByName(tok.sheet);
    if (k < 0) throw new CalcError('#BAŞV!');
    return k;
  }
  function parsePrimary() {
    const t = next();
    if (!t) throw new CalcError('#HATA!');
    if (t.t === 'num' || t.t === 'str' || t.t === 'bool') return t.v;
    if (t.t === 'err') return ERR(t.v);
    if (t.t === 'ref') {
      const a = refToRC(t.v);
      const ti = sheetOf(t);
      if (isOp(':')) {
        next();
        const t2 = next();
        if (!t2 || t2.t !== 'ref') throw new CalcError('#HATA!');
        if (t2.sheet && sheetOf(t2) !== ti) throw new CalcError('#DEĞER!');
        const b = refToRC(t2.v);
        const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > 200000) throw new CalcError('#DEĞER!');
        const cells = [];
        for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(cellValue(ti, r, c, stack)); cells.push(row); }
        return { cells };
      }
      return cellValue(ti, a.r, a.c, stack);
    }
    if (t.t === 'fn') {
      next(); // '('
      const name = canonFn(t.v);
      const lazy = name === 'IF' || name === 'IFERROR';
      const args = [];
      if (!isOp(')')) {
        for (;;) {
          if (lazy) {
            // hata veren dal değer olarak taşınır; yalnızca kullanılırsa sonucu etkiler
            try { args.push(parseCompare()); } catch (e) {
              if (!(e instanceof CalcError) || e.code === '#HATA!') throw e;
              args.push(ERR(e.code));
            }
          } else args.push(parseCompare());
          if (isOp(';') || isOp(',')) { next(); continue; }
          break;
        }
      }
      if (!isOp(')')) throw new CalcError('#HATA!');
      next();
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
function cellValue(si, r, c, stack) {
  const data = state.sheets[si].data;
  const raw = (data[r] && data[r][c]) || '';
  if (isFormula(raw)) return calcValue(r, c, stack, si);
  if (raw === '') return null;
  const n = parseNum(raw);
  return n === null ? raw : n;
}

function calcValue(r, c, stack = new Set(), si = state.activeSheet) {
  const k = `${si}!${r},${c}`;
  if (calcCache.has(k)) return calcCache.get(k);
  if (stack.has(k)) return ERR('#DÖNGÜ!');
  const raw = (state.sheets[si].data[r] && state.sheets[si].data[r][c]) || '';
  stack.add(k);
  let v;
  try { v = evaluate(raw.slice(1), stack, si); } catch (e) { v = ERR(e instanceof CalcError ? e.code : '#HATA!'); }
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

// Formüldeki göreli başvuruları (dr, dc) kadar kaydırır; $ sabitleri korur. Sayfa önekleri ve metinler korunur.
function shiftFormula(raw, dr, dc) {
  if (!isFormula(raw) || (dr === 0 && dc === 0)) return raw;
  let out = '';
  const re = /(?<![A-Za-z0-9_.À-ɏ])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!À-ɏ])/g;
  // Tırnak içi metinleri ve 'Sayfa adı'! öneklerini koru
  const parts = raw.split(/("[^"]*"|'(?:[^']|'')+'!)/);
  parts.forEach((part) => {
    if (part.startsWith('"') || part.startsWith("'")) { out += part; return; }
    out += part.replace(re, (m, d1, col, d2, row) => {
      let c = colIndex(col), r = Number(row) - 1;
      if (!d1) c += dc;
      if (!d2) r += dr;
      if (r < 0 || c < 0 || c >= 16384) return '#BAŞV!';
      return `${d1}${colName(c)}${d2}${r + 1}`;
    });
  });
  return out;
}

// Dosyaya yazılacak formül: Türkçe işlev adları İngilizce'ye, ';' ayırıcı ','ya, DOĞRU/YANLIŞ ve hata kodları İngilizce'ye
const FILE_ERRORS = { '#BAŞV!': '#REF!', '#YOK': '#N/A', '#DEĞER!': '#VALUE!', '#SAYI/0!': '#DIV/0!', '#SAYI!': '#NUM!', '#AD?': '#NAME?', '#BOŞ!': '#NULL!' };
function toFileFormula(raw) {
  const parts = raw.split(/("[^"]*"|'(?:[^']|'')+'!)/);
  return parts.map((part) => {
    if (part.startsWith('"') || part.startsWith("'")) return part;
    return part
      .replace(/(?<![A-Za-z0-9_.À-ɏ])[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*(?=\s*\()/g, (m) => FUNC_ALIAS_N[normFn(m)] || m)
      .replace(/(?<![A-Za-z0-9_.À-ɏ!])(DOĞRU|YANLIŞ)(?![A-Za-z0-9_.(!À-ɏ])/gi, (m) => (normFn(m) === 'DOĞRU' ? 'TRUE' : 'FALSE'))
      .replace(/#(?:BAŞV!|YOK|DEĞER!|SAYI\/0!|SAYI!|AD\?|BOŞ!)/g, (m) => FILE_ERRORS[m] || m)
      .replace(/;/g, ',');
  }).join('');
}

// ===================== Excel editörü: çizim =====================

function applyCellStyle(td, f, numeric, r, c) {
  const s = td.style;
  s.fontWeight = f && f.b ? 'bold' : f && f.light ? '300' : '';
  s.fontStyle = f && f.i ? 'italic' : '';
  s.textDecoration = f ? [f.u ? 'underline' : '', f.s ? 'line-through' : ''].filter(Boolean).join(' ') : '';
  s.fontFamily = f && f.font ? `"${f.font}"` : '';
  s.fontSize = f && f.size ? `${f.size}pt` : '';
  s.color = f && f.color ? f.color : '';
  s.backgroundColor = f && f.fill ? f.fill : '';
  s.textAlign = f && f.align ? f.align : numeric ? 'right' : '';
  s.verticalAlign = f && (f.va === 'top' || f.va === 'middle') ? f.va : ''; // varsayılan: alt (Excel gibi)
  td.classList.toggle('wrap', !!(f && f.wrap) || td.textContent.includes('\n'));
  if (bordersOn && r !== undefined) {
    const e = edgeLevels(r, c);
    const side = (v) => (v ? `${v >= 2 ? 2 : 1}px solid ${BORDER_COLOR}` : '');
    s.borderRightColor = e.right ? BORDER_COLOR : ''; s.borderRightWidth = e.right >= 2 ? '2px' : '';
    s.borderBottomColor = e.bottom ? BORDER_COLOR : ''; s.borderBottomWidth = e.bottom >= 2 ? '2px' : '';
    s.borderLeft = side(e.left);
    s.borderTop = side(e.top);
  } else {
    s.borderColor = ''; s.borderWidth = ''; s.borderLeft = ''; s.borderTop = '';
  }
  // Koşullu biçimlendirme: hücrenin kendi biçiminin üstüne bindirilir (model fmt değişmez)
  if (r !== undefined) {
    const cf = cfStyleAt(r, c);
    if (cf) {
      if (cf.fill) s.backgroundColor = cf.fill;
      if (cf.color) s.color = cf.color;
      if (cf.b) s.fontWeight = 'bold';
      if (cf.i) s.fontStyle = 'italic';
      td.dataset.cf = cfSig(cf);
    } else if (td.dataset.cf !== undefined) delete td.dataset.cf;
  }
}

// Hücrenin gösterilecek metni biçimiyle (sayı biçimi dahil); (r, c) çapa hücre olmalı
function cellDisplayText(r, c) {
  const raw = getCell(r, c);
  const f = getFmt(r, c);
  const fx = isFormula(raw);
  const v = fx ? calcValue(r, c) : raw === '' ? null : (parseDateText(raw) !== null ? raw : (parseNum(raw) !== null ? parseNum(raw) : raw));
  if (f && f.nf && !isErr(v)) { const t = nfDisplay(f.nf, v); if (t !== null) return t; }
  return fx ? formatValue(v) : raw;
}
// Düzenlemeye girerken ham değer gösterilmeli mi (formül ya da biçimli görünen değer)
function showsDerived(r, c) {
  const f = getFmt(r, c);
  return isFormula(getCell(r, c)) || !!(f && f.nf && f.nf !== '@');
}

function renderCellContent(td, r, c, editing = false) {
  const raw = getCell(r, c);
  const f = getFmt(r, c);
  let show = raw;
  let numeric = isNumeric(raw);
  const fx = isFormula(raw);
  let v = null;
  if (fx) {
    if (editing) { show = raw; numeric = false; }
    else { v = calcValue(r, c); show = formatValue(v); numeric = typeof v === 'number'; }
  }
  if (!editing && f && f.nf) {
    const kind = nfKind(f.nf);
    if (kind === 'text' && !fx) numeric = false;
    else {
      const val = fx ? v : raw === '' ? null : (parseDateText(raw) !== null ? raw : (parseNum(raw) !== null ? parseNum(raw) : raw));
      const t = isErr(val) ? null : nfDisplay(f.nf, val);
      if (t !== null) { show = t; numeric = true; }
    }
  }
  if (td.textContent !== show) td.textContent = show;
  td.classList.toggle('fx', fx);
  applyCellStyle(td, f, numeric, r, c);
}

function renderGridOnly() {
  const { rows, cols } = dims();
  const sh = sheet();
  bordersOn = Object.values(sh.fmt).some((f) => f && f.border);
  const frag = document.createDocumentFragment();
  if (calcDirty) { calcCache.clear(); calcDirty = false; }
  const fz = effFreeze(sh);
  const fzR = fz ? fz.rows : 0, fzC = fz ? fz.cols : 0;
  const fl = sh.filter;
  const flOn = !!fl && (filterHasCriteria(fl) || Object.keys(fl.hidden).length > 0);
  let lastFzRow = -1, lastFzCol = -1;
  for (let r = 0; r < fzR; r++) if (!rowHidden(r, sh)) lastFzRow = r;
  for (let c = 0; c < fzC; c++) if (!colHidden(c, sh)) lastFzCol = c;

  // Sütun grubu: gizli sütunlar <col> üzerinden kapatılır (collapse); sütun genişlikleri başlık hücrelerinden gelir
  const colgroup = document.createElement('colgroup');
  colgroup.appendChild(document.createElement('col'));
  const leftOf = [];
  let total = ROW_HEAD_W;
  for (let c = 0; c < cols; c++) {
    const col = document.createElement('col');
    const hid = colHidden(c, sh);
    if (hid) col.className = 'hcol';
    colgroup.appendChild(col);
    leftOf[c] = total;
    if (!hid) total += colWidth(c);
  }
  frag.appendChild(colgroup);

  const thead = document.createElement('thead');
  const hr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'row-head corner';
  corner.style.width = `${ROW_HEAD_W}px`;
  hr.appendChild(corner);
  for (let c = 0; c < cols; c++) {
    const th = document.createElement('th');
    th.className = 'col-head';
    th.textContent = colName(c);
    th.dataset.c = c;
    th.style.width = `${colWidth(c)}px`;
    if (c < fzC) { th.classList.add('fc'); th.style.left = `${leftOf[c]}px`; }
    if (c === lastFzCol) th.classList.add('frz-r');
    if (!colHidden(c, sh)) {
      if (colHidden(c + 1, sh)) th.classList.add('hid-r'); // gizli sütun sınırı işareti
      if (c > 0 && colHidden(c - 1, sh)) th.classList.add('hid-l');
    }
    const rs = document.createElement('div');
    rs.className = 'rs-col';
    rs.title = 'Sürükle: genişlik · Çift tık: sığdır';
    th.appendChild(rs);
    hr.appendChild(th);
  }
  thead.appendChild(hr);
  frag.appendChild(thead);

  const tbody = document.createElement('tbody');
  const qrefs = sheetQueries(sh).filter((q) => q.ref).map((q) => ({ ...q.ref, h: q.headers }));
  const dvrefs = sheetValidations(sh).filter((v) => isListValidation(v)).map((v) => v.ref);
  const hasNotes = !!sh.notes && Object.keys(sh.notes).length > 0;
  for (let r = 0; r < rows; r++) {
    const tr = document.createElement('tr');
    tr.style.height = `${rowHeight(r)}px`;
    const rhid = rowHidden(r, sh);
    if (rhid) tr.classList.add('hrow');
    const rh = document.createElement('th');
    rh.className = 'row-head';
    rh.textContent = r + 1;
    rh.dataset.r = r;
    if (r < fzR) rh.classList.add('fr');
    if (r === lastFzRow) rh.classList.add('frz-b');
    if (fl && flOn && r > fl.ref.r1 && r <= fl.ref.r2) rh.classList.add('fl-on'); // süzgeçli aralıkta satır numaraları mavi
    if (!rhid) {
      if (rowHidden(r + 1, sh)) rh.classList.add('hid-b');
      if (r > 0 && rowHidden(r - 1, sh)) rh.classList.add('hid-t');
    }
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
      const mg = mergeAt(r, c);
      if (mg && (r !== mg.r1 || c !== mg.c1)) { td.classList.add('mcov'); td.contentEditable = 'false'; tr.appendChild(td); continue; } // birleşmenin kapsanan hücresi: gizli
      if (mg) { td.rowSpan = Math.min(mg.r2, rows - 1) - r + 1; td.colSpan = Math.min(mg.c2, cols - 1) - c + 1; td.classList.add('merged'); }
      if (r < fzR) td.classList.add('fr');
      if (c < fzC) { td.classList.add('fc'); td.style.left = `${leftOf[c]}px`; }
      if (r === lastFzRow) td.classList.add('frz-b');
      if (c === lastFzCol) td.classList.add('frz-r');
      renderCellContent(td, r, c);
      if (qrefs.length) {
        const g = qrefs.find((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
        if (g) { td.classList.add('qry'); if (g.h && r === g.r1) td.classList.add('qry-head'); }
      }
      if (dvrefs.length && dvrefs.some((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2)) td.classList.add('dv');
      if (hasNotes && sh.notes[`${r},${c}`]) td.classList.add('nt');
      if (fl && r === fl.ref.r1 && c >= fl.ref.c1 && c <= fl.ref.c2) { td.classList.add('flt'); if (fl.cols[c]) td.classList.add('flt-on'); }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  frag.appendChild(tbody);
  grid.style.width = `${total}px`;
  grid.innerHTML = '';
  grid.appendChild(frag);
  applyFreezeOffsets();
  updateFilterInfo();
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
    if (isCovered(r, c)) return;
    const td = cellEl(r, c);
    if (td && td !== active) renderCellContent(td, r, c);
  }));
  refreshCondAll();
  updateStats();
}

function refreshCell(r, c) {
  ({ r, c } = anchorOf(r, c)); // birleşmenin kapsanan hücresi => çapa
  const td = cellEl(r, c);
  if (td) renderCellContent(td, r, c, editing && td === document.activeElement && isFormula(getCell(r, c)));
}

// Kaydırma sona yaklaşınca ızgarayı büyüt (sonsuz tablo hissi)
gridWrap.addEventListener('scroll', () => {
  hidePopups(); // not kutusu da kapanır
  if (state.mode === 'excel') { positionFillHandle(); positionDvArrow(); } // dondurulmuş bölmenin altına giren hücrede gizlenir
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

// ===================== Sayfa sekmeleri =====================
// sheet.tabColor ('#rrggbb'), sheet.hidden ('hidden' | 'veryHidden'); sıra = state.sheets sırası (sürükleyerek değişir).
// Etkin sayfa hiçbir zaman gizli olmaz; en az bir sayfa görünür kalır.

const visibleSheetCount = () => state.sheets.filter((s) => !s.hidden).length;
// i'ye en yakın görünür sayfa (önce sağ/sol tercihi d yönünde)
function nearestVisibleSheet(i, d = -1) {
  for (let k = 0; k < state.sheets.length; k++) {
    for (const j of [i + d * k, i - d * k]) if (j >= 0 && j < state.sheets.length && !state.sheets[j].hidden) return j;
  }
  return 0;
}
function nextVisibleSheet(i, d) {
  for (let j = i + d; j >= 0 && j < state.sheets.length; j += d) if (!state.sheets[j].hidden) return j;
  return -1;
}

// Sekmeye geç (seçim sıfırlanır); sayfa dizinine bağlı açık pencereler kapanır
function goSheet(i) {
  closeFilterPanel();
  closeNoteEditor(true);
  hideNoteTip();
  state.activeSheet = i;
  state.sel = { r: 0, c: 0 };
  state.range = null;
  state.rangeEnd = null;
  invalidateCalc();
  renderTabs();
  renderGrid();
  refreshXlToolbar();
  if (find.open) runFind(null);
}

let tabDragged = false; // sürüklemeden sonra gelen click yok sayılsın

function renderTabs() {
  updateDataButton();
  sheetTabs.innerHTML = '';
  state.sheets.forEach((s, i) => {
    if (s.hidden) return;
    const b = document.createElement('button');
    b.textContent = s.name;
    b.dataset.i = i;
    b.title = 'Sürükle: sırala · Çift tık: yeniden adlandır · Sağ tık: sayfa işlemleri';
    b.classList.toggle('active', i === state.activeSheet);
    if (s.tabColor) { b.classList.add('tc'); b.style.setProperty('--tab-color', s.tabColor); }
    b.addEventListener('mousedown', (e) => startTabDrag(i, e));
    b.addEventListener('click', () => {
      if (tabDragged) return;
      if (i !== state.activeSheet) goSheet(i); // etkin sekmeye tıklamak yeniden çizmez (çift tık yeniden adlandırma bozulmasın)
    });
    b.addEventListener('dblclick', () => { if (i !== state.activeSheet) goSheet(i); excelAction('rename-sheet'); });
    b.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      if (i !== state.activeSheet) goSheet(i);
      showMenu(tabMenuItems(e.clientX, e.clientY), e.clientX, e.clientY);
    });
    sheetTabs.appendChild(b);
  });
  const act = sheetTabs.querySelector('button.active');
  if (act && act.scrollIntoView) act.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

// Etkin sayfanın sekme menüsü
function tabMenuItems(x, y) {
  const i = state.activeSheet, cur = state.sheets[i];
  const hid = state.sheets.map((s, j) => ({ s, j })).filter(({ s }) => s.hidden === 'hidden');
  const items = [
    { label: 'Yeniden adlandır', action: () => excelAction('rename-sheet') },
    { label: 'Kopyasını oluştur', action: () => excelAction('copy-sheet') },
    { label: 'Sola taşı', disabled: nextVisibleSheet(i, -1) < 0, action: () => excelAction('move-sheet-left') },
    { label: 'Sağa taşı', disabled: nextVisibleSheet(i, 1) < 0, action: () => excelAction('move-sheet-right') },
    { label: 'Sekme rengi ▸', action: () => showPalette(x, y, (hex) => setTabColor(hex), { title: 'Sekme rengi', noneLabel: 'Renk yok', current: cur.tabColor, owner: 'tabcolor' }) },
    { sep: true },
    { label: 'Gizle', disabled: visibleSheetCount() <= 1, action: () => excelAction('hide-sheet') },
  ];
  if (hid.length) items.push({ label: 'Göster… ▸', action: () => showMenu(hid.map(({ s, j }) => ({ label: s.name, action: () => unhideSheet(j) })), x, y) });
  items.push({ sep: true }, { label: 'Sil', disabled: visibleSheetCount() <= 1, action: () => excelAction('del-sheet') });
  return items;
}

function setTabColor(hex) {
  const cur = sheet();
  const v = hex && /^#[0-9a-f]{6}$/i.test(hex) ? hex.toLowerCase() : undefined;
  if (cur.tabColor === v) return;
  beginOp();
  if (v) cur.tabColor = v; else delete cur.tabColor;
  setDirty(true);
  renderTabs();
}

function unhideSheet(j) {
  if (!state.sheets[j] || state.sheets[j].hidden !== 'hidden') return;
  beginOp();
  delete state.sheets[j].hidden;
  setDirty(true);
  goSheet(j);
}

const sheetNameTaken = (n) => state.sheets.some((s) => ciFold(s.name) === ciFold(n));
// "Ad" -> "Ad (2)", "Ad (2)" -> "Ad (3)"; 31 karakteri aşmaz
function copyName(name) {
  const m = /^(.*) \((\d+)\)$/.exec(name);
  const stem = m ? m[1] : name;
  for (let n = m ? Number(m[2]) + 1 : 2; ; n++) {
    const suf = ` (${n})`;
    const nn = stem.slice(0, 31 - suf.length) + suf;
    if (!sheetNameTaken(nn)) return nn;
  }
}

// from sayfasını `to` boşluğuna taşır (to: 0..sayfa sayısı, boşluk = o dizindeki sayfanın önü). Yeni dizini döndürür, taşıma olmazsa -1.
function moveSheet(from, to) {
  if (to === from || to === from + 1 || from < 0 || from >= state.sheets.length) return -1;
  closeFilterPanel(); closeNoteEditor(true); hideNoteTip(); hidePopups();
  beginOp();
  const wasActive = state.activeSheet === from;
  const [sh] = state.sheets.splice(from, 1);
  const at = to > from ? to - 1 : to;
  state.sheets.splice(at, 0, sh);
  state.activeSheet = at; // taşınan sayfa etkin olur
  if (!wasActive) { state.sel = { r: 0, c: 0 }; state.range = null; state.rangeEnd = null; }
  invalidateCalc(); // calcCache anahtarı sayfa dizinini içerir
  setDirty(true);
  renderTabs();
  renderGrid();
  refreshXlToolbar();
  if (find.open) runFind(null); // bul çubuğu eşleşmeleri sayfa dizini tutar
  return at;
}

// Sekmeyi fareyle sürükleyip bırakarak sırala
function startTabDrag(i, e) {
  if (e.button !== 0) return;
  const sx = e.clientX, sy = e.clientY;
  let moving = false, gap = null;
  const gapAt = (x) => {
    const bs = [...sheetTabs.querySelectorAll('button')];
    for (const b of bs) {
      const rc = b.getBoundingClientRect();
      if (x < rc.left + rc.width / 2) return { gap: Number(b.dataset.i), pos: rc.left };
    }
    const last = bs[bs.length - 1].getBoundingClientRect();
    return { gap: state.sheets.length, pos: last.right };
  };
  const move = (ev) => {
    if (!moving) {
      if (Math.abs(ev.clientX - sx) + Math.abs(ev.clientY - sy) < 5) return;
      moving = true;
      document.body.classList.add('hdr-moving');
      const b = sheetTabs.querySelector(`button[data-i="${i}"]`);
      if (b) b.classList.add('dragging');
      dropInd.classList.remove('hidden');
    }
    const sr = sheetTabs.getBoundingClientRect();
    if (ev.clientX > sr.right - 30) sheetTabs.scrollLeft += 20;
    else if (ev.clientX < sr.left + 30) sheetTabs.scrollLeft -= 20;
    const g = gapAt(ev.clientX);
    gap = g.gap;
    dropInd.classList.toggle('invalid', gap === i || gap === i + 1);
    dropInd.style.left = `${g.pos - 1}px`; dropInd.style.top = `${sr.top}px`;
    dropInd.style.width = '3px'; dropInd.style.height = `${sr.height}px`;
  };
  const up = () => {
    document.removeEventListener('mousemove', move);
    document.removeEventListener('mouseup', up);
    if (!moving) return;
    document.body.classList.remove('hdr-moving');
    dropInd.classList.add('hidden');
    sheetTabs.querySelectorAll('button.dragging').forEach((b) => b.classList.remove('dragging'));
    tabDragged = true;
    setTimeout(() => { tabDragged = false; }, 0);
    if (gap == null) return;
    if (moveSheet(i, gap) >= 0) showStatus('Sayfa taşındı', 1200);
    else if (i !== state.activeSheet) goSheet(i);
  };
  document.addEventListener('mousemove', move);
  document.addEventListener('mouseup', up);
}

// Birleşmenin kapsanan hücresi için çapa (sol üst) hücrenin <td>'sini döndürür
function cellEl(r, c) {
  if (c >= 0) ({ r, c } = anchorOf(r, c));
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
    if (sheet().filter && sheet().filter.hidden[r]) continue; // süzgeçle gizlenen satırlar toplama girmez (Excel gibi)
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
  if (document.activeElement !== formulaInput) formulaInput.value = getCell(r, c).replace(/\n/g, ' '); // tek satırlı kutuda satır sonu görünmez
  positionFillHandle();
  positionDvArrow();
  refreshXlToolbar();
  syncNoteTip();
}

// Doldurma tutamacını seçimin sağ alt köşesine yerleştir
function positionFillHandle() {
  if (state.mode !== 'excel') { fillHandle.classList.add('hidden'); dvArrow.classList.add('hidden'); return; }
  const g = selRange();
  const td = cellEl(g.r2, g.c2);
  if (!td) { fillHandle.classList.add('hidden'); return; }
  if (cellUnderFrozen(td)) { fillHandle.classList.add('hidden'); return; }
  const tr = td.getBoundingClientRect();
  const wr = gridWrap.getBoundingClientRect();
  fillHandle.style.left = `${tr.right - wr.left + gridWrap.scrollLeft - 5}px`;
  fillHandle.style.top = `${tr.bottom - wr.top + gridWrap.scrollTop - 5}px`;
  fillHandle.classList.remove('hidden');
}

// Hücre (kaydırma sonucu) yapışkan başlıkların ya da dondurulmuş bölmenin altında mı kaldı? (doldurma tutamacı / liste oku gizlenir)
function cellUnderFrozen(td) {
  const ins = freezeInsets();
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const rc = td.getBoundingClientRect(), wr = gridWrap.getBoundingClientRect();
  const fr = !!ins.fz && r < ins.fz.rows, fc = !!ins.fz && c < ins.fz.cols;
  return (!fr && rc.bottom - 4 < wr.top + ins.top) || (!fc && rc.right - 4 < wr.left + ins.left);
}

// Hücreyi yapışkan başlıkların ve dondurulmuş bölmenin altında kalmayacak şekilde görünür yap
function scrollCellIntoView(td) {
  if (!td) return;
  const ins = freezeInsets();
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const inFrozenRows = !!ins.fz && r < ins.fz.rows, inFrozenCols = !!ins.fz && c < ins.fz.cols;
  const tr = td.getBoundingClientRect();
  const wr = gridWrap.getBoundingClientRect();
  if (!inFrozenRows) {
    if (tr.top < wr.top + ins.top) gridWrap.scrollTop -= (wr.top + ins.top - tr.top);
    else if (tr.bottom > wr.bottom) gridWrap.scrollTop += tr.bottom - wr.bottom;
  }
  if (!inFrozenCols) {
    if (tr.left < wr.left + ins.left) gridWrap.scrollLeft -= (wr.left + ins.left - tr.left);
    else if (tr.right > wr.right) gridWrap.scrollLeft += tr.right - wr.right;
  }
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
  if (rowHidden(r)) r = visibleRowNear(r, r >= old.r ? 1 : -1, rows); // gizli satır/sütuna inilmez
  if (colHidden(c)) c = visibleColNear(c, c >= old.c ? 1 : -1, cols);
  ({ r, c } = anchorOf(r, c)); // birleşmiş hücrede etkin hücre her zaman çapadır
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
  const g = expandRange(normRange(state.sel, { r, c })); // kısmen kapsanan birleşmeler tümüyle seçilir
  const own = blockOf(state.sel.r, state.sel.c);
  if (g.r1 === own.r1 && g.c1 === own.c1 && g.r2 === own.r2 && g.c2 === own.c2) { state.range = null; state.rangeEnd = null; }
  else {
    state.range = g;
    state.rangeEnd = { r: r > state.sel.r ? g.r2 : r < state.sel.r ? g.r1 : r, c: c > state.sel.c ? g.c2 : c < state.sel.c ? g.c1 : c };
  }
  highlightSel();
  scrollCellIntoView(cellEl(r, c));
}

function setRange(g, anchor) {
  state.range = expandRange(g);
  state.rangeEnd = { r: state.range.r2, c: state.range.c2 };
  if (anchor) selectCell(anchor.r, anchor.c, true, true); else highlightSel();
}

function selectWholeRows(r, extend) {
  const { cols } = dims();
  if (extend) {
    const a = state.sel.r;
    state.range = expandRange({ r1: Math.min(a, r), c1: 0, r2: Math.max(a, r), c2: cols - 1 });
    state.rangeEnd = { r, c: cols - 1 };
    highlightSel();
    return;
  }
  state.range = expandRange({ r1: r, c1: 0, r2: r, c2: cols - 1 });
  state.rangeEnd = { r, c: cols - 1 };
  selectCell(r, state.sel.c, true, true);
}

function selectWholeCols(c, extend) {
  const { rows } = dims();
  if (extend) {
    const a = state.sel.c;
    state.range = expandRange({ r1: 0, c1: Math.min(a, c), r2: rows - 1, c2: Math.max(a, c) });
    state.rangeEnd = { r: rows - 1, c };
    highlightSel();
    return;
  }
  state.range = expandRange({ r1: 0, c1: c, r2: rows - 1, c2: c });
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
  const v = td.textContent; // Alt+Enter ile eklenen satır sonları (\n) korunur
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

// Satır sonu / sekme / tırnak içeren değerler Excel gibi tırnaklanır
const tsvField = (s) => (/[\t\n"]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
// TSV metni => satırlar (tırnaklı alanlar satır sonu içerebilir)
function parseTSV(text) {
  const t = text.replace(/\r\n?/g, '\n');
  const rows = [];
  let row = [], field = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) {
      if (ch === '"') { if (t[i + 1] === '"') { field += '"'; i++; } else q = false; } else field += ch;
    } else if (ch === '"' && field === '') q = true;
    else if (ch === '\t') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else field += ch;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

// Seçimin metin hali: formüller hesaplanmış değerleriyle (dış programlar için)
function rangeTSV(g = selRange()) {
  const lines = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const cells = [];
    for (let c = g.c1; c <= g.c2; c++) {
      const raw = getCell(r, c);
      cells.push(tsvField(isFormula(raw) ? formatValue(calcValue(r, c)) : raw));
    }
    lines.push(cells.join('\t'));
  }
  return lines.join('\n');
}

// Metni (r0, c0)'dan başlayarak tabloya dağıt
function pasteText(text, r0, c0) {
  const lines = parseTSV(text);
  if (!lines.length) return;
  const single = lines.length === 1 && lines[0].length === 1;
  if (single && isMulti()) {
    // Tek değer, çoklu seçim: tüm seçime yaz (birleşmelerin kapsanan hücreleri atlanır)
    const g = selRange();
    if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return; }
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (!isCovered(r, c)) setCell(r, c, lines[0][0]);
    renderGrid();
    setRange(g, { r: g.r1, c: g.c1 });
    return;
  }
  clearMergesIn({ r1: r0, c1: c0, r2: r0 + lines.length - 1, c2: c0 + Math.max(...lines.map((l) => l.length)) - 1 });
  lines.forEach((line, i) => line.forEach((v, j) => setCell(r0 + i, c0 + j, v)));
  renderGrid();
  const rows = lines.length, cols = Math.max(...lines.map((l) => l.length));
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
    for (let c = g.c1; c <= g.c2; c++) row.push({ v: getCell(r, c), f: getFmt(r, c) ? { ...getFmt(r, c) } : null, n: getNote(r, c) });
    rows.push(row);
  }
  // aralığın içinde kalan birleşmeler (aralığa göre göreli)
  const merges = sheetMerges().filter((m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2)
    .map((m) => ({ r1: m.r1 - g.r1, c1: m.c1 - g.c1, r2: m.r2 - g.r1, c2: m.c2 - g.c1 }));
  return { tsv, r1: g.r1, c1: g.c1, rows, merges };
}

function copySelection(cut = false) {
  const g = expandRange(selRange()); // tek birleşik hücre seçiliyse tüm blok (birleşme de kopyalanır)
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
  if (snap.cut) {
    // Kesilen kaynak taşınıyor: kaynaktaki birleşmeler de kalkar (hedefe yeniden eklenir)
    const sg0 = { r1: snap.r1, c1: snap.c1, r2: snap.r1 + h - 1, c2: snap.c1 + w - 1 };
    const sh0 = sheet();
    const keep = sheetMerges(sh0).filter((m) => !rectsIntersect(m, sg0));
    if (keep.length !== sh0.merges.length) { sh0.merges = keep; touchMerges(); }
  }
  clearMergesIn(target);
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
      if (!valuesOnly) { replaceFmt(r, c, src.f); setNote(r, c, src.n); } // not biçimle birlikte gelir; "yalnızca değerler" taşımaz
    }
  }
  if (!tile && !valuesOnly && snap.merges && snap.merges.length) {
    sheetMerges().push(...normalizeMerges(snap.merges.map((m) => ({ r1: target.r1 + m.r1, c1: target.c1 + m.c1, r2: target.r1 + m.r2, c2: target.c1 + m.c2 }))));
    touchMerges();
    dropCoveredNotes(sheet());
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
      setNote(r, c, '');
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
  clearMergesIn(dest);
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
  clearMergesIn(dest);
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
  refreshRing(selRange());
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
  refreshRing(selRange());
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
  refreshRing(g);
  setRange(g, { r: g.r1, c: g.c1 });
  showStatus(st ? `Tablo stili: ${st.name}` : 'Tablo stili kaldırıldı', 1200);
}

// ---- Sayı biçimi / kenarlık / birleştirme işlemleri ----

// Seçimin çevresindeki hücreleri yeniden çiz (komşu kenarlık çizgileri değişmiş olabilir)
function refreshRing(g) {
  if (!bordersOn) return;
  for (let r = Math.max(0, g.r1 - 1); r <= g.r2 + 1; r++) {
    for (let c = Math.max(0, g.c1 - 1); c <= g.c2 + 1; c++) {
      if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) continue;
      refreshCell(r, c);
    }
  }
}

const NF_MENU = [
  { label: 'Genel', code: null, hint: '1234,5' },
  { label: 'Sayı', code: NF_PRESETS.number, hint: '1234,50' },
  { label: 'Binlik ayırıcı', code: NF_PRESETS.thousands, hint: '1.235' },
  { sep: true },
  { label: 'Para birimi ₺', code: NF_PRESETS.tl, hint: '1.234,50 ₺' },
  { label: 'Para birimi $', code: NF_PRESETS.usd, hint: '$1.234,50' },
  { label: 'Para birimi €', code: NF_PRESETS.eur, hint: '1.234,50 €' },
  { label: 'Yüzde', code: NF_PRESETS.percent, hint: '12,50%' },
  { sep: true },
  { label: 'Kısa tarih', code: NF_PRESETS.short, hint: '19.12.2026' },
  { label: 'Uzun tarih', code: NF_PRESETS.long, hint: '19 Aralık 2026 Cumartesi' },
  { sep: true },
  { label: 'Metin', code: NF_PRESETS.text, hint: '@' },
];
function nfMenuItems() {
  const cur = (getFmt(state.sel.r, state.sel.c) || {}).nf || null;
  const items = NF_MENU.map((it) => (it.sep ? it : {
    label: it.label, hint: it.code === cur ? '✓' : it.hint, action: () => applyFmt({ nf: it.code }),
  }));
  if (cur && !NF_MENU.some((it) => it.code === cur)) {
    items.push({ sep: true });
    items.push({ label: 'Özel biçim', hint: cur, disabled: true, action: () => {} });
  }
  return items;
}

function changeDecimals(delta) {
  if (!forEachSel((r, c) => {
    const f = getFmt(r, c) || {};
    const raw = getCell(r, c);
    let cur = 0;
    if (!f.nf) {
      const v = isFormula(raw) ? calcValue(r, c) : parseNum(raw);
      if (typeof v !== 'number') return;
      cur = decimalsOf(v);
    }
    const code = nfAdjustDecimals(f.nf || null, delta, cur);
    if (code) { setFmt(r, c, { nf: code }); refreshCell(r, c); }
  })) return;
  refreshXlToolbar();
}

// Kenarlık: mode = all | outer | thick | top | bottom | left | right | none
function applyBorder(mode) {
  const g = expandRange(selRange()); // tek birleşik hücre seçiliyse tüm blok
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return; }
  const lvl = mode === 'thick' ? 2 : 1;
  const edit = (r, c, fn) => { const sd = borderSides((getFmt(r, c) || {}).border); fn(sd); setFmt(r, c, { border: packBorder(sd) }); };
  for (let r = g.r1; r <= g.r2; r++) {
    for (let c = g.c1; c <= g.c2; c++) {
      const top = r === g.r1, bot = r === g.r2, left = c === g.c1, right = c === g.c2;
      edit(r, c, (sd) => {
        if (mode === 'all') { sd.t = sd.r = sd.b = sd.l = 1; }
        else if (mode === 'none') { sd.t = sd.r = sd.b = sd.l = 0; }
        else {
          const all = mode === 'outer' || mode === 'thick';
          if (top && (all || mode === 'top')) sd.t = lvl;
          if (bot && (all || mode === 'bottom')) sd.b = lvl;
          if (left && (all || mode === 'left')) sd.l = lvl;
          if (right && (all || mode === 'right')) sd.r = lvl;
        }
      });
    }
  }
  if (mode === 'none') {
    // Seçimin dışındaki komşuların bu kenarlara bakan çizgileri de kalksın
    const clear = (r, c, k) => { if (r < 0 || c < 0) return; const sd = borderSides((getFmt(r, c) || {}).border); if (sd[k]) { sd[k] = 0; setFmt(r, c, { border: packBorder(sd) }); } };
    for (let c = g.c1; c <= g.c2; c++) { clear(g.r1 - 1, c, 'b'); clear(g.r2 + 1, c, 't'); }
    for (let r = g.r1; r <= g.r2; r++) { clear(r, g.c1 - 1, 'r'); clear(r, g.c2 + 1, 'l'); }
  }
  for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) refreshCell(r, c);
  refreshRing(g);
  refreshXlToolbar();
}

const BORDER_MENU = [
  { label: 'Tüm kenarlıklar', mode: 'all' },
  { label: 'Dış çerçeve', mode: 'outer' },
  { label: 'Kalın dış çerçeve', mode: 'thick' },
  { sep: true },
  { label: 'Alt kenarlık', mode: 'bottom' },
  { label: 'Üst kenarlık', mode: 'top' },
  { label: 'Sol kenarlık', mode: 'left' },
  { label: 'Sağ kenarlık', mode: 'right' },
  { sep: true },
  { label: 'Kenarlık yok', mode: 'none' },
];
const borderMenuItems = () => BORDER_MENU.map((it) => (it.sep ? it : { label: it.label, action: () => applyBorder(it.mode) }));

// Birleştir: kind = 'center' (birleştir ve ortala) | 'merge'. Yalnızca sol üst değer kalır.
async function mergeSel(kind) {
  const g = selRange();
  if (!isMulti()) { showStatus('Birleştirmek için en az iki hücre seçin', 2500); return; }
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Seçim çok büyük'); return; }
  let filled = 0;
  for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if ((r !== g.r1 || c !== g.c1) && getCell(r, c) !== '') filled++;
  if (filled) {
    const ans = await bridge.message({
      type: 'warning', message: 'Seçimde birden fazla dolu hücre var',
      detail: `Birleştirince yalnızca sol üst hücrenin değeri (${rangeName({ ...g, r2: g.r1, c2: g.c1 })}) kalır; diğer ${filled} hücrenin değeri silinir.`,
      buttons: ['Birleştir', 'İptal'], cancelId: 1,
    });
    if (ans !== 0) return;
  }
  beginOp();
  const sh = sheet();
  sh.merges = sheetMerges(sh).filter((m) => !rectsIntersect(m, g));
  for (let r = g.r1; r <= g.r2; r++) {
    for (let c = g.c1; c <= g.c2; c++) {
      if ((r !== g.r1 || c !== g.c1) && sh.data[r] && sh.data[r][c]) sh.data[r][c] = '';
    }
  }
  sh.merges.push({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 });
  touchMerges();
  dropCoveredNotes(sh); // kapsanan hücrelerin notları atılır (çapanınki kalır)
  if (kind === 'center') setFmt(g.r1, g.c1, { align: 'center' });
  setDirty(true); invalidateCalc();
  renderGrid();
  selectCell(g.r1, g.c1);
  showStatus(kind === 'center' ? 'Birleştirildi ve ortalandı' : 'Birleştirildi', 1200);
}

// Seçimle kesişen birleşmeleri kaldır: biçim (dolgu, yazı tipi...) tüm hücrelere dağıtılır, dış kenarlık kenar hücrelere iner
function dropCoveredNotes(sh) {
  if (!sh.notes) return;
  Object.keys(sh.notes).forEach((k) => { const [r, c] = k.split(',').map(Number); if (isCovered(r, c, sh)) delete sh.notes[k]; });
}
function unmergeSel() {
  const g = selRange();
  const hit = sheetMerges().filter((m) => rectsIntersect(m, g));
  if (!hit.length) { showStatus('Seçimde birleştirilmiş hücre yok', 2000); return; }
  beginOp();
  const sh = sheet();
  hit.forEach((m) => {
    const u = unionBorder(m);
    const base = { ...(getFmt(m.r1, m.c1) || {}) };
    delete base.border;
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        const f = { ...base };
        const b = packBorder({ t: r === m.r1 ? u.t : 0, b: r === m.r2 ? u.b : 0, l: c === m.c1 ? u.l : 0, r: c === m.c2 ? u.r : 0 });
        if (b) f.border = b;
        replaceFmt(r, c, f);
      }
    }
  });
  sh.merges = sheetMerges(sh).filter((m) => !hit.includes(m));
  touchMerges();
  setDirty(true);
  renderGrid();
  setRange(g, { r: g.r1, c: g.c1 });
  showStatus('Birleştirme kaldırıldı', 1200);
}
const mergeMenuItems = () => [
  { label: 'Birleştir ve ortala', action: () => mergeSel('center') },
  { label: 'Birleştir', action: () => mergeSel('merge') },
  { sep: true },
  { label: 'Birleştirmeyi kaldır', action: () => unmergeSel() },
];

// Yüzde girişi (Excel gibi): "15%" => 0,15 ve yüzde biçimi; yüzde biçimli hücreye 15 yazmak => %15, 0,15 => %15
let entryPrev = null; // odaklanılan hücrenin önceki değeri { r, c, v }
function rememberEntry(r, c) { entryPrev = { r, c, v: getCell(r, c) }; }
function finishEntry(r, c) {
  if (!entryPrev || entryPrev.r !== r || entryPrev.c !== c) return;
  const prev = entryPrev;
  entryPrev = null;
  const raw = getCell(r, c);
  if (raw === prev.v || isFormula(raw)) return;
  const f = getFmt(r, c) || {};
  let next = null, nf = null;
  const m = /^\s*[-+]?\d+(?:[.,](\d+))?\s*%\s*$/.exec(raw);
  if (m) {
    const n = parseNum(raw.replace(/\s/g, ''));
    if (n === null) return;
    next = fmtNum(n);
    if (!f.nf) nf = m[1] ? '0.' + '0'.repeat(m[1].length) + '%' : '0%';
  } else if (nfIsPercent(f.nf)) {
    const n = parseNum(raw);
    if (n !== null && Math.abs(n) >= 1) next = fmtNum(n / 100);
  }
  if (next === null) return;
  history.typing = true;
  history.lastKey = `cell:${r},${c}`; // yazma adımıyla aynı geri alma adımında kalsın
  try {
    setCell(r, c, next);
    if (nf) setFmt(r, c, { nf });
  } finally { history.typing = false; }
  if (state.sel.r === r && state.sel.c === c && document.activeElement !== formulaInput) formulaInput.value = next;
  refreshCell(r, c);
  invalidateCalc();
}

// Alt+Enter: hücre içine satır sonu ekler (hücre otomatik "metni kaydır" olur)
function insertCellNewline(td, r, c) {
  if (!editing && showsDerived(r, c)) beginEditFormula(td, r, c);
  editing = true;
  if (!(getFmt(r, c) || {}).wrap) setFmt(r, c, { wrap: true });
  td.classList.add('wrap');
  const s = window.getSelection();
  let range = s.rangeCount ? s.getRangeAt(0) : null;
  if (!range || !td.contains(range.startContainer)) { range = document.createRange(); range.selectNodeContents(td); range.collapse(false); }
  range.deleteContents();
  const nl = document.createTextNode('\n');
  range.insertNode(nl);
  range.setStartAfter(nl);
  range.collapse(true);
  s.removeAllRanges();
  s.addRange(range);
  commitCell(td);
  syncNewlinePad(td);
}
// Sonda tek başına duran satır sonu görünsün diye (pre-wrap) görünmez bir <br> tutulur; metne dahil edilmez
function syncNewlinePad(td) {
  const pad = td.querySelector('br.pad');
  const need = td.textContent.endsWith('\n');
  if (need && !pad) { const b = document.createElement('br'); b.className = 'pad'; td.appendChild(b); }
  else if (!need && pad) pad.remove();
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
    else if (k === 'vt') on = f.va === 'top';
    else if (k === 'vm') on = f.va === 'middle';
    else if (k === 'vb') on = f.va !== 'top' && f.va !== 'middle';
    else if (k === 'wrap') on = !!f.wrap || getCell(state.sel.r, state.sel.c).includes('\n');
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
      while ((getCell(r, c) !== '' || isCovered(r, c)) && r < MAX_ROWS) r++;
      setCell(r, c, `=${fn.key}(${colName(c)}${g.r1 + 1}:${colName(c)}${g.r2 + 1})`);
      setFmt(r, c, { b: true });
      results.push({ r, c });
    }
  } else if (isMulti()) {
    // Tek satır: sağına yaz
    let c = g.c2 + 1;
    while ((getCell(g.r1, c) !== '' || isCovered(g.r1, c)) && c < MAX_COLS) c++;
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
  rememberEntry(r, c);
  highlightSel();
});

grid.addEventListener('focusout', (e) => {
  endOpGroup();
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  enforceValidation(r, c);
  finishEntry(r, c);
  renderCellContent(td, r, c);
  if (calcDirty) recalcAll();
  if (r < ((effFreeze() || {}).rows || 0)) applyFreezeOffsets(); // içerik satırı büyütmüş olabilir
});

grid.addEventListener('input', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  commitCell(td);
  if (td.textContent.includes('\n') || td.querySelector('br.pad')) syncNewlinePad(td);
});

grid.addEventListener('keydown', (e) => {
  const td = e.target.closest('td');
  if (!td) return;
  const r = Number(td.dataset.r), c = Number(td.dataset.c);
  const arrows = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  const ctrl = e.ctrlKey || e.metaKey;

  if (e.shiftKey && arrows[e.key]) {
    e.preventDefault();
    const d = arrows[e.key], blk = blockOf(r, c); // birleşik hücreden çıkarken bloğun kenarından başla
    const end = state.rangeEnd || { r: d[0] > 0 ? blk.r2 : r, c: d[1] > 0 ? blk.c2 : c };
    extendTo(d[0] ? nextRow(end.r, d[0]) : end.r, d[1] ? nextCol(end.c, d[1]) : end.c); // gizli satır/sütunlar atlanır
    return;
  }
  if (e.altKey && e.key === 'Enter' && !ctrl) { e.preventDefault(); insertCellNewline(td, r, c); return; }
  if (e.key === 'F2' && e.shiftKey && !ctrl && !e.altKey) { e.preventDefault(); openNoteEditor(r, c); return; }
  if (ctrl && e.shiftKey && !e.altKey && /^Digit[145]$/.test(e.code)) {
    e.preventDefault();
    applyFmt({ nf: e.code === 'Digit1' ? '#,##0.00' : e.code === 'Digit4' ? NF_PRESETS.tl : '0%' });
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
        state.range = expandRange({ r1: 0, c1: 0, r2: used.rows - 1, c2: used.cols - 1 });
        state.rangeEnd = { r: state.range.r2, c: state.range.c2 };
        highlightSel();
      }
      return;
    }
  }
  if (!editing && showsDerived(r, c) && (e.key === 'F2' || e.key === 'Backspace' || (e.key.length === 1 && !ctrl && !e.altKey))) {
    // Formül hücresi: ilk tuşta ham formülü göster ve imleci sona al; tuş sonra normal işlenir
    beginEditFormula(td, r, c);
  }
  const bk = blockOf(r, c); // birleşik hücrede ok tuşları bloğun dışına atlar
  if (e.key === 'Enter') { e.preventDefault(); commitCell(td); selectCell(e.shiftKey ? nextRow(r, -1) : nextRow(bk.r2, 1), c); }
  else if (e.key === 'Tab') { e.preventDefault(); commitCell(td); selectCell(r, e.shiftKey ? nextCol(c, -1) : nextCol(bk.c2, 1)); }
  else if (e.key === 'ArrowDown') { e.preventDefault(); selectCell(nextRow(bk.r2, 1), c); }
  else if (e.key === 'ArrowUp') { e.preventDefault(); selectCell(nextRow(r, -1), c); }
  else if (e.key === 'ArrowLeft' && (isMulti() || isCaretAtStart(td))) { e.preventDefault(); selectCell(r, nextCol(c, -1)); }
  else if (e.key === 'ArrowRight' && (isMulti() || isCaretAtEnd(td))) { e.preventDefault(); selectCell(r, nextCol(bk.c2, 1)); }
  else if (e.key === 'Escape') { td.textContent = getCell(r, c); editing = false; selectCell(r, c); refreshCell(r, c); }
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
  if (showsDerived(r, c) && !editing) beginEditFormula(td, r, c);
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
  if (filterButtonHit(td, e)) { e.preventDefault(); openFilterPanel(c, td); return; }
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
  for (let i = 0; i < dims().cols; i++) if (!colHidden(i)) total += colWidth(i);
  grid.style.width = `${total}px`;
  const fz = effFreeze();
  if (fz && fz.cols && c < fz.cols) {
    // dondurulmuş sütunların sol ofsetleri genişliğe göre yeniden hesaplanır
    let left = ROW_HEAD_W;
    const cells = (i) => grid.querySelectorAll(`th[data-c="${i}"], td[data-c="${i}"]`);
    for (let i = 0; i < fz.cols; i++) { cells(i).forEach((el) => { if (el.classList.contains('fc')) el.style.left = `${left}px`; }); if (!colHidden(i)) left += colWidth(i); }
  }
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
  if (r < ((effFreeze() || {}).rows || 0)) applyFreezeOffsets();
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
    if (!v || isCovered(r, c)) return;
    const f = getFmt(r, c) || {};
    const size = f.size ? `${f.size}pt` : (cs ? cs.fontSize : '13px');
    const fam = f.font ? `"${f.font}"` : (cs ? cs.fontFamily : 'sans-serif');
    measureCtx.font = `${f.b ? 'bold' : 'normal'} ${size} ${fam}`;
    const text = cellDisplayText(r, c);
    text.split('\n').forEach((line) => { w = Math.max(w, measureCtx.measureText(line).width); });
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
  if (td) { td.textContent = formulaInput.value; applyCellStyle(td, getFmt(r, c), isNumeric(formulaInput.value), r, c); }
});
formulaInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); selectCell(nextRow(state.sel.r, 1), state.sel.c); }
  if (e.key === 'Escape') { selectCell(state.sel.r, state.sel.c); }
});
formulaInput.addEventListener('focus', () => { rememberDvValue(state.sel.r, state.sel.c); rememberEntry(state.sel.r, state.sel.c); });
formulaInput.addEventListener('blur', () => { enforceValidation(state.sel.r, state.sel.c); finishEntry(state.sel.r, state.sel.c); if (calcDirty) recalcAll(); refreshCell(state.sel.r, state.sel.c); });

// ===================== Formül önerisi =====================
// "=" ile başlayan içerikte (hücre ya da formül çubuğu) işlev adı yazılırken eşleşen işlevleri listeler;
// parantez içindeyken parametre ipucunu gösterir. Liste yalnızca açıkken tuşları yakalar.

// [Türkçe ad, açıklama, parametreler]; İngilizce ad FUNC_ALIASES'tan türetilir. Sondaki "…" parametre tekrarlanabilir demektir.
const FUNC_DOCS = [
  ['TOPLA', 'Sayıları toplar', 'sayı1; [sayı2]; …'],
  ['ORTALAMA', 'Sayıların ortalaması', 'sayı1; [sayı2]; …'],
  ['MİN', 'En küçük değer', 'sayı1; [sayı2]; …'],
  ['MAK', 'En büyük değer', 'sayı1; [sayı2]; …'],
  ['SAY', 'Sayı içeren hücreleri sayar', 'değer1; [değer2]; …'],
  ['BAĞ_DEĞ_DOLU_SAY', 'Dolu hücreleri sayar', 'değer1; [değer2]; …'],
  ['BOŞLUKSAY', 'Boş hücreleri sayar', 'aralık'],
  ['ÇARPIM', 'Sayıları çarpar', 'sayı1; [sayı2]; …'],
  ['YUVARLA', 'Sayıyı yuvarlar', 'sayı; [basamak]'],
  ['AŞAĞIYUVARLA', 'Sıfıra doğru yuvarlar', 'sayı; [basamak]'],
  ['YUKARIYUVARLA', 'Sıfırdan uzağa yuvarlar', 'sayı; [basamak]'],
  ['TAMSAYI', 'Aşağıdaki tam sayıya yuvarlar', 'sayı'],
  ['MUTLAK', 'Mutlak değer', 'sayı'],
  ['KAREKÖK', 'Karekök', 'sayı'],
  ['KUVVET', 'Üs alma', 'sayı; üs'],
  ['MOD', 'Bölmeden kalan', 'sayı; bölen'],
  ['EĞER', 'Koşula göre değer seçer', 'koşul; doğruysa; [yanlışsa]'],
  ['EĞERHATA', 'Hata varsa yedek değer verir', 'değer; hata_ise'],
  ['VE', 'Hepsi doğruysa DOĞRU', 'mantıksal1; [mantıksal2]; …'],
  ['YADA', 'Biri doğruysa DOĞRU', 'mantıksal1; [mantıksal2]; …'],
  ['DEĞİL', 'Mantıksal tersi', 'mantıksal'],
  ['DÜŞEYARA', 'Tablonun ilk sütununda arar', 'aranan; tablo; sütun_no; [yaklaşık]'],
  ['YATAYARA', 'Tablonun ilk satırında arar', 'aranan; tablo; satır_no; [yaklaşık]'],
  ['İNDİS', 'Aralıktan satır/sütundaki değer', 'aralık; satır; [sütun]'],
  ['KAÇINCI', 'Değerin aralıktaki sırası', 'aranan; aralık; [eşleşme_türü]'],
  ['ETOPLA', 'Ölçüte uyanları toplar', 'aralık; ölçüt; [toplam_aralığı]'],
  ['EĞERSAY', 'Ölçüte uyanları sayar', 'aralık; ölçüt'],
  ['EĞERORTALAMA', 'Ölçüte uyanların ortalaması', 'aralık; ölçüt; [ortalama_aralığı]'],
  ['ÇOKETOPLA', 'Birden çok ölçüte göre toplar', 'toplam_aralığı; ölçüt_aralığı1; ölçüt1; …'],
  ['ÇOKEĞERSAY', 'Birden çok ölçüte göre sayar', 'ölçüt_aralığı1; ölçüt1; …'],
  ['UZUNLUK', 'Metin uzunluğu', 'metin'],
  ['BİRLEŞTİR', 'Metinleri birleştirir', 'metin1; [metin2]; …'],
  ['SOLDAN', 'Soldan karakterler', 'metin; [sayı]'],
  ['SAĞDAN', 'Sağdan karakterler', 'metin; [sayı]'],
  ['PARÇAAL', 'Ortadan karakterler', 'metin; başlangıç; sayı'],
  ['BÜYÜKHARF', 'Büyük harfe çevirir', 'metin'],
  ['KÜÇÜKHARF', 'Küçük harfe çevirir', 'metin'],
  ['YAZIM.DÜZENİ', 'Sözcüklerin baş harfi büyük', 'metin'],
  ['KIRP', 'Fazla boşlukları siler', 'metin'],
  ['BUL', 'Metin içinde arar (harf duyarlı)', 'aranan; metin; [başlangıç]'],
  ['MBUL', 'Metin içinde arar (joker destekli)', 'aranan; metin; [başlangıç]'],
  ['YERİNEKOY', 'Metni başka metinle değiştirir', 'metin; eski; yeni; [kaçıncı]'],
  ['METNEÇEVİR', 'Değeri biçimli metne çevirir', 'değer; biçim'],
  ['SAYIYAÇEVİR', 'Metni sayıya çevirir', 'metin'],
  ['BUGÜN', 'Bugünün tarihi', ''],
  ['ŞİMDİ', 'Şu anki tarih ve saat', ''],
  ['TARİH', 'Yıl, ay, günden tarih üretir', 'yıl; ay; gün'],
  ['YIL', 'Tarihin yılı', 'tarih'],
  ['AY', 'Tarihin ayı', 'tarih'],
  ['GÜN', 'Tarihin günü', 'tarih'],
  ['HAFTANINGÜNÜ', 'Haftanın gün numarası', 'tarih; [tür]'],
  ['EBOŞSA', 'Hücre boşsa DOĞRU', 'değer'],
  ['ESAYIYSA', 'Sayıysa DOĞRU', 'değer'],
  ['EMETİNSE', 'Metinse DOĞRU', 'değer'],
].map(([tr, desc, params]) => ({
  tr, desc, key: normFn(tr), en: FUNC_ALIASES[tr] || tr,
  params: params ? params.split('; ') : [],
}));
const FN_BY_CANON = new Map(FUNC_DOCS.map((d) => [d.en, d]));

const fnBox = document.createElement('div');
fnBox.className = 'menu fn-suggest hidden';
document.body.appendChild(fnBox);
// open: öneri listesi açık (tuş yakalar); hint: yalnızca parametre ipucu
const fnSug = { open: false, hint: false, items: [], idx: 0, start: 0, end: 0, el: null };

function hideFnSuggest() {
  fnBox.classList.add('hidden');
  fnSug.open = false; fnSug.hint = false; fnSug.el = null;
}

// Metinde imlecin solundaki işlev adı öneki (yalnızca "=" ile başlayan, tırnak dışı, başvuru olmayan)
function fnPrefixAt(text, caret) {
  if (!text.startsWith('=')) return null;
  const left = text.slice(0, caret);
  if ((left.match(/"/g) || []).length % 2) return null;
  const m = /([A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*)$/.exec(left);
  if (!m) return null;
  const before = left[left.length - m[0].length - 1];
  if (before === undefined || !/[=(;,+\-*/^&<>:\s]/.test(before)) return null;
  if (/^[A-Za-z]{1,3}\d+$/.test(m[0])) return null; // hücre başvurusu
  if (/[A-Za-z0-9_.À-ɏ]/.test(text[caret] || '')) return null; // imleç bir sözcüğün ortasında
  return { prefix: m[0], start: caret - m[0].length };
}

// İmlecin bulunduğu işlev çağrısı ve kaçıncı parametrede olduğu
function fnCallAt(text, caret) {
  if (!text.startsWith('=')) return null;
  const stack = [];
  let inStr = false;
  for (let i = 0; i < caret; i++) {
    const ch = text[i];
    if (ch === '"') { inStr = !inStr; continue; }
    if (inStr) continue;
    if (ch === '(') {
      const m = /([A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*)\s*$/.exec(text.slice(0, i));
      stack.push({ name: m ? m[1] : null, arg: 0 });
    } else if (ch === ')') stack.pop();
    else if ((ch === ';' || ch === ',') && stack.length) stack[stack.length - 1].arg++;
  }
  if (inStr) return null;
  for (let k = stack.length - 1; k >= 0; k--) if (stack[k].name) return stack[k];
  return null;
}

function placeFnBox(el) {
  const rc = el.getBoundingClientRect();
  fnBox.style.left = '0px'; fnBox.style.top = '0px';
  const bx = fnBox.getBoundingClientRect();
  fnBox.style.left = `${Math.max(4, Math.min(rc.left, window.innerWidth - bx.width - 4))}px`;
  const below = rc.bottom + 2;
  fnBox.style.top = `${below + bx.height > window.innerHeight - 4 ? Math.max(4, rc.top - bx.height - 2) : below}px`;
}

function renderFnList() {
  fnBox.innerHTML = '';
  fnBox.classList.remove('hint-only');
  fnSug.items.forEach((d, i) => {
    const row = document.createElement('div');
    row.className = 'menu-item' + (i === fnSug.idx ? ' focus' : '');
    const name = document.createElement('span');
    name.textContent = d.tr;
    const hint = document.createElement('span');
    hint.className = 'hint';
    hint.textContent = d.desc;
    row.append(name, hint);
    row.addEventListener('mousedown', (e) => e.preventDefault()); // odağı hücrede tut
    row.addEventListener('click', () => acceptFnSuggest(i));
    fnBox.appendChild(row);
  });
  const cur = fnBox.querySelector('.focus');
  if (cur) cur.scrollIntoView({ block: 'nearest' });
}

function renderFnHint(doc, arg) {
  fnBox.innerHTML = '';
  fnBox.classList.add('hint-only');
  const last = doc.params.length - 1;
  const rep = last >= 0 && doc.params[last].endsWith('…');
  const cur = Math.min(arg, last);
  fnBox.append(document.createTextNode(doc.tr + '('));
  doc.params.forEach((p, i) => {
    if (i) fnBox.append(document.createTextNode('; '));
    const sp = document.createElement('span');
    sp.textContent = p;
    if (i === cur || (rep && arg >= last && i === last)) sp.className = 'cur';
    fnBox.appendChild(sp);
  });
  fnBox.append(document.createTextNode(')'));
}

// text/caret: düzenlenen içerik; el: konumlandırma için hücre ya da formül çubuğu
function updateFnSuggest(el, text, caret) {
  if (caret === null || caret === undefined || !text.startsWith('=')) { hideFnSuggest(); return; }
  fnSug.el = el;
  const px = fnPrefixAt(text, caret);
  if (px) {
    const q = normFn(px.prefix);
    const items = FUNC_DOCS.filter((d) => d.key.startsWith(q) || normFn(d.en).startsWith(q)).slice(0, 8);
    const exact = items.length === 1 && items[0].key === q && text[caret] === '(';
    if (items.length && !exact) {
      fnSug.items = items; fnSug.idx = 0; fnSug.start = px.start; fnSug.end = caret;
      fnSug.open = true; fnSug.hint = false;
      hideMenu(); hidePalette();
      renderFnList();
      fnBox.classList.remove('hidden');
      placeFnBox(el);
      return;
    }
  }
  fnSug.open = false;
  const call = fnCallAt(text, caret);
  const doc = call && FN_BY_CANON.get(canonFn(call.name));
  if (doc && doc.params.length) {
    fnSug.hint = true;
    renderFnHint(doc, call.arg);
    fnBox.classList.remove('hidden');
    placeFnBox(el);
  } else hideFnSuggest();
}

// Hücre içindeki imleç konumu (metin ofseti); hücrede değilse null
function tdCaretOffset(td) {
  const s = window.getSelection();
  if (!s.rangeCount || !td.contains(s.anchorNode)) return null;
  const rg = s.getRangeAt(0).cloneRange();
  rg.selectNodeContents(td);
  rg.setEnd(s.anchorNode, s.anchorOffset);
  return rg.toString().length;
}

function refreshFnSuggest() {
  const ae = document.activeElement;
  if (ae === formulaInput) { updateFnSuggest(formulaInput, formulaInput.value, formulaInput.selectionStart); return; }
  const td = ae && ae.closest ? ae.closest('#grid td') : null;
  if (td && editing) updateFnSuggest(td, td.textContent, tdCaretOffset(td));
  else hideFnSuggest();
}

function acceptFnSuggest(i = fnSug.idx) {
  const d = fnSug.items[i];
  const el = fnSug.el;
  if (!d || !el) { hideFnSuggest(); return; }
  const ins = d.tr + '(';
  if (el === formulaInput) {
    const t = formulaInput.value;
    formulaInput.value = t.slice(0, fnSug.start) + ins + t.slice(fnSug.end);
    const pos = fnSug.start + ins.length;
    formulaInput.setSelectionRange(pos, pos);
    formulaInput.dispatchEvent(new Event('input')); // hücreye yansıt, ipucunu güncelle
  } else {
    const t = el.textContent;
    const nt = t.slice(0, fnSug.start) + ins + t.slice(fnSug.end);
    el.textContent = nt;
    const pos = fnSug.start + ins.length;
    const rg = document.createRange();
    rg.setStart(el.firstChild, pos);
    rg.collapse(true);
    const s = window.getSelection(); s.removeAllRanges(); s.addRange(rg);
    commitCell(el);
    refreshFnSuggest();
  }
}

// Liste açıkken: ↑↓ gezinir, Tab/Enter tamamlar, Esc kapatır (başka tuşlar normal akışa gider)
document.addEventListener('keydown', (e) => {
  if (!fnSug.open) return;
  if (e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
  const n = fnSug.items.length;
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault(); e.stopPropagation();
    fnSug.idx = (fnSug.idx + (e.key === 'ArrowDown' ? 1 : n - 1)) % n;
    renderFnList();
  } else if (e.key === 'Tab' || e.key === 'Enter') {
    e.preventDefault(); e.stopPropagation();
    acceptFnSuggest();
  } else if (e.key === 'Escape') {
    e.preventDefault(); e.stopPropagation();
    hideFnSuggest();
  }
}, true);

grid.addEventListener('input', () => refreshFnSuggest());
formulaInput.addEventListener('input', () => refreshFnSuggest());
// İmleç hareketi (ok tuşları, fare) ipucunu günceller; Alt+↓ gibi başka tuşlar etkilemez
['keyup', 'click'].forEach((ev) => {
  grid.addEventListener(ev, (e) => { if (ev === 'click' || /^(Arrow(Left|Right)|Home|End)$/.test(e.key)) refreshFnSuggest(); });
  formulaInput.addEventListener(ev, (e) => { if (ev === 'click' || /^(Arrow(Left|Right)|Home|End)$/.test(e.key)) refreshFnSuggest(); });
});
grid.addEventListener('focusout', hideFnSuggest);
formulaInput.addEventListener('blur', hideFnSuggest);

// ===================== Açılır menü / bağlam menüsü =====================

let menuOwner = null;

function showMenu(items, x, y, owner = null, opts = {}) {
  hidePalette();
  hideNoteTip();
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
function hidePopups() { hideMenu(); hidePalette(); hideFnSuggest(); hideNoteTip(); }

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
    { label: label('Satırı gizle', '%n satırı gizle'), action: () => hideRows(s, n) },
    { label: 'Seçimdeki gizli satırları göster', disabled: !spanHasHidden('r', s, e), action: () => unhideRows(s, n) },
    { label: 'Tüm gizli satırları göster', disabled: !hasHiddenRows(), action: () => unhideAll('r') },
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
    { label: label('Sütunu gizle', '%n sütunu gizle'), action: () => hideCols(s, n) },
    { label: 'Seçimdeki gizli sütunları göster', disabled: !spanHasHidden('c', s, e), action: () => unhideCols(s, n) },
    { label: 'Tüm gizli sütunları göster', disabled: !hasHiddenCols(), action: () => unhideAll('c') },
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

// ===================== Hücre notları (açıklama kutusu) =====================
// Notlu hücrenin sağ üst köşesinde kırmızı üçgen (td.nt). Üzerine gelince / seçiliyken not kutusu görünür;
// düzenleme küçük bir metin kutusunda (Ctrl+Enter ya da dışarı tıklama kaydeder, Esc vazgeçer).

const noteTip = $('#noteTip');
const noteEdit = $('#noteEdit');
const noteText = $('#noteText');
let noteTipTimer = null;
let noteHoverTd = null;
let noteEditing = null; // { r, c, sh }

// el'i hücrenin yanına koyar (ekran kenarından taşmaz)
function placeBeside(el, td) {
  const rc = td.getBoundingClientRect();
  el.classList.remove('hidden');
  el.style.left = '0px'; el.style.top = '0px';
  const w = el.offsetWidth, h = el.offsetHeight;
  let x = rc.right + 6;
  if (x + w > window.innerWidth - 4) x = rc.left - w - 6;
  if (x < 4) x = Math.max(4, window.innerWidth - w - 4);
  const y = Math.max(4, Math.min(rc.top, window.innerHeight - h - 4));
  el.style.left = `${x}px`; el.style.top = `${y}px`;
}

function showNoteTip(r, c) {
  clearTimeout(noteTipTimer);
  const text = getNote(r, c);
  const td = cellEl(r, c);
  if (!text || !td || noteEditing || !menuEl.classList.contains('hidden')) { hideNoteTip(); return; }
  const rc = td.getBoundingClientRect(), wr = gridWrap.getBoundingClientRect();
  if (rc.bottom < wr.top || rc.top > wr.bottom || rc.right < wr.left || rc.left > wr.right) { hideNoteTip(); return; } // ekran dışı
  noteTip.textContent = text;
  placeBeside(noteTip, td);
}
function hideNoteTip() {
  clearTimeout(noteTipTimer);
  if (noteTip) noteTip.classList.add('hidden');
}
// Fare üstünde değilken kutu, seçili hücre notluysa onun notunu gösterir
function syncNoteTip() {
  if (state.mode !== 'excel' || noteEditing || isMulti() || noteHoverTd) { if (!noteHoverTd) hideNoteTip(); return; }
  const { r, c } = state.sel;
  if (getNote(r, c)) showNoteTip(r, c); else hideNoteTip();
}

grid.addEventListener('mouseover', (e) => {
  const td = e.target.closest ? e.target.closest('td.nt') : null;
  if (td === noteHoverTd) return;
  noteHoverTd = td;
  clearTimeout(noteTipTimer);
  if (td && !dragSel) {
    const r = Number(td.dataset.r), c = Number(td.dataset.c);
    noteTipTimer = setTimeout(() => { if (noteHoverTd === td) showNoteTip(r, c); }, 350);
  } else syncNoteTip();
});
grid.addEventListener('mouseleave', () => { noteHoverTd = null; syncNoteTip(); });

function openNoteEditor(r, c) {
  if (state.mode !== 'excel') return;
  ({ r, c } = anchorOf(r, c));
  closeNoteEditor(true);
  hidePopups();
  noteHoverTd = null;
  hideNoteTip();
  if (state.sel.r !== r || state.sel.c !== c) selectCell(r, c, false);
  const td = cellEl(r, c);
  if (td) scrollCellIntoView(td);
  noteEditing = { r, c, sh: sheet() };
  noteText.value = getNote(r, c);
  $('#noteEditTitle').textContent = `${colName(c)}${r + 1} hücresi için not`;
  if (td) placeBeside(noteEdit, td);
  noteText.focus();
  noteText.setSelectionRange(noteText.value.length, noteText.value.length);
}

// save: metni kaydet (boş metin notu siler) · refocus: odağı hücreye geri ver
function closeNoteEditor(save, refocus = false) {
  if (!noteEditing) return;
  const { r, c, sh } = noteEditing;
  noteEditing = null;
  noteEdit.classList.add('hidden');
  if (save && sh === sheet()) setNote(r, c, noteText.value);
  if (state.mode === 'excel' && sh === sheet()) {
    if (refocus) selectCell(r, c); else syncNoteTip();
  }
}

function deleteNote(r, c) {
  if (setNote(r, c, '')) showStatus('Not silindi', 1200);
  syncNoteTip();
}

noteText.addEventListener('keydown', (e) => {
  e.stopPropagation(); // ızgara ve genel kısayollar tetiklenmesin
  if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); closeNoteEditor(true, true); }
  else if (e.key === 'Escape') { e.preventDefault(); closeNoteEditor(false, true); }
});
document.addEventListener('mousedown', (e) => {
  if (noteEditing && !noteEdit.contains(e.target)) closeNoteEditor(true);
}, true);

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
  const ap = anchorOf(r, c), hasNote = !!getNote(ap.r, ap.c);
  items.push({ sep: true });
  items.push({ label: hasNote ? 'Notu düzenle' : 'Not ekle', hint: 'Shift+F2', action: () => openNoteEditor(ap.r, ap.c) });
  if (hasNote) items.push({ label: 'Notu sil', action: () => deleteNote(ap.r, ap.c) });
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
    { label: 'Biçimi yapıştır', disabled: !fmtClip, action: () => { if (fmtClip && forEachSel((rr, cc) => { replaceFmt(rr, cc, fmtClip); refreshCell(rr, cc); })) { refreshRing(selRange()); refreshXlToolbar(); } } },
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

// Dosya menüsü (Word ve Excel şeridinde ortak)
function fileMenuItems() {
  return [
    { label: 'Aç…', hint: 'Ctrl+O', action: () => handleAction('open') },
    { label: 'Kaydet', hint: 'Ctrl+S', action: () => handleAction('save') },
    { label: 'Farklı kaydet…', hint: 'Ctrl+Shift+S', action: () => handleAction('save-as') },
    { sep: true },
    { label: 'Yazdır…', hint: 'Ctrl+P', action: () => handleAction('print') },
    { label: 'PDF olarak dışa aktar…', action: () => handleAction('export-pdf') },
    { sep: true },
    { label: 'Yeni Word belgesi', hint: 'Ctrl+N', action: () => handleAction('new-word') },
    { label: 'Yeni Excel tablosu', hint: 'Ctrl+Shift+N', action: () => handleAction('new-excel') },
    { sep: true },
    { label: 'Başlangıç ekranı', action: () => handleAction('home') },
  ];
}

// Excel "Sayfa ▾" menüsü (sekme sağ tık menüsündeki işlemlerin kısa listesi)
function sheetMenuItems() {
  return [
    { label: 'Yeni sayfa', action: () => excelAction('add-sheet') },
    { label: 'Yeniden adlandır…', action: () => excelAction('rename-sheet') },
    { label: 'Kopyasını oluştur', action: () => excelAction('copy-sheet') },
    { sep: true },
    { label: 'Sil…', disabled: visibleSheetCount() <= 1, action: () => excelAction('del-sheet') },
  ];
}

// Excel "Gizle / Göster ▾" menüsü
function hideMenuItems() {
  const g = selRange();
  const nr = g.r2 - g.r1 + 1, nc = g.c2 - g.c1 + 1;
  return [
    { label: nr > 1 ? `Seçili ${nr} satırı gizle` : 'Seçili satırı gizle', action: () => hideRows(g.r1, nr) },
    { label: 'Seçimdeki gizli satırları göster', disabled: !spanHasHidden('r', g.r1, g.r2), action: () => unhideRows(g.r1, nr) },
    { sep: true },
    { label: nc > 1 ? `Seçili ${nc} sütunu gizle` : 'Seçili sütunu gizle', action: () => hideCols(g.c1, nc) },
    { label: 'Seçimdeki gizli sütunları göster', disabled: !spanHasHidden('c', g.c1, g.c2), action: () => unhideCols(g.c1, nc) },
    { sep: true },
    { label: 'Tüm gizli satırları göster', disabled: !hasHiddenRows(), action: () => unhideAll('r') },
    { label: 'Tüm gizli sütunları göster', disabled: !hasHiddenCols(), action: () => unhideAll('c') },
  ];
}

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
  else if (kind === 'nf') items = nfMenuItems();
  else if (kind === 'border') items = borderMenuItems();
  else if (kind === 'merge') items = mergeMenuItems();
  else if (kind === 'sort') items = sortMenuItems();
  else if (kind === 'freeze') items = freezeMenuItems();
  else if (kind === 'cf') items = cfMenuItems();
  else if (kind === 'file') items = fileMenuItems();
  else if (kind === 'sheet') items = sheetMenuItems();
  else if (kind === 'hide') items = hideMenuItems();
  else return;
  showMenu(items, rc.left, rc.bottom + 2, kind);
}

// ===================== Excel: gizli satır/sütun, dondurma =====================
// sheet.hiddenRows / hiddenCols: { indeks: 1 } (elle gizlenenler). Süzgeçle gizlenenler ayrı tutulur: sheet.filter.hidden.
// sheet.freeze: { rows, cols } (baştan sayılan donmuş satır / sütun adedi).
// Gizli satır/sütun çizimde `visibility: collapse` ile kapatılır (<tr> ve <colgroup><col>): birleşik hücrelerin
// rowSpan/colSpan değerleri bozulmaz, kapatılan bölüme denk gelen kısım kırpılır.

function flagMap(src) {
  const out = {};
  if (Array.isArray(src)) src.forEach((i) => { const n = Number(i); if (Number.isInteger(n) && n >= 0) out[n] = 1; });
  else if (src && typeof src === 'object') Object.keys(src).forEach((k) => { const n = Number(k); if (src[k] && Number.isInteger(n) && n >= 0) out[n] = 1; });
  return out;
}
const validRect = (g) => !!g && [g.r1, g.c1, g.r2, g.c2].every(Number.isInteger) && g.r1 >= 0 && g.c1 >= 0 && g.r2 >= g.r1 && g.c2 >= g.c1;

// Dosyadan / anlık görüntüden gelen sayfa verisinden görünüm durumunu (gizli satırlar, süzgeç, dondurma, koşullu biçim) kurar
function loadViewState(s) {
  const hiddenRows = flagMap(s.hiddenRows), hiddenCols = flagMap(s.hiddenCols);
  let filter = null;
  const f = s.filter;
  if (f && validRect(f.ref)) {
    const ref = { r1: f.ref.r1, c1: f.ref.c1, r2: Math.min(f.ref.r2, MAX_ROWS - 1), c2: Math.min(f.ref.c2, MAX_COLS - 1) };
    filter = { ref, cols: {}, hidden: {} };
    Object.entries(f.cols || {}).forEach(([c, cr]) => { if (cr && Array.isArray(cr.values)) filter.cols[Number(c)] = { values: cr.values.map(String) }; });
    if (f.hidden) filter.hidden = flagMap(f.hidden);
    else {
      // Dosyadan: süzgeç aralığındaki gizli satırlar süzgeç sonucu sayılır (ölçütler dosyada tutulamaz)
      for (let r = ref.r1 + 1; r <= ref.r2; r++) if (hiddenRows[r]) { filter.hidden[r] = 1; delete hiddenRows[r]; }
    }
  }
  const fz = s.freeze;
  const freeze = fz && (fz.rows > 0 || fz.cols > 0)
    ? { rows: Math.min(MAX_ROWS - 1, Math.max(0, Math.round(fz.rows) || 0)), cols: Math.min(MAX_COLS - 1, Math.max(0, Math.round(fz.cols) || 0)) } : null;
  return { hiddenRows, hiddenCols, filter, freeze, condFmts: normalizeCondFmts(s.condFmts) };
}

// Kayıt için: dizin listeleri, süzgeç aralığı, geçerli dondurma, koşullu biçimler
function saveViewState(s) {
  const all = { ...(s.hiddenRows || {}), ...((s.filter && s.filter.hidden) || {}) };
  const hiddenRows = Object.keys(all).map(Number).filter((i) => i < MAX_ROWS).sort((a, b) => a - b);
  const hiddenCols = Object.keys(s.hiddenCols || {}).map(Number).filter((i) => i < MAX_COLS).sort((a, b) => a - b);
  const filter = s.filter && s.filter.ref ? { ref: { ...s.filter.ref, r2: Math.min(s.filter.ref.r2, MAX_ROWS - 1), c2: Math.min(s.filter.ref.c2, MAX_COLS - 1) } } : null;
  const fz = effFreeze(s);
  const condFmts = (s.condFmts || []).filter((e) => (e.ref ? e.ref.r1 < MAX_ROWS && e.ref.c1 < MAX_COLS : !!e.rawRef))
    .map((e) => { const x = structuredClone(e); if (x.ref) { x.ref.r2 = Math.min(x.ref.r2, MAX_ROWS - 1); x.ref.c2 = Math.min(x.ref.c2, MAX_COLS - 1); } return x; });
  return { hiddenRows, hiddenCols, filter, freeze: fz ? { ...fz } : null, condFmts };
}

// Satır/sütun ekleme (n > 0) ve silme (n < 0) sonrası görünüm durumunu kaydır. Dondurma Excel'deki gibi sayıdır, kaymaz.
function shiftViewState(sh, axis, at, n) {
  if (axis === 'r') {
    sh.hiddenRows = shiftMap(sh.hiddenRows || {}, at, n);
    if (sh.filter) sh.filter.hidden = shiftMap(sh.filter.hidden || {}, at, n);
  } else {
    sh.hiddenCols = shiftMap(sh.hiddenCols || {}, at, n);
    if (sh.filter) sh.filter.cols = shiftMap(sh.filter.cols || {}, at, n);
  }
  if (sh.filter) {
    shiftRefs([sh.filter], axis, at, n);
    if (!sh.filter.ref) sh.filter = null;
  }
  shiftRefs(sh.condFmts || [], axis, at, n);
  sh.condFmts = (sh.condFmts || []).filter((e) => e.ref || e.rawRef);
}

// Taşıma (order[yeni] = eski): gizli satır/sütunlar satırla birlikte gider; süzgeç / koşullu biçim aralıkları konumsal kalır
function permuteViewState(sh, axis, order) {
  if (axis === 'r') {
    sh.hiddenRows = permuteMap(sh.hiddenRows || {}, order);
    if (sh.filter) sh.filter.hidden = permuteMap(sh.filter.hidden || {}, order);
  } else {
    sh.hiddenCols = permuteMap(sh.hiddenCols || {}, order);
    if (sh.filter) sh.filter.cols = permuteMap(sh.filter.cols || {}, order);
  }
}

function rowHidden(r, sh = sheet()) { return !!((sh.hiddenRows && sh.hiddenRows[r]) || (sh.filter && sh.filter.hidden && sh.filter.hidden[r])); }
function colHidden(c, sh = sheet()) { return !!(sh.hiddenCols && sh.hiddenCols[c]); }
// r'den d yönünde (+1 / -1) bir sonraki görünür satır / sütun (sınırı aşabilir; selectCell kırpar)
function nextRow(r, d) { let i = r + d; while (i >= 0 && i < MAX_ROWS && rowHidden(i)) i += d; return i; }
function nextCol(c, d) { let i = c + d; while (i >= 0 && i < MAX_COLS && colHidden(i)) i += d; return i; }
function visibleRowNear(r, d, rows) {
  let i = nextRow(r, d);
  if (i < 0 || i >= rows) i = nextRow(r, -d);
  return i < 0 || i >= rows ? r : i;
}
function visibleColNear(c, d, cols) {
  let i = nextCol(c, d);
  if (i < 0 || i >= cols) i = nextCol(c, -d);
  return i < 0 || i >= cols ? c : i;
}
function spanHasHidden(axis, s, e) {
  const m = (axis === 'r' ? sheet().hiddenRows : sheet().hiddenCols) || {};
  for (let i = s; i <= e; i++) if (m[i]) return true;
  return false;
}
function hasHiddenRows(sh = sheet()) { return Object.keys(sh.hiddenRows || {}).length > 0; }
function hasHiddenCols(sh = sheet()) { return Object.keys(sh.hiddenCols || {}).length > 0; }

// axis 'r' | 'c'; [s, s+n) aralığını gizle / göster. Değişiklik olduysa true
function setHiddenSpan(axis, s, n, hide) {
  const sh = sheet();
  const key = axis === 'r' ? 'hiddenRows' : 'hiddenCols';
  const m = { ...(sh[key] || {}) };
  let changed = false;
  for (let i = s; i < s + n; i++) {
    if (hide ? !m[i] : m[i]) changed = true;
    if (hide) m[i] = 1; else delete m[i];
  }
  if (!changed) return false;
  beginOp();
  sh[key] = m;
  setDirty(true);
  return true;
}
function hideRows(s, n) {
  if (!setHiddenSpan('r', s, n, true)) return;
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus(n > 1 ? `${n} satır gizlendi` : 'Satır gizlendi', 1200);
}
function hideCols(s, n) {
  if (!setHiddenSpan('c', s, n, true)) return;
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus(n > 1 ? `${n} sütun gizlendi` : 'Sütun gizlendi', 1200);
}
function unhideRows(s, n) {
  if (!setHiddenSpan('r', s, n, false)) { showStatus('Seçimde elle gizlenmiş satır yok', 2000); return; }
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus('Gizli satırlar gösterildi', 1200);
}
function unhideCols(s, n) {
  if (!setHiddenSpan('c', s, n, false)) { showStatus('Seçimde gizli sütun yok', 2000); return; }
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus('Gizli sütunlar gösterildi', 1200);
}
function unhideAll(axis) {
  const sh = sheet();
  const key = axis === 'r' ? 'hiddenRows' : 'hiddenCols';
  if (!Object.keys(sh[key] || {}).length) return;
  beginOp();
  sh[key] = {};
  setDirty(true);
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus(axis === 'r' ? 'Tüm gizli satırlar gösterildi' : 'Tüm gizli sütunlar gösterildi', 1200);
}

// ---- Bölmeleri dondur ----

// Geçerli dondurma: birleşik hücre sınırı kesiyorsa dondurma uygulanmaz (sticky, satır/sütun yayılan hücreyi bozar)
function effFreeze(sh = sheet()) {
  const f = sh.freeze;
  if (!f || !(f.rows > 0 || f.cols > 0)) return null;
  const rows = f.rows || 0, cols = f.cols || 0;
  const crossing = (sh.merges || []).some((m) => (rows > 0 && m.r1 < rows && m.r2 >= rows) || (cols > 0 && m.c1 < cols && m.c2 >= cols));
  return crossing ? null : { rows, cols };
}

function setFreeze(rows, cols) {
  const sh = sheet();
  if (!rows && !cols) {
    if (!sh.freeze) { showStatus('Dondurulmuş bölme yok', 1500); return; }
    beginOp(); sh.freeze = null; setDirty(true); renderGrid(); showStatus('Bölmeler çözüldü', 1200);
    return;
  }
  const crossing = sheetMerges(sh).some((m) => (rows > 0 && m.r1 < rows && m.r2 >= rows) || (cols > 0 && m.c1 < cols && m.c2 >= cols));
  if (crossing) { showStatus('Birleştirilmiş hücre dondurma sınırını kesiyor; önce birleşmeyi kaldırın', 4000); return; }
  if (gridWrap.clientHeight > 0) {
    // Ekrana sığmayacak kadar çok satır/sütun dondurulmasın
    const z = state.zoom.excel || 1;
    let h = DEF_ROW_H, w = ROW_HEAD_W;
    for (let r = 0; r < rows; r++) if (!rowHidden(r, sh)) h += rowHeight(r);
    for (let c = 0; c < cols; c++) if (!colHidden(c, sh)) w += colWidth(c);
    if (h * z > gridWrap.clientHeight * 0.6 || w * z > gridWrap.clientWidth * 0.7) { showStatus('Dondurulacak bölme ekrana sığmıyor; daha az satır/sütun seçin', 4000); return; }
  }
  const cur = sh.freeze;
  if (cur && cur.rows === rows && cur.cols === cols) return;
  beginOp();
  sh.freeze = { rows, cols };
  setDirty(true);
  renderGrid();
  showStatus(`Dondurulan: ${rows ? rows + ' satır' : ''}${rows && cols ? ', ' : ''}${cols ? cols + ' sütun' : ''}`, 1500);
}
function freezeAtSelection() {
  const g = selRange();
  if (!g.r1 && !g.c1) { showStatus('Önce dondurma sınırının sağ altındaki hücreyi seçin (üstü ve solu donar)', 3500); return; }
  setFreeze(g.r1, g.c1);
}

// Dondurulmuş satırların (üstten) ve sütunların (soldan) yapışma ofsetleri. Sütun ofsetleri çizimde genişliklerden,
// satır ofsetleri (içerik satır yüksekliğini büyütebilir) yerleşimden ölçülür; zoom için yerel birime çevrilir.
function applyFreezeOffsets() {
  const fz = effFreeze();
  if (!fz || !fz.rows || state.mode !== 'excel') return;
  const tb = grid.tBodies[0];
  if (!tb || gridWrap.clientHeight === 0) return;
  const z = state.zoom.excel || 1;
  const t0 = grid.getBoundingClientRect().top;
  for (let r = 0; r < fz.rows && r < tb.rows.length; r++) {
    const tr = tb.rows[r];
    const top = Math.round(((tr.getBoundingClientRect().top - t0) / z) * 100) / 100;
    for (const cell of tr.cells) if (cell.classList.contains('fr')) cell.style.top = `${top}px`;
  }
}

// Ekran pikseli: başlıkların ve dondurulmuş bölmenin kapladığı üst ve sol bant (kaydırmada altında kalmamak için)
function freezeInsets() {
  const z = state.zoom.excel || 1;
  let top = (grid.tHead ? grid.tHead.offsetHeight : DEF_ROW_H) * z;
  let left = ROW_HEAD_W * z;
  const fz = effFreeze();
  if (fz && fz.rows) {
    const tb = grid.tBodies[0];
    let last = -1;
    for (let r = 0; r < fz.rows; r++) if (!rowHidden(r)) last = r;
    if (last >= 0 && tb && tb.rows[last]) top = tb.rows[last].getBoundingClientRect().bottom - grid.getBoundingClientRect().top;
  }
  if (fz && fz.cols) {
    let w = ROW_HEAD_W;
    for (let c = 0; c < fz.cols; c++) if (!colHidden(c)) w += colWidth(c);
    left = w * z;
  }
  return { top, left, fz };
}

// ===================== Excel: sırala ve filtrele =====================
// sheet.filter = { ref:{r1,c1,r2,c2}, cols:{ [c]: { values:[gösterim metinleri] } }, hidden:{ [r]: 1 } }
// Başlık satırı ref.r1'dir. Süzgeç satırları elle gizlemeden AYRI (filter.hidden) tutulur; veri değişince kendiliğinden
// yeniden uygulanmaz (Excel gibi): "Filtreyi yeniden uygula" ya da bir sütunda Tamam.

// Sıralama anahtarı: t 0 sayı/tarih < 1 metin < 2 mantıksal < 3 hata < 4 boş (boşlar her zaman sonda)
function sortKeyOf(r, c) {
  const raw = getCell(r, c);
  if (isFormula(raw)) {
    const v = calcValue(r, c);
    if (v === null || v === undefined || v === '') return { t: 4 };
    if (isErr(v)) return { t: 3, v: v.err };
    if (typeof v === 'number') return { t: 0, v };
    if (typeof v === 'boolean') return { t: 2, v: v ? 1 : 0 };
    const d = parseDateText(String(v));
    return d !== null ? { t: 0, v: d } : { t: 1, v: String(v) };
  }
  if (raw === '') return { t: 4 };
  const n = parseNum(raw);
  if (n !== null) return { t: 0, v: n };
  const d = parseDateText(raw);
  return d !== null ? { t: 0, v: d } : { t: 1, v: raw };
}
const sortCollator = new Intl.Collator('tr-TR', { sensitivity: 'accent', numeric: false });
function cmpSortKeys(a, b, asc) {
  if (a.t === 4 || b.t === 4) return a.t === b.t ? 0 : a.t === 4 ? 1 : -1; // boşlar her iki yönde de sonda
  let d;
  if (a.t !== b.t) d = a.t - b.t;
  else if (a.t === 1 || a.t === 3) d = sortCollator.compare(a.v, b.v);
  else d = a.v - b.v;
  return asc ? d : -d;
}

const sortOpts = { header: null }; // null: otomatik; true/false: kullanıcının menüden verdiği karar (sıralama sonrası sıfırlanır)

// Sıralanacak alan: süzgeç içindeyse süzgeç aralığı, çoklu seçimse seçim, tek hücredeyse çevresindeki dolu blok
function sortContext() {
  const sh = sheet();
  const f = sh.filter;
  if (!isMulti() && f && state.sel.r >= f.ref.r1 && state.sel.r <= filterEndRow(f) && state.sel.c >= f.ref.c1 && state.sel.c <= f.ref.c2) {
    return { g: { ...f.ref, r2: filterEndRow(f) }, header: true, guessed: true, inFilter: true };
  }
  const g = isMulti() ? { ...selRange() } : regionAround(state.sel.r, state.sel.c);
  const guess = guessHeader(g);
  return { g, header: sortOpts.header === null ? guess : sortOpts.header, guessed: guess, inFilter: false };
}

// İlk satır başlık mı? Hepsi metin (sayı/tarih/formül değil) ve altında sayı/tarih var ya da ilk satır kalın / dolgulu
function guessHeader(g) {
  if (g.r2 <= g.r1) return false;
  let texts = 0, cue = false;
  for (let c = g.c1; c <= g.c2; c++) {
    const raw = getCell(g.r1, c);
    if (raw === '') continue;
    const k = sortKeyOf(g.r1, c);
    if (isFormula(raw) || k.t !== 1) return false;
    texts++;
    const f = getFmt(g.r1, c);
    if (f && (f.b || f.fill)) cue = true;
    const below = sortKeyOf(g.r1 + 1, c);
    if (below.t === 0) cue = true;
  }
  return texts > 0 && cue;
}

// col: sıralanacak sütun (varsayılan etkin hücrenin sütunu); asc: artan. Alan birleştirilmiş hücre içeriyorsa reddedilir.
function sortSelection(asc, col = null, forceHeader = null, region = null) {
  const ctx = region ? { g: region, header: true } : sortContext();
  const g = ctx.g;
  const hdr = forceHeader !== null ? forceHeader : ctx.header;
  if (g.c1 === g.c2 && g.r1 === g.r2 && getCell(g.r1, g.c1) === '') { showStatus('Sıralamak için veri bulunan bir hücreyi seçin', 2500); return false; }
  if (rangeSize(g) > MAX_OP_CELLS) { showStatus('Alan çok büyük'); return false; }
  if (sheetMerges().some((m) => rectsIntersect(m, g))) { showStatus('Birleştirilmiş hücre içeren alan sıralanamaz; önce birleşmeyi kaldırın', 4000); return false; }
  const sc = Math.max(g.c1, Math.min(g.c2, col === null ? state.sel.c : col));
  const first = g.r1 + (hdr ? 1 : 0);
  const fl = sheet().filter;
  const slots = [];
  for (let r = first; r <= g.r2; r++) if (!(fl && fl.hidden[r])) slots.push(r); // süzgeçle gizli satırlar yerinde kalır
  if (slots.length < 2) { showStatus('Sıralanacak yeterli satır yok', 2000); return false; }
  const keyed = slots.map((r, i) => ({ r, i, k: sortKeyOf(r, sc) }));
  keyed.sort((a, b) => cmpSortKeys(a.k, b.k, asc) || a.i - b.i); // kararlı
  if (keyed.every((x, i) => x.r === slots[i])) { showStatus('Zaten sıralı', 1200); sortOpts.header = null; return true; }
  const sh = sheet();
  const data = sh.data;
  const cols = [];
  for (let c = g.c1; c <= g.c2; c++) cols.push(c);
  const snap = new Map();
  slots.forEach((r) => snap.set(r, { vals: cols.map((c) => getCell(r, c)), fmts: cols.map((c) => (sh.fmt[fmtKey(r, c)] ? { ...sh.fmt[fmtKey(r, c)] } : null)), notes: cols.map((c) => getNote(r, c)) }));
  beginOp();
  slots.forEach((tr, j) => {
    const src = keyed[j].r, s = snap.get(src);
    while (data.length <= tr) data.push([]);
    cols.forEach((c, ci) => {
      let v = s.vals[ci];
      if (isFormula(v)) v = shiftFormula(v, tr - src, 0); // göreli başvurular satırla birlikte kayar (Excel gibi)
      const row = data[tr];
      if (v === '' && row.length <= c) { /* boş hücre: uzatma */ } else { while (row.length <= c) row.push(''); row[c] = v; }
      const k = fmtKey(tr, c);
      if (s.fmts[ci]) sh.fmt[k] = s.fmts[ci]; else delete sh.fmt[k];
      if (s.notes[ci]) { if (!sh.notes) sh.notes = {}; sh.notes[k] = s.notes[ci]; } else if (sh.notes) delete sh.notes[k]; // not satırla birlikte gider
    });
  });
  sortOpts.header = null;
  setDirty(true);
  invalidateCalc();
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus(`Sıralandı: ${colName(sc)} sütunu ${asc ? 'A → Z' : 'Z → A'} (${slots.length} satır)`, 1800);
  return true;
}

function filterHasCriteria(f) { return !!f && Object.keys(f.cols).length > 0; }

// Süzgeç aralığının son satırı: alt satırlar süzgeç sütunlarında doluysa aralık onlara kadar uzar
function filterEndRow(f) {
  let r2 = f.ref.r2;
  const filled = (r) => { for (let c = f.ref.c1; c <= f.ref.c2; c++) if (getCell(r, c) !== '') return true; return false; };
  while (r2 + 1 < MAX_ROWS && filled(r2 + 1)) r2++;
  return r2;
}

function toggleFilter() {
  if (state.mode !== 'excel') return;
  const sh = sheet();
  if (sh.filter) {
    beginOp(); sh.filter = null; setDirty(true); renderGrid(); selectCell(state.sel.r, state.sel.c);
    showStatus('Filtre kapatıldı', 1200);
    return;
  }
  const g = isMulti() ? { ...selRange() } : regionAround(state.sel.r, state.sel.c);
  if (g.r1 === g.r2 && g.c1 === g.c2 && getCell(g.r1, g.c1) === '') { showStatus('Filtre için veri bulunan bir hücreyi seçin', 2500); return; }
  if (sheetMerges().some((m) => rectsIntersect(m, g))) { showStatus('Birleştirilmiş hücre içeren aralığa filtre eklenemez; önce birleşmeyi kaldırın', 4000); return; }
  beginOp();
  sh.filter = { ref: g, cols: {}, hidden: {} };
  sh.filter.ref.r2 = filterEndRow(sh.filter);
  setDirty(true);
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  showStatus(`Filtre eklendi: ${refText(sh.filter.ref)} (başlık: ${g.r1 + 1}. satır)`, 2000);
}

// Ölçütleri uygular: ref'i bitişik dolu satırlara uzatır, uymayan satırları filter.hidden'a koyar
function reapplyFilter(quiet = false) {
  const sh = sheet(), f = sh.filter;
  if (!f) return;
  if (sheetMerges().some((m) => rectsIntersect(m, { ...f.ref, r2: filterEndRow(f) }))) { showStatus('Filtre aralığında birleştirilmiş hücre var; uygulanamadı', 4000); return; }
  beginOp();
  f.ref.r2 = filterEndRow(f);
  const crit = Object.entries(f.cols).filter(([, v]) => v && v.values).map(([c, v]) => [Number(c), new Set(v.values)]);
  const hidden = {};
  for (let r = f.ref.r1 + 1; r <= f.ref.r2; r++) {
    if (crit.some(([c, set]) => !set.has(cellDisplayText(r, c)))) hidden[r] = 1;
  }
  f.hidden = hidden;
  setDirty(true);
  renderGrid();
  selectCell(state.sel.r, state.sel.c);
  if (!quiet) showStatus('Filtre yeniden uygulandı', 1200);
}

function clearFilterCriteria() {
  const f = sheet().filter;
  if (!f || !filterHasCriteria(f)) return;
  beginOp();
  f.cols = {};
  setDirty(true);
  reapplyFilter(true);
  showStatus('Filtre ölçütleri temizlendi', 1200);
}

// Araç çubuğundaki "120 kayıttan 14'ü" bilgisi
function updateFilterInfo() {
  const el = $('#filterInfo');
  if (!el) return;
  const f = state.mode === 'excel' ? sheet().filter : null;
  const hid = f ? Object.keys(f.hidden).length : 0;
  if (!f || (!hid && !filterHasCriteria(f))) { el.textContent = ''; el.classList.add('hidden'); return; }
  const total = f.ref.r2 - f.ref.r1;
  el.textContent = `${total} kayıttan ${Math.max(0, total - hid)} bulundu`;
  el.classList.remove('hidden');
}

// ---- Süzgeç paneli ----

const fltPanel = $('#fltPanel');
function closeFilterPanel() { if (fltPanel) fltPanel.classList.add('hidden'); }
const fltFold = (s) => String(s).toLocaleLowerCase('tr').replace(/ı/g, 'i');

function openFilterPanel(c, td) {
  const sh = sheet(), f = sh.filter;
  if (!f) return;
  hidePopups();
  const r2 = filterEndRow(f);
  const others = Object.entries(f.cols).filter(([k, v]) => Number(k) !== c && v && v.values).map(([k, v]) => [Number(k), new Set(v.values)]);
  const items = new Map(); // gösterim metni => { text, key, n }
  for (let r = f.ref.r1 + 1; r <= r2; r++) {
    if (others.some(([k, set]) => !set.has(cellDisplayText(r, k)))) continue; // diğer sütunların süzgecine uyanlar
    const t = cellDisplayText(r, c);
    const it = items.get(t);
    if (it) it.n++; else items.set(t, { text: t, key: sortKeyOf(r, c), n: 1 });
  }
  const list = [...items.values()].sort((a, b) => cmpSortKeys(a.key, b.key, true) || sortCollator.compare(a.text, b.text));
  const crit = f.cols[c];
  const checked = crit ? new Set(crit.values) : null;

  fltPanel.innerHTML = '';
  const mk = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; };
  const btn = (label, fn, cls = 'flt-btn') => { const b = mk('button', cls, label); b.type = 'button'; b.addEventListener('click', fn); return b; };
  fltPanel.appendChild(mk('div', 'flt-title', `Sütun ${colName(c)}: ${cellDisplayText(f.ref.r1, c) || '(başlıksız)'}`));
  fltPanel.appendChild(btn('A → Z sırala', () => { closeFilterPanel(); sortSelection(true, c, true, { ...f.ref, r2: r2 }); }));
  fltPanel.appendChild(btn('Z → A sırala', () => { closeFilterPanel(); sortSelection(false, c, true, { ...f.ref, r2: r2 }); }));
  const clr = btn('Bu sütundaki filtreyi temizle', () => {
    closeFilterPanel();
    beginOp(); delete f.cols[c]; setDirty(true); reapplyFilter(true);
  });
  clr.disabled = !crit;
  fltPanel.appendChild(clr);
  const search = mk('input', 'flt-search');
  search.type = 'text'; search.placeholder = 'Ara'; search.autocomplete = 'off'; search.spellcheck = false;
  fltPanel.appendChild(search);
  const all = mk('label', 'flt-item flt-all');
  const allCb = document.createElement('input'); allCb.type = 'checkbox';
  all.append(allCb, document.createTextNode(' (Tümünü seç)'));
  fltPanel.appendChild(all);
  const box = mk('div', 'flt-list');
  const rows = list.map((it) => {
    const row = mk('label', 'flt-item');
    const cb = document.createElement('input'); cb.type = 'checkbox'; cb.checked = !checked || checked.has(it.text);
    const t = mk('span', 'flt-text', it.text === '' ? '(Boş)' : it.text);
    if (it.text === '') t.classList.add('blank');
    row.append(cb, t, mk('span', 'flt-n', String(it.n)));
    box.appendChild(row);
    return { it, cb, row };
  });
  fltPanel.appendChild(box);
  const syncAll = () => {
    const vis = rows.filter((x) => x.row.style.display !== 'none');
    const on = vis.filter((x) => x.cb.checked).length;
    allCb.checked = vis.length > 0 && on === vis.length;
    allCb.indeterminate = on > 0 && on < vis.length;
  };
  allCb.addEventListener('change', () => { rows.forEach((x) => { if (x.row.style.display !== 'none') x.cb.checked = allCb.checked; }); syncAll(); });
  rows.forEach((x) => x.cb.addEventListener('change', syncAll));
  search.addEventListener('input', () => {
    const q = fltFold(search.value.trim());
    // Excel gibi: arama yazılınca yalnızca eşleşenler işaretli kalır
    rows.forEach((x) => { const hit = !q || fltFold(x.it.text === '' ? '(Boş)' : x.it.text).includes(q); x.row.style.display = hit ? '' : 'none'; if (q) x.cb.checked = hit; });
    if (!q) rows.forEach((x) => { x.cb.checked = !checked || checked.has(x.it.text); });
    syncAll();
  });
  syncAll();
  const foot = mk('div', 'flt-foot');
  const ok = btn('Tamam', () => {
    const sel = rows.filter((x) => x.cb.checked).map((x) => x.it.text);
    closeFilterPanel();
    beginOp();
    if (sel.length === rows.length) delete f.cols[c]; else f.cols[c] = { values: sel };
    setDirty(true);
    reapplyFilter(true);
  }, 'flt-btn primary');
  foot.append(ok, btn('İptal', () => { closeFilterPanel(); selectCell(state.sel.r, state.sel.c); }));
  fltPanel.appendChild(foot);

  fltPanel.classList.remove('hidden');
  const rc = td.getBoundingClientRect();
  const pw = fltPanel.offsetWidth, ph = fltPanel.offsetHeight;
  fltPanel.style.left = `${Math.max(4, Math.min(rc.right - pw, window.innerWidth - pw - 4))}px`;
  fltPanel.style.top = `${Math.max(4, Math.min(rc.bottom + 2, window.innerHeight - ph - 4))}px`;
  search.focus();
}
document.addEventListener('mousedown', (e) => {
  if (fltPanel && !fltPanel.classList.contains('hidden') && !fltPanel.contains(e.target)) closeFilterPanel();
}, true);
if (fltPanel) {
  fltPanel.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeFilterPanel(); selectCell(state.sel.r, state.sel.c); }
    else if (e.key === 'Enter' && e.target.tagName !== 'BUTTON') { e.preventDefault(); const ok = fltPanel.querySelector('.primary'); if (ok) ok.click(); }
  });
}
window.addEventListener('blur', closeFilterPanel);
window.addEventListener('resize', closeFilterPanel);
gridWrap.addEventListener('scroll', closeFilterPanel);

// Süzgeç düğmesi (başlık hücresinin sağ alt köşesindeki ▾ — hücre içeriğine dokunmamak için CSS ::after) tıklaması
function filterButtonHit(td, e) {
  if (!td.classList.contains('flt')) return false;
  const rc = td.getBoundingClientRect();
  const z = state.zoom.excel || 1;
  return e.clientX >= rc.right - 22 * z && e.clientY >= rc.bottom - 22 * z;
}

function sortMenuItems() {
  const sh = sheet(), f = sh.filter;
  const ctx = sortContext();
  const hasCrit = filterHasCriteria(f);
  return [
    { label: 'Küçükten büyüğe sırala (A → Z)', hint: refText(ctx.g), action: () => sortSelection(true) },
    { label: 'Büyükten küçüğe sırala (Z → A)', action: () => sortSelection(false) },
    { label: 'İlk satır başlık', hint: ctx.header ? '✓' : '', disabled: ctx.inFilter, action: () => { sortOpts.header = !ctx.header; showStatus(sortOpts.header ? 'İlk satır başlık sayılacak' : 'İlk satır başlık sayılmayacak', 1500); } },
    { sep: true },
    { label: f ? 'Filtreyi kapat' : 'Filtre ekle', hint: 'Ctrl+Shift+L', action: toggleFilter },
    { label: 'Filtreyi yeniden uygula', disabled: !f, action: () => reapplyFilter() },
    { label: 'Filtre ölçütlerini temizle', disabled: !hasCrit, action: clearFilterCriteria },
    { sep: true },
    { label: 'Tüm gizli satırları göster', disabled: !hasHiddenRows(), action: () => unhideAll('r') },
    { label: 'Tüm gizli sütunları göster', disabled: !hasHiddenCols(), action: () => unhideAll('c') },
  ];
}

function freezeMenuItems() {
  const fz = sheet().freeze;
  const g = selRange();
  return [
    { label: 'Üst satırı dondur', hint: fz && fz.rows === 1 && !fz.cols ? '✓' : '', action: () => setFreeze(1, 0) },
    { label: 'İlk sütunu dondur', hint: fz && fz.cols === 1 && !fz.rows ? '✓' : '', action: () => setFreeze(0, 1) },
    { label: 'Bölmeleri dondur', hint: `${colName(g.c1)}${g.r1 + 1} üstü ve solu`, action: freezeAtSelection },
    { sep: true },
    { label: 'Bölmeleri çöz', disabled: !fz, action: () => setFreeze(0, 0) },
  ];
}

// ===================== Excel: koşullu biçimlendirme =====================
// sheet.condFmts = [{ ref:{r1,c1,r2,c2}, type, op, v1, v2, style:{fill,color,b,i} }], dizi sırası = öncelik (ilk kural en yüksek).
//   type 'cell' (op gt|lt|between|eq|ne|ge|le; v1, v2), 'text' (op contains; v1), 'dup' (op dup|unique),
//   'blank' (op blank|nonblank), 'top' (op top|bottom; n; pct), 'scale' (colors: 2 ya da 3 renk, stil yok).
//   { ref | rawRef, raw } : Excel'in tanınmayan kuralı (formül, veri çubuğu, simge kümesi…); gösterilmez, dosyaya aynen yazılır.
//   dxf: Excel'den gelen, Yazgaç'ın tanımadığı stil öğelerini (kenarlık vb.) içeren biçim; kural düzenlenince atılır.
// Değerlendirme hücrenin HESAPLANMIŞ değeri üzerinden yapılır; sonuç yalnızca çizimde hücrenin kendi biçiminin üstüne
// bindirilir (model fmt değişmez). Sonuçlar etkin sayfa için önbelleğe alınır (cfCache; invalidateCalc ile sıfırlanır).

const CF_TYPES = ['cell', 'text', 'dup', 'blank', 'top', 'scale'];
const CF_OP_TEXT = { gt: 'büyüktür', lt: 'küçüktür', between: 'arasında', eq: 'eşittir', ne: 'eşit değildir', ge: 'büyük veya eşittir', le: 'küçük veya eşittir' };
const CF_PRESETS = [
  { key: 'lred', label: 'Açık kırmızı dolgu, koyu kırmızı metin', style: { fill: '#ffc7ce', color: '#9c0006' } },
  { key: 'yellow', label: 'Sarı dolgu, koyu sarı metin', style: { fill: '#ffeb9c', color: '#9c5700' } },
  { key: 'green', label: 'Yeşil dolgu, koyu yeşil metin', style: { fill: '#c6efce', color: '#006100' } },
  { key: 'lredfill', label: 'Açık kırmızı dolgu', style: { fill: '#ffc7ce' } },
  { key: 'redtext', label: 'Koyu kırmızı metin', style: { color: '#9c0006' } },
  { key: 'boldred', label: 'Kalın kırmızı metin', style: { color: '#c00000', b: true } },
  { key: 'custom', label: 'Özel biçim', style: null },
];
const CF_SCALES = [
  { label: 'Yeşil – Sarı – Kırmızı', colors: ['#63be7b', '#ffeb84', '#f8696b'] },
  { label: 'Kırmızı – Sarı – Yeşil', colors: ['#f8696b', '#ffeb84', '#63be7b'] },
  { label: 'Beyaz – Yeşil (2 renk)', colors: ['#ffffff', '#63be7b'] },
  { label: 'Beyaz – Kırmızı (2 renk)', colors: ['#ffffff', '#f8696b'] },
  { label: 'Beyaz – Mavi (2 renk)', colors: ['#ffffff', '#5a8ac6'] },
  { label: 'Kırmızı – Beyaz (2 renk)', colors: ['#f8696b', '#ffffff'] },
];

function normalizeCondFmts(list) {
  const out = [];
  (list || []).forEach((e) => {
    if (!e || typeof e !== 'object') return;
    const x = structuredClone(e);
    if (x.ref) {
      if (!validRect(x.ref) || x.ref.r1 >= MAX_ROWS || x.ref.c1 >= MAX_COLS) return;
      x.ref.r2 = Math.min(x.ref.r2, MAX_ROWS - 1); x.ref.c2 = Math.min(x.ref.c2, MAX_COLS - 1);
    } else if (!x.rawRef) return;
    if (!x.raw && !CF_TYPES.includes(x.type)) return;
    out.push(x);
  });
  return out;
}

function sheetCondFmts(sh = sheet()) { if (!sh.condFmts) sh.condFmts = []; return sh.condFmts; }

const cfFold = (s) => String(s).toLocaleLowerCase('tr').replace(/ı/g, 'i');
const cfConstNum = (x) => { const n = parseNum(x); return n !== null ? n : parseDateText(String(x ?? '')); };

// Hücrenin hesaplanmış değeri: { k: 'blank'|'num'|'text'|'bool'|'err', n, s }
function cfVal(r, c) {
  const raw = getCell(r, c);
  if (isFormula(raw)) {
    const v = calcValue(r, c);
    if (v === null || v === undefined || v === '') return { k: 'blank' };
    if (isErr(v)) return { k: 'err', s: v.err };
    if (typeof v === 'number') return { k: 'num', n: v, s: fmtNum(v) };
    if (typeof v === 'boolean') return { k: 'bool', s: v ? 'DOĞRU' : 'YANLIŞ' };
    return { k: 'text', s: String(v) };
  }
  if (raw === '') return { k: 'blank' };
  const n = parseNum(raw);
  if (n !== null) return { k: 'num', n, s: raw };
  const d = parseDateText(raw);
  if (d !== null) return { k: 'num', n: d, s: raw };
  return { k: 'text', s: raw };
}

// "Hücre değeri" kuralı. Boş hücreler eşleşmez (Excel'de boşlar 0 gibi karşılaştırılır; Yazgaç bilinçli olarak farklı)
function cfCellTest(e, v) {
  if (v.k === 'blank' || v.k === 'err') return false;
  const a = cfConstNum(e.v1), b = e.op === 'between' ? cfConstNum(e.v2) : null;
  const numeric = a !== null && (e.op !== 'between' || b !== null);
  if (e.op === 'between') {
    if (v.k === 'num' && numeric) return v.n >= Math.min(a, b) && v.n <= Math.max(a, b);
    const s = cfFold(v.s), x = cfFold(e.v1), y = cfFold(e.v2);
    return v.k !== 'num' && s.localeCompare(x, 'tr') >= 0 && s.localeCompare(y, 'tr') <= 0;
  }
  let cmp;
  if (v.k === 'num' && numeric) cmp = v.n - a;
  else if (v.k === 'num') cmp = -1;                 // Excel sıralaması: sayı < metin
  else if (numeric) cmp = 1;
  else cmp = cfFold(v.s).localeCompare(cfFold(e.v1), 'tr');
  switch (e.op) {
    case 'gt': return cmp > 0;
    case 'lt': return cmp < 0;
    case 'ge': return cmp >= 0;
    case 'le': return cmp <= 0;
    case 'eq': return cmp === 0;
    case 'ne': return cmp !== 0;
    default: return false;
  }
}

function hexRgb(h) { const n = parseInt(String(h).replace('#', '').padEnd(6, '0').slice(0, 6), 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; }
function rgbHex(a) { return `#${a.map((x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0')).join('')}`; }
function lerpColor(c1, c2, t) { const a = hexRgb(c1), b = hexRgb(c2); return rgbHex(a.map((x, i) => x + (b[i] - x) * t)); }

// Etkin sayfa için { anahtar: { fill, color, b, i } } tablosunu kurar (anahtar = r * MERGE_STRIDE + c)
function cfMap() {
  const sh = sheet();
  const list = sh.condFmts;
  if (!list || !list.length) return null;
  const { rows, cols } = dims();
  if (cfCache && cfCache.sh === sh && cfCache.rows === rows && cfCache.cols === cols) return cfCache.map;
  const map = new Map();
  const put = (r, c, st) => {
    const k = r * MERGE_STRIDE + c;
    let o = map.get(k);
    if (!o) { o = {}; map.set(k, o); }
    ['fill', 'color', 'b', 'i'].forEach((p) => { if (st[p] && o[p] === undefined) o[p] = st[p]; }); // önceki (yüksek öncelikli) kural kazanır
  };
  list.forEach((e) => {
    if (!e.ref || e.raw) return;
    const g = { r1: e.ref.r1, c1: e.ref.c1, r2: Math.min(e.ref.r2, rows - 1), c2: Math.min(e.ref.c2, cols - 1) };
    if (g.r2 < g.r1 || g.c2 < g.c1 || rangeSize(g) > 200000) return;
    const cells = [];
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (!isCovered(r, c)) cells.push({ r, c, v: cfVal(r, c) });
    const st = e.style || {};
    if (e.type === 'cell') cells.forEach((x) => { if (cfCellTest(e, x.v)) put(x.r, x.c, st); });
    else if (e.type === 'text') {
      const q = cfFold(e.v1 ?? '');
      if (q !== '') cells.forEach((x) => { if (x.v.k !== 'blank' && cfFold(cellDisplayText(x.r, x.c)).includes(q)) put(x.r, x.c, st); });
    } else if (e.type === 'blank') cells.forEach((x) => { if ((x.v.k === 'blank') === (e.op !== 'nonblank')) put(x.r, x.c, st); });
    else if (e.type === 'dup') {
      const count = new Map();
      const key = (v) => (v.k === 'num' ? `n${v.n}` : `s${cfFold(v.s)}`);
      cells.forEach((x) => { if (x.v.k !== 'blank') count.set(key(x.v), (count.get(key(x.v)) || 0) + 1); });
      cells.forEach((x) => { if (x.v.k === 'blank') return; const n = count.get(key(x.v)); if (e.op === 'unique' ? n === 1 : n > 1) put(x.r, x.c, st); });
    } else if (e.type === 'top') {
      const nums = cells.filter((x) => x.v.k === 'num');
      if (!nums.length) return;
      const sorted = nums.map((x) => x.v.n).sort((a, b) => (e.op === 'bottom' ? a - b : b - a));
      const k = e.pct ? Math.max(1, Math.floor((sorted.length * (e.n || 10)) / 100)) : Math.max(1, Math.round(e.n || 10));
      const edge = sorted[Math.min(k, sorted.length) - 1];
      nums.forEach((x) => { if (e.op === 'bottom' ? x.v.n <= edge : x.v.n >= edge) put(x.r, x.c, st); });
    } else if (e.type === 'scale') {
      const nums = cells.filter((x) => x.v.k === 'num');
      const cs = e.colors || [];
      if (!nums.length || cs.length < 2) return;
      const vals = nums.map((x) => x.v.n).sort((a, b) => a - b);
      const lo = vals[0], hi = vals[vals.length - 1];
      const mid = vals.length % 2 ? vals[(vals.length - 1) / 2] : (vals[vals.length / 2 - 1] + vals[vals.length / 2]) / 2;
      nums.forEach((x) => {
        const v = x.v.n;
        let col;
        if (cs.length === 2) col = lerpColor(cs[0], cs[1], hi === lo ? 0 : (v - lo) / (hi - lo));
        else if (v <= mid) col = lerpColor(cs[0], cs[1], mid === lo ? 1 : (v - lo) / (mid - lo));
        else col = lerpColor(cs[1], cs[2], hi === mid ? 0 : (v - mid) / (hi - mid));
        put(x.r, x.c, { fill: col });
      });
    }
  });
  cfCache = { sh, rows, cols, map };
  return map;
}
function cfStyleAt(r, c) {
  const m = cfMap();
  return m ? m.get(r * MERGE_STRIDE + c) || null : null;
}
const cfSig = (o) => `${o.fill || ''}|${o.color || ''}|${o.b ? 'b' : ''}${o.i ? 'i' : ''}`;

// Değerler değişince: kural aralıklarındaki hücrelerin bindirmesini yeniden değerlendir, değişenleri yeniden çiz
function refreshCondAll() {
  if (state.mode !== 'excel') return;
  const sh = sheet();
  const active = document.activeElement;
  const map = cfMap();
  const redo = (r, c) => { const td = cellEl(r, c); if (td && td !== active) renderCellContent(td, r, c); };
  if (map) {
    map.forEach((o, k) => {
      const r = Math.floor(k / MERGE_STRIDE), c = k % MERGE_STRIDE;
      const td = cellEl(r, c);
      if (td && td.dataset.cf !== cfSig(o)) redo(r, c);
    });
  }
  if (sh.condFmts && sh.condFmts.length === 0 && !grid.querySelector('td[data-cf]')) return;
  grid.querySelectorAll('td[data-cf]').forEach((td) => {
    const r = Number(td.dataset.r), c = Number(td.dataset.c);
    if (!map || !map.has(r * MERGE_STRIDE + c)) redo(r, c);
  });
}

function cfDescribe(e) {
  if (e.raw) return `Excel kuralı (${e.raw.type}${e.raw.operator ? ': ' + e.raw.operator : ''}) — düzenlenemez, dosyada korunur`;
  switch (e.type) {
    case 'cell': return `Hücre değeri ${CF_OP_TEXT[e.op] || e.op} ${e.v1}${e.op === 'between' ? ` ve ${e.v2}` : ''}`;
    case 'text': return `Metin içerir: "${e.v1}"`;
    case 'dup': return e.op === 'unique' ? 'Benzersiz değerler' : 'Yinelenen değerler';
    case 'blank': return e.op === 'nonblank' ? 'Boş olmayan hücreler' : 'Boş hücreler';
    case 'top': return `En ${e.op === 'bottom' ? 'küçük' : 'büyük'} ${e.n}${e.pct ? '%' : ''}`;
    case 'scale': return `Renk ölçeği (${(e.colors || []).length} renk)`;
    default: return e.type;
  }
}

function cfChanged(msg) {
  invalidateCalc();
  setDirty(true);
  renderGrid();
  highlightSel();
  if (msg) showStatus(msg, 1800);
}

function addCondFmt(entry) {
  beginOp();
  sheetCondFmts().unshift(entry); // yeni kural en yüksek öncelikte (Excel gibi)
  cfChanged(`Koşullu biçim eklendi: ${refText(entry.ref)}`);
}

function applyColorScale(colors) {
  const g = isMulti() ? selRange() : regionAround(state.sel.r, state.sel.c);
  if (rangeSize(g) > 200000) { showStatus('Alan çok büyük'); return; }
  addCondFmt({ ref: { ...g }, type: 'scale', colors: [...colors] });
}

// Seçimle kesişen kuralları kaldır (kural aralığı seçimin içindeyse tümüyle; kısmen kesişenler olduğu gibi kalır)
function clearCondFmts(scope) {
  const sh = sheet();
  const list = sheetCondFmts(sh);
  const g = selRange();
  const keep = scope === 'sheet' ? [] : list.filter((e) => !e.ref || !rectsIntersect(e.ref, g));
  if (keep.length === list.length) { showStatus('Silinecek koşullu biçim yok', 1800); return; }
  beginOp();
  sh.condFmts = keep;
  cfChanged(scope === 'sheet' ? 'Sayfadaki tüm koşullu biçimler silindi' : 'Seçimdeki koşullu biçimler silindi');
}

// ---- Kural diyaloğu ----

const cfDlg = $('#cfDlg');
const cfEl = {
  form: $('#cfForm'), title: $('#cfTitle'), ref: $('#cfRef'), l1: $('#cfL1'), v1: $('#cfV1'), l2: $('#cfL2'), v2: $('#cfV2'),
  n: $('#cfN'), pct: $('#cfPct'), preset: $('#cfPreset'), fillOn: $('#cfFillOn'), fill: $('#cfFill'), colorOn: $('#cfColorOn'),
  color: $('#cfColor'), b: $('#cfB'), i: $('#cfI'), preview: $('#cfPreview'),
};
let cfSpec = null;     // { type, op, title, l1 } açık diyalogdaki kural türü
let cfEditing = null;  // düzenlenen mevcut kural

// Diyalogdaki stil denetimlerinden biçimi oku / denetimleri biçime göre doldur
function cfStyleFromDialog() {
  const st = {};
  if (cfEl.fillOn.checked) st.fill = cfEl.fill.value;
  if (cfEl.colorOn.checked) st.color = cfEl.color.value;
  if (cfEl.b.checked) st.b = true;
  if (cfEl.i.checked) st.i = true;
  return st;
}
function cfStyleToDialog(st) {
  st = st || {};
  cfEl.fillOn.checked = !!st.fill; if (st.fill) cfEl.fill.value = st.fill;
  cfEl.colorOn.checked = !!st.color; if (st.color) cfEl.color.value = st.color;
  cfEl.b.checked = !!st.b;
  cfEl.i.checked = !!st.i;
  cfUpdatePreview();
}
function cfUpdatePreview() {
  const st = cfStyleFromDialog();
  const p = cfEl.preview.style;
  p.backgroundColor = st.fill || ''; p.color = st.color || ''; p.fontWeight = st.b ? 'bold' : ''; p.fontStyle = st.i ? 'italic' : '';
}

function openCfDialog(spec, existing = null) {
  hidePopups();
  cfSpec = spec;
  cfEditing = existing;
  cfEl.title.textContent = `${existing ? 'Kuralı düzenle' : 'Yeni kural'}: ${spec.title}`;
  cfEl.ref.value = refText(existing ? existing.ref : (isMulti() ? selRange() : regionAround(state.sel.r, state.sel.c)));
  cfDlg.classList.toggle('cf-v1', spec.type === 'cell' || spec.type === 'text');
  cfDlg.classList.toggle('cf-v2', spec.type === 'cell' && spec.op === 'between');
  cfDlg.classList.toggle('cf-top', spec.type === 'top');
  cfEl.l1.textContent = spec.type === 'text' ? 'İçerdiği metin' : spec.op === 'between' ? 'En az' : 'Değer';
  cfEl.l2.textContent = 'En çok';
  cfEl.v1.value = existing && existing.v1 !== undefined ? existing.v1 : '';
  cfEl.v2.value = existing && existing.v2 !== undefined ? existing.v2 : '';
  cfEl.n.value = existing && existing.n ? existing.n : 10;
  cfEl.pct.checked = !!(existing && existing.pct);
  cfEl.preset.value = existing ? 'custom' : 'lred';
  cfStyleToDialog(existing ? existing.style : CF_PRESETS[0].style);
  cfDlg.returnValue = 'cancel';
  cfDlg.showModal();
  (cfDlg.classList.contains('cf-v1') ? cfEl.v1 : cfEl.ref).focus();
}

fillSelect(cfEl.preset, CF_PRESETS.map((p) => p.label));
CF_PRESETS.forEach((p, i) => { cfEl.preset.options[i].value = p.key; });
cfEl.preset.addEventListener('change', () => {
  const p = CF_PRESETS.find((x) => x.key === cfEl.preset.value);
  if (p && p.style) cfStyleToDialog(p.style);
});
[cfEl.fillOn, cfEl.fill, cfEl.colorOn, cfEl.color, cfEl.b, cfEl.i].forEach((el) => el.addEventListener('input', () => { cfEl.preset.value = 'custom'; cfUpdatePreview(); }));

cfEl.form.addEventListener('submit', (e) => {
  const btn = e.submitter;
  if (!btn || btn.value !== 'ok') return;
  const bad = (msg, el) => { e.preventDefault(); showStatus(msg, 3500); if (el) el.focus(); };
  const g = parseRangeRef(cfEl.ref.value);
  if (!g || g.sheetIdx !== state.activeSheet) return bad('Uygulanacak hücreler anlaşılmadı. Bu sayfadan bir aralık yazın, örnek: B2:B50', cfEl.ref);
  if (rangeSize(g) > 200000) return bad('Alan çok büyük');
  const entry = { ref: { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }, type: cfSpec.type, op: cfSpec.op };
  if (cfSpec.type === 'cell' || cfSpec.type === 'text') {
    if (cfEl.v1.value.trim() === '') return bad('Bir değer yazın', cfEl.v1);
    entry.v1 = cfEl.v1.value.trim();
    if (cfSpec.op === 'between') {
      if (cfEl.v2.value.trim() === '') return bad('İkinci değeri yazın', cfEl.v2);
      entry.v2 = cfEl.v2.value.trim();
    }
  }
  if (cfSpec.type === 'top') {
    const n = Math.round(Number(cfEl.n.value));
    if (!(n >= 1)) return bad('Sayı en az 1 olmalı', cfEl.n);
    if (cfEl.pct.checked && n > 100) return bad('Yüzde en çok 100 olabilir', cfEl.n);
    entry.n = n; entry.pct = cfEl.pct.checked;
  }
  entry.style = cfStyleFromDialog();
  if (!Object.keys(entry.style).length) return bad('En az bir biçim seçin (dolgu, metin rengi, kalın ya da italik)');
  if (cfEditing) {
    beginOp();
    const list = sheetCondFmts();
    const i = list.indexOf(cfEditing);
    if (i >= 0) list[i] = entry; else list.unshift(entry);
    cfChanged('Kural güncellendi');
    if (cfMgrDlg.open) cfMgrRender();
  } else addCondFmt(entry);
});
cfDlg.addEventListener('close', () => { if (!cfMgrDlg.open) selectCell(state.sel.r, state.sel.c); });

// ---- Kural yöneticisi ----

const cfMgrDlg = $('#cfMgrDlg');
const cfList = $('#cfList');

function cfRuleSpec(e) {
  const titles = { gt: 'Büyüktür', lt: 'Küçüktür', between: 'Arasında', eq: 'Eşittir', ne: 'Eşit değildir', ge: 'Büyük veya eşittir', le: 'Küçük veya eşittir' };
  if (e.type === 'cell') return { type: 'cell', op: e.op, title: titles[e.op] || 'Hücre değeri' };
  if (e.type === 'text') return { type: 'text', op: 'contains', title: 'Metin içerir' };
  if (e.type === 'dup') return { type: 'dup', op: e.op, title: e.op === 'unique' ? 'Benzersiz değerler' : 'Yinelenen değerler' };
  if (e.type === 'blank') return { type: 'blank', op: e.op, title: e.op === 'nonblank' ? 'Boş olmayan hücreler' : 'Boş hücreler' };
  if (e.type === 'top') return { type: 'top', op: e.op, title: e.op === 'bottom' ? 'En küçük değerler' : 'En büyük değerler' };
  return null;
}

function cfMgrRender() {
  const list = sheetCondFmts();
  cfList.innerHTML = '';
  if (!list.length) { const d = document.createElement('div'); d.className = 'q-empty'; d.textContent = 'Bu sayfada koşullu biçim yok'; cfList.appendChild(d); return; }
  list.forEach((e, i) => {
    const row = document.createElement('div');
    row.className = 'cf-row';
    const sw = document.createElement('span');
    sw.className = 'cf-swatch';
    if (e.type === 'scale') sw.style.background = `linear-gradient(90deg, ${(e.colors || []).join(', ')})`;
    else if (e.style) { sw.style.background = e.style.fill || '#fff'; sw.style.color = e.style.color || '#222'; sw.style.fontWeight = e.style.b ? 'bold' : ''; sw.style.fontStyle = e.style.i ? 'italic' : ''; sw.textContent = 'Aa'; }
    else sw.textContent = '?';
    const info = document.createElement('div');
    info.className = 'cf-info';
    const t = document.createElement('div'); t.className = 'cf-desc'; t.textContent = cfDescribe(e);
    const m = document.createElement('div'); m.className = 'cf-meta'; m.textContent = `Uygulanan: ${e.ref ? refText(e.ref) : e.rawRef}`;
    info.append(t, m);
    const acts = document.createElement('div');
    acts.className = 'cf-acts';
    const b = (label, title, fn, dis) => { const x = document.createElement('button'); x.type = 'button'; x.textContent = label; x.title = title; x.disabled = !!dis; x.addEventListener('click', fn); acts.appendChild(x); };
    const spec = e.raw || e.type === 'scale' ? null : cfRuleSpec(e);
    b('✎', 'Düzenle', () => openCfDialog(spec, e), !spec);
    b('▲', 'Önceliği artır (yukarı taşı)', () => cfMove(i, -1), i === 0);
    b('▼', 'Önceliği azalt (aşağı taşı)', () => cfMove(i, 1), i === list.length - 1);
    b('✕', 'Sil', () => { beginOp(); list.splice(i, 1); cfChanged(); cfMgrRender(); });
    row.append(sw, info, acts);
    cfList.appendChild(row);
  });
}
function cfMove(i, d) {
  const list = sheetCondFmts();
  const j = i + d;
  if (j < 0 || j >= list.length) return;
  beginOp();
  [list[i], list[j]] = [list[j], list[i]];
  cfChanged();
  cfMgrRender();
}
function openCfManager() {
  hidePopups();
  cfMgrRender();
  cfMgrDlg.showModal();
}
$('#cfMgrClose').addEventListener('click', () => cfMgrDlg.close());
cfMgrDlg.addEventListener('close', () => selectCell(state.sel.r, state.sel.c));

function cfMenuItems() {
  const rule = (type, op, title) => () => openCfDialog({ type, op, title });
  const items = [
    { label: 'Büyüktür…', action: rule('cell', 'gt', 'Büyüktür') },
    { label: 'Küçüktür…', action: rule('cell', 'lt', 'Küçüktür') },
    { label: 'Arasında…', action: rule('cell', 'between', 'Arasında') },
    { label: 'Eşittir…', action: rule('cell', 'eq', 'Eşittir') },
    { label: 'Eşit değildir…', action: rule('cell', 'ne', 'Eşit değildir') },
    { label: 'Büyük veya eşittir…', action: rule('cell', 'ge', 'Büyük veya eşittir') },
    { label: 'Küçük veya eşittir…', action: rule('cell', 'le', 'Küçük veya eşittir') },
    { sep: true },
    { label: 'Metin içerir…', action: rule('text', 'contains', 'Metin içerir') },
    { label: 'Yinelenen değerler…', action: rule('dup', 'dup', 'Yinelenen değerler') },
    { label: 'Benzersiz değerler…', action: rule('dup', 'unique', 'Benzersiz değerler') },
    { label: 'Boş hücreler…', action: rule('blank', 'blank', 'Boş hücreler') },
    { label: 'Boş olmayan hücreler…', action: rule('blank', 'nonblank', 'Boş olmayan hücreler') },
    { sep: true },
    { label: 'En büyük N değer…', action: rule('top', 'top', 'En büyük değerler') },
    { label: 'En küçük N değer…', action: rule('top', 'bottom', 'En küçük değerler') },
    { sep: true },
  ];
  CF_SCALES.forEach((s) => items.push({ label: `Renk ölçeği: ${s.label}`, swatch: `linear-gradient(90deg, ${s.colors.join(', ')})`, action: () => applyColorScale(s.colors) }));
  items.push({ sep: true });
  const n = sheetCondFmts().length;
  items.push({ label: 'Kuralları yönet…', hint: n ? `${n} kural` : '', action: openCfManager });
  items.push({ label: 'Seçimden kuralları temizle', disabled: !n, action: () => clearCondFmts('sel') });
  items.push({ label: 'Sayfadan kuralları temizle', disabled: !n, action: () => clearCondFmts('sheet') });
  return items;
}

// ===================== Sayfa işlemleri =====================

async function excelAction(action) {
  switch (action) {
    case 'add-sheet': {
      beginOp();
      let n = state.sheets.length + 1;
      while (state.sheets.some((s) => s.name === `Sayfa${n}`)) n++;
      state.sheets.push({ name: `Sayfa${n}`, data: [], colW: {}, rowH: {}, fmt: {}, merges: [], queries: [], validations: [], hiddenRows: {}, hiddenCols: {}, filter: null, freeze: null, condFmts: [], notes: {} });
      state.activeSheet = state.sheets.length - 1;
      state.sel = { r: 0, c: 0 };
      state.range = null;
      invalidateCalc();
      setDirty(true); renderTabs(); renderGrid();
      break;
    }
    case 'rename-sheet': {
      const name = await askText('Sayfa adı:', state.sheets[state.activeSheet].name);
      if (name && name.trim()) {
        const nn = name.trim().slice(0, 31);
        const cur = state.sheets[state.activeSheet];
        const dup = state.sheets.findIndex((s, i) => i !== state.activeSheet && ciFold(s.name) === ciFold(nn));
        if (dup >= 0) { showStatus('Bu adda başka bir sayfa var', 2500); break; }
        if (nn === cur.name) break;
        beginOp();
        const oldName = cur.name;
        cur.name = nn;
        renameSheetRefs(oldName, nn); // diğer sayfalardaki başvurular yeni adı izler
        setDirty(true); renderTabs(); renderGrid();
      }
      break;
    }
    case 'copy-sheet': {
      // Derin kopya: formüller (kendi sayfasına öneksiz bakanlar) aynen çalışır; SQL sorguları kopyalanmaz (değerler kalır)
      const idx = state.activeSheet, src = state.sheets[idx];
      beginOp();
      const copy = structuredClone(src);
      copy.queries = [];
      delete copy.hidden;
      copy.name = copyName(src.name);
      state.sheets.splice(idx + 1, 0, copy);
      closeFilterPanel(); closeNoteEditor(true); hideNoteTip();
      state.activeSheet = idx + 1;
      state.sel = { r: 0, c: 0 };
      state.range = null;
      state.rangeEnd = null;
      invalidateCalc();
      setDirty(true); renderTabs(); renderGrid(); refreshXlToolbar();
      if (find.open) runFind(null);
      showStatus(`"${copy.name}" oluşturuldu`, 1500);
      break;
    }
    case 'move-sheet-left':
    case 'move-sheet-right': {
      const d = action === 'move-sheet-left' ? -1 : 1;
      const j = nextVisibleSheet(state.activeSheet, d);
      if (j < 0) break;
      moveSheet(state.activeSheet, d < 0 ? j : j + 1);
      break;
    }
    case 'hide-sheet': {
      if (visibleSheetCount() <= 1) { showStatus('En az bir sayfa görünür kalmalı', 2500); break; }
      beginOp();
      const idx = state.activeSheet;
      state.sheets[idx].hidden = 'hidden';
      setDirty(true);
      goSheet(nearestVisibleSheet(idx, -1));
      showStatus('Sayfa gizlendi (sekmeye sağ tık > Göster)', 2500);
      break;
    }
    case 'del-sheet':
      if (visibleSheetCount() <= 1) { showStatus('Son sayfa silinemez'); break; }
      if (!window.confirm(`"${state.sheets[state.activeSheet].name}" sayfası silinsin mi?`)) break;
      beginOp();
      dropSheetRefs(state.sheets[state.activeSheet].name); // bu sayfaya başvuran formüller #BAŞV! olur
      closeNoteEditor(false); hideNoteTip();
      state.sheets.splice(state.activeSheet, 1);
      state.activeSheet = nearestVisibleSheet(Math.max(0, state.activeSheet - 1), -1);
      state.sel = { r: 0, c: 0 };
      state.range = null;
      invalidateCalc();
      setDirty(true); renderTabs(); renderGrid();
      break;
    case 'clear-fmt':
      clearFmtSel();
      break;
    case 'dec-up':
      changeDecimals(1);
      break;
    case 'dec-down':
      changeDecimals(-1);
      break;
    case 'dropdown':
      openValidationDialog();
      break;
    case 'note': {
      const ap = anchorOf(state.sel.r, state.sel.c);
      openNoteEditor(ap.r, ap.c);
      break;
    }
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
    const merges = sheetMerges(s).filter((m) => m.r2 < MAX_ROWS && m.c2 < MAX_COLS).map((m) => ({ ...m }));
    const view = saveViewState(s);
    const notes = {};
    Object.entries(s.notes || {}).forEach(([k, v]) => { const [r, c] = k.split(',').map(Number); if (r < MAX_ROWS && c < MAX_COLS && typeof v === 'string' && v.trim() !== '' && !isCovered(r, c, s)) notes[k] = v; });
    return { name: s.name, data: rows.slice(0, end), colWidths, rowHeights, fmt, merges, calc, queries, validations, notes, tabColor: s.tabColor || null, hidden: s.hidden || null, ...view };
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
  if (!td || !isListValidation(validationAt(r, c)) || cellUnderFrozen(td)) { dvArrow.classList.add('hidden'); return; }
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
  state.sheets.forEach((s, i) => sheetQueries(s).forEach((q) => out.push({ q, sheetIdx: i, sh: s })));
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
  const shObj = state.sheets[sheetIdx]; // sayfalar beklerken yeniden sıralanabilir: dizini nesneden yeniden bul
  const pwd = await ensurePassword(conn);
  if (pwd === null) return false;
  sheetIdx = state.sheets.indexOf(shObj);
  if (sheetIdx < 0) return false;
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
  sheetIdx = state.sheets.indexOf(shObj);
  if (sheetIdx < 0) return false; // sayfa beklerken silindi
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
  for (const { q, sh } of list) {
    const sheetIdx = state.sheets.indexOf(sh); // önceki sorgu beklerken sayfalar yeniden sıralanmış olabilir
    if (sheetIdx >= 0 && await refreshQuery(q, sheetIdx, { quiet: true })) ok++; else failed.push(q.name);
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
    if (sheetIdx !== state.activeSheet) { delete state.sheets[sheetIdx].hidden; state.activeSheet = sheetIdx; state.sel = { r: 0, c: 0 }; state.range = null; invalidateCalc(); renderTabs(); renderGrid(); }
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
    } else if (k === 'vt' || k === 'vm' || k === 'vb') {
      const want = k === 'vt' ? 'top' : k === 'vm' ? 'middle' : null;
      const cur = (getFmt(state.sel.r, state.sel.c) || {}).va || null;
      applyFmt({ va: want && want === cur ? null : want });
    } else toggleFmt(k);
  } else if (btn.dataset.xlMenu) {
    if (popupSuppress === btn.dataset.xlMenu) { popupSuppress = null; return; }
    openToolbarMenu(btn.dataset.xlMenu, btn);
  } else if (btn.dataset.wmenu) {
    if (popupSuppress === btn.dataset.wmenu) { popupSuppress = null; return; }
    const wm = btn.dataset.wmenu;
    if (wm === 'spacing') openSpacingMenu(btn);
    else if (wm === 'case') openCaseMenu(btn);
    else if (wm === 'paper') openPaperMenu(btn);
    else if (wm === 'orient') openOrientMenu(btn);
    else if (wm === 'margins') openMarginsMenu(btn);
    else if (wm === 'hf') openHfMenu(btn);
    else if (wm === 'spell') openSpellMenu(btn);
    else openWordTableMenu(btn);
  } else if (btn.dataset.wact) {
    wordAction(btn.dataset.wact);
  } else if (btn.dataset.zoom) {
    if (btn.dataset.zoom === 'in') zoomStep(1);
    else if (btn.dataset.zoom === 'out') zoomStep(-1);
    else setZoom(1);
  }
});

// Araç çubuğu butonları editörün odağını çalmasın
document.querySelectorAll('.toolbar button, .tabbar button, .wstatus button').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));

// Şerit sekmeleri: editör başına seçili sekme hatırlanır; gizli sekmedeki düğmeler DOM'da kalır (etkin durum güncellemeleri sürer)
function setRibbonTab(mode, tab) {
  const root = document.getElementById(mode);
  if (!root || !root.querySelector(`.tool-panel[data-panel="${tab}"]`)) return;
  root.querySelectorAll('.tabbar .tab').forEach((b) => b.classList.toggle('active', b.dataset.tab === tab));
  root.querySelectorAll('.tool-panel').forEach((p) => p.classList.toggle('active', p.dataset.panel === tab));
  hidePopups();
}
document.querySelectorAll('.tabbar .tab').forEach((b) => b.addEventListener('click', () => {
  setRibbonTab(b.closest('.screen').id, b.dataset.tab);
}));

function handleAction(action) {
  switch (action) {
    case 'open': return openFile();
    case 'new-word': return newWord();
    case 'new-excel': return newExcel();
    case 'save': return save(false);
    case 'save-as': return save(true);
    case 'home': return goHome();
    case 'print': return printDoc('print');
    case 'export-pdf': return printDoc('pdf');
    case 'zoom-in': return zoomStep(1);
    case 'zoom-out': return zoomStep(-1);
    case 'zoom-reset': return setZoom(1);
    case 'insert-table': return state.mode === 'word' ? insertWordTable() : undefined;
    case 'insert-image': return wordAction('image');
    case 'insert-link': return wordAction('link');
    case 'insert-pagebreak': return wordAction('pagebreak');
    case 'insert-hr': return wordAction('hr');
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
    case 'sort-asc': return needExcel() && sortSelection(true);
    case 'sort-desc': return needExcel() && sortSelection(false);
    case 'filter-toggle': return needExcel() && toggleFilter();
    case 'freeze-top': return needExcel() && setFreeze(1, 0);
    case 'freeze-col': return needExcel() && setFreeze(0, 1);
    case 'freeze-panes': return needExcel() && freezeAtSelection();
    case 'unfreeze': return needExcel() && setFreeze(0, 0);
    case 'cf-manage': return needExcel() && openCfManager();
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
  if (state.mode === 'excel' && !inTextInput()) xlUndo();
  else if (state.mode === 'word' && !inTextInput() && wordHistUndo()) { /* öznitelik / metin işlemi geri alındı */ }
  else document.execCommand('undo');
}
function doRedo() {
  if (state.mode === 'excel' && !inTextInput()) xlRedo();
  else if (state.mode === 'word' && !inTextInput() && wordHistRedo()) { /* yinelendi */ }
  else document.execCommand('redo');
}

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && painter.fmt) { cancelPainter(); showStatus('Biçim boyacısı iptal edildi'); return; }
  if (e.key === 'Escape' && (!menuEl.classList.contains('hidden') || !paletteEl.classList.contains('hidden'))) { hidePopups(); return; }
  if (e.key === 'F3') { e.preventDefault(); stepFind(e.shiftKey ? -1 : 1); return; }
  if (e.key === 'F5' && e.altKey && state.mode === 'excel') {
    e.preventDefault();
    // preventDefault Electron'un yerel menü hızlandırıcısını da bastırır; bu yüzden burada işlenir (F3 gibi)
    if (e.ctrlKey) refreshAll(); else refreshCurrent();
    return;
  }
  if (!(e.ctrlKey || e.metaKey)) return;
  const k = e.key.toLowerCase();
  if ((e.key === 'PageDown' || e.key === 'PageUp') && !e.altKey && !e.shiftKey && state.mode === 'excel' && state.sheets.length > 1) {
    e.preventDefault();
    const j = nextVisibleSheet(state.activeSheet, e.key === 'PageDown' ? 1 : -1);
    if (j >= 0) { goSheet(j); selectCell(0, 0, true); }
    return;
  }
  if (state.mode === 'excel' && !inTextInput() && !e.altKey && (k === 'z' || k === 'y')) {
    e.preventDefault();
    if (k === 'y' || e.shiftKey) xlRedo(); else xlUndo();
    return;
  }
  if (state.mode === 'word' && !inTextInput() && !e.altKey && (k === 'z' || k === 'y')) {
    // Özel geri alma yığınında iş varsa burada işle; yoksa tarayıcının / menünün yerel geri alması çalışsın
    const redo = k === 'y' || e.shiftKey;
    if (redo ? wordHist.redo.length : wordHist.undo.length) { e.preventDefault(); if (redo) doRedo(); else doUndo(); return; }
  }
  if (k === 'k' && !e.shiftKey && !e.altKey && state.mode === 'word') { e.preventDefault(); openLinkDialog(); return; }
  if (k === 'l' && e.shiftKey && !e.altKey && state.mode === 'excel') { e.preventDefault(); toggleFilter(); return; }
  if (k === 'f') { e.preventDefault(); openFind(false); }
  else if (k === 'h') { e.preventDefault(); openFind(true); }
  else if (k === 's') { e.preventDefault(); save(e.shiftKey); }
  else if (k === 'o') { e.preventDefault(); openFile(); }
  else if (k === 'p' && !e.shiftKey && !e.altKey) { e.preventDefault(); printDoc('print'); }
  else if (k === 'n') { e.preventDefault(); if (e.shiftKey) newExcel(); else newWord(); }
  else if ((k === '=' || k === '+') && state.mode === 'word' && e.shiftKey && e.code === 'Equal') { e.preventDefault(); exec('superscript'); } // Ctrl+Shift+= üst simge; Ctrl+= ve Ctrl+sayısal + yakınlaştırır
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
  const sheets = findAllSheets.checked ? state.sheets.map((_, i) => i).filter((i) => !state.sheets[i].hidden) : [state.activeSheet];
  const matches = [];
  for (const si of sheets) {
    const data = state.sheets[si].data;
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      for (let c = 0; c < row.length; c++) {
        const raw = row[c];
        if (raw === '' || raw === null || raw === undefined) continue;
        if (isCovered(r, c, state.sheets[si])) continue; // birleşmenin kapsanan hücresi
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

// ===================== Yazdır / PDF'e aktar =====================
// Baskı görünümü @media print CSS'i ile kurulur (şerit, ızgara, kılavuzlar gizlenir); gövdeye `print-word` / `print-excel`
// sınıfı eklenir ve dinamik <style> ile @page boyutu verilir. Üretimi ana süreç yapar: bridge.printDoc({ mode, name, pdf }).
// Word üstbilgi / altbilgisi her sayfada tekrar etsin diye Chromium'un üstbilgi / altbilgi şablonlarıyla (displayHeaderFooter) basılır.

const PR_FONT = "Calibri, 'Segoe UI', Arial, sans-serif"; // şablon HTML'inde çift tırnak kullanılmaz (stil özniteliği içinde)

// Üstbilgi / altbilgi alanını Chromium şablon HTML'ine çevirir: .fld çipleri sayfa numarası / toplam sayfa span'lerine,
// biçim satır içi stille taşınır (şablonda dış CSS yoktur). { html, h } (h: ekrandaki yükseklik px)
function hfTemplateParts(el) {
  if (!el || hfEmpty(el)) return { html: '', h: 0 };
  const zoom = state.zoom.word || 1;
  const blocks = [...el.children].filter((c) => /^(P|DIV|H[1-6]|LI)$/.test(c.tagName));
  const srcs = blocks.length ? blocks : [el];
  let h = 0;
  const out = srcs.map((b) => {
    h += b.getBoundingClientRect().height / zoom;
    const cs = getComputedStyle(b);
    let al = cs.textAlign;
    al = al === 'center' ? 'center' : al === 'right' || al === 'end' ? 'right' : al === 'justify' ? 'justify' : 'left';
    const c = b.cloneNode(true);
    c.querySelectorAll('.fld').forEach((f) => {
      const sp = document.createElement('span');
      sp.className = f.dataset.fld === 'pages' ? 'totalPages' : 'pageNumber';
      f.replaceWith(sp);
    });
    c.querySelectorAll('*').forEach((n) => {
      [...n.attributes].forEach((a) => { if (a.name !== 'style' && a.name !== 'class' && a.name !== 'src') n.removeAttribute(a.name); });
      if (n.getAttribute('class') && !/^(pageNumber|totalPages)$/.test(n.getAttribute('class'))) n.removeAttribute('class');
    });
    const inner = c === el ? c.innerHTML : c.innerHTML;
    const st = b.getAttribute('style') ? ` ${String(b.getAttribute('style')).replace(/"/g, "'")}` : '';
    return `<div style="margin:0;text-align:${al};${st}">${inner || '&nbsp;'}</div>`;
  }).join('');
  return { html: out, h };
}

function hfTemplate(parts, ml, mr, where, off) {
  if (!parts.html) return '<span></span>';
  const pos = where === 'top' ? `top:${off}px` : `bottom:${off}px`;
  return `<div style="position:absolute;left:0;right:0;${pos};box-sizing:border-box;padding:0 ${mr}px 0 ${ml}px;font-family:${PR_FONT};font-size:13px;line-height:1.4;color:#444;-webkit-print-color-adjust:exact;">${parts.html}</div>`;
}

let printStyleEl = null;
function setPrintStyle(css) {
  if (!printStyleEl) { printStyleEl = document.createElement('style'); printStyleEl.id = 'printStyle'; document.head.appendChild(printStyleEl); }
  printStyleEl.textContent = css;
}
function endPrint() {
  document.body.classList.remove('print-word', 'print-excel');
  if (printStyleEl) printStyleEl.textContent = '';
  $('#printArea').textContent = '';
}

// Sistem yazdırma penceresi (webContents.print) üstbilgi / altbilgi şablonu desteklemez; onun yerine @page kenar kutuları
// (@top-* / @bottom-*) kullanılır: yalnızca düz metin + sayfa numarası / toplam sayfa sayacı, paragraf hizasına göre sol / orta / sağ kutu.
function marginBoxCss(el, where) {
  if (!el || hfEmpty(el)) return '';
  const str = (t) => `"${t.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\s*\n\s*/g, ' ')}"`;
  const boxes = { left: [], center: [], right: [] };
  const blocks = [...el.children].filter((c) => /^(P|DIV|H[1-6]|LI)$/.test(c.tagName));
  (blocks.length ? blocks : [el]).forEach((b) => {
    const al = getComputedStyle(b).textAlign;
    const key = al === 'center' ? 'center' : al === 'right' || al === 'end' ? 'right' : 'left';
    const parts = [];
    const walk = (n) => {
      n.childNodes.forEach((ch) => {
        if (ch.nodeType === Node.TEXT_NODE) { const t = ch.nodeValue.replace(/\u200b/g, ''); if (t) parts.push(str(t)); }
        else if (ch.nodeType === Node.ELEMENT_NODE) {
          if (ch.dataset && ch.dataset.fld) parts.push(ch.dataset.fld === 'pages' ? 'counter(pages)' : 'counter(page)');
          else if (ch.tagName === 'BR') parts.push('"\\A "');
          else walk(ch);
        }
      });
    };
    walk(b);
    if (parts.length) boxes[key].push(parts.join(' '));
  });
  const sep = ' "\\A " ';
  return Object.entries(boxes).filter(([, v]) => v.length).map(([k, v]) =>
    `@${where}-${k} { content: ${v.join(sep)}; white-space: pre-line; text-align: ${k}; font: 13px ${PR_FONT}; color: #444; ${where === 'top' ? 'vertical-align: bottom; padding-bottom: 6px;' : 'vertical-align: top; padding-top: 6px;'} }`).join('\n');
}

// Word: kâğıt boyutu ve kenar boşlukları state.page'den; üstbilgi / altbilgi şablonla her sayfada
function prepareWordPrint(mode) {
  const pg = state.page;
  const inch = (tw) => tw / 1440;
  const hp = hfTemplateParts(wHeader), fp = hfTemplateParts(wFooter);
  const GAP = 8, HF_OFF = 47; // Word gibi: üstbilgi / altbilgi kenardan ~1,25 cm; gövde onların altında kalır
  const px = (tw) => tw / 15;
  let mt = px(pg.mt), mb = px(pg.mb);
  const topOff = Math.max(8, Math.min(HF_OFF, mt - hp.h - GAP));
  const botOff = Math.max(8, Math.min(HF_OFF, mb - fp.h - GAP));
  if (hp.h) mt = Math.max(mt, topOff + hp.h + GAP);   // üstbilgi sığmıyorsa gövdeyi aşağı it
  if (fp.h) mb = Math.max(mb, botOff + fp.h + GAP);
  const ml = px(pg.ml), mr = px(pg.mr);
  const m = { top: mt / 96, bottom: mb / 96, left: ml / 96, right: mr / 96 };
  const boxes = mode === 'pdf' ? '' : `${marginBoxCss(wHeader, 'top')}\n${marginBoxCss(wFooter, 'bottom')}`;
  setPrintStyle(`@page { size: ${pg.w / 1440}in ${pg.h / 1440}in; margin: ${mt}px ${mr}px ${mb}px ${ml}px; ${boxes} }`);
  document.body.classList.add('print-word');
  const has = mode === 'pdf' && !!(hp.html || fp.html);
  return {
    name: fileName(),
    pdf: {
      pageSize: { width: pg.w / 1440, height: pg.h / 1440 },
      margins: m,
      displayHeaderFooter: has,
      headerTemplate: hfTemplate(hp, ml, mr, 'top', topOff),
      footerTemplate: hfTemplate(fp, ml, mr, 'bottom', botOff),
    },
  };
}

// ---- Excel ----
const printOpts = { orient: 'portrait', fit: false, grid: true };
const printDlg = $('#printDlg');
function askPrintOptions(mode) {
  return new Promise((resolve) => {
    $('#printTitle').textContent = mode === 'pdf' ? 'PDF dışa aktarma seçenekleri' : 'Yazdırma seçenekleri';
    $('#printOk').textContent = mode === 'pdf' ? 'PDF oluştur' : 'Yazdır';
    $('#prOrient').value = printOpts.orient;
    $('#prFit').checked = printOpts.fit;
    $('#prGrid').checked = printOpts.grid;
    const onClose = () => {
      printDlg.removeEventListener('close', onClose);
      if (printDlg.returnValue !== 'ok') { resolve(false); return; }
      printOpts.orient = $('#prOrient').value;
      printOpts.fit = $('#prFit').checked;
      printOpts.grid = $('#prGrid').checked;
      resolve(true);
    };
    printDlg.addEventListener('close', onClose);
    printDlg.returnValue = '';
    printDlg.showModal();
  });
}

// Etkin sayfanın kullanılan alanı: veri, birleştirmeler ve dolgu / kenarlıklı hücreler
function printExtent(sh) {
  let rows = 0, cols = 0;
  sh.data.forEach((row, r) => {
    for (let c = row.length - 1; c >= 0; c--) { if (row[c] !== '' && row[c] != null) { rows = Math.max(rows, r + 1); cols = Math.max(cols, c + 1); break; } }
  });
  sheetMerges(sh).forEach((m) => { rows = Math.max(rows, m.r2 + 1); cols = Math.max(cols, m.c2 + 1); });
  Object.entries(sh.fmt).forEach(([k, f]) => {
    if (!f || !(f.fill || f.border)) return;
    const [r, c] = k.split(',').map(Number);
    if (r < MAX_ROWS && c < MAX_COLS) { rows = Math.max(rows, r + 1); cols = Math.max(cols, c + 1); }
  });
  return { rows: Math.min(rows, MAX_ROWS), cols: Math.min(cols, MAX_COLS) };
}

function buildPrintTables(visRows, colChunks, opts) {
  const sh = sheet();
  const rowSet = new Set(visRows);
  const area = $('#printArea');
  area.textContent = '';
  area.classList.toggle('pr-grid-off', !opts.grid);
  if (calcDirty) { calcCache.clear(); calcDirty = false; }
  colChunks.forEach((chunk) => {
    const cidx = new Map(chunk.map((c, i) => [c, i]));
    const tbl = document.createElement('table');
    tbl.className = 'pr-chunk';
    const cg = document.createElement('colgroup');
    let total = 0;
    chunk.forEach((c) => { const col = document.createElement('col'); col.style.width = `${colWidth(c)}px`; total += colWidth(c); cg.appendChild(col); });
    tbl.appendChild(cg);
    tbl.style.width = `${total}px`;
    const tb = document.createElement('tbody');
    visRows.forEach((r) => {
      const tr = document.createElement('tr');
      tr.style.height = `${rowHeight(r)}px`;
      chunk.forEach((c) => {
        const mg = mergeAt(r, c);
        if (mg && (r !== mg.r1 || c !== mg.c1)) {
          // kapsanan hücre: çapa bu parçada çiziliyorsa atla, değilse boş hücre
          if (rowSet.has(mg.r1) && cidx.has(mg.c1)) return;
        }
        const td = document.createElement('td');
        if (mg && r === mg.r1 && c === mg.c1) {
          let rs = 0, cs = 0;
          for (let rr = mg.r1; rr <= mg.r2; rr++) if (rowSet.has(rr)) rs++;
          for (let cc = mg.c1; cc <= mg.c2; cc++) if (cidx.has(cc)) cs++;
          if (rs > 1) td.rowSpan = rs;
          if (cs > 1) td.colSpan = cs;
        }
        renderCellContent(td, r, c);
        tr.appendChild(td);
      });
      tb.appendChild(tr);
    });
    tbl.appendChild(tb);
    area.appendChild(tbl);
  });
  return area;
}

function prepareExcelPrint() {
  const sh = sheet();
  const ext = printExtent(sh);
  if (!ext.rows || !ext.cols) return null;
  const land = printOpts.orient === 'landscape';
  const PW = land ? 11.69 : 8.27, PH = land ? 8.27 : 11.69; // A4 (inç)
  const M = { top: 0.55, bottom: 0.65, left: 0.55, right: 0.55 };
  const availPx = (PW - M.left - M.right) * 96;
  const visRows = [], visCols = [];
  for (let r = 0; r < ext.rows; r++) if (!rowHidden(r, sh)) visRows.push(r);
  for (let c = 0; c < ext.cols; c++) if (!colHidden(c, sh)) visCols.push(c);
  if (!visRows.length || !visCols.length) return null;
  const totalW = visCols.reduce((a, c) => a + colWidth(c), 0);
  let chunks, zoom = 1;
  if (printOpts.fit) { chunks = [visCols]; zoom = Math.min(1, availPx / totalW); }
  else {
    // sığdırma kapalı: sütunlar sayfa genişliğine göre parçalanır (önce aşağı, sonra yana — Excel gibi)
    chunks = []; let cur = [], w = 0;
    visCols.forEach((c) => { const cw = colWidth(c); if (cur.length && w + cw > availPx) { chunks.push(cur); cur = []; w = 0; } cur.push(c); w += cw; });
    if (cur.length) chunks.push(cur);
  }
  const area = buildPrintTables(visRows, chunks, printOpts);
  area.style.zoom = zoom < 1 ? String(Math.max(0.1, zoom)) : '';
  setPrintStyle(`@page { size: ${PW}in ${PH}in; margin: ${M.top}in ${M.right}in ${M.bottom}in ${M.left}in; }`);
  document.body.classList.add('print-excel');
  const pad = M.left * 96;
  const esc = escapeHtml(sh.name);
  const footer = `<div style="position:absolute;left:0;right:0;bottom:26px;box-sizing:border-box;padding:0 ${pad}px;display:flex;justify-content:space-between;font-family:${PR_FONT};font-size:10px;color:#555;"><span>${esc}</span><span>Sayfa <span class="pageNumber"></span> / <span class="totalPages"></span></span></div>`;
  return {
    name: fileName(),
    pdf: { pageSize: { width: PW, height: PH }, margins: M, displayHeaderFooter: true, headerTemplate: '<span></span>', footerTemplate: footer },
  };
}

let printing = false;
async function printDoc(mode) {
  if (state.mode === 'start') { showStatus('Önce bir belge açın', 3000); return; }
  if (printing) return;
  printing = true;
  try {
    hidePopups();
    if (state.mode === 'excel') {
      const cell = document.activeElement;
      if (cell && cell.tagName === 'TD') cell.blur(); // düzenleme açıksa değeri işle
      if (!(await askPrintOptions(mode))) return;
    }
    const prep = state.mode === 'word' ? prepareWordPrint(mode) : prepareExcelPrint(mode);
    if (!prep) { showStatus('Yazdırılacak veri yok', 3000); return; }
    const res = await bridge.printDoc({ mode, name: prep.name, pdf: prep.pdf });
    if (res && res.error) showStatus(res.error, 5000);
    else if (res && res.path) showStatus(`PDF kaydedildi: ${res.path.split(/[\\/]/).pop()}`, 4000);
  } catch (e) {
    showStatus('Yazdırılamadı: ' + (e && e.message ? e.message : e), 5000);
  } finally {
    endPrint();
    printing = false;
  }
}

// ===================== Yazım denetimi =====================
// Electron'un yerleşik denetimi; ayarlar ana süreçte (userData/ayarlar.json). Excel hücrelerinde kapalıdır.

const spell = { acik: true, diller: ['tr', 'en-US'] };
const SPELL_LANGS = [
  { key: 'tr', label: 'Türkçe', v: ['tr'] },
  { key: 'en', label: 'İngilizce', v: ['en-US'] },
  { key: 'both', label: 'Türkçe ve İngilizce', v: ['tr', 'en-US'] },
];
const spellLangKey = () => (spell.diller.length > 1 ? 'both' : spell.diller[0] === 'en-US' ? 'en' : 'tr');

function applySpell() {
  wordEds.forEach((el) => el.setAttribute('spellcheck', spell.acik ? 'true' : 'false'));
  const b = $('#spellBtn');
  if (b) b.textContent = `${spell.acik ? '✔' : '✖'} Yazım denetimi: ${spell.acik ? 'Açık' : 'Kapalı'} ▾`;
}
async function loadSettings() {
  try {
    const a = await bridge.getSettings();
    if (a && a.yazim) { spell.acik = !!a.yazim.acik; spell.diller = a.yazim.diller && a.yazim.diller.length ? a.yazim.diller : ['tr', 'en-US']; }
  } catch (_) { /* varsayılan */ }
  applySpell();
}
async function setSpell(patch) {
  const a = await bridge.setSpell(patch);
  if (a && a.yazim) { spell.acik = !!a.yazim.acik; spell.diller = a.yazim.diller; }
  applySpell();
}
function openSpellMenu(btn) {
  if (!needWord()) return;
  const rc = btn.getBoundingClientRect();
  const cur = spellLangKey();
  const items = [{ label: spell.acik ? 'Yazım denetimini kapat' : 'Yazım denetimini aç', action: () => setSpell({ acik: !spell.acik }) }, { sep: true }];
  SPELL_LANGS.forEach((l) => items.push({ label: l.label, hint: cur === l.key ? '✓' : '', action: () => setSpell({ diller: l.v, acik: true }) }));
  items.push({ sep: true });
  items.push({ label: 'Sözlükler ilk kullanımda internetten iner', disabled: true, action: () => {} });
  showMenu(items, rc.left, rc.bottom + 2, 'spell');
}

// Sayfanın kendi sağ tık menüsü (tablo hücresi): yerel olay (ana süreç) gelince yazım önerileriyle birlikte açılır;
// 300 ms içinde gelmezse (ör. düz tarayıcı) önerisiz açılır. Sayfa menü beklemiyorsa bilgi yerel menüye devredilir.
let ctxPending = null;
function deferContextMenu(build) {
  const p = { done: false, timer: 0 };
  p.fire = (info) => {
    if (p.done) return;
    p.done = true; clearTimeout(p.timer);
    if (ctxPending === p) ctxPending = null;
    const m = build(info);
    showMenu(m.items, m.x, m.y);
  };
  p.timer = setTimeout(() => p.fire(null), 300);
  ctxPending = p;
}
bridge.onContextInfo((info) => {
  const p = ctxPending;
  if (p && !p.done) p.fire(info); else bridge.nativeContext(info);
});

// Öneriler İngilizce (Hunspell) sözlüğünden gelir; Türkçe denetim Windows'un kendi denetimiyle yapıldığında Türkçe öneri üretilemez.
// Türkçe harf içeren kelimeler için İngilizce önerileri göstermek yanıltıcı olur.
const TR_LETTERS = /[çğıöşüÇĞİÖŞÜ]/;
function spellMenuItems(info) {
  if (!spell.acik || !info || !info.misspelledWord) return [];
  const word = info.misspelledWord;
  const sugg = TR_LETTERS.test(word) ? [] : (info.dictionarySuggestions || []).slice(0, 5);
  const items = sugg.length ? sugg.map((o) => ({
    label: o,
    action: () => {
      editor.focus();
      if (String(window.getSelection()) === word) document.execCommand('insertText', false, o);
      else bridge.replaceMisspelling(o);
    },
  })) : [{ label: '(öneri yok)', disabled: true, action: () => {} }];
  items.push({ label: 'Sözlüğe ekle', action: async () => { await bridge.addToDictionary(word); recheckSpelling(); } });
  items.push({ sep: true });
  return items;
}
// Sözlüğe eklenen kelimenin altındaki çizgi hemen kalksın: öznitelik kapatıp açmak yeniden denetler
function recheckSpelling() {
  if (!spell.acik) return;
  wordEds.forEach((el) => el.setAttribute('spellcheck', 'false'));
  setTimeout(applySpell, 50);
}

// ===================== Word kelime sayacı =====================

const wstat = { t: 0, dirty: true, full: null };
const wStatsBtn = $('#wStats');
const segWord = typeof Intl !== 'undefined' && Intl.Segmenter ? new Intl.Segmenter('tr', { granularity: 'word' }) : null;
const nf0 = new Intl.NumberFormat('tr');

function countWords(text) {
  if (!text) return 0;
  if (segWord) { let n = 0; for (const s of segWord.segment(text)) if (s.isWordLike) n++; return n; }
  const m = text.match(/\S+/g);
  return m ? m.length : 0;
}
const countChars = (t) => { let n = 0; for (const _ of t) n++; return n; }; // kod noktası sayar (emoji / birleşik harf tek)

function computeWordStats() {
  const text = editor.innerText.replace(/\u200b/g, '');
  const flat = text.replace(/\n/g, '');
  const lines = text.split('\n').filter((l) => l.trim() !== '');
  return { words: countWords(text), chars: countChars(flat), charsNoSpace: countChars(flat.replace(/\s/g, '')), paras: lines.length };
}
function scheduleWordStats(delay = 300) {
  if (state.mode !== 'word') return;
  clearTimeout(wstat.t);
  wstat.t = setTimeout(updateWordStats, delay);
}
function updateWordStats() {
  if (state.mode !== 'word') return;
  if (wstat.dirty || !wstat.full) { wstat.full = computeWordStats(); wstat.dirty = false; }
  const f = wstat.full;
  let sel = '';
  const s = window.getSelection();
  if (s.rangeCount && !s.isCollapsed && editor.contains(s.anchorNode)) {
    const t = String(s);
    if (t) sel = ` · seçili: ${nf0.format(countWords(t))} kelime, ${nf0.format(countChars(t.replace(/\n/g, '')))} karakter`;
  }
  wStatsBtn.textContent = `Sayfa ~${sayfaSayisi()} · ${nf0.format(f.words)} kelime · ${nf0.format(f.chars)} karakter${sel}`;
}
editor.addEventListener('input', () => { wstat.dirty = true; scheduleWordStats(); });
document.addEventListener('selectionchange', () => { if (state.mode === 'word') scheduleWordStats(200); });
wStatsBtn.addEventListener('click', () => {
  if (wstat.dirty) { wstat.full = computeWordStats(); wstat.dirty = false; }
  const f = wstat.full || computeWordStats();
  const rc = wStatsBtn.getBoundingClientRect();
  showMenu([
    { label: 'Kelime', hint: nf0.format(f.words), disabled: true, action: () => {} },
    { label: 'Karakter (boşluklarla)', hint: nf0.format(f.chars), disabled: true, action: () => {} },
    { label: 'Karakter (boşluksuz)', hint: nf0.format(f.charsNoSpace), disabled: true, action: () => {} },
    { label: 'Paragraf', hint: nf0.format(f.paras), disabled: true, action: () => {} },
    { label: 'Sayfa (tahmini)', hint: `~${sayfaSayisi()}`, disabled: true, action: () => {} },
  ], rc.left, rc.top - 150, 'wstats');
  const mr = menuEl.getBoundingClientRect();
  menuEl.style.top = `${Math.max(4, rc.top - mr.height - 4)}px`;
});

// ===================== Otomatik kurtarma =====================
// Kirli belge için değişiklikten ~10 sn sonra, sonra en çok ~60 sn'de bir kopya ana sürece gönderilir
// (userData/kurtarma/). Kaydedilince / başlangıç ekranına dönülünce / temiz kapanınca silinir.

const rec = { timer: 0, lastWrite: 0, cost: 0, busy: false };
const REC_FIRST = 10000, REC_EVERY = 60000;

function recoverySnapshot() {
  if (state.mode === 'word') {
    return {
      type: 'word', path: state.path, name: fileName(),
      data: {
        html: editor.innerHTML.replace(/ class="csel"/g, '').replace(/\scsel\b/g, ''),
        page: { ...state.page },
        header: hfEmpty(wHeader) ? '' : wHeader.innerHTML,
        footer: hfEmpty(wFooter) ? '' : wFooter.innerHTML,
      },
    };
  }
  if (state.mode === 'excel') {
    return {
      type: 'excel', path: state.path, name: fileName(),
      data: {
        sheets: trimmedSheets(),
        // SQL parolaları kurtarma dosyasına yazılmaz
        connections: state.connections.map((c) => ({ ...c, password: '', mashup: undefined })),
      },
    };
  }
  return null;
}

async function recoveryFlush() {
  rec.timer = 0;
  if (!state.dirty || rec.busy || (state.mode !== 'word' && state.mode !== 'excel')) return;
  rec.busy = true;
  const t0 = performance.now();
  try {
    const snap = recoverySnapshot();
    if (snap) await bridge.recoveryWrite(snap);
  } catch (_) { /* kurtarma sessiz çalışır */ }
  rec.busy = false;
  rec.lastWrite = Date.now();
  rec.cost = performance.now() - t0;
}

function recoveryNote(dirty) {
  if (!dirty) { // temiz: zamanlayıcıyı bırak, kopyayı sil
    clearTimeout(rec.timer); rec.timer = 0;
    if (rec.lastWrite || rec.busy) { rec.lastWrite = 0; bridge.recoveryDelete().catch(() => {}); }
    return;
  }
  if (rec.timer) return;
  // büyük belgede yazma maliyeti yüksekse sıklığı seyrelt (en az 30× yazma süresi)
  const sinceLast = rec.lastWrite ? Date.now() - rec.lastWrite : Infinity;
  const gap = Math.max(REC_EVERY, rec.cost * 30);
  const delay = rec.lastWrite ? Math.max(REC_FIRST, gap - sinceLast) : REC_FIRST;
  rec.timer = setTimeout(recoveryFlush, delay);
}

const recoveryBox = $('#recoveryBox');
async function refreshRecoveryBox() {
  if (!window.api) return;
  let list = [];
  try { list = await bridge.recoveryList(); } catch (_) { /* yok say */ }
  if (state.mode !== 'start' || !list.length) { recoveryBox.classList.add('hidden'); recoveryBox.textContent = ''; return; }
  recoveryBox.textContent = '';
  const h = document.createElement('h4');
  h.textContent = `Kaydedilmemiş ${list.length} belge kurtarıldı`;
  recoveryBox.appendChild(h);
  list.forEach((it) => {
    const row = document.createElement('div');
    row.className = 'rc-row';
    const info = document.createElement('div');
    info.className = 'rc-info';
    const nm = document.createElement('div');
    nm.className = 'rc-name';
    nm.textContent = it.name || (it.type === 'word' ? 'Adsız Word belgesi' : 'Adsız Excel tablosu');
    nm.title = it.path || '';
    const meta = document.createElement('div');
    meta.className = 'rc-meta';
    meta.textContent = `${it.type === 'word' ? 'Word belgesi' : 'Excel tablosu'} · ${new Date(it.time).toLocaleString('tr')}`;
    info.append(nm, meta);
    const b1 = document.createElement('button');
    b1.className = 'primary'; b1.textContent = 'Geri yükle';
    b1.addEventListener('click', () => restoreRecovery(it.id));
    const b2 = document.createElement('button');
    b2.textContent = 'Sil';
    b2.addEventListener('click', async () => {
      const r = await bridge.message({ type: 'warning', message: `"${nm.textContent}" için kurtarılan kopya silinsin mi?`, detail: 'Bu işlem geri alınamaz.', buttons: ['Sil', 'İptal'], cancelId: 1 });
      if (r !== 0) return;
      await bridge.recoveryDelete(it.id);
      refreshRecoveryBox();
    });
    row.append(info, b1, b2);
    recoveryBox.appendChild(row);
  });
  recoveryBox.classList.remove('hidden');
}

async function restoreRecovery(id) {
  const res = await bridge.recoveryGet(id);
  if (!res || res.error) { showStatus((res && res.error) || 'Kurtarılamadı', 4000); return; }
  const d = res.data || {};
  state.path = res.path || null;
  if (res.type === 'word') {
    loadWordDoc({ html: d.html || '', page: d.page, header: d.header, footer: d.footer });
    showScreen('word');
    applyPage();
    editor.focus();
  } else {
    state.connections = (d.connections || []).map((c) => ({ ...c }));
    loadSheets(d.sheets);
    showScreen('excel');
  }
  setDirty(true);
  state.recovered = true;
  updateTitle();
  // yeni oturum kopyası yazılmadan eskisini silme
  clearTimeout(rec.timer); rec.timer = 0;
  await recoveryFlush();
  await bridge.recoveryDelete(id);
  showStatus('Kurtarılan belge yüklendi; kaydetmeyi unutmayın', 5000);
}

loadSettings();

showScreen('start');
