const path = require('path');
const fs = require('fs');

// Ağır kütüphaneler yalnızca gereken yolda, ilk kullanımda yüklenir (açılış hızı için)
const lazy = (load) => { let m; return () => m || (m = load()); };
const getXLSX = lazy(() => require('xlsx'));          // .xls ve .csv için
const getExcelJS = lazy(() => require('exceljs'));    // .xlsx için (hücre biçimleri destekli)
const getMammoth = lazy(() => require('mammoth'));
const getDocx = lazy(() => require('docx'));
const getJSZip = lazy(() => { try { return require('jszip'); } catch { return null; } }); // yoksa mammoth ile devam
const veri = require('./veri-baglanti'); // SQL Server bağlantıları / sorgu tabloları (hafif; jszip'i kendisi tembel yükler)

const LIGHT_FONTS = ['Calibri', 'Segoe UI'];
const DEFAULT_FONT = 'Calibri', DEFAULT_SIZE = 11;
const READ_MAX_ROWS = 5000, READ_MAX_COLS = 256; // editörün tablo sınırı (renderer.js MAX_ROWS / MAX_COLS)

// ---------- Yardımcılar ----------

// "1,5" / "1.5" / "1.234,56" => sayı; değilse null
function parseNumber(s) {
  let t = String(s).trim().replace(/\s/g, '');
  if (t === '' || t.startsWith('=')) return null;
  if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
  if (!/^[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?$/i.test(t)) return null;
  const n = Number(t);
  return isFinite(n) ? n : null;
}

const hex6 = (c) => String(c || '').replace('#', '').slice(-6).toUpperCase();
const argb = (c) => 'FF' + hex6(c);
const argbToHex = (a) => (a && a.length >= 6 ? '#' + a.slice(-6).toLowerCase() : null);

// ExcelJS tarihleri UTC gece yarısı olarak verir; yerel saat dilimi günü kaydırmasın diye UTC okunur
function dateText(d) {
  return `${String(d.getUTCDate()).padStart(2, '0')}.${String(d.getUTCMonth() + 1).padStart(2, '0')}.${d.getUTCFullYear()}`;
}

// "gg.aa.yyyy" metni => Date (UTC gece yarısı); geçerli bir tarih değilse null
function parseDateText(s) {
  const m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(String(s).trim());
  if (!m) return null;
  const d = +m[1], mo = +m[2], y = +m[3];
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (y < 1900 || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return dt;
}

// Excel sayı biçimi kodu gün/yıl içeriyor mu ("h:mm" gibi yalnızca saat olanlar tarih sayılmaz)
function isDateFormat(code) {
  const t = String(code || '').replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '');
  return /[yd]/i.test(t);
}

// ---------- Veri doğrulama (açılır liste) ----------
// Yazgaç modeli: { ref: {r1,c1,r2,c2}, type: 'list', items: [...] | range: 'Sayfa2!A1:A5', allowBlank, strict }
// Diğer doğrulama türleri (sayı, tarih vb.) `raw` ile olduğu gibi korunur.

const quoteSheet = (n) => (/^[A-Za-z_][\w.]*$/.test(n) ? n : `'${String(n).replace(/'/g, "''")}'`);

// "Sayfa2!$A$1:$B$9" => { sheet: 'Sayfa2' | null, r1, c1, r2, c2 }
function parseRangeFormula(f) {
  const m = /^\s*(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*$/.exec(f || '');
  if (!m) return null;
  const sheet = m[1] ? m[1].replace(/''/g, "'") : m[2] ? m[2].trim() : null;
  const g = veri.parseRef(`${m[3]}${m[4]}${m[5] ? ':' + m[5] + m[6] : ''}`);
  return g ? { sheet, ...g } : null;
}

// Excel'in liste değerlerini çözer: "a,b,c" => items; $A$1:$A$5 => range metni
function validationFromExcel(dv, sheetName) {
  // OOXML'de öznitelik yoksa her ikisi de kapalı sayılır
  const out = { allowBlank: dv.allowBlank === true, strict: dv.showErrorMessage === true };
  if (dv.prompt) out.prompt = dv.prompt;
  if (dv.type !== 'list' || !dv.formulae || !dv.formulae.length) return { ...out, raw: dv };
  const f = String(dv.formulae[0] || '').trim();
  if (/^".*"$/s.test(f)) {
    return { ...out, type: 'list', items: f.slice(1, -1).split(',').map((x) => x.trim()).filter((x) => x !== '') };
  }
  const g = parseRangeFormula(f);
  if (!g) return { ...out, raw: dv }; // adlandırılmış aralık, INDIRECT vb.
  const sheet = g.sheet && g.sheet !== sheetName ? `${quoteSheet(g.sheet)}!` : '';
  return { ...out, type: 'list', range: `${sheet}${veri.refText(g)}` };
}

// ExcelJS hücre bazlı modelini (aynı nesneyi paylaşan hücreler) dikdörtgen alanlara toplar
function readValidations(ws) {
  const model = (ws.dataValidations && ws.dataValidations.model) || {};
  const groups = new Map(); // doğrulama nesnesi => Set("r,c")
  Object.entries(model).forEach(([addr, dv]) => {
    if (!dv) return;
    const g = veri.parseRef(addr);
    if (!g) return;
    if (!groups.has(dv)) groups.set(dv, new Set());
    const set = groups.get(dv);
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) set.add(`${r},${c}`);
  });
  const out = [];
  groups.forEach((set, dv) => {
    const base = validationFromExcel(dv, ws.name);
    while (set.size) {
      let top = null;
      set.forEach((k) => { const [r, c] = k.split(',').map(Number); if (!top || r < top.r || (r === top.r && c < top.c)) top = { r, c }; });
      let h = 1;
      while (set.has(`${top.r + h},${top.c}`)) h++;
      let w = 1;
      const colFull = (cc) => { for (let i = 0; i < h; i++) if (!set.has(`${top.r + i},${cc}`)) return false; return true; };
      while (colFull(top.c + w)) w++;
      for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) set.delete(`${top.r + i},${top.c + j}`);
      out.push({ ...base, ref: { r1: top.r, c1: top.c, r2: top.r + h - 1, c2: top.c + w - 1 } });
    }
  });
  return out;
}

// Yazgaç doğrulamasını ExcelJS modeline çevirir (null => yazılmaz)
function validationToExcel(v, sheetName) {
  if (v.raw) return v.raw;
  if (v.type !== 'list') return null;
  let formula;
  if (v.range) {
    const g = parseRangeFormula(v.range);
    if (!g) return null;
    const sheet = g.sheet && g.sheet !== sheetName ? `${quoteSheet(g.sheet)}!` : '';
    formula = `${sheet}$${veri.colName(g.c1)}$${g.r1 + 1}:$${veri.colName(g.c2)}$${g.r2 + 1}`;
  } else {
    const items = (v.items || []).map((x) => String(x).replace(/[",]/g, ' ').trim()).filter(Boolean);
    if (!items.length) return null;
    formula = `"${items.join(',').slice(0, 255)}"`; // Excel sınırı: 255 karakter
  }
  const dv = { type: 'list', allowBlank: v.allowBlank !== false, formulae: [formula] };
  if (v.strict !== false) { dv.showErrorMessage = true; dv.errorStyle = 'stop'; dv.errorTitle = 'Geçersiz değer'; dv.error = 'Lütfen listedeki değerlerden birini seçin.'; }
  if (v.prompt) { dv.showInputMessage = true; dv.prompt = v.prompt; }
  return dv;
}

// ---------- Koşullu biçimlendirme ----------
// Yazgaç modeli (sheet.condFmts, öncelik sırasıyla): { ref:{r1,c1,r2,c2}, type, op, v1, v2, style:{fill,color,b,i} }
//   type 'cell' (op gt|lt|between|eq|ne|ge|le), 'text' (op contains), 'dup' (op dup|unique), 'blank' (op blank|nonblank),
//   'top' (op top|bottom, n, pct), 'scale' (colors: ['#rrggbb', ...] 2 ya da 3 renk).
// Tanınmayan / çözülemeyen kurallar { ref | rawRef, raw: <ExcelJS kuralı> } olarak saklanır ve aynen geri yazılır.
// ExcelJS duplicateValues / uniqueValues / beginsWith / endsWith / notContainsText kurallarını YAZAMAZ (sessizce atar);
// bu kurallar eşdeğer bir "formül" kuralı olarak yazılır (Excel'de tür adı "Formül" görünür, sonuç aynıdır).

const CF_OPS = { gt: 'greaterThan', lt: 'lessThan', between: 'between', eq: 'equal', ne: 'notEqual', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual' };
const CF_OPS_REV = Object.fromEntries(Object.entries(CF_OPS).map(([k, v]) => [v, k]));
const CF_NOT_WRITABLE = ['duplicateValues', 'uniqueValues', 'beginsWith', 'endsWith', 'notContainsText'];

const cfClone = (x) => JSON.parse(JSON.stringify(x));
const cfStripNull = (x) => JSON.parse(JSON.stringify(x, (k, v) => (v === null ? undefined : v)));
const cfCell = (g, rel = true) => `${rel ? '' : '$'}${veri.colName(g.c1)}${rel ? '' : '$'}${g.r1 + 1}`;
const cfAbsRange = (g) => `$${veri.colName(g.c1)}$${g.r1 + 1}:$${veri.colName(g.c2)}$${g.r2 + 1}`;

// Model biçimi => ExcelJS dxf
function cfStyleToDxf(st) {
  const out = {};
  const font = {};
  if (st && st.b) font.bold = true;
  if (st && st.i) font.italic = true;
  if (st && st.color) font.color = { argb: argb(st.color) };
  if (Object.keys(font).length) out.font = font;
  if (st && st.fill) out.fill = { type: 'pattern', pattern: 'solid', bgColor: { argb: argb(st.fill) } };
  return out;
}
// ExcelJS dxf => { style, exact } (exact: dxf yalnızca kalın/italik/yazı rengi/düz dolgu içeriyor, başka öğe yok)
function cfDxfToStyle(dxf) {
  const style = {};
  let exact = true;
  if (!dxf || typeof dxf !== 'object') return { style, exact: true };
  Object.keys(dxf).forEach((k) => { if (k !== 'font' && k !== 'fill' && dxf[k] != null) exact = false; });
  const f = dxf.font || {};
  Object.keys(f).forEach((k) => { if (!['bold', 'italic', 'color'].includes(k) && f[k] != null) exact = false; });
  if (f.bold) style.b = true;
  if (f.italic) style.i = true;
  if (f.color) { if (f.color.argb) style.color = argbToHex(f.color.argb); else exact = false; }
  const fl = dxf.fill;
  if (fl) {
    if (fl.type === 'pattern' && (!fl.pattern || fl.pattern === 'solid')) {
      const c = fl.bgColor || fl.fgColor;
      if (c && c.argb) style.fill = argbToHex(c.argb); else exact = false;
    } else exact = false;
  }
  return { style, exact };
}

// Karşılaştırma sabiti: sayı / "gg.aa.yyyy" tarihi (seri sayı) / metin => formül metni
function cfConstToFormula(v) {
  const s = String(v ?? '').trim();
  const dt = parseDateText(s);
  if (dt) return String(Math.round(dt.getTime() / 864e5 + 25569));
  const n = parseNumber(s);
  if (n !== null) return String(n);
  return `"${s.replace(/"/g, '""')}"`;
}
// Formül metni => sabit metni (sayı ya da "metin"); sabit değilse null
function cfConstFromFormula(f) {
  const s = String(f ?? '').trim();
  if (/^[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?$/i.test(s)) return s;
  const m = /^"((?:[^"]|"")*)"$/.exec(s);
  return m ? m[1].replace(/""/g, '"') : null;
}

// Tek bir ExcelJS kuralı + aralık metni => Yazgaç girdisi
function cfFromRule(rule, refStr) {
  const g = veri.parseRef(refStr);
  const raw = () => { const x = JSON.parse(JSON.stringify(rule, (k, v) => (v === null ? undefined : v))); delete x.ref; delete x.priority; return g ? { ref: g, raw: x } : { ref: null, rawRef: refStr, raw: x }; };
  if (!g) return raw();
  const { style, exact } = cfDxfToStyle(rule.style);
  const withStyle = (e) => { e.ref = g; if (Object.keys(style).length) e.style = style; if (!exact) e.dxf = cfStripNull(rule.style); return e; };
  const fm = rule.formulae || [];
  switch (rule.type) {
    case 'cellIs': {
      const op = CF_OPS_REV[rule.operator];
      const v1 = cfConstFromFormula(fm[0]);
      const v2 = op === 'between' ? cfConstFromFormula(fm[1]) : null;
      if (!op || v1 === null || (op === 'between' && v2 === null)) return raw();
      return withStyle({ type: 'cell', op, v1, ...(op === 'between' ? { v2 } : {}) });
    }
    case 'containsText': {
      if (rule.operator === 'containsBlanks') return withStyle({ type: 'blank', op: 'blank' });
      if (rule.operator === 'notContainsBlanks') return withStyle({ type: 'blank', op: 'nonblank' });
      if (rule.operator === 'containsText') {
        const m = /^NOT\(ISERROR\(SEARCH\("((?:[^"]|"")*)",\$?[A-Z]{1,3}\$?\d+\)\)\)$/.exec(String(fm[0] || ''));
        const text = m ? m[1].replace(/""/g, '"') : (rule.text !== undefined && !fm[0] ? String(rule.text) : null);
        if (text !== null) return withStyle({ type: 'text', op: 'contains', v1: text });
      }
      return raw();
    }
    case 'duplicateValues': return withStyle({ type: 'dup', op: 'dup' });
    case 'uniqueValues': return withStyle({ type: 'dup', op: 'unique' });
    case 'top10':
      if (!(rule.rank > 0)) return raw();
      return withStyle({ type: 'top', op: rule.bottom ? 'bottom' : 'top', n: rule.rank, pct: !!rule.percent });
    case 'colorScale': {
      const cf = rule.cfvo || [], co = rule.color || [];
      const t = cf.map((x) => x.type).join(',');
      const okTypes = (co.length === 2 && t === 'min,max') || (co.length === 3 && t === 'min,percentile,max' && Number(cf[1].value) === 50);
      if (!okTypes || !co.every((x) => x && x.argb)) return raw();
      return { ref: g, type: 'scale', colors: co.map((x) => argbToHex(x.argb)) };
    }
    case 'expression': {
      // Yazgaç'ın yinelenen / benzersiz değerler için yazdığı kalıp
      const f = String(fm[0] || '');
      const m = /^AND\(LEN\(([A-Z]+\d+)\)>0,COUNTIF\((\$[A-Z]+\$\d+:\$[A-Z]+\$\d+),([A-Z]+\d+)\)(>1|=1)\)$/.exec(f);
      if (m && m[1] === m[3] && m[1] === cfCell(g) && m[2] === cfAbsRange(g)) return withStyle({ type: 'dup', op: m[4] === '>1' ? 'dup' : 'unique' });
      return raw();
    }
    default: return raw();
  }
}

function readCondFmts(ws) {
  const list = [];
  (ws.conditionalFormattings || []).forEach((cf) => {
    const refs = String(cf.ref || '').split(/\s+/).filter(Boolean);
    (cf.rules || []).forEach((rule) => {
      refs.forEach((refStr) => list.push({ pri: Number.isFinite(rule.priority) ? rule.priority : 1e9, e: cfFromRule(rule, refStr) }));
    });
  });
  return list.map((x, i) => ({ x, i })).sort((a, b) => a.x.pri - b.x.pri || a.i - b.i).map((o) => o.x.e);
}

// Yazgaç girdisi => { ref, rule } (yazılamıyorsa null)
function cfToRule(e, priority) {
  const refStr = e.ref ? veri.refText(e.ref) : e.rawRef;
  if (!refStr) return null;
  if (e.raw) {
    const rule = { ...cfClone(e.raw), priority };
    if (CF_NOT_WRITABLE.includes(rule.type) && rule.formulae && rule.formulae[0]) rule.type = 'expression';
    else if (CF_NOT_WRITABLE.includes(rule.type)) return null;
    return { ref: refStr, rule };
  }
  const style = e.dxf || cfStyleToDxf(e.style || {});
  const g = e.ref;
  let rule;
  switch (e.type) {
    case 'cell':
      if (!CF_OPS[e.op]) return null;
      rule = { type: 'cellIs', operator: CF_OPS[e.op], formulae: e.op === 'between' ? [cfConstToFormula(e.v1), cfConstToFormula(e.v2)] : [cfConstToFormula(e.v1)], style };
      break;
    case 'text':
      rule = { type: 'containsText', operator: 'containsText', text: String(e.v1 ?? ''), style };
      break;
    case 'blank':
      rule = { type: 'containsText', operator: e.op === 'nonblank' ? 'notContainsBlanks' : 'containsBlanks', style };
      break;
    case 'dup': {
      const tl = cfCell(g);
      rule = { type: 'expression', formulae: [`AND(LEN(${tl})>0,COUNTIF(${cfAbsRange(g)},${tl})${e.op === 'unique' ? '=1' : '>1'})`], style };
      break;
    }
    case 'top':
      rule = { type: 'top10', rank: Math.max(1, Math.round(e.n || 10)), percent: !!e.pct, bottom: e.op === 'bottom', style };
      break;
    case 'scale': {
      const cols = (e.colors || []).map((c) => ({ argb: argb(c) }));
      if (cols.length === 2) rule = { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'max' }], color: cols };
      else if (cols.length === 3) rule = { type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }], color: cols };
      else return null;
      break;
    }
    default: return null;
  }
  rule.priority = priority;
  return { ref: refStr, rule };
}

// ---------- Otomatik süzgeç, dondurma ----------

// ExcelJS autoFilter ("A1:C9" ya da { from, to }) => { r1,c1,r2,c2 } | null
function readAutoFilter(ws) {
  const a = ws.autoFilter;
  if (!a) return null;
  if (typeof a === 'string') return veri.parseRef(a);
  const addr = (p) => (typeof p === 'string' ? veri.parseRef(p) : p && p.row ? { r1: p.row - 1, c1: p.column - 1 } : null);
  const f = addr(a.from), t = addr(a.to);
  return f && t ? { r1: f.r1, c1: f.c1, r2: t.r1, c2: t.c1 } : null;
}

// Sekme rengi: { argb: 'FFRRGGBB' } => '#rrggbb' (tema / dizin renkleri okunamaz, yok sayılır)
function readTabColor(ws) {
  const tc = ws.properties && ws.properties.tabColor;
  const m = tc && typeof tc.argb === 'string' ? /^(?:[0-9a-f]{2})?([0-9a-f]{6})$/i.exec(tc.argb) : null;
  return m ? `#${m[1].toLowerCase()}` : null;
}

function readFreeze(ws) {
  const v = (ws.views || []).find((x) => x && x.state === 'frozen');
  if (!v) return null;
  const rows = Math.max(0, Number(v.ySplit) || 0), cols = Math.max(0, Number(v.xSplit) || 0);
  return rows || cols ? { rows, cols } : null;
}

// ---------- Excel okuma ----------

function scalarText(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return dateText(v);
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map((t) => t.text).join('');
    if (v.text !== undefined && v.text !== null) return String(typeof v.text === 'object' && v.text.richText ? v.text.richText.map((t) => t.text).join('') : v.text);
    if (v.error) return String(v.error);
    if (v.result !== undefined && v.result !== null) return scalarText(v.result);
    return '';
  }
  if (typeof v === 'boolean') return v ? 'DOĞRU' : 'YANLIŞ';
  return String(v);
}

// Hücre notu (ExcelJS: düz metin ya da { texts: [{ text }, ...] } zengin metin) => düz metin
function noteText(note) {
  if (note === null || note === undefined) return '';
  if (typeof note === 'string') return note;
  if (Array.isArray(note.texts)) return note.texts.map((t) => (t && t.text !== undefined && t.text !== null ? String(t.text) : '')).join('');
  return '';
}

function cellText(cell) {
  const v = cell.value;
  if (v === null || v === undefined) return '';
  // Yalnızca saat biçimli ("h:mm") hücreleri ExcelJS Date'e çevirir; gün metnine değil, seri sayıya çevir (biçimiyle geri yazılır)
  if (v instanceof Date && cell.numFmt && cell.numFmt !== 'General' && !isDateFormat(cell.numFmt)) {
    return String(Math.round((v.getTime() / 864e5 + 25569) * 1e9) / 1e9);
  }
  if (cell.type === getExcelJS().ValueType.Formula || (typeof v === 'object' && (v.formula || v.sharedFormula))) {
    let f = null;
    try { f = cell.formula; } catch { f = v.formula || null; }
    if (f) return '=' + f;
    return scalarText(v.result);
  }
  return scalarText(v);
}

function cellFormat(cell) {
  const out = {};
  const f = cell.font || {};
  if (f.bold) out.b = true;
  if (f.italic) out.i = true;
  if (f.underline) out.u = true;
  if (f.strike) out.s = true;
  if (f.name) {
    let name = String(f.name);
    if (/ Light$/i.test(name)) { out.light = true; name = name.replace(/ Light$/i, ''); }
    if (name.toLowerCase() !== DEFAULT_FONT.toLowerCase()) out.font = name;
  }
  if (f.size && Number(f.size) !== DEFAULT_SIZE) out.size = Number(f.size);
  if (f.color && f.color.argb) { const h = argbToHex(f.color.argb); if (h && h !== '#000000') out.color = h; }
  const fill = cell.fill;
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid' && fill.fgColor && fill.fgColor.argb) {
    const h = argbToHex(fill.fgColor.argb);
    if (h) out.fill = h;
  }
  const al = cell.alignment && cell.alignment.horizontal;
  if (al === 'left' || al === 'center' || al === 'right') out.align = al;
  const va = cell.alignment && cell.alignment.vertical;
  if (va === 'top' || va === 'middle') out.va = va; // alt (bottom) varsayılandır
  if (cell.alignment && cell.alignment.wrapText) out.wrap = true;
  const bd = borderOf(cell.border);
  if (bd) out.border = bd;
  const nf = cell.numFmt;
  if (nf && nf !== 'General') out.nf = String(nf); // kod metni olduğu gibi saklanır (tanınmasa da geri yazılır)
  return Object.keys(out).length ? out : null;
}

// Kenarlık: { t, r, b, l } (1 ince, 2 kalın); dört kenar da inceyse true; hiç yoksa null
function borderOf(b) {
  if (!b) return null;
  const lvl = (x) => (x && x.style ? (/^(medium|thick|double)$/.test(x.style) ? 2 : 1) : 0);
  const o = { t: lvl(b.top), r: lvl(b.right), b: lvl(b.bottom), l: lvl(b.left) };
  if (!o.t && !o.r && !o.b && !o.l) return null;
  if (o.t === 1 && o.r === 1 && o.b === 1 && o.l === 1) return true;
  Object.keys(o).forEach((k) => { if (!o[k]) delete o[k]; });
  return o;
}
const borderSides = (b) => (b === true ? { t: 1, r: 1, b: 1, l: 1 }
  : b && typeof b === 'object' ? { t: +b.t || 0, r: +b.r || 0, b: +b.b || 0, l: +b.l || 0 } : { t: 0, r: 0, b: 0, l: 0 });
const BORDER_COLOR = { argb: 'FF8A9099' };
function excelBorder(sd) {
  const side = (v) => (v ? { style: v >= 2 ? 'medium' : 'thin', color: BORDER_COLOR } : undefined);
  const o = {};
  if (sd.t) o.top = side(sd.t);
  if (sd.l) o.left = side(sd.l);
  if (sd.b) o.bottom = side(sd.b);
  if (sd.r) o.right = side(sd.r);
  return o;
}

async function readXlsx(filePath) {
  const wb = new (getExcelJS().Workbook)();
  let sheets = [];
  try {
    await wb.xlsx.readFile(filePath);
  } catch (e) {
    // ExcelJS bazı dış veri / tablo yapılarında takılabiliyor; veriyi SheetJS ile oku (biçimler okunmaz)
    console.warn('ExcelJS okuyamadı, SheetJS ile deneniyor:', e.message);
    sheets = readLegacy(filePath);
    let connections = [];
    try {
      const q = await veri.readWorkbookQueries(filePath, sheets.map((s) => s.name));
      connections = q.connections;
      sheets.forEach((s) => { if (q.queriesBySheet[s.name]) s.queries = q.queriesBySheet[s.name]; });
    } catch (err) { console.warn('Bağlantı bilgileri okunamadı:', err.message); }
    return { sheets, connections };
  }
  wb.eachSheet((ws) => {
    const data = [];
    const fmt = {};
    const ValueType = getExcelJS().ValueType;
    // Değersiz ama biçimli hücreler (kenarlık, dolgu) de okunur; sınırın dışındakiler atlanır
    ws.eachRow({ includeEmpty: true }, (row, rn) => {
      const r = rn - 1;
      row.eachCell({ includeEmpty: row.cellCount <= 300 }, (cell, cn) => {
        const c = cn - 1;
        if (cell.type === ValueType.Merge) return; // birleşmenin kapsanan hücresi: değer ve biçim sol üstte tutulur
        const empty = cell.type === ValueType.Null;
        if (empty && (r >= READ_MAX_ROWS || c >= READ_MAX_COLS)) return;
        if (!empty) {
          while (data.length <= r) data.push([]);
          while (data[r].length < c) data[r].push('');
          data[r][c] = cellText(cell);
        }
        const f = cellFormat(cell);
        if (f) fmt[`${r},${c}`] = f;
      });
    });
    // Hücre notları: değersiz / biçimsiz hücrelerde de okunur
    const notes = {};
    ws.eachRow({ includeEmpty: true }, (row, rn) => {
      if (rn - 1 >= READ_MAX_ROWS) return;
      row.eachCell({ includeEmpty: true }, (cell, cn) => {
        if (cn - 1 >= READ_MAX_COLS || cell.type === ValueType.Merge) return;
        const t = noteText(cell.note);
        if (t.trim() !== '') notes[`${rn - 1},${cn - 1}`] = t;
      });
    });
    // Birleşmeler (ExcelJS: "A1:B2" metinleri); dış kenarlıklar kapsanan hücrelerden sol üst hücreye toplanır
    const merges = [];
    ((ws.model && ws.model.merges) || []).forEach((ref) => {
      const g = veri.parseRef(ref);
      if (!g || (g.r1 === g.r2 && g.c1 === g.c2)) return;
      merges.push({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 });
      const u = { t: 0, r: 0, b: 0, l: 0 };
      const edge = (r, c, k) => { const sd = borderSides(borderOf(ws.getCell(r + 1, c + 1).border)); if (sd[k] > u[k]) u[k] = sd[k]; };
      for (let c = g.c1; c <= g.c2; c++) { edge(g.r1, c, 't'); edge(g.r2, c, 'b'); }
      for (let r = g.r1; r <= g.r2; r++) { edge(r, g.c1, 'l'); edge(r, g.c2, 'r'); }
      const key = `${g.r1},${g.c1}`;
      const cur = fmt[key] ? { ...fmt[key] } : {};
      delete cur.border;
      if (u.t || u.r || u.b || u.l) {
        cur.border = u.t === 1 && u.r === 1 && u.b === 1 && u.l === 1 ? true : Object.fromEntries(Object.entries(u).filter(([, v]) => v));
      }
      if (Object.keys(cur).length) fmt[key] = cur; else delete fmt[key];
    });
    // Birleştirilmiş hücreler: yalnızca sol üst değeri korunur (SheetJS ile aynı davranış)
    const colWidths = {};
    const hiddenCols = [];
    ws.columns.forEach((col, i) => {
      if (!col) return;
      if (col.width) colWidths[i] = Math.round(col.width * 7 + 5); // gizliyken de boyut korunur
      if (col.hidden && i < READ_MAX_COLS) hiddenCols.push(i);
    });
    const rowHeights = {};
    const hiddenRows = [];
    ws.eachRow({ includeEmpty: true }, (row, rn) => {
      if (row.height) rowHeights[rn - 1] = Math.round(row.height * 96 / 72);
      if (row.hidden && rn - 1 < READ_MAX_ROWS) hiddenRows.push(rn - 1);
    });
    const filterRef = readAutoFilter(ws);
    const filter = filterRef && filterRef.r1 < READ_MAX_ROWS && filterRef.c1 < READ_MAX_COLS
      ? { ref: { ...filterRef, r2: Math.min(filterRef.r2, READ_MAX_ROWS - 1), c2: Math.min(filterRef.c2, READ_MAX_COLS - 1) } } : null;
    let condFmts = [];
    try { condFmts = readCondFmts(ws); } catch (e) { console.warn('Koşullu biçimlendirme okunamadı:', e.message); }
    let validations = [];
    try { validations = readValidations(ws); } catch (e) { console.warn('Veri doğrulama okunamadı:', e.message); }
    sheets.push({ name: ws.name, data, colWidths, rowHeights, fmt, merges, queries: [], validations, hiddenRows, hiddenCols, filter, freeze: readFreeze(ws), condFmts,
      notes, tabColor: readTabColor(ws), hidden: ws.state === 'hidden' || ws.state === 'veryHidden' ? ws.state : null });
  });
  // Dış veri bağlantıları (SQL Server) ve sayfalardaki sorgu tabloları
  let connections = [];
  try {
    const q = await veri.readWorkbookQueries(filePath, sheets.map((s) => s.name));
    connections = q.connections;
    sheets.forEach((s) => { if (q.queriesBySheet[s.name]) s.queries = q.queriesBySheet[s.name]; });
  } catch (e) {
    console.warn('Bağlantı bilgileri okunamadı:', e.message);
  }
  return { sheets, connections };
}

// .xls / .csv: SheetJS (biçim yok)
function readLegacy(filePath) {
  const XLSX = getXLSX();
  const wb = XLSX.readFile(filePath, { cellDates: false, cellStyles: true });
  return wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const data = [];
    if (ws['!ref']) {
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = range.s.r; r <= range.e.r; r++) {
        const row = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({ r, c })];
          if (!cell) { row.push(''); continue; }
          if (cell.f) row.push('=' + cell.f);
          else if (cell.w !== undefined) row.push(String(cell.w));
          else if (cell.v !== undefined && cell.v !== null) row.push(String(cell.v));
          else row.push('');
        }
        data.push(row);
      }
    }
    const colWidths = {};
    (ws['!cols'] || []).forEach((col, i) => {
      if (!col || col.hidden) return;
      let px = null;
      if (col.width != null) px = col.width * 7;
      else if (col.wch != null) px = col.wch * 7 + 5;
      else if (col.wpx != null) px = col.wpx;
      if (px) colWidths[i] = Math.round(px);
    });
    const rowHeights = {};
    (ws['!rows'] || []).forEach((row, i) => {
      if (!row || row.hidden) return;
      const pt = row.hpt != null ? row.hpt : row.hpx;
      if (pt) rowHeights[i] = Math.round(pt * 96 / 72);
    });
    const merges = (ws['!merges'] || []).map((m) => ({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c })).filter((m) => m.r2 > m.r1 || m.c2 > m.c1);
    return { name, data, colWidths, rowHeights, fmt: {}, merges, queries: [], validations: [] };
  });
}

// => { sheets, connections }
async function readExcel(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.xlsx' || ext === '.xlsm') return readXlsx(filePath);
  return { sheets: readLegacy(filePath), connections: [] };
}

// ---------- Excel yazma ----------

// Sorgu tablolarını Excel "tablo" (ListObject) olarak ekler; kaydetmeden sonra veri-baglanti.injectQueries
// bu tablolara bağlantı kimliğini ve queryTable parçasını ekler. Dönüş: sayfa adı => [{ tableName, query, columns }]
function addQueryTables(ws, sheet, connections, takenNames, tableMap) {
  const entries = [];
  (sheet.queries || []).forEach((q) => {
    if (!q || !q.ref) return;
    const conn = connections.find((c) => c.id === q.connectionId);
    if (!conn) return;
    const { r1, c1, c2 } = q.ref;
    let r2 = Math.max(q.ref.r2, r1 + (q.headers ? 1 : 0)); // en az bir veri satırı
    const width = c2 - c1 + 1;
    const headerVals = [];
    for (let c = c1; c <= c2; c++) headerVals.push(q.headers ? (sheet.data[r1] || [])[c] : '');
    const columns = veri.uniqueColumnNames(headerVals);
    if (q.headers) {
      while (sheet.data.length <= r1) sheet.data.push([]);
      columns.forEach((name, i) => { while (sheet.data[r1].length < c1 + i) sheet.data[r1].push(''); sheet.data[r1][c1 + i] = name; });
    }
    const rows = [];
    for (let r = r1 + (q.headers ? 1 : 0); r <= r2; r++) rows.push(Array.from({ length: width }, () => null));
    const tableName = veri.safeTableName(q.tableName || q.name, takenNames);
    try {
      ws.addTable({
        name: tableName, ref: `${veri.colName(c1)}${r1 + 1}`, headerRow: !!q.headers, totalsRow: false,
        style: { theme: q.kind === 'range' ? null : 'TableStyleMedium2', showRowStripes: q.kind !== 'range' },
        columns: columns.map((name) => ({ name, filterButton: !!q.headers })),
        rows,
      });
      entries.push({ tableName, query: q, columns });
    } catch (e) {
      console.warn(`Sorgu tablosu yazılamadı (${q.name}):`, e.message);
    }
  });
  if (entries.length) tableMap[ws.name] = entries;
}

async function writeXlsx(filePath, sheets, connections = []) {
  const wb = new (getExcelJS().Workbook)();
  wb.calcProperties.fullCalcOnLoad = true; // Excel açılışta formülleri yeniden hesaplasın
  const tableMap = {};
  const takenNames = new Set();
  sheets.forEach((sheet) => {
    const safeName = (sheet.name || 'Sayfa').slice(0, 31).replace(/[\\/?*[\]:]/g, '_');
    const ws = wb.addWorksheet(safeName);
    if (connections.length) addQueryTables(ws, sheet, connections, takenNames, tableMap);
    sheet.data.forEach((row, r) => row.forEach((v, c) => {
      if (v === '' || v === null || v === undefined) return;
      const s = String(v);
      const cell = ws.getCell(r + 1, c + 1);
      if (s.startsWith('=') && s.length > 1) {
        const res = sheet.calc ? sheet.calc[`${r},${c}`] : undefined;
        cell.value = res !== undefined ? { formula: s.slice(1), result: res } : { formula: s.slice(1) };
      } else {
        const f = sheet.fmt && sheet.fmt[`${r},${c}`];
        const nf = f && f.nf;
        const dt = nf && nf !== '@' && isDateFormat(nf) ? parseDateText(s) : null;
        if (dt) cell.value = dt; // "gg.aa.yyyy" metni + tarih biçimi => gerçek Excel tarihi (okununca aynı metin döner)
        else if (nf === '@') cell.value = s; // metin biçimi: sayı gibi görünse de metin kalır
        else { const n = parseNumber(s); cell.value = n !== null ? n : s; }
      }
    }));
    Object.entries(sheet.fmt || {}).forEach(([k, f]) => {
      const [r, c] = k.split(',').map(Number);
      const cell = ws.getCell(r + 1, c + 1);
      const font = {};
      if (f.b) font.bold = true;
      if (f.i) font.italic = true;
      if (f.u) font.underline = true;
      if (f.s) font.strike = true;
      const base = f.font || DEFAULT_FONT;
      font.name = f.light && LIGHT_FONTS.includes(base) ? `${base} Light` : base;
      font.size = f.size || DEFAULT_SIZE;
      if (f.color) font.color = { argb: argb(f.color) };
      cell.font = font;
      if (f.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(f.fill) } };
      if (f.align || f.va || f.wrap) {
        const al = {};
        if (f.align) al.horizontal = f.align;
        if (f.va === 'top' || f.va === 'middle') al.vertical = f.va; else if (f.align) al.vertical = 'bottom';
        if (f.wrap) al.wrapText = true;
        cell.alignment = al;
      }
      const sd = borderSides(f.border);
      if (sd.t || sd.r || sd.b || sd.l) cell.border = excelBorder(sd);
      if (f.nf) cell.numFmt = f.nf;
    });
    // Hücre notları (düz metin). Değeri / biçimi olmayan hücreye de yazılır.
    Object.entries(sheet.notes || {}).forEach(([k, v]) => {
      const [r, c] = k.split(',').map(Number);
      if (!(Number.isInteger(r) && Number.isInteger(c) && typeof v === 'string' && v.trim() !== '')) return;
      const cell = ws.getCell(r + 1, c + 1);
      cell.note = v;
      // ExcelJS değersiz ve stilsiz hücreyi (<c>) yazmaz, bu durumda not okunurken hücreye bağlanamaz: varsayılan yazı tipiyle hücreyi var kıl
      if (cell.type === getExcelJS().ValueType.Null && !cell.font) cell.font = { name: DEFAULT_FONT, size: DEFAULT_SIZE };
    });
    // Sekme rengi ve gizli sayfa durumu
    if (typeof sheet.tabColor === 'string' && /^#[0-9a-f]{6}$/i.test(sheet.tabColor)) ws.properties.tabColor = { argb: argb(sheet.tabColor) };
    if (sheet.hidden === 'hidden' || sheet.hidden === 'veryHidden') ws.state = sheet.hidden;
    // Birleşmeler. Kapsanan hücrelerin kenarlığı birleşmeden ÖNCE atanır (birleşince ExcelJS stilleri paylaştırır):
    // her hücreye yalnızca bloğun dış kenarına denk gelen çizgiler verilir; sınır çizgileri çevre hücrelerin birleşimidir.
    (sheet.merges || []).forEach((m) => {
      if (!m || !(m.r2 > m.r1 || m.c2 > m.c1)) return;
      const fm = sheet.fmt || {};
      const sd = { t: 0, r: 0, b: 0, l: 0 };
      const take = (r, c, k) => { const v = borderSides((fm[`${r},${c}`] || {}).border)[k]; if (v > sd[k]) sd[k] = v; };
      for (let c = m.c1; c <= m.c2; c++) { take(m.r1, c, 't'); take(m.r2, c, 'b'); }
      for (let r = m.r1; r <= m.r2; r++) { take(r, m.c1, 'l'); take(r, m.c2, 'r'); }
      ['t', 'r', 'b', 'l'].forEach((k) => take(m.r1, m.c1, k)); // sol üst hücre dört kenarı da taşıyabilir
      const anchor = ws.getCell(m.r1 + 1, m.c1 + 1);
      for (let r = m.r1; r <= m.r2; r++) {
        for (let c = m.c1; c <= m.c2; c++) {
          const cell = ws.getCell(r + 1, c + 1);
          const b = excelBorder({ t: r === m.r1 ? sd.t : 0, b: r === m.r2 ? sd.b : 0, l: c === m.c1 ? sd.l : 0, r: c === m.c2 ? sd.r : 0 });
          cell.border = Object.keys(b).length ? b : undefined;
          if (r !== m.r1 || c !== m.c1) { if (anchor.fill) cell.fill = anchor.fill; }
        }
      }
      try {
        ws.mergeCellsWithoutStyle(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
      } catch (e) { console.warn('Birleşme yazılamadı:', e.message); }
    });
    (sheet.validations || []).forEach((v) => {
      if (!v || !v.ref) return;
      const dv = validationToExcel(v, safeName);
      if (dv) ws.dataValidations.add(veri.refText(v.ref), dv);
    });
    Object.entries(sheet.colWidths || {}).forEach(([i, px]) => { if (px > 0) ws.getColumn(Number(i) + 1).width = Math.max(1, Math.round(((px - 5) / 7) * 100) / 100); });
    Object.entries(sheet.rowHeights || {}).forEach(([i, px]) => { if (px > 0) ws.getRow(Number(i) + 1).height = Math.round((px * 72 / 96) * 100) / 100; });
    // Gizli satır / sütunlar (elle gizlenenler + süzgeçle gizlenenler)
    (sheet.hiddenCols || []).forEach((i) => { ws.getColumn(Number(i) + 1).hidden = true; });
    (sheet.hiddenRows || []).forEach((i) => { ws.getRow(Number(i) + 1).hidden = true; });
    // Otomatik süzgeç: yalnızca aralık yazılır (ExcelJS süzgeç ölçütlerini yazamaz; gizli satırlar yukarıda işaretlendi)
    if (sheet.filter && sheet.filter.ref) ws.autoFilter = veri.refText(sheet.filter.ref);
    // Bölmeleri dondur
    const fz = sheet.freeze;
    if (fz && (fz.rows > 0 || fz.cols > 0)) ws.views = [{ state: 'frozen', xSplit: fz.cols || 0, ySplit: fz.rows || 0 }];
    // Koşullu biçimlendirme (sıra = öncelik)
    (sheet.condFmts || []).forEach((e, idx) => {
      if (!e) return;
      try {
        const x = cfToRule(e, idx + 1);
        if (x) ws.addConditionalFormatting({ ref: x.ref, rules: [x.rule] });
      } catch (err) { console.warn('Koşullu biçim yazılamadı:', err.message); }
    });
  });
  await wb.xlsx.writeFile(filePath);
  if (connections.length) await veri.injectQueries(filePath, connections, tableMap);
}

function writeLegacy(filePath, sheets, bookType) {
  const XLSX = getXLSX();
  const wb = XLSX.utils.book_new();
  sheets.forEach((sheet) => {
    const aoa = sheet.data.map((row) => row.map((v) => {
      if (v === '' || v === null || v === undefined) return null;
      const s = String(v);
      if (s.startsWith('=') && s.length > 1) return { t: 'n', v: 0, f: s.slice(1) };
      const n = parseNumber(s);
      return n !== null ? n : s;
    }));
    const ws = XLSX.utils.aoa_to_sheet(aoa.length ? aoa : [[]]);
    const mg = (sheet.merges || []).filter((m) => m && (m.r2 > m.r1 || m.c2 > m.c1));
    if (mg.length) ws['!merges'] = mg.map((m) => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
    const cols = [];
    Object.entries(sheet.colWidths || {}).forEach(([i, px]) => { if (px > 0) cols[Number(i)] = { width: Math.round((px / 7) * 100) / 100 }; });
    if (cols.length) ws['!cols'] = cols;
    const rows = [];
    Object.entries(sheet.rowHeights || {}).forEach(([i, px]) => { if (px > 0) rows[Number(i)] = { hpt: Math.round((px * 72 / 96) * 100) / 100 }; });
    if (rows.length) ws['!rows'] = rows;
    const safeName = (sheet.name || 'Sayfa').slice(0, 31).replace(/[\\/?*[\]:]/g, '_');
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  });
  wb.Workbook = { CalcPr: { fullCalcOnLoad: true } };
  XLSX.writeFile(wb, filePath, { bookType });
}

async function writeExcel(filePath, sheets, connections = []) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.csv') return writeLegacy(filePath, sheets, 'csv');
  if (ext === '.xls') return writeLegacy(filePath, sheets, 'biff8');
  return writeXlsx(filePath, sheets, connections);
}

// ---------- Word okuma / yazma ----------

// Bağlantı hedefi yalnızca http / https / mailto olabilir; başka şemalar (javascript:, file: ...) reddedilir.
// "www." ile başlayan adrese https:// eklenir. Geçersizse null.
function guvenliBaglanti(url) {
  let u = String(url == null ? '' : url).trim();
  if (!u || /[\s<>"]/.test(u) || u.length > 2048) return null;
  if (/^www\./i.test(u)) u = 'https://' + u;
  return /^(https?:\/\/[^/?#]+|mailto:[^\s@]+@[^\s@]+)/i.test(u) ? u : null;
}

const RESIM_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
const RESIM_TEK_LIMIT = 8 * 1024 * 1024, RESIM_TOPLAM_LIMIT = 40 * 1024 * 1024; // açılan belgeden alınacak resim sınırları
const RESIM_SEC_LIMIT = 12 * 1024 * 1024;                                         // "Resim ekle" ile seçilebilecek en büyük dosya

// Diskteki bir resim dosyasını dataURL olarak oku (desteklenmeyen tür / büyük dosya => { error })
function readImageFile(filePath) {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  if (!RESIM_MIME[ext]) return { error: 'Desteklenmeyen resim türü: .' + ext };
  const st = fs.statSync(filePath);
  if (st.size > RESIM_SEC_LIMIT) return { error: 'Resim çok büyük (en çok 12 MB)' };
  return { name: path.basename(filePath), data: `data:${RESIM_MIME[ext]};base64,${fs.readFileSync(filePath).toString('base64')}` };
}

// word/_rels/document.xml.rels => { rId: { type, target, external } }
function parseRels(xml) {
  const out = {};
  const re = /<Relationship\b[^>]*>/g;
  let m;
  while ((m = re.exec(xml))) {
    const tag = m[0];
    const attr = (n) => { const a = tag.match(new RegExp('\\b' + n + '="([^"]*)"')); return a ? a[1] : ''; };
    const id = attr('Id');
    if (id) out[id] = { type: attr('Type').split('/').pop(), target: attr('Target').replace(/&amp;/g, '&'), external: /^external$/i.test(attr('TargetMode')) };
  }
  return out;
}

// Ham XML'i (renk, yazı tipi, tablo dolguları için) ve mammoth HTML'ini (yedek) birlikte döndürür.
// images: { rId: dataURL } (word/media içindeki resimler), links: { rId: url } (dış köprüler, yalnızca güvenli şemalar)
async function readWord(filePath) {
  const out = { xml: null, numbering: null, html: '', images: {}, links: {}, parts: {} };
  const JSZip = getJSZip();
  if (JSZip) {
    try {
      const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
      const doc = zip.file('word/document.xml');
      if (doc) out.xml = await doc.async('string');
      const num = zip.file('word/numbering.xml');
      if (num) out.numbering = await num.async('string');
      const relFile = zip.file('word/_rels/document.xml.rels');
      if (relFile && out.xml) {
        const rels = parseRels(await relFile.async('string'));
        let total = 0;
        for (const [id, r] of Object.entries(rels)) {
          if (r.type === 'hyperlink' && r.external) {
            const u = guvenliBaglanti(r.target);
            if (u) out.links[id] = u;
          } else if ((r.type === 'header' || r.type === 'footer') && !r.external && out.xml.includes('"' + id + '"')) {
            // Üstbilgi / altbilgi parçaları: { rId: { kind, xml } } (içlerindeki resim / köprü ilişkileri okunmaz)
            const name = r.target.startsWith('/') ? r.target.slice(1) : path.posix.normalize('word/' + r.target);
            const f = zip.file(name);
            if (f) { const x = await f.async('string'); if (x.length < 2 * 1024 * 1024) out.parts[id] = { kind: r.type, xml: x }; }
          } else if (r.type === 'image' && !r.external && out.xml.includes('"' + id + '"')) {
            const ext = path.extname(r.target).slice(1).toLowerCase();
            if (!RESIM_MIME[ext]) continue; // emf / wmf / svg tarayıcıda gösterilemez
            const name = r.target.startsWith('/') ? r.target.slice(1) : path.posix.normalize('word/' + r.target);
            const f = zip.file(name);
            if (!f) continue;
            const buf = await f.async('nodebuffer');
            if (buf.length > RESIM_TEK_LIMIT || total + buf.length > RESIM_TOPLAM_LIMIT) continue;
            total += buf.length;
            out.images[id] = `data:${RESIM_MIME[ext]};base64,${buf.toString('base64')}`;
          }
        }
      }
    } catch { out.xml = null; }
  }
  try {
    const result = await getMammoth().convertToHtml({ path: filePath }, { styleMap: ['u => u', 'strike => s'] });
    out.html = result.value;
  } catch (e) {
    if (!out.xml) throw e;
  }
  return out;
}

function makeRun(r) {
  const { TextRun, ShadingType, ImageRun, PageNumber } = getDocx();
  if (r.img) {
    // Resim: data = base64 (önek yok), type = png | jpg | gif | bmp, w/h piksel
    return new ImageRun({
      type: r.img.type,
      data: Buffer.from(r.img.data, 'base64'),
      transformation: { width: Math.max(1, Math.round(r.img.w)), height: Math.max(1, Math.round(r.img.h)) },
    });
  }
  const o = { text: r.text || '', bold: !!r.bold, italics: !!r.italic, strike: !!r.strike };
  // Alan çipi (üstbilgi / altbilgi): sayfa numarası ya da toplam sayfa
  if (r.fld === 'page' || r.fld === 'pages') { delete o.text; o.children = [r.fld === 'pages' ? PageNumber.TOTAL_PAGES : PageNumber.CURRENT]; }
  if (r.underline) o.underline = {};
  let font = r.font || null;
  if (r.light) { const base = font || DEFAULT_FONT; if (LIGHT_FONTS.includes(base)) font = `${base} Light`; }
  if (font) o.font = font;
  if (r.size) o.size = Math.round(r.size * 2);
  if (r.color) o.color = hex6(r.color);
  if (r.fill) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: hex6(r.fill) };
  if (r.sup) o.superScript = true;
  else if (r.sub) o.subScript = true;
  return new TextRun(o);
}

// Bir paragrafın run'larını üretir; art arda aynı bağlantıya ait run'lar tek ExternalHyperlink olur
function makeRuns(runs) {
  const { ExternalHyperlink, TextRun } = getDocx();
  const out = [];
  let i = 0;
  while (i < runs.length) {
    const link = guvenliBaglanti(runs[i].link);
    if (!link) { out.push(makeRun(runs[i])); i++; continue; }
    const kids = [];
    while (i < runs.length && guvenliBaglanti(runs[i].link) === link) {
      const r = runs[i];
      // Word'ün köprü görünümü: renk ve altı çizgi açıkça yazılır (biçim yoksa)
      kids.push(makeRun(r.img ? r : { ...r, color: r.color || '#0563C1', underline: true }));
      i++;
    }
    out.push(new ExternalHyperlink({ link, children: kids }));
  }
  return out.length ? out : [new TextRun('')];
}

const pt20 = (pt) => Math.round(Number(pt) * 20);

function makeParagraph(b) {
  const { Paragraph, PageBreak, HeadingLevel, AlignmentType, BorderStyle, LineRuleType } = getDocx();
  if (b.pageBreak) return new Paragraph({ children: [new PageBreak()] });
  if (b.hr) return new Paragraph({ children: [], border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: '444444', space: 1 } } });
  const opts = { children: makeRuns(b.runs || []) };
  if (b.heading === 1) opts.heading = HeadingLevel.HEADING_1;
  else if (b.heading === 2) opts.heading = HeadingLevel.HEADING_2;
  else if (b.heading === 3) opts.heading = HeadingLevel.HEADING_3;
  if (b.align === 'center') opts.alignment = AlignmentType.CENTER;
  else if (b.align === 'right') opts.alignment = AlignmentType.RIGHT;
  else if (b.align === 'justify') opts.alignment = AlignmentType.JUSTIFIED;
  if (b.list === 'bullet') opts.bullet = { level: 0 };
  else if (b.list === 'number') opts.numbering = { reference: 'numaralar', level: 0 };
  // Aralık: yalnızca açıkça belirtilen değerler yazılır (belgenin varsayılanı bozulmaz)
  const sp = {};
  if (b.lineMult > 0) { sp.line = Math.round(b.lineMult * 240); sp.lineRule = LineRuleType.AUTO; }
  else if (b.linePt > 0) { sp.line = pt20(b.linePt); sp.lineRule = b.lineRule === 'exact' ? LineRuleType.EXACT : LineRuleType.AT_LEAST; }
  if (b.before != null) sp.before = pt20(b.before);
  if (b.after != null) sp.after = pt20(b.after);
  if (Object.keys(sp).length) opts.spacing = sp;
  // Girinti (pt). Listelerde numaralamanın kendi girintisi (720 / asılı 360) üzerine eklenir
  const left = Number(b.indLeft) || 0, first = Number(b.indFirst) || 0;
  if (b.list) {
    if (left > 0) opts.indent = { left: 720 + pt20(left), hanging: 360 };
  } else if (left || first) {
    opts.indent = {};
    if (left > 0) opts.indent.left = pt20(left);
    if (first > 0) opts.indent.firstLine = pt20(first);
    else if (first < 0) opts.indent.hanging = pt20(-first);
  }
  return new Paragraph(opts);
}

// Sayfa ölçüsü (twips): { w, h, mt, mr, mb, ml }. Geçersiz değerler A4 dikey / 2,5 cm'ye döner.
const SAYFA_VARSAYILAN = { w: 11906, h: 16838, mt: 1417, mr: 1417, mb: 1417, ml: 1417 };
function sayfaOlcusu(p) {
  const o = { ...SAYFA_VARSAYILAN };
  if (p && typeof p === 'object') {
    const n = (v, lo, hi) => { v = Math.round(Number(v)); return Number.isFinite(v) && v >= lo && v <= hi ? v : null; };
    o.w = n(p.w, 2000, 60000) || o.w;
    o.h = n(p.h, 2000, 60000) || o.h;
    ['mt', 'mr', 'mb', 'ml'].forEach((k) => { const v = n(p[k], 0, 20000); if (v != null) o[k] = v; });
  }
  // Kenar boşlukları sayfayı tüketmesin (en az 1 cm içerik kalsın)
  if (o.ml + o.mr > o.w - 567) { o.ml = SAYFA_VARSAYILAN.ml; o.mr = SAYFA_VARSAYILAN.mr; }
  if (o.mt + o.mb > o.h - 567) { o.mt = SAYFA_VARSAYILAN.mt; o.mb = SAYFA_VARSAYILAN.mb; }
  return o;
}

// Tablo: rows = satır başına yalnızca "köken" hücreler ({ paras, fill, colspan, rowspan, va }); cols = ızgara sütun genişlikleri (twips)
function makeTable(t, icerikTw) {
  const { Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, Paragraph, VerticalMergeType, VerticalAlign, TableLayoutType } = getDocx();
  const side = { style: BorderStyle.SINGLE, size: 4, color: hex6(t.border || '#999999') };
  // Izgara yerleşimi: occ[r][c] = { cell, r0, c0, cs } (hücrenin kapladığı her yuva)
  const occ = t.rows.map(() => []);
  t.rows.forEach((cells, r) => {
    let c = 0;
    cells.forEach((cell) => {
      while (occ[r][c]) c++;
      const cs = Math.max(1, cell.colspan || 1);
      const rs = Math.max(1, Math.min(cell.rowspan || 1, t.rows.length - r));
      const ref = { cell, r0: r, c0: c, cs, rs };
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) occ[r + i][c + j] = ref;
      c += cs;
    });
  });
  const colCount = Math.max(1, ...occ.map((row) => row.length));
  let cols = Array.isArray(t.cols) && t.cols.length === colCount && t.cols.every((w) => w > 0) ? t.cols.map((w) => Math.round(w)) : null;
  if (!cols) cols = Array.from({ length: colCount }, () => Math.max(300, Math.floor(icerikTw / colCount)));
  const span = (c0, cs) => cols.slice(c0, c0 + cs).reduce((a, b) => a + b, 0);
  const rows = t.rows.map((_cells, r) => {
    const children = [];
    for (let c = 0; c < colCount;) {
      const ref = occ[r][c];
      if (!ref) { children.push(new TableCell({ children: [new Paragraph('')], width: { size: cols[c], type: WidthType.DXA } })); c++; continue; }
      const { cell, cs, rs } = ref;
      const o = { width: { size: span(ref.c0, cs), type: WidthType.DXA } };
      if (cs > 1) o.columnSpan = cs;
      if (ref.r0 < r) { // üstteki hücrenin devamı
        o.verticalMerge = VerticalMergeType.CONTINUE;
        o.children = [new Paragraph('')];
      } else {
        o.children = (cell.paras && cell.paras.length ? cell.paras : [{ runs: [] }]).map(makeParagraph);
        if (rs > 1) o.verticalMerge = VerticalMergeType.RESTART;
        if (cell.fill) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: hex6(cell.fill) };
      }
      if (cell.va === 'center') o.verticalAlign = VerticalAlign.CENTER;
      else if (cell.va === 'bottom') o.verticalAlign = VerticalAlign.BOTTOM;
      else if (cell.va === 'top') o.verticalAlign = VerticalAlign.TOP;
      children.push(new TableCell(o));
      c += cs;
    }
    return new TableRow({ children, tableHeader: r === 0 && !!t.header });
  });
  return new Table({
    rows,
    width: { size: cols.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: cols,
    layout: TableLayoutType.FIXED,
    borders: { top: side, bottom: side, left: side, right: side, insideHorizontal: side, insideVertical: side },
  });
}

// opts: { page: { w, h, mt, mr, mb, ml } (twips), header: bloklar | null, footer: bloklar | null }
function buildDocx(blocks, opts = {}) {
  const { Document, Paragraph, LevelFormat, AlignmentType, PageOrientation, Header, Footer } = getDocx();
  const pg = sayfaOlcusu(opts.page);
  const icerikTw = pg.w - pg.ml - pg.mr;
  const children = blocks.map((b) => (b.table ? makeTable(b.table, icerikTw) : makeParagraph(b)));
  const hf = (bl) => {
    const ps = (Array.isArray(bl) ? bl : []).filter((b) => !b.table).map(makeParagraph);
    return ps.length ? ps : null;
  };
  const hdr = hf(opts.header), ftr = hf(opts.footer);
  // docx kütüphanesi yatay yönde width / height'ı çevirerek yazar (w:w = height): her zaman (kısa, uzun) verilir
  const landscape = pg.w > pg.h;
  const properties = {
    page: {
      size: { width: Math.min(pg.w, pg.h), height: Math.max(pg.w, pg.h), orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
      margin: { top: pg.mt, right: pg.mr, bottom: pg.mb, left: pg.ml },
    },
  };
  const section = { properties, children: children.length ? children : [new Paragraph('')] };
  if (hdr) section.headers = { default: new Header({ children: hdr }) };
  if (ftr) section.footers = { default: new Footer({ children: ftr }) };
  return new Document({
    numbering: {
      config: [{
        reference: 'numaralar',
        levels: [{
          level: 0,
          format: LevelFormat.DECIMAL,
          text: '%1.',
          alignment: AlignmentType.START,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      }],
    },
    sections: [section],
  });
}

async function writeWord(filePath, blocks, opts = {}) {
  const doc = buildDocx(blocks, opts);
  const buffer = await getDocx().Packer.toBuffer(doc);
  fs.writeFileSync(filePath, buffer);
}

module.exports = { readExcel, writeExcel, readWord, writeWord, buildDocx, parseNumber, guvenliBaglanti, readImageFile };
