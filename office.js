const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');          // .xls ve .csv için
const ExcelJS = require('exceljs');    // .xlsx için (hücre biçimleri destekli)
const mammoth = require('mammoth');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, LevelFormat,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
} = require('docx');

const veri = require('./veri-baglanti'); // SQL Server bağlantıları / sorgu tabloları

let JSZip = null;
try { JSZip = require('jszip'); } catch { /* yoksa mammoth ile devam */ }

const LIGHT_FONTS = ['Calibri', 'Segoe UI'];
const DEFAULT_FONT = 'Calibri', DEFAULT_SIZE = 11;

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

function dateText(d) {
  return `${String(d.getDate()).padStart(2, '0')}.${String(d.getMonth() + 1).padStart(2, '0')}.${d.getFullYear()}`;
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

function cellText(cell) {
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (cell.type === ExcelJS.ValueType.Formula || (typeof v === 'object' && (v.formula || v.sharedFormula))) {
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
  const b = cell.border;
  if (b && ['top', 'left', 'bottom', 'right'].some((k) => b[k] && b[k].style)) out.border = true;
  return Object.keys(out).length ? out : null;
}

async function readXlsx(filePath) {
  const wb = new ExcelJS.Workbook();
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
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      const r = rn - 1;
      while (data.length <= r) data.push([]);
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        const c = cn - 1;
        while (data[r].length < c) data[r].push('');
        data[r][c] = cellText(cell);
        const f = cellFormat(cell);
        if (f) fmt[`${r},${c}`] = f;
      });
    });
    // Birleştirilmiş hücreler: yalnızca sol üst değeri korunur (SheetJS ile aynı davranış)
    const colWidths = {};
    ws.columns.forEach((col, i) => {
      if (col && col.width && !col.hidden) colWidths[i] = Math.round(col.width * 7 + 5);
    });
    const rowHeights = {};
    ws.eachRow({ includeEmpty: true }, (row, rn) => {
      if (row.height && !row.hidden) rowHeights[rn - 1] = Math.round(row.height * 96 / 72);
    });
    let validations = [];
    try { validations = readValidations(ws); } catch (e) { console.warn('Veri doğrulama okunamadı:', e.message); }
    sheets.push({ name: ws.name, data, colWidths, rowHeights, fmt, queries: [], validations });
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
    return { name, data, colWidths, rowHeights, fmt: {}, queries: [], validations: [] };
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
  const wb = new ExcelJS.Workbook();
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
        const n = parseNumber(s);
        cell.value = n !== null ? n : s;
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
      if (f.align) cell.alignment = { horizontal: f.align, vertical: 'bottom' };
      if (f.border) {
        const side = { style: 'thin', color: { argb: 'FF8A9099' } };
        cell.border = { top: side, left: side, bottom: side, right: side };
      }
    });
    (sheet.validations || []).forEach((v) => {
      if (!v || !v.ref) return;
      const dv = validationToExcel(v, safeName);
      if (dv) ws.dataValidations.add(veri.refText(v.ref), dv);
    });
    Object.entries(sheet.colWidths || {}).forEach(([i, px]) => { if (px > 0) ws.getColumn(Number(i) + 1).width = Math.max(1, Math.round(((px - 5) / 7) * 100) / 100); });
    Object.entries(sheet.rowHeights || {}).forEach(([i, px]) => { if (px > 0) ws.getRow(Number(i) + 1).height = Math.round((px * 72 / 96) * 100) / 100; });
  });
  await wb.xlsx.writeFile(filePath);
  if (connections.length) await veri.injectQueries(filePath, connections, tableMap);
}

function writeLegacy(filePath, sheets, bookType) {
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

// Ham XML'i (renk, yazı tipi, tablo dolguları için) ve mammoth HTML'ini (yedek) birlikte döndürür
async function readWord(filePath) {
  const out = { xml: null, numbering: null, html: '' };
  if (JSZip) {
    try {
      const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
      const doc = zip.file('word/document.xml');
      if (doc) out.xml = await doc.async('string');
      const num = zip.file('word/numbering.xml');
      if (num) out.numbering = await num.async('string');
    } catch { out.xml = null; }
  }
  try {
    const result = await mammoth.convertToHtml({ path: filePath }, { styleMap: ['u => u', 'strike => s'] });
    out.html = result.value;
  } catch (e) {
    if (!out.xml) throw e;
  }
  return out;
}

function makeRun(r) {
  const o = { text: r.text || '', bold: !!r.bold, italics: !!r.italic, strike: !!r.strike };
  if (r.underline) o.underline = {};
  let font = r.font || null;
  if (r.light) { const base = font || DEFAULT_FONT; if (LIGHT_FONTS.includes(base)) font = `${base} Light`; }
  if (font) o.font = font;
  if (r.size) o.size = Math.round(r.size * 2);
  if (r.color) o.color = hex6(r.color);
  if (r.fill) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: hex6(r.fill) };
  return new TextRun(o);
}

function makeParagraph(b) {
  const runs = (b.runs || []).map(makeRun);
  const opts = { children: runs.length ? runs : [new TextRun('')] };
  if (b.heading === 1) opts.heading = HeadingLevel.HEADING_1;
  else if (b.heading === 2) opts.heading = HeadingLevel.HEADING_2;
  else if (b.heading === 3) opts.heading = HeadingLevel.HEADING_3;
  if (b.align === 'center') opts.alignment = AlignmentType.CENTER;
  else if (b.align === 'right') opts.alignment = AlignmentType.RIGHT;
  else if (b.align === 'justify') opts.alignment = AlignmentType.JUSTIFIED;
  if (b.list === 'bullet') opts.bullet = { level: 0 };
  else if (b.list === 'number') opts.numbering = { reference: 'numaralar', level: 0 };
  return new Paragraph(opts);
}

function makeTable(t) {
  const side = { style: BorderStyle.SINGLE, size: 4, color: hex6(t.border || '#999999') };
  const colCount = Math.max(...t.rows.map((cells) => cells.reduce((n, c) => n + (c.colspan || 1), 0)));
  const rows = t.rows.map((cells, ri) => {
    const children = cells.map((cell) => {
      const o = {
        children: (cell.paras && cell.paras.length ? cell.paras : [{ runs: [] }]).map(makeParagraph),
      };
      if (cell.fill) o.shading = { type: ShadingType.CLEAR, color: 'auto', fill: hex6(cell.fill) };
      if (cell.colspan > 1) o.columnSpan = cell.colspan;
      return new TableCell(o);
    });
    // Eksik hücreleri boşla tamamla (satırlar eşit uzunlukta olsun)
    const have = cells.reduce((n, c) => n + (c.colspan || 1), 0);
    for (let i = have; i < colCount; i++) children.push(new TableCell({ children: [new Paragraph('')] }));
    return new TableRow({ children, tableHeader: ri === 0 && !!t.header });
  });
  return new Table({
    rows,
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: { top: side, bottom: side, left: side, right: side, insideHorizontal: side, insideVertical: side },
  });
}

function buildDocx(blocks) {
  const children = blocks.map((b) => (b.table ? makeTable(b.table) : makeParagraph(b)));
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
    sections: [{ children: children.length ? children : [new Paragraph('')] }],
  });
}

async function writeWord(filePath, blocks) {
  const doc = buildDocx(blocks);
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(filePath, buffer);
}

module.exports = { readExcel, writeExcel, readWord, writeWord, buildDocx, parseNumber };
