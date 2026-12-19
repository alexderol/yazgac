// Excel dış veri bağlantıları (SQL Server): xl/connections.xml, xl/queryTables/*, xl/tables/*
// ve Power Query (DataMashup) parçalarını okur; kaydederken ExcelJS'in ürettiği dosyaya
// bağlantı ve sorgu tablosu parçalarını yeniden ekler.
//
// Model
//   connection: { id, name, description, server, database, auth: 'windows'|'sql', user, password,
//                 savePassword, encrypt, command, commandType: 'sql'|'table'|'default'|'cube',
//                 refreshOnLoad, supported, reason, mashup: { query, code } | null, provider }
//   query (sayfa içinde): { id, name, connectionId, ref: {r1,c1,r2,c2} | null, headers, kind: 'table'|'range',
//                 tableName, lastRefresh }

const fs = require('fs');
const path = require('path');
// jszip yalnızca dosya okurken/yazarken gerekir; ilk kullanımda yüklenir
let _jszip = null;
const JSZip = { loadAsync: (...a) => (_jszip || (_jszip = require('jszip'))).loadAsync(...a) };

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_CONNECTIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections';
const REL_QUERYTABLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable';
const CT_CONNECTIONS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml';
const CT_QUERYTABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml';

// ---------- Küçük XML yardımcıları (Excel'in ürettiği düzenli XML için yeterli) ----------

function decodeEntities(s) {
  return String(s).replace(/&(amp|lt|gt|quot|apos|#x[0-9a-fA-F]+|#\d+);/g, (m, e) => {
    if (e === 'amp') return '&';
    if (e === 'lt') return '<';
    if (e === 'gt') return '>';
    if (e === 'quot') return '"';
    if (e === 'apos') return "'";
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return m;
  });
}

function escapeXml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[ch]))
    // öznitelik içindeki satır sonları (XML ayrıştırıcılar düz satır sonunu boşluğa çevirir)
    .replace(/\n/g, '&#10;').replace(/\r/g, '&#13;').replace(/\t/g, '&#9;')
    // XML 1.0'da izin verilmeyen denetim karakterleri
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

function parseAttrs(s) {
  const out = {};
  const re = /([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(s))) out[m[1].replace(/^\w+:/, '')] = decodeEntities(m[2] !== undefined ? m[2] : m[3]);
  return out;
}

// <name ...>...</name> veya <name .../> öğeleri (ön ek olabilir: x:name). İç içe aynı ad beklenmez.
function elements(xml, name) {
  const out = [];
  if (!xml) return out;
  const open = new RegExp(`<(?:[\\w-]+:)?${name}(?=[\\s/>])([^>]*)>`, 'g');
  let m;
  while ((m = open.exec(xml))) {
    const head = m[1];
    if (/\/\s*$/.test(head)) { out.push({ attrs: parseAttrs(head.replace(/\/\s*$/, '')), inner: '' }); continue; }
    const close = new RegExp(`</(?:[\\w-]+:)?${name}\\s*>`, 'g');
    close.lastIndex = open.lastIndex;
    const cm = close.exec(xml);
    const inner = cm ? xml.slice(open.lastIndex, cm.index) : '';
    out.push({ attrs: parseAttrs(head), inner });
    if (cm) open.lastIndex = close.lastIndex;
  }
  return out;
}

function resolvePart(baseDir, target) {
  if (!target) return null;
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir ? baseDir.split('/') : []).filter(Boolean);
  target.split('/').forEach((seg) => {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  });
  return parts.join('/');
}

function relsOf(xml) {
  return elements(xml, 'Relationship').map((e) => ({ id: e.attrs.Id, type: e.attrs.Type || '', target: e.attrs.Target || '', mode: e.attrs.TargetMode }));
}

// ---------- Hücre aralığı ----------

function colIndex(name) {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
function colName(c) {
  let s = '';
  c += 1;
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}
function parseRef(ref) {
  if (!ref) return null;
  let s = String(ref).trim();
  const bang = s.lastIndexOf('!');
  if (bang >= 0) s = s.slice(bang + 1);
  s = s.replace(/\$/g, '');
  const m = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(s);
  if (!m) return null;
  const r1 = Number(m[2]) - 1, c1 = colIndex(m[1]);
  const r2 = m[4] ? Number(m[4]) - 1 : r1, c2 = m[3] ? colIndex(m[3]) : c1;
  return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
}
function refText(g) {
  if (!g) return '';
  const a = `${colName(g.c1)}${g.r1 + 1}`;
  const b = `${colName(g.c2)}${g.r2 + 1}`;
  return a === b ? a : `${a}:${b}`;
}

// ---------- Bağlantı dizesi ----------

// "A=1;B=2" => { a: '1', b: '2' } (ODBC'de {…} ve OLEDB'de "…" tırnaklı değerler desteklenir)
function parseConnString(str) {
  const out = {};
  let s = String(str || '');
  const re = /\s*([^=;]+?)\s*=\s*(?:\{([^}]*)\}|"([^"]*)"|'([^']*)'|([^;]*))\s*(?:;|$)/g;
  let m;
  while (s && (m = re.exec(s))) {
    if (m.index === re.lastIndex) re.lastIndex++;
    const key = m[1].trim().toLowerCase();
    if (!key) continue;
    out[key] = (m[2] ?? m[3] ?? m[4] ?? m[5] ?? '').trim();
  }
  return out;
}

const TRUE_WORDS = ['true', 'yes', 'sspi', '1'];
function isTrue(v) { return v !== undefined && TRUE_WORDS.includes(String(v).trim().toLowerCase()); }

// Ham bağlantı dizesinden (OLEDB / ODBC / SqlClient) modele
function connectionFromString(raw) {
  const kv = parseConnString(raw);
  const pick = (...keys) => { for (const k of keys) if (kv[k] !== undefined && kv[k] !== '') return kv[k]; return ''; };
  const provider = pick('provider');
  const driver = pick('driver');
  const server = pick('data source', 'server', 'address', 'addr', 'network address');
  const database = pick('initial catalog', 'database');
  const windows = isTrue(pick('integrated security')) || isTrue(pick('trusted_connection'));
  const user = pick('user id', 'uid', 'user');
  const password = pick('password', 'pwd');
  const encrypt = isTrue(pick('use encryption for data', 'encrypt'));
  const dsn = pick('dsn');
  return { provider, driver, server, database, auth: windows ? 'windows' : 'sql', user, password, encrypt, dsn };
}

// System.Data.SqlClient için bağlantı dizesi (PowerShell betiğine gider)
function sqlClientString(c, password) {
  const q = (v) => `"${String(v).replace(/"/g, '""')}"`;
  const parts = [`Data Source=${q(c.server)}`];
  if (c.database) parts.push(`Initial Catalog=${q(c.database)}`);
  if (c.auth === 'windows') parts.push('Integrated Security=SSPI');
  else { parts.push(`User ID=${q(c.user || '')}`); parts.push(`Password=${q(password ?? c.password ?? '')}`); }
  if (c.encrypt) { parts.push('Encrypt=True'); parts.push('TrustServerCertificate=True'); }
  parts.push('Connect Timeout=20', 'Application Name=Yazgac', 'Persist Security Info=False');
  return parts.join(';');
}

// Excel'in connections.xml'ine yazılacak OLEDB dizesi
function oledbString(c) {
  const parts = ['Provider=SQLOLEDB.1'];
  if (c.auth === 'windows') parts.push('Integrated Security=SSPI');
  else {
    parts.push(`User ID=${c.user || ''}`);
    if (c.savePassword && c.password) parts.push(`Password=${c.password}`);
  }
  parts.push('Persist Security Info=True');
  if (c.database) parts.push(`Initial Catalog=${c.database}`);
  parts.push(`Data Source=${c.server || ''}`);
  parts.push('Use Procedure for Prepare=1', 'Auto Translate=True', 'Packet Size=4096');
  parts.push(`Use Encryption for Data=${c.encrypt ? 'True' : 'False'}`, 'Tag with column collation when possible=False');
  return parts.join(';');
}

const CMD_TYPES = { 1: 'cube', 2: 'sql', 3: 'table', 4: 'default', 5: 'list' };
const CMD_CODES = { cube: 1, sql: 2, table: 3, default: 4, list: 5 };

// ---------- Power Query (DataMashup) ----------

function decodeMString(s) {
  return s.replace(/""/g, '"').replace(/#\((lf|cr|tab|[0-9A-Fa-f]{4,8})\)/g, (m, code) => {
    if (code === 'lf') return '\n';
    if (code === 'cr') return '\r';
    if (code === 'tab') return '\t';
    return String.fromCodePoint(parseInt(code, 16));
  });
}

// Section1.m içinden "shared Ad = …;" gövdesi
function mQueryBody(code, queryName) {
  if (!code) return null;
  const esc = queryName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`shared\\s+(?:#"${esc}"|${esc})\\s*=\\s*([\\s\\S]*?);\\s*(?=shared\\s|$)`, 'i');
  const m = re.exec(code);
  return m ? m[1].trim() : null;
}

// M kodundan sunucu / veritabanı / SQL ya da tablo adı çıkarmayı dener
function sqlFromM(body) {
  if (!body) return null;
  const out = { server: '', database: '', command: '', commandType: null };
  const str = '"((?:[^"]|"")*)"';
  let m = new RegExp(`Sql\\.Database\\s*\\(\\s*${str}\\s*,\\s*${str}`, 'i').exec(body);
  if (m) { out.server = decodeMString(m[1]); out.database = decodeMString(m[2]); }
  else {
    m = new RegExp(`Sql\\.Databases?\\s*\\(\\s*${str}`, 'i').exec(body);
    if (m) out.server = decodeMString(m[1]);
    const db = new RegExp(`\\{\\s*\\[\\s*Name\\s*=\\s*${str}\\s*\\]\\s*\\}\\s*\\[Data\\]`, 'i').exec(body);
    if (db) out.database = decodeMString(db[1]);
  }
  if (!out.server) return null;
  const q = new RegExp(`Query\\s*=\\s*${str}`, 'i').exec(body);
  if (q) { out.command = decodeMString(q[1]); out.commandType = 'sql'; return out; }
  const t = new RegExp(`\\[\\s*Schema\\s*=\\s*${str}\\s*,\\s*Item\\s*=\\s*${str}\\s*\\]`, 'i').exec(body);
  if (t) { out.command = `"${decodeMString(t[1])}"."${decodeMString(t[2])}"`; out.commandType = 'table'; return out; }
  return out; // sunucu var, komut yok
}

async function readMashupCode(zip) {
  const names = Object.keys(zip.files).filter((n) => /^customXml\/item\d+\.xml$/i.test(n));
  for (const n of names) {
    const xml = await zip.file(n).async('string');
    const m = /<DataMashup[^>]*>([\s\S]*?)<\/DataMashup>/i.exec(xml);
    if (!m) continue;
    try {
      const buf = Buffer.from(m[1].trim(), 'base64');
      const len = buf.readInt32LE(4);
      const pkg = await JSZip.loadAsync(buf.subarray(8, 8 + len));
      const file = Object.keys(pkg.files).find((f) => /Section1\.m$/i.test(f));
      if (file) return (await pkg.file(file).async('string')).replace(/^﻿/, '');
    } catch { /* bozuk paket: yok say */ }
  }
  return null;
}

// ---------- Okuma ----------

async function readWorkbookQueries(filePath, sheetNames) {
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  const text = async (p) => { const f = p && zip.file(p); return f ? f.async('string') : null; };

  const wbRels = relsOf(await text('xl/_rels/workbook.xml.rels'));
  const connRel = wbRels.find((r) => r.type === REL_CONNECTIONS);
  const connXml = await text(resolvePart('xl', connRel ? connRel.target : 'connections.xml'));
  const connections = [];
  if (connXml) {
    const mashupCode = /Microsoft\.Mashup/i.test(connXml) ? await readMashupCode(zip) : null;
    for (const el of elements(connXml, 'connection')) {
      const a = el.attrs;
      const db = elements(el.inner, 'dbPr')[0];
      const c = {
        id: Number(a.id), name: a.name || `Bağlantı ${a.id}`, description: a.description || '',
        server: '', database: '', auth: 'windows', user: '', password: '', savePassword: a.savePassword === '1',
        encrypt: false, command: '', commandType: 'sql', refreshOnLoad: a.refreshOnLoad === '1',
        supported: false, reason: '', mashup: null, provider: '', rawConnection: '', fileType: Number(a.type) || 0,
      };
      if (!db) { c.reason = 'Veritabanı bağlantısı değil (metin / web / OLAP)'; connections.push(c); continue; }
      const raw = db.attrs.connection || '';
      c.rawConnection = raw;
      const parsed = connectionFromString(raw);
      c.provider = parsed.provider || parsed.driver;
      c.command = db.attrs.command || '';
      c.commandType = CMD_TYPES[db.attrs.commandType] || 'default';
      if (/Microsoft\.Mashup/i.test(parsed.provider)) {
        const kv = parseConnString(raw);
        const qName = kv.location || (/\[([^\]]+)\]/.exec(c.command) || [])[1] || c.name.replace(/^Query - /i, '').replace(/^Sorgu - /i, '');
        const body = mQueryBody(mashupCode, qName);
        const info = sqlFromM(body);
        c.mashup = { query: qName, code: body || mashupCode || '' };
        if (info && info.server) {
          c.server = info.server; c.database = info.database;
          if (info.commandType) { c.command = info.command; c.commandType = info.commandType; c.supported = true; }
          else { c.command = ''; c.reason = 'Power Query sorgusundan SQL çıkarılamadı; komutu elle girin'; }
        } else {
          c.command = '';
          c.reason = body ? 'Power Query kaynağı SQL Server değil ya da tanınamadı' : 'Power Query tanımı okunamadı';
        }
      } else {
        c.server = parsed.server; c.database = parsed.database; c.auth = parsed.auth; c.user = parsed.user;
        c.password = parsed.password; c.encrypt = parsed.encrypt;
        if (c.password) c.savePassword = true;
        if (parsed.dsn && !c.server) c.reason = `ODBC veri kaynağı adı (DSN=${parsed.dsn}) çözülemedi; sunucuyu elle girin`;
        else if (!c.server) c.reason = 'Bağlantı dizesinde sunucu adı yok';
        else if (c.commandType === 'cube') c.reason = 'OLAP küp sorguları desteklenmez';
        else c.supported = true;
      }
      connections.push(c);
    }
  }

  // Sayfalar
  const wbXml = await text('xl/workbook.xml');
  const sheetEls = elements(wbXml, 'sheet');
  const definedNames = elements(wbXml, 'definedName').filter((d) => /^ExternalData_\d+$/i.test(d.attrs.name || ''));
  const queriesBySheet = {};
  let qid = 1;
  for (let i = 0; i < sheetEls.length; i++) {
    const s = sheetEls[i];
    const rel = wbRels.find((r) => r.id === s.attrs.id);
    if (!rel) continue;
    const sheetPath = resolvePart('xl', rel.target);
    const dir = path.posix.dirname(sheetPath);
    const relsXml = await text(`${dir}/_rels/${path.posix.basename(sheetPath)}.rels`);
    if (!relsXml) continue;
    const rels = relsOf(relsXml);
    const list = [];
    const usedConn = new Set();
    for (const r of rels.filter((x) => /\/table$/.test(x.type))) {
      const txml = await text(resolvePart(dir, r.target));
      const t = elements(txml, 'table')[0];
      if (!t || t.attrs.tableType !== 'queryTable') continue;
      const connId = Number(t.attrs.connectionId);
      usedConn.add(connId);
      list.push({
        id: qid++, name: t.attrs.displayName || t.attrs.name || `Sorgu ${qid}`, connectionId: connId,
        ref: parseRef(t.attrs.ref), headers: t.attrs.headerRowCount !== '0', kind: 'table',
        tableName: t.attrs.displayName || t.attrs.name || '', lastRefresh: null,
      });
    }
    const myNames = definedNames.filter((d) => Number(d.attrs.localSheetId) === i)
      .sort((a, b) => Number(a.attrs.name.split('_')[1]) - Number(b.attrs.name.split('_')[1]));
    let nameIdx = 0;
    for (const r of rels.filter((x) => x.type === REL_QUERYTABLE)) {
      const qxml = await text(resolvePart(dir, r.target));
      const qt = elements(qxml, 'queryTable')[0];
      if (!qt) continue;
      const connId = Number(qt.attrs.connectionId);
      if (usedConn.has(connId)) continue; // tablo tabanlı; yukarıda alındı
      const dn = myNames[nameIdx++];
      list.push({
        id: qid++, name: qt.attrs.name || `Sorgu ${qid}`, connectionId: connId,
        ref: dn ? parseRef(dn.inner) : null, headers: qt.attrs.headers !== '0', kind: 'range',
        tableName: '', lastRefresh: null,
      });
    }
    if (list.length) queriesBySheet[s.attrs.name] = list;
  }
  // Sayfa adı eşlemesi: ExcelJS'in verdiği adlarla aynı
  const result = { connections, queriesBySheet };
  if (sheetNames) result.queriesBySheet = Object.fromEntries(Object.entries(queriesBySheet).filter(([n]) => sheetNames.includes(n)));
  return result;
}

// ---------- Yazma ----------

function connectionsXml(connections) {
  const items = connections.map((c) => {
    const attrs = [`id="${c.id}"`, `name="${escapeXml(c.name)}"`];
    if (c.description) attrs.push(`description="${escapeXml(c.description)}"`);
    attrs.push('type="5"', 'refreshedVersion="6"', 'background="1"', 'saveData="1"');
    if (c.refreshOnLoad) attrs.push('refreshOnLoad="1"');
    if (c.auth !== 'windows' && c.savePassword && c.password) attrs.push('savePassword="1"');
    const cmdType = CMD_CODES[c.commandType] || 4;
    const connStr = c.supported === false && c.rawConnection && !c.server ? c.rawConnection : oledbString(c);
    return `<connection ${attrs.join(' ')}><dbPr connection="${escapeXml(connStr)}" command="${escapeXml(c.command || '')}" commandType="${cmdType}"/></connection>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="${NS_MAIN}">${items.join('')}</connections>`;
}

function queryTableXml(q, columns) {
  const fields = columns.map((name, i) => `<queryTableField id="${i + 1}" name="${escapeXml(name)}" tableColumnId="${i + 1}"/>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<queryTable xmlns="${NS_MAIN}" name="${escapeXml(q.name)}" connectionId="${q.connectionId}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0"${q.headers ? '' : ' headers="0"'}><queryTableRefresh nextId="${columns.length + 1}"><queryTableFields count="${columns.length}">${fields}</queryTableFields></queryTableRefresh></queryTable>`;
}

function addOverride(ct, partName, contentType) {
  if (ct.includes(`PartName="${partName}"`)) return ct;
  return ct.replace(/<\/Types>\s*$/, `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`);
}

function addRel(relsXml, type, target) {
  const existing = relsOf(relsXml);
  let n = existing.length + 1;
  while (existing.some((r) => r.id === `rId${n}`)) n++;
  const id = `rId${n}`;
  const tag = `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
  return { xml: relsXml.replace(/<\/Relationships>\s*$/, `${tag}</Relationships>`), id };
}

// ExcelJS'in yazdığı .xlsx dosyasına bağlantı ve sorgu tablosu parçalarını ekler.
// tableMap: { [sheetName]: [{ tableName, query, columns }] }
async function injectQueries(filePath, connections, tableMap) {
  const used = connections.filter((c) => c && c.id);
  const hasTables = Object.values(tableMap || {}).some((l) => l && l.length);
  if (!used.length && !hasTables) return;
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  const text = async (p) => { const f = zip.file(p); return f ? f.async('string') : null; };

  let ct = await text('[Content_Types].xml');
  let wbRels = await text('xl/_rels/workbook.xml.rels');
  if (used.length) {
    zip.file('xl/connections.xml', connectionsXml(used));
    ct = addOverride(ct, '/xl/connections.xml', CT_CONNECTIONS);
    if (!relsOf(wbRels).some((r) => r.type === REL_CONNECTIONS)) wbRels = addRel(wbRels, REL_CONNECTIONS, 'connections.xml').xml;
    zip.file('xl/_rels/workbook.xml.rels', wbRels);
  }

  if (hasTables) {
    const wbXml = await text('xl/workbook.xml');
    const rels = relsOf(wbRels);
    const sheetPathByName = {};
    elements(wbXml, 'sheet').forEach((s) => {
      const r = rels.find((x) => x.id === s.attrs.id);
      if (r) sheetPathByName[s.attrs.name] = resolvePart('xl', r.target);
    });
    let qtNo = 1;
    while (zip.file(`xl/queryTables/queryTable${qtNo}.xml`)) qtNo++;
    for (const [sheetName, entries] of Object.entries(tableMap)) {
      const sheetPath = sheetPathByName[sheetName];
      if (!sheetPath || !entries.length) continue;
      const dir = path.posix.dirname(sheetPath);
      const relsPath = `${dir}/_rels/${path.posix.basename(sheetPath)}.rels`;
      let sheetRels = await text(relsPath);
      if (!sheetRels) continue;
      const tableParts = relsOf(sheetRels).filter((r) => /\/table$/.test(r.type)).map((r) => resolvePart(dir, r.target));
      for (const entry of entries) {
        let tablePath = null;
        let txml = null;
        for (const p of tableParts) {
          const x = await text(p);
          const t = x && elements(x, 'table')[0];
          if (t && t.attrs.name === entry.tableName) { tablePath = p; txml = x; break; }
        }
        if (!tablePath) continue;
        // <table …> öğesine sorgu tablosu öznitelikleri
        txml = txml.replace(/<table\b([^>]*)>/, (m, a) => {
          let attrs = a.replace(/\s(tableType|connectionId)="[^"]*"/g, '');
          attrs += ` tableType="queryTable" connectionId="${entry.query.connectionId}"`;
          return `<table${attrs}>`;
        });
        let colNo = 0;
        txml = txml.replace(/<tableColumn\b([^>]*?)(\/?)>/g, (m, a, slash) => {
          colNo++;
          let attrs = a.replace(/\s(queryTableFieldId|uniqueName)="[^"]*"/g, '');
          return `<tableColumn${attrs} uniqueName="${colNo}" queryTableFieldId="${colNo}"${slash}>`;
        });
        if (!entry.query.headers) txml = txml.replace(/<autoFilter\b[^>]*\/>/, '');
        zip.file(tablePath, txml);
        // queryTable parçası + sayfa ilişkisi
        const qtPath = `xl/queryTables/queryTable${qtNo++}.xml`;
        zip.file(qtPath, queryTableXml(entry.query, entry.columns));
        ct = addOverride(ct, `/${qtPath}`, CT_QUERYTABLE);
        const relTarget = path.posix.relative(dir, qtPath);
        sheetRels = addRel(sheetRels, REL_QUERYTABLE, relTarget).xml;
      }
      zip.file(relsPath, sheetRels);
    }
  }
  zip.file('[Content_Types].xml', ct);
  const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  fs.writeFileSync(filePath, out);
}

// Tablo sütun adları: boş / yinelenen adlar düzeltilir
function uniqueColumnNames(names) {
  const seen = new Set();
  return names.map((n, i) => {
    let base = String(n ?? '').trim() || `Sütun${i + 1}`;
    let out = base, k = 2;
    while (seen.has(out.toLowerCase())) out = `${base}${k++}`;
    seen.add(out.toLowerCase());
    return out;
  });
}

function safeTableName(name, taken) {
  let s = String(name || 'Sorgu').replace(/[^\p{L}\p{N}_]/gu, '_');
  if (!/^[\p{L}_]/u.test(s)) s = `_${s}`;
  if (/^[A-Za-z]{1,3}\d+$/.test(s)) s = `_${s}`; // hücre adresine benzemesin
  s = s.slice(0, 200);
  let out = s, k = 2;
  while (taken.has(out.toLowerCase())) out = `${s}_${k++}`;
  taken.add(out.toLowerCase());
  return out;
}

module.exports = {
  readWorkbookQueries, injectQueries, uniqueColumnNames, safeTableName,
  sqlClientString, oledbString, connectionFromString, parseConnString, parseRef, refText, colName,
  sqlFromM, mQueryBody, decodeMString, elements, parseAttrs,
};
