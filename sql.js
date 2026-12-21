// SQL Server erişimi (ana süreç). Sorgular, Windows'ta hazır bulunan .NET System.Data.SqlClient ile
// sql-sorgu.ps1 betiği üzerinden çalıştırılır; böylece Windows kimlik doğrulaması (Integrated Security)
// ek sürücü kurulmadan, Excel'deki gibi oturum açan kullanıcıyla çalışır.

const path = require('path');
const { spawn } = require('child_process');
const { sqlClientString } = require('./veri-baglanti');

// Paketli sürümde betik asar içinde okunamaz (PowerShell ayrı süreç): asarUnpack ile açılmış kopya kullanılır.
const SCRIPT = path.join(__dirname, 'sql-sorgu.ps1').replace('app.asar' + path.sep, 'app.asar.unpacked' + path.sep);

function psExe() {
  if (process.platform === 'win32') return 'powershell.exe';
  return 'pwsh';
}

function unescapeField(s) {
  if (!s) return '';
  if (s.indexOf('\\') < 0) return s;
  return s.replace(/\\(.)/g, (m, ch) => (ch === 't' ? '\t' : ch === 'n' ? '\n' : ch === 'r' ? '\r' : ch === '1' ? '\u0001' : ch));
}

// Tablo adını SELECT için güvenli biçimde köşeli paranteze alır ("dbo"."Tablo" verilmişse olduğu gibi kalır)
function tableSelect(name) {
  const t = String(name || '').trim();
  if (!t) throw new Error('Tablo adı boş');
  if (t.includes('"') || t.includes('[')) return `SELECT * FROM ${t}`;
  const parts = t.split('.').map((p) => `[${p.replace(/]/g, ']]')}]`);
  return `SELECT * FROM ${parts.join('.')}`;
}

function commandText(conn) {
  const cmd = String(conn.command || '').trim();
  if (conn.commandType === 'table') return tableSelect(cmd);
  if (conn.commandType === 'cube') throw new Error('OLAP küp sorguları desteklenmez');
  if (!cmd) throw new Error('SQL komutu boş');
  return cmd;
}

function runScript(req, timeoutMs) {
  return new Promise((resolve) => {
    let child;
    try {
      child = spawn(psExe(), ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', SCRIPT], { windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] });
    } catch (e) {
      resolve({ error: 'PowerShell başlatılamadı: ' + e.message });
      return;
    }
    const outChunks = [], errChunks = [];
    let done = false;
    const finish = (res) => { if (!done) { done = true; clearTimeout(timer); resolve(res); } };
    const timer = setTimeout(() => { try { child.kill(); } catch { /* yok say */ } finish({ error: `Sorgu ${Math.round(timeoutMs / 1000)} saniyede tamamlanmadı` }); }, timeoutMs);
    child.on('error', (e) => finish({ error: 'PowerShell çalıştırılamadı: ' + e.message }));
    child.stdout.on('data', (d) => outChunks.push(d));
    child.stderr.on('data', (d) => errChunks.push(d));
    child.on('close', (code) => {
      const stdout = Buffer.concat(outChunks).toString('utf8');
      const stderr = Buffer.concat(errChunks).toString('utf8').trim();
      if (code !== 0) {
        let msg = stderr || `PowerShell çıkış kodu ${code}`;
        try { const j = JSON.parse(stderr.slice(stderr.indexOf('{'))); if (j && j.error) msg = j.error; } catch { /* düz metin */ }
        finish({ error: msg });
        return;
      }
      finish({ stdout });
    });
    try {
      child.stdin.on('error', () => { /* süreç erken kapandıysa yok say */ });
      child.stdin.end(Buffer.from(JSON.stringify(req), 'utf8').toString('base64'));
    } catch (e) { finish({ error: 'İstek gönderilemedi: ' + e.message }); }
  });
}

function parseRows(stdout) {
  const lines = stdout.split(/\r?\n/);
  if (!lines.length || !lines[0].trim()) throw new Error('Sunucudan yanıt alınamadı');
  const head = JSON.parse(lines[0]);
  let columns = head.columns || [];
  if (!Array.isArray(columns)) columns = [columns];
  const rows = [];
  let trailer = { rows: 0, truncated: false };
  for (let i = 1; i < lines.length; i++) {
    const ln = lines[i];
    if (ln.charCodeAt(0) === 1) { try { trailer = JSON.parse(ln.slice(5)); } catch { /* yok say */ } break; }
    if (i === lines.length - 1 && ln === '') break;
    rows.push(ln.split('\t').map(unescapeField));
  }
  return { columns: columns.map((c) => ({ name: String(c.name ?? ''), type: String(c.type ?? '') })), rows, truncated: !!trailer.truncated };
}

// conn: { server, database, auth, user, password, encrypt, command, commandType }
async function runQuery(conn, opts = {}) {
  if (!conn || !conn.server) return { error: 'Sunucu adı boş' };
  let command;
  try { command = commandText(conn); } catch (e) { return { error: e.message }; }
  const timeout = Number(opts.timeout) > 0 ? Number(opts.timeout) : 120;
  const req = { mode: 'query', connectionString: sqlClientString(conn, conn.password), command, timeout, maxRows: Number(opts.maxRows) || 0 };
  const res = await runScript(req, (timeout + 30) * 1000);
  if (res.error) return res;
  try { return parseRows(res.stdout); } catch (e) { return { error: 'Yanıt ayrıştırılamadı: ' + e.message }; }
}

async function testConnection(conn) {
  if (!conn || !conn.server) return { error: 'Sunucu adı boş' };
  const res = await runScript({ mode: 'test', connectionString: sqlClientString(conn, conn.password) }, 45 * 1000);
  if (res.error) return res;
  try { return JSON.parse(res.stdout.trim().split(/\r?\n/)[0]); } catch (e) { return { error: 'Yanıt ayrıştırılamadı: ' + e.message }; }
}

async function listTables(conn) {
  if (!conn || !conn.server) return { error: 'Sunucu adı boş' };
  const res = await runScript({ mode: 'tables', connectionString: sqlClientString(conn, conn.password), timeout: 60 }, 90 * 1000);
  if (res.error) return res;
  try {
    const { rows } = parseRows(res.stdout);
    return { tables: rows.map((r) => ({ schema: r[0], name: r[1], type: r[2] === 'VIEW' ? 'view' : 'table' })) };
  } catch (e) { return { error: 'Yanıt ayrıştırılamadı: ' + e.message }; }
}

module.exports = { runQuery, testConnection, listTables, tableSelect, parseRows, unescapeField };
