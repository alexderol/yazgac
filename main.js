const { app, BrowserWindow, ipcMain, dialog, Menu, utilityProcess, shell, session } = require('electron');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');

// Ağır modüller (xlsx, exceljs, mammoth, docx...) ilk kullanımda yüklenir; pencere hemen açılır.
let _office = null, _sql = null;
const office = () => _office || (_office = require('./office'));
const sql = () => _sql || (_sql = require('./sql'));

const WORD_EXT = ['.docx'];
const EXCEL_EXT = ['.xlsx', '.xls', '.csv', '.xlsm'];
const ISITMA_GECIKMESI = 2000;
const OPENABLE_EXT = [...WORD_EXT, ...EXCEL_EXT];

// Tek örnek: dosyaya çift tıklanınca yeni bir süreç yerine çalışan uygulamada yeni pencere açılır.
const tekOrnek = app.requestSingleInstanceLock();
if (!tekOrnek) app.quit();

// Komut satırındaki dosya yollarını ayıkla (electron.exe, uygulama klasörü ve --seçenekler atlanır).
function dosyaArgumanlari(argv, cwd) {
  const out = [];
  for (const a of argv.slice(1)) {
    if (!a || a.startsWith('-')) continue;
    const p = path.resolve(cwd || process.cwd(), a);
    if (p === __dirname || p === app.getAppPath()) continue;
    if (!OPENABLE_EXT.includes(path.extname(p).toLowerCase())) continue;
    try { if (fs.statSync(p).isFile()) out.push(p); } catch (_) { /* yok sayılır */ }
  }
  return out;
}

async function belgeOku(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  try {
    if (WORD_EXT.includes(ext)) {
      const doc = await office().readWord(filePath);
      return { type: 'word', path: filePath, html: doc.html, xml: doc.xml, numbering: doc.numbering, images: doc.images, links: doc.links, parts: doc.parts };
    }
    if (EXCEL_EXT.includes(ext)) {
      const { sheets, connections } = await office().readExcel(filePath);
      return { type: 'excel', path: filePath, sheets, connections };
    }
    return { error: 'Desteklenmeyen dosya türü: ' + ext };
  } catch (e) {
    return { error: 'Dosya açılamadı: ' + e.message };
  }
}

function pencere(evt) {
  return BrowserWindow.fromWebContents(evt.sender);
}

function createWindow(filePath) {
  const win = new BrowserWindow({
    width: 1200,
    height: 800,
    title: 'Yazgaç',
    backgroundColor: '#ffffff', // başlangıç ekranının zeminiyle aynı: yüklenirken renk sıçraması olmasın
    icon: path.join(__dirname, 'build', 'icon.ico'),
    autoHideMenuBar: true, // yerel menü Alt ile görünür; sayfa içi şerit asıl menüdür (kısayollar menü gizliyken de çalışır)
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  win.oturumId = crypto.randomUUID(); // otomatik kurtarma dosyasının adı (pencere oturumu başına)
  // Sağ tık: bilgi sayfaya gönderilir; sayfa kendi menüsünü (tablo hücresi) gösterecekse yazım önerilerini ona ekler,
  // göstermeyecekse 'native-context' ile yerel menüyü ister (sayfanın preventDefault ettiği yerlerde bu olay hiç gelmez).
  win.webContents.on('context-menu', (_e, params) => {
    if (win.isDestroyed()) return;
    win.webContents.send('context-info', {
      isEditable: !!params.isEditable, misspelledWord: params.misspelledWord || '', dictionarySuggestions: (params.dictionarySuggestions || []).slice(0, 8),
      selectionText: params.selectionText ? 'x' : '', editFlags: params.editFlags || {},
    });
  });
  win.on('closed', () => { kurtarmaSil(win.oturumId); });

  // Dosya argümanıyla açıldıysa okumayı arayüz yüklenmesiyle paralel başlat; ikisi bitince gönder
  if (filePath) {
    const okunan = belgeOku(filePath);
    const yuklendi = new Promise((resolve) => win.webContents.once('did-finish-load', resolve));
    Promise.all([okunan, yuklendi]).then(([res]) => {
      if (!win.isDestroyed()) win.webContents.send('open-path', res);
    });
  }
  win.loadFile(path.join(__dirname, 'index.html'));

  // Kaydedilmemiş değişiklik varsa kapatmadan önce renderer'a sor
  win.on('close', (e) => {
    if (win.forceClose) return;
    e.preventDefault();
    win.webContents.send('request-close');
  });
  return win;
}

ipcMain.on('close-now', (evt) => {
  const win = pencere(evt);
  if (!win) return;
  win.forceClose = true;
  kurtarmaSil(win.oturumId); // temiz kapanış ("Kaydetme" dahil): kurtarma kopyası gereksiz
  win.close();
});

function send(channel, ...args) {
  const win = BrowserWindow.getFocusedWindow() || BrowserWindow.getAllWindows()[0];
  if (win) win.webContents.send(channel, ...args);
}

function buildMenu() {
  const template = [
    {
      label: 'Dosya',
      submenu: [
        { label: 'Yeni Word Belgesi', accelerator: 'CmdOrCtrl+N', click: () => send('menu', 'new-word') },
        { label: 'Yeni Excel Tablosu', accelerator: 'CmdOrCtrl+Shift+N', click: () => send('menu', 'new-excel') },
        { type: 'separator' },
        { label: 'Aç...', accelerator: 'CmdOrCtrl+O', click: () => send('menu', 'open') },
        { label: 'Kaydet', accelerator: 'CmdOrCtrl+S', click: () => send('menu', 'save') },
        { label: 'Farklı Kaydet...', accelerator: 'CmdOrCtrl+Shift+S', click: () => send('menu', 'save-as') },
        { type: 'separator' },
        { label: 'Yazdır... (Ctrl+P)', click: () => send('menu', 'print') }, // kısayolu sayfa yakalar
        { label: 'PDF Olarak Dışa Aktar...', click: () => send('menu', 'export-pdf') },
        { type: 'separator' },
        { label: 'Çıkış', role: 'quit' },
      ],
    },
    {
      label: 'Düzen',
      submenu: [
        { label: 'Geri Al', accelerator: 'CmdOrCtrl+Z', click: () => send('menu', 'undo') },
        { label: 'Yinele', accelerator: 'CmdOrCtrl+Y', click: () => send('menu', 'redo') },
        { type: 'separator' },
        { label: 'Kes', role: 'cut' },
        { label: 'Kopyala', role: 'copy' },
        { label: 'Yapıştır', role: 'paste' },
        { label: 'Tümünü Seç', role: 'selectAll' },
        { type: 'separator' },
        { label: 'Bul...', accelerator: 'CmdOrCtrl+F', click: () => send('menu', 'find') },
        { label: 'Değiştir...', accelerator: 'CmdOrCtrl+H', click: () => send('menu', 'replace') },
        { label: 'Sonrakini Bul', accelerator: 'F3', click: () => send('menu', 'find-next') },
        { label: 'Öncekini Bul', accelerator: 'Shift+F3', click: () => send('menu', 'find-prev') },
      ],
    },
    {
      label: 'Ekle',
      submenu: [
        { label: 'Tablo... (Word)', click: () => send('menu', 'insert-table') },
        { label: 'Resim... (Word)', click: () => send('menu', 'insert-image') },
        { label: 'Bağlantı... (Word, Ctrl+K)', click: () => send('menu', 'insert-link') }, // kısayolu sayfa yakalar
        { label: 'Sayfa Sonu (Word, Ctrl+Enter)', click: () => send('menu', 'insert-pagebreak') },
        { label: 'Yatay Çizgi (Word)', click: () => send('menu', 'insert-hr') },
      ],
    },
    {
      label: 'Veri',
      submenu: [
        { label: 'Tümünü Güncelle', accelerator: 'CmdOrCtrl+Alt+F5', click: () => send('menu', 'refresh-all') },
        { label: 'Seçili Sorguyu Güncelle', accelerator: 'Alt+F5', click: () => send('menu', 'refresh-current') },
        { type: 'separator' },
        { label: 'Yeni SQL Server Sorgusu...', click: () => send('menu', 'new-query') },
        { label: 'Sorguları ve Bağlantıları Yönet...', click: () => send('menu', 'manage-queries') },
        { type: 'separator' },
        { label: 'Açılır Liste (Veri Doğrulama)...', click: () => send('menu', 'dropdown') },
        { type: 'separator' },
        { label: 'Küçükten Büyüğe Sırala (A → Z)', click: () => send('menu', 'sort-asc') },
        { label: 'Büyükten Küçüğe Sırala (Z → A)', click: () => send('menu', 'sort-desc') },
        { label: 'Filtre Ekle / Kapat (Ctrl+Shift+L)', click: () => send('menu', 'filter-toggle') }, // kısayolu sayfa yakalar (çift tetiklenmesin diye hızlandırıcı yok)
        { label: 'Koşullu Biçim Kurallarını Yönet...', click: () => send('menu', 'cf-manage') },
      ],
    },
    {
      label: 'Görünüm',
      submenu: [
        { label: 'Yakınlaştır', accelerator: 'CmdOrCtrl+=', click: () => send('menu', 'zoom-in') },
        { label: 'Uzaklaştır', accelerator: 'CmdOrCtrl+-', click: () => send('menu', 'zoom-out') },
        { label: 'Sıfırla', accelerator: 'CmdOrCtrl+0', click: () => send('menu', 'zoom-reset') },
        { type: 'separator' },
        { label: 'Üst Satırı Dondur (Excel)', click: () => send('menu', 'freeze-top') },
        { label: 'İlk Sütunu Dondur (Excel)', click: () => send('menu', 'freeze-col') },
        { label: 'Bölmeleri Dondur (Excel)', click: () => send('menu', 'freeze-panes') },
        { label: 'Bölmeleri Çöz (Excel)', click: () => send('menu', 'unfreeze') },
        { type: 'separator' },
        { label: 'Geliştirici Araçları', role: 'toggleDevTools' },
      ],
    },
  ];
  if (process.platform === 'darwin') template.unshift({ role: 'appMenu' }); // macOS'ta ilk menü uygulama menüsüdür
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

// ---------- IPC ----------

const FILTERS = {
  all: [
    { name: 'Ofis Belgeleri', extensions: ['docx', 'xlsx', 'xls', 'csv'] },
    { name: 'Word Belgesi', extensions: ['docx'] },
    { name: 'Excel Tablosu', extensions: ['xlsx', 'xls', 'csv'] },
  ],
  word: [{ name: 'Word Belgesi', extensions: ['docx'] }],
  excel: [
    { name: 'Excel Tablosu', extensions: ['xlsx'] },
    { name: 'CSV', extensions: ['csv'] },
  ],
};

ipcMain.handle('open-file', async (evt) => {
  const { canceled, filePaths } = await dialog.showOpenDialog(pencere(evt), {
    properties: ['openFile'],
    filters: FILTERS.all,
  });
  if (canceled || !filePaths.length) return null;
  return belgeOku(filePaths[0]);
});

// Word'e resim ekle: dosyayı seç, dataURL olarak döndür (en çok 12 MB; yalnızca png/jpg/gif/bmp/webp)
ipcMain.handle('pick-image', async (evt) => {
  const { canceled, filePaths } = await dialog.showOpenDialog(pencere(evt), {
    properties: ['openFile'],
    filters: [{ name: 'Resimler', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'] }],
  });
  if (canceled || !filePaths.length) return null;
  try { return office().readImageFile(filePaths[0]); } catch (e) { return { error: 'Resim okunamadı: ' + e.message }; }
});

// Bağlantıyı varsayılan tarayıcıda aç: yalnızca http / https / mailto
ipcMain.handle('open-external', async (_evt, url) => {
  const u = office().guvenliBaglanti(url);
  if (!u) return { ok: false };
  try { await shell.openExternal(u); return { ok: true }; } catch (_) { return { ok: false }; }
});

ipcMain.handle('save-file', async (evt, payload) => {
  // payload: { type, path, saveAs, blocks | sheets }
  let filePath = payload.path;
  if (!filePath || payload.saveAs) {
    const { canceled, filePath: chosen } = await dialog.showSaveDialog(pencere(evt), {
      defaultPath: filePath || (payload.type === 'word' ? 'Belge.docx' : 'Tablo.xlsx'),
      filters: payload.type === 'word' ? FILTERS.word : FILTERS.excel,
    });
    if (canceled || !chosen) return null;
    filePath = chosen;
  }
  try {
    if (payload.type === 'word') {
      if (!filePath.toLowerCase().endsWith('.docx')) filePath += '.docx';
      await office().writeWord(filePath, payload.blocks, { page: payload.page, header: payload.header, footer: payload.footer });
    } else {
      const lower = filePath.toLowerCase();
      if (!/\.(xlsx|xls|csv)$/.test(lower)) filePath += '.xlsx';
      await office().writeExcel(filePath, payload.sheets, payload.connections || []);
    }
    return { path: filePath };
  } catch (e) {
    return { error: 'Kaydedilemedi: ' + e.message };
  }
});

// ---------- SQL Server ----------
// Parolalar yalnızca istekle gelir; ana süreçte saklanmaz.
ipcMain.handle('sql-run', (_evt, conn, opts) => sql().runQuery(conn, opts || {}));
ipcMain.handle('sql-test', (_evt, conn) => sql().testConnection(conn));
ipcMain.handle('sql-tables', (_evt, conn) => sql().listTables(conn));

ipcMain.handle('message', async (evt, opts) => {
  const { response } = await dialog.showMessageBox(pencere(evt), {
    type: opts.type || 'info',
    buttons: opts.buttons || ['Tamam'],
    defaultId: 0,
    cancelId: opts.cancelId ?? (opts.buttons ? opts.buttons.length - 1 : 0),
    message: opts.message || '',
    detail: opts.detail || undefined,
  });
  return response;
});

ipcMain.handle('confirm', async (evt, message) => {
  const { response } = await dialog.showMessageBox(pencere(evt), {
    type: 'question',
    buttons: ['Kaydet', 'Kaydetme', 'İptal'],
    defaultId: 0,
    cancelId: 2,
    message,
  });
  return response; // 0 kaydet, 1 kaydetme, 2 iptal
});

ipcMain.handle('set-title', (evt, title) => {
  const win = pencere(evt);
  if (win) win.setTitle(title);
});

// ---------- Ayarlar (userData/ayarlar.json) ----------
// Yalnızca yazım denetimi tercihi: { yazim: { acik: bool, diller: ['tr', 'en-US'] } }

const YAZIM_DILLERI = ['tr', 'en-US'];
let _ayarlar = null;
const ayarYolu = () => path.join(app.getPath('userData'), 'ayarlar.json');

function ayarlar() {
  if (_ayarlar) return _ayarlar;
  let o = {};
  try { o = JSON.parse(fs.readFileSync(ayarYolu(), 'utf8')) || {}; } catch (_) { /* yok ya da bozuk: varsayılan */ }
  const y = o.yazim || {};
  const diller = Array.isArray(y.diller) ? y.diller.filter((d) => YAZIM_DILLERI.includes(d)) : [];
  _ayarlar = { yazim: { acik: y.acik !== false, diller: diller.length ? diller : [...YAZIM_DILLERI] } };
  return _ayarlar;
}

let ayarYazZinciri = Promise.resolve();
function ayarKaydet() {
  const data = JSON.stringify(ayarlar(), null, 2);
  ayarYazZinciri = ayarYazZinciri.then(async () => {
    const yol = ayarYolu(), gecici = yol + '.tmp';
    try {
      await fs.promises.mkdir(path.dirname(yol), { recursive: true });
      await fs.promises.writeFile(gecici, data);
      await fs.promises.rename(gecici, yol);
    } catch (_) { /* ayar yazılamadıysa bu oturumda geçerli kalır */ }
  });
  return ayarYazZinciri;
}

// Yazım denetimini oturuma uygula. Sözlükler ilk kullanımda Chromium tarafından indirilir (çevrimdışıysa denetim sessizce çalışmaz).
function yazimUygula() {
  const y = ayarlar().yazim;
  try {
    const ses = session.defaultSession;
    const var_ = ses.availableSpellCheckerLanguages;
    const diller = y.diller.filter((d) => var_.includes(d));
    if (diller.length) ses.setSpellCheckerLanguages(diller); // dilleri ayarlamak denetimi yeniden açabilir: açma / kapama en sonda
    ses.setSpellCheckerEnabled(!!y.acik);
  } catch (_) { /* önemli değil */ }
}

ipcMain.handle('ayar-al', () => ayarlar());
ipcMain.handle('ayar-yazim', (_evt, patch) => {
  const y = ayarlar().yazim;
  if (patch && typeof patch.acik === 'boolean') y.acik = patch.acik;
  if (patch && Array.isArray(patch.diller)) {
    const d = patch.diller.filter((x) => YAZIM_DILLERI.includes(x));
    if (d.length) y.diller = d;
  }
  yazimUygula();
  ayarKaydet();
  return ayarlar();
});
ipcMain.handle('yazim-sozluge-ekle', (_evt, kelime) => {
  if (typeof kelime !== 'string' || !kelime || kelime.length > 100) return false;
  try { return session.defaultSession.addWordToSpellCheckerDictionary(kelime); } catch (_) { return false; }
});

// Yerel sağ tık menüsü: düzenlenebilir alanda yazım önerileri + Kes / Kopyala / Yapıştır.
function baglamMenusu(win, params) {
  if (win.isDestroyed()) return;
  const wc = win.webContents;
  const ef = params.editFlags || {};
  const items = [];
  if (params.isEditable && params.misspelledWord) {
    const oneriler = (params.dictionarySuggestions || []).slice(0, 6).filter((o) => typeof o === 'string');
    if (oneriler.length) oneriler.forEach((o) => items.push({ label: o, click: () => wc.replaceMisspelling(o) }));
    else items.push({ label: '(öneri yok)', enabled: false });
    items.push({ label: 'Sözlüğe ekle', click: () => { try { session.defaultSession.addWordToSpellCheckerDictionary(params.misspelledWord); } catch (_) { /* önemli değil */ } } });
    items.push({ type: 'separator' });
  }
  if (params.isEditable) {
    items.push({ label: 'Kes', role: 'cut', enabled: !!ef.canCut });
    items.push({ label: 'Kopyala', role: 'copy', enabled: !!ef.canCopy });
    items.push({ label: 'Yapıştır', role: 'paste', enabled: !!ef.canPaste });
    items.push({ type: 'separator' });
    items.push({ label: 'Tümünü Seç', role: 'selectAll', enabled: !!ef.canSelectAll });
  } else if (params.selectionText) {
    items.push({ label: 'Kopyala', role: 'copy', enabled: !!ef.canCopy });
  }
  if (!items.length) return;
  Menu.buildFromTemplate(items).popup({ window: win });
}

ipcMain.on('native-context', (evt, info) => {
  const win = pencere(evt);
  if (win && info && typeof info === 'object') baglamMenusu(win, info);
});
ipcMain.on('spell-replace', (evt, kelime) => {
  if (typeof kelime === 'string' && kelime && kelime.length < 200) evt.sender.replaceMisspelling(kelime);
});

// ---------- Yazdır / PDF ----------
// Renderer, belgeyi baskı görünümüne hazırlar (gövdeye baskı sınıfı + dinamik @page) ve bu IPC'yi çağırır;
// baskı / PDF aynı pencerenin içeriğinden üretilir. o: { mode: 'print' | 'pdf', name, pdf: {...} }

const MIKRON_INC = 25400;
function pdfSecenekleri(p) {
  p = p || {};
  const inc = (v, d) => (Number.isFinite(v) && v >= 0 && v < 100 ? v : d);
  const m = p.margins || {};
  const out = {
    printBackground: true,
    landscape: false,
    pageSize: { width: Math.max(1, inc(p.pageSize && p.pageSize.width, 8.27)), height: Math.max(1, inc(p.pageSize && p.pageSize.height, 11.69)) },
    margins: { top: inc(m.top, 0.4), bottom: inc(m.bottom, 0.4), left: inc(m.left, 0.4), right: inc(m.right, 0.4) },
    displayHeaderFooter: !!p.displayHeaderFooter,
    headerTemplate: typeof p.headerTemplate === 'string' ? p.headerTemplate : '<span></span>',
    footerTemplate: typeof p.footerTemplate === 'string' ? p.footerTemplate : '<span></span>',
  };
  if (Number.isFinite(p.scale) && p.scale >= 0.1 && p.scale <= 2) out.scale = p.scale;
  return out;
}

// Diyalogdan bağımsız PDF üretimi (kaydetme diyaloğu 'print-doc' işleyicisindedir)
function pdfUret(wc, p) { return wc.printToPDF(pdfSecenekleri(p)); }

ipcMain.handle('print-doc', async (evt, o) => {
  const win = pencere(evt);
  if (!win || !o) return { error: 'Pencere bulunamadı' };
  const wc = evt.sender;
  try {
    if (o.mode === 'pdf') {
      const ad = String(o.name || 'Belge').replace(/[\\/:*?"<>|]+/g, '_').replace(/\.(docx|xlsx|xls|csv)$/i, '');
      const { canceled, filePath } = await dialog.showSaveDialog(win, {
        defaultPath: ad + '.pdf',
        filters: [{ name: 'PDF Belgesi', extensions: ['pdf'] }],
      });
      if (canceled || !filePath) return { canceled: true };
      const buf = await pdfUret(wc, o.pdf);
      const hedef = filePath.toLowerCase().endsWith('.pdf') ? filePath : filePath + '.pdf';
      await fs.promises.writeFile(hedef, buf);
      return { path: hedef };
    }
    const p = pdfSecenekleri(o.pdf);
    const secenek = {
      silent: false,
      printBackground: true,
      pageSize: { width: Math.round(p.pageSize.width * MIKRON_INC), height: Math.round(p.pageSize.height * MIKRON_INC) },
    };
    return await new Promise((resolve) => {
      wc.print(secenek, (basari, neden) => resolve(basari ? { ok: true } : { canceled: /cancel/i.test(neden || ''), error: /cancel/i.test(neden || '') ? undefined : (neden || 'Yazdırılamadı') }));
    });
  } catch (e) {
    return { error: 'Yazdırılamadı: ' + e.message };
  }
});

// ---------- Otomatik kurtarma ----------
// userData/kurtarma/<pencere-oturum-kimliği>.json: ilk satır küçük üst veri, sonraki satır belge verisi.
// Pencere temiz kapanınca ya da belge kaydedilince silinir; çökme / zorla kapanmada kalır ve başlangıç ekranında sunulur.

const KURTARMA_AZAMI = 50 * 1024 * 1024;
const KURTARMA_OMRU = 7 * 24 * 3600 * 1000;
const kurtarmaKlasoru = () => path.join(app.getPath('userData'), 'kurtarma');
const KIMLIK_RE = /^[0-9a-f-]{36}$/;
const kurtarmaDosyasi = (id) => path.join(kurtarmaKlasoru(), id + '.json');

function pencereOturumu(id) {
  return BrowserWindow.getAllWindows().find((w) => !w.isDestroyed() && w.oturumId === id);
}

// Pencere başına sıralı iş zinciri: yazma ve silme birbirini geçmesin (silinen dosya geç bir yazmayla geri gelmesin)
const kurtarmaZincir = new Map();
function kurtarmaSirala(id, is) {
  const onceki = kurtarmaZincir.get(id) || Promise.resolve();
  const sonraki = onceki.then(is, is).catch(() => {});
  kurtarmaZincir.set(id, sonraki);
  sonraki.then(() => { if (kurtarmaZincir.get(id) === sonraki) kurtarmaZincir.delete(id); });
  return sonraki;
}
const kapananlar = new Set(); // silinmiş oturumlar: sonradan gelen yazma isteği yok sayılır

function kurtarmaSil(id) {
  if (!id || !KIMLIK_RE.test(id)) return Promise.resolve();
  kapananlar.add(id);
  return kurtarmaSirala(id, async () => {
    await fs.promises.rm(kurtarmaDosyasi(id), { force: true });
    await fs.promises.rm(kurtarmaDosyasi(id) + '.tmp', { force: true });
  });
}

ipcMain.handle('kurtarma-yaz', (evt, belge) => {
  const win = pencere(evt);
  if (!win || !win.oturumId || win.forceClose || !belge || (belge.type !== 'word' && belge.type !== 'excel')) return { skipped: true };
  const id = win.oturumId;
  kapananlar.delete(id); // yeni bir kirli belge: önceki "silindi" işareti geçersiz
  const veri = JSON.stringify(belge.data);
  if (!veri || veri.length > KURTARMA_AZAMI) return { skipped: true, buyuk: true };
  const ust = JSON.stringify({ v: 1, pid: process.pid, pencere: id, type: belge.type, path: belge.path || null, name: String(belge.name || ''), time: Date.now() });
  return kurtarmaSirala(id, async () => {
    if (kapananlar.has(id) || win.isDestroyed() || win.forceClose) return { skipped: true };
    const yol = kurtarmaDosyasi(id), gecici = yol + '.tmp';
    await fs.promises.mkdir(kurtarmaKlasoru(), { recursive: true });
    await fs.promises.writeFile(gecici, ust + '\n' + veri);
    await fs.promises.rename(gecici, yol);
    return { ok: true, bytes: veri.length };
  });
});

ipcMain.handle('kurtarma-sil', (evt, id) => {
  const win = pencere(evt);
  const kendi = win && win.oturumId;
  const hedef = id || kendi;
  if (!hedef || !KIMLIK_RE.test(hedef)) return false;
  if (hedef !== kendi && pencereOturumu(hedef)) return false; // başka canlı pencerenin kopyasına dokunma
  return kurtarmaSil(hedef).then(() => true);
});

async function ustVeriOku(yol) {
  const fh = await fs.promises.open(yol, 'r');
  try {
    const buf = Buffer.alloc(8192);
    const { bytesRead } = await fh.read(buf, 0, buf.length, 0);
    const satir = buf.toString('utf8', 0, bytesRead).split('\n')[0];
    return JSON.parse(satir);
  } finally { await fh.close(); }
}

ipcMain.handle('kurtarma-listele', async (evt) => {
  const klasor = kurtarmaKlasoru();
  let adlar;
  try { adlar = await fs.promises.readdir(klasor); } catch (_) { return []; }
  const kendi = pencere(evt);
  const simdi = Date.now();
  const out = [];
  for (const ad of adlar) {
    const yol = path.join(klasor, ad);
    try {
      if (/\.tmp$/.test(ad)) { const st = await fs.promises.stat(yol); if (simdi - st.mtimeMs > 60000) await fs.promises.rm(yol, { force: true }); continue; }
      const m = /^([0-9a-f-]{36})\.json$/.exec(ad);
      if (!m) continue;
      const st = await fs.promises.stat(yol);
      if (simdi - st.mtimeMs > KURTARMA_OMRU) { await fs.promises.rm(yol, { force: true }); continue; } // 7 günden eski
      const ust = await ustVeriOku(yol);
      if (pencereOturumu(m[1])) continue; // bu süreçte canlı pencerenin kopyası
      if (kendi && kendi.oturumId === m[1]) continue;
      if (ust.pid && ust.pid !== process.pid) {
        let canli = false;
        try { process.kill(ust.pid, 0); canli = true; } catch (e) { canli = e.code === 'EPERM'; }
        if (canli) continue; // başka bir canlı Yazgaç sürecine ait
      }
      out.push({ id: m[1], type: ust.type, name: ust.name || '', path: ust.path || null, time: ust.time || st.mtimeMs });
    } catch (_) { /* bozuk dosya: listeye alınmaz */ }
  }
  out.sort((a, b) => b.time - a.time);
  return out;
});

ipcMain.handle('kurtarma-al', async (_evt, id) => {
  if (typeof id !== 'string' || !KIMLIK_RE.test(id)) return { error: 'Geçersiz kurtarma kaydı' };
  try {
    const metin = await fs.promises.readFile(kurtarmaDosyasi(id), 'utf8');
    const i = metin.indexOf('\n');
    const ust = JSON.parse(metin.slice(0, i));
    return { type: ust.type, path: ust.path, name: ust.name, data: JSON.parse(metin.slice(i + 1)) };
  } catch (e) { return { error: 'Kurtarma dosyası okunamadı: ' + e.message }; }
});

// ---------- Başlatma ----------

function dosyalariAc(files) {
  if (!files.length) return false;
  files.forEach((f) => createWindow(f));
  return true;
}

// İkinci kez başlatılırsa (ör. Gezgin'de başka bir dosyaya çift tık) dosyayı bu süreçte aç
app.on('second-instance', (_evt, argv, cwd) => {
  if (!dosyalariAc(dosyaArgumanlari(argv, cwd))) {
    const win = BrowserWindow.getAllWindows()[0];
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
  }
});

// macOS: Finder'da çift tık / "Birlikte Aç" dosya yolunu argv ile değil bu olayla iletir (uygulama hazır olmadan da gelebilir).
const bekleyenDosyalar = [];
app.on('open-file', (evt, dosya) => {
  evt.preventDefault();
  if (!OPENABLE_EXT.includes(path.extname(dosya).toLowerCase())) return;
  if (app.isReady()) createWindow(dosya); else bekleyenDosyalar.push(dosya);
});

app.setAppUserModelId('com.alexderol.yazgac'); // görev çubuğu gruplaması ve simgesi
app.whenReady().then(() => {
  buildMenu();
  if (!dosyalariAc([...dosyaArgumanlari(process.argv), ...bekleyenDosyalar.splice(0)])) createWindow();
  setImmediate(yazimUygula); // pencere oluşturulduktan sonra: açılış yolunu geciktirmesin
  // Pencere açıldıktan sonra boşta, ayrı bir süreçte kütüphaneleri okutup disk önbelleğini ısıt:
  // ilk dosya açma hızlanır, ana süreç bloklanmaz.
  setTimeout(() => {
    try {
      const p = utilityProcess.fork(path.join(__dirname, 'isitma.js'));
      p.on('exit', () => {});
    } catch (_) { /* önemli değil */ }
  }, ISITMA_GECIKMESI);
});
app.on('window-all-closed', () => app.quit());
