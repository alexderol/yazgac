const { app, BrowserWindow, ipcMain, dialog, Menu } = require('electron');
const path = require('path');
const fs = require('fs');
const { readExcel, writeExcel, readWord, writeWord } = require('./office');
const sql = require('./sql');

const WORD_EXT = ['.docx'];
const EXCEL_EXT = ['.xlsx', '.xls', '.csv', '.xlsm'];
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
      const doc = await readWord(filePath);
      return { type: 'word', path: filePath, html: doc.html, xml: doc.xml, numbering: doc.numbering };
    }
    if (EXCEL_EXT.includes(ext)) {
      const { sheets, connections } = await readExcel(filePath);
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
    icon: path.join(__dirname, 'build', 'icon.ico'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  win.loadFile(path.join(__dirname, 'index.html'));

  // Dosya argümanıyla açıldıysa arayüz yüklenince belgeyi gönder
  if (filePath) {
    win.webContents.once('did-finish-load', async () => {
      const res = await belgeOku(filePath);
      if (!win.isDestroyed()) win.webContents.send('open-path', res);
    });
  }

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
      ],
    },
    {
      label: 'Görünüm',
      submenu: [
        { label: 'Yakınlaştır', accelerator: 'CmdOrCtrl+=', click: () => send('menu', 'zoom-in') },
        { label: 'Uzaklaştır', accelerator: 'CmdOrCtrl+-', click: () => send('menu', 'zoom-out') },
        { label: 'Sıfırla', accelerator: 'CmdOrCtrl+0', click: () => send('menu', 'zoom-reset') },
        { type: 'separator' },
        { label: 'Geliştirici Araçları', role: 'toggleDevTools' },
      ],
    },
  ];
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
      await writeWord(filePath, payload.blocks);
    } else {
      const lower = filePath.toLowerCase();
      if (!/\.(xlsx|xls|csv)$/.test(lower)) filePath += '.xlsx';
      await writeExcel(filePath, payload.sheets, payload.connections || []);
    }
    return { path: filePath };
  } catch (e) {
    return { error: 'Kaydedilemedi: ' + e.message };
  }
});

// ---------- SQL Server ----------
// Parolalar yalnızca istekle gelir; ana süreçte saklanmaz.
ipcMain.handle('sql-run', (_evt, conn, opts) => sql.runQuery(conn, opts || {}));
ipcMain.handle('sql-test', (_evt, conn) => sql.testConnection(conn));
ipcMain.handle('sql-tables', (_evt, conn) => sql.listTables(conn));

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

app.whenReady().then(() => {
  buildMenu();
  if (!dosyalariAc(dosyaArgumanlari(process.argv))) createWindow();
});
app.on('window-all-closed', () => app.quit());
