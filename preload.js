const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
  openFile: () => ipcRenderer.invoke('open-file'),
  saveFile: (payload) => ipcRenderer.invoke('save-file', payload),
  confirm: (message) => ipcRenderer.invoke('confirm', message),
  message: (opts) => ipcRenderer.invoke('message', opts),
  sqlRun: (conn, opts) => ipcRenderer.invoke('sql-run', conn, opts),
  sqlTest: (conn) => ipcRenderer.invoke('sql-test', conn),
  sqlTables: (conn) => ipcRenderer.invoke('sql-tables', conn),
  setTitle: (title) => ipcRenderer.invoke('set-title', title),
  onMenu: (cb) => ipcRenderer.on('menu', (_evt, action) => cb(action)),
  onOpenPath: (cb) => ipcRenderer.on('open-path', (_evt, res) => cb(res)),
  onRequestClose: (cb) => ipcRenderer.on('request-close', () => cb()),
  closeNow: () => ipcRenderer.send('close-now'),
});
