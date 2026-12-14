const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('workbench', {
  openWorkbookDialog: () => ipcRenderer.invoke('dialog:openWorkbook'),
  openWorkbook: (filePath, visible) => ipcRenderer.invoke('workbook:open', { path: filePath, visible }),
  closeWorkbook: (id) => ipcRenderer.invoke('workbook:close', { id }),
  readWorkbook: (id, sheet, maxRows) => ipcRenderer.invoke('workbook:read', { id, sheet, maxRows }),
  listOptionColumns: (id, sheet) => ipcRenderer.invoke('workbook:listOptionColumns', { id, sheet }),
  setCell: (id, sheet, row, col, value) =>
    ipcRenderer.invoke('workbook:setCell', { id, sheet, row, col, value }),
  saveWorkbook: (id) => ipcRenderer.invoke('workbook:save', { id }),
  setExcelVisible: (id, visible) => ipcRenderer.invoke('workbook:setVisible', { id, visible }),
  loadConfig: (filePath) => ipcRenderer.invoke('config:load', filePath),
  saveConfig: (filePath, config) => ipcRenderer.invoke('config:save', { filePath, config }),
  loadSession: () => ipcRenderer.invoke('session:load'),
  saveSession: (files) => ipcRenderer.invoke('session:save', files),
  windowMinimize: () => ipcRenderer.invoke('window:minimize'),
  windowToggleMaximize: () => ipcRenderer.invoke('window:toggleMaximize'),
  windowClose: () => ipcRenderer.invoke('window:close'),
  openExternal: (url) => ipcRenderer.invoke('shell:openExternal', url),
  copyText: (text) => ipcRenderer.invoke('clipboard:writeText', text),
  onWorkbookChanged: (callback) => {
    const listener = (_event, payload) => callback(payload);
    ipcRenderer.on('workbook:changed', listener);
    return () => ipcRenderer.removeListener('workbook:changed', listener);
  },
});
