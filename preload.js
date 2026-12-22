const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('aliOffice', {
  platform: process.platform,
  version: '1.1.0',
  openFile: (filters) => ipcRenderer.invoke('dialog:openFile', filters),
  saveFile: (payload) => ipcRenderer.invoke('dialog:saveFile', payload),
  getRecentFiles: () => ipcRenderer.invoke('recent:get'),
  clearRecentFiles: () => ipcRenderer.invoke('recent:clear'),
  exportDocx: (payload) => ipcRenderer.invoke('export:docx', payload),
  exportXlsx: (payload) => ipcRenderer.invoke('export:xlsx', payload),
  exportPptx: (payload) => ipcRenderer.invoke('export:pptx', payload)
});
