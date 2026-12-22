const { contextBridge } = require('electron');

contextBridge.exposeInMainWorld('aliOffice', {
  platform: process.platform,
  version: '1.0.0'
});
