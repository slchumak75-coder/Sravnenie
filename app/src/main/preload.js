'use strict';
const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('sravnenie', {
  invoke: (channel, args) => ipcRenderer.invoke(channel, args),
  getPathForFile: (file) => (webUtils && webUtils.getPathForFile ? webUtils.getPathForFile(file) : file.path),
  ready: () => ipcRenderer.invoke('app:ready'),
  onMenu: (cb) => ipcRenderer.on('menu:action', (_e, action) => cb(action)),
  onStatus: (cb) => ipcRenderer.on('status', (_e, msg) => cb(msg)),
});
