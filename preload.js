// 在 preload.js 中
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
    runWordAction: (action) => ipcRenderer.send('run-word-action', action)
});

