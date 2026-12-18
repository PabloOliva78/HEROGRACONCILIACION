const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('contaCopia', {
  ruta: () => ipcRenderer.invoke('conta:ruta'),
  guardar: (texto) => ipcRenderer.invoke('conta:guardar', texto),
  elegir: () => ipcRenderer.invoke('conta:elegir')
});
