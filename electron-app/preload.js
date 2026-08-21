const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  openCMMFiles:   ()                        => ipcRenderer.invoke('dialog:openCMMFiles'),
  openTemplate:   ()                        => ipcRenderer.invoke('dialog:openTemplate'),
  saveOutput:     (defaultName)             => ipcRenderer.invoke('dialog:saveOutput', defaultName),
  readFile:       (filePath)                => ipcRenderer.invoke('fs:readFile', filePath),
  writeFile:      (filePath, arrayBuffer)   => ipcRenderer.invoke('fs:writeFile', filePath, arrayBuffer),
  openFolder:     (filePath)                => ipcRenderer.invoke('shell:openFolder', filePath),
  // Surgical ZIP surgery — preserves logos, images, styles exactly
  fillTemplate:   (args)                    => ipcRenderer.invoke('fill-template', args),
});
