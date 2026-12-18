import { contextBridge, ipcRenderer } from 'electron'

contextBridge.exposeInMainWorld('imageRaster', {
  read: () => ipcRenderer.invoke('docs:raster-input'),
  write: (page: number, png: Uint8Array) => ipcRenderer.invoke('docs:raster-page', page, png),
})
