/**
 * The only door between a page and the main process. It exposes two small
 * objects: `genofficeDesktop`, the desktop host's bridge (the shape of
 * DesktopBridge in packages/host/src/desktop.ts), and `genofficeHome` for the
 * home window. Each call is one invoke; the main process checks which window
 * and page asked before doing anything.
 */
import { contextBridge, ipcRenderer } from 'electron'

contextBridge.exposeInMainWorld('genofficeDesktop', {
  version: 1,
  initialDocument: (app: string) => ipcRenderer.invoke('host:initialDocument', app),
  pickDocument: (options: { accept: string[]; description: string }) =>
    ipcRenderer.invoke('host:pickDocument', options),
  saveDocument: (request: unknown) => ipcRenderer.invoke('host:saveDocument', request),
  exportFile: (request: unknown) => ipcRenderer.invoke('host:exportFile', request),
  userName: () => ipcRenderer.invoke('host:userName'),
})

if (location.hostname === 'home') {
  contextBridge.exposeInMainWorld('genofficeHome', {
    recent: () => ipcRenderer.invoke('home:recent'),
    newDocument: (app: string) => ipcRenderer.invoke('home:new', app),
    open: () => ipcRenderer.invoke('home:open'),
    openRecent: (path: string) => ipcRenderer.invoke('home:openRecent', path),
  })
}
