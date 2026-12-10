import { contextBridge, ipcRenderer } from 'electron'
import { AI_CHANNELS as ai, DRAW_CHANNELS as ipc, type DrawApi } from '../shared/api'

function subscribe<T>(channel: string, listener: (value: T) => void): () => void {
  const handler = (_event: Electron.IpcRendererEvent, value: T) => listener(value)
  ipcRenderer.on(channel, handler)
  return () => ipcRenderer.removeListener(channel, handler)
}

const api: DrawApi = {
  ai: {
    getSettings: () => ipcRenderer.invoke(ai.settings),
    setSettings: (settings) => ipcRenderer.invoke(ai.setSettings, settings),
    getPanelPrefs: () => ipcRenderer.invoke(ai.panelPrefs),
    setPanelSide: (side) => ipcRenderer.invoke(ai.setPanelPrefs, { side }),
    onPanelPrefsChanged: (listener) => subscribe(ai.panelPrefsChanged, listener),
    gskStatus: () => ipcRenderer.invoke(ai.status),
    gskLogin: () => ipcRenderer.invoke(ai.login),
    openModelSettings: () => ipcRenderer.invoke(ai.modelSettings),
    stream: (request) => ipcRenderer.invoke(ai.stream, request),
    cancel: (requestId) => ipcRenderer.invoke(ai.cancel, requestId),
    onStream: (listener) => subscribe(ai.chunk, listener),
    onSettingsChanged: (listener) => subscribe(ai.settingsChanged, listener),
  },
  load: () => ipcRenderer.invoke(ipc.load),
  update: (doc) => ipcRenderer.send(ipc.update, doc),
  save: (asCopy) => ipcRenderer.invoke(ipc.save, asCopy),
  onSaved: (listener) => subscribe(ipc.saved, listener),
  onSaveRequested: (listener) => subscribe(ipc.requestSave, listener),
  onTheme: (listener) => subscribe(ipc.theme, listener),
  importFile: () => ipcRenderer.invoke(ipc.importFile),
  exportFile: (format, content, name) => ipcRenderer.invoke(ipc.exportFile, format, content, name),
}

contextBridge.exposeInMainWorld('draw', api)
