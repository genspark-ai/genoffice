import { contextBridge, ipcRenderer } from 'electron'
import { AI_CHANNELS as ai, WHITEBOARD_CHANNELS as ipc, type WhiteboardApi } from '../shared/api'

function subscribe<T>(channel: string, listener: (value: T) => void): () => void {
  const handler = (_event: Electron.IpcRendererEvent, value: T) => listener(value)
  ipcRenderer.on(channel, handler)
  return () => ipcRenderer.removeListener(channel, handler)
}

const api: WhiteboardApi = {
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
  drawnPictures: (pictures) => ipcRenderer.invoke(ipc.drawnPictures, pictures),
  update: (board, revision) => ipcRenderer.send(ipc.update, board, revision),
  showPage: (id) => ipcRenderer.send(ipc.showPage, id),
  save: (asCopy) => ipcRenderer.invoke(ipc.save, asCopy),
  autoSave: () => ipcRenderer.invoke(ipc.autoSave),
  versionsToggle: () => ipcRenderer.invoke('shell:versions:toggle-active'),
  getAutoSaveDefault: () => ipcRenderer.invoke(ipc.autoSaveDefault),
  onAutoSaveDefaultChanged: (listener) => subscribe(ipc.autoSaveDefaultChanged, listener),
  exportPdf: (sheets) => ipcRenderer.invoke(ipc.exportPdf, sheets),
  exportVisio: (only) => ipcRenderer.invoke(ipc.exportVisio, only),
  insertPicture: (target, dataUrl, width, height) =>
    ipcRenderer.invoke(ipc.insertPicture, target, dataUrl, width, height),
  generatePicture: (prompt, aspect) => ipcRenderer.invoke(ipc.generatePicture, prompt, aspect),
  copyPicture: (dataUrl, width, height) =>
    ipcRenderer.invoke(ipc.copyPicture, dataUrl, width, height),
  openLink: (link) => ipcRenderer.send(ipc.openLink, link),
  copyObjects: (shapes, picked) => ipcRenderer.send(ipc.copyObjects, shapes, picked),
  copiedObjects: () => ipcRenderer.invoke(ipc.copiedObjects),
  onCopied: (listener) => subscribe(ipc.copied, listener),
  onRefused: (listener) => subscribe(ipc.refused, listener),
  onSaved: (listener) => subscribe(ipc.saved, listener),
  onPath: (listener) => subscribe(ipc.path, listener),
  onChromePressed: (handler) => subscribe(ipc.chromePressed, () => handler()),
  onSaveRequested: (listener) => subscribe(ipc.requestSave, listener),
  onApplyOps: (listener) => subscribe(ipc.applyOps, listener),
  opsApplied: (id, result) => ipcRenderer.send(ipc.opsApplied, id, result),
  onTheme: (listener) => subscribe(ipc.theme, listener),
  getDocumentTheme: () => ipcRenderer.invoke(ipc.getDocumentTheme),
  onDocumentTheme: (listener) => subscribe(ipc.documentTheme, listener),
  onLanguage: (listener) => subscribe(ipc.language, listener),
}

// shell versions panel buffer bridge (2026-12-24): the main process owns the
// live board model, so the preload forwards the shell's request there and
// answers with the fresh dirty flag + serialized board
ipcRenderer.on('shell:versions:buffer-request', (_event, reqId: unknown, purpose: unknown) => {
  if (typeof reqId !== 'string') return
  void ipcRenderer.invoke(ipc.versionsBuffer, purpose === 'stats' ? 'stats' : 'full').then(
    (res) => {
      const r = res as { bytes?: unknown; text?: unknown; dirty?: unknown } | null
      ipcRenderer.send(
        'shell:versions:buffer-reply',
        reqId,
        r?.bytes instanceof Uint8Array ? r.bytes : null,
        typeof r?.text === 'string' ? r.text : null,
        r?.dirty === true,
      )
    },
    () => ipcRenderer.send('shell:versions:buffer-reply', reqId, null, null, false),
  )
})

contextBridge.exposeInMainWorld('whiteboard', api)
