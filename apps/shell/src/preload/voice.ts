import { contextBridge, ipcRenderer, webUtils } from 'electron'
import type { IpcRendererEvent } from 'electron'
import { VOICE_CHANNELS, type VoiceEvent, type VoiceWindowApi } from '../shared/voice-api'

const api: VoiceWindowApi = {
  status: () => ipcRenderer.invoke(VOICE_CHANNELS.status),
  micAccess: () => ipcRenderer.invoke(VOICE_CHANNELS.micAccess),
  utteranceStart: (pcm) => ipcRenderer.send(VOICE_CHANNELS.utteranceStart, pcm),
  utteranceFrame: (pcm) => ipcRenderer.send(VOICE_CHANNELS.utteranceFrame, pcm),
  utteranceCancel: () => ipcRenderer.send(VOICE_CHANNELS.utteranceCancel),
  utterancePause: () => ipcRenderer.send(VOICE_CHANNELS.utterancePause),
  utteranceResume: () => ipcRenderer.send(VOICE_CHANNELS.utteranceResume),
  utterance: (pcm, id, silentMs) => ipcRenderer.send(VOICE_CHANNELS.utterance, pcm, id, silentMs),
  text: (command) => ipcRenderer.send(VOICE_CHANNELS.text, command),
  // paths are resolved here, from real File objects: the page cannot name a path of its own
  async attach(files) {
    const paths: string[] = []
    const pasted: Array<{ data: ArrayBuffer | null; type: string; name: string }> = []
    for (const file of files) {
      const path = webUtils.getPathForFile(file)
      if (path) paths.push(path)
      else {
        const image = file.type.startsWith('image/')
        pasted.push({
          data: image ? await file.arrayBuffer() : null,
          type: file.type,
          name: file.name,
        })
      }
    }
    return ipcRenderer.invoke(VOICE_CHANNELS.attach, paths, pasted)
  },
  composing: (on) => ipcRenderer.send(VOICE_CHANNELS.composing, on),
  pickFiles: () => ipcRenderer.invoke(VOICE_CHANNELS.pickFiles),
  detach: (path) => ipcRenderer.send(VOICE_CHANNELS.detach, path),
  confirm: (id, yes) => ipcRenderer.send(VOICE_CHANNELS.confirm, id, yes),
  stop: () => ipcRenderer.send(VOICE_CHANNELS.stop),
  clear: () => ipcRenderer.send(VOICE_CHANNELS.clear),
  openSettings: () => ipcRenderer.send(VOICE_CHANNELS.openSettings),
  speech: (id, text) => ipcRenderer.send(VOICE_CHANNELS.speech, id, text),
  spoke: (report) => ipcRenderer.send(VOICE_CHANNELS.spoke, report),
  onEvent(handler) {
    const listener = (_event: IpcRendererEvent, event: VoiceEvent) => handler(event)
    ipcRenderer.on(VOICE_CHANNELS.event, listener)
    return () => ipcRenderer.removeListener(VOICE_CHANNELS.event, listener)
  },
  onLanguageChanged(handler) {
    const listener = (_event: IpcRendererEvent, lang: string) => handler(lang)
    ipcRenderer.on('app:language-changed', listener)
    return () => ipcRenderer.removeListener('app:language-changed', listener)
  },
}

contextBridge.exposeInMainWorld('genofficeVoice', api)
