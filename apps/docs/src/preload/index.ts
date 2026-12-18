// Modified for ForaOffice from GenOffice v0.12.852.
import { contextBridge, ipcRenderer, webUtils } from 'electron'
import type { IpcRendererEvent } from 'electron'
import { VIEW_IMAGE_CHANNEL, type MarkdownImage, type PdfInternalLink } from '../shared/ipc'
import type { AiPanelPrefs } from '@genoffice/ui'
import type {
  AiChatRequest,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  DesktopApi,
  MenuCommand,
  AutoSaveDefault,
  PrintJobOptions,
  PrintPaper,
  ContextMenuRequest,
  DocTheme,
  UiTheme,
  ZoteroRendererRequest,
  MergeOutputRequest,
} from '../shared/ipc'
import type { ProjectApi } from '@genoffice/project-store'
import { installDropOpenBridge } from '@genoffice/electron-utils/drop-open'

window.addEventListener('message', (event) => {
  if (event.source !== window) return
  if (event.data === 'docs:disconnect-layout') {
    ipcRenderer.send('docs:disconnect-layout')
    return
  }
  if (event.data?.type !== 'docs:connect-layout' || event.ports.length !== 1) return
  const { width, height, expectedScale } = event.data
  const deviceScaleFactor = window.devicePixelRatio
  if (
    typeof width !== 'number' ||
    typeof height !== 'number' ||
    expectedScale !== deviceScaleFactor
  ) {
    event.ports[0].close()
    return
  }
  ipcRenderer.postMessage('docs:connect-layout', { width, height, deviceScaleFactor }, [
    event.ports[0],
  ])
})

const api: DesktopApi = {
  getLanguage: () => ipcRenderer.invoke('app:get-language'),
  getSystemLocale: () => ipcRenderer.invoke('docs:system-locale'),
  onLanguageChanged: (handler) => {
    const listener = (
      _event: IpcRendererEvent,
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => handler(lang)
    ipcRenderer.on('app:language-changed', listener)
    return () => ipcRenderer.removeListener('app:language-changed', listener)
  },
  getTheme: () => ipcRenderer.invoke('app:get-theme'),
  onThemeChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, theme: UiTheme) => handler(theme)
    ipcRenderer.on('app:theme-changed', listener)
    return () => ipcRenderer.removeListener('app:theme-changed', listener)
  },
  getDocumentTheme: async () => {
    const result: unknown = await ipcRenderer.invoke('app:get-document-theme')
    return result === 'dark' || result === 'light' ? result : 'follow'
  },
  onDocumentThemeChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, theme: DocTheme) => handler(theme)
    ipcRenderer.on('app:document-theme-changed', listener)
    return () => ipcRenderer.removeListener('app:document-theme-changed', listener)
  },
  getAutoSaveDefault: () => ipcRenderer.invoke('app:get-auto-save-default'),
  onAutoSaveDefaultChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, value: AutoSaveDefault) => handler(value)
    ipcRenderer.on('app:auto-save-default-changed', listener)
    return () => ipcRenderer.removeListener('app:auto-save-default-changed', listener)
  },
  getAuthorName: () => ipcRenderer.invoke('app:get-author-name'),
  onAuthorNameChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, name: unknown) => {
      if (typeof name === 'string') handler(name)
    }
    ipcRenderer.on('app:author-name-changed', listener)
    return () => ipcRenderer.removeListener('app:author-name-changed', listener)
  },
  getAiPanelPrefs: () => ipcRenderer.invoke('app:get-ai-panel-prefs'),
  setAiPanelPrefs: (patch) => ipcRenderer.invoke('app:set-ai-panel-prefs', patch),
  onAiPanelPrefsChanged: (handler) => {
    const listener = (_event: IpcRendererEvent, prefs: AiPanelPrefs) => handler(prefs)
    ipcRenderer.on('app:ai-panel-prefs-changed', listener)
    return () => ipcRenderer.removeListener('app:ai-panel-prefs-changed', listener)
  },
  onChromePressed: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('app:chrome-pressed', listener)
    return () => ipcRenderer.removeListener('app:chrome-pressed', listener)
  },
  zoteroCommand: (command) => ipcRenderer.invoke('zotero:command', command),
  onZoteroRequest: (handler) => {
    const listener = (_event: IpcRendererEvent, request: ZoteroRendererRequest) => handler(request)
    ipcRenderer.on('zotero:request', listener)
    return () => ipcRenderer.removeListener('zotero:request', listener)
  },
  respondToZotero: (response) => ipcRenderer.send('zotero:response', response),
  openDocx: () => ipcRenderer.invoke('docs:open'),
  openDocxPath: (path: string) => ipcRenderer.invoke('docs:open-path', path),
  confirmDocumentReplace: () => ipcRenderer.invoke('docs:confirm-document-replace'),
  convertAltChunkHtml: (html: string) => ipcRenderer.invoke('docs:altchunk-html-to-docx', html),
  openDocxDecrypt: (path: string, password: string) =>
    ipcRenderer.invoke('docs:open-decrypt', path, password),
  setDocPassword: (filePath: string | null, password: string | null) =>
    ipcRenderer.invoke('docs:set-password', filePath, password),
  docPasswordIntentRevision: async () => {
    const revision: unknown = await ipcRenderer.invoke('docs:password-intent-revision')
    return typeof revision === 'number' && Number.isSafeInteger(revision) && revision >= 0
      ? revision
      : 0
  },
  discardDocPasswordIntents: (throughRevision: number) =>
    ipcRenderer.invoke('docs:discard-password-intents', throughRevision),
  consumePendingOpenDocx: () => ipcRenderer.invoke('docs:consume-pending-open'),
  consumeQueuedTabOpenDocx: () => ipcRenderer.invoke('docs:consume-queued-tab-open'),
  consumeNewBlankDoc: () => ipcRenderer.invoke('docs:consume-new-blank'),
  consumeAiDocContent: () => ipcRenderer.invoke('docs:consume-ai-doc-content'),
  reportCreatedDocument: (result) => ipcRenderer.send('docs:created-document', result),
  consumeHeadlessExport: () => ipcRenderer.invoke('docs:consume-headless-export'),
  headlessExportDone: (result: { ok: boolean; error?: string }) =>
    ipcRenderer.send('docs:headless-export-done', result),
  createDocument: (request) => ipcRenderer.invoke('docs:create-document', request),
  onOpenDocx: (handler) => {
    const listener = (_event: IpcRendererEvent, result: Parameters<typeof handler>[0]) =>
      handler(result)
    ipcRenderer.on('docs:opened', listener)
    return () => ipcRenderer.removeListener('docs:opened', listener)
  },
  onRenamedDocx: (handler) => {
    const listener = (_event: IpcRendererEvent, paths: Parameters<typeof handler>[0]) =>
      handler(paths)
    ipcRenderer.on('docs:renamed', listener)
    return () => ipcRenderer.removeListener('docs:renamed', listener)
  },
  saveDocx: (path: string, data: ArrayBuffer, auto?: boolean) =>
    ipcRenderer.invoke('docs:save', path, data, auto === true),
  writeRecoveryCopy: (path: string, data: ArrayBuffer) =>
    ipcRenderer.invoke('docs:write-recovery', path, data),
  writeOpeningRecovery: (path: string, sourceHash: string, data: ArrayBuffer) =>
    ipcRenderer.invoke('docs:write-opening-recovery', path, sourceHash, data),
  onTeardown: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('docs:teardown', listener)
    return () => ipcRenderer.removeListener('docs:teardown', listener)
  },
  respellKick: () => ipcRenderer.invoke('docs:respell-kick'),
  spellDiag: (line: string) => ipcRenderer.send('docs:spell-diag', line),
  armContextMenu: () => ipcRenderer.send('docs:context-menu-arm'),
  claimContextMenu: (seq: number) => {
    ipcRenderer.sendSync('docs:context-menu-claim', seq)
  },
  onContextMenuRequest: (handler) => {
    const listener = (_event: IpcRendererEvent, request: ContextMenuRequest) => handler(request)
    ipcRenderer.on('docs:context-menu', listener)
    return () => ipcRenderer.removeListener('docs:context-menu', listener)
  },
  spellAddWord: (word: string) => ipcRenderer.invoke('docs:spell-add-word', word),
  spellIgnoreWord: (word: string) => ipcRenderer.invoke('docs:spell-ignore-word', word),
  spellReplace: (word: string) => ipcRenderer.invoke('docs:spell-replace', word),
  spellLanguages: () => ipcRenderer.invoke('docs:spell-languages'),
  spellSetLanguages: (langs: string[]) => ipcRenderer.invoke('docs:spell-set-languages', langs),
  saveDocxAs: (defaultName: string, data: ArrayBuffer, sourcePath?: string | null) =>
    ipcRenderer.invoke('docs:save-as', defaultName, data, sourcePath ?? null),
  saveDocxNew: (defaultName: string, data: ArrayBuffer) =>
    ipcRenderer.invoke('docs:save-new', defaultName, data),
  saveDocxTo: (path: string, data: ArrayBuffer, overwrite: boolean, sourcePath?: string | null) =>
    ipcRenderer.invoke('docs:save-to', path, data, overwrite === true, sourcePath ?? null),
  onMcpCommand: (handler) => {
    const listener = (_event: IpcRendererEvent, message: Parameters<typeof handler>[0]) =>
      handler(message)
    ipcRenderer.on('docs:mcp-command', listener)
    return () => ipcRenderer.removeListener('docs:mcp-command', listener)
  },
  reportMcpResult: (result) => ipcRenderer.send('docs:mcp-result', result),
  signalMcpReady: () => ipcRenderer.send('docs:mcp-ready'),
  getRecentFiles: () => ipcRenderer.invoke('docs:recent'),
  pickImage: () => ipcRenderer.invoke('docs:pick-image'),
  pickMergeDataSource: () => ipcRenderer.invoke('docs:merge-data-source'),
  writeMergeOutput: (request: MergeOutputRequest) =>
    ipcRenderer.invoke('docs:merge-output', request),
  fontMetrics: (family: string) => ipcRenderer.invoke('docs:font-metrics', family),
  print: (scale?: number, job?: PrintJobOptions, paper?: PrintPaper) =>
    ipcRenderer.invoke('docs:print', scale, job, paper),
  listPrinters: () => ipcRenderer.invoke('docs:printers'),
  ...(process.platform === 'win32' && {
    getPrintPaper: (job: PrintJobOptions) => ipcRenderer.invoke('docs:get-print-paper', job),
    printPdfParts: (parts: string[], job: PrintJobOptions, paper: PrintPaper) =>
      ipcRenderer.invoke('docs:print-pdf-parts', parts, job, paper),
  }),
  selectDocumentOutput: (request) => ipcRenderer.invoke('docs:select-document-output', request),
  runDocumentOutput: (request) => ipcRenderer.invoke('docs:run-document-output', request),
  cancelDocumentOutput: (id) => ipcRenderer.send('docs:cancel-document-output', id),
  onDocumentOutputProgress: (handler) => {
    const listener = (_event: IpcRendererEvent, ...args: Parameters<typeof handler>) =>
      handler(...args)
    ipcRenderer.on('docs:document-output-progress', listener)
    return () => ipcRenderer.removeListener('docs:document-output-progress', listener)
  },
  reportDocumentOutputProgress: (progress) =>
    ipcRenderer.send('docs:report-document-output-progress', progress),
  exportPdf: (
    defaultName: string,
    pageWidthTwips: number,
    pageHeightTwips: number,
    outPath?: string,
    scale?: number,
    links?: PdfInternalLink[],
  ) =>
    ipcRenderer.invoke(
      'docs:export-pdf',
      defaultName,
      pageWidthTwips,
      pageHeightTwips,
      outPath,
      scale,
      links,
    ),
  exportHtml: (defaultName: string, html: string, outPath?: string) =>
    ipcRenderer.invoke('docs:export-html', defaultName, html, outPath),
  exportMarkdown: (
    defaultName: string,
    markdown: string,
    images: MarkdownImage[],
    outPath?: string,
  ) => ipcRenderer.invoke('docs:export-markdown', defaultName, markdown, images, outPath),
  printPdfBuffer: (pageWidthTwips: number, pageHeightTwips: number, scale?: number) =>
    ipcRenderer.invoke('docs:print-pdf-buffer', pageWidthTwips, pageHeightTwips, scale),
  saveMergedPdf: (
    defaultName: string,
    base64Parts: string[],
    outPath?: string,
    links?: PdfInternalLink[],
  ) => ipcRenderer.invoke('docs:save-merged-pdf', defaultName, base64Parts, outPath, links),
  pickExportImagesTarget: () => ipcRenderer.invoke('docs:pick-export-images-target'),
  exportImageBatch: (batch) => ipcRenderer.invoke('docs:export-image-batch', batch),
  readExportPdfChunk: (pdfPath: string, offset: number) =>
    ipcRenderer.invoke('docs:read-export-pdf-chunk', pdfPath, offset),
  takeExportPdf: (pdfPath: string, discardOnly?: boolean) =>
    ipcRenderer.invoke('docs:take-export-pdf', pdfPath, discardOnly),
  writeExportImage: (dir: string, fileName: string, pngBase64: string) =>
    ipcRenderer.invoke('docs:write-export-image', dir, fileName, pngBase64),
  saveImageAs: (src: string) => ipcRenderer.invoke('docs:save-image-as', src),
  onViewImage: (handler) => {
    const listener = (_event: IpcRendererEvent, src: string) => handler(src)
    ipcRenderer.on(VIEW_IMAGE_CHANNEL, listener)
    return () => ipcRenderer.removeListener(VIEW_IMAGE_CHANNEL, listener)
  },
  getAiSettings: () => ipcRenderer.invoke('ai:get-settings'),
  setAiSettings: (settings: AiSettings) => ipcRenderer.invoke('ai:set-settings', settings),
  onAiSettingsChanged: (handler) => {
    const listener = () => handler()
    ipcRenderer.on('ai:settings-changed', listener)
    return () => ipcRenderer.removeListener('ai:settings-changed', listener)
  },
  openAiModelSettings: () => ipcRenderer.invoke('ai:open-model-settings'),
  openSkillsSettings: () => ipcRenderer.invoke('ai:open-skills-settings'),
  aiChat: (request: AiChatRequest) => ipcRenderer.invoke('ai:chat', request),
  aiStream: (request: AiStreamRequest) => ipcRenderer.invoke('ai:stream', request),
  skillsList: () => ipcRenderer.invoke('ai:skills-list'),
  skillText: (name: string) => ipcRenderer.invoke('ai:skill-text', name),
  runCli: (args: string[]) => ipcRenderer.invoke('ai:run-cli', args),
  aiStreamCancel: (requestId: string) => ipcRenderer.invoke('ai:stream-cancel', requestId),
  aiGskStatus: (withEmail?: boolean) => ipcRenderer.invoke('ai:gsk-status', withEmail),
  aiGskLogin: () => ipcRenderer.invoke('ai:gsk-login'),
  webSearch: (query: string, maxResults?: number) =>
    ipcRenderer.invoke('ai:web-search', query, maxResults),
  imageSearch: (query: string, maxResults?: number) =>
    ipcRenderer.invoke('ai:image-search', query, maxResults),
  analyzeMedia: (op: { mediaUrls: string[]; requirements: string }) =>
    ipcRenderer.invoke('docs:analyze-media', op),
  fetchImage: (url: string) => ipcRenderer.invoke('ai:fetch-image', url),
  aiGenerateImage: (op: { prompt: string; aspectRatio?: string }) =>
    ipcRenderer.invoke('docs:ai-generate-image', op),
  pickAttachments: () => ipcRenderer.invoke('files:pick'),
  addAttachmentPaths: (paths: string[]) => ipcRenderer.invoke('files:add', paths),
  addPastedImage: (data: ArrayBuffer, ext: string) =>
    ipcRenderer.invoke('files:add-pasted-image', data, ext),
  copyImageToClipboard: (dataUrl: string, metaJson?: string) =>
    ipcRenderer.invoke('docs:copy-image-to-clipboard', dataUrl, metaJson),
  readAttachment: (path: string, offset: number, maxChars: number) =>
    ipcRenderer.invoke('files:read', path, offset, maxChars),
  readAttachmentImage: (path: string) => ipcRenderer.invoke('files:read-image', path),
  kbList: () => ipcRenderer.invoke('kb:list'),
  kbSearch: (query: { q: string; limit?: number }) => ipcRenderer.invoke('kb:search', query),
  kbRead: (path: string, offset: number) => ipcRenderer.invoke('kb:read', { path, offset }),
  getPathForFile: (file: File) => webUtils.getPathForFile(file),
  openNewTab: (openPath?: string | null) => ipcRenderer.invoke('win:new', openPath ?? null),
  openSourcePath: (path: string) => ipcRenderer.invoke('home:open-path', path),
  listDocsTabs: () => ipcRenderer.invoke('win:list'),
  focusDocsTab: (id: string) => ipcRenderer.invoke('win:focus', id),
  onAiStream: (handler: (chunk: AiStreamChunk) => void) => {
    const listener = (_event: IpcRendererEvent, chunk: AiStreamChunk) => handler(chunk)
    ipcRenderer.on('ai:stream-chunk', listener)
    return () => ipcRenderer.removeListener('ai:stream-chunk', listener)
  },
  onMenuCommand: (handler: (command: MenuCommand, payload?: string) => void) => {
    const listener = (_event: IpcRendererEvent, command: MenuCommand, payload?: string) =>
      handler(command, payload)
    ipcRenderer.on('menu:command', listener)
    return () => ipcRenderer.removeListener('menu:command', listener)
  },
  onCloseCheck: (handler: () => void) => {
    const listener = () => handler()
    ipcRenderer.on('docs:close-check', listener)
    return () => ipcRenderer.removeListener('docs:close-check', listener)
  },
  reportViewMenuState: (state: { aiSidebar: boolean; darkCanvas: boolean }) =>
    ipcRenderer.send('docs:view-menu-state', {
      aiSidebar: state?.aiSidebar === true,
      darkCanvas: state?.darkCanvas === true,
    }),
  reportCloseCheck: (state: {
    dirty: boolean
    autoSave: boolean
    filePath?: string | null
    opening?: 'loading' | 'failed'
  }) =>
    ipcRenderer.send('docs:close-check-result', {
      dirty: state?.dirty === true,
      autoSave: state?.autoSave === true,
      filePath: typeof state?.filePath === 'string' ? state.filePath : null,
      opening:
        state?.opening === 'loading' || state?.opening === 'failed' ? state.opening : undefined,
    }),
  onCloseSaveRequest: (handler: (recovery?: true) => void) => {
    const listener = (_: unknown, recovery?: true) => handler(recovery === true ? true : undefined)
    ipcRenderer.on('docs:close-save-request', listener)
    return () => ipcRenderer.removeListener('docs:close-save-request', listener)
  },
  reportCloseSaveResult: (ok: boolean) => ipcRenderer.send('docs:close-save-result', ok === true),
}

const projectApi: ProjectApi = {
  resolveChat: (args) => ipcRenderer.invoke('project:resolveChat', args),
  appendChat: (args) => ipcRenderer.invoke('project:appendChat', args),
  loadChat: (args) => ipcRenderer.invoke('project:loadChat', args),
  rebindChat: (args) => ipcRenderer.invoke('project:rebindChat', args),
  listChats: (args) => ipcRenderer.invoke('project:listChats', args),
  deleteChat: (args) => ipcRenderer.invoke('project:deleteChat', args),
}

/**
 * Model file naming: the transport half of `suggestFileName`.
 *
 * Inlined rather than imported — a preload entry must stay a single-file bundle,
 * or the sandbox drops every global it exposed. The `ai:` channel is registered
 * app-wide by the shell rather than by this app, the same arrangement the
 * `project:*` bridge below already depends on.
 *
 * `content` crosses this bridge verbatim and the main process cannot see what
 * this editor withheld, so what the caller hands over is exactly what the model
 * sees. A caller that passed raw document text would undo its own redactions.
 *
 * The global is `aiNamingApi`, not `aiOffice`: `aiOffice` is the shell's home
 * API, and a partial one in an editor window would shadow it there.
 */
const aiNamingApi = {
  suggestFileName: (input: { content: string }) =>
    ipcRenderer.invoke('ai:suggest-file-name', input),
}

contextBridge.exposeInMainWorld('desktop', api)
contextBridge.exposeInMainWorld('aiNamingApi', aiNamingApi)
contextBridge.exposeInMainWorld('projectApi', projectApi)

// open documents dragged from the OS onto this tab as a new shell tab
installDropOpenBridge()
