import { createIndexedDbDraftStore, createLocalPrefStore } from './stores'
import type {
  ExportRequest,
  HostDocument,
  OfficeApp,
  OfficeHost,
  PickOptions,
  SaveRequest,
  SaveResult,
} from './types'

/**
 * The desktop app (apps/desktop): the editor runs in an Electron window and
 * reaches the computer's files through the bridge its preload script exposes
 * as `window.genofficeDesktop`. Documents are real files: ids are absolute
 * paths, Open and Save As use the system's dialogs, and Save writes back into
 * the file. The main process only writes to a path the user picked or opened
 * in that window, so an id is never a free-form write target.
 */

/** what apps/desktop/src/preload exposes; every call is one IPC round trip */
export interface DesktopBridge {
  readonly version: 1
  initialDocument(app: OfficeApp): Promise<HostDocument | null>
  pickDocument(options: PickOptions): Promise<HostDocument | null>
  saveDocument(request: SaveRequest): Promise<SaveResult>
  exportFile(request: { name: string; bytes: Uint8Array; mime: string }): Promise<SaveResult>
  userName(): Promise<string>
}

declare global {
  interface Window {
    genofficeDesktop?: DesktopBridge
  }
}

/** the bridge, when this page runs in the desktop app */
export function desktopBridge(): DesktopBridge | null {
  if (typeof window === 'undefined') return null
  const bridge = window.genofficeDesktop
  return bridge && bridge.version === 1 ? bridge : null
}

export function createDesktopHost(bridge: DesktopBridge): OfficeHost {
  const prefs = createLocalPrefStore()
  return {
    kind: 'desktop',
    initialDocument: (app: OfficeApp) => bridge.initialDocument(app),
    pickDocument: (options: PickOptions) =>
      bridge.pickDocument({ accept: [...options.accept], description: options.description }),
    saveDocument: (request: SaveRequest) => bridge.saveDocument(request),
    async exportFile(request: ExportRequest): Promise<SaveResult> {
      // a Blob cannot cross the bridge; its bytes can
      const bytes =
        request.bytes instanceof Uint8Array
          ? request.bytes
          : new Uint8Array(await request.bytes.arrayBuffer())
      return bridge.exportFile({ name: request.name, bytes, mime: request.mime })
    },
    async userName(): Promise<string> {
      // the name the user set in the editor wins over the account name
      const chosen = prefs.get('authorName', '')
      return chosen || (await bridge.userName()) || 'Author'
    },
    prefs,
    drafts: createIndexedDbDraftStore(),
  }
}
