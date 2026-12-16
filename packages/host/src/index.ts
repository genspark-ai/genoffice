import { createLocalHost } from './local'
import type { OfficeHost } from './types'

export type * from './types'
export { createLocalHost, downloadBytes, adoptLocalFile } from './local'
export { createDesktopHost, desktopBridge, type DesktopBridge } from './desktop'
export { createLocalPrefStore, createIndexedDbDraftStore } from './stores'
export { bytesToBase64, base64ToBytes, basename, blobUrl, mimeOf } from './bytes'

let current: OfficeHost | null = null

/** install the host before the editor mounts (the Foundry widget entry calls this) */
export function setHost(host: OfficeHost): void {
  current = host
}

/** the host the editor runs in; a plain browser tab unless one was installed */
export function getHost(): OfficeHost {
  return (current ??= createLocalHost())
}
