/**
 * Continuity Camera ("Import from iPhone or iPad") for the shell.
 *
 * macOS owns the whole experience: the menu item, the device list, the capture
 * UI on the iPhone and the pasteboard hand-back. This module only carries the
 * pieces Electron cannot express — the NSMenuItem identifier and the
 * NSServicesMenuRequestor — plus the routing back to the editor that asked.
 *
 * The native half is optional: without it (or off macOS) the feature simply
 * stays absent.
 */
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { app, webContents } from 'electron'
import { contextMenuLabels, setContextMenuExtraItems } from '@genoffice/electron-utils'

export interface ContinuityImport {
  kind: 'png' | 'pdf'
  /** Base64 payload of the PNG or PDF the system captured. */
  data: string
}

interface ContinuityAddon {
  enable(callback: (json: string) => void): void
  setFileMenuLabel(label: string): void
  /** Wording for the injected item, used when AppKit cannot localize the bundle. */
  setImportMenuLabel(label: string): void
  showImportMenu(): void
}

let addon: ContinuityAddon | null | undefined
/** Editor webContents that asked for the import (right-click path). */
let requestedTarget: number | null = null
/** Last editor webContents that had focus, used by the menu-bar path. */
let lastEditorTarget: number | null = null
let deliver: ((payload: ContinuityImport) => void) | null = null

/** Editor renderers load the app bundles from the custom protocol; the home screen does not. */
function isEditorContents(id: number): boolean {
  const contents = webContents.fromId(id)
  if (!contents || contents.isDestroyed()) return false
  return contents.getURL().startsWith('genoffice-app://')
}

function nativeAddonPath(): string | null {
  const candidates = [
    // Development: apps/shell/out/main -> apps/shell/native/...
    join(__dirname, '../../native/continuity-camera/build/Release/genoffice_continuity.node'),
    // Packaged: resources/native/...
    join(process.resourcesPath ?? '', 'native', 'continuity-camera', 'genoffice_continuity.node'),
  ]
  for (const candidate of candidates) if (candidate && existsSync(candidate)) return candidate
  return null
}

function loadAddon(): ContinuityAddon | null {
  if (process.platform !== 'darwin') return null
  if (addon !== undefined) return addon
  addon = null
  const path = nativeAddonPath()
  if (!path) return addon
  try {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    addon = require(path) as ContinuityAddon
    addon.enable((json) => {
      let payload: ContinuityImport
      try {
        const parsed = JSON.parse(json) as Partial<ContinuityImport> & { kind?: string }
        if ((parsed.kind !== 'png' && parsed.kind !== 'pdf') || typeof parsed.data !== 'string')
          return
        payload = { kind: parsed.kind, data: parsed.data }
      } catch {
        return
      }
      const targetId = resolveTarget()
      const target = targetId === null ? null : webContents.fromId(targetId)
      if (target && !target.isDestroyed()) {
        target.send('continuity:imported', payload)
      } else {
        deliver?.(payload)
      }
      requestedTarget = null
      app.focus({ steal: true })
    })
  } catch (error) {
    console.warn('[continuity-camera] native module unavailable:', error)
    addon = null
  }
  return addon
}

function resolveTarget(): number | null {
  if (requestedTarget !== null && isEditorContents(requestedTarget)) return requestedTarget
  const focused = webContents.getFocusedWebContents()
  if (focused && isEditorContents(focused.id)) return focused.id
  if (lastEditorTarget !== null && isEditorContents(lastEditorTarget)) return lastEditorTarget
  return null
}

/** True when the feature can be offered at all. */
export function continuityCameraAvailable(): boolean {
  return loadAddon() !== null
}

/** Keep the native menu injection pointed at the current File menu label. */
export function primeContinuityMenu(label: string, importLabel?: string): void {
  const native = loadAddon()
  if (!native) return
  native.setFileMenuLabel(label)
  // Electron bundles ship no .lproj, so AppKit's own wording resolves to its
  // "unlocalized" marker; this is the label that stands in for it.
  if (importLabel) native.setImportMenuLabel(importLabel)
}

/** Remember which editor asked, then show the system device/capture menu. */
export function requestContinuityImport(webContentsId: number): boolean {
  const native = loadAddon()
  if (!native) return false
  requestedTarget = webContentsId
  native.showImportMenu()
  return true
}

/** Offer "Import from iPhone or iPad…" at the top of every native context menu. */
export function installContinuityContextMenu(getLang: () => string): void {
  setContextMenuExtraItems((contents) => {
    if (!continuityCameraAvailable()) return []
    return [
      {
        label: contextMenuLabels(getLang()).importFromDevice,
        click: () => requestContinuityImport(contents.id),
      },
    ]
  })
}

/** Track the focused editor so the menu-bar entry knows where the image goes. */
export function watchContinuityTargets(): void {
  app.on('web-contents-created', (_event, contents) => {
    contents.on('focus', () => {
      if (isEditorContents(contents.id)) lastEditorTarget = contents.id
    })
    contents.on('destroyed', () => {
      if (lastEditorTarget === contents.id) lastEditorTarget = null
      if (requestedTarget === contents.id) requestedTarget = null
    })
  })
}

/** Fallback delivery when no editor webContents can be resolved. */
export function setContinuityFallback(handler: (payload: ContinuityImport) => void): void {
  deliver = handler
}
