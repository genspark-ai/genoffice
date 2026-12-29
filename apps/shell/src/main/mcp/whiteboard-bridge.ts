import { webContents } from 'electron'
import { applyWhiteboardOps, whiteboardPage } from '../../../../whiteboard/src/main/whiteboard-main'
import type { OpenDocumentTab } from '../../shared/tabs-api'
import type { OpenTargetDeps } from './open-documents-bridge'
import { resolveOpenWhiteboard } from './tools/open-documents-tools'
import type { WhiteboardControl, WhiteboardTargetResolver } from './tools/whiteboard-tools'

/**
 * Shell-main half of the MCP → whiteboard bridge. The board lives in the tab's
 * editor, which owns undo and the saved-state numbering, so a change is handed to
 * the editor and comes back as an ordinary board update; reads use the copy the
 * main process keeps in step with it.
 */

function contentsOf(wcId: number): Electron.WebContents {
  const wc = webContents.fromId(wcId)
  if (!wc || wc.isDestroyed()) throw new Error('the whiteboard tab was closed')
  return wc
}

export function createWhiteboardControl(): WhiteboardControl {
  return {
    read: (wcId, page) => whiteboardPage(contentsOf(wcId), page),
    applyOps: (wcId, ops, atomic, page) => applyWhiteboardOps(contentsOf(wcId), ops, atomic, page),
  }
}

export function createWhiteboardTargetResolver(deps: OpenTargetDeps): WhiteboardTargetResolver {
  return async (target, options) => {
    const doc: OpenDocumentTab = resolveOpenWhiteboard(await deps.list(), target)
    const contents = deps.webContentsFor(doc.id)
    if (!contents || contents.isDestroyed()) throw new Error(`"${doc.title}" is no longer open`)
    if (options?.focus && !doc.active) {
      try {
        deps.activate?.(doc.id)
        deps.revealWindow?.(doc.id)
      } catch (error) {
        console.warn('[mcp] could not bring the whiteboard into view:', error)
      }
    }
    return contents.id
  }
}
