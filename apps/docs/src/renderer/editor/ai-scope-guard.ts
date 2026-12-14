import { Extension, type Editor } from '@tiptap/core'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { AttrStep, type Step } from '@tiptap/pm/transform'

import { PERM_REGIONS_LOAD } from './perm-regions'
import { PHASED_APPEND } from './streaming-tail-guard'

/**
 * The AI panel's "Selection only" scope (genspark-ai/genoffice#3161): while the
 * agent runs a tool in that mode, every edit must stay inside the blocks the
 * user selected, so the rest of the document is unchanged byte for byte.
 *
 * The range is the span of the selected top-level blocks. It follows every
 * change (an insertion at either edge or inside widens it, so a block the AI
 * adds next to or within the selection stays editable). Edits are refused only
 * while `enforcing` is on, and it is on only for the synchronous stretches in
 * which a tool writes (never across a tool's await), so the user's own typing
 * elsewhere is never blocked, also while a download or a search is pending.
 */
export interface AiScopeGuardStorage {
  /** the scope in the current document, or null when no scoped run is set up */
  range: { from: number; to: number } | null
  /** refuse edits outside `range` (only while an AI tool is writing) */
  enforcing: boolean
  /** edits refused so far; a caller compares it around a change to tell a refused edit */
  blocked: number
  /** edits let through while enforcing; with `blocked` it tells a refused edit from a partial one */
  applied: number
}

declare module '@tiptap/core' {
  interface Storage {
    aiScopeGuard: AiScopeGuardStorage
  }
}

const pluginKey = new PluginKey('aiScopeGuard')

function stepInside(step: Step, range: { from: number; to: number }): boolean {
  if (step instanceof AttrStep) return step.pos >= range.from && step.pos < range.to
  const span = step as { from?: unknown; to?: unknown }
  if (typeof span.from === 'number' && typeof span.to === 'number') {
    return span.from >= range.from && span.to <= range.to
  }
  // document attributes and anything else without a range lie outside every scope
  return false
}

/** every step of `tr` stays inside `range` (mapped step by step through the transaction) */
export function aiScopeAllows(tr: Transaction, range: { from: number; to: number }): boolean {
  if (!tr.docChanged) return true
  // a whole-document load (reload, AI rollback) and the streamed tail of a phased open are not edits
  if (tr.getMeta(PERM_REGIONS_LOAD) || tr.getMeta(PHASED_APPEND)) return true
  // follow-ups the editor appends to an allowed edit (normalizations)
  if (tr.getMeta('appendedTransaction')) return true
  let current = range
  for (let i = 0; i < tr.steps.length; i++) {
    const step = tr.steps[i]!
    if (!stepInside(step, current)) return false
    const map = step.getMap()
    current = { from: map.map(current.from, -1), to: map.map(current.to, 1) }
  }
  return true
}

export const AiScopeGuardExtension = Extension.create<object, AiScopeGuardStorage>({
  name: 'aiScopeGuard',
  addStorage() {
    return { range: null, enforcing: false, blocked: 0, applied: 0 }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin({
        key: pluginKey,
        filterTransaction: (tr) => {
          const range = storage.range
          if (!storage.enforcing || !range) return true
          if (aiScopeAllows(tr, range)) {
            if (tr.docChanged) storage.applied += 1
            return true
          }
          storage.blocked += 1
          return false
        },
        // the range follows every change that went through, the user's included
        appendTransaction: (trs) => {
          const range = storage.range
          if (!range) return null
          let { from, to } = range
          for (const tr of trs) {
            if (!tr.docChanged) continue
            from = tr.mapping.map(from, -1)
            to = tr.mapping.map(to, 1)
          }
          storage.range = { from, to: Math.max(from, to) }
          return null
        },
      }),
    ]
  },
})

/** set up the scope for a run: the span of top-level blocks `startIndex`..`endIndex` (inclusive) */
export function setAiScope(editor: Editor, startIndex: number, endIndex: number): void {
  const storage = editor.storage.aiScopeGuard
  if (!storage) return
  const doc = editor.state.doc
  let from = -1
  let to = -1
  let index = 0
  doc.forEach((node, offset) => {
    if (index === startIndex) from = offset
    if (index === endIndex) to = offset + node.nodeSize
    index++
  })
  storage.range = from >= 0 && to >= from ? { from, to } : null
  storage.enforcing = false
}

export function clearAiScope(editor: Editor): void {
  const storage = editor.storage.aiScopeGuard
  if (!storage) return
  storage.range = null
  storage.enforcing = false
}

/**
 * Run a synchronous write of an AI tool with the scope enforced. A tool that
 * awaits before it writes wraps the write in this: the guard is off while it
 * waits.
 */
export function withAiScopeEnforced<T>(editor: Editor, write: () => T): T {
  const storage = editor.storage.aiScopeGuard
  if (!storage?.range) return write()
  const before = storage.enforcing
  storage.enforcing = true
  try {
    return write()
  } finally {
    storage.enforcing = before
  }
}

/** the scoped range now, or null when no scoped run is set up */
export function aiScopeRange(editor: Editor): { from: number; to: number } | null {
  return editor.storage.aiScopeGuard?.range ?? null
}
