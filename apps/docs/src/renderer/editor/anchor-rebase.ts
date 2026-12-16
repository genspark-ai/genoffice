import type { Block } from '@genoffice/docx-engine'
import { Extension } from '@tiptap/core'
import { Fragment, Mark, type Node as ProseMirrorNode, type Schema } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Step, StepMap, StepResult, type Mappable } from '@tiptap/pm/transform'
import { HEADING_COLLAPSE_KEEP } from './heading-collapse'
import { PERM_REGIONS_LOAD } from './perm-regions'
import { TRACK_IGNORE } from './revisions'
import { SECTION_GUARD_PASS } from './section-edit-guard'

export interface TopLevelAttrPatch {
  readonly pos: number
  readonly attrs: Readonly<Record<string, unknown>>
}

export interface AnchorRebaseTransition {
  readonly fromEpoch: number | null
  readonly toEpoch: number
  readonly indexMap: ReadonlyMap<number, number>
}

export type AnchorRebaseMeta =
  | ({ readonly kind: 'transition' } & AnchorRebaseTransition)
  | { readonly kind: 'reset'; readonly epoch: number | null }

export interface AnchorRebaseState {
  readonly currentEpoch: number | null
  readonly transitions: ReadonlyMap<
    number | null,
    { readonly toEpoch: number; readonly indexMap: ReadonlyMap<number, number> }
  >
}

export const ANCHOR_REBASE_META = 'docAnchorRebase'
export const anchorRebaseKey = new PluginKey<AnchorRebaseState>('docAnchorRebase')

const BATCH_STEP_ID = 'docAnchorRebase'
const COMMON_REBASE_ATTRS = new Set(['docxIndex', 'docxEpoch', 'aiChanged'])
const TABLE_REBASE_ATTRS = new Set(['originalStructure', 'originalFormatting'])
const REGENERABLE_BLOCK_TYPES = new Set(['paragraph', 'heading', 'listItem', 'table'])

/**
 * Single-pass ProseMirror Step applying attribute patches to multiple top-level
 * blocks in one `O(N)` Fragment rebuild instead of dispatching `N..2N` `AttrStep`s.
 */
export class BatchTopLevelAttrStep extends Step {
  readonly patches: readonly TopLevelAttrPatch[]

  constructor(patches: readonly TopLevelAttrPatch[]) {
    super()
    this.patches = patches
  }

  apply(doc: ProseMirrorNode): StepResult {
    if (this.patches.length === 0) return StepResult.ok(doc)
    const nextChildren: ProseMirrorNode[] = []
    let pIdx = 0
    let offset = 0
    for (let i = 0; i < doc.childCount; i++) {
      const child = doc.child(i)
      const patch = pIdx < this.patches.length ? this.patches[pIdx] : null
      if (patch && patch.pos === offset) {
        nextChildren.push(
          child.type.create({ ...child.attrs, ...patch.attrs }, child.content, child.marks),
        )
        pIdx++
      } else if (patch && patch.pos < offset) {
        return StepResult.fail(
          `BatchTopLevelAttrStep target pos ${patch.pos} does not align with block boundary at ${offset}`,
        )
      } else {
        nextChildren.push(child)
      }
      offset += child.nodeSize
    }
    if (pIdx < this.patches.length) {
      return StepResult.fail(
        `BatchTopLevelAttrStep target pos ${this.patches[pIdx].pos} is out of bounds (${offset})`,
      )
    }
    return StepResult.ok(doc.copy(Fragment.fromArray(nextChildren)))
  }

  getMap(): StepMap {
    return StepMap.empty
  }

  invert(doc: ProseMirrorNode): BatchTopLevelAttrStep {
    const inverted: TopLevelAttrPatch[] = []
    let pIdx = 0
    let offset = 0
    for (let i = 0; i < doc.childCount && pIdx < this.patches.length; i++) {
      const child = doc.child(i)
      const patch = this.patches[pIdx]
      if (patch.pos === offset) {
        const prevAttrs: Record<string, unknown> = {}
        for (const key of Object.keys(patch.attrs)) {
          prevAttrs[key] = key in child.attrs ? child.attrs[key] : null
        }
        inverted.push({ pos: patch.pos, attrs: prevAttrs })
        pIdx++
      }
      offset += child.nodeSize
    }
    return new BatchTopLevelAttrStep(inverted)
  }

  map(mapping: Mappable): Step | null {
    const mapped: TopLevelAttrPatch[] = []
    for (const patch of this.patches) {
      const res = mapping.mapResult(patch.pos, 1)
      if (!res.deletedAfter) {
        mapped.push({ pos: res.pos, attrs: patch.attrs })
      }
    }
    return mapped.length === 0 ? null : new BatchTopLevelAttrStep(mapped)
  }

  toJSON(): { stepType: string; patches: readonly TopLevelAttrPatch[] } {
    return { stepType: BATCH_STEP_ID, patches: this.patches }
  }

  static fromJSON(_schema: Schema, json: { patches?: TopLevelAttrPatch[] }): BatchTopLevelAttrStep {
    return new BatchTopLevelAttrStep(json.patches ?? [])
  }
}

try {
  Step.jsonID(BATCH_STEP_ID, BatchTopLevelAttrStep)
} catch {
  // Already registered across hot reloads or Vitest worker re-imports.
}

/** Deep-equality check for ProseMirror node attribute values. */
export function attrsEqual(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') return false
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length) return false
    for (let i = 0; i < a.length; i++) {
      if (!attrsEqual(a[i], b[i])) return false
    }
    return true
  }
  const recA = a as Record<string, unknown>
  const recB = b as Record<string, unknown>
  const keysA = Object.keys(recA)
  const keysB = Object.keys(recB)
  if (keysA.length !== keysB.length) return false
  for (const key of keysA) {
    if (!Object.prototype.hasOwnProperty.call(recB, key)) return false
    if (!attrsEqual(recA[key], recB[key])) return false
  }
  return true
}

function isRebaseAttr(nodeTypeName: string, key: string): boolean {
  if (COMMON_REBASE_ATTRS.has(key)) return true
  return nodeTypeName === 'docTable' && TABLE_REBASE_ATTRS.has(key)
}

/**
 * Compare `liveDoc` and `rebasedDoc` block-for-block.
 * Returns one grouped patch per top-level block whose anchor/rebase attributes
 * changed when the two docs match in structure, marks, child content, and all
 * non-rebase attributes; returns `null` when a full `setContent()` is needed.
 */
export function planAnchorRebase(
  liveDoc: ProseMirrorNode,
  rebasedDoc: ProseMirrorNode,
): TopLevelAttrPatch[] | null {
  if (liveDoc.childCount !== rebasedDoc.childCount) return null
  const patches: TopLevelAttrPatch[] = []
  let pos = 0
  for (let i = 0; i < liveDoc.childCount; i++) {
    const liveChild = liveDoc.child(i)
    const rebasedChild = rebasedDoc.child(i)
    if (liveChild.type !== rebasedChild.type) return null
    if (!Mark.sameSet(liveChild.marks, rebasedChild.marks)) return null
    if (!liveChild.content.eq(rebasedChild.content)) return null

    const liveAttrs = liveChild.attrs
    const rebasedAttrs = rebasedChild.attrs
    const keys = new Set([...Object.keys(liveAttrs), ...Object.keys(rebasedAttrs)])
    let changedAttrs: Record<string, unknown> | null = null
    for (const key of keys) {
      if (attrsEqual(liveAttrs[key], rebasedAttrs[key])) continue
      if (!isRebaseAttr(liveChild.type.name, key)) return null
      changedAttrs ??= {}
      changedAttrs[key] = rebasedAttrs[key]
    }
    if (changedAttrs) {
      patches.push({ pos, attrs: changedAttrs })
    }
    pos += liveChild.nodeSize
  }
  return patches
}

/**
 * Build an `oldDocxIndex -> newDocxIndex` map for blocks belonging to `fromEpoch`
 * when `liveDoc` and `rebasedDoc` align 1:1. Any `fromEpoch` index missing from
 * the returned map was removed before or during the save.
 */
export function buildRebaseIndexMap(
  liveDoc: ProseMirrorNode,
  rebasedDoc: ProseMirrorNode,
  fromEpoch: number | null,
): Map<number, number> {
  const indexMap = new Map<number, number>()
  if (liveDoc.childCount !== rebasedDoc.childCount) return indexMap
  for (let i = 0; i < liveDoc.childCount; i++) {
    const liveChild = liveDoc.child(i)
    const rebasedChild = rebasedDoc.child(i)
    const oldIdx = liveChild.attrs.docxIndex
    const newIdx = rebasedChild.attrs.docxIndex
    const liveEpoch = (liveChild.attrs.docxEpoch as number | null | undefined) ?? null
    if (typeof oldIdx === 'number' && typeof newIdx === 'number' && liveEpoch === fromEpoch) {
      indexMap.set(oldIdx, newIdx)
    }
  }
  return indexMap
}

/**
 * Resolve a stale `(fromEpoch, index)` anchor forward through saved epoch
 * transitions to `state.currentEpoch`. Returns `null` if the block was
 * removed or its epoch lineage is broken.
 */
export function resolveEpochIndex(
  state: AnchorRebaseState,
  fromEpoch: number | null,
  index: number,
): number | null {
  if (state.currentEpoch === null) return null
  let epoch: number | null = fromEpoch
  let current = index
  const maxHops = state.transitions.size
  for (let hop = 0; hop < maxHops && epoch !== state.currentEpoch; hop++) {
    const edge = state.transitions.get(epoch)
    if (!edge) return null
    const next = edge.indexMap.get(current)
    if (next === undefined) return null
    current = next
    epoch = edge.toEpoch
  }
  return epoch === state.currentEpoch ? current : null
}

/**
 * Returns true if `originalBlocks` contained a non-regenerable `docProtected`
 * block whose active-epoch `docxIndex` is no longer present in `liveDoc`.
 * Once pruned from the saved `.docx`, undoing back to that node would
 * resurrect a hollow anchor without its original XML or package parts.
 */
export function droppedProtectedAnchor(
  originalBlocks: readonly Block[],
  liveDoc: ProseMirrorNode,
  expectedEpoch: number | null,
): boolean {
  const originalProtected = new Set<number>()
  for (const block of originalBlocks) {
    if (!block.hidden && block.docxIndex !== null && !REGENERABLE_BLOCK_TYPES.has(block.type)) {
      originalProtected.add(block.docxIndex)
    }
  }
  if (originalProtected.size === 0) return false
  for (let i = 0; i < liveDoc.childCount; i++) {
    const child = liveDoc.child(i)
    if (child.type.name !== 'docProtected') continue
    const idx = child.attrs.docxIndex
    if (typeof idx !== 'number') continue
    if (expectedEpoch === null || (child.attrs.docxEpoch ?? null) === expectedEpoch) {
      originalProtected.delete(idx)
    }
  }
  return originalProtected.size > 0
}

/** Infer the initial active anchor epoch from a freshly loaded document. */
export function inferDocEpoch(doc: ProseMirrorNode): number | null {
  for (let i = 0; i < doc.childCount; i++) {
    const ep = doc.child(i).attrs.docxEpoch
    if (typeof ep === 'number') return ep
  }
  return null
}

function clearTableCacheAttrs(
  attrs: Readonly<Record<string, unknown>>,
  nextAttrs: Record<string, unknown>,
  nodeTypeName: string,
): void {
  if (nodeTypeName !== 'docTable') return
  if ((attrs.originalStructure ?? null) !== null) nextAttrs.originalStructure = null
  if ((attrs.originalFormatting ?? null) !== null) nextAttrs.originalFormatting = null
}

/**
 * Keeps `docxIndex` / `docxEpoch` accurate in the live document right after any
 * Undo/Redo (`history$`) transaction so no stale or duplicate anchor can linger
 * for other features (`reference-commands`, `table-formula`, `ai`, etc.) or
 * cause the next save to drop/degrade restored blocks.
 */
export const AnchorRebaseExtension = Extension.create({
  name: 'anchorRebase',

  addProseMirrorPlugins() {
    return [
      new Plugin<AnchorRebaseState>({
        key: anchorRebaseKey,
        state: {
          init(_config, instance) {
            return { currentEpoch: inferDocEpoch(instance.doc), transitions: new Map() }
          },
          apply(tr, value) {
            const meta = tr.getMeta(ANCHOR_REBASE_META) as AnchorRebaseMeta | undefined
            if (!meta) return value
            if (meta.kind === 'reset') {
              return { currentEpoch: meta.epoch, transitions: new Map() }
            }
            const transitions = new Map(value.transitions)
            if (meta.fromEpoch !== meta.toEpoch) {
              transitions.set(meta.fromEpoch, {
                toEpoch: meta.toEpoch,
                indexMap: meta.indexMap,
              })
            }
            return { currentEpoch: meta.toEpoch, transitions }
          },
        },
        appendTransaction(transactions, _oldState, newState) {
          if (!transactions.some((tr) => tr.docChanged && Boolean(tr.getMeta('history$')))) {
            return null
          }
          const pluginState = anchorRebaseKey.getState(newState)
          if (!pluginState || pluginState.currentEpoch === null) return null
          const currentEpoch = pluginState.currentEpoch

          // Pass 1: active-epoch nodes already present keep first claim on their `docxIndex`.
          const claimedOwner = new Map<number, number>()
          for (let i = 0; i < newState.doc.childCount; i++) {
            const child = newState.doc.child(i)
            const idx = child.attrs.docxIndex
            const ep = (child.attrs.docxEpoch as number | null | undefined) ?? null
            if (typeof idx === 'number' && ep === currentEpoch && !claimedOwner.has(idx)) {
              claimedOwner.set(idx, i)
            }
          }
          const usedIndices = new Set<number>(claimedOwner.keys())

          // Pass 2: remap stale-epoch anchors forward or clear deleted / duplicate anchors.
          const patches: TopLevelAttrPatch[] = []
          let pos = 0
          for (let i = 0; i < newState.doc.childCount; i++) {
            const child = newState.doc.child(i)
            const idx = child.attrs.docxIndex as number | null | undefined
            const ep = (child.attrs.docxEpoch as number | null | undefined) ?? null
            const nextAttrs: Record<string, unknown> = {}

            if (idx === null || idx === undefined) {
              if (ep !== null) nextAttrs.docxEpoch = null
            } else if (typeof idx === 'number' && ep === currentEpoch) {
              if (claimedOwner.get(idx) !== i) {
                nextAttrs.docxIndex = null
                nextAttrs.docxEpoch = null
                clearTableCacheAttrs(child.attrs, nextAttrs, child.type.name)
              }
            } else if (typeof idx === 'number') {
              const resolved = resolveEpochIndex(pluginState, ep, idx)
              if (resolved !== null && !usedIndices.has(resolved)) {
                usedIndices.add(resolved)
                if (!attrsEqual(idx, resolved)) nextAttrs.docxIndex = resolved
                nextAttrs.docxEpoch = currentEpoch
                clearTableCacheAttrs(child.attrs, nextAttrs, child.type.name)
              } else {
                nextAttrs.docxIndex = null
                if (ep !== null) nextAttrs.docxEpoch = null
                clearTableCacheAttrs(child.attrs, nextAttrs, child.type.name)
              }
            }

            if (Object.keys(nextAttrs).length > 0) {
              patches.push({ pos, attrs: nextAttrs })
            }
            pos += child.nodeSize
          }

          if (patches.length === 0) return null
          const tr = newState.tr
            .step(new BatchTopLevelAttrStep(patches))
            .setMeta('addToHistory', false)
            .setMeta(TRACK_IGNORE, true)
            .setMeta(HEADING_COLLAPSE_KEEP, true)
            .setMeta(PERM_REGIONS_LOAD, true)
            .setMeta(SECTION_GUARD_PASS, true)
          if (newState.storedMarks !== null) {
            tr.setStoredMarks(newState.storedMarks)
          }
          return tr
        },
      }),
    ]
  },
})
