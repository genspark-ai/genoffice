import type { Block } from '@genoffice/docx-engine'
import { Extension } from '@tiptap/core'
import { Fragment, Mark, type Node as ProseMirrorNode, type Schema } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Step, StepMap, StepResult, type Mappable, type Transform } from '@tiptap/pm/transform'
import { HEADING_COLLAPSE_KEEP } from './heading-collapse'
import { PERM_REGIONS_LOAD } from './perm-regions'
import { TRACK_IGNORE } from './revisions'
import { SECTION_GUARD_PASS } from './section-edit-guard'
import { PHASED_APPEND } from './streaming-tail-guard'

export interface TopLevelAttrPatch {
  readonly pos: number
  readonly attrs: Readonly<Record<string, unknown>>
}

export interface TableSignature {
  readonly originalStructure: string | null
  readonly originalFormatting: string | null
}

export interface AnchorRebaseTransition {
  readonly fromEpoch: number | null
  readonly toEpoch: number
  readonly indexMap: ReadonlyMap<number, number>
  readonly tableSignatures?: ReadonlyMap<number, TableSignature>
}

export type AnchorRebaseMeta =
  | ({ readonly kind: 'transition' } & AnchorRebaseTransition)
  | {
      readonly kind: 'reset'
      readonly epoch: number | null
      /** a save that rewrote the document: where the blocks of the epoch before it went, so a
       *  snapshot taken before the save (an assistant turn's rollback point) still finds them */
      readonly carry?: AnchorCarry
    }
  | { readonly kind: 'remap' }

export interface AnchorCarry {
  readonly fromEpoch: number | null
  readonly indexMap: ReadonlyMap<number, number>
}

export interface AnchorRebaseState {
  readonly currentEpoch: number | null
  readonly transitions: ReadonlyMap<
    number | null,
    { readonly toEpoch: number; readonly indexMap: ReadonlyMap<number, number> }
  >
  readonly tableSignatures: ReadonlyMap<number, TableSignature>
}

export const ANCHOR_REBASE_META = 'docAnchorRebase'
export const anchorRebaseKey = new PluginKey<AnchorRebaseState>('docAnchorRebase')

const BATCH_STEP_ID = 'docAnchorRebase'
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

/** Marks without the run properties the file held for them when it was read. */
function marksBesidesFileProps(marks: readonly Mark[]): Mark[] {
  const out: Mark[] = []
  for (const mark of marks) {
    if (!('rawRPr' in mark.attrs)) out.push(mark)
    else {
      const bare = mark.type.create({ ...mark.attrs, rawRPr: null })
      if (!bare.eq(mark.type.create())) out.push(bare)
    }
  }
  return out
}

interface Piece {
  text: string | null
  node: ProseMirrorNode | null
  marks: Mark[]
}

function piecesOf(content: Fragment): Piece[] {
  const out: Piece[] = []
  content.forEach((child) => {
    const marks = marksBesidesFileProps(child.marks)
    const last = out[out.length - 1]
    if (!child.isText) out.push({ text: null, node: child, marks })
    else if (last?.text != null && Mark.sameSet(last.marks, marks)) last.text += child.text ?? ''
    else out.push({ text: child.text ?? '', node: null, marks })
  })
  return out
}

/** what the save settles for a note mark: a copied one gets a note of its own there */
const NOTE_MARK_ATTRS = ['id', 'num']

/** Gives the note marks of `tr` the note the saved file holds for each, mark by mark. */
export function adoptSavedNotes(tr: Transform, savedDoc: ProseMirrorNode): void {
  savedDoc.descendants((saved, pos) => {
    if (saved.type.name !== 'docNoteRef') return
    for (const key of NOTE_MARK_ATTRS) {
      if (tr.doc.nodeAt(pos)?.attrs[key] !== saved.attrs[key])
        tr.setNodeAttribute(pos, key, saved.attrs[key])
    }
  })
}

/**
 * Whether the saved content is the live content with nothing but `rawRPr` and the notes
 * of its marks (see `adoptSavedNotes`) changed: a run
 * written for the first time, or written with other formatting, reads back with the
 * properties the file now holds for it. The live marks are the ones the undo history
 * names (taking a mark back off needs it attribute for attribute), and a save from them
 * writes the same file again.
 */
function differsInFilePropsOnly(live: Fragment, saved: Fragment): boolean {
  if (live.size !== saved.size) return false
  const a = piecesOf(live)
  const b = piecesOf(saved)
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    const x = a[i]
    const y = b[i]
    if (x.text !== y.text || !Mark.sameSet(x.marks, y.marks)) return false
    if (!x.node || !y.node) continue
    if (x.node.type !== y.node.type) return false
    const keys = new Set([...Object.keys(x.node.attrs), ...Object.keys(y.node.attrs)])
    for (const key of keys) {
      if (key === 'rawRPr') continue
      if (x.node.type.name === 'docNoteRef' && NOTE_MARK_ATTRS.includes(key)) continue
      if (!attrsEqual(x.node.attrs[key], y.node.attrs[key])) return false
    }
    if (!differsInFilePropsOnly(x.node.content, y.node.content)) return false
  }
  return true
}

/**
 * Compare `liveDoc` and `rebasedDoc` block-for-block.
 * Returns one grouped patch per top-level block whose attributes read differently
 * in the saved file when the content is the same (run properties the file holds
 * aside); returns `null` when a full `setContent()` is needed.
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
    if (
      !liveChild.content.eq(rebasedChild.content) &&
      !differsInFilePropsOnly(liveChild.content, rebasedChild.content)
    )
      return null

    const liveAttrs = liveChild.attrs
    const rebasedAttrs = rebasedChild.attrs
    const keys = new Set([...Object.keys(liveAttrs), ...Object.keys(rebasedAttrs)])
    let changedAttrs: Record<string, unknown> | null = null
    for (const key of keys) {
      if (attrsEqual(liveAttrs[key], rebasedAttrs[key])) continue
      changedAttrs ??= {}
      changedAttrs[key] = rebasedAttrs[key]
    }
    if (changedAttrs) patches.push({ pos, attrs: changedAttrs })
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
    // First node carrying `oldIdx` owns the original disk block in pmDocToSavePlan;
    // split twins must not overwrite it with the newly emitted second half's index.
    if (
      typeof oldIdx === 'number' &&
      typeof newIdx === 'number' &&
      liveEpoch === fromEpoch &&
      !indexMap.has(oldIdx)
    ) {
      indexMap.set(oldIdx, newIdx)
    }
  }
  return indexMap
}

/**
 * Snapshot disk table signatures (`originalStructure`, `originalFormatting`) keyed
 * by `docxIndex` for `expectedEpoch` (first occurrence owns the anchor).
 */
export function buildRebaseTableSignatures(
  doc: ProseMirrorNode,
  expectedEpoch: number | null,
): Map<number, TableSignature> {
  const signatures = new Map<number, TableSignature>()
  for (let i = 0; i < doc.childCount; i++) {
    const child = doc.child(i)
    if (child.type.name !== 'docTable') continue
    const idx = child.attrs.docxIndex
    const ep = (child.attrs.docxEpoch as number | null | undefined) ?? null
    if (typeof idx === 'number' && ep === expectedEpoch && !signatures.has(idx)) {
      signatures.set(idx, {
        originalStructure: (child.attrs.originalStructure as string | null | undefined) ?? null,
        originalFormatting: (child.attrs.originalFormatting as string | null | undefined) ?? null,
      })
    }
  }
  return signatures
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
 * Keeps `docxIndex` / `docxEpoch` (and `docTable` disk signatures) aligned with
 * the active save epoch after any non-rebase `tr.docChanged` transaction (such as
 * Undo/Redo or AI rollback `setContent`). Deleted or unreachable stale-epoch
 * anchors are cleared, while same-epoch duplicates and remapped collisions are
 * intentionally preserved so split twins strip inherited bookmarks/`pPrChange`
 * and cloned `docProtected` blocks clone from `originalXml` on the next save.
 */
export const AnchorRebaseExtension = Extension.create({
  name: 'anchorRebase',

  addProseMirrorPlugins() {
    return [
      new Plugin<AnchorRebaseState>({
        key: anchorRebaseKey,
        state: {
          init(_config, instance) {
            const currentEpoch = inferDocEpoch(instance.doc)
            return {
              currentEpoch,
              transitions: new Map(),
              tableSignatures:
                currentEpoch !== null
                  ? buildRebaseTableSignatures(instance.doc, currentEpoch)
                  : new Map(),
            }
          },
          apply(tr, value) {
            const meta = tr.getMeta(ANCHOR_REBASE_META) as AnchorRebaseMeta | undefined
            if (!meta || meta.kind === 'remap') return value
            if (meta.kind === 'reset') {
              const kept = new Map<
                number | null,
                { readonly toEpoch: number; readonly indexMap: ReadonlyMap<number, number> }
              >()
              if (meta.carry && meta.epoch !== null && meta.carry.fromEpoch !== meta.epoch) {
                for (const [from, edge] of value.transitions) kept.set(from, edge)
                kept.set(meta.carry.fromEpoch, {
                  toEpoch: meta.epoch,
                  indexMap: meta.carry.indexMap,
                })
              }
              return {
                currentEpoch: meta.epoch,
                transitions: kept,
                tableSignatures:
                  meta.epoch !== null ? buildRebaseTableSignatures(tr.doc, meta.epoch) : new Map(),
              }
            }
            const transitions = new Map(value.transitions)
            if (meta.fromEpoch !== meta.toEpoch) {
              transitions.set(meta.fromEpoch, {
                toEpoch: meta.toEpoch,
                indexMap: meta.indexMap,
              })
            }
            return {
              currentEpoch: meta.toEpoch,
              transitions,
              tableSignatures: meta.tableSignatures ?? value.tableSignatures,
            }
          },
        },
        appendTransaction(transactions, _oldState, newState) {
          if (
            !transactions.some(
              (tr) =>
                tr.docChanged && !tr.getMeta(ANCHOR_REBASE_META) && !tr.getMeta(PHASED_APPEND),
            )
          ) {
            return null
          }
          const pluginState = anchorRebaseKey.getState(newState)
          if (!pluginState || pluginState.currentEpoch === null) return null
          const currentEpoch = pluginState.currentEpoch

          // Remap stale-epoch anchors forward (from Undo/Redo, AI rollback, etc.) or clear
          // unreachable/deleted anchors. Leave same-epoch duplicates and remapped collisions
          // intact so split twins strip inherited bookmarks/pPrChange and cloned docProtected
          // blocks clone from originalXml rather than being dropped.
          const patches: TopLevelAttrPatch[] = []
          let pos = 0
          for (let i = 0; i < newState.doc.childCount; i++) {
            const child = newState.doc.child(i)
            const idx = child.attrs.docxIndex as number | null | undefined
            const ep = (child.attrs.docxEpoch as number | null | undefined) ?? null

            if (idx === null || idx === undefined) {
              if (ep !== null) {
                patches.push({ pos, attrs: { docxEpoch: null } })
              }
            } else if (typeof idx === 'number' && ep !== currentEpoch) {
              const nextAttrs: Record<string, unknown> = {}
              const resolved = resolveEpochIndex(pluginState, ep, idx)
              if (resolved !== null) {
                if (!attrsEqual(idx, resolved)) nextAttrs.docxIndex = resolved
                nextAttrs.docxEpoch = currentEpoch
                if (child.type.name === 'docTable') {
                  const diskSig = pluginState.tableSignatures.get(resolved)
                  if (diskSig) {
                    if (
                      !attrsEqual(child.attrs.originalStructure ?? null, diskSig.originalStructure)
                    ) {
                      nextAttrs.originalStructure = diskSig.originalStructure
                    }
                    if (
                      !attrsEqual(
                        child.attrs.originalFormatting ?? null,
                        diskSig.originalFormatting,
                      )
                    ) {
                      nextAttrs.originalFormatting = diskSig.originalFormatting
                    }
                  } else {
                    clearTableCacheAttrs(child.attrs, nextAttrs, child.type.name)
                  }
                }
              } else {
                nextAttrs.docxIndex = null
                if (ep !== null) nextAttrs.docxEpoch = null
                clearTableCacheAttrs(child.attrs, nextAttrs, child.type.name)
              }
              if (Object.keys(nextAttrs).length > 0) {
                patches.push({ pos, attrs: nextAttrs })
              }
            }
            pos += child.nodeSize
          }

          if (patches.length === 0) return null
          const tr = newState.tr
            .step(new BatchTopLevelAttrStep(patches))
            .setMeta('addToHistory', false)
            .setMeta(ANCHOR_REBASE_META, { kind: 'remap' })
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
