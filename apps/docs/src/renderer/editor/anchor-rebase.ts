import type { Block } from '@genoffice/docx-engine'
import { Mark, type Node as ProseMirrorNode } from '@tiptap/pm/model'

export interface AnchorRebaseOp {
  readonly pos: number
  readonly key: string
  readonly value: unknown
}

const COMMON_REBASE_ATTRS = new Set(['docxIndex', 'docxEpoch', 'aiChanged'])
const TABLE_REBASE_ATTRS = new Set(['originalStructure', 'originalFormatting'])
const REGENERABLE_BLOCK_TYPES = new Set(['paragraph', 'heading', 'listItem', 'table'])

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
 * Returns attribute-update ops when the two docs are identical in structure,
 * marks, child content, and all non-anchor attributes; returns `null` when
 * a full `setContent()` rewrite is required.
 */
export function planAnchorRebase(
  liveDoc: ProseMirrorNode,
  rebasedDoc: ProseMirrorNode,
): AnchorRebaseOp[] | null {
  if (liveDoc.childCount !== rebasedDoc.childCount) return null
  const ops: AnchorRebaseOp[] = []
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
    for (const key of keys) {
      if (attrsEqual(liveAttrs[key], rebasedAttrs[key])) continue
      if (!isRebaseAttr(liveChild.type.name, key)) return null
      ops.push({ pos, key, value: rebasedAttrs[key] })
    }
    pos += liveChild.nodeSize
  }
  return ops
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
