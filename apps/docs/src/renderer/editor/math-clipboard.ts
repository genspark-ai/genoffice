import type { Editor } from '@tiptap/core'
import { Fragment, Slice, type Attrs, type Node as PmNode } from '@tiptap/pm/model'
import { Plugin, type EditorState } from '@tiptap/pm/state'
import { bookmarkNamesOf, type Block } from '@genoffice/docx-engine'

const sourceBlocks = new WeakMap<Editor, readonly Block[]>()

/** The original parts and bookmark ids belong to this open file. */
export function setMathClipboardDocument(editor: Editor, blocks: readonly Block[]): void {
  sourceBlocks.set(editor, blocks)
}

// Only the latest copied slice is retained. Relationship ids and the embedded
// object XML never come from clipboard HTML.
let copied:
  | {
      editor: Editor
      blocks: readonly Block[] | undefined
      keys: Map<PmNode, string>
      nodes: Map<string, PmNode>
    }
  | undefined

export function copiedMathKey(node: PmNode): string | undefined {
  return copied?.keys.get(node)
}

const remainingObjects = new WeakMap<EditorState, Set<string>>()

/** All equations in the pasted slice share this destination and selection. */
function objectsOutsideSelection(state: EditorState): Set<string> {
  const known = remainingObjects.get(state)
  if (known) return known
  const objects = new Set<string>()
  const { doc, selection } = state
  doc.descendants((node, pos) => {
    if (pos >= selection.from && pos + node.nodeSize <= selection.to) return false
    if (node.type.name === 'docInlineMath' && node.attrs.oleXml) objects.add(node.attrs.oleXml)
    return true
  })
  remainingObjects.set(state, objects)
  return objects
}

export function pastedMathAttrs(editor: Editor | undefined, key: string | null): Attrs | false {
  const source = key && copied?.nodes.get(key)
  if (!editor || !source || !copied) return false
  const attrs = source.attrs
  if (!attrs.oleXml) return attrs
  // A cut can move an embedding within its file. A copy gets native OMML:
  // neither the OLE's relationship nor its shape id identifies a new object.
  if (
    editor === copied.editor &&
    sourceBlocks.get(editor) === copied.blocks &&
    !objectsOutsideSelection(editor.state).has(attrs.oleXml)
  )
    return attrs
  return {
    ...attrs,
    oleXml: null,
    oleRawRPr: null,
    oleProgId: null,
    olePositionHalfPoints: null,
  }
}

const marker = /<w:bookmark(?:Start|End)\b[^>]*\/>/g
const idOf = /\bw:id\s*=\s*(["'])(\d+)\1/
const nameOf = (tag: string): string | undefined => {
  const { bookmarks, hiddenBookmarks } = bookmarkNamesOf(tag)
  return bookmarks?.[0] ?? hiddenBookmarks?.[0]
}

/** Copying a bookmark in Word leaves its target on the original. A cut moves
 * it; a bookmark imported from another file may need a new numeric id. */
export function pastedMathBookmarks(content: Fragment, editor: Editor): Fragment {
  let hasBookmarks = false
  content.descendants((node) => {
    if (
      node.type.name === 'docMathTypeField' &&
      (node.attrs.bookmarks || node.attrs.hiddenBookmarks)
    )
      hasBookmarks = true
    return !hasBookmarks
  })
  if (!hasBookmarks) return content

  const live = new Set<string>()
  const ids = new Map<string, string>()
  let highest = -1
  const remember = (xml: string, visible: boolean) => {
    if (!xml.includes('<w:bookmarkStart')) return
    for (const [tag] of xml.matchAll(marker)) {
      const id = idOf.exec(tag)?.[2]
      const name = nameOf(tag)
      if (!id || !name) continue
      ids.set(id, name)
      highest = Math.max(highest, Number(id))
      if (visible) live.add(name)
    }
  }
  const originals = new Map<number, string>()
  for (const block of sourceBlocks.get(editor) ?? []) {
    if (block.originalXml?.includes('<w:bookmarkStart')) {
      remember(block.originalXml, false)
      if (block.docxIndex !== null) originals.set(block.docxIndex, block.originalXml)
    }
  }
  const { doc, selection } = editor.state
  doc.descendants((node, pos) => {
    if (pos >= selection.from && pos + node.nodeSize <= selection.to) return false
    for (const name of [...(node.attrs.bookmarks ?? []), ...(node.attrs.hiddenBookmarks ?? [])])
      live.add(name)
    if (node.type.name === 'docMathTypeField') remember(String(node.attrs.xml), true)
    if (node.type.name === 'docProtected')
      remember(
        node.attrs.genXml ?? node.attrs.linkXml ?? originals.get(node.attrs.docxIndex) ?? '',
        true,
      )
    return true
  })

  function mapped(node: PmNode): PmNode {
    if (node.type.name !== 'docMathTypeField')
      return node.content.size
        ? node.copy(Fragment.fromArray(node.content.content.map(mapped)))
        : node
    const removed = new Set<string>()
    const changed = new Map<string, string>()
    const original = String(node.attrs.xml)
    const xml = original.replace(marker, (tag) => {
      const id = idOf.exec(tag)?.[2]
      if (!id) return tag
      const name = nameOf(tag)
      if (name) {
        if (live.has(name)) removed.add(id)
        else {
          live.add(name)
          if (ids.has(id) && ids.get(id) !== name) changed.set(id, String(++highest))
          highest = Math.max(highest, Number(id))
          ids.set(changed.get(id) ?? id, name)
        }
      }
      if (removed.has(id)) return ''
      return changed.has(id) ? tag.replace(idOf, `w:id="${changed.get(id)}"`) : tag
    })
    return xml === original
      ? node
      : node.type.create({ ...node.attrs, xml, ...bookmarkNamesOf(xml) }, undefined, node.marks)
  }
  return Fragment.fromArray(content.content.map(mapped))
}

export function mathClipboardPlugin(editor: Editor): Plugin {
  return new Plugin({
    view: () => ({
      destroy: () => {
        if (copied?.editor === editor) copied = undefined
      },
    }),
    props: {
      transformCopied(slice) {
        const keys = new Map<PmNode, string>()
        const nodes = new Map<string, PmNode>()
        slice.content.descendants((node) => {
          if (node.type.name === 'docInlineMath') {
            const key = crypto.randomUUID()
            keys.set(node, key)
            nodes.set(key, node)
          }
        })
        copied = nodes.size ? { editor, blocks: sourceBlocks.get(editor), keys, nodes } : undefined
        return slice
      },
      transformPasted(slice) {
        const content = pastedMathBookmarks(slice.content, editor)
        return content === slice.content
          ? slice
          : new Slice(content, slice.openStart, slice.openEnd)
      },
    },
  })
}
