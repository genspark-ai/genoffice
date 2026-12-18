import { copiedInlineSdt, type InlineSdt } from '@genoffice/docx-engine'
import { Mark, Node as TiptapNode } from '@tiptap/core'
import type { Mark as PmMark } from '@tiptap/pm/model'
import { Plugin } from '@tiptap/pm/state'
import { ReplaceStep } from '@tiptap/pm/transform'

/** Source membership for a run-level content control; the shell is document data. */
let nextCopiedSdt = -1
const clipboardControls = new WeakMap<Node, Map<string, InlineSdt>>()

export const InlineSdtMark = Mark.create({
  name: 'inlineSdt',
  // Separate marks for nested controls let ProseMirror retain the common outer
  // mark when typing at an inner control's edge.
  priority: 1100,
  excludes: '',
  clearable: false,
  inclusive: false,
  addAttributes() {
    return { shell: { default: null, rendered: false }, depth: { default: 0, rendered: false } }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-inline-sdt]',
        getAttrs: (el) => {
          const xml = el.getAttribute('data-inline-sdt')!
          const root = el.getRootNode()
          let copies = clipboardControls.get(root)
          if (!copies) clipboardControls.set(root, (copies = new Map()))
          const key = el.getAttribute('data-sdt-occurrence') + ':' + xml
          let shell = copies.get(key)
          if (!shell) {
            shell = copiedInlineSdt(xml, nextCopiedSdt--)
            if (!shell) return false
            copies.set(key, shell)
          }
          return { shell, depth: Number(el.getAttribute('data-sdt-depth')) || 0 }
        },
      },
    ]
  },
  renderHTML({ mark }) {
    const { shell, depth } = mark.attrs as { shell: InlineSdt; depth: number }
    return [
      'span',
      {
        'data-inline-sdt': shell.openXml + shell.closeXml,
        'data-sdt-occurrence': shell.occurrence,
        'data-sdt-depth': depth,
      },
      0,
    ]
  },
  addProseMirrorPlugins() {
    const type = this.type
    return [
      new Plugin({
        appendTransaction(transactions, old, state) {
          // Replacing an entire marked run at an edge loses noninclusive marks
          // in marksAcross. The replacement still belongs to each enclosing SDT.
          if (!transactions.some((tr) => tr.docChanged)) return null
          if (transactions.length !== 1 || transactions[0].steps.length !== 1) return null
          const step = transactions[0].steps[0]
          if (!(step instanceof ReplaceStep)) return null
          if (step.from === step.to && step.slice.openStart === 1 && step.slice.openEnd === 1) {
            // A run-level SDT cannot span the two paragraphs produced by Enter.
            const left = state.doc.resolve(step.from)
            const right = state.doc.resolve(step.from + step.slice.size)
            if (left.parent === right.parent || !right.parent.isTextblock) return null
            const tr = state.tr
            for (const m of left.nodeBefore?.marks ?? []) {
              if (m.type !== type || !m.isInSet(right.nodeAfter?.marks ?? [])) continue
              const original: InlineSdt = m.attrs.shell
              const shell = copiedInlineSdt(original.openXml + original.closeXml, nextCopiedSdt--)
              if (!shell) continue
              right.parent.forEach((child, offset) => {
                if (!m.isInSet(child.marks)) return
                const from = right.start() + offset
                tr.removeMark(from, from + child.nodeSize, m)
                tr.addMark(from, from + child.nodeSize, type.create({ ...m.attrs, shell }))
              })
            }
            return tr.steps.length ? tr : null
          }
          if (
            step.from >= step.to ||
            !step.slice.size ||
            step.slice.openStart ||
            step.slice.openEnd ||
            !old.doc.resolve(step.from).sameParent(old.doc.resolve(step.to))
          )
            return null
          let textOnly = true
          step.slice.content.forEach((node) => {
            if (!node.isText) textOnly = false
          })
          if (!textOnly) return null
          let common: readonly PmMark[] | undefined
          old.doc.nodesBetween(step.from, step.to, (node) => {
            if (node.isInline)
              common = (common ?? node.marks.filter((m) => m.type === type)).filter((m) =>
                m.isInSet(node.marks),
              )
          })
          if (!common?.length) return null
          const tr = state.tr
          for (const mark of common) tr.addMark(step.from, step.from + step.slice.size, mark)
          return tr.steps.length ? tr : null
        },
      }),
    ]
  },
})

/** A control can have properties and no visible content, including no sdtContent. */
export const EmptyInlineSdt = TiptapNode.create({
  name: 'emptyInlineSdt',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: false,
  addAttributes() {
    return { xml: { default: '', rendered: false } }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-empty-sdt]',
        getAttrs: (el) => {
          const shell = copiedInlineSdt(el.getAttribute('data-empty-sdt')!, nextCopiedSdt--)
          return shell ? { xml: shell.openXml + shell.closeXml } : false
        },
      },
    ]
  },
  renderHTML({ node }) {
    return ['span', { hidden: '', 'data-empty-sdt': node.attrs.xml }]
  },
})
