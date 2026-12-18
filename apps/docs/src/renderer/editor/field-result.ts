import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import type { InlineSdt } from '@genoffice/docx-engine'

// A checkbox glyph and a tracked deletion are authored data outside the
// current computed value. Keep them alongside the refreshed result.
export const editableFieldText = (node: PmNode): string =>
  node.isText &&
  !node.marks.some((mark) => mark.type.name === 'ctrlCheckbox' || mark.type.name === 'del')
    ? node.text!
    : ''

export function controlledFieldText(doc: PmNode, from: number, to: number) {
  let text = ''
  doc.nodesBetween(from, to, (node) => {
    if (node.isInline) {
      text += editableFieldText(node)
      return false
    }
  })
  return text
}

/** Refresh a controlled field result without removing controls or duplicating
 * the new value in each formatted run. Unchanged ends retain their formatting. */
export function replaceControlledFieldResult(
  tr: Transaction,
  from: number,
  to: number,
  value: string,
  field: Mark,
): void {
  const nodes: PmNode[] = []
  tr.doc.nodesBetween(from, to, (node) => {
    if (node.isInline) {
      nodes.push(node)
      return false
    }
  })
  const previous = [...nodes.map(editableFieldText).join('')]
  const next = [...value]
  let prefix = 0,
    suffix = 0
  while (prefix < previous.length && previous[prefix] === next[prefix]) prefix++
  while (
    suffix < Math.min(previous.length, next.length) - prefix &&
    previous[previous.length - 1 - suffix] === next[next.length - 1 - suffix]
  )
    suffix++
  const mappedEnd = (offset: number) =>
    offset >= previous.length - suffix
      ? next.length - previous.length + offset
      : Math.min(offset, next.length - suffix)

  const controls = new Map<number, { index: number; mark: Mark; shell: InlineSdt }>()
  const retained = new Set<number>()
  let oldOffset = 0,
    nextOffset = 0
  const result = nodes.map((node, index) => {
    const marks = field.addToSet(node.marks)
    for (const mark of marks) {
      if (mark.type.name !== 'inlineSdt') continue
      const shell = mark.attrs.shell as InlineSdt
      if (!controls.has(shell.occurrence)) controls.set(shell.occurrence, { index, mark, shell })
    }
    if (editableFieldText(node)) {
      oldOffset += [...node.text!].length
      const end = mappedEnd(oldOffset)
      const text = next.slice(nextOffset, end).join('')
      nextOffset = end
      if (!text) return null
      node = tr.doc.type.schema.text(text, marks)
    } else node = node.mark(marks)
    for (const mark of marks)
      if (mark.type.name === 'inlineSdt') retained.add(mark.attrs.shell.occurrence)
    return node
  })
  // When all text in a control disappears, retain one empty control. Its
  // enclosing marks also keep any otherwise-empty ancestor controls alive.
  const deepestFirst = [...controls.values()].sort(
    (a, b) => b.mark.attrs.depth - a.mark.attrs.depth,
  )
  for (const { index, mark, shell } of deepestFirst) {
    if (retained.has(shell.occurrence)) continue
    const marks = field
      .addToSet(nodes[index].marks)
      .filter((m) => m.type.name !== 'inlineSdt' || m.attrs.depth < mark.attrs.depth)
    result[index] = tr.doc.type.schema.nodes.emptyInlineSdt.create(
      { xml: shell.openXml + shell.closeXml },
      null,
      marks,
    )
    for (const m of marks) if (m.type.name === 'inlineSdt') retained.add(m.attrs.shell.occurrence)
  }
  const content = result.filter((node): node is PmNode => !!node)
  if (!previous.length && value) {
    const marks = field
      .addToSet(nodes[0]?.marks ?? [])
      .filter(
        (mark) =>
          mark.type.name !== 'ctrlCheckbox' &&
          mark.type.name !== 'del' &&
          (mark.type.name !== 'inlineSdt' || mark.attrs.depth < field.attrs.resultGroup.outerDepth),
      )
    content.unshift(tr.doc.type.schema.text(value, marks))
  }
  tr.replaceWith(from, to, content)
}
