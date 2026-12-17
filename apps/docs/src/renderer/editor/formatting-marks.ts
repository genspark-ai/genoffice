import { Extension } from '@tiptap/core'
import type { SectionInfo } from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { t } from '../i18n/locale'
import { containsNode, localEditBlocks } from './local-edit'

/**
 * Word's formatting marks for breaks (Home > ¶). The pilcrow itself is CSS;
 * these are DOM widgets: a chip at a w:br page/column break, an arrow at a
 * line / text-wrapping break, and a section-break chip on the last line of
 * every section-ending paragraph (labelled with how the NEXT section starts,
 * as Word does). A space gets Word's · drawn over it and a non-breaking space
 * its °. Screen only: the html export lifts .show-marks and print hides the
 * widgets.
 */
export interface FormattingMarksMeta {
  on: boolean
  /** docxIndex of each section-break paragraph → start type of the section it opens */
  breaks: ReadonlyMap<number, SectionInfo['startType']>
}

export const formattingMarksPluginKey = new PluginKey<FormattingMarksState>('formattingMarks')

interface FormattingMarksState {
  meta: FormattingMarksMeta
  decos: DecorationSet
}

export const sectionBreakMap = (
  sections: readonly SectionInfo[],
): ReadonlyMap<number, SectionInfo['startType']> => {
  const map = new Map<number, SectionInfo['startType']>()
  for (let i = 0; i + 1 < sections.length; i++) {
    map.set(sections[i].lastBlockIndex, sections[i + 1].startType)
  }
  return map
}

const startTypeLabel = (type: SectionInfo['startType']): string =>
  type === 'continuous'
    ? t('appBreakContinuous')
    : type === 'evenPage'
      ? t('appBreakEvenPage')
      : type === 'oddPage'
        ? t('appBreakOddPage')
        : t('appBreakNextPage')

const sectionBreakLabel = (type: SectionInfo['startType']): string =>
  `${t('editorSectionBreak')} (${startTypeLabel(type)})`

const chip = (cls: string, label: string) => () => {
  const span = document.createElement('span')
  span.className = `doc-fmt-mark doc-fmt-chip ${cls}`
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  const text = document.createElement('span')
  text.className = 'doc-fmt-label'
  text.textContent = label
  span.append(rule(), text, rule())
  return span
}

const rule = () => {
  const span = document.createElement('span')
  span.className = 'doc-fmt-rule'
  return span
}

const BLOCK_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, li, .doc-li, .doc-textbox-para, td, th'

/** Word runs the rule from the break to the right margin: size each chip to
 *  the rest of its line (a chip that would not fit wraps, then refits) */
function fitChip(chip: HTMLElement, pass = 0): void {
  const block = chip.parentElement?.closest<HTMLElement>(BLOCK_SELECTOR)
  if (!block) return
  const br = block.getBoundingClientRect()
  if (br.width === 0 || block.offsetWidth === 0) return
  const scale = br.width / block.offsetWidth
  const cs = getComputedStyle(block)
  const right = br.right - (parseFloat(cs.paddingRight) + parseFloat(cs.borderRightWidth)) * scale
  const left = chip.getBoundingClientRect().left
  const label = chip.querySelector<HTMLElement>('.doc-fmt-label')
  const min = label ? Math.ceil(label.getBoundingClientRect().width / scale) + 8 : 0
  const width = Math.max(min, Math.floor((right - left) / scale))
  if (chip.style.width === `${width}px`) return
  chip.style.width = `${width}px`
  if (pass === 0) fitChip(chip, 1)
}

function fitAll(root: HTMLElement): void {
  root.querySelectorAll<HTMLElement>('.doc-fmt-chip').forEach((chip) => fitChip(chip))
}

const glyph = (cls: string) => () => {
  const span = document.createElement('span')
  span.className = `doc-fmt-mark doc-fmt-glyph ${cls}`
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  return span
}

const NBSP = '\u00a0'

/** the mark a character carries: Word's · on a space, ° on a non-breaking space */
const charMarkClass = (ch: string): string | null =>
  ch === ' ' ? 'doc-fmt-space' : ch === NBSP ? 'doc-fmt-nbsp' : null

/** spec of a space or non-breaking space mark, so an edit can redo a block's own */
const CHAR_MARK = { fmtChar: true }
const isCharMark = (spec: { fmtChar?: boolean }): boolean => spec.fmtChar === true

/**
 * Space and non-breaking space marks (genoffice#2809) for every text node in
 * `node`, which starts at `pos`. The character itself carries the mark, drawn
 * over it (CSS), so the text keeps its advance.
 */
function charMarks(node: PmNode, pos: number, decos: Decoration[]): void {
  const mark = (text: PmNode, at: number) => {
    const s = text.text ?? ''
    for (let i = 0; i < s.length; i++) {
      const cls = charMarkClass(s[i])
      if (cls) decos.push(Decoration.inline(at + i, at + i + 1, { class: cls }, CHAR_MARK))
    }
  }
  if (node.isText) mark(node, pos)
  else
    node.descendants((n, p) => {
      if (!n.isText) return true
      mark(n, pos + 1 + p)
      return false
    })
}

/** what other marks hang on: a break, or a paragraph that ends a section */
const breakMarked =
  (breaks: FormattingMarksMeta['breaks']) =>
  (n: PmNode): boolean =>
    n.type.name === 'hardBreak' ||
    (typeof n.attrs.docxIndex === 'number' && breaks.has(n.attrs.docxIndex))

function build(doc: PmNode, meta: FormattingMarksMeta): DecorationSet {
  if (!meta.on) return DecorationSet.empty
  const decos: Decoration[] = []
  doc.descendants((node, pos) => {
    if (node.isText) {
      charMarks(node, pos, decos)
      return false
    }
    if (node.type.name === 'hardBreak') {
      if (node.attrs.mathBreak) return false
      const widget = node.attrs.pageBreak
        ? chip('doc-fmt-pagebr', t('editorPageBreak'))
        : node.attrs.colBreak
          ? chip('doc-fmt-colbr', t('appScColumnBreak'))
          : glyph(node.attrs.wrapBreak ? 'doc-fmt-wrapbr' : 'doc-fmt-br')
      decos.push(Decoration.widget(pos, widget, { side: -1, key: `fmt-br-${pos}` }))
      return false
    }
    if (node.isInline) return false
    const idx = node.attrs.docxIndex
    if (typeof idx !== 'number') return true
    const type = meta.breaks.get(idx)
    if (type === undefined) return true
    const label = sectionBreakLabel(type)
    decos.push(
      Decoration.node(pos, pos + node.nodeSize, {
        class: 'doc-sect-break-mark',
        'data-sect-break-label': label,
      }),
    )
    if (node.isTextblock) {
      decos.push(
        Decoration.widget(pos + node.nodeSize - 1, chip('doc-fmt-sectbr', label), {
          side: 1,
          key: `fmt-sect-${pos}`,
        }),
      )
    }
    return true
  })
  return DecorationSet.create(doc, decos)
}

const OFF: FormattingMarksMeta = { on: false, breaks: new Map() }

export const FormattingMarksExtension = Extension.create({
  name: 'formattingMarks',
  addProseMirrorPlugins() {
    return [
      new Plugin<FormattingMarksState>({
        key: formattingMarksPluginKey,
        state: {
          init: () => ({ meta: OFF, decos: DecorationSet.empty }),
          apply(tr, old) {
            const meta = tr.getMeta(formattingMarksPluginKey) as FormattingMarksMeta | undefined
            if (meta) return { meta, decos: build(tr.doc, meta) }
            if (!old.meta.on || !tr.docChanged) return old
            const rebuilt = () => ({ meta: old.meta, decos: build(tr.doc, old.meta) })
            const touched = localEditBlocks(tr)
            if (!touched) return rebuilt()
            // nearly every paragraph has spaces: a local edit redoes the space
            // marks of the blocks it touched only, and the whole set only when
            // a break or a section end is involved
            const marked = breakMarked(old.meta.breaks)
            let decos = old.decos.map(tr.mapping, tr.doc)
            for (const offset of touched) {
              const child = tr.doc.childAfter(offset)
              if (!child.node) return rebuilt()
              const before = tr.before.maybeChild(child.index)
              if (containsNode(child.node, marked) || (before && containsNode(before, marked)))
                return rebuilt()
              const from = child.offset
              const to = from + child.node.nodeSize
              if (decos.find(from, to, (spec) => !isCharMark(spec)).length > 0) return rebuilt()
              const fresh: Decoration[] = []
              charMarks(child.node, from, fresh)
              decos = decos.remove(decos.find(from, to, isCharMark)).add(tr.doc, fresh)
            }
            return { meta: old.meta, decos }
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)?.decos ?? DecorationSet.empty
          },
        },
        view(view) {
          let frame = 0
          const schedule = () => {
            if (frame) return
            frame = requestAnimationFrame(() => {
              frame = 0
              fitAll(view.dom)
            })
          }
          const ro = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedule)
          ro?.observe(view.dom)
          schedule()
          return {
            update(v, prev) {
              if (
                v.state.doc !== prev.doc ||
                formattingMarksPluginKey.getState(v.state) !==
                  formattingMarksPluginKey.getState(prev)
              )
                schedule()
            },
            destroy() {
              ro?.disconnect()
              if (frame) cancelAnimationFrame(frame)
            },
          }
        },
      }),
    ]
  },
})
