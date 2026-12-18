import { Extension } from '@tiptap/core'
import { charClass, isEastAsianChar } from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import { PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { touchedTopLevelBlocks } from './touched-blocks'
import { blockLocalTypography, type TypographyState } from './window-typography'

// Font fallback cannot select a script when the Latin face itself covers CJK.
// Decorations keep the text/runs intact, including undo, copying and DOCX export.
// Halfwidth kana/hangul/symbols share the East Asian face but count as
// single-byte text for the balanced character grid (Word probe 2026-10-22).
const halfwidthForm = /[\uff61-\uffdc\uffe8-\uffee]/u

const EAST_ASIAN_CLASS = 'doc-east-asian-font'
const HALFWIDTH_CLASS = 'doc-east-asian-halfwidth'
const FONT_STYLE = 'font-family:var(--doc-east-asian-font, inherit)'

const classFor = (text: string): string =>
  halfwidthForm.test(text) ? `${EAST_ASIAN_CLASS} ${HALFWIDTH_CLASS}` : EAST_ASIAN_CLASS

/** East Asian runs in `text`, split so each piece is uniformly half- or full-width */
export function eastAsianSegments(text: string): { index: number; text: string }[] {
  const out: { index: number; text: string }[] = []
  let start = -1
  let half = false
  const flush = (end: number) => {
    if (start >= 0) out.push({ index: start, text: text.slice(start, end) })
    start = -1
  }
  for (let i = 0; i < text.length;) {
    const cp = text.codePointAt(i)!
    if (isEastAsianChar(cp)) {
      const h = charClass(cp) === 'halfwidthEA'
      if (start >= 0 && h !== half) flush(i)
      if (start < 0) {
        start = i
        half = h
      }
    } else flush(i)
    i += cp > 0xffff ? 2 : 1
  }
  flush(text.length)
  return out
}

function decorationsIn(doc: PmNode, from: number, to: number): Decoration[] {
  const ranges: Decoration[] = []
  doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return
    for (const seg of eastAsianSegments(node.text!)) {
      ranges.push(
        Decoration.inline(pos + seg.index, pos + seg.index + seg.text.length, {
          class: classFor(seg.text),
          style: FONT_STYLE,
        }),
      )
    }
  })
  return ranges
}

const key = new PluginKey<TypographyState>('scriptFonts')

export const ScriptFonts = Extension.create({
  name: 'scriptFonts',
  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      blockLocalTypography(
        key,
        (doc) => DecorationSet.create(doc, decorationsIn(doc, 0, doc.content.size)),
        (tr, old) => {
          // The decorations must not rewrite the live IME text node.
          if (editor?.view?.composing) return old.map(tr.mapping, tr.doc)
          // Only rescan touched blocks and map the existing decorations.
          const touched = touchedTopLevelBlocks(tr)
          if (!touched)
            return DecorationSet.create(tr.doc, decorationsIn(tr.doc, 0, tr.doc.content.size))
          let set = old.map(tr.mapping, tr.doc)
          for (const pos of touched) {
            const block = tr.doc.nodeAt(pos)
            if (!block) continue
            const to = pos + block.nodeSize
            set = set.remove(set.find(pos, to))
            set = set.add(tr.doc, decorationsIn(tr.doc, pos, to))
          }
          return set
        },
        (tr) => tr.getMeta(key) === true && !editor?.view?.composing,
        {
          // An IME can commit the final DOM text without another document edit.
          // Refresh the font spans after composition without interrupting it.
          compositionend: (view) => {
            window.setTimeout(() => {
              if (!view.isDestroyed && !view.composing)
                view.dispatch(view.state.tr.setMeta(key, true))
            })
            return false
          },
        },
      ),
    ]
  },
})

/** The read-only split pane uses serialized HTML, which has no PM decorations. */
export function scriptFontHtml(html: string): string {
  const template = document.createElement('template')
  template.innerHTML = html
  const walker = document.createTreeWalker(template.content, NodeFilter.SHOW_TEXT)
  const texts: Text[] = []
  while (walker.nextNode()) texts.push(walker.currentNode as Text)
  for (const text of texts) {
    if (text.parentElement?.closest('script, style, svg, math')) continue
    const segments = eastAsianSegments(text.data)
    if (!segments.length) continue
    const fragment = document.createDocumentFragment()
    let end = 0
    for (const seg of segments) {
      fragment.append(text.data.slice(end, seg.index))
      const span = document.createElement('span')
      span.className = classFor(seg.text)
      span.style.fontFamily = 'var(--doc-east-asian-font, inherit)'
      span.textContent = seg.text
      fragment.append(span)
      end = seg.index + seg.text.length
    }
    fragment.append(text.data.slice(end))
    text.replaceWith(fragment)
  }
  return template.innerHTML
}
