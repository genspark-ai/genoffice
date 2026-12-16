import { HALFWIDTH_FORM_RE } from '../text-layout/script-rules'
import { Extension } from '@tiptap/core'
import { charClass, isEastAsianChar } from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { decorationsInBlocks, touchedBlockNodes } from './touched-blocks'

// Font fallback cannot select a script when the Latin face itself covers CJK.
// Decorations keep the text/runs intact, including undo, copying and DOCX export.
// Halfwidth kana/hangul/symbols share the East Asian face but count as
// single-byte text for the balanced character grid (Word probe 2026-10-22).

const EAST_ASIAN_CLASS = 'doc-east-asian-font'
const HALFWIDTH_CLASS = 'doc-east-asian-halfwidth'
const FONT_STYLE = 'font-family:var(--doc-east-asian-font, inherit)'

const classFor = (text: string): string =>
  HALFWIDTH_FORM_RE.test(text) ? `${EAST_ASIAN_CLASS} ${HALFWIDTH_CLASS}` : EAST_ASIAN_CLASS

/** a character at or above U+1100, where charClass's East Asian ranges start */
const MAYBE_EAST_ASIAN = /[\u1100-\u{10ffff}]/u

/** East Asian runs in `text`, split so each piece is uniformly half- or full-width */
export function eastAsianSegments(text: string): { index: number; text: string }[] {
  // most text has none: one native scan instead of a classification per character
  if (!MAYBE_EAST_ASIAN.test(text)) return []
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

/** decorations for the text under `root`, whose content starts at `base` */
function decorationsIn(root: PmNode, base: number, ranges: Decoration[] = []): Decoration[] {
  root.descendants((node, pos) => {
    if (!node.isText) return
    for (const seg of eastAsianSegments(node.text!)) {
      const from = base + pos + seg.index
      ranges.push(
        // inline-rules: allow — maps each East Asian segment to its script-font span
        Decoration.inline(from, from + seg.text.length, {
          class: classFor(seg.text),
          style: FONT_STYLE,
        }),
      )
    }
  })
  return ranges
}

const key = new PluginKey<DecorationSet>('scriptFonts')

export const ScriptFonts = Extension.create({
  name: 'scriptFonts',
  addProseMirrorPlugins() {
    const editor = this.editor
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: (_, state) => DecorationSet.create(state.doc, decorationsIn(state.doc, 0)),
          // Rebuilding for the whole document on every keystroke costs blocks×text
          // on long files; only the top-level blocks the transaction touched are
          // rescanned, the rest of the set is mapped through the change.
          apply(tr, old) {
            const composing = editor?.view?.composing
            // an explicit rebuild: the compositionend refresh below
            if (tr.getMeta(key) && !composing)
              return DecorationSet.create(tr.doc, decorationsIn(tr.doc, 0))
            if (!tr.docChanged) return old
            // The pinyin an IME keeps in the DOM splits the East Asian run in
            // two, so rebuilding the decorations rewrites the text node the
            // composition runs in. Chrome drops the selection with the node —
            // the composition is cancelled and the caret lands past the next
            // bracket. Keep the mapped set until the composition commits.
            if (composing) return old.map(tr.mapping, tr.doc)
            const touched = touchedBlockNodes(tr)
            if (!touched) return DecorationSet.create(tr.doc, decorationsIn(tr.doc, 0))
            const set = old.map(tr.mapping, tr.doc)
            // one remove and one add for all the blocks: a streamed chunk
            // touches thousands, and each call rebuilds part of the set
            const stale = decorationsInBlocks(set, touched)
            const fresh: Decoration[] = []
            for (const { offset, node } of touched) decorationsIn(node, offset + 1, fresh)
            if (stale.length === 0 && fresh.length === 0) return set
            return set.remove(stale).add(tr.doc, fresh)
          },
        },
        props: {
          decorations: (state) => key.getState(state),
          handleDOMEvents: {
            // A Japanese or Korean IME (and a raw-pinyin Enter commit) already
            // has the final text in the DOM before compositionend, so ProseMirror
            // dispatches nothing and the mapped set stays: text appended at the
            // end of a run would keep the Latin face until the next non-IME
            // edit. Rebuild once the composition is over — unless the next one
            // has already started by the time the timeout fires; its own
            // compositionend rebuilds then.
            compositionend: (view) => {
              window.setTimeout(() => {
                if (!view.isDestroyed && !view.composing)
                  view.dispatch(view.state.tr.setMeta(key, true))
              })
              return false
            },
          },
        },
      }),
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
