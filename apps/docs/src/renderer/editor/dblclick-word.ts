import { Extension } from '@tiptap/core'
import { Plugin, TextSelection } from '@tiptap/pm/state'

/**
 * Word's double-click unit is the word plus every space after it: double-clicking
 * inside a run of spaces selects the preceding word (or punctuation mark) together
 * with the whole run, so the spaces are never selected on their own. Chromium's
 * native double-click selects only the spaces, which in a fill-in-the-blank line
 * of spaces leaves an invisible selection that the next keystroke replaces.
 */

const LEAF = '\ufffc'
let segmenter: Intl.Segmenter | null = null
function segments(text: string): Array<{ index: number; segment: string }> {
  segmenter ??= new Intl.Segmenter(undefined, { granularity: 'word' })
  return [...segmenter.segment(text)]
}

const isSpaceRun = (s: string) => /^ +$/.test(s)
const isWordHead = (s: string) => !isSpaceRun(s) && s !== LEAF && !/^[\n\t]+$/.test(s)

/** [from, to) of the Word word unit containing text[index], or null for a leaf stand-in */
export function wordUnitAt(text: string, index: number): [number, number] | null {
  if (index < 0 || index >= text.length || text[index] === LEAF) return null
  const segs = segments(text)
  let i = segs.findIndex((s, k) => index < s.index + s.segment.length || k === segs.length - 1)
  if (i < 0) return null
  if (isSpaceRun(segs[i].segment) && i > 0 && isWordHead(segs[i - 1].segment)) i -= 1
  const head = segs[i]
  if (!isWordHead(head.segment) && !isSpaceRun(head.segment)) return null
  let end = head.index + head.segment.length
  while (i + 1 < segs.length && isSpaceRun(segs[i + 1].segment)) {
    i += 1
    end = segs[i].index + segs[i].segment.length
  }
  return [head.index, end]
}

type Press = Pick<MouseEvent, 'detail' | 'button' | 'defaultPrevented'>

/**
 * Whether the release that ends `press` is the editor's to answer as well.
 *
 * A first press on the selection makes the browser note it: released without a
 * drag, the selection collapses to a caret there. Only the browser's handling of
 * a later press clears the note, and the press of a double or triple click is
 * answered here or by ProseMirror, with the browser's handling called off. Its
 * release then collapsed the word or the paragraph just selected, and the next
 * command went to a caret. A single click is left alone: ProseMirror answers
 * that one on its release.
 */
export function releaseAnsweredByEditor(
  press: Press | null,
  release: Pick<MouseEvent, 'button'>,
): boolean {
  return (
    !!press &&
    press.detail >= 2 &&
    press.button === 0 &&
    release.button === 0 &&
    press.defaultPrevented
  )
}

/**
 * The press the next release on the editor belongs to, following the main
 * button. A press anywhere starts a new click and a release anywhere ends it:
 * a press kept past its own click, let go outside the editor, would claim a
 * later release that began somewhere else.
 */
export function pressOfClick(onEditor: (target: EventTarget | null) => boolean) {
  let press: Press | null = null
  return {
    pressed(event: Press & Pick<MouseEvent, 'target'>): void {
      if (event.button === 0) press = onEditor(event.target) ? event : null
    },
    /** whether `release`, on the editor, ends a double or triple click whose press the editor answered */
    answered(release: Pick<MouseEvent, 'button'>): boolean {
      return releaseAnsweredByEditor(press, release)
    },
    released(release: Pick<MouseEvent, 'button'>): void {
      if (release.button === 0) press = null
    },
  }
}

export interface DoubleClickWordStorage {
  /** a double-click the host takes over (a page margin opens its header or
   *  footer): no word is selected under it */
  claimed: ((event: MouseEvent) => boolean) | null
}

declare module '@tiptap/core' {
  interface Storage {
    doubleClickWord: DoubleClickWordStorage
  }
}

export const DoubleClickWordExtension = Extension.create<object, DoubleClickWordStorage>({
  name: 'doubleClickWord',
  addStorage() {
    return { claimed: null }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin({
        view(view) {
          const page = view.dom.ownerDocument
          const click = pressOfClick(
            (target) => target instanceof Node && view.dom.contains(target),
          )
          // the press is kept as it is: whether it was answered is known once every handler has run
          const onPress = (event: MouseEvent) => click.pressed(event)
          const onRelease = (event: MouseEvent) => {
            if (click.answered(event)) event.preventDefault()
          }
          const onReleased = (event: MouseEvent) => click.released(event)
          page.addEventListener('mousedown', onPress, true)
          view.dom.addEventListener('mouseup', onRelease)
          // after the editor's own: the click is over wherever it is let go
          page.addEventListener('mouseup', onReleased)
          return {
            destroy() {
              page.removeEventListener('mousedown', onPress, true)
              view.dom.removeEventListener('mouseup', onRelease)
              page.removeEventListener('mouseup', onReleased)
            },
          }
        },
        props: {
          handleDoubleClick(view, pos, event) {
            // ProseMirror also reports two quick nearby clicks as a double click;
            // only the browser's own count is a real one
            if (event.detail < 2 || event.button !== 0) return false
            if (storage.claimed?.(event)) return true
            if (event.shiftKey || event.altKey || event.metaKey) return false
            const $pos = view.state.doc.resolve(pos)
            if (!$pos.parent.isTextblock) return false
            const start = $pos.start()
            const text = $pos.parent.textBetween(0, $pos.parent.content.size, LEAF, LEAF)
            let index = $pos.parentOffset
            try {
              if (event.clientX < view.coordsAtPos(pos).left) index -= 1
            } catch {
              /* no layout yet: take the character after the slot */
            }
            const unit = wordUnitAt(text, Math.min(index, text.length - 1))
            if (!unit) return false
            view.focus()
            view.dispatch(
              view.state.tr.setSelection(
                TextSelection.create(view.state.doc, start + unit[0], start + unit[1]),
              ),
            )
            return true
          },
        },
      }),
    ]
  },
})
