import {
  forwardRef,
  memo,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
} from 'react'
import { EditorState, StateEffect, StateField } from '@codemirror/state'
import { EditorView } from '@codemirror/view'
import { invertedEffects, redo, redoDepth, undo, undoDepth } from '@codemirror/commands'
import { External, buildExtensions, highlight } from './cm-setup'
import {
  CM_LARGE_DOC_BYTES,
  base64Decorations,
  createModeCompartments,
  fullModeExtensionFor,
  effectiveDocLength,
  isLargeDoc,
  reconfigureEditorMode,
  refreshBase64Decorations,
  type ModeCompartments,
} from './cm-perf'
import { addAiRanges, aiHighlightField, clearAiRanges } from './cm-highlight'
import { cmFindTarget } from './find-target'
import { useI18n } from '../i18n/locale'
import type { FindTarget } from '@genoffice/ui'
import type { Patch } from '../document/patch'

const setMirrored = StateEffect.define<boolean>()
/**
 * The selection only mirrors the element picked in the preview; another selection ends it. The
 * history keeps the answer with each change, as it keeps the selection, so undo and redo put both
 * back together.
 */
const mirrored = StateField.define<boolean>({
  create: () => false,
  update(on, tr) {
    let next = on && !tr.selection
    for (const effect of tr.effects) if (effect.is(setMirrored)) next = effect.value
    return next
  },
  provide: (field) =>
    invertedEffects.of((tr) =>
      tr.docChanged ? [setMirrored.of(tr.startState.field(field, false) ?? false)] : [],
    ),
})

/** a source range and the text it covers, as the reader sees it */
export interface SourceRange {
  from: number
  to: number
  text: string
}

export interface SourceEditorHandle {
  /** replace the whole document without touching the undo history (file load) */
  setDoc(text: string): void
  /** replace the whole document as one undoable step (AI rewrite, rollback) */
  replaceDoc(text: string, highlight: boolean): void
  /** apply validated patches as one undoable step; returns the post-edit ranges */
  applyPatches(patches: readonly Patch[], highlight: boolean): Array<[number, number]>
  clearHighlights(): void
  /** select and scroll a source range into view; focus only when the user asked for the editor */
  revealRange(from: number, to: number, focus?: boolean): void
  /** the main selection in source offsets; null until the editor is mounted */
  getSelection(): (SourceRange & { empty: boolean }) | null
  undo(): boolean
  redo(): boolean
  canUndo(): boolean
  canRedo(): boolean
  focus(): void
  /**
   * Focus for typing: a selection that only mirrors the element picked in the preview becomes a
   * caret at its start, or the first key would replace the element. The user's own one stays.
   */
  focusCaret(): void
  /** adapter for the find/replace panel; null until the editor is mounted */
  findTarget(): FindTarget | null
}

export interface CursorInfo {
  line: number
  col: number
  /** document offset of the cursor head */
  pos: number
  /** document length without folded base64 payloads */
  contentLength?: number
}

interface Props {
  initialText: string
  onChange: (text: string) => void
  onCursor: (cursor: CursorInfo) => void
  onBeforeReplace?: () => void
  /** when false (preview-only mode), heavy language/gutter extensions defer until visible */
  visible?: boolean
  /** only the editor's own transactions report changes; External-annotated ones are already known to the caller */
  className?: string
  /**
   * Right-click a selection to withhold it from the model.
   *
   * The menu is here, in the source pane, and not in the preview, on purpose: a
   * page's secrets are usually not text the reader can select. They sit in
   * `<script>` strings, in `content=` / `src=` / `onclick=` values and in
   * comments, and a rendered page puts no caret in any of them — the source can
   * select all of them, so this is the surface that reaches the real cases.
   */
  onRedact?: (range: SourceRange) => void
}

interface MenuState {
  from: number
  to: number
  text: string
  x: number
  y: number
}

export const SourceEditor = memo(
  forwardRef<SourceEditorHandle, Props>(function SourceEditor(
    { initialText, onChange, onCursor, onBeforeReplace, visible = true, className, onRedact },
    ref,
  ) {
    const { lang, t } = useI18n()
    const hostRef = useRef<HTMLDivElement>(null)
    const viewRef = useRef<EditorView | null>(null)
    const findTargetRef = useRef<FindTarget | null>(null)
    const compartmentsRef = useRef<ModeCompartments | null>(null)
    const docListeners = useRef(new Set<() => void>())
    const onChangeRef = useRef(onChange)
    const onCursorRef = useRef(onCursor)
    const onBeforeReplaceRef = useRef(onBeforeReplace)
    const visibleRef = useRef(visible)
    onChangeRef.current = onChange
    onCursorRef.current = onCursor
    onBeforeReplaceRef.current = onBeforeReplace
    visibleRef.current = visible

    const cursorRafRef = useRef<number | null>(null)
    const initialLangRef = useRef(lang)
    const [menu, setMenu] = useState<MenuState | null>(null)
    const [menuPos, setMenuPos] = useState({ left: 0, top: 0 })
    const menuRef = useRef<HTMLDivElement>(null)
    const onRedactRef = useRef(onRedact)
    onRedactRef.current = onRedact

    useEffect(() => {
      const host = hostRef.current
      if (!host) return
      const initialLarge = initialText.length >= CM_LARGE_DOC_BYTES
      const compartments = createModeCompartments(highlight, visibleRef.current, initialLarge)
      compartmentsRef.current = compartments

      const scheduleCursor = () => {
        if (cursorRafRef.current !== null) return
        cursorRafRef.current = window.requestAnimationFrame(() => {
          cursorRafRef.current = null
          const v = viewRef.current
          if (!v) return
          const head = v.state.selection.main.head
          const line = v.state.doc.lineAt(head)
          onCursorRef.current({
            line: line.number,
            col: head - line.from + 1,
            pos: head,
            contentLength: effectiveDocLength(v.state),
          })
        })
      }

      let state = EditorState.create({
        doc: initialText,
        extensions: [
          mirrored,
          buildExtensions(scheduleCursor, {
            compartments,
            initialLarge,
            initialVisible: visibleRef.current,
          }),
        ],
      })
      // the raw length counts base64 payloads the editor folds away
      if (initialLarge && visibleRef.current && !isLargeDoc(state)) {
        compartments.currentLarge = false
        state = state.update({
          effects: compartments.fullMode.reconfigure(fullModeExtensionFor(highlight, true, false)),
        }).state
      }
      const view = new EditorView({
        parent: host,
        state,
        dispatchTransactions: (trs, v) => {
          v.update(trs)
          const docChanged = trs.some((tr) => tr.docChanged)
          if (docChanged) {
            if (
              compartments.currentVisible &&
              isLargeDoc(v.state, compartments.currentLarge) !== compartments.currentLarge
            ) {
              queueMicrotask(() => {
                if (viewRef.current === v && compartmentsRef.current === compartments) {
                  reconfigureEditorMode(v, compartments, visibleRef.current)
                }
              })
            }
            if (trs.some((tr) => tr.docChanged && !tr.annotation(External))) {
              onChangeRef.current(v.state.doc.toString())
            }
            for (const l of docListeners.current) l()
          }
        },
      })
      viewRef.current = view
      findTargetRef.current = cmFindTarget(
        view,
        (listener) => {
          docListeners.current.add(listener)
          return () => docListeners.current.delete(listener)
        },
        () => onBeforeReplaceRef.current?.(),
      )
      return () => {
        if (cursorRafRef.current !== null) {
          window.cancelAnimationFrame(cursorRafRef.current)
          cursorRafRef.current = null
        }
        view.destroy()
        viewRef.current = null
        findTargetRef.current = null
        compartmentsRef.current = null
      }
      // the document is seeded once; later external replacements go through setDoc
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [])

    // before paint, or the pane shows one frame of unhighlighted, unwrapped source
    useLayoutEffect(() => {
      const view = viewRef.current
      const compartments = compartmentsRef.current
      if (!view || !compartments) return
      reconfigureEditorMode(view, compartments, visible)
    }, [visible])

    useEffect(() => {
      if (initialLangRef.current === lang) return
      initialLangRef.current = lang
      const view = viewRef.current
      if (!view) return
      const deco = view.state.field(base64Decorations, false)
      if (deco && deco.size > 0) {
        view.dispatch({ effects: refreshBase64Decorations.of(null) })
      }
    }, [lang])

    /**
     * A bare caret has nothing to withhold, and the source pane keeps Chromium's own
     * menu in that case — copy, paste and the spellchecker are still worth having on
     * a selection we are not claiming.
     */
    const onContextMenu = (event: React.MouseEvent<HTMLDivElement>) => {
      const view = viewRef.current
      if (!view || !onRedactRef.current) return
      const sel = view.state.selection.main
      if (sel.empty) return
      event.preventDefault()
      setMenu({
        x: event.clientX,
        y: event.clientY,
        from: sel.from,
        to: sel.to,
        text: view.state.sliceDoc(sel.from, sel.to),
      })
    }

    // keep the menu on screen: flip it up rather than open it off the bottom edge
    useLayoutEffect(() => {
      if (!menu) return
      const rect = menuRef.current?.getBoundingClientRect()
      if (!rect) return
      setMenuPos({
        left: Math.max(8, Math.min(menu.x, window.innerWidth - rect.width - 8)),
        top:
          menu.y + rect.height > window.innerHeight - 8
            ? Math.max(8, menu.y - rect.height)
            : menu.y,
      })
    }, [menu])

    useEffect(() => {
      if (!menu) return
      const onMouseDown = (e: MouseEvent) => {
        if (!menuRef.current?.contains(e.target as Node)) setMenu(null)
      }
      const onKeyDown = (e: KeyboardEvent) => {
        if (e.key === 'Escape') setMenu(null)
      }
      window.addEventListener('mousedown', onMouseDown)
      window.addEventListener('keydown', onKeyDown, true)
      return () => {
        window.removeEventListener('mousedown', onMouseDown)
        window.removeEventListener('keydown', onKeyDown, true)
      }
    }, [menu])

    useImperativeHandle(
      ref,
      () => ({
        setDoc(text) {
          const view = viewRef.current
          if (!view) return
          if (view.state.doc.length === text.length && view.state.doc.toString() === text) return
          view.dispatch({
            changes: { from: 0, to: view.state.doc.length, insert: text },
            annotations: [External.of(true)],
          })
        },
        replaceDoc(text, highlightAi) {
          const view = viewRef.current
          if (!view) return
          const len = view.state.doc.length
          view.dispatch({
            changes: { from: 0, to: len, insert: text },
            annotations: [External.of(true)],
            effects: highlightAi
              ? [clearAiRanges.of(null), addAiRanges.of([[0, text.length]])]
              : [clearAiRanges.of(null)],
          })
        },
        applyPatches(patches, highlightAi) {
          const view = viewRef.current
          if (!view) return []
          const sorted = [...patches].sort((a, b) => a.from - b.from || a.to - b.to)
          const ranges: Array<[number, number]> = []
          let delta = 0
          for (const p of sorted) {
            ranges.push([p.from + delta, p.from + delta + p.text.length])
            delta += p.text.length - (p.to - p.from)
          }
          view.dispatch({
            changes: sorted.map((p) => ({ from: p.from, to: p.to, insert: p.text })),
            annotations: [External.of(true)],
            effects: highlightAi ? [addAiRanges.of(ranges)] : [],
          })
          return ranges
        },
        clearHighlights() {
          const view = viewRef.current
          if (!view) return
          const field = view.state.field(aiHighlightField, false)
          if (!field || field.size === 0) return
          view.dispatch({ effects: [clearAiRanges.of(null)] })
        },
        revealRange(from, to, focus = true) {
          const view = viewRef.current
          if (!view) return
          const len = view.state.doc.length
          const a = Math.max(0, Math.min(from, len))
          let b = Math.max(a, Math.min(to, len))
          if (!focus && b - a > 8192) {
            const head = view.state.sliceDoc(a, Math.min(len, a + 512))
            const gt = head.indexOf('>')
            b = gt >= 0 ? a + gt + 1 : a + Math.min(512, b - a)
          }
          view.dispatch({
            selection: { anchor: a, head: b },
            effects: [
              EditorView.scrollIntoView(a, { y: 'center' }),
              ...(focus ? [] : [setMirrored.of(true)]),
            ],
            annotations: [External.of(true)],
          })
          if (focus) view.focus()
        },
        getSelection() {
          const view = viewRef.current
          if (!view) return null
          const sel = view.state.selection.main
          return {
            from: sel.from,
            to: sel.to,
            empty: sel.empty,
            text: view.state.sliceDoc(sel.from, sel.to),
          }
        },
        undo: () => (viewRef.current ? undo(viewRef.current) : false),
        redo: () => (viewRef.current ? redo(viewRef.current) : false),
        canUndo: () => (viewRef.current ? undoDepth(viewRef.current.state) > 0 : false),
        canRedo: () => (viewRef.current ? redoDepth(viewRef.current.state) > 0 : false),
        focus: () => viewRef.current?.focus(),
        focusCaret() {
          const view = viewRef.current
          if (!view) return
          const { selection } = view.state
          if (view.state.field(mirrored) && !selection.main.empty) {
            view.dispatch({
              selection: { anchor: selection.main.from },
              annotations: [External.of(true)],
            })
          }
          view.focus()
        },
        findTarget: () => findTargetRef.current,
      }),
      [],
    )

    return (
      <>
        <div ref={hostRef} className={className} onContextMenu={onContextMenu} />
        {menu && (
          <div
            ref={menuRef}
            className="source-ctx"
            role="menu"
            style={{ left: menuPos.left, top: menuPos.top }}
            onContextMenu={(e) => e.preventDefault()}
          >
            <button
              className="source-ctx-item"
              role="menuitem"
              onClick={() => {
                const range: SourceRange = { from: menu.from, to: menu.to, text: menu.text }
                setMenu(null)
                onRedactRef.current?.(range)
              }}
            >
              {t('redactMenuLabel')}
            </button>
          </div>
        )}
      </>
    )
  }),
)
