import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react'
import type { ComponentProps, KeyboardEvent, MouseEvent, ReactNode, RefObject } from 'react'
import type { Editor } from '@tiptap/core'
import { Dropdown, SpinField, stepOnGrid, type StepDirection } from '@genoffice/ui'
import type { ActionCommandId } from '../../shared/commands'
import { HF_COMMIT_EVENT } from '../editor/hf-editor'
import { PICTURE_PANE_FOCUSED } from '../editor/picture-pane-focus'
import { useI18n } from '../i18n/locale'
import { WordIcon, type WordIconName } from './word-icons'

/** What Format Picture and Format Text Effects share: the frame, the folding sections, the fields. */

const isField = (el: Element | null): el is HTMLInputElement | HTMLTextAreaElement =>
  el instanceof HTMLTextAreaElement ||
  (el instanceof HTMLInputElement && el.type !== 'radio' && el.type !== 'checkbox')

export interface FormatPaneHandle {
  paneRef: RefObject<HTMLElement | null>
  /** something is typed in the focused field that the document does not have yet */
  typedRef: RefObject<boolean>
  /** grows when Escape drops a half-typed value: the fields are drawn again from the document */
  redraw: number
  /** the focus is in the pane */
  working: boolean
  toDocument: () => void
  onKeyDown: (e: KeyboardEvent) => void
  onMouseDown: (e: MouseEvent) => void
  setWorking: (on: boolean) => void
}

/** The focus and the keys of a format pane. `home` is the editor the focus goes back to. */
export function useFormatPane({
  editor,
  home,
  inBody,
  onCommand,
}: {
  editor: Editor
  home: Editor
  /** `home` is the document itself, not a header, footer or text box */
  inBody: boolean
  onCommand: (id: ActionCommandId) => void
}): FormatPaneHandle {
  const paneRef = useRef<HTMLElement>(null)
  const [redraw, setRedraw] = useState(0)
  const typedRef = useRef(false)

  // a value typed for one selection must not land on the next: the field gives it up before
  // the press that selects something else
  useEffect(() => {
    const onDown = (e: PointerEvent) => {
      const active = document.activeElement
      const pane = paneRef.current
      if (!pane || !isField(active) || !pane.contains(active)) return
      if (!pane.contains(e.target as Node)) active.blur()
    }
    document.addEventListener('pointerdown', onDown, true)
    return () => document.removeEventListener('pointerdown', onDown, true)
  }, [])

  const [working, setWorking] = useState(false)
  const { dom } = home.view
  useEffect(() => {
    if (!working) return
    dom.classList.add(PICTURE_PANE_FOCUSED)
    return () => dom.classList.remove(PICTURE_PANE_FOCUSED)
  }, [working, dom])

  // the header or footer stays open while the focus is in this pane; once it goes on to the
  // text of the page, that part is done
  useEffect(() => {
    if (inBody) return
    const leave = () => window.dispatchEvent(new Event(HF_COMMIT_EVENT))
    editor.on('focus', leave)
    return () => {
      editor.off('focus', leave)
    }
  }, [editor, inBody])

  const toDocument = () => home.view.focus()

  // put away while the focus was in it (a press on a button takes it from the field first),
  // the pane hands the focus back to the document
  const homeRef = useRef(home)
  homeRef.current = home
  useLayoutEffect(() => {
    const pane = paneRef.current
    return () => {
      const active = document.activeElement
      if (active !== document.body && !pane?.contains(active)) return
      queueMicrotask(() => {
        const to = homeRef.current
        if (!to.isDestroyed && document.activeElement === document.body) to.view.focus()
      })
    }
  }, [])

  const onKeyDown = (e: KeyboardEvent) => {
    // nothing half-typed: Undo is the document's, as after a press on the field's arrows
    if ((e.metaKey || e.ctrlKey) && !e.altKey && e.key.toLowerCase() === 'z' && !typedRef.current) {
      e.preventDefault()
      e.stopPropagation()
      const step = e.shiftKey ? 'redo' : 'undo'
      if (inBody) onCommand(step)
      // a header, footer or text box keeps a history of its own while it is open
      else home.chain().focus()[step]().run()
      return
    }
    if (!isField(e.target as Element)) return
    if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      if (e.target instanceof HTMLInputElement) typedRef.current = false
      return
    }
    if (e.key === 'Escape') {
      e.preventDefault()
      typedRef.current = false
      // a field takes what it holds when it is left
      const field = e.target as HTMLInputElement | HTMLTextAreaElement
      field.value = field.defaultValue
      setRedraw((n) => n + 1)
      toDocument()
      return
    }
  }

  // a press on a button leaves the focus where it was; a value being typed is taken first
  const onMouseDown = (e: MouseEvent) => {
    const on = e.target as Element
    if (on.closest('input, textarea, label, .gs-dd, .spin-arrows')) return
    e.preventDefault()
    if (!on.closest('button')) return
    const active = document.activeElement
    if (isField(active) && paneRef.current?.contains(active)) active.blur()
  }

  return { paneRef, typedRef, redraw, working, toDocument, onKeyDown, onMouseDown, setWorking }
}

/** The title of a pane at the window's right edge, with Word's round close button. */
export function PaneHead({ title, onClose }: { title: string; onClose: () => void }) {
  const { t } = useI18n()
  return (
    <div className="pfp-head">
      <h2>{title}</h2>
      <button
        type="button"
        className="pfp-close"
        data-tip={t('appClose')}
        aria-label={t('appClose')}
        // command-exempt: puts the pane away
        onClick={onClose}
      >
        <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
          <circle cx="7" cy="7" r="7" />
          <path d="M4.7 4.7l4.6 4.6M9.3 4.7l-4.6 4.6" />
        </svg>
      </button>
    </div>
  )
}

/** Word's format pane: a title, a row of icon tabs, and the page of the chosen one. */
export function FormatPaneFrame<K extends string>({
  pane,
  className,
  title,
  tabs,
  shownTab,
  onTab,
  disabled,
  empty,
  onClose,
  children,
}: {
  pane: FormatPaneHandle
  className?: string
  title: string
  tabs: ReadonlyArray<{ id: K; label: string; icon: WordIconName }>
  shownTab: K | undefined
  onTab: (id: K) => void
  disabled: boolean
  /** said in place of the tabs when there are none */
  empty?: string
  onClose: () => void
  children: ReactNode
}) {
  const tabsId = useId()
  const onTabKey = (e: KeyboardEvent<HTMLDivElement>) => {
    const from = tabs.findIndex((tab) => tab.id === shownTab)
    const rtl = getComputedStyle(e.currentTarget).direction === 'rtl'
    const step = { ArrowRight: rtl ? -1 : 1, ArrowLeft: rtl ? 1 : -1 }[e.key]
    const to =
      step !== undefined
        ? tabs[(from + step + tabs.length) % tabs.length]
        : { Home: tabs[0], End: tabs[tabs.length - 1] }[e.key]
    if (!to) return
    e.preventDefault()
    onTab(to.id)
    e.currentTarget.querySelector<HTMLElement>(`[data-tab="${to.id}"]`)?.focus()
  }
  return (
    <aside
      ref={pane.paneRef}
      className={`picture-format-pane gs-controls gs-controls-side${className ? ` ${className}` : ''}`}
      aria-label={title}
      onKeyDown={pane.onKeyDown}
      onMouseDown={pane.onMouseDown}
      onInput={(e) => {
        // a radio button or a check box is done with its press: nothing of it is left to take
        if (isField(e.target as Element)) pane.typedRef.current = true
      }}
      onFocus={() => {
        pane.typedRef.current = false
        pane.setWorking(true)
      }}
      onBlur={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget)) pane.setWorking(false)
      }}
    >
      <PaneHead title={title} onClose={onClose} />
      {tabs.length > 0 ? (
        <>
          <div className="pfp-tabs" role="tablist" onKeyDown={onTabKey}>
            {tabs.map(({ id, label, icon }) => (
              <button
                key={id}
                type="button"
                role="tab"
                id={`${tabsId}-${id}`}
                data-tab={id}
                aria-selected={id === shownTab}
                aria-controls={`${tabsId}-panel`}
                aria-label={label}
                data-tip={label}
                tabIndex={id === shownTab ? 0 : -1}
                // command-exempt: turns to another tab of the pane
                onClick={() => onTab(id)}
              >
                <WordIcon name={icon} size={22} />
              </button>
            ))}
          </div>
          <div
            className="pfp-panel"
            role="tabpanel"
            id={`${tabsId}-panel`}
            aria-labelledby={`${tabsId}-${shownTab}`}
          >
            <fieldset disabled={disabled}>{children}</fieldset>
          </div>
        </>
      ) : (
        <p className="pfp-empty">{empty}</p>
      )}
    </aside>
  )
}

export function PaneSection({
  id,
  title,
  open,
  onFold,
  children,
}: {
  id: string
  title: string
  open: boolean
  onFold: () => void
  children: ReactNode
}) {
  return (
    <section className="pfp-section" data-section={id}>
      <button
        type="button"
        className="pfp-section-head"
        aria-expanded={open}
        // command-exempt: folds the section
        onClick={onFold}
      >
        <svg width="8" height="8" viewBox="0 0 8 8" fill="none" aria-hidden="true">
          <path
            d={open ? 'M1 2.5l3 3 3-3' : 'M2.5 1l3 3-3 3'}
            stroke="currentColor"
            strokeWidth="1.2"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
        {title}
      </button>
      {open && <div className="pfp-section-body">{children}</div>}
    </section>
  )
}

export function Row({ label, children }: { label?: string; children: ReactNode }) {
  return (
    <div className="pfp-row">
      {label && <span className="pfp-label">{label}</span>}
      {children}
    </div>
  )
}

/** A list as wide as the fields it stands among; a cut choice is told in full on hover. */
export function PaneDropdown<K extends string>({
  wide,
  ...list
}: Pick<ComponentProps<typeof Dropdown<K>>, 'value' | 'options' | 'ariaLabel' | 'onPick'> & {
  /** for long choices: takes the room its name leaves; a class of its own gives it a width */
  wide?: boolean | string
}) {
  const [cut, setCut] = useState(false)
  return (
    <span
      className={`pfp-dd${wide ? ' wide' : ''}${typeof wide === 'string' ? ` ${wide}` : ''}`}
      onPointerEnter={(e) => {
        const shown = e.currentTarget.querySelector('.gs-dd-value')
        setCut(!!shown && shown.scrollWidth > shown.clientWidth)
      }}
    >
      <Dropdown
        {...list}
        tip={cut ? list.options.find((o) => o.value === list.value)?.label : undefined}
      />
    </span>
  )
}

/** A number with a unit: shown with its unit, taken on Enter, on leaving the field and by its arrows. */
export function UnitField({
  value,
  unit,
  step,
  min,
  max,
  ariaLabel,
  onCommit,
  onEnter,
}: {
  /** null shows an empty field */
  value: number | null
  unit: '%' | '°' | ' pt'
  step: number
  min: number
  max: number
  ariaLabel: string
  onCommit: (value: number) => void
  onEnter: () => void
}) {
  const ref = useRef<HTMLInputElement>(null)
  const text = value === null ? '' : `${value}${unit}`
  const shownRef = useRef(text)
  useEffect(() => {
    shownRef.current = text
    if (ref.current && document.activeElement !== ref.current) ref.current.value = text
  }, [text])
  const read = (raw: string): number | null => {
    const typed = raw.replace(unit.trim(), '').replace(',', '.').trim()
    const n = Number(typed)
    return typed && Number.isFinite(n) && n >= min && n <= max ? n : null
  }
  const take = (next: number) => {
    shownRef.current = `${next}${unit}`
    if (ref.current) ref.current.value = shownRef.current
    onCommit(next)
  }
  const commit = () => {
    const raw = ref.current?.value ?? ''
    if (raw === shownRef.current) return
    const next = read(raw)
    if (next === null || `${next}${unit}` === shownRef.current) {
      if (ref.current) ref.current.value = shownRef.current
    } else take(next)
  }
  const onStep = (direction: StepDirection) => {
    const from = read(ref.current?.value ?? '') ?? value
    if (from !== null) take(stepOnGrid(from, direction, { step, min, max }))
  }
  return (
    <SpinField onStep={onStep}>
      <input
        ref={ref}
        type="text"
        inputMode="decimal"
        defaultValue={text}
        aria-label={ariaLabel}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key !== 'Enter') return
          e.preventDefault()
          commit()
          onEnter()
        }}
      />
    </SpinField>
  )
}
