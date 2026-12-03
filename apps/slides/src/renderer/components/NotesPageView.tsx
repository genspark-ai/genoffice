/**
 * View › Notes Page: the current slide's notes page — the slide across the top
 * of a portrait page, its notes under it, typed in place. One page at a time;
 * Page Up / Page Down, the arrow keys outside the notes, or the wheel move
 * through the deck.
 */
import { useEffect, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { NotesPageFrames, NotesPageText } from '../../shared/ipc'
import { notesPageKeyStep, notesPageLayout } from '../../shared/notes-page'
import { useFieldAutocorrect } from '../autocorrect-field'
import { useI18n } from '../i18n/locale'
import { inTextField } from '../keyboard-actions'
import { SlideThumb } from '../SlideThumb'
import type { NotesMath } from '../../shared/notes-math'
import { NotesText } from './NotesText'

const WHEEL_STEP_MS = 250
const FLEX = { l: 'flex-start', t: 'flex-start', ctr: 'center', r: 'flex-end', b: 'flex-end' }
const TEXT_ALIGN = { l: 'left', ctr: 'center', r: 'right' } as const

export function NotesPageView({
  slide,
  frames,
  texts,
  images,
  notes,
  notesMaths,
  onNotesChange,
  onNotesBlur,
  onStep,
  overlayOpen,
}: {
  slide: RenderSlide
  /** where the deck's notes master puts the slide image and the notes; null without one */
  frames: NotesPageFrames | null
  /** header, date, footer and page number of this slide's notes page */
  texts: NotesPageText[]
  images: Map<string, HTMLImageElement>
  /** null while the page's notes are still loading: nothing can be typed until they arrive */
  notes: string | null
  /** the equations in the notes, drawn in place of their readings */
  notesMaths?: readonly NotesMath[]
  onNotesChange: (text: string) => void
  onNotesBlur: () => void
  /** one page back (-1) or forward (1) */
  onStep: (delta: -1 | 1) => void
  /** a dialog or menu is open over the view: its keys are not the view's */
  overlayOpen: boolean
}) {
  const { t } = useI18n()
  const viewRef = useRef<HTMLDivElement>(null)
  const [avail, setAvail] = useState({ w: 600, h: 800 })
  useEffect(() => {
    const el = viewRef.current
    if (!el) return
    const measure = () => setAvail({ w: el.clientWidth - 48, h: el.clientHeight - 48 })
    measure()
    const observer = new ResizeObserver(measure)
    observer.observe(el)
    return () => observer.disconnect()
  }, [])
  const page = notesPageLayout(avail.w, avail.h, slide.widthPx / slide.heightPx, frames)

  const onStepRef = useRef(onStep)
  onStepRef.current = onStep
  const overlayOpenRef = useRef(overlayOpen)
  overlayOpenRef.current = overlayOpen
  const notesRef = useRef<HTMLTextAreaElement | null>(null)
  const autocorrectRef = useFieldAutocorrect()
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.metaKey || e.ctrlKey || e.altKey) return
      const step = notesPageKeyStep(e.key, {
        overlayOpen: overlayOpenRef.current,
        inField: inTextField(),
        inNotes:
          document.activeElement === notesRef.current ||
          !!document.activeElement?.closest('.notes-rich'),
      })
      if (step === null) return
      e.preventDefault()
      e.stopPropagation()
      onStepRef.current(step)
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const lastWheel = useRef(0)
  const onWheel = (e: React.WheelEvent) => {
    if (e.ctrlKey || e.metaKey || Math.abs(e.deltaY) < 8) return
    const box = e.target instanceof HTMLTextAreaElement ? e.target : null
    // the notes scroll first; the page turns once they are at their end
    if (box) {
      const atTop = box.scrollTop <= 0
      const atEnd = box.scrollTop + box.clientHeight >= box.scrollHeight - 1
      if (e.deltaY < 0 ? !atTop : !atEnd) return
    }
    const now = Date.now()
    if (now - lastWheel.current < WHEEL_STEP_MS) return
    lastWheel.current = now
    onStep(e.deltaY > 0 ? 1 : -1)
  }

  return (
    <div className="notes-page-view" ref={viewRef} onWheel={onWheel}>
      <div className="notes-page" style={{ width: page.pageW, height: page.pageH }}>
        <div
          className="notes-page-slide"
          style={{ left: page.slideX, top: page.slideY, width: page.slideW, height: page.slideH }}
        >
          <SlideThumb slide={slide} images={images} width={page.slideW} />
        </div>
        {frames &&
          texts.map((text) => (
            <div
              key={text.type}
              className="notes-page-furniture"
              data-ph={text.type}
              style={{
                left: (text.box.x / frames.page.cx) * page.pageW,
                top: (text.box.y / frames.page.cy) * page.pageH,
                width: (text.box.cx / frames.page.cx) * page.pageW,
                height: (text.box.cy / frames.page.cy) * page.pageH,
                fontSize: (text.sizePt / 72) * page.scale,
                justifyContent: FLEX[text.align],
                alignItems: FLEX[text.anchor],
                textAlign: TEXT_ALIGN[text.align],
              }}
            >
              {text.text}
            </div>
          ))}
        {notes !== null && notesMaths?.length ? (
          <NotesText
            className="notes-page-text"
            style={{
              left: page.notesX,
              top: page.notesY,
              width: page.notesW,
              height: page.notesH,
              fontSize: page.fontPx,
            }}
            text={notes}
            maths={notesMaths}
            label={t('appNotesLabel')}
            onChange={onNotesChange}
            onBlur={onNotesBlur}
          />
        ) : (
          <textarea
            ref={(field) => {
              notesRef.current = field
              autocorrectRef(field)
            }}
            className="notes-page-text"
            style={{
              left: page.notesX,
              top: page.notesY,
              width: page.notesW,
              height: page.notesH,
              fontSize: page.fontPx,
            }}
            value={notes ?? ''}
            readOnly={notes === null}
            placeholder={notes === null ? '' : t('appNotesClickToAdd')}
            aria-label={t('appNotesLabel')}
            onChange={(e) => onNotesChange(e.target.value)}
            onBlur={onNotesBlur}
          />
        )}
      </div>
    </div>
  )
}
