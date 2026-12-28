import type { PageNoteItem } from '../pagination-types'
import { Fragment, type ReactNode } from 'react'
import { noteMarkText, type NoteKind } from '../note-format'
import { darkPageColor } from '../editor/dark-page'
import { textColorValue } from '../editor/text-color'
import { textOutlineCssValue } from '../editor/text-outline'
import { hyphenPieces } from '../editor/hyphenation-static'
import {
  NOTE_MARK_STYLE,
  NOTE_PARA_CLASS,
  noteParagraphs,
  noteRunClass,
  noteRunRaise,
} from '../editor/note-dom'
import { squeezedPieces } from '../editor/note-squeeze'
import { cssFontFamily } from '../text-layout/font-rules'
import { HyphenatedText } from './HyphenatedText'

/** the paragraphs of a note entry on a page (the React twin of note-dom's appendNoteRuns) */
export function NoteContent({
  item,
  kind,
  textClass,
  canvas,
}: {
  item: PageNoteItem
  kind: NoteKind
  /** class of a box around each paragraph's text, its number and the space after it left out */
  textClass?: string
  /** drawn on the editing canvas: colors carry their dark-page twin */
  canvas?: boolean
}) {
  const mark = noteMarkText(kind, item.no, item.fmt)
  return noteParagraphs(item).map(({ runs, style }, pi) => {
    const pieces = hyphenPieces(runs.map((run) => run.text))
    const empty = runs.every((run) => !run.text && !run.refMark)
    const starts: number[] = []
    runs.reduce((at, run) => {
      starts.push(at)
      return run.refMark ? at : at + run.text.length
    }, 0)
    const textOf = (ri: number) => {
      if (pieces && pieces[ri].length > 1) return <HyphenatedText pieces={pieces[ri]} />
      const { text } = runs[ri]
      const squeezed = squeezedPieces(text, starts[ri], item.squeezes?.[pi])
      if (!squeezed) return text
      return squeezed.map((part, i) =>
        part.px === undefined ? (
          part.text
        ) : (
          <span key={i} style={{ wordSpacing: `${-part.px}px` }}>
            {part.text}
          </span>
        ),
      )
    }
    const runEl = (run: (typeof runs)[number], ri: number): ReactNode => {
      if (run.refMark)
        return pi === 0 && !item.noRefMark ? (
          <sup key={ri} style={NOTE_MARK_STYLE}>
            {mark}
          </sup>
        ) : null
      if (run.markGap) return <Fragment key={ri}>{textOf(ri)}</Fragment>
      return (
        <span
          key={ri}
          className={noteRunClass(run)}
          style={{
            fontWeight: run.bold ? 600 : undefined,
            fontStyle: run.italic ? 'italic' : undefined,
            textDecoration:
              [run.underline && 'underline', run.strike && 'line-through']
                .filter(Boolean)
                .join(' ') || undefined,
            color: run.color ? textColorValue(run.color) : undefined,
            ...(canvas && run.color && run.color !== 'auto'
              ? { '--dk-c': darkPageColor(run.color) }
              : {}),
            fontSize: run.sizeHalfPoints ? `${run.sizeHalfPoints / 2}pt` : undefined,
            ...noteRunRaise(run),
            fontFamily: run.fontAscii ? cssFontFamily(run.fontAscii) : undefined,
            WebkitTextStroke: run.textOutline ? textOutlineCssValue(run.textOutline) : undefined,
            textTransform: run.caps === 'all' ? 'uppercase' : undefined,
            fontVariantCaps: run.caps === 'small' ? 'small-caps' : undefined,
          }}
        >
          {textOf(ri)}
        </span>
      )
    }
    const drawn = runs.map(runEl)
    const textFrom = runs[0]?.refMark ? (runs[1]?.markGap ? 2 : 1) : 0
    return (
      <div key={pi} className={NOTE_PARA_CLASS} style={style}>
        {textClass ? (
          <>
            {drawn.slice(0, textFrom)}
            <span className={textClass}>{drawn.slice(textFrom)}</span>
          </>
        ) : (
          drawn
        )}
        {/* an empty paragraph keeps its line */}
        {empty && <br />}
      </div>
    )
  })
}
