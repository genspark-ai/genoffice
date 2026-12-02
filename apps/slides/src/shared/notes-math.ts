/**
 * Speaker notes are edited and stored as plain text in which an equation is its
 * one-line reading. Where they are shown, the reading is replaced by the equation.
 */

/** An equation of the notes ready to show: the line it is on, its reading there, its MathML. */
export interface NotesMath {
  line: number
  reading: string
  mathml: string
}

export type NotesSegment = string | NotesMath

/**
 * The notes cut into lines of text and equations. An equation whose reading is no longer
 * in its line (the text was changed) is left out: the line then shows as it is written.
 */
export function notesSegments(text: string, maths: readonly NotesMath[]): NotesSegment[][] {
  return text.split('\n').map((line, i) => {
    const out: NotesSegment[] = []
    let from = 0
    for (const m of maths) {
      if (m.line !== i || !m.reading || !m.mathml) continue
      const at = line.indexOf(m.reading, from)
      if (at < 0) continue
      if (at > from) out.push(line.slice(from, at))
      out.push(m)
      from = at + m.reading.length
    }
    if (from < line.length || !out.length) out.push(line.slice(from))
    return out
  })
}

/** The notes as HTML: text escaped by `esc`, equations as inline MathML, lines parted by <br>. */
export function notesMathHtml(
  text: string,
  maths: readonly NotesMath[],
  esc: (s: string) => string,
): string {
  return notesSegments(text, maths)
    .map((line) => line.map((s) => (typeof s === 'string' ? esc(s) : s.mathml)).join(''))
    .join('<br>')
}
