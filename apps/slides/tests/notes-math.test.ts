import { describe, expect, it } from 'vitest'
import { notesMathOf } from '../src/renderer/notes-math'
import { buildPrintDocumentHtml } from '../src/shared/print-html'
import { notesMathHtml, notesSegments, type NotesMath } from '../src/shared/notes-math'

const eq = (line: number, reading: string): NotesMath => ({
  line,
  reading,
  mathml: `<math><mi>${reading}</mi></math>`,
})
const esc = (s: string) => s.replace(/</g, '&lt;')

describe('equations shown in the notes in place of their readings', () => {
  it('each stands where its reading is in its line', () => {
    const a = eq(0, 'x=a/b')
    expect(notesSegments('Recall x=a/b now\nsecond x=a/b', [a])).toEqual([
      ['Recall ', a, ' now'],
      ['second x=a/b'],
    ])
  })

  it('two in a line are taken in order; one whose reading was typed over is left as text', () => {
    const a = eq(0, 'a')
    const b = eq(0, 'b')
    expect(notesSegments('a+b', [a, b])).toEqual([[a, '+', b]])
    expect(notesSegments('c+b', [a, b])).toEqual([['c+', b]])
    expect(notesSegments('', [a])).toEqual([['']])
  })

  it('the printed notes page escapes the text and keeps the equation as MathML', () => {
    const a = eq(0, 'x<y')
    expect(notesMathHtml('if x<y then <b>\nend', [a], esc)).toBe(
      'if <math><mi>x<y</mi></math> then &lt;b><br>end',
    )
    const html = buildPrintDocumentHtml({
      srcs: ['data:image/png;base64,AA'],
      ratio: 16 / 9,
      layout: 'notes',
      notes: ['Recall x=a/b'],
      notesMaths: [[eq(0, 'x=a/b')]],
    })
    expect(html).toContain('<div class="note">Recall <math><mi>x=a/b</mi></math></div>')
  })

  it('notes without equations print as before', () => {
    const html = buildPrintDocumentHtml({
      srcs: ['data:image/png;base64,AA'],
      ratio: 16 / 9,
      layout: 'notes',
      notes: ['a < b\nnext'],
    })
    expect(html).toContain('<div class="note">a &lt; b<br>next</div>')
  })

  it('a page whose equations were not answered has none', () => {
    expect(notesMathOf(null)).toEqual([])
    expect(notesMathOf([])).toEqual([])
  })
})
