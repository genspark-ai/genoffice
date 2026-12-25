import { describe, expect, it } from 'vitest'
import type { Run } from '@genoffice/docx-engine'
import { textEditedInPlace, type RunIdentity } from '../src/renderer/editor/text-in-place'

const identify = (run: Run): RunIdentity => ({
  key: JSON.stringify([
    !!run.bold,
    run.ins?.id ?? null,
    run.del?.id ?? null,
    run.noteRef?.id ?? null,
  ]),
  atomic: run.text === '' || !!run.noteRef,
  display: !!run.noteRef,
})
const edit = (xml: string, before: Run[], after: Run[]) =>
  textEditedInPlace(xml, before, after, identify)

const BOLD = '<w:rPr><w:b/></w:rPr>'

describe('textEditedInPlace', () => {
  it('writes each changed character into the w:t it sits in', () => {
    const xml =
      '<w:p><w:r w:rsidR="01"><w:t>a\u00a0b</w:t></w:r><w:proofErr w:type="spellStart"/>' +
      '<w:r w:rsidR="02"><w:t>c\u00a0d\u00a0e</w:t></w:r></w:p>'
    expect(edit(xml, [{ text: 'a\u00a0bc\u00a0d\u00a0e' }], [{ text: 'a bc d e' }])).toBe(
      xml.replaceAll('\u00a0', ' '),
    )
  })

  it('text replacing a span of two runs lands in the run the span starts in', () => {
    const xml = `<w:p><w:r>${BOLD}<w:t>Hel</w:t></w:r><w:r><w:t>lo there</w:t></w:r></w:p>`
    expect(
      edit(
        xml,
        [{ text: 'Hel', bold: true }, { text: 'lo there' }],
        [{ text: 'Bye', bold: true }, { text: ' there' }],
      ),
    ).toBe(
      `<w:p><w:r>${BOLD}<w:t>Bye</w:t></w:r><w:r><w:t xml:space="preserve"> there</w:t></w:r></w:p>`,
    )
  })

  it('typed text joins the run before it, or the one after when that is the one it is formatted as', () => {
    const xml = `<w:p><w:r><w:t>ab</w:t></w:r><w:r>${BOLD}<w:t>cd</w:t></w:r></w:p>`
    const before: Run[] = [{ text: 'ab' }, { text: 'cd', bold: true }]
    expect(edit(xml, before, [{ text: 'abX' }, { text: 'cd', bold: true }])).toBe(
      `<w:p><w:r><w:t>abX</w:t></w:r><w:r>${BOLD}<w:t>cd</w:t></w:r></w:p>`,
    )
    expect(edit(xml, before, [{ text: 'ab' }, { text: 'Xcd', bold: true }])).toBe(
      `<w:p><w:r><w:t>ab</w:t></w:r><w:r>${BOLD}<w:t>Xcd</w:t></w:r></w:p>`,
    )
  })

  it('leaves the paragraph to be rebuilt when the edit is more than text', () => {
    const xml = '<w:p><w:r><w:t>plain words</w:t></w:r></w:p>'
    const before: Run[] = [{ text: 'plain words' }]
    // new formatting
    expect(edit(xml, before, [{ text: 'plain ' }, { text: 'words', bold: true }])).toBeNull()
    // a tracked replacement
    expect(
      edit(xml, before, [
        { text: 'plain ' },
        { text: 'words', del: { id: '1', author: 'A' } },
        { text: 'terms', ins: { id: '2', author: 'A' } },
      ]),
    ).toBeNull()
    // a tab is an element, not a character of a w:t
    expect(edit(xml, before, [{ text: 'plain\twords' }])).toBeNull()
    // the runs do not say what the XML holds
    expect(edit(xml, [{ text: 'other words' }], [{ text: 'other terms' }])).toBeNull()
  })

  it('does not write into deleted text, tabs or atomic runs', () => {
    const xml =
      '<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>' +
      '<w:del w:id="1" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>'
    const before: Run[] = [{ text: 'a\tb' }, { text: 'old', del: { id: '1', author: 'A' } }]
    expect(
      edit(xml, before, [{ text: 'A\tB' }, { text: 'old', del: { id: '1', author: 'A' } }]),
    ).toBe(xml.replace('>a<', '>A<').replace('>b<', '>B<'))
    expect(
      edit(xml, before, [{ text: 'ab' }, { text: 'old', del: { id: '1', author: 'A' } }]),
    ).toBeNull()
    expect(
      edit(xml, before, [{ text: 'a\tb' }, { text: 'new', del: { id: '1', author: 'A' } }]),
    ).toBeNull()
  })

  it('text removed whole from an inserted run or a link is not left as an empty wrapper', () => {
    const ins = { id: '1', author: 'A' }
    const xml =
      '<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r>' +
      '<w:ins w:id="1" w:author="A"><w:r><w:t>added</w:t></w:r></w:ins></w:p>'
    const before: Run[] = [{ text: 'kept ' }, { text: 'added', ins }]
    expect(edit(xml, before, [{ text: 'kept ' }])).toBeNull()
    expect(edit(xml, before, [{ text: 'kept ' }, { text: 'add', ins }])).toBe(
      xml.replace('added', 'add'),
    )
    // a plain run can go empty
    expect(edit(xml, before, [{ text: 'added', ins }])).toBe(xml.replace('kept ', ''))
  })

  it('a field or a comment range that would be left around no text is not written in place', () => {
    const field =
      '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>Tar</w:t></w:r><w:r><w:t>get</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    const result = (text: string): Run => ({ text, bold: true })
    const fieldRuns: Run[] = [{ text: 'See ' }, result('Target')]
    expect(edit(field, fieldRuns, [{ text: 'See ' }])).toBeNull()
    expect(edit(field, fieldRuns, [{ text: 'See ' }, result('get')])).toBe(field.replace('Tar', ''))

    const comment =
      '<w:p><w:r><w:t xml:space="preserve">one </w:t></w:r><w:commentRangeStart w:id="7"/>' +
      '<w:r><w:t>two</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>' +
      '<w:r><w:t xml:space="preserve"> three</w:t></w:r></w:p>'
    const runs: Run[] = [{ text: 'one two three' }]
    expect(edit(comment, runs, [{ text: 'one  three' }])).toBeNull()
    expect(edit(comment, runs, [{ text: 'one to three' }])).toBe(comment.replace('two', 'to'))
    expect(edit(comment, runs, [{ text: 'two three' }])).toBe(comment.replace('one ', ''))
  })

  it('text in a wrapper the runs do not tell of is edited only strictly inside it', () => {
    const xml =
      '<w:p><w:r><w:t xml:space="preserve">abc </w:t></w:r><w:bdo w:val="rtl"><w:r><w:t>xyz</w:t></w:r></w:bdo>' +
      '<w:r><w:t xml:space="preserve"> def</w:t></w:r></w:p>'
    const before: Run[] = [{ text: 'abc xyz def' }]
    expect(edit(xml, before, [{ text: 'abc xQz def' }])).toBe(xml.replace('xyz', 'xQz'))
    expect(edit(xml, before, [{ text: 'abQ xyz deQ' }])).toBe(
      xml.replace('abc', 'abQ').replace('def', 'deQ'),
    )
    // at the wrapper's edge the new text may belong on either side
    expect(edit(xml, before, [{ text: 'abc Qxyz def' }])).toBeNull()
    expect(edit(xml, before, [{ text: 'abc xyzQ def' }])).toBeNull()
    expect(edit(xml, before, [{ text: 'abc Qyz def' }])).toBeNull()
    expect(edit(xml, before, [{ text: 'New sentence.' }])).toBeNull()
  })

  it('a note mark keeps its place whatever number the model shows for it', () => {
    const xml =
      '<w:p><w:r><w:t>see</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> more</w:t></w:r></w:p>'
    const mark = (text: string): Run => ({ text, noteRef: { kind: 'footnote', id: '2' } }) as Run
    expect(
      edit(
        xml,
        [{ text: 'see' }, mark('1'), { text: ' more' }],
        [{ text: 'saw' }, mark('2'), { text: ' more' }],
      ),
    ).toBe(xml.replace('see', 'saw'))
    // nothing the file holds changed
    expect(
      edit(
        xml,
        [{ text: 'see' }, mark('1'), { text: ' more' }],
        [{ text: 'see' }, mark('2'), { text: ' more' }],
      ),
    ).toBe(xml)
    // text typed after the mark stays after it
    expect(
      edit(
        xml,
        [{ text: 'see' }, mark('1'), { text: ' more' }],
        [{ text: 'see' }, mark('1'), { text: 'X more' }],
      ),
    ).toBe(xml.replace(' more', 'X more'))
    // the mark is gone
    expect(
      edit(xml, [{ text: 'see' }, mark('1'), { text: ' more' }], [{ text: 'see more' }]),
    ).toBeNull()
  })

  it('a paragraph rewritten end to end is still one edit of its text', () => {
    const was = Array.from({ length: 900 }, (_, i) => String.fromCharCode(97 + (i % 26))).join('')
    const now = Array.from({ length: 900 }, (_, i) =>
      String.fromCharCode(65 + ((i * 7) % 26)),
    ).join('')
    const xml = `<w:p><w:r><w:t>${was.slice(0, 400)}</w:t></w:r><w:r><w:t>${was.slice(400)}</w:t></w:r></w:p>`
    expect(edit(xml, [{ text: was }], [{ text: now }])).toBe(
      `<w:p><w:r><w:t>${now}</w:t></w:r><w:r><w:t></w:t></w:r></w:p>`,
    )
  })
})
