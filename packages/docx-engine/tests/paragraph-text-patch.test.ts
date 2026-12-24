import { describe, expect, it } from 'vitest'
import { patchParagraphText } from '../src/index'

const patched = (content: string, ...edits: Array<[string, string]>) =>
  patchParagraphText(
    `<w:p>${content}</w:p>`,
    edits.map(([before, after]) => ({ before, after })),
  )?.content ?? null

describe('patchParagraphText', () => {
  it('keeps the start tag and leaves the paragraph properties to the caller', () => {
    const xml =
      '<w:p w:rsidR="00AB"><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>one</w:t></w:r></w:p>'
    expect(patchParagraphText(xml, [{ before: 'one', after: 'two' }])).toEqual({
      open: '<w:p w:rsidR="00AB">',
      content: '<w:r><w:t>two</w:t></w:r>',
    })
  })

  it('puts a replacement that spans elements where it starts', () => {
    expect(
      patched('<w:r><w:t>abXY</w:t></w:r><w:proofErr/><w:r><w:t>ZWcd</w:t></w:r>', [
        'abXYZWcd',
        'ab--cd',
      ]),
    ).toBe('<w:r><w:t>ab--</w:t></w:r><w:proofErr/><w:r><w:t>cd</w:t></w:r>')
  })

  it('edits several places of one run without moving text between its elements', () => {
    expect(
      patched('<w:r><w:t>a1b</w:t></w:r><w:r><w:t>c1d</w:t></w:r>', ['a1bc1d', 'a22bc22d']),
    ).toBe('<w:r><w:t>a22b</w:t></w:r><w:r><w:t>c22d</w:t></w:r>')
  })

  it('inserts at a run boundary into the run that grew', () => {
    const two = '<w:r><w:t>ab</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>cd</w:t></w:r>'
    expect(patched(two, ['ab', 'abX'], ['cd', 'cd'])).toBe(two.replace('ab', 'abX'))
    expect(patched(two, ['ab', 'ab'], ['cd', 'Xcd'])).toBe(two.replace('cd', 'Xcd'))
  })

  it.each([
    ['emoji', 'a😀', '😁b', 'a😁b', 'a', '😁b'],
    ['CJK Extension B', '一𠮷', '𠮟二', '一𠮟二', '一', '𠮟二'],
    ['a shared low surrogate', 'ab', '😀c', 'a🨀c', 'a🨀', 'c'],
    ['texts of equal length', 'a😀', '😁bc', 'a😁xyz', 'a😁xyz', ''],
  ])('never splits a surrogate pair: %s', (_, one, two, after, oneNow, twoNow) => {
    const runs = (x: string, y: string) => `<w:r><w:t>${x}</w:t></w:r><w:r><w:t>${y}</w:t></w:r>`
    expect(patched(runs(one, two), [one + two, after])).toBe(runs(oneNow, twoNow))
  })

  it('escapes the new text and preserves its edge spaces', () => {
    expect(patched('<w:r><w:t>a &amp; b</w:t></w:r>', ['a & b', 'a & <b> '])).toBe(
      '<w:r><w:t xml:space="preserve">a &amp; &lt;b&gt; </w:t></w:r>',
    )
  })

  it.each<[string, string, [string, string]]>([
    ['a removed tab', '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>', ['a\tb', 'ab']],
    ['an added line break', '<w:r><w:t>ab</w:t></w:r>', ['ab', 'a\nb']],
    ['deleted text', '<w:del><w:r><w:delText>ab</w:delText></w:r></w:del>', ['ab', 'ax']],
    ['text the model reads differently', '<w:r><w:t>ab</w:t></w:r>', ['abc', 'abd']],
    [
      'a nested paragraph',
      '<w:r><w:pict><w:txbxContent><w:p/></w:txbxContent></w:pict><w:t>ab</w:t></w:r>',
      ['ab', 'ax'],
    ],
  ])('leaves %s to a rebuild', (_, content, edit) => {
    expect(patched(content, edit)).toBeNull()
  })
})
