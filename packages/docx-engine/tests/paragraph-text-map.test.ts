import { describe, expect, it } from 'vitest'
import { mapParagraphText } from '../src/paragraph-text-map'

const texts = (xml: string) => mapParagraphText(xml)?.pieces.map((p) => p.text)

describe('mapParagraphText', () => {
  it('reads run text the way parse does: w:t, deleted text, tabs and breaks', () => {
    const xml =
      '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>' +
      '<w:r><w:t>one</w:t><w:tab/><w:t>two</w:t><w:br/><w:br w:type="page"/></w:r>' +
      '<w:del w:id="1" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del>' +
      '<w:r><w:noBreakHyphen/><w:softHyphen/><w:cr/></w:r></w:p>'
    const map = mapParagraphText(xml)!
    expect(map.pieces.map((p) => [p.text, p.editable])).toEqual([
      ['one', true],
      ['\t', false],
      ['two', true],
      ['\n', false],
      ['\f', false],
      ['gone', false],
      ['\u2011', false],
      ['\u00ad', false],
      ['\n', false],
    ])
  })

  it('groups text by what stands in the file for it: a wrapper, a field, a comment range, tracked formatting', () => {
    const map = mapParagraphText(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t></w:r>' +
        '<w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r></w:ins>' +
        '<w:hyperlink r:id="rId1"><w:r><w:t>d</w:t></w:r></w:hyperlink>' +
        '<w:r><w:rPr><w:i/><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>e</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>f</w:t></w:r><w:r><w:t>g</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
        '<w:commentRangeStart w:id="7"/><w:r><w:t>h</w:t></w:r><w:commentRangeEnd w:id="7"/>' +
        '<w:r><w:commentReference w:id="7"/></w:r><w:r><w:t>i</w:t></w:r></w:p>',
    )!
    const scopes = Object.fromEntries(map.pieces.map((p) => [p.text, p.scopes]))
    for (const free of ['a', 'i']) expect(scopes[free]).toEqual([])
    for (const alone of ['d', 'e', 'h']) expect(scopes[alone]).toHaveLength(1)
    expect(scopes.b).toHaveLength(1)
    expect(scopes.c).toEqual(scopes.b)
    expect(scopes.g).toEqual(scopes.f)
    expect(new Set(['b', 'd', 'e', 'f', 'h'].map((t) => scopes[t]![0])).size).toBe(5)
    expect(map.pieces.every((p) => !p.enclosed)).toBe(true)
  })

  it('a comment range that ends in another paragraph does not hang on the text here', () => {
    const map = mapParagraphText(
      '<w:p><w:r><w:t>a</w:t></w:r><w:commentRangeStart w:id="7"/><w:r><w:t>b</w:t></w:r></w:p>',
    )!
    expect(map.pieces.map((p) => p.scopes)).toEqual([[], []])
    const tail = mapParagraphText(
      '<w:p><w:r><w:t>c</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:t>d</w:t></w:r></w:p>',
    )!
    expect(tail.pieces.map((p) => p.scopes)).toEqual([[], []])
  })

  it('marks text inside a wrapper that run properties do not tell of', () => {
    const map = mapParagraphText(
      '<w:p><w:r><w:t>a</w:t></w:r><w:bdo w:val="rtl"><w:r><w:t>b</w:t></w:r></w:bdo>' +
        '<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>c</w:t></w:r></w:sdtContent></w:sdt>' +
        '<w:smartTag w:uri="u" w:element="e"><w:r><w:t>d</w:t></w:r></w:smartTag>' +
        '<w:hyperlink r:id="rId1"><w:r><w:t>e</w:t></w:r></w:hyperlink></w:p>',
    )!
    expect(map.pieces.map((p) => [p.text, p.enclosed])).toEqual([
      ['a', false],
      ['b', true],
      ['c', true],
      ['d', true],
      ['e', false],
    ])
  })

  it('text that gains an outer space is kept whatever xml:space said before', () => {
    for (const [tag, kept] of [
      ['<w:t>', '<w:t xml:space="preserve">'],
      ['<w:t xml:space="default">', '<w:t xml:space="preserve">'],
      ["<w:t xml:space='default'>", '<w:t xml:space="preserve">'],
      ['<w:t xml:space="preserve">', '<w:t xml:space="preserve">'],
    ]) {
      const map = mapParagraphText(`<w:p><w:r>${tag}ab</w:t></w:r></w:p>`)!
      expect(map.rewrite(new Map([[0, [{ at: 2, remove: 0, insert: ' ' }]]]))).toBe(
        `<w:p><w:r>${kept}ab </w:t></w:r></w:p>`,
      )
    }
  })

  it('leaves field instructions and math out of the text', () => {
    expect(
      texts(
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r>' +
          '<w:r><w:fldChar w:fldCharType="end"/></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>',
      ),
    ).toEqual(['3'])
  })

  it('an edit changes the characters it names and no other byte', () => {
    const xml =
      '<w:p w:rsidR="00AA"><w:r><w:rPr/><w:t>a&#160;b &quot;c&quot; &amp; d</w:t></w:r>' +
      '<w:r><w:t>tail</w:t></w:r></w:p>'
    const map = mapParagraphText(xml)!
    expect(map.pieces[0]!.text).toBe('a\u00a0b "c" & d')
    const out = map.rewrite(
      new Map([
        [
          0,
          [
            { at: 1, remove: 1, insert: ' ' },
            { at: 10, remove: 1, insert: '<e>' },
          ],
        ],
      ]),
    )
    expect(out).toBe(
      '<w:p w:rsidR="00AA"><w:r><w:rPr/><w:t>a b &quot;c&quot; &amp; &lt;e&gt;</w:t></w:r>' +
        '<w:r><w:t>tail</w:t></w:r></w:p>',
    )
  })

  it('text that now starts or ends with a space is kept as written', () => {
    const xml =
      '<w:p><w:r><w:t>word</w:t></w:r><w:r><w:t xml:space="preserve"> next</w:t></w:r></w:p>'
    const map = mapParagraphText(xml)!
    expect(
      map.rewrite(
        new Map([
          [0, [{ at: 4, remove: 0, insert: ' ' }]],
          [1, [{ at: 0, remove: 1, insert: '' }]],
        ]),
      ),
    ).toBe(
      '<w:p><w:r><w:t xml:space="preserve">word </w:t></w:r><w:r><w:t xml:space="preserve">next</w:t></w:r></w:p>',
    )
  })

  it('does not cut a character written as one entity', () => {
    const map = mapParagraphText('<w:p><w:r><w:t>a&#x1F600;b</w:t></w:r></w:p>')!
    expect(map.pieces[0]!.text).toBe('a\u{1F600}b')
    expect(map.rewrite(new Map([[0, [{ at: 2, remove: 1, insert: '' }]]]))).toBeNull()
    expect(map.rewrite(new Map([[0, [{ at: 1, remove: 2, insert: '' }]]]))).toBe(
      '<w:p><w:r><w:t>ab</w:t></w:r></w:p>',
    )
    expect(map.rewrite(new Map([[0, [{ at: 3, remove: 1, insert: 'c' }]]]))).toBe(
      '<w:p><w:r><w:t>a&#x1F600;c</w:t></w:r></w:p>',
    )
  })

  it('reads a paragraph whose content-control shell opens or closes on another block', () => {
    expect(
      texts(
        '<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>a</w:t></w:r></w:p>',
      ),
    ).toEqual(['a'])
    expect(texts('<w:p><w:r><w:t>b</w:t></w:r></w:p></w:sdtContent></w:sdt>')).toEqual(['b'])
  })

  it('declines what it would not read as parse does', () => {
    // a w:t without xml:space loses its outer spaces on read
    expect(mapParagraphText('<w:p><w:r><w:t> a </w:t></w:r></w:p>')).toBeNull()
    expect(mapParagraphText('<w:p><w:r><w:t>a\nb</w:t></w:r></w:p>')).toBeNull()
    expect(
      mapParagraphText('<w:p><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r></w:p>'),
    ).toBeNull()
    expect(mapParagraphText('<w:p><w:r><w:t>a</w:t></w:r><!-- note --></w:p>')).toBeNull()
    expect(
      mapParagraphText(
        '<w:p><w:r><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:t>in</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></w:r></w:p>',
      ),
    ).toBeNull()
    expect(mapParagraphText('<w:p><w:r><w:t>a</w:t></w:p>')).toBeNull()
  })
})
