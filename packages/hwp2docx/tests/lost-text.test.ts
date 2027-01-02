/**
 * Text Hangul shows must reach the .docx or be named in `dropped`: captions of
 * pictures and other objects, overlaid and annotated characters, and the
 * elements the filter does not convert.
 */

import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx } from '../../docx-engine/src/index'
import { convertHwpxToDocx } from '../src/index'

const NS =
  'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section"' +
  ' xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"'

const HEADER =
  `<?xml version="1.0" encoding="UTF-8"?><hh:head ${NS}><hh:refList><hh:charProperties>` +
  '<hh:charPr id="0" height="1000" textColor="#000000"/><hh:charPr id="1" height="1600" textColor="#0000FF"/>' +
  '</hh:charProperties><hh:numberings><hh:numbering id="1" start="0">' +
  '<hh:paraHead start="1" level="1" numFormat="DIGIT">^1.</hh:paraHead></hh:numbering></hh:numberings>' +
  '<hh:paraProperties><hh:paraPr id="0"><hh:align horizontal="LEFT"/></hh:paraPr>' +
  '<hh:paraPr id="1"><hh:align horizontal="LEFT"/><hh:heading type="NUMBER" idRef="1" level="0"/></hh:paraPr>' +
  '</hh:paraProperties></hh:refList></hh:head>'

/** 1×1 PNG */
const PNG = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'base64',
  ),
)

const t = (text: string): string => `<hp:t>${text}</hp:t>`
const p = (content: string, attrs = 'paraPrIDRef="0"'): string =>
  `<hp:p ${attrs}><hp:run charPrIDRef="0">${content}</hp:run></hp:p>`
const caption = (side: string, content = t('캡션 글')): string =>
  `<hp:caption side="${side}" fullSz="0" width="8504" gap="850" lastWidth="8504"><hp:subList>${p(content)}</hp:subList></hp:caption>`
const picture = (inner: string, asChar = 1, image = 'image1'): string =>
  `<hp:pic textWrap="TOP_AND_BOTTOM"><hp:sz width="7500" height="7500"/><hp:pos treatAsChar="${asChar}"/>${inner}` +
  `<hc:img binaryItemIDRef="${image}"/></hp:pic>`
const table = (inner: string, cell = t('셀')): string =>
  `<hp:tbl rowCnt="1" colCnt="1"><hp:sz width="10000" height="2000"/><hp:pos treatAsChar="1"/>${inner}<hp:tr><hp:tc><hp:subList>${p(cell)}</hp:subList>` +
  '<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="10000" height="2000"/></hp:tc></hp:tr></hp:tbl>'
const compose = (circle: string, text: string): string =>
  `<hp:compose circleType="${circle}" charSz="-3" composeType="SPREAD" charPrCnt="1" composeText="${text}"><hp:charPr prIDRef="0"/></hp:compose>`
const dutmal = (main: string, sub: string, pos = 'TOP'): string =>
  `<hp:dutmal posType="${pos}" szRatio="0" option="0" styleIDRef="0" align="CENTER"><hp:mainText>${main}</hp:mainText><hp:subText>${sub}</hp:subText></hp:dutmal>`

async function convert(body: string) {
  const zip = new JSZip()
  zip.file('mimetype', 'application/hwp+zip')
  zip.file('Contents/header.xml', HEADER)
  zip.file(
    'Contents/section0.xml',
    `<?xml version="1.0" encoding="UTF-8"?><hs:sec ${NS}>${body}</hs:sec>`,
  )
  zip.file('BinData/image1.png', PNG)
  const result = await convertHwpxToDocx(await zip.generateAsync({ type: 'uint8array' }))
  const doc = await (await JSZip.loadAsync(result.docx)).file('word/document.xml')!.async('string')
  const parsed = await parseDocx(result.docx)
  return {
    doc,
    /** one entry per paragraph or table of the body: its text, [pic] for a drawing, | around cells */
    lines: outline(doc),
    dropped: Object.fromEntries(result.dropped.map(({ what, count }) => [what, count])),
    runs: parsed.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : [])),
  }
}

function outline(doc: string): string[] {
  const body = doc.slice(doc.indexOf('<w:body>') + 8, doc.lastIndexOf('<w:sectPr'))
  return (body.match(/<w:tbl>.*?<\/w:tbl>|<w:p\/>|<w:p[\s>].*?<\/w:p>/gs) ?? [])
    .filter((xml) => !/w:line="20" w:lineRule="exact"/.test(xml))
    .map((xml) => {
      const text = xml
        .replace(/<w:rt>.*?<\/w:rt>/gs, '')
        .replace(/<w:drawing>.*?<\/w:drawing>/gs, '[pic]')
        .replace(/<[^>]+>/g, '')
      return xml.startsWith('<w:tbl>') ? `|${text}|` : text
    })
}

describe('captions', () => {
  it('keeps a picture caption on its own side of the picture', async () => {
    const above = await convert(p(t('앞')) + p(picture(caption('TOP'))) + p(t('뒤')))
    expect(above.lines).toEqual(['앞', '캡션 글', '[pic]', '뒤'])
    const below = await convert(p(t('앞')) + p(picture(caption('BOTTOM'))) + p(t('뒤')))
    expect(below.lines).toEqual(['앞', '[pic]', '캡션 글', '뒤'])
    // both sides Word can hold in the flow: nothing to report
    expect([above.dropped, below.dropped]).toEqual([{}, {}])
  })

  it.each(['LEFT', 'RIGHT'])('sets a %s caption under its picture and says so', async (side) => {
    const { lines, dropped } = await convert(p(picture(caption(side))))
    expect(lines).toEqual(['[pic]', '캡션 글'])
    expect(dropped).toEqual({ 'captions-moved': 1 })
  })

  it('keeps the caption of a placed picture next to the paragraph that anchors it', async () => {
    const { doc, lines, dropped } = await convert(p(picture(caption('BOTTOM'), 0) + t('본문')))
    expect(doc).toContain('<wp:anchor')
    expect(lines).toEqual(['[pic]본문', '캡션 글'])
    expect(dropped).toEqual({ 'captions-moved': 1 })
  })

  it('keeps the order of several captioned pictures and the text of their line', async () => {
    const one = (n: number, side: string) => picture(caption(side, t(`그림 ${n}`)))
    const { lines } = await convert(p(one(1, 'BOTTOM') + t('와') + one(2, 'BOTTOM')))
    expect(lines).toEqual(['[pic]와[pic]', '그림 1', '그림 2'])
    // a table splits the paragraph: each caption stays with its own part
    const split = await convert(p(one(1, 'BOTTOM') + table('') + one(2, 'TOP')))
    expect(split.lines).toEqual(['[pic]', '그림 1', '|셀|', '그림 2', '[pic]'])
  })

  it('starts the page with the caption when its picture starts one', async () => {
    const { doc, lines } = await convert(
      p(t('앞')) + p(picture(caption('TOP')), 'paraPrIDRef="0" pageBreak="1"'),
    )
    expect(lines).toEqual(['앞', '캡션 글', '[pic]'])
    expect(doc.match(/<w:pageBreakBefore\/>/g)).toHaveLength(1)
    const first = doc.slice(doc.lastIndexOf('<w:p>', doc.indexOf('캡션 글')))
    expect(first.slice(0, first.indexOf('캡션 글'))).toContain('<w:pageBreakBefore/>')
  })

  it('keeps the caption of a picture taller than its cell clear of the picture', async () => {
    // without a caption the picture is set over the cell (wrapNone), which would cover it
    expect((await convert(p(table('', picture(''))))).doc).toContain('<wp:wrapNone/>')
    for (const asChar of [1, 0]) {
      const { doc, lines } = await convert(p(table('', picture(caption('BOTTOM'), asChar))))
      expect(lines).toEqual(['|[pic]캡션 글|'])
      expect(doc).not.toContain('<wp:wrapNone/>')
    }
  })

  it('keeps the words of a caption around an automatic number', async () => {
    const number =
      '<hp:ctrl><hp:autoNum num="5" numType="PICTURE"><hp:autoNumFormat type="DIGIT" suffixChar="" supscript="0"/></hp:autoNum></hp:ctrl>'
    const { lines } = await convert(
      p(picture(caption('BOTTOM', t('그림 ') + number + t(' 조직도')))),
    )
    expect(lines).toHaveLength(2)
    expect(lines[1]).toMatch(/^그림 5? 조직도$/)
  })

  it('keeps the caption of an object that is not converted', async () => {
    const objects: Array<[string, string]> = [
      [picture(caption('BOTTOM'), 1, 'missing'), 'images'],
      [`<hp:equation>${caption('BOTTOM')}<hp:script>x^2</hp:script></hp:equation>`, 'equations'],
      [`<hp:ole>${caption('BOTTOM')}</hp:ole>`, 'ole-objects'],
      [`<hp:chart>${caption('BOTTOM')}</hp:chart>`, 'charts'],
      [`<hp:line>${caption('BOTTOM')}</hp:line>`, 'shapes'],
    ]
    for (const [xml, what] of objects) {
      const { lines, dropped } = await convert(p(xml))
      expect(lines.filter(Boolean), what).toEqual(['캡션 글'])
      expect(dropped, what).toMatchObject({ [what]: 1 })
    }
  })

  it('keeps the captions of text boxes and groups on their side', async () => {
    const box = (side: string) =>
      `<hp:rect><hp:pos treatAsChar="1"/>${caption(side)}<hp:drawText><hp:subList>${p(t('상자'))}</hp:subList></hp:drawText></hp:rect>`
    expect((await convert(p(box('TOP')))).lines).toEqual(['캡션 글', '상자'])
    expect((await convert(p(box('BOTTOM')))).lines).toEqual(['상자', '캡션 글'])
    // the box's text comes after the text of its host paragraph, and so does its caption
    const hosted = await convert(p(t('앞') + box('TOP')))
    expect(hosted.lines).toEqual(['앞', '캡션 글', '상자'])
    const group = (side: string) => `<hp:container>${caption(side)}${picture('')}</hp:container>`
    expect((await convert(p(group('TOP')))).lines).toEqual(['캡션 글', '[pic]'])
    expect((await convert(p(group('BOTTOM')))).lines).toEqual(['[pic]', '캡션 글'])
  })

  it('counts the caption of a picture inside a group', async () => {
    const { dropped } = await convert(
      p(`<hp:container>${picture(caption('BOTTOM'))}</hp:container>`),
    )
    expect(dropped).toEqual({ captions: 1 })
  })

  it('leaves table captions as they were', async () => {
    for (const [side, lines] of [
      ['TOP', ['캡션 글', '|셀|']],
      ['BOTTOM', ['|셀|', '캡션 글']],
      ['LEFT', ['|셀|', '캡션 글']],
    ] as const) {
      const result = await convert(p(table(caption(side))))
      expect(result.lines).toEqual(lines)
      expect(result.dropped).toEqual({})
    }
  })
})

describe('characters drawn as objects', () => {
  it('writes enclosed characters as the field Word uses for them', async () => {
    const { doc, runs, dropped } = await convert(
      p(t('제') + compose('SHAPE_CIRCLE', '12') + compose('SHAPE_CIRCLE', '12') + t('호')),
    )
    expect(doc.match(/w:fldCharType="begin"/g)).toHaveLength(2)
    expect(runs.map((run) => run.text)).toEqual(['제', '12', '12', '호'])
    expect(runs[1].eqLayout).toMatchObject({ kind: 'enclose', a: '○', b: '12' })
    expect(dropped).toEqual({})
  })

  it('keeps overlaid characters Word has no field for as text, and says so', async () => {
    const { lines, dropped } = await convert(
      p(t('가') + compose('CHAR', 'ㅁ&amp;') + compose('SHAPE_CIRCLE', '123') + t('나')),
    )
    expect(lines).toEqual(['가ㅁ&amp;123나'])
    expect(dropped).toEqual({ 'overlaid-characters': 2 })
  })

  it('writes annotated text as a phonetic guide', async () => {
    const { doc, runs, dropped } = await convert(
      `<hp:p paraPrIDRef="0"><hp:run charPrIDRef="1">${t('앞')}${dutmal('본말', '덧말')}${dutmal('본말', '덧말')}${t('뒤')}</hp:run></hp:p>`,
    )
    expect(runs.map((run) => [run.text, run.ruby?.rt])).toEqual([
      ['앞', undefined],
      ['본말', '덧말'],
      ['본말', '덧말'],
      ['뒤', undefined],
    ])
    // the base text keeps the run's own format, the guide is half its size
    expect(doc).toMatch(/<w:hps w:val="16"\/>/)
    expect(doc).toMatch(/<w:rubyBase><w:r><w:rPr>.*?<w:color w:val="0000FF"\/>/)
    expect(dropped).toEqual({})
    const below = await convert(p(dutmal('본말', '덧말', 'BOTTOM')))
    expect(below.runs[0]).toMatchObject({ text: '본말', ruby: { rt: '덧말' } })
    expect(below.dropped).toEqual({ 'annotations-moved': 1 })
  })

  it('puts the paragraph number in front of them', async () => {
    const numbered = 'paraPrIDRef="1"'
    const { lines } = await convert(
      p(dutmal('본말', '덧말') + t(' 글'), numbered) + p(compose('CHAR', '가나'), numbered),
    )
    expect(lines).toEqual(['1.\u2002본말 글', '2.\u2002가나'])
  })
})

describe('what is not converted is named', () => {
  it('reads the branch of a hp:switch inside a run', async () => {
    const chart = '<hp:case hp:required-namespace="x/ooxmlchart"><hp:chart/></hp:case>'
    const { lines, dropped } = await convert(
      p(t('앞') + `<hp:switch>${chart}<hp:default><hp:ole/></hp:default></hp:switch>` + t('뒤')) +
        p(`<hp:switch>${chart}</hp:switch>`),
    )
    expect(lines[0]).toBe('앞뒤')
    expect(dropped).toEqual({ 'ole-objects': 1, charts: 1 })
  })

  it('counts objects it has no counterpart for', async () => {
    const { dropped } = await convert(
      p(
        '<hp:checkBtn caption="동의"/><hp:edit><hp:text>이름</hp:text></hp:edit><hp:video/><hp:unknownObject/>',
      ),
    )
    expect(dropped).toEqual({ 'form-controls': 2, videos: 1, 'unsupported-objects': 1 })
  })

  it('counts master pages', async () => {
    const { dropped } = await convert(
      p('<hp:secPr><hp:masterPage idRef="masterpage0"/></hp:secPr>' + t('본문')),
    )
    expect(dropped).toEqual({ 'master-pages': 1 })
  })

  it('counts controls that hold text of their own, not the ones that hold none', async () => {
    const text = (name: string, attrs = '') =>
      `<hp:ctrl><hp:${name} ${attrs}><hp:subList>${p(t('글'))}</hp:subList></hp:${name}></hp:ctrl>`
    const { dropped } = await convert(
      p(
        text('hiddenComment') +
          text('fieldBegin', 'type="MEMO"') +
          '<hp:ctrl><hp:fieldBegin type="HYPERLINK"/></hp:ctrl><hp:ctrl><hp:bookmark name="b"/></hp:ctrl><hp:ctrl><hp:colPr/></hp:ctrl>' +
          t('본문'),
      ),
    )
    expect(dropped).toEqual({ 'hidden-comments': 1, memos: 1 })
  })

  it('counts a header whose text the single Word header does not carry', async () => {
    const header = (type: string, text: string) =>
      `<hp:ctrl><hp:header applyPageType="${type}"><hp:subList>${p(t(text))}</hp:subList></hp:header></hp:ctrl>`
    const other = await convert(
      p(header('ODD', '홀수') + header('BOTH', '공고') + header('BOTH', '붙임') + t('본문')),
    )
    expect(other.dropped).toEqual({ 'other-headers': 2 })
    // the same header repeated by a later section is not lost
    const same = await convert(p(header('BOTH', '공고') + header('BOTH', '공고') + t('본문')))
    expect(same.dropped).toEqual({})
  })

  it('preserves text inside CDATA sections without counting inline-markers drops', async () => {
    const { doc, lines, dropped, runs } = await convert(
      p(t('before <![CDATA[<data>& value]]> after')) +
        p(dutmal('<![CDATA[main]]>', '<![CDATA[sub]]>')),
    )
    expect(lines).toEqual(['before &lt;data&gt;&amp; value after', 'main'])
    expect(runs.map((run) => run.text)).toContain('before <data>& value after')
    expect(doc).toContain('<w:rt>')
    expect(doc).toContain('>sub<')
    expect(dropped).toEqual({})
  })
})
