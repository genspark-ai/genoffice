import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { parseDocx, type HfParagraph } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { hfCellParaBox, hfCellSegStyle, makeGapHfEl } from '../src/renderer/editor/hf-dom'
import { hfDocJson, hfValueFromDoc } from '../src/renderer/editor/hf-editor'

// genoffice#3184: a right-to-left header that is not a tab-laid line
const ARABIC = 'تقرير سنوي'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const BIDI = '<w:pPr><w:bidi/></w:pPr>'
const styles = (normalPPr = '', defaults = '') =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}>${defaults}` +
  `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${normalPPr}</w:style>` +
  '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:tabs><w:tab w:val="center" w:pos="4153"/><w:tab w:val="right" w:pos="8306"/></w:tabs></w:pPr></w:style>' +
  '</w:styles>'
const run = (text: string) =>
  `<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const TAB = '<w:r><w:tab/></w:r>'
const p = (pPr: string, body = run(ARABIC)) =>
  `<w:p><w:pPr><w:pStyle w:val="Header"/>${pPr}</w:pPr>${body}</w:p>`
const cell = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`
const table = (cells: string[], tblPr = '') =>
  `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
  `<w:tblGrid>${cells.map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid>` +
  `<w:tr>${cells.map(cell).join('')}</w:tr></w:tbl><w:p/>`
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const PICTURE =
  '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="5" name="Logo"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
const textbox = (inner: string) =>
  '<w:p><w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1" relativeHeight="2" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2743200" cy="457200"/><wp:wrapNone/><wp:docPr id="9" name="Box"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  `<wps:wsp><wps:spPr/><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'

async function header(headerXml: string, stylesXml = styles()) {
  const parsed = await parseDocx(
    await buildDocx({
      bodyXml: '<w:p/>',
      headerXml,
      stylesXml,
      withImage: true,
      headerRelsXml: `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`,
    }),
  )
  const paras = parsed.headerParas ?? []
  const images = parsed.headerImages ?? []
  const el = makeGapHfEl({
    kind: 'header',
    value: { text: '', paras } as never,
    images,
    pageNo: 1,
    pageTotal: 1,
  })
  return { paras, images, el }
}

const lineOf = async (headerXml: string, stylesXml?: string) =>
  (await header(headerXml, stylesXml)).el.querySelector<HTMLElement>('.page-hf-para')!

describe('right-to-left header in a layout table', () => {
  const cellParas = (el: HTMLElement) => [...el.querySelectorAll<HTMLElement>('.page-hf-cell-para')]

  it('reads a cell paragraph right-to-left, by its own w:bidi or its style chain', async () => {
    const own = await header(table([p('<w:bidi/>'), p('')], '<w:bidiVisual/>'))
    expect(own.paras[0].cells![0].paraProps![0]).toMatchObject({ bidi: true })
    expect(own.paras[0].cells![1].paraProps![0]).not.toHaveProperty('bidi')
    const [rtl, ltr] = cellParas(own.el)
    expect(rtl.style.direction).toBe('rtl')
    expect(rtl.style.textAlign).toBe('')
    expect(ltr.style.direction).toBe('ltr')

    const inherited = await header(table([p('')]), styles(BIDI))
    expect(cellParas(inherited.el)[0].style.direction).toBe('rtl')
  })

  it('leaves a paragraph without w:jc on its start side', () => {
    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    expect(/\.page-hf-row \{[^}]*text-align: start;/.test(css)).toBe(true)
  })

  it('takes w:jc as the logical side', async () => {
    const { el } = await header(
      table([
        p('<w:bidi/><w:jc w:val="left"/>'),
        p('<w:bidi/><w:jc w:val="right"/>'),
        p('<w:bidi/><w:jc w:val="center"/>'),
      ]),
    )
    expect(cellParas(el).map((para) => para.style.textAlign)).toEqual(['right', 'left', 'center'])
  })

  it('indents from the right edge and measures tab stops from it', async () => {
    const ind = '<w:ind w:left="720"/>'
    const tabs = '<w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>'
    const body = run(ARABIC) + TAB + run('7')
    const { el } = await header(
      table([p(`<w:bidi/>${ind}`), p(ind), p(`<w:bidi/>${tabs}`, body), p(tabs, body)]),
    )
    const [rtl, ltr, rtlTabbed, ltrTabbed] = cellParas(el)
    expect(rtl.style.paddingRight).toBe('48px')
    expect(rtl.style.paddingLeft).toBe('')
    expect(ltr.style.paddingLeft).toBe('48px')
    expect(rtlTabbed.classList.contains('page-hf-tabbed-rtl')).toBe(true)
    expect(rtlTabbed.style.textAlign).toBe('right')
    expect(rtlTabbed.querySelector<HTMLElement>('.page-hf-tabseg')!.style.right).toBe('133.3px')
    expect(ltrTabbed.className).toBe('page-hf-cell-para page-hf-tabbed')
    expect(ltrTabbed.style.textAlign).toBe('left')
    expect(ltrTabbed.querySelector<HTMLElement>('.page-hf-tabseg')!.style.left).toBe('133.3px')
  })

  it('does not lay out a right-to-left cell line by a tab with nothing after it', async () => {
    const { el } = await header(
      table([p('<w:bidi/>', run(ARABIC) + TAB), p('', run('Title') + TAB)]),
    )
    const [rtl, ltr] = cellParas(el)
    expect(rtl.classList.contains('page-hf-tabbed')).toBe(false)
    expect(ltr.classList.contains('page-hf-tabbed')).toBe(true)
  })

  it('keeps a left-to-right cell on its left offsets', () => {
    const seg = { left: { px: 40 }, anchor: 'left', runs: [] } as never
    expect(hfCellSegStyle(seg)).toEqual({ left: '40.0px', maxWidth: 'calc(100% - 40.0px)' })
    expect(hfCellParaBox({ indentLeft: 720 }).style.paddingLeft).toBe('48.0px')
  })

  it('opens the cell paragraph right-to-left in the editor and saves it untouched', async () => {
    const { paras } = await header(table([p('<w:bidi/>')]))
    const value = { text: '', paras }
    const doc = hfDocJson(value)
    expect(doc.content![0].content![0].content![0].attrs).toMatchObject({ bidi: true })
    const back = hfValueFromDoc(doc, value).paras as HfParagraph[]
    expect(back[0].cells![0].rewrite).toBeUndefined()
    expect(back[0].cells![0].rewriteFormat).toBeUndefined()
  })
})

describe('right-to-left header in a text box', () => {
  const boxPara = async (inner: string, stylesXml?: string) =>
    (await header(textbox(inner), stylesXml)).paras.find((para) => para.boxAnchored)!

  it('takes the direction from the style chain', async () => {
    expect(await boxPara(p(''), styles(BIDI))).toMatchObject({ bidi: true })
    const jcRight = await boxPara(p('<w:jc w:val="right"/>'), styles(BIDI))
    expect(jcRight).toMatchObject({ bidi: true, align: 'left' })
    expect(await boxPara(p('<w:bidi/><w:jc w:val="left"/>'))).toMatchObject({
      bidi: true,
      align: 'right',
    })
  })

  it('leaves a left-to-right paragraph as the file has it', async () => {
    const ltr = await boxPara(p('<w:jc w:val="right"/>'))
    expect(ltr.align).toBe('right')
    expect(ltr).not.toHaveProperty('bidi')
  })
})

describe('picture alone in a right-to-left header paragraph', () => {
  const alignOf = async (pPr: string, stylesXml?: string) =>
    (await header(p(pPr, PICTURE), stylesXml)).images[0].align

  it('sits on the right unless w:jc moves it', async () => {
    expect(await alignOf('<w:bidi/>')).toBe('right')
    expect(await alignOf('', styles(BIDI))).toBe('right')
    expect(await alignOf('<w:bidi/><w:jc w:val="start"/>')).toBe('right')
    expect(await alignOf('<w:bidi/><w:jc w:val="right"/>')).toBe('left')
    expect(await alignOf('<w:bidi/><w:jc w:val="center"/>')).toBe('center')
    const { el } = await header(p('<w:bidi/>', PICTURE))
    expect(el.querySelector<HTMLElement>('.page-hf-images')!.style.justifyContent).toBe('flex-end')
  })

  it('keeps a left-to-right picture where it was', async () => {
    expect(await alignOf('')).toBeUndefined()
    expect(await alignOf('<w:jc w:val="right"/>')).toBe('right')
    expect(await alignOf('<w:jc w:val="end"/>')).toBeUndefined()
  })
})

describe('stacked right-to-left header paragraph', () => {
  it('reads right-to-left from its start side without w:jc', async () => {
    const docDefaults =
      '<w:docDefaults><w:pPrDefault><w:pPr><w:bidi/></w:pPr></w:pPrDefault></w:docDefaults>'
    for (const [pPr, stylesXml] of [
      ['<w:bidi/>', styles()],
      ['', styles(BIDI)],
      ['', styles('', docDefaults)],
    ]) {
      const line = await lineOf(p(pPr), stylesXml)
      expect(line.style.direction).toBe('rtl')
      expect(line.style.textAlign).toBe('')
      expect(line.classList.contains('page-hf-tabbed')).toBe(false)
    }
  })

  it('takes w:jc as the logical side', async () => {
    const sideOf = async (pPr: string, stylesXml?: string) =>
      (await lineOf(p(pPr), stylesXml)).style.textAlign
    expect(await sideOf('<w:bidi/><w:jc w:val="left"/>')).toBe('right')
    expect(await sideOf('<w:bidi/><w:jc w:val="start"/>')).toBe('right')
    expect(await sideOf('<w:bidi/><w:jc w:val="right"/>')).toBe('left')
    expect(await sideOf('<w:bidi/><w:jc w:val="end"/>')).toBe('left')
    expect(await sideOf('<w:bidi/><w:jc w:val="center"/>')).toBe('center')
    expect(await sideOf('<w:bidi/><w:jc w:val="both"/>')).toBe('justify')
    expect(await sideOf('<w:jc w:val="left"/>', styles(BIDI))).toBe('right')
  })

  it('swaps the indent sides', async () => {
    const line = await lineOf(p('<w:bidi/><w:ind w:left="720" w:right="1440"/>'))
    expect(line.style.marginInlineStart).toBe('48px')
    expect(line.style.marginInlineEnd).toBe('96px')
  })

  it('draws no tab layout for a tab with nothing after it', async () => {
    const line = await lineOf(p('<w:bidi/>', run(ARABIC) + TAB))
    expect(line.classList.contains('page-hf-tabbed')).toBe(false)
    expect(line.style.direction).toBe('rtl')
  })

  it('keeps right-to-left runs of a left-to-right paragraph where w:jc puts them', async () => {
    const line = await lineOf(p('<w:jc w:val="right"/>'))
    expect(line.style.direction).toBe('ltr')
    expect(line.style.textAlign).toBe('right')
  })

  it('keeps a frame on its own side', async () => {
    const frame =
      '<w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/>'
    const line = await lineOf(p(`${frame}<w:bidi/>`) + p('<w:bidi/>'))
    expect(line.classList.contains('page-hf-frame')).toBe(true)
    expect(line.style.textAlign).toBe('right')
  })
})
