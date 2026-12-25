import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  createBlankPptx,
  groupElements,
  openPptx,
  patchSlideXml,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

let opened: OpenedPptx
let textId: string

async function openWith(paragraphs: Array<Array<{ text: string; bold?: boolean }>>): Promise<void> {
  opened = await openPptx(await createBlankPptx())
  const el = addElement(opened.deck.slides[0]!, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
    paragraphs: paragraphs.map((runs) => ({ runs: runs.map((run) => ({ ...run })) })),
  })
  textId = el.id
}

function textElement(): TextElement {
  const el = opened.deck.slides[0]!.elements.find((item) => item.id === textId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) throw new Error('missing text element')
  return el
}

function paragraphSlices(xml: string): string[] {
  return xml.match(/<a:p>[\s\S]*?<\/a:p>/g) ?? []
}

function runSlices(paragraphXml: string): string[] {
  return paragraphXml.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? []
}

const setText = (paragraphs: unknown[]) =>
  runTxn(opened, {
    ops: [{ op: 'setText', target: { slide: 0, el: textId }, paragraphs }],
  })

describe('setText paragraph/run reshaping', () => {
  it('writes 2 two-run paragraphs into a 4-one-run-paragraph box as 2 paragraphs', async () => {
    await openWith([
      [{ text: 'alpha' }],
      [{ text: 'beta' }],
      [{ text: 'gamma' }],
      [{ text: 'delta' }],
    ])
    const result = setText([
      { runs: [{ text: 'Label: ', bold: true }, { text: 'one' }] },
      { runs: [{ text: 'Note: ', bold: true }, { text: 'two' }] },
    ])
    expect(result.applied).toBe(true)
    const xml = patchSlideXml(opened.deck.slides[0]!)
    const paragraphs = paragraphSlices(xml)
    expect(paragraphs).toHaveLength(2)
    for (const paragraph of paragraphs) expect(runSlices(paragraph)).toHaveLength(2)
    expect(paragraphs[0]).toContain('<a:t>Label: </a:t>')
    expect(paragraphs[0]).toContain('<a:t>one</a:t>')
    expect(paragraphs[1]).toContain('<a:t>Note: </a:t>')
    expect(paragraphs[1]).toContain('<a:t>two</a:t>')
    const firstRuns = runSlices(paragraphs[0]!)
    expect(firstRuns[0]).toContain('b="1"')
    expect(firstRuns[1]).not.toContain('b="1"')
    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements.find(
      (item) => item.type === 'text' || item.type === 'shape',
    ) as TextElement
    expect(saved.text!.paragraphs).toHaveLength(2)
    expect(saved.text!.paragraphs.map((paragraph) => paragraph.runs.length)).toEqual([2, 2])
    expect(saved.text!.paragraphs[0]!.runs[0]!.bold).toBe(true)
    expect(saved.text!.paragraphs[0]!.runs[1]!.bold ?? false).toBe(false)
  })

  it('keeps the moved run formatting when paragraphs are reordered', async () => {
    await openWith([[{ text: 'X:', bold: true }], [{ text: 'y' }], [{ text: 'z' }]])
    const result = setText([
      { srcPara: 2, runs: [{ text: 'z', srcRun: 0 }] },
      { srcPara: 1, runs: [{ text: 'y', srcRun: 0 }] },
      { srcPara: 0, runs: [{ text: 'X:', srcRun: 0, bold: true }] },
    ])
    expect(result.applied).toBe(true)
    expect(textElement().textMoved).toBe(true)
    const xml = patchSlideXml(opened.deck.slides[0]!)
    const paragraphs = paragraphSlices(xml)
    expect(paragraphs).toHaveLength(3)
    expect(paragraphs[0]).toContain('<a:t>z</a:t>')
    expect(paragraphs[0]).not.toContain('b="1"')
    expect(paragraphs[1]).toContain('<a:t>y</a:t>')
    expect(paragraphs[1]).not.toContain('b="1"')
    expect(paragraphs[2]).toContain('<a:t>X:</a:t>')
    expect(paragraphs[2]).toContain('b="1"')
    const paragraphsModel = textElement().text!.paragraphs
    expect(paragraphsModel.map((paragraph) => paragraph.runs.map((run) => run.text))).toEqual([
      ['z'],
      ['y'],
      ['X:'],
    ])
    expect(paragraphsModel.map((paragraph) => paragraph.runs[0]!.bold ?? false)).toEqual([
      false,
      false,
      true,
    ])
    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements.find(
      (item) => item.type === 'text' || item.type === 'shape',
    ) as TextElement
    expect(saved.text!.paragraphs.map((paragraph) => paragraph.runs[0]!.text)).toEqual([
      'z',
      'y',
      'X:',
    ])
    expect(saved.text!.paragraphs.map((paragraph) => paragraph.runs[0]!.bold ?? false)).toEqual([
      false,
      false,
      true,
    ])
  })
})

describe('setText alignment', () => {
  /** A saved and reopened box, so the text is read from the file */
  async function reopenedWith(paragraphs: Array<Array<{ text: string; bold?: boolean }>>) {
    await openWith(paragraphs)
    opened = await openPptx(await savePptx(opened))
    textId = opened.deck.slides[0]!.elements[0]!.id
  }
  const savedParagraphs = async () => {
    const el = (await openPptx(await savePptx(opened))).deck.slides[0]!.elements[0] as TextElement
    return el.text!.paragraphs.map((p) => ({ align: p.align, level: p.level ?? 0 }))
  }
  const para = (text: string, srcPara: number, more: object = {}) => ({
    runs: [{ text, srcRun: 0 }],
    srcPara,
    ...more,
  })
  /** A box whose only paragraph is this XML, read from the file */
  async function fromXml(paragraph: string) {
    await openWith([[{ text: 'x' }]])
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    zip.file('ppt/slides/slide1.xml', xml.replace(/<a:p>[\s\S]*<\/a:p>/, paragraph))
    opened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    textId = opened.deck.slides[0]!.elements[0]!.id
    return () => paragraphSlices(patchSlideXml(opened.deck.slides[0]!))[0]!
  }
  const RICH =
    '<a:p><a:pPr marL="285750" indent="-285750"><a:buClr><a:srgbClr val="FF0000"/></a:buClr>' +
    '<a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" sz="2400"><a:gradFill><a:gsLst>' +
    '<a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/>' +
    '</a:gs></a:gsLst><a:lin ang="0"/></a:gradFill><a:effectLst><a:outerShdw blurRad="38100" ' +
    'dist="38100" dir="2700000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:rPr>' +
    '<a:t>a</a:t></a:r><a:br><a:rPr lang="en-US" sz="6000"/></a:br><a:r><a:rPr lang="en-US"/>' +
    '<a:t>b</a:t></a:r><a:endParaRPr lang="en-US" sz="4000"/></a:p>'
  it('changes only algn when a formatted paragraph is aligned', async () => {
    const xml = await fromXml(RICH)
    const runs = ['a', '\n', 'b'].map((text, srcRun) => ({ text, srcRun }))
    setText([{ srcPara: 0, align: 'right', runs }])
    expect(xml()).toBe(RICH.replace('<a:pPr ', '<a:pPr algn="r" '))
  })

  it('keeps a text effect applied after an alignment', async () => {
    await reopenedWith([[{ text: 'a' }]])
    setText([para('a', 0, { align: 'right' })])
    const shadow = { color: '#000000', blur: 38100, dist: 38100, dir: 2700000 }
    runTxn(opened, { ops: [{ op: 'setFont', target: { slide: 0, el: textId }, font: { shadow } }] })
    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.deck.slides[0]!.elements[0]!.anchor.originalXml).toContain('<a:outerShdw')
  })

  const R = '<a:r><a:rPr lang="en-US"/><a:t>a</a:t></a:r></a:p>'
  // each case: the paragraph, and the piece that changes (its algn value, or algn added after a:pPr)
  it.each([
    [`<a:p><a:pPr algn='ctr'/>${R}`, "algn='ctr'"],
    [`<a:p>\n  <a:pPr marL="9" algn="ctr"><a:buChar char="•"/></a:pPr>${R}`, 'algn="ctr"'],
    [`<a:p><a:pPr algn = "ctr"/>${R}`, 'algn = "ctr"'],
    [`<a:p><!-- c --><a:pPr algn="ctr"/>${R}`, 'algn="ctr"'],
    [`<a:p><a:pPr><a:tabLst><a:tab pos="0" algn="ctr"/></a:tabLst></a:pPr>${R}`, 'pPr'],
    [`<a:p><a:pPr foo="x>y" algn="ctr"/>${R}`, 'algn="ctr"'],
    [`<a:p><a:pPr foo=" algn='q'"\talgn="ctr"/>${R}`, 'algn="ctr"'],
    [`<a:p><a:pPr />${R}`, 'pPr'],
    // a pPr the patch cannot place is left as it is
    [`<a:p><?x?><a:pPr algn="ctr"/>${R}`, ''],
  ])('sets algn alone in %s', async (input, from) => {
    const xml = await fromXml(input)
    setText([para('a', 0, { align: 'right' })])
    const to = from === 'pPr' ? 'pPr algn="r"' : from.replace(/(["'])ctr\1/, '"r"')
    expect(xml()).toBe(from ? input.replace(from, to) : input)
  })

  it('leaves the bytes alone without an alignment change, dist included', async () => {
    const DIST = '<a:p><a:pPr algn="dist"/><a:r><a:rPr lang="en-US"/><a:t>a</a:t></a:r></a:p>'
    const xml = await fromXml(DIST)
    setText([para('b', 0)])
    expect(xml()).toBe(DIST.replace('>a<', '>b<'))
  })

  it('writes an alignment changed in the editor, on that paragraph only', async () => {
    await reopenedWith([[{ text: 'alpha' }], [{ text: 'beta' }]])
    setText([para('alpha', 0), para('beta', 1, { align: 'right' })])
    expect(await savedParagraphs()).toEqual([
      { align: undefined, level: 0 },
      { align: 'right', level: 0 },
    ])
  })

  it.each([1, 2])('keeps a Tab indent made with an alignment in %i edits', async (edits) => {
    await reopenedWith([[{ text: 'a' }], [{ text: 'b' }]])
    if (edits === 2) setText([para('a', 0, { align: 'right' }), para('b', 1)])
    setText([para('a', 0, { align: 'right' }), para('b', 1, { level: 1 })])
    expect(await savedParagraphs()).toEqual([
      { align: 'right', level: 0 },
      { align: undefined, level: 1 },
    ])
  })

  it('saves Align Left on a centred shape inside a group', async () => {
    opened = await openPptx(await createBlankPptx())
    const shape = (x: number) =>
      addElement(opened.deck.slides[0]!, {
        kind: 'rect',
        offset: { x, y: 0, cx: 1000000, cy: 1000000 },
        bodyPr: { anchor: 'ctr' },
        paragraphs: [{ runs: [{ text: 'x' }], align: 'center' }],
      }).id
    groupElements(opened, 0, [shape(0), shape(2000000)])
    opened = await openPptx(await savePptx(opened))
    const grp = opened.deck.slides[0]!.elements[0] as GroupElement
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: grp.children[0]!.id },
          group: grp.id,
          paragraphs: [{ runs: [{ text: 'x', srcRun: 0 }], srcPara: 0, align: 'left' }],
        },
      ],
    })
    expect(r.applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const children = (reopened.deck.slides[0]!.elements[0] as GroupElement).children
    expect(children.map((c) => (c as TextElement).text?.paragraphs[0]?.align)).toEqual([
      'left',
      'center',
    ])
  })
})
