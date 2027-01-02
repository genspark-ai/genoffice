import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  commitSaved,
  createBlankPptx,
  groupElements,
  openPptx,
  patchSlideXml,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type Paragraph,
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

  const GAP = '<a:p><a:endParaRPr lang="en-US" sz="600" dirty="0"/></a:p>'
  const TABS =
    '<a:p><a:pPr fontAlgn="base"><a:buClrTx/><a:tabLst/></a:pPr><a:r><a:t>c</a:t></a:r></a:p>'
  const boxParagraphs = () =>
    paragraphSlices(opened.deck.slides[0]!.elements[0]!.anchor.originalXml)
  const reopen = async () => void (opened = await openPptx(await savePptx(opened)))

  it('leaves the paragraphs beside the edited one as they are', async () => {
    await fromXml(`${GAP}<a:p><a:r><a:t>on Monday</a:t></a:r></a:p>${TABS}`)
    const op = { op: 'findReplace', find: 'Monday', replace: 'Friday' }
    expect(runTxn(opened, { ops: [op] }).applied).toBe(true)
    await reopen()
    expect(boxParagraphs()).toEqual([GAP, '<a:p><a:r><a:t>on Friday</a:t></a:r></a:p>', TABS])
  })

  it('does not give new text the look of a run or paragraph deleted before the save', async () => {
    const bold = '<a:r><a:rPr b="1" sz="4000"/><a:t>BOLD</a:t></a:r>'
    await fromXml(`<a:p><a:r><a:t>a </a:t></a:r>${bold}</a:p>${GAP}<a:p>${bold}</a:p>`)
    const first = { srcPara: 0, runs: [{ text: 'a ', srcRun: 0 }] }
    expect(setText([first, para('', 1)]).applied).toBe(true)
    const more = { ...first, runs: [...first.runs, { text: 'new' }] }
    expect(setText([more, para('', 1), { runs: [{ text: 'last' }] }]).applied).toBe(true)
    const inSession = textElement().text!.paragraphs
    await reopen()
    const look = (p: Paragraph) => p.runs.map((r) => [r.text, !!r.bold, r.fontSize])
    const read = (opened.deck.slides[0]!.elements[0] as TextElement).text!.paragraphs
    expect(read.map(look)).toEqual(inSession.map(look))
    expect(read[0]!.runs.map((r) => !!r.bold)).toEqual([false, false])
  })

  it('keeps the effects of a word when a run added beside it is taken out again', async () => {
    const word = `${RICH.slice(0, RICH.indexOf('</a:r>'))}</a:r></a:p>`
    await fromXml(GAP + word)
    const runs = [{ text: 'a', srcRun: 0 }]
    expect(setText([para('', 0), { srcPara: 1, runs: [...runs, { text: '!' }] }]).applied).toBe(
      true,
    )
    expect(setText([para('', 0), { srcPara: 1, runs }]).applied).toBe(true)
    await reopen()
    expect(boxParagraphs()).toEqual([GAP, word])
  })

  const PAGE =
    '<a:fld id="{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}" type="slidenum"><a:pPr algn="r"/>' +
    '<a:t>7</a:t></a:fld>'

  it('saves a new level and a new bullet in a group, beside a blank line and a field', async () => {
    await fromXml(`<a:p><a:r><a:t>a</a:t></a:r>${PAGE}</a:p>${GAP}`)
    const slide = opened.deck.slides[0]!
    const other = addElement(slide, { kind: 'textbox', offset: { x: 0, y: 0, cx: 9525, cy: 9525 } })
    groupElements(opened, 0, [textId, other.id])
    const box = () => {
      const group = opened.deck.slides[0]!.elements[0] as GroupElement
      return { group: group.id, el: group.children[0] as TextElement }
    }
    const first = {
      srcPara: 0,
      runs: [
        { text: 'a', srcRun: 0 },
        { text: '7', srcRun: 1, field: 'slidenum' },
      ],
    }
    for (const format of [{ bullet: 'char' }, { level: 2 }]) {
      await reopen()
      const { group, el } = box()
      const paragraphs = [{ ...first, ...format }, para('', 1)]
      const op = { op: 'setText', target: { slide: 0, el: el.id }, group, paragraphs }
      expect(runTxn(opened, { ops: [op] }).applied).toBe(true)
    }
    await reopen()
    const [edited, gap] = box().el.text!.paragraphs
    expect(edited).toMatchObject({ level: 2, bullet: { type: 'char' } })
    expect(gap!.runs[0]!.fontSize).toBe(6)
  })

  /** What a person sees of the paragraphs, a break aside: that has no look of its own */
  const seen = () =>
    (opened.deck.slides[0]!.elements[0] as TextElement).text!.paragraphs.map((p) => ({
      level: p.level ?? 0,
      size: p.runs[0]?.text === '\n' ? undefined : p.runs[0]?.fontSize,
      text: p.runs.map((r) => (r.rawXml ? 'equation ' : (r.field ?? '')) + r.text).join(''),
    }))

  const BIG = '<a:p><a:r><a:rPr sz="3200"/><a:t>c</a:t></a:r><a:endParaRPr sz="4000"/></a:p>'
  const NO_TEXT = '<a:p><a:r><a:rPr lang="en-US" sz="1200"/></a:r></a:p>'
  const PYTHON = '<a:p/>'
  const typed = (text: string, more = {}) => [{ text, ...more }]
  it.each([
    ['an equation on a blank line', GAP, { runs: typed('x^2', { equation: 'x^2' }) }],
    ['a slide number on a blank line', GAP, { runs: typed('7', { field: 'slidenum' }) }],
    ['a line break on a blank line', GAP, { runs: typed('\n') }],
    ['two lines on a blank line', GAP, { runs: typed('one\ntwo') }],
    ['two lines in a run', BIG, { runs: typed('one\ntwo', { srcRun: 0 }) }],
    ['a line that is cleared', BIG, { runs: typed('', { srcRun: 0 }) }],
    ['words in a run without any', NO_TEXT, { runs: typed('Hi', { srcRun: 0 }) }],
    ['a blank line python-pptx wrote', PYTHON, { runs: typed('Hi') }],
    ['a level on that one', PYTHON, { level: 2, runs: [] }],
    ['a level in a list', TABS, { level: 1, runs: typed('c', { srcRun: 0 }) }],
  ])('saves what it shows, and the lines around it as they were: %s', async (_, line, change) => {
    await fromXml(TABS + PYTHON + line + GAP)
    const [first, python, , last] = textElement().text!.paragraphs.map((p, srcPara) => ({
      srcPara,
      runs: p.runs.map((r, srcRun) => ({ text: r.text, srcRun })),
    }))
    expect(setText([first, python, { srcPara: 2, ...change }, last]).applied).toBe(true)
    const shown = seen()
    await reopen()
    const xml = opened.deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml).toContain(`${TABS}${PYTHON}<a:p>`)
    expect(xml).toContain(`</a:p>${GAP}`)
    expect(seen()).toEqual(shown)
    expect(xml).not.toMatch(/<a:t>[^<]*\n/)
  })

  it('keeps the look of a run that gets more lines, later loses them, or its text', async () => {
    const pPr = '<a:pPr fontAlgn="base"><a:tabLst/></a:pPr>'
    const look = '<a:gradFill/><a:effectLst><a:reflection/></a:effectLst>'
    const rPr = `<a:rPr sz="3200">${look}</a:rPr>`
    const run = (text: string) => `<a:r>${rPr}<a:t>${text}</a:t></a:r>`
    const end = '<a:endParaRPr sz="4000"/>'
    await fromXml(`<a:p>${pPr}${run('word')}${end}</a:p>`)
    const findReplace = async (find: string, replace: string) => {
      expect(runTxn(opened, { ops: [{ op: 'findReplace', find, replace }] }).applied).toBe(true)
      await savePptx(opened)
      // from here on the file has more pieces than the model
      commitSaved(opened)
      return paragraphSlices(textElement().anchor.originalXml)
    }
    const br = `<a:br>${rPr}</a:br>`
    expect(await findReplace('word', 'x\n\ny')).toEqual([
      `<a:p>${pPr}${run('x')}${br}${br}${run('y')}${end}</a:p>`,
    ])
    expect(await findReplace('y', 'z\nz')).toEqual([
      `<a:p>${pPr}${run('x')}${br}${br}${run('z')}${br}${run('z')}${end}</a:p>`,
    ])
    expect(await findReplace('x\n\nz\nz', '')).toEqual([
      `<a:p>${pPr}${run('')}<a:endParaRPr sz="3200">${look}</a:endParaRPr></a:p>`,
    ])
    const font = { op: 'setFont', target: { slide: 0, el: textId }, font: { fontSizePt: 20 } }
    expect(runTxn(opened, { ops: [font] }).applied).toBe(true)
    await reopen()
    expect(seen()[0]!.size).toBe(20)
  })

  it('goes by the words, not the place, when the slide changed while the editor was open', async () => {
    await fromXml(GAP + TABS + TABS.replace('>c<', '>d<'))
    const sent = [para('', 0), para('c', 1), para('d', 2)].map((p) => ({ ...p, untouched: true }))
    expect(setText([para('', 0), para('new', 1), para('c', 1), para('d', 2)]).applied).toBe(true)
    expect(setText(sent).applied).toBe(true)
    const text = textElement().text!.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))
    expect(text).toEqual(['', 'c', 'd'])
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
