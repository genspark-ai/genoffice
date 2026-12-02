import { describe, it, expect, beforeEach } from 'vitest'
import {
  addElement,
  createBlankPptx,
  getSlideAnimations,
  openPptx,
  savePptx,
  type OpenedPptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { equationLatex, equationRun, listSlideAnimations, runTxn } from '@genoffice/pptx-ops'

let opened: OpenedPptx
let titleId: string
let cardId: string

beforeEach(async () => {
  opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  titleId = addElement(slide, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 914400, cy: 457200 },
    paragraphs: [{ runs: [{ text: 'Title' }] }],
  }).id
  cardId = addElement(slide, {
    kind: 'roundRect',
    offset: { x: 0, y: 500000, cx: 914400, cy: 457200 },
    fillColor: '#FFFFFF',
  }).id
})

const slide0 = () => opened.deck.slides[0]!
const timingXml = () => /<p:timing>[\s\S]*<\/p:timing>/.exec(slide0().bodySuffix)?.[0] ?? ''

describe('addAnimation / removeAnimation / reorderAnimation', () => {
  it('appends effects with defaults, directions and aliases, then reads them back by element', () => {
    const r = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'fade' },
        {
          op: 'addAnimation',
          target: { slide: 0, el: cardId },
          effect: 'fly',
          direction: 'left',
          trigger: 'afterPrevious',
          duration: 700,
          delay: 100,
        },
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'flyOut', kind: 'exit' },
      ],
    })
    expect(r.applied).toBe(true)
    const list = listSlideAnimations(slide0())
    expect(list.map((a) => [a.seq, a.effect, a.trigger, a.durationMs, a.delayMs])).toEqual([
      [0, 'fade', 'onClick', 500, 0],
      [1, 'flyIn', 'afterPrev', 700, 100],
      [2, 'flyOut', 'onClick', 500, 0],
    ])
    expect(list[1]!.direction).toBe('left')
    expect(list[1]!.kind).toBe('entrance')
    expect(list[2]!.kind).toBe('exit')
    expect(list[1]!.el).toBeTruthy()
    // left fly-in: presetSubtype 8 and the x keyframe starts off the left edge
    expect(timingXml()).toContain('presetID="2" presetClass="entr" presetSubtype="8"')
    expect(timingXml()).toContain('0-#ppt_w/2')
  })

  it('rejects a kind that does not match the effect, bad directions and unknown effects with guidance', () => {
    const kind = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'fade', kind: 'exit' },
      ],
    })
    expect(kind.applied).toBe(false)
    expect(kind.failures![0]!.error).toContain('fadeOut')
    const dir = runTxn(opened, {
      ops: [
        {
          op: 'addAnimation',
          target: { slide: 0, el: titleId },
          effect: 'fade',
          direction: 'left',
        },
      ],
    })
    expect(dir.failures![0]!.error).toContain('only applies to')
    const unknown = runTxn(opened, {
      ops: [{ op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'sparkle' }],
    })
    expect(unknown.failures![0]!.error).toContain('flyIn')
  })

  it('inserts after a position, removes by seq or element, reorders, all in one batch', () => {
    const r = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'appear' },
        { op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'zoom' },
        { op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'spin', after: 0 },
        { op: 'reorderAnimation', target: { slide: 0 }, seq: 2, to: 0 },
        { op: 'removeAnimation', target: { slide: 0 }, seq: 1 },
      ],
    })
    expect(r.applied).toBe(true)
    expect(listSlideAnimations(slide0()).map((a) => a.effect)).toEqual(['zoom', 'spin'])
    const byEl = runTxn(opened, {
      ops: [{ op: 'removeAnimation', target: { slide: 0, el: cardId } }],
    })
    expect(byEl.applied).toBe(true)
    expect(byEl.records![0]!.after).toEqual({ removed: 2, count: 0 })
    expect(getSlideAnimations(slide0())).toEqual([])
  })

  it('seq out of range fails with the timeline range and applies nothing (atomic)', () => {
    runTxn(opened, {
      ops: [{ op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'fade' }],
    })
    const r = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'fade' },
        { op: 'removeAnimation', target: { slide: 0 }, seq: 5 },
      ],
    })
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toContain('0-1')
    expect(getSlideAnimations(slide0())).toHaveLength(1)
  })

  it("PowerPoint's presets are effects like the others: saved as PowerPoint writes them and read back by name", async () => {
    const r = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'wheel' },
        {
          op: 'addAnimation',
          target: { slide: 0, el: cardId },
          effect: 'Darken',
          kind: 'emphasis',
        },
        {
          op: 'addAnimation',
          target: { slide: 0, el: cardId },
          effect: 'spiralOut',
          duration: 3000,
        },
        // the loose names an agent may send still mean what they meant
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'float' },
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'split' },
      ],
    })
    expect(r.applied).toBe(true)
    const wrongClass = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'wheel', kind: 'exit' },
      ],
    })
    expect(wrongClass.failures![0]!.error).toContain('wheelOut')

    const reopened = await openPptx(await savePptx(opened))
    const list = listSlideAnimations(reopened.deck.slides[0]!)
    expect(list.map((a) => [a.effect, a.kind, a.durationMs, a.custom ?? false])).toEqual([
      ['wheel', 'entrance', 2000, false],
      ['darken', 'emphasis', 500, false],
      ['spiralOut', 'exit', 3000, false],
      ['flyIn', 'entrance', 500, false],
      ['splitIn', 'entrance', 500, false],
    ])
    const xml = /<p:timing>[\s\S]*<\/p:timing>/.exec(reopened.deck.slides[0]!.bodySuffix)![0]
    expect(xml).toContain('presetID="21" presetClass="entr" presetSubtype="1"')
    expect(xml).toContain('filter="wheel(1)"')
    expect(xml).toContain('presetID="24" presetClass="emph" presetSubtype="0"')
    expect(xml).toContain('presetID="15" presetClass="exit" presetSubtype="0"')
  })

  it('setAnimations keeps the XML an item carries only for the shape it aims at', () => {
    runTxn(opened, {
      ops: [{ op: 'addAnimation', target: { slide: 0, el: cardId }, effect: 'blinds' }],
    })
    const kept = timingXml()
      .match(/<p:par><p:cTn id="\d+" presetID="3"[\s\S]*?<\/p:par>/)![0]
      .replace('blinds(horizontal)', 'blinds(vertical)')
    const items = (sourceId: string) => [
      {
        sourceId,
        effect: 'blinds',
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
        presetXml: kept,
      },
    ]
    expect(
      runTxn(opened, { ops: [{ op: 'setAnimations', target: { slide: 0 }, items: items(cardId) }] })
        .applied,
    ).toBe(true)
    expect(timingXml()).toContain('blinds(vertical)')
    // on another shape the same XML would animate the first one: the effect is written from its kind
    expect(
      runTxn(opened, {
        ops: [{ op: 'setAnimations', target: { slide: 0 }, items: items(titleId) }],
      }).applied,
    ).toBe(true)
    expect(timingXml()).toContain('blinds(horizontal)')
    expect(timingXml()).not.toContain('blinds(vertical)')
  })

  it('presetXml passes a PowerPoint-exported effect through save/reopen byte-for-byte', async () => {
    const spid = /<p:cNvPr\s[^>]*\bid="(\d+)"/.exec(
      slide0().elements.find((e) => e.id === cardId)!.anchor.originalXml,
    )![1]
    // Random Bars (presetID 5) has no modeled writer
    const presetXml =
      '<p:par><p:cTn id="99" presetID="5" presetClass="entr" presetSubtype="10" fill="hold" grpId="0" nodeType="clickEffect">' +
      '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
      `<p:set><p:cBhvr><p:cTn id="98" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` +
      `<p:animEffect transition="in" filter="randombar(horizontal)"><p:cBhvr><p:cTn id="97" dur="500"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect>` +
      '</p:childTnLst></p:cTn></p:par>'
    const r = runTxn(opened, {
      ops: [
        { op: 'addAnimation', target: { slide: 0, el: titleId }, effect: 'fade' },
        { op: 'addAnimation', target: { slide: 0, el: cardId }, presetXml, trigger: 'withPrev' },
      ],
    })
    expect(r.applied).toBe(true)
    const wrongTarget = runTxn(opened, {
      ops: [{ op: 'addAnimation', target: { slide: 0, el: titleId }, presetXml }],
    })
    expect(wrongTarget.failures![0]!.error).toContain('spid')

    const reopened = await openPptx(await savePptx(opened))
    const list = listSlideAnimations(reopened.deck.slides[0]!)
    expect(list).toHaveLength(2)
    expect(list[1]!.custom).toBe(true)
    expect(list[1]!.preset).toEqual({ id: 5, cls: 'entr', sub: 10 })
    expect(list[1]!.trigger).toBe('withPrev')
    const xml = /<p:timing>[\s\S]*<\/p:timing>/.exec(reopened.deck.slides[0]!.bodySuffix)![0]
    expect(xml).toContain('filter="randombar(horizontal)"')
    expect(xml).toContain('nodeType="withEffect"')
    // ids renumbered into one unique space
    const ids = [...xml.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)

    // editing another animation keeps the custom one intact
    const r2 = runTxn(reopened, {
      ops: [{ op: 'removeAnimation', target: { slide: 0 }, seq: 0 }],
    })
    expect(r2.applied).toBe(true)
    const after = /<p:timing>[\s\S]*<\/p:timing>/.exec(reopened.deck.slides[0]!.bodySuffix)![0]
    expect(after).toContain('filter="randombar(horizontal)"')
    expect(after).not.toContain('filter="fade"')
  })
})

describe('insertEquation', () => {
  const equationBlocks = (xml: string) =>
    [...xml.matchAll(/<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>/g)].filter((m) =>
      m[0].includes('<a14:m>'),
    )

  it('appends an a14:m paragraph with a text fallback and survives save/reopen', async () => {
    const r = runTxn(opened, {
      ops: [{ op: 'insertEquation', target: { slide: 0, el: titleId }, latex: 'E = mc^2' }],
    })
    expect(r.applied).toBe(true)
    const el = slide0().elements.find((e) => e.id === titleId) as TextElement
    expect(el.text!.paragraphs).toHaveLength(2)
    expect(el.text!.paragraphs[1]!.runs[0]!.text).toBe('E = mc^2')

    const reopened = await openPptx(await savePptx(opened))
    const slideXml = reopened.archive.readText(reopened.deck.slides[0]!.path)!
    const blocks = equationBlocks(slideXml)
    expect(blocks).toHaveLength(1)
    expect(blocks[0]![0]).toContain('<m:oMathPara')
    expect(blocks[0]![0]).toContain('<m:sSup>')
    // the shape is wrapped as PowerPoint wraps one: itself as the a14 Choice, and a locked
    // copy showing the equation's reading as the Fallback
    expect(blocks[0]![0]).toMatch(
      /^<mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/,
    )
    expect(blocks[0]![0]).toMatch(
      /<mc:Fallback><p:sp>.*noTextEdit="1"\/><\/p:cNvSpPr>.*<a:t>E = mc\^2<\/a:t><\/a:r>/,
    )
    expect(blocks[0]![0].match(/<a14:m>/g)).toHaveLength(1)
    // the equation is a child of its paragraph, after the pPr slot
    expect(slideXml).toMatch(/<a:p><a:pPr algn="ctr"\/><a14:m><m:oMathPara /)
    expect(slideXml).toContain('<m:r><a:rPr lang="en-US" i="1"><a:latin typeface="Cambria Math"')

    const again = reopened.deck.slides[0]!.elements.find((e) => e.type === 'text') as TextElement
    const runs = again.text!.paragraphs.flatMap((p) => p.runs)
    expect(runs.some((run) => run.rawXml?.includes('<a14:m>') && run.text === 'E = mc^2')).toBe(
      true,
    )

    // a later text edit of another paragraph keeps the equation bytes
    const r2 = runTxn(reopened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: again.id },
          paragraphs: [
            { runs: [{ text: 'Renamed' }] },
            { runs: [{ text: 'E = mc^2', srcRun: 0 }], srcPara: 1 },
          ],
        },
      ],
    })
    expect(r2.applied).toBe(true)
    const saved = (await openPptx(await savePptx(reopened))).archive.readText(
      reopened.deck.slides[0]!.path,
    )!
    expect(equationBlocks(saved)).toHaveLength(1)
    expect(saved).toContain('Renamed')
  })

  it('creates a text box when given a box, refuses unsupported LaTeX with a hint', () => {
    const r = runTxn(opened, {
      ops: [
        {
          op: 'insertEquation',
          target: { slide: 0 },
          box: { x: 914400, y: 914400, cx: 3657600, cy: 914400 },
          latex: '\\frac{a}{b}',
        },
      ],
    })
    expect(r.applied).toBe(true)
    const created = r.records![0]!.created![0]!
    const el = slide0().elements.find((e) => e.id === created) as TextElement
    expect(el.type).toBe('text')
    expect(el.text!.paragraphs[0]!.runs[0]!.rawXml).toContain('<m:f>')
    expect(el.text!.paragraphs[0]!.runs[0]!.text).toBe('a/b')
    // PowerPoint's own box for a new equation, already in its wrapper
    expect(el.mathChoice).toBe(true)
    expect(el.anchor.originalXml).toMatch(/^<mc:AlternateContent /)
    expect(el.anchor.originalXml).toContain('<p:cNvSpPr txBox="1"/>')
    expect(el.anchor.originalXml).toMatch(
      /<a:bodyPr wrap="none" rtlCol="0" lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit\/>/,
    )
    expect(el.anchor.originalXml).toMatch(/<a:p><a14:m><m:oMathPara /)

    const bad = runTxn(opened, {
      ops: [{ op: 'insertEquation', target: { slide: 0, el: titleId }, latex: '\\unknowncmd{x' }],
    })
    expect(bad.applied).toBe(false)
    expect(bad.failures![0]!.error).toContain('Supported')
    const noTarget = runTxn(opened, {
      ops: [{ op: 'insertEquation', target: { slide: 0 }, latex: 'x' }],
    })
    expect(noTarget.failures![0]!.error).toContain('"box"')
  })

  it('writes letters, structure properties and the box as PowerPoint itself saves them', () => {
    const run = equationRun('x=\\frac{-b}{2a}+\\pi r')
    const omml = run
      .rawXml!.replace(/<a:rPr\b[^>]*>.*?<\/a:rPr>/g, '')
      .replace(/ xmlns:m="[^"]*"/g, '')
    // variables in the mathematical italic alphabet, Latin and Greek in runs of their own,
    // a real minus, and every structure with its control properties
    expect(omml).toContain(
      '<m:oMath><m:r><m:t>\u{1d465}</m:t></m:r><m:r><m:t>=</m:t></m:r>' +
        '<m:f><m:fPr><m:ctrlPr></m:ctrlPr></m:fPr>' +
        '<m:num><m:r><m:t>\u2212</m:t></m:r><m:r><m:t>\u{1d44f}</m:t></m:r></m:num>' +
        '<m:den><m:r><m:t>2</m:t></m:r><m:r><m:t>\u{1d44e}</m:t></m:r></m:den></m:f>' +
        '<m:r><m:t>+</m:t></m:r><m:r><m:t>\u{1d70b}</m:t></m:r><m:r><m:t>\u{1d45f}</m:t></m:r></m:oMath>',
    )
    expect(run.rawXml).toContain(
      '<m:ctrlPr><a:rPr lang="en-US" i="1"><a:latin typeface="Cambria Math"',
    )
    // the reading and the LaTeX are in plain letters
    expect(run.text).toBe('x=(\u2212b)/2a+\u03c0r')
    expect(equationLatex(run)).toMatch(/^x=\\frac\{.b\}\{2a\}\+\\pi ?r$/)
    // function names keep their own style
    expect(equationRun('\\sin x').rawXml).toContain('<m:t>sin</m:t>')

    const r = runTxn(opened, {
      ops: [
        {
          op: 'insertEquation',
          target: { slide: 0 },
          box: { x: 914400, y: 914400, cx: 3657600, cy: 914400 },
          latex: 'a^2',
        },
      ],
    })
    const el = slide0().elements.find((e) => e.id === r.records![0]!.created![0]!) as TextElement
    expect(el.anchor.originalXml).toMatch(
      /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom><a:noFill\/><\/p:spPr>/,
    )
    expect(el.fill).toEqual({ type: 'none' })
  })

  it('setText takes an equation as LaTeX: inside a line, and in place of the one a run is traced to', async () => {
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: titleId },
          paragraphs: [
            {
              runs: [
                { text: 'Title ', srcRun: 0 },
                { text: '', equation: 'a^2+b^2=c^2' },
                { text: ' holds' },
              ],
              srcPara: 0,
            },
          ],
        },
      ],
    })
    expect(r.applied).toBe(true)
    const runs = () =>
      (slide0().elements.find((e) => e.id === titleId) as TextElement).text!.paragraphs[0]!.runs
    expect(runs().map((x) => x.text)).toEqual(['Title ', 'a^2+b^2=c^2', ' holds'])
    // inside a line it is m:oMath, not a paragraph of its own
    expect(runs()[1]!.rawXml).toMatch(/^<a14:m><m:oMath /)

    const r2 = runTxn(opened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: titleId },
          paragraphs: [
            {
              runs: [
                { text: 'Title ', srcRun: 0 },
                { text: 'a^2+b^2=c^2', srcRun: 1, equation: '\\frac{a}{b}' },
                { text: ' holds', srcRun: 2 },
              ],
              srcPara: 0,
            },
          ],
        },
      ],
    })
    expect(r2.applied).toBe(true)
    expect(runs()[1]!.text).toBe('a/b')
    expect(runs()[1]!.rawXml).toContain('<m:f>')

    const xml = (await openPptx(await savePptx(opened))).archive.readText(slide0().path)!
    expect(equationBlocks(xml)).toHaveLength(1)
    expect(xml).toMatch(/<a:t>Title <\/a:t><\/a:r><a14:m><m:oMath /)
    expect(xml).toMatch(/<mc:Fallback><p:sp>.*<a:t>a\/b<\/a:t>/)
  })

  it('editing the equation run text turns it back into a plain run; a field-only paragraph is kept', async () => {
    runTxn(opened, {
      ops: [{ op: 'insertEquation', target: { slide: 0, el: titleId }, latex: 'a^2' }],
    })
    const reopened = await openPptx(await savePptx(opened))
    const el = reopened.deck.slides[0]!.elements.find((e) => e.type === 'text') as TextElement
    const r = runTxn(reopened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: el.id },
          paragraphs: [
            { runs: [{ text: 'Title', srcRun: 0 }], srcPara: 0 },
            { runs: [{ text: 'plain now', srcRun: 0 }], srcPara: 1 },
          ],
        },
      ],
    })
    expect(r.applied).toBe(true)
    const xml = (await openPptx(await savePptx(reopened))).archive.readText(
      reopened.deck.slides[0]!.path,
    )!
    expect(xml).not.toContain('<a14:m>')
    expect(xml).toContain('<a:t>plain now</a:t>')

    const field = addElement(slide0(), {
      kind: 'textbox',
      offset: { x: 0, y: 1500000, cx: 914400, cy: 457200 },
      paragraphs: [{ runs: [{ text: '', field: 'slidenum' }] }],
    })
    const r2 = runTxn(opened, {
      ops: [{ op: 'insertEquation', target: { slide: 0, el: field.id }, latex: 'b' }],
    })
    expect(r2.applied).toBe(true)
    const paras = (slide0().elements.find((e) => e.id === field.id) as TextElement).text!.paragraphs
    expect(paras).toHaveLength(2)
    expect(paras[0]!.runs[0]!.field).toBe('slidenum')
    expect(paras[1]!.runs[0]!.rawXml).toContain('<a14:m>')
  })
})
