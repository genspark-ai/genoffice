/**
 * A shape with an equation as PowerPoint writes it: the whole p:sp inside an
 * mc:AlternateContent, the a14 Choice holding <a14:m> as a paragraph child and
 * the Fallback a picture of the shape.
 */
import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  editTableCellText,
  getSlideNotes,
  getSlideNotesEquations,
  groupChildSlices,
  ommlToText,
  openPptx,
  patchGroupChildText,
  patchSlideXml,
  reassembleSlideXml,
  replaceAllInDeck,
  savePptx,
  setSlideNotes,
} from '../src/index'
import { addElement } from '../src/insert'
import { parseSlide, sliceGroupChildXmls } from '../src/parse'
import type { GroupElement, TableElement, TextElement } from '../src/types'
import {
  EQUATION_INLINE_SLIDE,
  EQUATION_TABLE_CELL_SLIDE,
  EQUATION_TEXT_BOX_SLIDE,
} from './fixtures/powerpoint-equations'

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

const RPR = '<a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math"/></a:rPr>'
const MATH =
  `<a14:m><m:oMath ${M}><m:r>${RPR}<m:t>x</m:t></m:r><m:r>${RPR}<m:t>=</m:t></m:r>` +
  `<m:f><m:fPr><m:ctrlPr>${RPR}</m:ctrlPr></m:fPr><m:num><m:r>${RPR}<m:t>a</m:t></m:r></m:num>` +
  `<m:den><m:r>${RPR}<m:t>b</m:t></m:r></m:den></m:f></m:oMath></a14:m>`

const xfrm = (x: number) => `<a:xfrm><a:off x="${x}" y="100"/><a:ext cx="4000" cy="900"/></a:xfrm>`

const equationShape = (id: number, x: number, paragraphs: string) =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">' +
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr>${xfrm(x)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
  `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>` +
  '</mc:Choice><mc:Fallback xmlns="">' +
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1">` +
  '<a:spLocks noTextEdit="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>' +
  `<p:spPr>${xfrm(x)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  '<a:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:noFill/></a:rPr>' +
  '<a:t> </a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>'

const INLINE =
  `<a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>Ratio </a:t></a:r>${MATH}` +
  '<a:r><a:rPr lang="en-US" sz="2400"/><a:t> holds</a:t></a:r></a:p>'

const slideOf = (tree: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
  `${tree}</p:spTree></p:cSld></p:sld>`

const parse = (tree: string) =>
  parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: slideOf(tree), ctx: {} })

describe('a shape PowerPoint wrapped for its equation', () => {
  it('is read from the Choice: the text, and the equation as one run between it', () => {
    const el = parse(equationShape(4, 0, INLINE)).elements[0] as TextElement
    expect(el.mathChoice).toBe(true)
    expect(el.fill?.type).not.toBe('image')
    const runs = el.text!.paragraphs[0]!.runs
    expect(runs.map((r) => r.text)).toEqual(['Ratio ', 'x=a/b', ' holds'])
    expect(runs[1]!.rawXml).toBe(MATH)
    // the math's own size, not the paragraph default
    expect(runs[1]!.fontSize).toBe(24)
  })

  it('saves byte for byte when nothing was edited', () => {
    const xml = slideOf(equationShape(4, 0, INLINE))
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: xml, ctx: {} })
    expect(reassembleSlideXml(slide)).toBe(xml)
  })

  it('keeps the equation bytes when the text beside it changes, and retires the picture of the old text', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0] as TextElement
    el.text!.paragraphs[0]!.runs[0]!.text = 'Quotient '
    el.dirty = true
    const out = patchSlideXml(slide)
    expect(out).toContain(`<a:t>Quotient </a:t></a:r>${MATH}<a:r>`)
    expect(out.match(/<a14:m>/g)).toHaveLength(1)
    // the Fallback now says what the Choice says, as text: no picture of the shape before the edit
    const fallback = out.slice(out.indexOf('<mc:Fallback>'))
    expect(fallback).not.toContain('a:blipFill')
    expect(fallback).toContain('<a:t>Quotient </a:t>')
    expect(fallback).toContain('<a:t>x=a/b</a:t>')
    expect(fallback).toContain('noTextEdit="1"')
  })

  it('leaves the Fallback picture alone when the shape is only moved', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0]!
    el.transform = { ...el.transform, offset: { ...el.transform.offset, x: 7777 } }
    el.dirtyTransform = true
    expect(patchSlideXml(slide)).toContain('<a:blipFill><a:blip r:embed="rId2"/>')
  })

  it('keeps the equation through a rebuild of the text body', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0] as TextElement
    el.text!.paragraphs.push({ runs: [{ text: 'More' }] })
    el.dirty = true
    const out = patchSlideXml(slide)
    expect(out).toContain(MATH)
    expect(out).toContain('<a:t>More</a:t>')
    const again = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: out, ctx: {} })
    const runs = (again.elements[0] as TextElement).text!.paragraphs.flatMap((p) => p.runs)
    expect(runs.map((r) => r.text)).toEqual(['Ratio ', 'x=a/b', ' holds', 'More'])
  })

  it('becomes a plain shape once its last equation is gone', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0] as TextElement
    el.text!.paragraphs[0]!.runs.splice(1, 1)
    el.dirty = true
    const out = patchSlideXml(slide)
    expect(out).not.toContain('mc:AlternateContent')
    expect(out).not.toContain('a:blipFill')
    expect(out).toContain('<a:t>Ratio </a:t>')
    const again = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: out, ctx: {} })
    expect(again.elements).toHaveLength(1)
    expect(again.elements[0]!.mathChoice).toBeUndefined()
  })

  it('moves in both branches', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0]!
    el.transform = { ...el.transform, offset: { ...el.transform.offset, x: 7777 } }
    el.dirtyTransform = true
    expect(patchSlideXml(slide).match(/<a:off x="7777" y="100"\/>/g)).toHaveLength(2)
  })

  it('writes a new size into the math, and only then', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0] as TextElement
    const eq = el.text!.paragraphs[0]!.runs[1]!
    eq.fontSize = 32
    delete eq.fontSizeImplicit
    el.textMoved = true
    el.dirty = true
    const out = patchSlideXml(slide)
    const math = /<a14:m>[\s\S]*<\/a14:m>/.exec(out)![0]
    expect(math).not.toContain('sz="2400"')
    expect(math.match(/sz="3200"/g)).toHaveLength(math.match(/<a:rPr\b/g)!.length)
    expect(math.replace(/sz="3200"/g, 'sz="2400"')).toBe(MATH)
  })

  it('reads a display equation (m:oMathPara) as its own paragraph', () => {
    const display =
      `<a:p><a14:m><m:oMathPara ${M}><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>` +
      `<m:oMath><m:r>${RPR}<m:t>E</m:t></m:r></m:oMath></m:oMathPara></a14:m>` +
      '<a:endParaRPr lang="en-US"/></a:p>'
    const el = parse(equationShape(4, 0, display)).elements[0] as TextElement
    const runs = el.text!.paragraphs[0]!.runs
    expect(runs).toHaveLength(1)
    expect(runs[0]!.text).toBe('E')
    expect(runs[0]!.rawXml).toContain('<m:oMathPara')
  })
})

describe('a group member wrapped for its equation', () => {
  const plain =
    '<p:sp><p:nvSpPr><p:cNvPr id="7" name="Oval"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr>${xfrm(0)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>`
  const group = (inner: string) =>
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000" cy="2000"/>' +
    `<a:chOff x="0" y="0"/><a:chExt cx="9000" cy="2000"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`
  const tree = group(plain + equationShape(8, 4500, INLINE))

  it('is a member of the group, after the shape before it', () => {
    const grp = parse(tree).elements[0] as GroupElement
    expect(grp.children.map((c) => c.nvId)).toEqual(['7', '8'])
    const member = grp.children[1] as TextElement
    expect(member.mathChoice).toBe(true)
    expect(member.text!.paragraphs[0]!.runs[1]!.rawXml).toBe(MATH)
    // one slice per member, in the same order
    expect(sliceGroupChildXmls(grp.anchor.originalXml)).toHaveLength(2)
    expect(groupChildSlices(grp.anchor.originalXml).map((s) => s.nvId)).toEqual(['7', '8'])
  })

  it('takes a text edit in its Choice and keeps the equation', () => {
    const slide = parse(tree)
    const grp = slide.elements[0] as GroupElement
    const member = grp.children[1] as TextElement
    member.text!.paragraphs[0]!.runs[2]!.text = ' stays'
    expect(patchGroupChildText(slide, grp.id, member)).toBe(true)
    const out = patchSlideXml(slide)
    expect(out).toContain(`${MATH}<a:r><a:rPr lang="en-US" sz="2400"/><a:t> stays</a:t>`)
    expect(out.match(/<a14:m>/g)).toHaveLength(1)
    const fallback = out.slice(out.indexOf('<mc:Fallback>'))
    expect(fallback).not.toContain('a:blipFill')
    expect(fallback).toContain('<a:t> stays</a:t>')
  })

  it('leaves other markup-compatibility blocks in a group alone', () => {
    const other =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="p14">${plain.replace('id="7"', 'id="9"')}</mc:Choice>` +
      `<mc:Fallback>${plain.replace('id="7"', 'id="9"')}</mc:Fallback></mc:AlternateContent>`
    const grp = parse(group(plain + other)).elements[0] as GroupElement
    expect(grp.children.map((c) => c.nvId)).toEqual(['7'])
    expect(sliceGroupChildXmls(grp.anchor.originalXml)).toHaveLength(1)
    expect(groupChildSlices(grp.anchor.originalXml)).toHaveLength(1)
  })
})

describe('the slides PowerPoint wrote', () => {
  const read = (slideXml: string) =>
    parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })

  it('a built-in equation in its own text box', () => {
    const slide = read(EQUATION_TEXT_BOX_SLIDE)
    const el = slide.elements[0] as TextElement
    expect(el.mathChoice).toBe(true)
    expect(el.fill?.type).toBe('none')
    const runs = el.text!.paragraphs[0]!.runs
    expect(runs).toHaveLength(1)
    expect(runs[0]!.text).toBe('x=(\u2212b\u00b1\u221a(b^2\u22124ac))/2a')
    expect(runs[0]!.rawXml).toMatch(/^<a14:m><m:oMathPara /)
    expect(reassembleSlideXml(slide)).toBe(EQUATION_TEXT_BOX_SLIDE)
  })

  it('an equation at a caret in a line of text', () => {
    const slide = read(EQUATION_INLINE_SLIDE)
    const el = slide.elements[0] as TextElement
    const runs = el.text!.paragraphs[0]!.runs
    expect(runs.map((r) => !!r.rawXml)).toEqual([false, true, false])
    expect(runs[0]!.text).toBe('before ')
    expect(runs[2]!.text).toBe(' after')
    expect(runs[1]!.rawXml).toMatch(/^<a14:m><m:oMath /)
    expect(reassembleSlideXml(slide)).toBe(EQUATION_INLINE_SLIDE)
    // an edit beside it lands in the Choice and leaves the equation as written
    const math = runs[1]!.rawXml!
    runs[0]!.text = 'ahead '
    el.dirty = true
    const out = patchSlideXml(slide)
    expect(out).toContain(`<a:t>ahead </a:t></a:r>${math}<a:r>`)
    expect(out).toContain('<mc:Fallback><p:sp>')
  })

  it('an equation in a table cell', () => {
    const slide = read(EQUATION_TABLE_CELL_SLIDE)
    const table = slide.elements.find((e) => e.type === 'table') as TableElement
    const run = table.rows[1]![0]!.text!.paragraphs[0]!.runs[0]!
    expect(run.rawXml).toMatch(/^<a14:m><m:oMathPara /)
    expect(run.text).toBe('A=\u03c0r^2')
    expect(reassembleSlideXml(slide)).toBe(EQUATION_TABLE_CELL_SLIDE)
  })
})

describe('a shape that comes to hold an equation', () => {
  const plainBox =
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr>${xfrm(0)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Ratio </a:t></a:r></a:p>' +
    '</p:txBody></p:sp>'

  it('is wrapped as PowerPoint wraps one when its text is written', () => {
    const slide = parse(plainBox)
    const el = slide.elements[0] as TextElement
    el.text!.paragraphs[0]!.runs.push({ text: 'x=a/b', rawXml: MATH })
    el.textMoved = true
    el.dirty = true
    const out = patchSlideXml(slide)
    const block = /<mc:AlternateContent[\s\S]*<\/mc:AlternateContent>/.exec(out)![0]
    expect(block).toMatch(
      /^<mc:AlternateContent xmlns:mc="[^"]+"><mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/,
    )
    const [choice, fallback] = block.split('<mc:Fallback>')
    expect(choice).toContain(`<a:t>Ratio </a:t></a:r>${MATH}`)
    // the copy for readers without a14: locked, the equation as its reading
    expect(fallback).not.toContain('a14:m')
    expect(fallback).toContain('<a:t>x=a/b</a:t>')
    expect(fallback).toMatch(/<p:cNvSpPr txBox="1"><a:spLocks [^>]*noTextEdit="1"\/><\/p:cNvSpPr>/)
    // written again it is the same, and read back it is the Choice
    expect(patchSlideXml(slide)).toBe(out)
    const again = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: out, ctx: {} })
    expect(again.elements).toHaveLength(1)
    expect(again.elements[0]!.mathChoice).toBe(true)
    expect((again.elements[0] as TextElement).text!.paragraphs[0]!.runs[1]!.rawXml).toBe(MATH)
  })

  it('an equation that takes the place of the only run is written as the equation', () => {
    const slide = parse(plainBox)
    const el = slide.elements[0] as TextElement
    el.text!.paragraphs[0]!.runs = [{ text: 'x=a/b', rawXml: MATH }]
    el.dirty = true
    const out = patchSlideXml(slide)
    expect(out).toContain(`<a:p>${MATH}</a:p>`)
    expect(out).toMatch(/<mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/)
  })

  it('a new text box with an equation is wrapped from the start', () => {
    const slide = parse(plainBox)
    const el = addElement(slide, {
      kind: 'textbox',
      offset: { x: 0, y: 2000, cx: 4000, cy: 900 },
      paragraphs: [{ runs: [{ text: 'x=a/b', rawXml: MATH }] }],
    })
    expect(el.mathChoice).toBe(true)
    expect(el.anchor.originalXml).toMatch(/^<mc:AlternateContent /)
    expect(el.anchor.originalXml.match(/<a14:m>/g)).toHaveLength(1)
    // a box with no equation is not
    const plain = addElement(slide, {
      kind: 'textbox',
      offset: { x: 0, y: 4000, cx: 4000, cy: 900 },
      paragraphs: [{ runs: [{ text: 'plain' }] }],
    })
    expect(plain.anchor.originalXml).toMatch(/^<p:sp>/)
  })

  it('an untouched file with a bare equation is left as it is', () => {
    const bare = plainBox.replace('</a:r></a:p>', `</a:r>${MATH}</a:p>`)
    const xml = slideOf(bare)
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: xml, ctx: {} })
    expect(reassembleSlideXml(slide)).toBe(xml)
  })
})

describe('an equation and the edits around it', () => {
  it('Replace All changes the text beside an equation and never the equation', () => {
    const slide = parse(equationShape(4, 0, INLINE.replace(' holds', ' x holds')))
    const deck = { slides: [slide] } as Parameters<typeof replaceAllInDeck>[0]
    const r = replaceAllInDeck(deck, 'x', 'y')
    expect(r.count).toBe(1)
    const runs = (slide.elements[0] as TextElement).text!.paragraphs[0]!.runs
    expect(runs.map((x) => x.text)).toEqual(['Ratio ', 'x=a/b', ' y holds'])
    expect(runs[1]!.rawXml).toBe(MATH)
    // a match may not run across it either
    expect(replaceAllInDeck(deck, 'Ratio x', 'no').count).toBe(0)
  })

  it('a colour given to the run is written into the math, and only then', () => {
    const slide = parse(equationShape(4, 0, INLINE))
    const el = slide.elements[0] as TextElement
    const eq = el.text!.paragraphs[0]!.runs[1]!
    el.textMoved = true
    el.dirty = true
    expect(patchSlideXml(slide)).toContain(MATH)
    eq.color = '#C00000'
    delete eq.colorInherited
    delete eq.colorFollowsTheme
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    const props = math.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g)!
    expect(props.length).toBeGreaterThan(3)
    for (const rPr of props)
      expect(rPr).toMatch(
        /^<a:rPr [^>]*><a:solidFill><a:srgbClr val="C00000"\/><\/a:solidFill><a:latin /,
      )
    expect(math.replace(/<a:solidFill>.*?<\/a:solidFill>/g, '')).toBe(MATH)
  })
})

describe('an equation in speaker notes', () => {
  const NOTE =
    '<a:p><a:r><a:rPr lang="en-US"/><a:t>Recall </a:t></a:r>' +
    MATH +
    '</a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>second line</a:t></a:r></a:p>'

  async function deckWithNote() {
    const opened = await openPptx(await createBlankPptx())
    setSlideNotes(opened, 0, 'placeholder')
    const path = [...opened.archive.entries.keys()].find((k) =>
      /notesSlides\/notesSlide\d+\.xml$/.test(k),
    )!
    const xml = opened.archive.readText(path)!
    opened.archive.entries.set(
      path,
      new TextEncoder().encode(xml.replace(/<a:p>[\s\S]*<\/a:p>/, NOTE)),
    )
    return { opened: await openPptx(await savePptx(opened)), path }
  }

  it('reads as its reading inside the line it is in', async () => {
    const { opened } = await deckWithNote()
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe(
      'Recall x=a/b\nsecond line',
    )
  })

  it('is handed out with its line, its reading and its OMML, for the notes to draw it', async () => {
    const { opened } = await deckWithNote()
    expect(getSlideNotesEquations(opened.archive, opened.deck.slides[0]!.path)).toEqual([
      { line: 0, reading: 'x=a/b', omml: MATH },
    ])
    setSlideNotes(opened, 0, 'Recall nothing\nsecond line')
    expect(getSlideNotesEquations(opened.archive, opened.deck.slides[0]!.path)).toEqual([])
  })

  it('stays an equation when another line of the notes is edited, and its body is wrapped', async () => {
    const { opened, path } = await deckWithNote()
    expect(setSlideNotes(opened, 0, 'Recall x=a/b\nsecond line, changed\nthird')).toBe(true)
    const xml = opened.archive.readText(path)!
    expect(xml.match(/<a14:m>/g)).toHaveLength(1)
    expect(xml).toContain(`<a:t>Recall </a:t></a:r>${MATH}</a:p>`)
    expect(xml).toContain('<a:t>second line, changed</a:t>')
    expect(xml).toMatch(/<mc:Choice xmlns:a14="[^"]+" Requires="a14"><p:sp>/)
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe(
      'Recall x=a/b\nsecond line, changed\nthird',
    )
    // the text around it rewritten, its reading still there: still the equation, in its place
    expect(setSlideNotes(opened, 0, 'Recall carefully that x=a/b holds\nthird')).toBe(true)
    const around = opened.archive.readText(path)!
    expect(around.match(/<a14:m>/g)).toHaveLength(1)
    expect(around).toContain(`<a:t>Recall carefully that </a:t></a:r>${MATH}<a:r>`)
    expect(around).toContain('<a:t> holds</a:t>')
    expect(getSlideNotes(opened.archive, opened.deck.slides[0]!.path)).toBe(
      'Recall carefully that x=a/b holds\nthird',
    )
    // another line that merely says what the equation reads as does not take it
    expect(setSlideNotes(opened, 0, 'so x=a/b\nRecall carefully that x=a/b holds')).toBe(true)
    const moved = opened.archive.readText(path)!
    expect(moved.match(/<a14:m>/g)).toHaveLength(1)
    expect(moved).toContain('<a:t>so x=a/b</a:t>')
    expect(moved).toContain(`<a:t>Recall carefully that </a:t></a:r>${MATH}<a:r>`)
    expect(setSlideNotes(opened, 0, 'Recall carefully that x=a/b holds\nthird')).toBe(true)
    // its reading gone from the line: plain text now, and no wrapper left
    expect(setSlideNotes(opened, 0, 'Recall nothing\nthird')).toBe(true)
    const plain = opened.archive.readText(path)!
    expect(plain).not.toContain('a14:m')
    expect(plain).not.toContain('mc:AlternateContent')
  })
})

describe('the last equation of a wrapped object', () => {
  const read = (slideXml: string) =>
    parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })

  it('removed from a table cell takes the wrapper and its Fallback picture with it', () => {
    const slide = read(EQUATION_TABLE_CELL_SLIDE)
    const table = slide.elements.find((e) => e.type === 'table') as TableElement
    expect(table.anchor.originalXml).toContain('<a:blipFill>')
    expect(editTableCellText(slide, table.id, 1, 0, [{ runs: [{ text: 'no math' }] }])).toBe(true)
    const out = table.anchor.originalXml
    expect(out).toMatch(/^<p:graphicFrame>/)
    expect(out).not.toContain('a14:m')
    expect(out).not.toContain('a:blipFill')
    expect(out).toContain('<a:t>no math</a:t>')
    const again = read(patchSlideXml(slide))
    expect(again.elements.filter((e) => e.type === 'table')).toHaveLength(1)
  })

  it('one of two removed from a table keeps the wrapper and brings the Fallback up to date', () => {
    const slide = read(EQUATION_TABLE_CELL_SLIDE)
    const table = slide.elements.find((e) => e.type === 'table') as TableElement
    const eq = table.rows[1]![0]!.text!.paragraphs[0]!.runs[0]!
    expect(editTableCellText(slide, table.id, 2, 2, [{ runs: [{ ...eq }] }])).toBe(true)
    expect(table.anchor.originalXml.match(/<a14:m>/g)).toHaveLength(2)
    expect(editTableCellText(slide, table.id, 1, 0, [{ runs: [{ text: 'gone' }] }])).toBe(true)
    const out = table.anchor.originalXml
    expect(out).toMatch(/^<mc:AlternateContent /)
    expect(out.match(/<a14:m>/g)).toHaveLength(1)
    const fallback = out.slice(out.indexOf('<mc:Fallback>'))
    expect(fallback).not.toContain('a:blipFill')
    expect(fallback).toContain('<a:t>gone</a:t>')
    expect(fallback).toContain('<a:t>A=\u03c0r^2</a:t>')
  })

  it('removed from a group member leaves a plain member; one of two keeps the wrapper', () => {
    const plain =
      '<p:sp><p:nvSpPr><p:cNvPr id="7" name="Oval"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      `<p:spPr>${xfrm(0)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>`
    const two = INLINE.replace('</a:p>', `${MATH}</a:p>`)
    const slide = parse(
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000" cy="2000"/>' +
        '<a:chOff x="0" y="0"/><a:chExt cx="9000" cy="2000"/></a:xfrm></p:grpSpPr>' +
        `${plain}${equationShape(8, 4500, two)}</p:grpSp>`,
    )
    const grp = slide.elements[0] as GroupElement
    const member = grp.children[1] as TextElement
    const runs = member.text!.paragraphs[0]!.runs
    expect(runs.filter((r) => r.rawXml)).toHaveLength(2)
    runs.splice(runs.length - 1, 1)
    expect(patchGroupChildText(slide, grp.id, member)).toBe(true)
    let out = patchSlideXml(slide)
    expect(out.match(/<a14:m>/g)).toHaveLength(1)
    expect(out).toContain('<mc:Fallback>')
    expect(out.slice(out.indexOf('<mc:Fallback>'))).not.toContain('a:blipFill')

    runs.splice(1, 1)
    expect(patchGroupChildText(slide, grp.id, member)).toBe(true)
    out = patchSlideXml(slide)
    expect(out).not.toContain('a14:m')
    expect(out).not.toContain('mc:AlternateContent')
    expect(out).not.toContain('a:blipFill')
    expect(groupChildSlices(grp.anchor.originalXml).map((s) => s.nvId)).toEqual(['7', '8'])
  })
})

describe('ommlToText XML entities', () => {
  it('decodes valid numeric references, bare ">" attributes and w:t runs while rejecting surrogates and NUL', () => {
    const xml =
      '<m:oMath>' +
      '<m:nary><m:naryPr><m:chr m:val = "&#x2211;"/></m:naryPr>' +
      '<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup>' +
      '<m:e><m:d><m:dPr><m:begChr m:val=\'&lt;\'/><m:endChr m:val=">"/></m:dPr>' +
      '<m:e><m:r><m:t>&#x1D465;&#8722;&amp;lt;&#xD800;&#0;&#x110000;</m:t></m:r></m:e></m:d></m:e></m:nary>' +
      '<w:r><w:t> ok</w:t></w:r>' +
      '</m:oMath>'
    expect(ommlToText(xml)).toBe('\u2211_(i=1)^n <x\u2212&lt;> ok')
  })
})
