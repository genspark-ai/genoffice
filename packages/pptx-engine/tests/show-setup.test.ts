import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  DEFAULT_SHOW_SETUP,
  openPptx,
  parseShowSetup,
  readShowSetup,
  savePptx,
  setShowSetup,
  writeShowSetupXml,
} from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

const ROOT =
  '<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const wrap = (inner: string) => `${ROOT}>${inner}</p:presentationPr>`

describe('Set Up Show', () => {
  it('reads a deck without showPr as playing everything', () => {
    expect(parseShowSetup(`${ROOT}/>`)).toEqual(DEFAULT_SHOW_SETUP)
    expect(parseShowSetup(null)).toEqual(DEFAULT_SHOW_SETUP)
  })

  it('reads the flags with the schema defaults, and a slide range', () => {
    const xml = wrap(
      '<p:showPr loop="1" useTimings="0"><p:present/><p:sldRg st="2" end="4"/></p:showPr>',
    )
    expect(parseShowSetup(xml)).toEqual({
      loop: true,
      showNarration: false,
      showAnimation: true,
      useTimings: false,
      range: { start: 2, end: 4 },
      customShow: null,
      type: 'speaker',
    })
  })

  it('reads the show type and the custom show the file names', () => {
    const xml = wrap('<p:showPr><p:browse/><p:custShow id="3"/></p:showPr>')
    expect(parseShowSetup(xml)).toMatchObject({ type: 'window', customShow: 3, range: null })
    expect(parseShowSetup(wrap('<p:showPr><p:kiosk restart="300000"/></p:showPr>')).type).toBe(
      'kiosk',
    )
  })

  it('writes a custom show in place of the range, and the show type ahead of it', () => {
    const xml = wrap('<p:showPr><p:present/><p:sldRg st="2" end="4"/><p:penClr/></p:showPr>')
    const setup = { ...parseShowSetup(xml), range: null, customShow: 1, type: 'window' as const }
    const next = writeShowSetupXml(xml, setup)
    expect(next).toContain('<p:browse/><p:custShow id="1"/><p:penClr/>')
    expect(parseShowSetup(next)).toEqual(setup)
    const back = writeShowSetupXml(next, { ...setup, customShow: null, type: 'kiosk' })
    expect(back).toContain('<p:kiosk/><p:penClr/>')
    expect(
      writeShowSetupXml(wrap('<p:showPr/>'), { ...DEFAULT_SHOW_SETUP, type: 'kiosk' }),
    ).toContain('<p:kiosk/>')
  })

  it('writes into an existing showPr and keeps the show type, pen colour and other attributes', () => {
    const xml = wrap(
      '<p:prnPr/><p:showPr showNarration="1" foo="x"><p:kiosk restart="300000"/><p:sldAll/>' +
        '<p:penClr><a:srgbClr val="FF0000"/></p:penClr></p:showPr><p:clrMru/>',
    )
    const next = writeShowSetupXml(xml, {
      loop: true,
      showNarration: false,
      showAnimation: false,
      useTimings: true,
      range: { start: 3, end: 5 },
      customShow: null,
      type: 'kiosk',
    })
    expect(next).toBe(
      wrap(
        '<p:prnPr/><p:showPr showNarration="0" foo="x" loop="1" showAnimation="0" useTimings="1">' +
          '<p:kiosk restart="300000"/><p:sldRg st="3" end="5"/>' +
          '<p:penClr><a:srgbClr val="FF0000"/></p:penClr></p:showPr><p:clrMru/>',
      ),
    )
  })

  it('leaves a custom show reference alone while the range is not changed', () => {
    const xml = wrap('<p:showPr><p:custShow id="0"/></p:showPr>')
    const next = writeShowSetupXml(xml, { ...parseShowSetup(xml), loop: true })
    expect(next).toContain('<p:custShow id="0"/>')
    expect(next).toContain('loop="1"')
  })

  it('adds showPr before the colour list when the part has none', () => {
    const next = writeShowSetupXml(wrap('<p:clrMru/>'), { ...DEFAULT_SHOW_SETUP, loop: true })
    expect(next).toBe(
      wrap('<p:showPr loop="1" showNarration="1" showAnimation="1" useTimings="1"/><p:clrMru/>'),
    )
    expect(writeShowSetupXml(`${ROOT}/>`, DEFAULT_SHOW_SETUP)).toContain('<p:showPr ')
  })

  it('survives save and reopen, and does not touch a deck that already says the same', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const before = readShowSetup(opened)
    expect(setShowSetup(opened, before)).toBe(false)
    const setup = { ...before, loop: true, useTimings: false, range: { start: 2, end: 3 } }
    expect(setShowSetup(opened, setup)).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    expect(readShowSetup(reopened)).toEqual(setup)
    expect(setShowSetup(reopened, { ...setup, range: null })).toBe(true)
    expect(readShowSetup(reopened).range).toBeNull()
  })
})
