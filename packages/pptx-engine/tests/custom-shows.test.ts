import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  deleteSlide,
  openPptx,
  parseCustomShows,
  readCustomShows,
  readShowSetup,
  savePptx,
  setCustomShows,
  setShowSetup,
} from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))
const presXml = (opened: Awaited<ReturnType<typeof openPptx>>) =>
  opened.archive.readText('ppt/presentation.xml')!

describe('custom shows', () => {
  it('reads the list a presentation part carries, by relationship id and in play order', () => {
    const xml =
      '<p:presentation><p:sldSz cx="1" cy="1"/><p:custShowLst>' +
      '<p:custShow name="A &amp; B" id="0"><p:sldLst><p:sld r:id="rId4"/><p:sld r:id="rId2"/>' +
      '<p:sld r:id="rId9"/></p:sldLst></p:custShow>' +
      '<p:custShow name="Empty" id="5"><p:sldLst/></p:custShow>' +
      '</p:custShowLst><p:defaultTextStyle/></p:presentation>'
    const index = new Map([
      ['rId2', 0],
      ['rId4', 2],
    ])
    expect(parseCustomShows(xml, (rId) => index.get(rId))).toEqual([
      { id: 0, name: 'A & B', slideIndexes: [2, 0] },
      { id: 5, name: 'Empty', slideIndexes: [] },
    ])
    expect(parseCustomShows('<p:presentation/>', () => 0)).toEqual([])
  })

  it('writes the list after the slide size and before the default text style', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    expect(readCustomShows(opened)).toEqual([])
    const shows = [
      { id: 0, name: 'Short <1>', slideIndexes: [2, 0, 2] },
      { id: 1, name: 'Other', slideIndexes: [1] },
    ]
    expect(setCustomShows(opened, shows)).toBe(true)
    expect(setCustomShows(opened, shows)).toBe(false)
    const xml = presXml(opened)
    expect(xml).toMatch(
      /<p:custShow name="Short &lt;1&gt;" id="0"><p:sldLst>(<p:sld r:id="[^"]+"\/>){3}/,
    )
    const list = xml.indexOf('<p:custShowLst>')
    expect(list).toBeGreaterThan(xml.indexOf('<p:sldSz'))
    const style = xml.indexOf('<p:defaultTextStyle')
    if (style >= 0) expect(list).toBeLessThan(style)

    const reopened = await openPptx(await savePptx(opened))
    expect(readCustomShows(reopened)).toEqual(shows)
    expect(setCustomShows(reopened, [])).toBe(true)
    expect(presXml(reopened)).not.toContain('custShowLst')
  })

  it('a deleted slide leaves the shows, and the ones after it keep their place', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    setCustomShows(opened, [{ id: 0, name: 'S', slideIndexes: [0, 1, 2, 1] }])
    expect(deleteSlide(opened, 1)).toBe(true)
    expect(readCustomShows(opened)).toEqual([{ id: 0, name: 'S', slideIndexes: [0, 1] }])
    const reopened = await openPptx(await savePptx(opened))
    expect(readCustomShows(reopened)).toEqual([{ id: 0, name: 'S', slideIndexes: [0, 1] }])
  })

  it('a show goes with its last slide, and a setup that named it plays all slides again', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    setCustomShows(opened, [
      { id: 0, name: 'One slide', slideIndexes: [1, 1] },
      { id: 1, name: 'Stays', slideIndexes: [0] },
    ])
    setShowSetup(opened, { ...readShowSetup(opened), customShow: 0 })
    expect(deleteSlide(opened, 1)).toBe(true)
    expect(readCustomShows(opened)).toEqual([{ id: 1, name: 'Stays', slideIndexes: [0] }])
    expect(readShowSetup(opened).customShow).toBeNull()
    expect(deleteSlide(opened, 0)).toBe(true)
    expect(presXml(opened)).not.toContain('custShowLst')
  })
})
