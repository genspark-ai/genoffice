/**
 * The room of a turned picture against files Word saved: the sizes and
 * wp:effectExtent below are theirs (LibreOffice's position-and-rotation.docx,
 * effect-extent-inline.docx and a Word 2007 file).
 */
import { describe, expect, it } from 'vitest'
import { effectBeyondTurn, turnRoomEmu, turnedBoxOf, turnedExtentOf } from '../src/picture-turn'
import { patchImageParagraphXml } from '../src/generate'

const PX = 9525
const drawing = (cx: number, cy: number, rotDeg: number, effect: string) =>
  `<w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent ${effect}/>` +
  '<a:graphic><a:graphicData><pic:pic><pic:blipFill/>' +
  `<pic:spPr><a:xfrm rot="${Math.round(rotDeg * 60000)}"><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></pic:spPr>` +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'
const beyond = (cx: number, cy: number, rotDeg: number, effect: string) =>
  effectBeyondTurn(drawing(cx, cy, rotDeg, effect), { cx, cy, rotDeg })

describe('turnedBoxOf', () => {
  it('is exact for quarter turns and grows in between', () => {
    expect(turnedBoxOf(200, 100, 180)).toEqual({ w: 200, h: 100 })
    expect(turnedBoxOf(200, 100, -90)).toEqual({ w: 100, h: 200 })
    expect(turnedBoxOf(100, 100, 45).w).toBeCloseTo(141.4, 1)
  })
})

describe('turnRoomEmu', () => {
  it('is what Word notes past the sides it swaps from 45° up to 135°', () => {
    const at110 = turnRoomEmu(2689225, 1676400, 110)
    expect(Math.abs(at110.x - 411163)).toBeLessThan(2 * PX)
    expect(Math.abs(at110.y - 217487)).toBeLessThan(2 * PX)
    const at320 = turnRoomEmu(2857500, 2857500, 320.28)
    expect(Math.abs(at320.x - 590550)).toBeLessThan(2 * PX)
  })

  it('is nothing for quarter turns', () => {
    for (const rot of [0, 90, 180, 270, -90])
      expect(turnRoomEmu(1905000, 952500, rot)).toEqual({ x: 0, y: 0 })
  })
})

describe('effectBeyondTurn', () => {
  it('leaves nothing of a turn noted either way', () => {
    // a quarter turn as this app once saved it, and Word 2007 at 75°
    const nothing = { l: 0, t: 0, r: 0, b: 0 }
    expect(beyond(1905000, 952500, 90, 'l="0" t="476250" r="0" b="476250"')).toEqual(nothing)
    const old = beyond(2162175, 723265, 75, 'l="0" t="781050" r="0" b="762635"')
    expect(Math.max(old.l, old.r, old.t, old.b)).toBeLessThan(2 * PX)
  })

  it('keeps the room of a shadow, through a new turn too', () => {
    const shadow = 'l="19050" t="38100" r="57150" b="76200"'
    const sides = { l: 19050, t: 38100, r: 57150, b: 76200 }
    expect(beyond(1905000, 952500, 0, shadow)).toEqual(sides)
    expect(beyond(1905000, 952500, 90, shadow)).toEqual(sides)
    const turned = patchImageParagraphXml(drawing(1905000, 952500, 0, shadow), { rotDeg: 30 })
    const room = turnRoomEmu(1905000, 952500, 30)
    expect(turned).toContain(
      `<wp:effectExtent l="${room.x + 19050}" t="${room.y + 38100}" r="${room.x + 57150}" b="${room.y + 76200}"/>`,
    )
    const back = patchImageParagraphXml(turned, { rotDeg: 0 })
    expect(back).toContain(`<wp:effectExtent ${shadow}/>`)
  })

  it('reads the size whichever way round the file writes it', () => {
    const xml = drawing(1905000, 952500, 0, 'l="0" t="0" r="0" b="0"')
    const swapped = xml.replace(/cx="(\d+)" cy="(\d+)"/, 'cy="$2" cx="$1"')
    expect(swapped).not.toBe(xml)
    expect(turnedExtentOf(swapped)).toEqual(turnedExtentOf(xml))
  })
})
