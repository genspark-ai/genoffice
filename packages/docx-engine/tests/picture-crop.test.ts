import { describe, expect, it } from 'vitest'
import { pictureCropOf } from '../src/picture-crop'

const drawing = (blipFill: string, graphic = 'pic:pic') =>
  `<w:drawing><wp:inline><wp:extent cx="1828800" cy="1371600"/><a:graphic><a:graphicData><${graphic}>` +
  `<pic:blipFill>${blipFill}</pic:blipFill></${graphic}></a:graphicData></a:graphic></wp:inline></w:drawing>`

const pict = (attrs: string, shape = '') =>
  `<w:pict>${shape}<v:shape style="width:144pt;height:108pt"><v:imagedata r:id="rId5" ${attrs}/></v:shape></w:pict>`

describe('pictureCropOf', () => {
  it('reads a:srcRect in 1000ths of a percent, each side alone and negative', () => {
    expect(
      pictureCropOf(
        drawing('<a:blip r:embed="rId5"/><a:srcRect l="10000" t="20000" r="30000" b="40000"/>'),
      ),
    ).toEqual({ l: 0.1, t: 0.2, r: 0.3, b: 0.4 })
    expect(pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:srcRect t="25000"/>'))).toEqual({
      l: 0,
      t: 0.25,
      r: 0,
      b: 0,
    })
    expect(pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:srcRect l="-25000"/>'))?.l).toBe(-0.25)
  })

  it('reads the percentage form', () => {
    expect(
      pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:srcRect l="12.5%" b="-5%"/>')),
    ).toEqual({
      l: 0.125,
      t: 0,
      r: 0,
      b: -0.05,
    })
  })

  it('has no crop for no rect, an empty rect, or a rect of zeros', () => {
    expect(
      pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch>')),
    ).toBeNull()
    expect(pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:srcRect/>'))).toBeNull()
    expect(
      pictureCropOf(drawing('<a:blip r:embed="rId5"/><a:srcRect l="0" t="0" r="0" b="0"/>')),
    ).toBeNull()
    expect(pictureCropOf('')).toBeNull()
  })

  it('leaves the pictures of a group or canvas to their own crops', () => {
    const cropped = '<a:blip r:embed="rId5"/><a:srcRect l="10000"/>'
    expect(pictureCropOf(drawing(cropped, 'wpg:wgp'))).toBeNull()
    expect(pictureCropOf(drawing(cropped, 'wpc:wpc'))).toBeNull()
    expect(pictureCropOf(pict('cropleft=".5"', '<v:group/>'))).toBeNull()
  })

  it('reads v:imagedata crops as fractions, 65536ths and percentages', () => {
    expect(
      pictureCropOf(pict('cropleft="6554f" croptop=".2" cropright="30%" cropbottom="-16384f"')),
    ).toEqual({
      l: 6554 / 65536,
      t: 0.2,
      r: 0.3,
      b: -0.25,
    })
    expect(pictureCropOf(pict('o:title=""'))).toBeNull()
  })

  it('reads the crop of an OLE preview', () => {
    const object =
      '<w:object><v:shape style="width:10pt;height:10pt"><v:imagedata r:id="rId7" croptop="13107f"/></v:shape>' +
      '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" r:id="rId8"/></w:object>'
    expect(pictureCropOf(object)).toEqual({ l: 0, t: 13107 / 65536, r: 0, b: 0 })
  })
})
