/**
 * Theme-linked colour picks: a picked theme shade is written as a schemeClr node
 * (so it follows a later theme change); bad slots or modifiers are refused and the
 * document stays as it was; a plain hex pick still writes an srgbClr.
 */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  openPptx,
  savePptx,
  addElement,
  createBlankPptx,
  setElementFill,
  setElementFont,
  setGroupChildFont,
  addTable,
  editTableCellText,
  patchSlideXml,
  applyThemeToArchive,
  commitSaved,
  reparseDeck,
  schemeClrNodeXml,
  schemeFillXml,
  LINKABLE_SCHEME_SLOTS,
  groupElements,
  resolveSchemePick,
  type ThemeSpec,
} from '../src/index'
import { applyColorMods } from '../src/color'
import { parseSlide } from '../src/parse'
import type { TextElement } from '../src/types'

const ACCENT_FILL =
  '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>'

async function blankWithShape() {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const el = addElement(slide, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
    fillColor: '#111111',
  })
  return { opened, slide, el }
}

/** accent1 lighter 40% as the theme of the archive draws it */
function accentShade(opened: Awaited<ReturnType<typeof openPptx>>): string {
  const theme = opened.archive.readText('ppt/theme/theme1.xml')!
  const accent1 = /<a:accent1>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(theme)![1]!
  return applyColorMods(`#${accent1}`, {
    'a:lumMod': { '@_val': '60000' },
    'a:lumOff': { '@_val': '40000' },
  })
}

async function savedSlideXml(opened: Awaited<ReturnType<typeof openPptx>>) {
  const zip = await JSZip.loadAsync(await savePptx(opened))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

const SPEC: ThemeSpec = {
  name: 'Scheme Fill Test Theme',
  colors: {
    dk1: '111111',
    lt1: 'FEFEFE',
    dk2: '222222',
    lt2: 'EEEEEE',
    accent1: 'AA0000',
    accent2: '00AA00',
    accent3: '0000AA',
    accent4: 'AAAA00',
    accent5: '00AAAA',
    accent6: 'AA00AA',
    hlink: '0563C1',
    folHlink: '954F72',
  },
}

describe('theme-linked fill helpers', () => {
  it('writes a lighter accent shade as schemeClr with lumMod then lumOff', () => {
    expect(schemeFillXml({ scheme: 'accent1', lumMod: 60000, lumOff: 40000 })).toBe(ACCENT_FILL)
  })

  it('writes a bare schemeClr when no modifiers are given', () => {
    expect(schemeFillXml({ scheme: 'accent2' })).toBe(
      '<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>',
    )
    expect(schemeClrNodeXml({ scheme: 'tx1' })).toBe('<a:schemeClr val="tx1"/>')
  })

  it('allows exactly the ten picker slots', () => {
    expect([...LINKABLE_SCHEME_SLOTS]).toEqual([
      'bg1',
      'tx1',
      'bg2',
      'tx2',
      'accent1',
      'accent2',
      'accent3',
      'accent4',
      'accent5',
      'accent6',
    ])
  })

  it.each(['foo', 'dk1', 'lt1', 'accent7', '', 'accent1"/><a:x', 'a<b', 'ACCENT1'])(
    'refuses slot %j',
    (slot) => {
      expect(() => schemeClrNodeXml({ scheme: slot as never })).toThrow()
    },
  )

  it.each([-1, 100001, 1.5, Number.NaN, Number.POSITIVE_INFINITY])(
    'refuses modifier value %j',
    (v) => {
      expect(() => schemeClrNodeXml({ scheme: 'accent1', lumMod: v })).toThrow()
      expect(() => schemeClrNodeXml({ scheme: 'accent1', lumOff: v })).toThrow()
    },
  )

  it('refuses a modifier that is not a number', () => {
    expect(() =>
      schemeClrNodeXml({ scheme: 'accent1', lumMod: '60000' as unknown as number }),
    ).toThrow()
  })

  it('accepts the range ends 0 and 100000', () => {
    expect(schemeClrNodeXml({ scheme: 'bg1', lumMod: 0, lumOff: 100000 })).toBe(
      '<a:schemeClr val="bg1"><a:lumMod val="0"/><a:lumOff val="100000"/></a:schemeClr>',
    )
  })
})

describe('setElementFill with a theme-linked fill', () => {
  it('writes the exact schemeClr fill into the saved slide', async () => {
    const { opened, slide, el } = await blankWithShape()
    const before = await savedSlideXml(opened)
    expect(
      setElementFill(opened, slide, el.id, {
        scheme: 'accent1',
        lumMod: 60000,
        lumOff: 40000,
      }),
    ).toBe(true)
    expect((el as TextElement).fill).toEqual({ type: 'solid', color: accentShade(opened) })
    const xml = await savedSlideXml(opened)
    expect(xml).toContain(ACCENT_FILL)
    expect(xml).not.toContain('111111')
    // the rest of the slide is byte-identical: swapping the fill back restores the original
    expect(xml.replace(ACCENT_FILL, '<a:solidFill><a:srgbClr val="111111"/></a:solidFill>')).toBe(
      before,
    )
  })

  it('writes a bare schemeClr when no modifiers are given', async () => {
    const { opened, slide, el } = await blankWithShape()
    expect(setElementFill(opened, slide, el.id, { scheme: 'accent3' })).toBe(true)
    const xml = await savedSlideXml(opened)
    expect(xml).toContain('<a:solidFill><a:schemeClr val="accent3"/></a:solidFill>')
  })

  it.each([
    { scheme: 'foo' },
    { scheme: 'dk1' },
    { scheme: 'accent1"/><a:evil' },
    { scheme: 'a<b' },
    { scheme: 'accent1', lumMod: 100001 },
    { scheme: 'accent1', lumOff: -1 },
    { scheme: 'accent1', lumMod: 1.5 },
  ])('refuses %j with an error and leaves the document unchanged', async (bad) => {
    const { opened, slide, el } = await blankWithShape()
    const before = await savedSlideXml(opened)
    const modelBefore = JSON.stringify((el as TextElement).fill)
    expect(() => setElementFill(opened, slide, el.id, bad as never)).toThrow()
    expect(JSON.stringify((el as TextElement).fill)).toBe(modelBefore)
    expect(await savedSlideXml(opened)).toBe(before)
  })

  it('still writes srgbClr for a hex fill', async () => {
    const { opened, slide, el } = await blankWithShape()
    expect(setElementFill(opened, slide, el.id, '#C43E1C')).toBe(true)
    const xml = await savedSlideXml(opened)
    expect(xml).toContain('<a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill>')
    expect(xml).not.toContain('schemeClr val="accent')
  })

  it('round trips: the reopened fill resolves to the theme accent with the shade, and follows a theme change', async () => {
    const { opened, slide, el } = await blankWithShape()
    setElementFill(opened, slide, el.id, {
      scheme: 'accent1',
      lumMod: 60000,
      lumOff: 40000,
    })
    const reopened = await openPptx(await savePptx(opened))
    const found = reopened.deck.slides[0]!.elements.at(-1) as TextElement
    const themeXml = reopened.archive.readText('ppt/theme/theme1.xml')!
    const accent1 = /<a:accent1>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(themeXml)![1]!
    const mods = { 'a:lumMod': { '@_val': '60000' }, 'a:lumOff': { '@_val': '40000' } }
    const shaded = applyColorMods(`#${accent1}`, mods)
    expect(shaded).not.toBe(`#${accent1}`.toUpperCase())
    expect(found.fill).toEqual({ type: 'solid', color: shaded })

    commitSaved(reopened)
    expect(applyThemeToArchive(reopened, SPEC)).toBeGreaterThan(0)
    const after = reparseDeck(reopened)
    const moved = after.deck.slides[0]!.elements.at(-1) as TextElement
    expect(moved.fill).toEqual({ type: 'solid', color: applyColorMods('#AA0000', mods) })
    expect((moved.fill as { color: string }).color).not.toBe(
      (found.fill as { color: string }).color,
    )
  })

  it('keeps the transparency of the shape fill, as a hex pick does', async () => {
    const { opened, slide, el } = await blankWithShape()
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const faded = xml.replace(
      '<a:srgbClr val="111111"/>',
      '<a:srgbClr val="111111"><a:alpha val="50000"/></a:srgbClr>',
    )
    expect(faded).not.toBe(xml)
    zip.file('ppt/slides/slide1.xml', faded)
    const reopened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const rslide = reopened.deck.slides[0]!
    const id = rslide.elements.at(-1)!.id
    expect(
      setElementFill(reopened, rslide, id, {
        scheme: 'accent1',
        lumMod: 60000,
        lumOff: 40000,
      }),
    ).toBe(true)
    expect(await savedSlideXml(reopened)).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/><a:alpha val="50000"/></a:schemeClr></a:solidFill>',
    )
    const shown = (rslide.elements.find((e) => e.id === id) as TextElement).fill
    expect(shown).toEqual({ type: 'solid', color: expect.stringMatching(/^#[0-9A-F]{6}80$/i) })
    expect(slide.elements).toContain(el)
  })

  it('does not take the alpha of a gradient stop when it replaces a gradient fill', async () => {
    const { opened } = await blankWithShape()
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const grad =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="111111"><a:alpha val="0"/></a:srgbClr></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="999999"/></a:gs></a:gsLst></a:gradFill>'
    const edited = xml.replace('<a:solidFill><a:srgbClr val="111111"/></a:solidFill>', grad)
    expect(edited).not.toBe(xml)
    zip.file('ppt/slides/slide1.xml', edited)
    const reopened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const rslide = reopened.deck.slides[0]!
    expect(
      setElementFill(reopened, rslide, rslide.elements.at(-1)!.id, {
        scheme: 'accent1',
        lumMod: 60000,
        lumOff: 40000,
      }),
    ).toBe(true)
    const out = await savedSlideXml(reopened)
    expect(out).toContain(ACCENT_FILL)
    expect(out).not.toContain('<a:alpha')
    expect(out).not.toContain('gradFill')
  })

  it('shows the shade of the theme of the slide, not a fixed value', async () => {
    const { opened } = await blankWithShape()
    commitSaved(opened)
    expect(applyThemeToArchive(opened, SPEC)).toBeGreaterThan(0)
    const after = reparseDeck(opened)
    const slide = after.deck.slides[0]!
    const el = slide.elements.at(-1)!
    const spec = { scheme: 'accent1', lumMod: 60000, lumOff: 40000 } as const
    const mods = { 'a:lumMod': { '@_val': '60000' }, 'a:lumOff': { '@_val': '40000' } }
    expect(resolveSchemePick(after.archive, slide, spec)).toBe(applyColorMods('#AA0000', mods))
    expect(setElementFill(after, slide, el.id, spec)).toBe(true)
    expect((el as TextElement).fill).toEqual({
      type: 'solid',
      color: applyColorMods('#AA0000', mods),
    })
  })

  it('resolves bg1 and tx1 through the colour map of a dark master', async () => {
    const opened = await openPptx(await createBlankPptx())
    const masterPath = 'ppt/slideMasters/slideMaster1.xml'
    const master = opened.archive.readText(masterPath)!
    opened.archive.entries.set(
      masterPath,
      new TextEncoder().encode(
        master.replace(/<p:clrMap\b[^>]*\/>/, (tag) =>
          tag.replace('bg1="lt1"', 'bg1="dk1"').replace('tx1="dk1"', 'tx1="lt1"'),
        ),
      ),
    )
    const slide = opened.deck.slides[0]!
    const theme = opened.archive.readText('ppt/theme/theme1.xml')!
    const dk1 = /<a:dk1>[\s\S]*?(?:val|lastClr)="([0-9A-Fa-f]{6})"/.exec(theme)![1]!
    expect(resolveSchemePick(opened.archive, slide, { scheme: 'bg1' })).toBe(
      `#${dk1.toUpperCase()}`,
    )
  })

  it('works on a group child', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const a = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 100000, cy: 100000 },
      fillColor: '#111111',
    })
    const b = addElement(slide, {
      kind: 'rect',
      offset: { x: 200000, y: 0, cx: 100000, cy: 100000 },
      fillColor: '#222222',
    })
    expect(groupElements(opened, 0, [a.id, b.id])).not.toBeNull()
    // reopen so the group's children carry their stored shape ids
    const reopened = await openPptx(await savePptx(opened))
    const gslide = reopened.deck.slides[0]!
    const grp = gslide.elements.find((e) => e.type === 'group') as {
      id: string
      children: { id: string; fill?: unknown }[]
    }
    const child = grp.children[0]!
    expect(
      setElementFill(
        reopened,
        gslide,
        child.id,
        { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
        { groupId: grp.id },
      ),
    ).toBe(true)
    expect(child.fill).toEqual({ type: 'solid', color: accentShade(reopened) })
    const xml = await savedSlideXml(reopened)
    expect(xml).toContain(ACCENT_FILL)
  })
})

describe('setElementFont with a theme-linked colour', () => {
  async function withText() {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const el = addElement(slide, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'hello', fontSize: 20 }] }],
    })
    return { opened, slide, el }
  }

  it('writes the schemeClr node as the run colour', async () => {
    const { opened, slide, el } = await withText()
    expect(
      setElementFont(slide, el.id, {
        color: '#8FAADC',
        colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
      }),
    ).toBe(true)
    const xml = await savedSlideXml(opened)
    expect(xml).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>',
    )
  })

  it('refuses a colorScheme without color and leaves the run unchanged', async () => {
    const { opened, slide, el } = await withText()
    const before = await savedSlideXml(opened)
    const run = (el as TextElement).text!.paragraphs[0]!.runs[0]!
    const snapshot = JSON.stringify(run)
    expect(() => setElementFont(slide, el.id, { colorScheme: { scheme: 'accent1' } })).toThrow(
      /needs color/,
    )
    expect(JSON.stringify(run)).toBe(snapshot)
    expect(await savedSlideXml(opened)).toBe(before)
  })

  it.each(['', 'red', '#12', 123, null])(
    'refuses a colorScheme with the color %j and leaves the run and the bytes unchanged',
    async (bad) => {
      const { opened, slide, el } = await withText()
      const before = await savedSlideXml(opened)
      const run = (el as TextElement).text!.paragraphs[0]!.runs[0]!
      const snapshot = JSON.stringify(run)
      expect(() =>
        setElementFont(slide, el.id, { color: bad as never, colorScheme: { scheme: 'accent1' } }),
      ).toThrow(/needs color/)
      expect(JSON.stringify(run)).toBe(snapshot)
      expect(await savedSlideXml(opened)).toBe(before)
    },
  )

  it('refuses a bad colorScheme even when no text would change', async () => {
    const { slide } = await withText()
    expect(() =>
      setElementFont(slide, 'no-such-element', {
        color: '#112233',
        colorScheme: { scheme: 'foo' as never },
      }),
    ).toThrow(/unknown theme colour slot/)
  })

  it('a theme pick then a hex pick on the same run saves the hex only', async () => {
    const { opened, slide, el } = await withText()
    expect(
      setElementFont(slide, el.id, { color: '#8FAADC', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    expect(setElementFont(slide, el.id, { color: '#C43E1C' })).toBe(true)
    const xml = await savedSlideXml(opened)
    expect(xml).toContain('<a:srgbClr val="C43E1C"/>')
    expect(xml).not.toContain('<a:schemeClr val="accent1"')
  })

  it('works on a text child of a group', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const mk = (x: number) =>
      addElement(slide, {
        kind: 'textbox',
        offset: { x, y: 0, cx: 100000, cy: 100000 },
        paragraphs: [{ runs: [{ text: 'hi', fontSize: 20 }] }],
      })
    const ids = [mk(0).id, mk(200000).id]
    expect(groupElements(opened, 0, ids)).not.toBeNull()
    const reopened = await openPptx(await savePptx(opened))
    const gslide = reopened.deck.slides[0]!
    const grp = gslide.elements.find((e) => e.type === 'group') as {
      id: string
      children: { id: string }[]
    }
    expect(
      setGroupChildFont(gslide, grp.id, grp.children[0]!.id, {
        color: '#8FAADC',
        colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
      }),
    ).toBe(true)
    expect(await savedSlideXml(reopened)).toContain(ACCENT_FILL)
    const before = await savedSlideXml(reopened)
    expect(() =>
      setGroupChildFont(gslide, grp.id, grp.children[0]!.id, {
        color: 'red',
        colorScheme: { scheme: 'accent1' },
      }),
    ).toThrow(/needs color/)
    expect(await savedSlideXml(reopened)).toBe(before)
  })

  it('still writes srgbClr for a hex colour', async () => {
    const { opened, slide, el } = await withText()
    expect(setElementFont(slide, el.id, { color: '#C43E1C' })).toBe(true)
    const xml = await savedSlideXml(opened)
    expect(xml).toContain('<a:srgbClr val="C43E1C"/>')
  })

  it('refuses a bad slot and leaves the run unchanged', async () => {
    const { opened, slide, el } = await withText()
    const before = await savedSlideXml(opened)
    expect(() =>
      setElementFont(slide, el.id, { color: '#112233', colorScheme: { scheme: 'foo' as never } }),
    ).toThrow()
    expect(await savedSlideXml(opened)).toBe(before)
  })

  it('a refused patch leaves the run model as it was, so a later save does not carry it', async () => {
    const { opened, slide, el } = await withText()
    const run = (el as TextElement).text!.paragraphs[0]!.runs[0]!
    const snapshot = JSON.stringify(run)
    expect(() =>
      setElementFont(slide, el.id, {
        bold: true,
        color: '#112233',
        colorScheme: { scheme: 'foo' as never },
      }),
    ).toThrow()
    expect(JSON.stringify(run)).toBe(snapshot)
    expect(run.bold).not.toBe(true)
    expect(setElementFont(slide, el.id, { italic: true })).toBe(true)
    expect(await savedSlideXml(opened)).not.toContain('112233')
  })

  it('writes a schemeClr for text in a table cell and leaves the next cell alone', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addTable(opened, 0, {
      rows: 1,
      cols: 2,
      offset: { x: 0, y: 0, cx: 4000000, cy: 600000 },
    })!
    const slide = r.slide
    expect(editTableCellText(slide, r.elementId, 0, 0, [{ runs: [{ text: 'one' }] }])).toBe(true)
    expect(editTableCellText(slide, r.elementId, 0, 1, [{ runs: [{ text: 'two' }] }])).toBe(true)
    const cellsOf = async () => {
      const xml = await savedSlideXml(opened)
      return xml.match(/<a:tc>[\s\S]*?<\/a:tc>/g)!
    }
    const before = await cellsOf()
    expect(
      setElementFont(
        slide,
        r.elementId,
        { color: '#2F5597', colorScheme: { scheme: 'accent2', lumMod: 75000 } },
        undefined,
        [{ row: 0, col: 0 }],
      ),
    ).toBe(true)
    const after = await cellsOf()
    expect(after[0]).toContain(
      '<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>',
    )
    expect(after[0]).not.toContain('2F5597')
    expect(after[1]).toBe(before[1])
  })
})

describe('a theme-linked colour on text that holds an equation', () => {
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
  const SHAPE =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="TextBox 4"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="100"/><a:ext cx="4000" cy="900"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>Ratio </a:t></a:r>' +
    `${MATH}</a:p></p:txBody></p:sp></mc:Choice><mc:Fallback xmlns="">` +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="TextBox 4"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="100"/><a:ext cx="4000" cy="900"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t> </a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>'

  it('is saved as a schemeClr in every math run, not as a hex', () => {
    const xml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      `${SHAPE}</p:spTree></p:cSld></p:sld>`
    const slide = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml: xml, ctx: {} })
    const el = slide.elements[0] as TextElement
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    const props = math.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g)!
    expect(props.length).toBeGreaterThan(3)
    for (const rPr of props) expect(rPr).toContain('<a:solidFill><a:schemeClr val="accent1"/>')
    expect(math).not.toContain('4472C4')
  })

  const slideOf = (shape: string) =>
    parseSlide({
      path: 'ppt/slides/slide1.xml',
      slideXml:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        `${shape}</p:spTree></p:cSld></p:sld>`,
      ctx: {},
    })
  const LN = '<a:ln w="9525"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>'
  const OLD_FILL =
    '<a:solidFill><a:srgbClr val="111111"><a:alpha val="50000"/></a:srgbClr></a:solidFill>'
  const RPR_LN = `<a:rPr lang="en-US" sz="2400" i="1">${LN}${OLD_FILL}<a:latin typeface="Cambria Math"/></a:rPr>`

  it('keeps the outline first and drops the old fill in every math run', () => {
    const slide = slideOf(SHAPE.split(RPR).join(RPR_LN))
    const el = slide.elements[0] as TextElement
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    const props = math.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g)!
    expect(props.length).toBeGreaterThan(3)
    for (const rPr of props) {
      expect(rPr).toContain(`${LN}<a:solidFill><a:schemeClr val="accent1"`)
      expect(rPr).not.toContain('111111')
      expect(rPr.split('<a:solidFill>').length - 1).toBe(2)
    }
  })

  it('keeps the transparency of the old math fill on a theme pick', () => {
    const slide = slideOf(SHAPE.split(RPR).join(RPR_LN))
    const el = slide.elements[0] as TextElement
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    expect(math).toContain('<a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>')
  })

  it('writes a hex pick after the outline and keeps one fill per math run', () => {
    const slide = slideOf(SHAPE.split(RPR).join(RPR_LN))
    const el = slide.elements[0] as TextElement
    expect(setElementFont(slide, el.id, { color: '#4472C4' })).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    const props = math.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g)!
    expect(props.length).toBeGreaterThan(3)
    for (const rPr of props) {
      expect(rPr).toContain(`${LN}<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>`)
      expect(rPr).not.toContain('111111')
      expect(rPr.split('<a:solidFill>').length - 1).toBe(2)
    }
  })

  it('does not take the alpha of an old math gradient stop', () => {
    const grad =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="111111"><a:alpha val="0"/></a:srgbClr></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="999999"/></a:gs></a:gsLst></a:gradFill>'
    const rprGrad = `<a:rPr lang="en-US" sz="2400" i="1">${LN}${grad}<a:latin typeface="Cambria Math"/></a:rPr>`
    const slide = slideOf(SHAPE.split(RPR).join(rprGrad))
    const el = slide.elements[0] as TextElement
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(patchSlideXml(slide))![0]
    expect(math).not.toContain('<a:alpha')
    expect(math).not.toContain('gradFill')
    expect(math).toContain(`${LN}<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>`)
  })

  it('keeps the schemeClr in the math after a save, a reopen and an unrelated edit', async () => {
    const blank = await JSZip.loadAsync(await createBlankPptx())
    blank.file(
      'ppt/slides/slide1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        `${SHAPE}</p:spTree></p:cSld></p:sld>`,
    )
    const first = await openPptx(await blank.generateAsync({ type: 'uint8array' }))
    const s1 = first.deck.slides[0]!
    expect(
      setElementFont(s1, s1.elements[0]!.id, {
        color: '#4472C4',
        colorScheme: { scheme: 'accent1' },
      }),
    ).toBe(true)
    const second = await openPptx(await savePptx(first))
    const s2 = second.deck.slides[0]!
    expect(setElementFont(s2, s2.elements[0]!.id, { bold: true })).toBe(true)
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(await savedSlideXml(second))![0]
    const props = math.match(/<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g)!
    expect(props.length).toBeGreaterThan(3)
    for (const rPr of props) expect(rPr).toContain('<a:schemeClr val="accent1"')
    expect(math).not.toContain('4472C4')
  })
})

describe('a theme pick survives a save, a reopen and unrelated edits', () => {
  const FILL_PICK = { scheme: 'accent1', lumMod: 60000, lumOff: 40000 } as const
  const FONT_PICK = {
    color: '#8FAADC',
    colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
  } as const

  async function deckWithBoth() {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const shape = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
      fillColor: '#111111',
    })
    const text = addElement(slide, {
      kind: 'textbox',
      offset: { x: 0, y: 1000000, cx: 914400, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'hello', fontSize: 20 }] }],
    })
    return { opened, slide, shape, text }
  }
  const count = (xml: string, part: string) => xml.split(part).length - 1

  it('a text pick is still a schemeClr after save and reopen', async () => {
    const { opened, slide, text } = await deckWithBoth()
    expect(setElementFont(slide, text.id, FONT_PICK)).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    expect(await savedSlideXml(reopened)).toContain(ACCENT_FILL)
  })

  it('an unrelated edit after a pick, before the save, keeps both links', async () => {
    const { opened, slide, shape, text } = await deckWithBoth()
    expect(setElementFill(opened, slide, shape.id, FILL_PICK)).toBe(true)
    expect(setElementFont(slide, text.id, FONT_PICK)).toBe(true)
    expect(setElementFont(slide, text.id, { bold: true })).toBe(true)
    shape.transform.offset.x += 100000
    shape.dirtyTransform = true
    const xml = await savedSlideXml(opened)
    expect(count(xml, ACCENT_FILL)).toBe(2)
  })

  it('an unrelated edit after a reopen keeps both links', async () => {
    const { opened, slide, shape, text } = await deckWithBoth()
    expect(setElementFill(opened, slide, shape.id, FILL_PICK)).toBe(true)
    expect(setElementFont(slide, text.id, FONT_PICK)).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const rslide = reopened.deck.slides[0]!
    const rText = rslide.elements.at(-1)!
    const rShape = rslide.elements.at(-2)!
    expect(setElementFont(rslide, rText.id, { bold: true })).toBe(true)
    rShape.transform.offset.x += 100000
    rShape.dirtyTransform = true
    const xml = await savedSlideXml(reopened)
    expect(count(xml, ACCENT_FILL)).toBe(2)
  })
})

describe('setElementFont on a run whose rPr was authored by another tool', () => {
  const LN = '<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>'
  const GRAD =
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="111111"/></a:gs><a:gs pos="100000"><a:srgbClr val="999999"/></a:gs></a:gsLst></a:gradFill>'
  const SCHEME_PICK = {
    color: '#8FAADC',
    colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
  } as const
  const HEX_PICK = { color: '#C43E1C' }
  const SCHEME_XML = '<a:solidFill><a:schemeClr val="accent1">'
  const HEX_XML = '<a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill>'

  // Replace the first run's rPr in the saved slide with the given children (null: self-closing)
  async function runWithRPr(children: string | null) {
    const opened = await openPptx(await createBlankPptx())
    const el = addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'hello', fontSize: 20 }] }],
    })
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const rPr =
      children === null ? '<a:rPr lang="en-US"/>' : `<a:rPr lang="en-US">${children}</a:rPr>`
    const edited = xml.replace(/<a:rPr\b[^>]*?(\/>|>[\s\S]*?<\/a:rPr>)/, rPr)
    expect(edited).not.toBe(xml)
    zip.file('ppt/slides/slide1.xml', edited)
    const reopened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const slide = reopened.deck.slides[0]!
    return { reopened, slide, id: slide.elements.at(-1)!.id, el }
  }

  async function runRPr(reopened: Awaited<ReturnType<typeof openPptx>>) {
    const xml = await savedSlideXml(reopened)
    return /<a:rPr\b[^>]*?(\/>|>[\s\S]*?<\/a:rPr>)/.exec(xml)![0]
  }

  const picks: [string, typeof SCHEME_PICK | typeof HEX_PICK, string][] = [
    ['a theme colour', SCHEME_PICK, SCHEME_XML],
    ['a hex colour', HEX_PICK, HEX_XML],
  ]

  describe.each(picks)('with %s', (_name, pick, fillXml) => {
    it('keeps the outline solid fill inside a:ln', async () => {
      const { reopened, slide, id } = await runWithRPr(LN)
      expect(setElementFont(slide, id, pick)).toBe(true)
      const rPr = await runRPr(reopened)
      expect(rPr).toContain(LN)
      expect(rPr).toContain(fillXml)
      expect(rPr.indexOf(LN)).toBeLessThan(rPr.indexOf(fillXml))
    })

    it('replaces a gradient fill', async () => {
      const { reopened, slide, id } = await runWithRPr(GRAD)
      expect(setElementFont(slide, id, pick)).toBe(true)
      const rPr = await runRPr(reopened)
      expect(rPr).not.toContain('gradFill')
      expect(rPr).toContain(fillXml)
    })

    it('does not take the alpha of a gradient stop', async () => {
      const { reopened, slide, id } = await runWithRPr(
        '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="111111"><a:alpha val="0"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="999999"/></a:gs></a:gsLst></a:gradFill>',
      )
      expect(setElementFont(slide, id, pick)).toBe(true)
      const rPr = await runRPr(reopened)
      expect(rPr).not.toContain('<a:alpha')
      expect(rPr).toContain(fillXml)
    })

    it('adds a fill to a self-closing rPr', async () => {
      const { reopened, slide, id } = await runWithRPr(null)
      expect(setElementFont(slide, id, pick)).toBe(true)
      expect(await runRPr(reopened)).toContain(fillXml)
    })

    it('keeps the transparency of the run colour', async () => {
      const { reopened, slide, id } = await runWithRPr(
        '<a:solidFill><a:srgbClr val="111111"><a:alpha val="50000"/></a:srgbClr></a:solidFill>',
      )
      expect(setElementFont(slide, id, pick)).toBe(true)
      // the theme pick keeps the alpha inside the schemeClr, after the shade modifiers
      expect(await runRPr(reopened)).toContain(
        _name === 'a theme colour'
          ? '<a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/><a:alpha val="50000"/></a:schemeClr>'
          : '<a:alpha val="50000"/>',
      )
    })

    it('puts the new fill after a:ln and before the font slots', async () => {
      const { reopened, slide, id } = await runWithRPr(`${LN}<a:latin typeface="Arial"/>`)
      expect(setElementFont(slide, id, pick)).toBe(true)
      const rPr = await runRPr(reopened)
      const at = (s: string) => rPr.indexOf(s)
      expect(at(LN)).toBeGreaterThanOrEqual(0)
      expect(at(fillXml)).toBeGreaterThan(at(LN) + LN.length - 1)
      expect(at('<a:latin')).toBeGreaterThan(at(fillXml))
    })
  })
})

describe('a run colour that already carries an alpha', () => {
  const NS =
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const ALPHA_CLR = '<a:schemeClr val="phClr"><a:alpha val="50000"/></a:schemeClr>'
  // The shape style names a font colour, the run colour is a schemeClr with an alpha that has no theme to resolve against
  const shape = (run: string) =>
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="TextBox 4"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="100"/><a:ext cx="4000" cy="900"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    '<p:style><a:lnRef idx="0"><a:srgbClr val="000000"/></a:lnRef><a:fillRef idx="0"><a:srgbClr val="000000"/></a:fillRef>' +
    '<a:effectRef idx="0"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="336699"/></a:fontRef></p:style>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${run}</a:p></p:txBody></p:sp>`
  const slideOf = (run: string) =>
    parseSlide({
      path: 'ppt/slides/slide1.xml',
      slideXml:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        `${shape(run)}</p:spTree></p:cSld></p:sld>`,
      ctx: {},
    })
  const alphas = (xml: string) => xml.split('<a:alpha').length - 1
  const colourNodes = (xml: string) =>
    xml.match(/<a:(?:schemeClr|srgbClr)\b[\s\S]*?(?:\/>|<\/a:(?:schemeClr|srgbClr)>)/g) ?? []
  const runs = [
    [
      'an unresolved schemeClr with an alpha',
      `<a:r><a:rPr lang="en-US"><a:solidFill>${ALPHA_CLR}</a:solidFill></a:rPr><a:t>Hi</a:t></a:r>`,
    ],
    [
      'a resolved schemeClr with an alpha',
      '<a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill></a:rPr><a:t>Hi</a:t></a:r>',
    ],
  ] as const

  it('parses the unresolved run with the style colour, the theme flag and its own schemeClr node', () => {
    const slide = slideOf(runs[0][1])
    const run = (slide.elements[0] as TextElement).text!.paragraphs[0]!.runs[0]!
    expect(run.color).toBe('#336699')
    // the flag is set with the node, so the style fill at parse.ts is not what reaches a rewrite
    expect(run.colorFollowsTheme).toBe(true)
    expect(run.colorNodeXml).toContain('<a:schemeClr val="phClr">')
  })

  it.each(runs)('keeps one alpha on %s even when the theme flag is lost', (_n, run) => {
    for (const edit of [{ bold: true }, { color: '#112233' }] as const) {
      const slide = slideOf(run)
      const el = slide.elements[0] as TextElement
      for (const r of el.text!.paragraphs[0]!.runs) delete r.colorFollowsTheme
      expect(setElementFont(slide, el.id, edit)).toBe(true)
      expect(alphas(patchSlideXml(slide))).toBeLessThanOrEqual(1)
    }
    const slide = slideOf(run)
    const el = slide.elements[0] as TextElement
    for (const r of el.text!.paragraphs[0]!.runs) delete r.colorFollowsTheme
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    expect(alphas(patchSlideXml(slide))).toBeLessThanOrEqual(1)
  })

  it.each(runs)('writes the plain colour and no alpha after a hex pick on %s', (_n, run) => {
    const slide = slideOf(run)
    const el = slide.elements[0] as TextElement
    expect(setElementFont(slide, el.id, { color: '#112233' })).toBe(true)
    const out = patchSlideXml(slide)
    expect(out).toContain(
      '<a:rPr lang="en-US"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr>',
    )
    expect(alphas(out)).toBe(0)
  })

  it.each(runs)('keeps at most one alpha after a theme pick on %s', (_n, run) => {
    const slide = slideOf(run)
    const el = slide.elements[0] as TextElement
    expect(
      setElementFont(slide, el.id, { color: '#4472C4', colorScheme: { scheme: 'accent1' } }),
    ).toBe(true)
    const out = patchSlideXml(slide)
    expect(out).toContain('<a:schemeClr val="accent1"')
    for (const n of colourNodes(out)) expect(alphas(n)).toBeLessThanOrEqual(1)
    expect(alphas(out)).toBeLessThanOrEqual(1)
  })

  it.each(runs)('keeps the colour node unchanged on an unrelated edit of %s', (_n, run) => {
    const slide = slideOf(run)
    const el = slide.elements[0] as TextElement
    expect(setElementFont(slide, el.id, { bold: true })).toBe(true)
    const out = patchSlideXml(slide)
    expect(alphas(out)).toBe(1)
    for (const n of colourNodes(out)) expect(alphas(n)).toBeLessThanOrEqual(1)
  })
})
