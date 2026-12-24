import { describe, expect, it } from 'vitest'
import { buildBlankDocx, parseDocx, readSectionSettings } from '@genoffice/docx-engine'
import { withDesignDefault } from '../src/renderer/file-actions'
import { mergeParagraphDefault } from '../src/renderer/design-default'
import { defaultParagraphStyleId } from '../src/renderer/style-gallery'

describe('Set as Default on a new blank document', () => {
  it('leaves the blank document alone when no look was kept', async () => {
    const blank = await buildBlankDocx({})
    expect(await withDesignDefault(blank, null)).toBe(blank)
    expect(await withDesignDefault(blank, {})).toBe(blank)
  })

  it('writes the kept fonts and paragraph spacing into the document itself', async () => {
    const blank = await buildBlankDocx({})
    const styled = await withDesignDefault(blank, {
      fonts: { major: 'Georgia', minor: 'Verdana', eastAsia: 'SimSun' },
      spacing: { beforeTwips: 120, afterTwips: 160, line: 2 },
    })
    const parsed = await parseDocx(styled)
    expect(parsed.themeFonts).toMatchObject({ major: 'Georgia', minor: 'Verdana' })
    const normal = parsed.styles.get(defaultParagraphStyleId(parsed.styles) ?? 'Normal')
    expect(normal?.display?.spaceBeforeTwips).toBe(120)
    expect(normal?.display?.spaceAfterTwips).toBe(160)
    expect(normal?.display?.lineSpacing).toBe(2)
    // still a blank document
    expect(parsed.blocks).toHaveLength((await parseDocx(blank)).blocks.length)
  })

  it('writes the kept page setup into the document, and skips one the paper cannot hold', async () => {
    const blank = await buildBlankDocx({})
    const page = {
      section: {
        marginTop: 2000,
        marginRight: 1500,
        marginBottom: 1800,
        marginLeft: 2200,
        headerDist: 600,
        footerDist: 500,
        gutter: 300,
        vAlign: 'center' as const,
        columns: 2,
      },
      mirror: true,
      titlePg: true,
      evenOdd: false,
    }
    const parsed = await parseDocx(await withDesignDefault(blank, { page }))
    expect(readSectionSettings(parsed)).toMatchObject(page.section)
    expect(parsed.mirrorMargins).toBe(true)
    expect(parsed.titlePg).toBe(true)
    expect(parsed.evenAndOddHeaders ?? false).toBe(false)

    const before = readSectionSettings(await parseDocx(blank))
    const tooWide = { ...page, section: { ...page.section, marginLeft: before.pageWidth } }
    const kept = readSectionSettings(
      await parseDocx(await withDesignDefault(blank, { page: tooWide })),
    )
    expect(kept.marginLeft).toBe(before.marginLeft)
    expect(kept.columns).toBe(before.columns)
  })

  it('writes the kept drawing grid into the settings of the new document', async () => {
    const blank = await buildBlankDocx({})
    const drawingGrid = { horizontalSpacing: 360, verticalSpacing: 240, displayVerticalEvery: 3 }
    const parsed = await parseDocx(await withDesignDefault(blank, { drawingGrid }))
    expect(parsed.drawingGrid).toMatchObject(drawingGrid)
  })

  it('writes the kept font into the default paragraph style, next to kept spacing', async () => {
    const blank = await buildBlankDocx({})
    const parsed = await parseDocx(
      await withDesignDefault(blank, {
        font: { latin: 'Georgia', sizeHalfPoints: 28, italic: true, color: '1F4E79' },
        spacing: { afterTwips: 160, line: 2 },
      }),
    )
    const normal = parsed.styles.get(defaultParagraphStyleId(parsed.styles) ?? 'Normal')
    expect(normal?.display).toMatchObject({
      fontAscii: 'Georgia',
      sizeHalfPoints: 28,
      italic: true,
      color: '1F4E79',
      spaceAfterTwips: 160,
    })
    expect(normal?.display?.bold).toBeFalsy()
  })

  it('starts right-to-left when the kept paragraph default says so', async () => {
    const blank = await buildBlankDocx({})
    const bytes = await withDesignDefault(blank, {
      paragraph: { bidi: true, align: 'right', spaceAfterTwips: 0 },
      spacing: { afterTwips: 160, line: 2 },
    })
    const parsed = await parseDocx(bytes)
    const normal = parsed.styles.get(defaultParagraphStyleId(parsed.styles) ?? 'Normal')
    // the paragraph default lies over the look's spacing; what it does not name stays
    expect(normal?.display).toMatchObject({
      bidi: true,
      align: 'right',
      spaceAfterTwips: 0,
      lineSpacing: 2,
    })
    const first = parsed.blocks.find((b) => b.type === 'paragraph')
    expect(first?.format?.bidiInherited).toBe(true)
    expect(first?.format?.bidi).toBeFalsy()
    expect(parsed.blocks).toHaveLength((await parseDocx(blank)).blocks.length)
  })

  it('leaves a blank document left-to-right without a kept direction', async () => {
    const blank = await buildBlankDocx({})
    const parsed = await parseDocx(
      await withDesignDefault(blank, { paragraph: { spaceAfterTwips: 240 } }),
    )
    const normal = parsed.styles.get(defaultParagraphStyleId(parsed.styles) ?? 'Normal')
    expect(normal?.display?.bidi).toBeFalsy()
    expect(normal?.display?.spaceAfterTwips).toBe(240)
  })
})

describe('the kept paragraph default', () => {
  it('lays a later default over an earlier one', () => {
    expect(mergeParagraphDefault({ bidi: true }, { spaceAfterTwips: 120 })).toEqual({
      bidi: true,
      spaceAfterTwips: 120,
    })
  })

  it('drops what a later default clears', () => {
    expect(
      mergeParagraphDefault(
        { bidi: true, align: 'right', widowControl: false },
        { bidi: false, align: null },
      ),
    ).toEqual({ widowControl: false })
  })

  it('left-to-right alone clears a kept right-to-left and the end side kept with it', () => {
    expect(mergeParagraphDefault({ bidi: true, spaceAfterTwips: 120 }, { bidi: false })).toEqual({
      spaceAfterTwips: 120,
    })
    expect(mergeParagraphDefault({ bidi: true, align: 'right' }, { bidi: false })).toEqual({})
    expect(mergeParagraphDefault({ bidi: true, align: 'center' }, { bidi: false })).toEqual({
      align: 'center',
    })
    expect(mergeParagraphDefault({ align: 'right' }, { bidi: false })).toEqual({ align: 'right' })
  })

  it('keeps one kind of line spacing', () => {
    expect(
      mergeParagraphDefault({ lineSpacing: 1.5 }, { lineFixed: { rule: 'exact', twips: 360 } }),
    ).toEqual({ lineFixed: { rule: 'exact', twips: 360 } })
    expect(
      mergeParagraphDefault({ lineFixed: { rule: 'exact', twips: 360 } }, { lineSpacing: 2 }),
    ).toEqual({ lineSpacing: 2 })
  })
})
