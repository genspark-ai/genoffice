import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  NEW_DOCUMENT_APPLICATION,
  NEW_DOCUMENT_APP_VERSION,
  NEW_DOCUMENT_TEMPLATE,
  buildBlankDocx,
  builtInQuickStyleInfos,
  paperSizeForLocale,
  paperSizeForRegion,
  parseDocx,
  saveDocx,
  type SaveBlock,
} from '../src/index'
import enginePackage from '../package.json'

describe('blank document paper size follows the OS region like Word', () => {
  it('maps Letter regions and defaults everything else to A4', () => {
    for (const r of [
      'US',
      'CA',
      'MX',
      'PH',
      'LR',
      'MM',
      'PR',
      'CL',
      'CO',
      'VE',
      'GT',
      'CR',
      'PA',
      'DO',
    ])
      expect(paperSizeForRegion(r), r).toBe('Letter')
    expect(paperSizeForRegion('us')).toBe('Letter')
    for (const r of ['GB', 'DE', 'CN', 'JP', 'BR', 'IN', 'AU', '', undefined, null])
      expect(paperSizeForRegion(r), String(r)).toBe('A4')
  })

  it('reads the region out of a BCP 47 system locale, inferring it when absent', () => {
    expect(paperSizeForLocale('en-US')).toBe('Letter')
    expect(paperSizeForLocale('es-MX')).toBe('Letter')
    expect(paperSizeForLocale('en_US')).toBe('Letter')
    expect(paperSizeForLocale('en-GB')).toBe('A4')
    expect(paperSizeForLocale('zh-Hans-CN')).toBe('A4')
    expect(paperSizeForLocale('ja')).toBe('A4')
    expect(paperSizeForLocale('en')).toBe('Letter')
    expect(paperSizeForLocale('')).toBe('A4')
    expect(paperSizeForLocale('not a locale !!')).toBe('A4')
  })

  it('writes the matching w:pgSz and keeps 1-inch margins', async () => {
    const pgSz = async (paperSize?: 'A4' | 'Letter') => {
      const zip = await JSZip.loadAsync(await buildBlankDocx(paperSize ? { paperSize } : undefined))
      const xml = await zip.file('word/document.xml')!.async('string')
      expect(xml).toContain('<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"')
      return xml.match(/<w:pgSz [^>]*\/>/)![0]
    }
    expect(await pgSz()).toBe('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(await pgSz('A4')).toBe('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(await pgSz('Letter')).toBe('<w:pgSz w:w="12240" w:h="15840"/>')
  })
})

describe('blank document template (new-document / AI generation base)', () => {
  it('declares the language it is given: Word hyphenates no text that has none', async () => {
    expect((await parseDocx(await buildBlankDocx())).docDefaults?.lang).toBeUndefined()
    const doc = await parseDocx(await buildBlankDocx({ lang: 'en-US' }))
    expect(doc.docDefaults?.lang).toBe('en-US')
  })

  it('parses to a single empty paragraph with standard heading styles available', async () => {
    const bytes = await buildBlankDocx()
    const doc = await parseDocx(bytes)
    const visible = doc.blocks.filter((b) => !b.hidden)
    expect(visible).toHaveLength(1)
    expect(visible[0].type).toBe('paragraph')
    for (const styleId of ['Heading1', 'Heading2', 'Heading3', 'Heading6']) {
      expect(doc.styles.has(styleId), styleId).toBe(true)
    }
  })

  it('ships Word\u2019s quick style set with gallery flags and resolved theme colors', async () => {
    const doc = await parseDocx(await buildBlankDocx())
    const quick = [...doc.styles.values()].filter((s) => s.qFormat)
    const ids = quick.map((s) => s.styleId)
    for (const id of [
      'NoSpacing',
      'Title',
      'Subtitle',
      'SubtleEmphasis',
      'Emphasis',
      'IntenseEmphasis',
      'Strong',
      'Quote',
      'IntenseQuote',
      'SubtleReference',
      'IntenseReference',
      'BookTitle',
      'ListParagraph',
    ])
      expect(ids, id).toContain(id)
    expect(doc.styles.get('Heading2')).toMatchObject({ uiPriority: 9, semiHidden: undefined })
    expect(doc.styles.get('Heading3')).toMatchObject({
      uiPriority: 9,
      semiHidden: true,
      unhideWhenUsed: true,
    })
    expect(doc.styles.get('Title')?.display).toMatchObject({
      sizeHalfPoints: 56,
      spaceAfterTwips: 80,
      charSpacingTwips: -10,
    })
    expect(doc.styles.get('IntenseQuote')?.display).toMatchObject({
      italic: true,
      color: '2F5496',
      align: 'center',
    })
    expect(doc.styles.get('IntenseReference')?.display).toMatchObject({
      bold: true,
      caps: 'small',
      charSpacingTwips: 5,
    })
    expect(doc.styles.get('Strong')?.custom).toBeUndefined()
  })

  it('AI-generated content (headings, paragraphs, lists) saves and reparses correctly', async () => {
    const bytes = await buildBlankDocx()
    const doc = await parseDocx(bytes)

    const generated: SaveBlock[] = [
      { kind: 'generated', block: { type: 'heading', level: 1, runs: [{ text: '生成的标题' }] } },
      {
        kind: 'generated',
        block: {
          type: 'paragraph',
          runs: [
            { text: '\u6b63\u6587\u6bb5\u843d,', bold: false },
            { text: '\u91cd\u70b9', bold: true },
          ],
        },
      },
      {
        kind: 'generated',
        block: {
          type: 'listItem',
          list: { kind: 'bullet', numId: BLANK_BULLET_NUM_ID, ilvl: 0 },
          runs: [{ text: '无序项' }],
        },
      },
      {
        kind: 'generated',
        block: {
          type: 'listItem',
          list: { kind: 'ordered', numId: BLANK_ORDERED_NUM_ID, ilvl: 0 },
          runs: [{ text: '有序项' }],
        },
      },
    ]
    const saved = await saveDocx(doc, generated)
    const reparsed = await parseDocx(saved)
    const visible = reparsed.blocks.filter((b) => !b.hidden)

    expect(visible.map((b) => b.type)).toEqual(['heading', 'paragraph', 'listItem', 'listItem'])
    expect(visible[0].level).toBe(1)
    expect(visible[0].runs?.map((r) => r.text).join('')).toBe('生成的标题')
    expect(visible[1].runs?.some((r) => r.bold && r.text === '重点')).toBe(true)
    expect(visible[2].list?.kind).toBe('bullet')
    expect(visible[3].list?.kind).toBe('ordered')
  })

  // Word always writes docProps/core.xml and docProps/app.xml; a newly created
  // document carries minimal Word-like ones so later property sets have a home
  const CREATED = new Date('2026-01-02T03:04:05Z')

  it('writes minimal Word-like core and app parts', async () => {
    const zip = await JSZip.loadAsync(await buildBlankDocx({ createdAt: CREATED }))
    const core = await zip.file('docProps/core.xml')!.async('string')
    expect(core).toContain(
      '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>',
    )
    expect(core).toContain(
      '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:modified>',
    )
    expect(core).toContain('<cp:revision>0</cp:revision>')
    // no people data on a fresh document
    expect(core).not.toContain('<dc:creator')
    expect(core).not.toContain('lastModifiedBy')

    const app = await zip.file('docProps/app.xml')!.async('string')
    expect(app).toContain(`<Template>${NEW_DOCUMENT_TEMPLATE}</Template>`)
    expect(app).toContain(`<Application>${NEW_DOCUMENT_APPLICATION}</Application>`)
    expect(app).toContain(`<AppVersion>${NEW_DOCUMENT_APP_VERSION}</AppVersion>`)
    expect(app.match(/<AppVersion>([^<]+)<\/AppVersion>/)?.[1]).toMatch(/^\d+\.\d{4}$/)
    expect(app).not.toContain('Company')
    expect(app).not.toContain('Manager')
  })

  it('registers the parts in [Content_Types].xml and the root relationships', async () => {
    const zip = await JSZip.loadAsync(await buildBlankDocx({ createdAt: CREATED }))
    const types = await zip.file('[Content_Types].xml')!.async('string')
    expect(types).toContain(
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    )
    expect(types).toContain(
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    )
    const rels = await zip.file('_rels/.rels')!.async('string')
    expect(rels).toContain(
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>',
    )
    expect(rels).toContain(
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>',
    )
  })

  it('parses back as document properties, keeping the app version pinned to the package major/minor', async () => {
    const [major, minor] = enginePackage.version.split('.')
    expect(NEW_DOCUMENT_APP_VERSION).toBe(`${major}.${minor!.padEnd(4, '0')}`)
    const doc = await parseDocx(await buildBlankDocx({ createdAt: CREATED }))
    expect(doc.properties.core).toEqual({
      created: '2026-01-02T03:04:05Z',
      modified: '2026-01-02T03:04:05Z',
      revision: '0',
    })
    expect(doc.properties.app).toEqual({
      template: NEW_DOCUMENT_TEMPLATE,
      application: NEW_DOCUMENT_APPLICATION,
      appVersion: NEW_DOCUMENT_APP_VERSION,
    })
    expect(doc.properties.custom).toEqual({})
    expect(doc.properties.customTypes).toEqual({})
  })

  it('a real save stamps modified/revision and keeps the parts', async () => {
    const doc = await parseDocx(await buildBlankDocx({ createdAt: CREATED }))
    const saved = await saveDocx(
      doc,
      [{ kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'hi' }] } }],
      { savedAt: '2026-07-28T08:30:00Z' },
    )
    const zip = await JSZip.loadAsync(saved)
    const core = await zip.file('docProps/core.xml')!.async('string')
    expect(core).toContain(
      '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-07-28T08:30:00Z</dcterms:modified>',
    )
    expect(core).toContain(
      '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>',
    )
    expect(core).toContain('<cp:revision>1</cp:revision>')
    expect(zip.file('docProps/app.xml')).not.toBeNull()
    expect((await parseDocx(saved)).properties.app.appVersion).toMatch(/^\d+\.\d{4}$/)
  })

  it('changes only the default AppVersion part compared with the legacy stamp', async () => {
    const current = await JSZip.loadAsync(await buildBlankDocx({ createdAt: CREATED }))
    const legacy = await JSZip.loadAsync(
      await buildBlankDocx({ createdAt: CREATED, appVersion: '0.1.0' }),
    )
    expect(Object.keys(current.files).sort()).toEqual(Object.keys(legacy.files).sort())
    for (const [name, file] of Object.entries(current.files)) {
      if (file.dir) continue
      if (name === 'docProps/app.xml') {
        expect(await file.async('string')).toBe(
          (await legacy.file(name)!.async('string')).replace(
            '<AppVersion>0.1.0</AppVersion>',
            `<AppVersion>${NEW_DOCUMENT_APP_VERSION}</AppVersion>`,
          ),
        )
      } else {
        expect(await file.async('uint8array'), name).toEqual(
          await legacy.file(name)!.async('uint8array'),
        )
      }
    }
  })

  it.each(['12.3456', '9.9.9', '', '1&2.3'])(
    'preserves explicit AppVersion %j through a real save',
    async (appVersion) => {
      const doc = await parseDocx(await buildBlankDocx({ createdAt: CREATED, appVersion }))
      expect(doc.properties.app.appVersion).toBe(appVersion)
      const saved = await saveDocx(
        doc,
        [{ kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Saved content' }] } }],
        { savedAt: '2026-07-28T08:30:00Z' },
      )
      expect((await parseDocx(saved)).properties.app.appVersion).toBe(appVersion)
    },
  )

  it('omitGeneratorFields drops Application and AppVersion, keeping the Template', async () => {
    const zip = await JSZip.loadAsync(await buildBlankDocx({ omitGeneratorFields: true }))
    const app = await zip.file('docProps/app.xml')!.async('string')
    expect(app).toContain(`<Template>${NEW_DOCUMENT_TEMPLATE}</Template>`)
    expect(app).not.toContain('<Application>')
    expect(app).not.toContain('<AppVersion>')
    // the part stays registered and parses back with no generator fields
    const doc = await parseDocx(await zip.generateAsync({ type: 'nodebuffer' }))
    expect(doc.properties.app).toEqual({ template: NEW_DOCUMENT_TEMPLATE })
  })

  it('lets a caller override the application stamp', async () => {
    const zip = await JSZip.loadAsync(
      await buildBlankDocx({
        createdAt: CREATED,
        application: 'GenOffice Docs',
        appVersion: '9.9.9',
      }),
    )
    const app = await zip.file('docProps/app.xml')!.async('string')
    expect(app).toContain('<Application>GenOffice Docs</Application>')
    expect(app).toContain('<AppVersion>9.9.9</AppVersion>')
  })
})

describe('a new document starts in the current Word layout mode', () => {
  it("writes compatibilityMode 15 and Word's Normal Table style when asked", async () => {
    const bytes = await buildBlankDocx({ wordDefaults: true })
    const zip = await JSZip.loadAsync(bytes)
    expect(await zip.file('word/settings.xml')!.async('string')).toContain(
      'w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"',
    )
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      'PartName="/word/settings.xml"',
    )
    expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).toContain(
      'Target="settings.xml"',
    )
    const styles = await zip.file('word/styles.xml')!.async('string')
    expect(styles).toContain('w:styleId="TableNormal"')
    expect(styles).toContain('<w:left w:w="108" w:type="dxa"/>')

    const parsed = await parseDocx(bytes)
    expect(parsed.compatibilityMode).toBe(15)
  })

  it('carries the current Office theme Word lays a theme-less document out in', async () => {
    const bytes = await buildBlankDocx({ wordDefaults: true, eastAsiaFont: 'Yu Mincho' })
    const zip = await JSZip.loadAsync(bytes)
    const theme = await zip.file('word/theme/theme1.xml')!.async('string')
    expect(theme).toContain('<a:accent1><a:srgbClr val="156082"/></a:accent1>')
    expect(theme).toContain('<a:hlink><a:srgbClr val="467886"/></a:hlink>')
    expect(theme).toContain('<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="Yu Mincho"/>')
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      'PartName="/word/theme/theme1.xml"',
    )
    expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).toContain(
      'Target="theme/theme1.xml"',
    )
    const parsed = await parseDocx(bytes)
    expect(parsed.themeColors).toMatchObject({ accent1: '156082', accent2: 'E97132' })
    expect(parsed.themeFonts).toMatchObject({ major: 'Aptos Display', minor: 'Aptos' })
  })

  it("leaves the converters' blank without a settings part or table style", async () => {
    const zip = await JSZip.loadAsync(await buildBlankDocx())
    expect(zip.file('word/settings.xml')).toBeNull()
    expect(zip.file('word/theme/theme1.xml')).toBeNull()
    expect(await zip.file('[Content_Types].xml')!.async('string')).not.toContain('settings')
    expect(await zip.file('word/styles.xml')!.async('string')).not.toContain('TableNormal')
  })
})

describe('headings, Title and Subtitle of a new document', () => {
  const IDS = [
    'Heading1',
    'Heading2',
    'Heading3',
    'Heading4',
    'Heading5',
    'Heading6',
    'Title',
    'Subtitle',
  ]

  it.each([
    ['with a theme', { wordDefaults: true }],
    ['with a theme and an East Asian font', { wordDefaults: true, eastAsiaFont: 'DengXian' }],
    ['without a theme', {}],
  ])('look as the Styles pane shows them, %s', async (_name, options) => {
    const parsed = await parseDocx(await buildBlankDocx(options))
    const offered = await builtInQuickStyleInfos(parsed.themeColors, parsed.themeFonts)
    for (const id of IDS) expect(parsed.styles.get(id)?.display).toEqual(offered.get(id)?.display)
    expect(parsed.styles.get('Heading1')?.display?.bold).toBeFalsy()
    expect(parsed.styles.get('Heading1')?.display?.color).toMatch(/^(0F4761|104861)$/)
  })

  it('stay the same through a save', async () => {
    const parsed = await parseDocx(await buildBlankDocx({ wordDefaults: true }))
    const heading: SaveBlock = {
      kind: 'generated',
      block: { type: 'heading', level: 1, runs: [{ text: 'Plan' }] },
    }
    const reopened = await parseDocx(await saveDocx(parsed, [heading]))
    for (const id of IDS) expect(reopened.styles.get(id)).toEqual(parsed.styles.get(id))
  })

  it('are black and bold for a converter that opens an existing file', async () => {
    const { styles } = await parseDocx(await buildBlankDocx({ plainHeadings: true }))
    const sizes = [32, 28, 26, 24, 22, 22]
    sizes.forEach((sizeHalfPoints, i) => {
      const display = styles.get(`Heading${i + 1}`)?.display
      expect(display).toMatchObject({ bold: true, sizeHalfPoints })
      expect(display?.color).toBeUndefined()
      expect(display?.fontAscii).toBeUndefined()
    })
    expect(styles.get('Title')?.display?.fontAscii).toBeUndefined()
  })
})
