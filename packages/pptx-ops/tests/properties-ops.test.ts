import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  parseReadOnlyRecommended,
  readReadOnlyRecommended,
  savePptx,
  writeReadOnlyRecommendedXml,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { patchAppContentsXml, readDeckContents, readDeckProperties } from '../src/ops/index'
import { slideTitle } from '../src/ops/properties-ops'

const ROOT =
  '<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'

describe('setReadOnlyRecommended', () => {
  it('writes the presProps extension and reads it back after a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(readReadOnlyRecommended(opened)).toBe(false)
    expect(runTxn(opened, { ops: [{ op: 'setReadOnlyRecommended', on: true }] }).applied).toBe(true)
    const saved = await openPptx(await savePptx(opened))
    expect(readReadOnlyRecommended(saved)).toBe(true)
    const again = runTxn(saved, { ops: [{ op: 'setReadOnlyRecommended', on: true }] })
    expect(again.applied).toBe(false)
    expect(runTxn(saved, { ops: [{ op: 'setReadOnlyRecommended', on: false }] }).applied).toBe(true)
    expect(readReadOnlyRecommended(await openPptx(await savePptx(saved)))).toBe(false)
  })

  it('keeps the other extensions and the show properties of presProps', () => {
    const other =
      '<p:ext uri="{E76CE94A-603C-4142-B9EB-6D1370010A27}"><p14:discardImageEditData val="0"/></p:ext>'
    const xml = `${ROOT}><p:showPr loop="1"/><p:extLst>${other}</p:extLst></p:presentationPr>`
    const on = writeReadOnlyRecommendedXml(xml, true)
    expect(on).toContain('<p:showPr loop="1"/>')
    expect(on).toContain(other)
    expect(on).toContain(
      '<p:ext uri="{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}"><p1710:readonlyRecommended' +
        ' xmlns:p1710="http://schemas.microsoft.com/office/powerpoint/2017/10/main" val="1"/></p:ext></p:extLst>',
    )
    expect(parseReadOnlyRecommended(on)).toBe(true)
    expect(writeReadOnlyRecommendedXml(on, false)).toBe(xml)
  })

  it('opens a self-closed root, and drops the list it added', () => {
    const on = writeReadOnlyRecommendedXml(`${ROOT}/>`, true)
    expect(on.endsWith('</p:extLst></p:presentationPr>')).toBe(true)
    expect(writeReadOnlyRecommendedXml(on, false)).toBe(`${ROOT}></p:presentationPr>`)
    expect(parseReadOnlyRecommended(on.replace('val="1"', 'val="0"'))).toBe(false)
  })
})

describe('setProperties', () => {
  it('sets summary and custom properties, creating the custom part with its relationship', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(opened.archive.has('docProps/custom.xml')).toBe(false)
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setProperties',
          core: { title: 'Q3 <review>', keywords: 'a, b' },
          app: { company: 'Acme', manager: 'Lee' },
          custom: { Checked: true, Count: 3, Owner: 'Kim', Due: '2026-12-01' },
          customKinds: { Due: 'date' },
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const saved = await openPptx(await savePptx(opened))
    const props = readDeckProperties(saved)
    expect(props.core.title).toBe('Q3 <review>')
    expect(props.core.keywords).toBe('a, b')
    expect(props.app).toMatchObject({ company: 'Acme', manager: 'Lee' })
    expect(props.custom).toEqual([
      { name: 'Checked', value: 'true', kind: 'bool' },
      { name: 'Count', value: '3', kind: 'number' },
      { name: 'Owner', value: 'Kim', kind: 'text' },
      { name: 'Due', value: '2026-12-01T00:00:00Z', kind: 'date' },
    ])
    expect(saved.archive.readText('[Content_Types].xml')).toContain('/docProps/custom.xml')
    expect(saved.archive.readText('_rels/.rels')).toContain('Target="docProps/custom.xml"')
    expect(saved.archive.readText('docProps/custom.xml')).toContain('<vt:filetime>')
  })

  it('removes a property with null, and refuses a change that changes nothing', async () => {
    const opened = await openPptx(await createBlankPptx())
    runTxn(opened, { ops: [{ op: 'setProperties', core: { subject: 'S' }, custom: { A: 'x' } }] })
    const same = runTxn(opened, { ops: [{ op: 'setProperties', core: { subject: 'S' } }] })
    expect(same.applied).toBe(false)
    const gone = runTxn(opened, {
      ops: [{ op: 'setProperties', core: { subject: null }, custom: { A: null } }],
    })
    expect(gone.applied).toBe(true)
    const props = readDeckProperties(opened)
    expect(props.core.subject).toBeUndefined()
    expect(props.custom).toEqual([])
    const bad = runTxn(opened, { ops: [{ op: 'setProperties', core: { nope: 'x' } }] })
    expect(bad.failures![0]!.error).toContain('unknown core property')
  })
})

describe('the Content tab and Hyperlink base', () => {
  const VT = 'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"'
  const APP = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ${VT}>`
  const pair = (heading: string, n: number) =>
    `<vt:variant><vt:lpstr>${heading}</vt:lpstr></vt:variant><vt:variant><vt:i4>${n}</vt:i4></vt:variant>`
  const contents = { fonts: ['Arial'], themes: ['Office Theme'], titles: ['A & B', 'Two'] }

  it('lists the fonts, the theme and a title per slide, an untitled slide by its stand-in', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(runTxn(opened, { ops: [{ op: 'addBlankSlide', target: { slide: 0 } }] }).applied).toBe(
      true,
    )
    const { contents: now } = readDeckProperties(opened)
    expect(now.titles).toEqual(['PowerPoint Presentation', 'PowerPoint Presentation'])
    const shape = (type: string, text: string) =>
      `<p:sp><p:nvSpPr><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:txBody>${text}</p:txBody></p:sp>`
    const run = (text: string) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`
    expect(
      slideTitle(
        shape('body', `<a:p>${run('Not this')}</a:p>`) +
          shape(
            'ctrTitle',
            `<a:p>${run('Plan &amp; ')}${run('budget')}</a:p><a:p>${run('2027')}</a:p>`,
          ),
      ),
    ).toBe('Plan & budget 2027')
    expect(slideTitle(shape('title', '<a:p><a:endParaRPr/></a:p>'))).toBe('')
    expect(now.themes).toHaveLength(1)
    expect(now.fonts).toEqual(readDeckContents(opened).fonts)
  })

  it('writes HyperlinkBase and brings HeadingPairs and TitlesOfParts in line with the deck', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = runTxn(opened, {
      ops: [{ op: 'setProperties', app: { hyperlinkBase: 'https://example.com/docs/' } }],
    })
    expect(r.failures ?? []).toEqual([])
    const saved = await openPptx(await savePptx(opened))
    const app = saved.archive.readText('docProps/app.xml')!
    expect(app).toContain('<HyperlinkBase>https://example.com/docs/</HyperlinkBase>')
    expect(readDeckProperties(saved).app.hyperlinkBase).toBe('https://example.com/docs/')
    const now = readDeckContents(saved)
    expect(app).toContain(pair('Slide Titles', now.titles.length))
    expect(app).toContain(pair('Theme', now.themes.length))
    const listed = now.fonts.length + now.themes.length + now.titles.length
    expect(app).toContain(`<vt:vector size="${listed}" baseType="lpstr">`)
    expect(app.indexOf('<HeadingPairs>')).toBeLessThan(app.indexOf('<TitlesOfParts>'))
    expect(app.indexOf('<TitlesOfParts>')).toBeLessThan(app.indexOf('<HyperlinkBase>'))
    const cleared = runTxn(saved, { ops: [{ op: 'setProperties', app: { hyperlinkBase: null } }] })
    expect(cleared.applied).toBe(true)
    expect(saved.archive.readText('docProps/app.xml')).not.toContain('HyperlinkBase')
  })

  it('rewrites its three groups and keeps the entries of any other group', () => {
    const before =
      `${APP}<HeadingPairs><vt:vector size="8" baseType="variant">${pair('Fonts Used', 2)}${pair('Theme', 1)}` +
      `${pair('Slide Titles', 1)}${pair('Custom Shows', 1)}</vt:vector></HeadingPairs>` +
      '<TitlesOfParts><vt:vector size="5" baseType="lpstr"><vt:lpstr>Old</vt:lpstr><vt:lpstr>Older</vt:lpstr>' +
      '<vt:lpstr>Was</vt:lpstr><vt:lpstr>Stale</vt:lpstr><vt:lpstr>Show 1</vt:lpstr></vt:vector></TitlesOfParts>' +
      '<Company>Acme</Company></Properties>'
    const after = patchAppContentsXml(before, contents)
    expect(after).toContain(
      `<vt:vector size="8" baseType="variant">${pair('Fonts Used', 1)}${pair('Theme', 1)}` +
        `${pair('Slide Titles', 2)}${pair('Custom Shows', 1)}</vt:vector>`,
    )
    expect(after).toContain(
      '<vt:vector size="5" baseType="lpstr"><vt:lpstr>Arial</vt:lpstr><vt:lpstr>Office Theme</vt:lpstr>' +
        '<vt:lpstr>A &amp; B</vt:lpstr><vt:lpstr>Two</vt:lpstr><vt:lpstr>Show 1</vt:lpstr></vt:vector>',
    )
    expect(after).toContain('<Company>Acme</Company>')
    expect(patchAppContentsXml(after, contents)).toBe(after)
  })

  it('leaves headings it cannot tell apart, and a part with no vt namespace, as they are', () => {
    const other =
      `${APP}<HeadingPairs><vt:vector size="2" baseType="variant">${pair('Titel', 1)}</vt:vector></HeadingPairs>` +
      '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Eins</vt:lpstr></vt:vector></TitlesOfParts></Properties>'
    expect(patchAppContentsXml(other, contents)).toBe(other)
    const bare = '<Properties xmlns="urn:x"><Company>Acme</Company></Properties>'
    expect(patchAppContentsXml(bare, contents)).toBe(bare)
  })
})

describe('setFont lang / noProof', () => {
  it('marks every run with the language and the no-proofing flag', async () => {
    const opened = await openPptx(await createBlankPptx())
    const made = runTxn(opened, {
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: 914400, y: 914400, cx: 4000000, cy: 1600000 },
          paragraphs: [{ runs: [{ text: 'Bonjour' }] }],
        },
      ],
    })
    expect(made.failures ?? []).toEqual([])
    const el = { id: made.records![0]!.created![0]! }
    const r = runTxn(opened, {
      ops: [
        { op: 'setFont', target: { slide: 0, el: el.id }, font: { lang: 'fr-FR', noProof: true } },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const saved = await openPptx(await savePptx(opened))
    const xml = saved.archive.readText('ppt/slides/slide1.xml')!
    expect(xml).toMatch(/<a:rPr[^>]*\blang="fr-FR"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bnoProof="1"/)
    const run = saved.deck.slides[0]!.elements.flatMap((e) =>
      e.type === 'text' ? e.text.paragraphs : [],
    )
      .flatMap((p) => p.runs)
      .find((x) => x.text === 'Bonjour')!
    expect(run.lang).toBe('fr-FR')
    expect(run.noProof).toBe(true)

    const textId = saved.deck.slides[0]!.elements.find((e) => e.type === 'text')!.id
    runTxn(saved, {
      ops: [{ op: 'setFont', target: { slide: 0, el: textId }, font: { noProof: false } }],
    })
    const cleared = (await openPptx(await savePptx(saved))).archive.readText(
      'ppt/slides/slide1.xml',
    )!
    expect(cleared).toMatch(/<a:rPr[^>]*\bnoProof="0"/)
    const bad = runTxn(saved, {
      ops: [{ op: 'setFont', target: { slide: 0, el: textId }, font: { lang: 'not a tag' } }],
    })
    expect(bad.failures![0]!.error).toContain('language tag')
  })
})
