/** Notes master and handout master: reading, PowerPoint's defaults, placeholder edits, round trip. */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import {
  PAGE_MASTER_PLACEHOLDERS,
  createBlankPptx,
  firstSlideNumber,
  notesPageOrientation,
  notesPageTexts,
  readHandoutSetup,
  setHandoutSetup,
  setNotesPageOrientation,
  defaultNotesPageFrames,
  ensurePageMaster,
  notesPageFrames,
  notesPageSize,
  openPptx,
  pageMasterPath,
  pageMasterPlaceholders,
  parseMasterPart,
  patchSlideXml,
  savePptx,
  setPageMasterPlaceholder,
  setSlideNotes,
} from '../src/index'
import type { TextElement } from '../src/types'

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument'
const CLR_MAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" ' +
  'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
const TREE_OPEN =
  '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' +
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
// kept as it is: nothing here models header/footer flags or extensions
const UNMODELLED =
  '<p:hf hdr="0" dt="0"/><p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}">' +
  '<p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="42"/>' +
  '</p:ext></p:extLst>'

const ph = (id: number, name: string, attrs: string, frame: number[], body = '<a:p/>') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${frame[0]}" y="${frame[1]}"/>` +
  `<a:ext cx="${frame[2]}" cy="${frame[3]}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>${body}</p:txBody></p:sp>`

const NOTES_MASTER =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:notesMaster ${NS}>${TREE_OPEN}` +
  ph(2, 'Header Placeholder 1', 'type="hdr" sz="quarter"', [0, 0, 2945659, 496332]) +
  ph(3, 'Date Placeholder 2', 'type="dt" idx="1"', [3850445, 0, 2945659, 496332]) +
  ph(4, 'Slide Image Placeholder 3', 'type="sldImg" idx="2"', [917575, 744538, 4962525, 3722687]) +
  ph(
    5,
    'Notes Placeholder 4',
    'type="body" sz="quarter" idx="3"',
    [679768, 4715154, 5438140, 4466987],
    '<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Master text</a:t></a:r></a:p>',
  ).replace(/<a:lstStyle>.*?<\/a:lstStyle>/, '<a:lstStyle/>') +
  ph(6, 'Footer Placeholder 5', 'type="ftr" sz="quarter" idx="4"', [0, 9428584, 2945659, 496332]) +
  ph(
    7,
    'Slide Number Placeholder 6',
    'type="sldNum" sz="quarter" idx="5"',
    [3850445, 9428584, 2945659, 496332],
  ) +
  `</p:spTree>${UNMODELLED}</p:cSld>${CLR_MAP}${UNMODELLED.slice(0, UNMODELLED.indexOf('<p:extLst>'))}` +
  '<p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1400" kern="1200"><a:solidFill>' +
  '<a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle>' +
  '</p:notesMaster>'

const HANDOUT_MASTER =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:handoutMaster ${NS}>${TREE_OPEN}` +
  ph(2, 'Header Placeholder 1', 'type="hdr" sz="quarter"', [0, 1, 2946400, 496888]) +
  ph(3, 'Date Placeholder 2', 'type="dt" sz="quarter" idx="1"', [3849688, 1, 2946400, 496888]) +
  ph(4, 'Footer Placeholder 3', 'type="ftr" sz="quarter" idx="2"', [0, 9428163, 2946400, 496887]) +
  ph(
    5,
    'Slide Number Placeholder 4',
    'type="sldNum" sz="quarter" idx="3"',
    [3849688, 9428163, 2946400, 496887],
  ) +
  `</p:spTree>${UNMODELLED}</p:cSld>${CLR_MAP}</p:handoutMaster>`

/** The blank deck with a notes master and a handout master added the way PowerPoint stores them. */
async function deckWithBothMasters(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await createBlankPptx())
  const text = (path: string) => zip.file(path)!.async('string')
  const theme = await text('ppt/theme/theme1.xml')
  const rels = (target: string) =>
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${REL}/theme" Target="${target}"/></Relationships>`
  zip.file('ppt/notesMasters/notesMaster1.xml', NOTES_MASTER)
  zip.file('ppt/notesMasters/_rels/notesMaster1.xml.rels', rels('../theme/theme2.xml'))
  zip.file('ppt/handoutMasters/handoutMaster1.xml', HANDOUT_MASTER)
  zip.file('ppt/handoutMasters/_rels/handoutMaster1.xml.rels', rels('../theme/theme3.xml'))
  zip.file('ppt/theme/theme2.xml', theme)
  zip.file('ppt/theme/theme3.xml', theme)
  zip.file(
    '[Content_Types].xml',
    (await text('[Content_Types].xml')).replace(
      '</Types>',
      `<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="${CT}.presentationml.notesMaster+xml"/>` +
        `<Override PartName="/ppt/handoutMasters/handoutMaster1.xml" ContentType="${CT}.presentationml.handoutMaster+xml"/>` +
        `<Override PartName="/ppt/theme/theme2.xml" ContentType="${CT}.theme+xml"/>` +
        `<Override PartName="/ppt/theme/theme3.xml" ContentType="${CT}.theme+xml"/></Types>`,
    ),
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    (await text('ppt/_rels/presentation.xml.rels')).replace(
      '</Relationships>',
      `<Relationship Id="rId90" Type="${REL}/notesMaster" Target="notesMasters/notesMaster1.xml"/>` +
        `<Relationship Id="rId91" Type="${REL}/handoutMaster" Target="handoutMasters/handoutMaster1.xml"/></Relationships>`,
    ),
  )
  zip.file(
    'ppt/presentation.xml',
    (await text('ppt/presentation.xml'))
      .replace(
        '</p:sldMasterIdLst>',
        '</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId90"/></p:notesMasterIdLst>' +
          '<p:handoutMasterIdLst><p:handoutMasterId r:id="rId91"/></p:handoutMasterIdLst>',
      )
      .replace(/<p:notesSz\b[^>]*\/>/, '<p:notesSz cx="6797675" cy="9926638"/>'),
  )
  return zip.generateAsync({ type: 'uint8array' })
}

const NOTES = 'ppt/notesMasters/notesMaster1.xml'
const HANDOUT = 'ppt/handoutMasters/handoutMaster1.xml'

describe('reading a deck that has both masters', () => {
  it('finds the parts, their placeholders, frames, text style and background', async () => {
    const { archive } = await openPptx(await deckWithBothMasters())
    expect(pageMasterPath(archive, 'notes')).toBe(NOTES)
    expect(pageMasterPath(archive, 'handout')).toBe(HANDOUT)
    expect(notesPageSize(archive)).toEqual({ cx: 6797675, cy: 9926638 })
    expect(pageMasterPlaceholders(archive, 'notes')).toEqual(PAGE_MASTER_PLACEHOLDERS.notes)
    expect(pageMasterPlaceholders(archive, 'handout')).toEqual(PAGE_MASTER_PLACEHOLDERS.handout)

    const notes = parseMasterPart(archive, NOTES)!
    expect(notes.elements.map((e) => e.placeholder)).toEqual([
      'hdr',
      'dt',
      'sldImg',
      'body',
      'ftr',
      'sldNum',
    ])
    const body = notes.elements.find((e) => e.placeholder === 'body') as TextElement
    expect(body.transform.offset).toEqual({ x: 679768, y: 4715154, cx: 5438140, cy: 4466987 })
    // the notes text takes its size from <p:notesStyle>
    expect(body.text!.paragraphs[0]!.runs[0]!.fontSize).toBe(14)
    expect(notes.background).toEqual({ type: 'solid', color: '#FFFFFF' })

    const handout = parseMasterPart(archive, HANDOUT)!
    expect(handout.elements.map((e) => e.placeholder)).toEqual(['hdr', 'dt', 'ftr', 'sldNum'])
    expect(handout.elements[3]!.transform.offset).toEqual({
      x: 3849688,
      y: 9428163,
      cx: 2946400,
      cy: 496887,
    })

    expect(notesPageFrames(archive)).toEqual({
      page: { cx: 6797675, cy: 9926638 },
      slideImage: { x: 917575, y: 744538, cx: 4962525, cy: 3722687 },
      body: { x: 679768, y: 4715154, cx: 5438140, cy: 4466987 },
    })
  })

  it('saves every part byte for byte when nothing was edited', async () => {
    const opened = await openPptx(await deckWithBothMasters())
    const before = new Map(opened.archive.entries)
    const reopened = await openPptx(await savePptx(opened))
    for (const [path, bytes] of before) {
      expect(Buffer.from(reopened.archive.readBytes(path)!).equals(Buffer.from(bytes)), path).toBe(
        true,
      )
    }
  })
})

describe('a deck without the masters', () => {
  it('has none until one is asked for', async () => {
    const { archive } = await openPptx(await createBlankPptx())
    expect(pageMasterPath(archive, 'notes')).toBeNull()
    expect(pageMasterPath(archive, 'handout')).toBeNull()
    expect(pageMasterPlaceholders(archive, 'notes')).toEqual([])
    expect(notesPageFrames(archive)).toBeNull()
    // what the default master would give, without writing it
    const frames = defaultNotesPageFrames(archive)
    expect(pageMasterPath(archive, 'notes')).toBeNull()
    ensurePageMaster(archive, 'notes')
    expect(notesPageFrames(archive)).toEqual(frames)
  })

  it("gets PowerPoint's default masters: parts, own themes, content types, presentation lists", async () => {
    const opened = await openPptx(await createBlankPptx())
    const { archive } = opened
    const before = new Map(archive.entries)
    // the handout master first: the lists still end up in schema order
    expect(ensurePageMaster(archive, 'handout')).toBe(HANDOUT)
    expect(ensurePageMaster(archive, 'notes')).toBe(NOTES)
    expect(ensurePageMaster(archive, 'notes')).toBe(NOTES)

    const pres = archive.readText('ppt/presentation.xml')!
    expect(pres).toMatch(
      /<\/p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="(rId\d+)"\/><\/p:notesMasterIdLst><p:handoutMasterIdLst><p:handoutMasterId r:id="(rId\d+)"\/><\/p:handoutMasterIdLst><p:sldIdLst/,
    )
    const presRels = [...archive.readRels('ppt/presentation.xml').values()]
    expect(presRels.find((r) => r.type.endsWith('/notesMaster'))!.target).toBe(
      'notesMasters/notesMaster1.xml',
    )
    expect(presRels.find((r) => r.type.endsWith('/handoutMaster'))!.target).toBe(
      'handoutMasters/handoutMaster1.xml',
    )

    const types = archive.readText('[Content_Types].xml')!
    expect(types).toContain(
      `PartName="/${NOTES}" ContentType="${CT}.presentationml.notesMaster+xml"`,
    )
    expect(types).toContain(
      `PartName="/${HANDOUT}" ContentType="${CT}.presentationml.handoutMaster+xml"`,
    )
    for (const [part, theme] of [
      [HANDOUT, 'ppt/theme/theme2.xml'],
      [NOTES, 'ppt/theme/theme3.xml'],
    ] as const) {
      const rel = [...archive.readRels(part).values()]
      expect(rel).toHaveLength(1)
      expect(rel[0]).toMatchObject({ target: `../theme/${theme.slice(10)}` })
      expect(rel[0]!.type.endsWith('/theme')).toBe(true)
      expect(types).toContain(`PartName="/${theme}" ContentType="${CT}.theme+xml"`)
      expect(
        Buffer.from(archive.readBytes(theme)!).equals(
          Buffer.from(before.get('ppt/theme/theme1.xml')!),
        ),
      ).toBe(true)
    }

    expect(pageMasterPlaceholders(archive, 'notes')).toEqual(PAGE_MASTER_PLACEHOLDERS.notes)
    expect(pageMasterPlaceholders(archive, 'handout')).toEqual(PAGE_MASTER_PLACEHOLDERS.handout)
    const notesXml = archive.readText(NOTES)!
    expect(notesXml).toContain('<p:ph type="hdr" sz="quarter"/>')
    expect(notesXml).toContain('<p:ph type="dt" idx="1"/>')
    expect(notesXml).toContain('<p:ph type="sldImg" idx="2"/>')
    expect(notesXml).toContain('<p:ph type="body" sz="quarter" idx="3"/>')
    expect(notesXml).toContain('<p:ph type="sldNum" sz="quarter" idx="5"/>')
    expect(notesXml).toContain('<p:notesStyle>')
    expect(archive.readText(HANDOUT)).toContain('<p:ph type="sldNum" sz="quarter" idx="3"/>')
    expect(archive.readText(HANDOUT)).not.toContain('notesStyle')

    // a 16:9 slide fills the slide image frame; the notes sit under it
    expect(notesPageFrames(archive)).toEqual({
      page: { cx: 6858000, cy: 9144000 },
      slideImage: { x: 685800, y: 1143000, cx: 5486400, cy: 3086100 },
      body: { x: 685800, y: 4400550, cx: 5486400, cy: 3600450 },
    })

    // nothing that was there is touched except the two registries
    for (const [path, bytes] of before) {
      if (
        path === 'ppt/presentation.xml' ||
        path === 'ppt/_rels/presentation.xml.rels' ||
        path === '[Content_Types].xml'
      )
        continue
      expect(Buffer.from(archive.readBytes(path)!).equals(Buffer.from(bytes)), path).toBe(true)
    }

    const reopened = await openPptx(await savePptx(opened))
    expect(parseMasterPart(reopened.archive, NOTES)!.elements).toHaveLength(6)
    expect(parseMasterPart(reopened.archive, HANDOUT)!.elements).toHaveLength(4)
  })

  it('gets the full notes master when the first notes are typed', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(setSlideNotes(opened, 0, 'hello')).toBe(true)
    expect(pageMasterPlaceholders(opened.archive, 'notes')).toEqual(PAGE_MASTER_PLACEHOLDERS.notes)
    const rels = [...opened.archive.readRels('ppt/notesSlides/notesSlide1.xml').values()]
    expect(rels.find((r) => r.type.endsWith('/notesMaster'))!.target).toBe(
      '../notesMasters/notesMaster1.xml',
    )
  })
})

describe('a deck that has only one of the two', () => {
  it('keeps the one it has and registers the other in schema order', async () => {
    for (const [have, add] of [
      ['notes', 'handout'],
      ['handout', 'notes'],
    ] as const) {
      const opened = await openPptx(await createBlankPptx())
      const { archive } = opened
      const first = ensurePageMaster(archive, have)!
      const firstBytes = archive.readBytes(first)
      ensurePageMaster(archive, add)
      expect(archive.readBytes(first)).toBe(firstBytes)
      expect(archive.readText('ppt/presentation.xml')).toMatch(
        /<\/p:sldMasterIdLst><p:notesMasterIdLst>.*?<\/p:notesMasterIdLst><p:handoutMasterIdLst>.*?<\/p:handoutMasterIdLst><p:sldIdLst/,
      )
      const reopened = await openPptx(await savePptx(opened))
      expect(pageMasterPath(reopened.archive, 'notes')).toBe(NOTES)
      expect(pageMasterPath(reopened.archive, 'handout')).toBe(HANDOUT)
    }
  })

  it('gives notes slides that lost their master the new one, and leaves linked ones alone', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { archive } = opened
    setSlideNotes(opened, 0, 'kept')
    const slideRels = 'ppt/notesSlides/_rels/notesSlide1.xml.rels'
    const put = (path: string, text: string) => archive.entries.set(path, Buffer.from(text))
    const noMasterRel = (xml: string) => xml.replace(/<Relationship [^>]*notesMaster[^>]*\/>/, '')
    // the deck loses its notes master: part, registration and the notes slide's link
    archive.entries.delete(NOTES)
    archive.entries.delete('ppt/notesMasters/_rels/notesMaster1.xml.rels')
    put(
      'ppt/presentation.xml',
      archive
        .readText('ppt/presentation.xml')!
        .replace(/<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/, ''),
    )
    put(
      'ppt/_rels/presentation.xml.rels',
      noMasterRel(archive.readText('ppt/_rels/presentation.xml.rels')!),
    )
    put(slideRels, noMasterRel(archive.readText(slideRels)!))
    expect(pageMasterPath(archive, 'notes')).toBeNull()

    expect(ensurePageMaster(archive, 'notes')).toBe(NOTES)
    const rels = [...archive.readRels('ppt/notesSlides/notesSlide1.xml').values()].filter((r) =>
      r.type.endsWith('/notesMaster'),
    )
    expect(rels.map((r) => r.target)).toEqual(['../notesMasters/notesMaster1.xml'])

    const after = archive.readText(slideRels)
    ensurePageMaster(archive, 'handout')
    expect(archive.readText(slideRels)).toBe(after)
  })
})

describe('editing a master', () => {
  it('hides a placeholder by removing its shape and shows it again at its default frame', async () => {
    const opened = await openPptx(await deckWithBothMasters())
    const { archive } = opened
    const before = archive.readText(NOTES)!
    const handoutBefore = archive.readBytes(HANDOUT)!

    expect(setPageMasterPlaceholder(archive, 'notes', 'ftr', false)).toBe(true)
    expect(setPageMasterPlaceholder(archive, 'notes', 'ftr', false)).toBe(false)
    expect(pageMasterPlaceholders(archive, 'notes')).toEqual([
      'hdr',
      'dt',
      'sldImg',
      'body',
      'sldNum',
    ])
    const footer = /<p:sp>(?:(?!<\/p:sp>)[\s\S])*type="ftr"[\s\S]*?<\/p:sp>/.exec(before)![0]
    expect(archive.readText(NOTES)).toBe(before.replace(footer, ''))

    expect(setPageMasterPlaceholder(archive, 'notes', 'ftr', true)).toBe(true)
    const after = archive.readText(NOTES)!
    expect(pageMasterPlaceholders(archive, 'notes')).toEqual(PAGE_MASTER_PLACEHOLDERS.notes)
    expect(after).toContain('<p:cNvPr id="8" name="Footer Placeholder 7"/>')
    expect(after).toContain('<p:ph type="ftr" sz="quarter" idx="4"/>')
    // everything else, modelled or not, is where it was
    const added = /<p:sp><p:nvSpPr><p:cNvPr id="8"[\s\S]*?<\/p:sp>/.exec(after)![0]
    expect(after.replace(added, '')).toBe(before.replace(footer, ''))
    expect(archive.readBytes(HANDOUT)).toBe(handoutBefore)

    // a placeholder the master cannot have
    expect(setPageMasterPlaceholder(archive, 'handout', 'body', true)).toBe(false)
    expect(setPageMasterPlaceholder(archive, 'handout', 'dt', false)).toBe(true)
    expect(pageMasterPlaceholders(archive, 'handout')).toEqual(['hdr', 'ftr', 'sldNum'])

    // saving twice writes the same parts both times
    const once = await openPptx(await savePptx(opened))
    const reopened = await openPptx(await savePptx(once))
    for (const [path, bytes] of once.archive.entries) {
      const again = Buffer.from(reopened.archive.readBytes(path)!)
      expect(again.equals(Buffer.from(bytes)), path).toBe(true)
    }
    expect(pageMasterPlaceholders(reopened.archive, 'notes')).toEqual(
      PAGE_MASTER_PLACEHOLDERS.notes,
    )
    expect(reopened.archive.readText(NOTES)).toContain('<p:hf hdr="0" dt="0"/>')
  })

  it('moves a placeholder with the rest of the part passing through', async () => {
    const opened = await openPptx(await deckWithBothMasters())
    const { archive } = opened
    const before = archive.readText(NOTES)!
    const master = parseMasterPart(archive, NOTES)!
    const body = master.elements.find((e) => e.placeholder === 'body')!
    body.transform = {
      ...body.transform,
      offset: { x: 500000, y: 5000000, cx: 5800000, cy: 4000000 },
    }
    body.dirtyTransform = true
    const after = patchSlideXml(master)
    expect(after).toContain('<a:off x="500000" y="5000000"/><a:ext cx="5800000" cy="4000000"/>')
    // only the moved shape is rewritten
    const withoutBody = (xml: string) =>
      xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*type="body"[\s\S]*?<\/p:sp>/, '')
    expect(withoutBody(after)).toBe(withoutBody(before))
    expect(withoutBody(after)).not.toBe(after)
    archive.entries.set(NOTES, Buffer.from(after, 'utf8'))
    const reopened = await openPptx(await savePptx(opened))
    expect(notesPageFrames(reopened.archive)!.body).toEqual({
      x: 500000,
      y: 5000000,
      cx: 5800000,
      cy: 4000000,
    })
    expect(reopened.archive.readText(HANDOUT)).toBe(HANDOUT_MASTER)
  })
})

describe("a slide's notes page header, date, footer and page number", () => {
  const NOTES_SLIDE = 'ppt/notesSlides/notesSlide1.xml'
  const furniture = (extra = '') =>
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Header Placeholder 3"/><p:cNvSpPr/><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Q3 &amp; Q4</a:t></a:r></a:p></p:txBody></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Footer Placeholder 4"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" sz="quarter" idx="4"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="3000" cy="400"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="900"/><a:t>Internal</a:t></a:r></a:p></p:txBody></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="6" name="Slide Number Placeholder 5"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" sz="quarter" idx="5"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>99</a:t></a:fld></a:p></p:txBody></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="7" name="Date Placeholder 6"/><p:cNvSpPr/><p:nvPr><p:ph type="dt" idx="1"/></p:nvPr></p:nvSpPr>' +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${extra}</a:p></p:txBody></p:sp>`

  async function deck(extra?: string) {
    const opened = await openPptx(await deckWithBothMasters())
    setSlideNotes(opened, 0, 'note')
    const xml = opened.archive.readText(NOTES_SLIDE)!
    opened.archive.entries.set(
      NOTES_SLIDE,
      Buffer.from(xml.replace('</p:spTree>', `${furniture(extra)}</p:spTree>`)),
    )
    return opened
  }

  it("reads each placeholder's text, placed and styled by the master unless the notes slide says so", async () => {
    const { archive } = await deck()
    expect(notesPageTexts(archive, NOTES_SLIDE, 7)).toEqual([
      // the master's frame, alignment and size
      {
        type: 'hdr',
        box: { x: 0, y: 0, cx: 2945659, cy: 496332 },
        text: 'Q3 & Q4',
        align: 'l',
        anchor: 't',
        sizePt: 12,
      },
      // its own frame, alignment, anchor and size
      {
        type: 'ftr',
        box: { x: 100, y: 200, cx: 3000, cy: 400 },
        text: 'Internal',
        align: 'ctr',
        anchor: 'ctr',
        sizePt: 9,
      },
      // the field shows the slide's number, not the text saved with it
      {
        type: 'sldNum',
        box: { x: 3850445, y: 9428584, cx: 2945659, cy: 496332 },
        text: '7',
        align: 'l',
        anchor: 't',
        sizePt: 12,
      },
    ])
    // an empty date placeholder shows nothing; a slide without notes has no page furniture
    expect(notesPageTexts(archive, null, 1)).toEqual([])
    expect(notesPageTexts(archive, 'ppt/notesSlides/none.xml', 1)).toEqual([])
  })

  it('shows a date as the file has it, and only the placeholders the notes slide has', async () => {
    const { archive } = await deck(
      '<a:fld id="{B}" type="datetime1"><a:rPr lang="en-US"/><a:t>11/28/26</a:t></a:fld>',
    )
    expect(notesPageTexts(archive, NOTES_SLIDE, 1).map((t) => [t.type, t.text])).toEqual([
      ['hdr', 'Q3 & Q4'],
      ['dt', '11/28/26'],
      ['ftr', 'Internal'],
      ['sldNum', '1'],
    ])
    // notes made here carry what the master's <p:hf> leaves on and has text for: the page number
    const plain = await openPptx(await deckWithBothMasters())
    setSlideNotes(plain, 0, 'note')
    expect(notesPageTexts(plain.archive, NOTES_SLIDE, 1).map((t) => [t.type, t.text])).toEqual([
      ['sldNum', '1'],
    ])
  })

  it('needs a frame of its own when the deck has no notes master', async () => {
    const opened = await deck()
    opened.archive.entries.delete(NOTES)
    opened.archive.entries.set(
      'ppt/_rels/presentation.xml.rels',
      Buffer.from(
        opened.archive
          .readText('ppt/_rels/presentation.xml.rels')!
          .replace(/<Relationship [^>]*notesMaster[^>]*\/>/, ''),
      ),
    )
    expect(notesPageTexts(opened.archive, NOTES_SLIDE, 1).map((t) => t.type)).toEqual(['ftr'])
  })

  it('reads the number the first slide carries', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(firstSlideNumber(opened.archive)).toBe(1)
    const pres = opened.archive.readText('ppt/presentation.xml')!
    opened.archive.entries.set(
      'ppt/presentation.xml',
      Buffer.from(pres.replace('<p:presentation ', '<p:presentation firstSlideNum="5" ')),
    )
    expect(firstSlideNumber(opened.archive)).toBe(5)
  })
})

describe('handout setup', () => {
  it('turns the page: both masters keep their shares, the slide image its proportions', async () => {
    const opened = await openPptx(await deckWithBothMasters())
    const { archive } = opened
    expect(readHandoutSetup(opened)).toEqual({ slidesPerPage: null, orientation: 'portrait' })
    const slideBefore = archive.readBytes('ppt/slides/slide1.xml')

    expect(setHandoutSetup(opened, { orientation: 'landscape' })).toBe(true)
    expect(setHandoutSetup(opened, { orientation: 'landscape' })).toBe(false)
    expect(notesPageSize(archive)).toEqual({ cx: 9926638, cy: 6797675 })
    expect(notesPageOrientation(archive)).toBe('landscape')
    const frames = notesPageFrames(archive)!
    // the notes: the same share of the turned page
    expect(frames.body!.x / 9926638).toBeCloseTo(679768 / 6797675, 5)
    expect(frames.body!.cy / 6797675).toBeCloseTo(4466987 / 9926638, 5)
    // the slide image: the slide's 16:9, centred in its share
    const image = frames.slideImage!
    expect(image.cx / image.cy).toBeCloseTo(16 / 9, 2)
    expect(image.y + image.cy).toBeLessThanOrEqual(
      Math.round(((744538 + 3722687) / 9926638) * 6797675) + 1,
    )
    const handout = parseMasterPart(archive, HANDOUT)!
    expect(handout.elements[3]!.transform.offset.x).toBe(Math.round((3849688 * 9926638) / 6797675))
    // nothing but the page size and the frames moved
    const strip = (xml: string) => xml.replace(/<a:(off|ext) [^>]*\/>/g, '')
    expect(strip(archive.readText(NOTES)!)).toBe(strip(NOTES_MASTER))
    expect(strip(archive.readText(HANDOUT)!)).toBe(strip(HANDOUT_MASTER))
    expect(archive.readBytes('ppt/slides/slide1.xml')).toBe(slideBefore)

    // and back: the frames return to within a rounding step
    expect(setNotesPageOrientation(archive, 'portrait')).toBe(true)
    const back = notesPageFrames(archive)!
    expect(Math.abs(back.body!.x - 679768)).toBeLessThanOrEqual(2)
    expect(Math.abs(back.body!.cy - 4466987)).toBeLessThanOrEqual(2)

    const reopened = await openPptx(await savePptx(opened))
    expect(readHandoutSetup(reopened).orientation).toBe('portrait')
  })

  it('turns the page of a deck that has neither master: only the page size changes', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = new Map(opened.archive.entries)
    expect(setHandoutSetup(opened, { orientation: 'landscape' })).toBe(true)
    expect(notesPageSize(opened.archive)).toEqual({ cx: 9144000, cy: 6858000 })
    for (const [path, bytes] of before) {
      if (path !== 'ppt/presentation.xml') expect(opened.archive.readBytes(path), path).toBe(bytes)
    }
    // the default master made afterwards is laid out on the turned page
    ensurePageMaster(opened.archive, 'notes')
    const body = notesPageFrames(opened.archive)!.body!
    expect(body.x + body.cx).toBeLessThanOrEqual(9144000)
    expect(body.y + body.cy).toBeLessThanOrEqual(6858000)
  })

  it('reads slides per page from print properties a file has, and never writes them', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(readHandoutSetup(opened).slidesPerPage).toBeNull()
    const pres = 'ppt/presProps.xml'
    opened.archive.entries.set(
      pres,
      Buffer.from(
        '<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
          '<p:prnPr prnWhat="handouts3" clrMode="gray"/><p:showPr loop="1"/></p:presentationPr>',
      ),
    )
    if (
      ![...opened.archive.readRels('ppt/presentation.xml').values()].some((r) =>
        r.type.endsWith('/presProps'),
      )
    ) {
      opened.archive.entries.set(
        'ppt/_rels/presentation.xml.rels',
        Buffer.from(
          opened.archive
            .readText('ppt/_rels/presentation.xml.rels')!
            .replace(
              '</Relationships>',
              '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/></Relationships>',
            ),
        ),
      )
    }
    expect(readHandoutSetup(opened).slidesPerPage).toBe(3)
    // turning the page leaves the print properties byte for byte
    const before = opened.archive.readBytes(pres)
    expect(setHandoutSetup(opened, { orientation: 'landscape' })).toBe(true)
    expect(opened.archive.readBytes(pres)).toBe(before)
    const reopened = await openPptx(await savePptx(opened))
    expect(readHandoutSetup(reopened)).toEqual({ slidesPerPage: 3, orientation: 'landscape' })
    expect(Buffer.from(reopened.archive.readBytes(pres)!).equals(Buffer.from(before!))).toBe(true)
  })
})
