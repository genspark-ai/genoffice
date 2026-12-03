import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addElement,
  copySlide,
  createBlankPptx,
  duplicateSlide,
  getElementActions,
  getElementLink,
  getSlideActions,
  groupElements,
  openPptx,
  pasteSlide,
  readActionSoundBytes,
  readCustomShows,
  savePptx,
  setCustomShows,
  setElementActions,
  setElementLink,
} from '../src/index'

const schemaGate = xmllintAvailable() || !!process.env.CI
const OFF = { x: 914400, y: 914400, cx: 914400, cy: 914400 }

function wav(): Uint8Array {
  const buf = Buffer.alloc(44 + 16)
  buf.write('RIFF', 0)
  buf.writeUInt32LE(36 + 16, 4)
  buf.write('WAVEfmt ', 8)
  buf.writeUInt32LE(16, 16)
  buf.writeUInt16LE(1, 20)
  buf.writeUInt16LE(1, 22)
  buf.writeUInt32LE(8000, 24)
  buf.writeUInt32LE(16000, 28)
  buf.writeUInt16LE(2, 32)
  buf.writeUInt16LE(16, 34)
  buf.write('data', 36)
  buf.writeUInt32LE(16, 40)
  return new Uint8Array(buf)
}

async function deckWithRect() {
  const opened = await openPptx(await createBlankPptx())
  const el = addElement(opened.deck.slides[0]!, { kind: 'actionButtonForwardNext', offset: OFF })
  return { opened, id: el.id }
}

const slideXml = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string')

describe('setElementActions', () => {
  it('writes click and mouse-over as hlinkClick and hlinkHover with ppaction targets', async () => {
    const { opened, id } = await deckWithRect()
    const slide = setElementActions(opened, 0, id, {
      click: { link: { kind: 'action', action: 'nextslide' }, highlight: true },
      hover: { link: { kind: 'action', action: 'endshow' } },
    })
    expect(slide).not.toBeNull()
    const saved = await savePptx(opened)
    const xml = await slideXml(saved)
    expect(xml).toMatch(
      /<a:hlinkClick [^>]*r:id="" action="ppaction:\/\/hlinkshowjump\?jump=nextslide" highlightClick="1"\/><a:hlinkHover [^>]*action="ppaction:\/\/hlinkshowjump\?jump=endshow"\/>/,
    )
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    const last = reopened.deck.slides[0]!.elements.at(-1)!
    expect(getElementActions(reopened, 0, last.id)).toEqual({
      click: { link: { kind: 'action', action: 'nextslide' }, highlight: true },
      hover: { link: { kind: 'action', action: 'endshow' } },
    })
  })

  it('embeds the sound as an audio part and a sound alone is a noaction click', async () => {
    const { opened, id } = await deckWithRect()
    setElementActions(opened, 0, id, {
      click: { link: null, sound: { name: 'ding.wav', bytes: wav() } },
    })
    const saved = await savePptx(opened)
    const xml = await slideXml(saved)
    expect(xml).toMatch(
      /<a:hlinkClick [^>]*r:id="" action="ppaction:\/\/noaction"><a:snd r:embed="rId\d+" name="ding.wav"\/><\/a:hlinkClick>/,
    )
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    const last = reopened.deck.slides[0]!.elements.at(-1)!
    const { click } = getElementActions(reopened, 0, last.id)
    expect(click?.link).toBeNull()
    expect(click?.sound?.name).toBe('ding.wav')
    expect(readActionSoundBytes(reopened, 0, click!.sound!.rId)).toEqual(wav())
    expect(getElementLink(reopened, 0, last.id)).toBeNull()
  })

  it('keeps the sound when only the target changes, and drops its part with the action', async () => {
    const { opened, id } = await deckWithRect()
    let slide = setElementActions(opened, 0, id, {
      click: { link: null, sound: { name: 'ding.wav', bytes: wav() } },
    })!
    let el = slide.elements.at(-1)!
    slide = setElementActions(opened, 0, el.id, {
      click: { link: { kind: 'url', url: 'https://example.com/' }, sound: 'keep' },
    })!
    el = slide.elements.at(-1)!
    const kept = getElementActions(opened, 0, el.id).click!
    expect(kept.link).toEqual({ kind: 'url', url: 'https://example.com/' })
    expect(kept.sound?.name).toBe('ding.wav')
    const audio = () => [...opened.archive.entries.keys()].filter((p) => p.endsWith('.wav'))
    expect(audio()).toHaveLength(1)

    slide = setElementActions(opened, 0, el.id, { click: null })!
    expect(getElementActions(opened, 0, slide.elements.at(-1)!.id)).toEqual({})
    expect(audio()).toHaveLength(0)
    expect(slide.elements.at(-1)!.anchor.originalXml).not.toContain('hlinkClick')
  })

  it('leaves the side that is not named alone', async () => {
    const { opened, id } = await deckWithRect()
    let slide = setElementActions(opened, 0, id, {
      click: { link: { kind: 'slide', slideIndex: 0 } },
      hover: { link: null, highlight: true },
    })!
    slide = setElementActions(opened, 0, slide.elements.at(-1)!.id, { click: null })!
    expect(getElementActions(opened, 0, slide.elements.at(-1)!.id)).toEqual({
      hover: { link: null, highlight: true },
    })
  })

  it('an action with nothing in it is removed', async () => {
    const { opened, id } = await deckWithRect()
    const slide = setElementActions(opened, 0, id, { click: { link: null } })!
    expect(slide.elements.at(-1)!.anchor.originalXml).not.toContain('hlinkClick')
  })

  it('reports an action it does not follow and keeps it when the other side is set', async () => {
    const { opened, id } = await deckWithRect()
    const el = opened.deck.slides[0]!.elements.find((e) => e.id === id)!
    el.anchor.originalXml = el.anchor.originalXml.replace(
      /<p:cNvPr\b[^>]*[^/]>/,
      '$&<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="ppaction://macro?name=Go"/>',
    )
    expect(getElementActions(opened, 0, id).click).toEqual({
      link: null,
      other: 'ppaction://macro?name=Go',
    })
    const slide = setElementActions(opened, 0, id, {
      hover: { link: { kind: 'action', action: 'firstslide' } },
    })!
    const xml = slide.elements.at(-1)!.anchor.originalXml
    expect(xml).toContain('ppaction://macro?name=Go')
    expect(xml.indexOf('hlinkClick')).toBeLessThan(xml.indexOf('hlinkHover'))
  })

  it('lists the actions of group members for the show', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const a = addElement(slide, { kind: 'rect', offset: OFF })
    const b = addElement(slide, { kind: 'rect', offset: { ...OFF, x: 3000000 } })
    const withAction = setElementActions(opened, 0, a.id, {
      hover: { link: { kind: 'action', action: 'lastslide' } },
    })!
    const ids = withAction.elements.slice(-2).map((e) => e.id)
    expect(b).toBeTruthy()
    const grouped = groupElements(opened, 0, ids)
    expect(grouped).not.toBeNull()
    const actions = getSlideActions(opened, 0)
    expect(actions).toHaveLength(1)
    expect(actions[0]!.hover?.link).toEqual({ kind: 'action', action: 'lastslide' })
  })
})

describe('setElementLink on an object with Action Settings', () => {
  it('replaces the target and keeps the sound, the highlight and the mouse-over action', async () => {
    const { opened, id } = await deckWithRect()
    let slide = setElementActions(opened, 0, id, {
      click: {
        link: { kind: 'action', action: 'nextslide' },
        sound: { name: 'ding.wav', bytes: wav() },
        highlight: true,
      },
      hover: { link: { kind: 'action', action: 'endshow' } },
    })!
    slide = setElementLink(opened, 0, slide.elements.at(-1)!.id, {
      kind: 'url',
      url: 'https://example.com/',
    })!
    let actions = getElementActions(opened, 0, slide.elements.at(-1)!.id)
    expect(actions.click?.link).toEqual({ kind: 'url', url: 'https://example.com/' })
    expect(actions.click?.sound?.name).toBe('ding.wav')
    expect(actions.click?.highlight).toBe(true)
    expect(actions.hover?.link).toEqual({ kind: 'action', action: 'endshow' })

    slide = setElementLink(opened, 0, slide.elements.at(-1)!.id, null)!
    actions = getElementActions(opened, 0, slide.elements.at(-1)!.id)
    expect(actions.click).toEqual({
      link: null,
      sound: { name: 'ding.wav', rId: actions.click!.sound!.rId },
      highlight: true,
    })
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
  })
})

describe('Hyperlink to: Custom Show', () => {
  const SHOW = { id: 3, name: 'Short', slideIndexes: [0] }
  const lastActions = (opened: Awaited<ReturnType<typeof openPptx>>, slide = 0) =>
    getElementActions(opened, slide, opened.deck.slides[slide]!.elements.at(-1)!.id)

  it('writes the show id with an empty r:id, and return=true only for Show and return', async () => {
    const { opened, id } = await deckWithRect()
    setCustomShows(opened, [SHOW])
    setElementActions(opened, 0, id, {
      click: { link: { kind: 'customshow', id: 3, return: true }, highlight: true },
      hover: { link: { kind: 'customshow', id: 3 } },
    })
    const saved = await savePptx(opened)
    expect(await slideXml(saved)).toMatch(
      /<a:hlinkClick [^>]*r:id="" action="ppaction:\/\/customshow\?id=3&amp;return=true" highlightClick="1"\/><a:hlinkHover [^>]*r:id="" action="ppaction:\/\/customshow\?id=3"\/>/,
    )
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    expect(readCustomShows(reopened)).toEqual([SHOW])
    expect(lastActions(reopened)).toEqual({
      click: { link: { kind: 'customshow', id: 3, return: true }, highlight: true },
      hover: { link: { kind: 'customshow', id: 3 } },
    })
  })

  it('keeps a link to a show the deck no longer has, through edits of the same object', async () => {
    const { opened, id } = await deckWithRect()
    setCustomShows(opened, [SHOW])
    setElementActions(opened, 0, id, {
      click: { link: { kind: 'customshow', id: 3, return: true } },
    })
    setCustomShows(opened, [])
    const tag = /<a:hlinkClick\b[^>]*>/.exec(
      opened.deck.slides[0]!.elements.at(-1)!.anchor.originalXml,
    )![0]
    const elId = () => opened.deck.slides[0]!.elements.at(-1)!.id

    setElementActions(opened, 0, elId(), { hover: { link: { kind: 'action', action: 'endshow' } } })
    expect(opened.deck.slides[0]!.elements.at(-1)!.anchor.originalXml).toContain(tag)

    setElementActions(opened, 0, elId(), {
      click: { link: { kind: 'customshow', id: 3, return: true }, highlight: true },
    })
    const reopened = await openPptx(await savePptx(opened))
    expect(readCustomShows(reopened)).toEqual([])
    expect(lastActions(reopened).click).toEqual({
      link: { kind: 'customshow', id: 3, return: true },
      highlight: true,
    })
  })

  it('a duplicated slide and a slide pasted into another deck keep the action as written', async () => {
    const { opened, id } = await deckWithRect()
    setElementActions(opened, 0, id, {
      click: { link: { kind: 'customshow', id: 3, return: true } },
    })
    expect(duplicateSlide(opened, 0)).not.toBeNull()
    expect(lastActions(opened, 1).click?.link).toEqual({ kind: 'customshow', id: 3, return: true })

    const other = await openPptx(await createBlankPptx())
    expect(pasteSlide(other, 0, copySlide(opened, 0)!)).not.toBeNull()
    const pasted = await openPptx(await savePptx(other))
    expect(lastActions(pasted, 1).click?.link).toEqual({ kind: 'customshow', id: 3, return: true })
  })

  it('reads return=false as no return, and leaves a customshow action of another shape alone', async () => {
    const { opened, id } = await deckWithRect()
    const el = opened.deck.slides[0]!.elements.find((e) => e.id === id)!
    const base = el.anchor.originalXml
    const withAction = (action: string) =>
      base.replace(
        /<p:cNvPr\b[^>]*[^/]>/,
        `$&<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="${action}" tooltip="Go"/>`,
      )
    el.anchor.originalXml = withAction('ppaction://customshow?id=7&amp;return=false')
    expect(getElementActions(opened, 0, id).click).toEqual({
      link: { kind: 'customshow', id: 7, tooltip: 'Go' },
    })
    el.anchor.originalXml = withAction('ppaction://customshow?id=7&amp;loop=true')
    expect(getElementActions(opened, 0, id).click).toEqual({
      link: null,
      other: 'ppaction://customshow?id=7&loop=true',
    })
  })
})
