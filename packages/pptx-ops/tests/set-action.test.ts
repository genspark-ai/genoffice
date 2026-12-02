import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  getElementActions,
  getElementLink,
  openPptx,
  savePptx,
  setCustomShows,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/index'

const WAV = Buffer.concat([Buffer.from('RIFF'), Buffer.alloc(40)]).toString('base64')

async function deck(): Promise<{ opened: OpenedPptx; el: string }> {
  const opened = await openPptx(await createBlankPptx())
  const el = addElement(opened.deck.slides[0]!, {
    kind: 'actionButtonHome',
    offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
  })
  return { opened, el: el.id }
}

const lastId = (opened: OpenedPptx) => opened.deck.slides[0]!.elements.at(-1)!.id

describe('setAction', () => {
  it('sets a click jump with a sound and the highlight, then clears it', async () => {
    const { opened, el } = await deck()
    const set = runTxn(opened, {
      ops: [
        {
          op: 'setAction',
          target: { slide: 0, el },
          click: {
            link: { kind: 'action', action: 'firstslide' },
            sound: { name: 'ding.wav', wavBase64: WAV },
            highlight: true,
          },
        },
      ],
    })
    expect(set.applied).toBe(true)
    const click = getElementActions(opened, 0, lastId(opened)).click!
    expect(click.link).toEqual({ kind: 'action', action: 'firstslide' })
    expect(click.sound?.name).toBe('ding.wav')
    expect(click.highlight).toBe(true)

    const cleared = runTxn(opened, {
      ops: [{ op: 'setAction', target: { slide: 0, el: lastId(opened) }, click: null }],
    })
    expect(cleared.applied).toBe(true)
    expect(getElementActions(opened, 0, lastId(opened))).toEqual({})
  })

  it('rejects an action without a link field, a sound that is not a WAV, and an empty op', async () => {
    const { opened, el } = await deck()
    const target = { slide: 0, el }
    for (const op of [
      { op: 'setAction', target },
      { op: 'setAction', target, click: { highlight: true } },
      {
        op: 'setAction',
        target,
        hover: { link: null, sound: { name: 'a.mp3', wavBase64: 'SUQz' } },
      },
      { op: 'setAction', target, click: { link: { kind: 'action', action: 'jump' } } },
    ]) {
      expect(runTxn(opened, { ops: [op] }).applied, JSON.stringify(op)).toBe(false)
    }
    expect(getElementActions(opened, 0, el)).toEqual({})
  })

  it('links to a custom show by its id, with or without Show and return', async () => {
    const { opened, el } = await deck()
    setCustomShows(opened, [{ id: 2, name: 'Short', slideIndexes: [0] }])
    const set = runTxn(opened, {
      ops: [
        {
          op: 'setAction',
          target: { slide: 0, el },
          click: { link: { kind: 'customshow', id: 2, return: true } },
          hover: { link: { kind: 'customshow', id: 2 } },
        },
      ],
    })
    expect(set.applied).toBe(true)
    expect(getElementActions(opened, 0, lastId(opened))).toEqual({
      click: { link: { kind: 'customshow', id: 2, return: true } },
      hover: { link: { kind: 'customshow', id: 2 } },
    })
  })

  it('refuses a custom show the deck does not have, unless the element already links to it', async () => {
    const { opened, el } = await deck()
    setCustomShows(opened, [{ id: 2, name: 'Short', slideIndexes: [0] }])
    for (const link of [
      { kind: 'customshow', id: 9 },
      { kind: 'customshow' },
      { kind: 'customshow', id: 2, return: 'yes' },
    ]) {
      const r = runTxn(opened, {
        ops: [{ op: 'setAction', target: { slide: 0, el }, click: { link } }],
      })
      expect(r.applied, JSON.stringify(link)).toBe(false)
    }
    const click = { link: { kind: 'customshow', id: 2 } }
    expect(
      runTxn(opened, { ops: [{ op: 'setAction', target: { slide: 0, el }, click }] }).applied,
    ).toBe(true)
    setCustomShows(opened, [])
    const kept = runTxn(opened, {
      ops: [
        {
          op: 'setAction',
          target: { slide: 0, el: lastId(opened) },
          click: { ...click, highlight: true },
        },
      ],
    })
    expect(kept.applied).toBe(true)
    expect(getElementActions(opened, 0, lastId(opened)).click).toEqual({
      link: { kind: 'customshow', id: 2 },
      highlight: true,
    })
    const hover = runTxn(opened, {
      ops: [{ op: 'setAction', target: { slide: 0, el: lastId(opened) }, hover: click }],
    })
    expect(hover.applied).toBe(false)
  })

  it('links to another file and to a slide of another presentation, and reads them back from a saved deck', async () => {
    const { opened, el } = await deck()
    const pres = {
      kind: 'presentation',
      target: 'file:///Users/me/Q&A%20deck.pptx',
      slide: 3,
      title: 'Costs & savings',
      slideId: 258,
    }
    const set = runTxn(opened, {
      ops: [
        {
          op: 'setAction',
          target: { slide: 0, el },
          click: { link: pres, highlight: true },
          hover: { link: { kind: 'file', target: 'notes/plan.docx' } },
        },
      ],
    })
    expect(set.applied).toBe(true)
    const xml = opened.deck.slides[0]!.elements.at(-1)!.anchor.originalXml
    expect(xml).toMatch(
      /<a:hlinkClick [^>]*r:id="(rId\d+)" action="ppaction:\/\/hlinkpres\?slideindex=3&amp;slidetitle=Costs &amp; savings" highlightClick="1"\/>/,
    )
    // PowerPoint writes a link to a file with no action: the relationship is all there is
    expect(xml).toMatch(/<a:hlinkHover xmlns:r="[^"]+" r:id="rId\d+"\/>/)
    const rels = opened.archive.readText('ppt/slides/_rels/slide1.xml.rels')!
    expect(rels).toContain(
      'relationships/hyperlink" Target="file:///Users/me/Q&amp;A%20deck.pptx#258,3,Costs &amp; savings" TargetMode="External"',
    )
    expect(rels).toContain('Target="notes/plan.docx" TargetMode="External"')

    const again = await openPptx(await savePptx(opened))
    expect(getElementActions(again, 0, again.deck.slides[0]!.elements.at(-1)!.id)).toEqual({
      click: { link: pres, highlight: true },
      hover: { link: { kind: 'file', target: 'notes/plan.docx' } },
    })
  })

  it('reads what PowerPoint writes: a file link with no action, a presentation link with the slide in the target', async () => {
    const { opened, el } = await deck()
    const slide = opened.deck.slides[0]!
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'
    opened.archive.entries.set(
      relsPath,
      Buffer.from(
        opened.archive
          .readText(relsPath)!
          .replace(
            '</Relationships>',
            `<Relationship Id="rId8" Type="${R}/hyperlink" Target="notes.txt" TargetMode="External"/>` +
              `<Relationship Id="rId9" Type="${R}/hyperlink" Target="other.pptx#256,1,Slide 1" TargetMode="External"/>` +
              `<Relationship Id="rId10" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
          ),
      ),
    )
    const withLinks = (click: string, hover: string) => {
      const target = slide.elements.find((e) => e.id === el)!
      target.anchor.originalXml = target.anchor.originalXml
        .replace(/<a:hlink(?:Click|Hover)\b[^>]*\/>/g, '')
        .replace(
          /<p:cNvPr\b([^>]*?)\/?>(<\/p:cNvPr>)?/,
          `<p:cNvPr$1><a:hlinkClick xmlns:r="${R}" ${click}/><a:hlinkHover xmlns:r="${R}" ${hover}/></p:cNvPr>`,
        )
    }
    withLinks(
      'r:id="rId9" action="ppaction://hlinkpres?slideindex=1&amp;slidetitle=Slide 1"',
      'r:id="rId8"',
    )
    expect(getElementActions(opened, 0, el)).toEqual({
      click: {
        link: {
          kind: 'presentation',
          target: 'other.pptx',
          slide: 1,
          title: 'Slide 1',
          slideId: 256,
        },
      },
      hover: { link: { kind: 'file', target: 'notes.txt' } },
    })
    // neither is a web address: the Hyperlink dialog and the show's link list leave them out
    expect(getElementLink(opened, 0, el)).toBeNull()
    withLinks('r:id="rId10"', 'r:id="rId8" action="ppaction://hlinkfile"')
    expect(getElementActions(opened, 0, el)).toEqual({
      click: { link: { kind: 'url', url: 'https://example.com/' } },
      hover: { link: { kind: 'file', target: 'notes.txt' } },
    })
    expect(getElementLink(opened, 0, el)).toEqual({ kind: 'url', url: 'https://example.com/' })
  })

  it('refuses a file link that is not a file: URL or a relative path, and a slide before the first', async () => {
    const { opened, el } = await deck()
    for (const link of [
      { kind: 'file' },
      { kind: 'file', target: '' },
      { kind: 'file', target: 'https://example.com/a.docx' },
      { kind: 'file', target: 'javascript:alert(1)' },
      { kind: 'presentation', target: 'a.pptx', slide: 0 },
      { kind: 'presentation', target: 'a.pptx', title: 4 },
      { kind: 'presentation', target: 'a.pptx#256,1,x' },
      { kind: 'file', target: 'www.example.com' },
    ]) {
      const r = runTxn(opened, {
        ops: [{ op: 'setAction', target: { slide: 0, el }, click: { link } }],
      })
      expect(r.applied, JSON.stringify(link)).toBe(false)
    }
    expect(getElementActions(opened, 0, el)).toEqual({})
  })
})
