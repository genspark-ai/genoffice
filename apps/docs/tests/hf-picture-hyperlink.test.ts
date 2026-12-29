/**
 * Insert Link on a picture of a header or footer that is no part of its text
 * (on a line of its own, or floating): the link is the picture's own, kept
 * with the strip, read back, changed and taken off, undone as one step, and
 * in the part after a save with the text of the part untouched.
 */
import { Editor } from '@tiptap/core'
import {
  parseDocx,
  readSections,
  saveDocx,
  type HeaderFooter,
  type PictureHyperlink,
} from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { hfStripGeom, makeGapHfEl, makeHfFloatImgEl } from '../src/renderer/editor/hf-dom'
import {
  HF_PICTURE_SELECTOR,
  hfPictureAt,
  hfPictureFollowedAt,
  hfPictureTargetOf,
  tagHfFloatEl,
} from '../src/renderer/editor/hf-float-edit'
import { HfEditStep, hfEditSwaps, replayHfEditSwaps } from '../src/renderer/editor/hf-link-history'
import {
  linkSubject,
  pictureLinkTr,
  selectedPictureLink,
  setPictureLink,
  setStripPictureLinkSource,
  type PictureLinkTarget,
} from '../src/renderer/editor/picture-link'
import {
  hfSaveOptions,
  hfTextCommit,
  resolveHf,
  withHfEdit,
  withHfPictureEdit,
  withHfPictureHyperlink,
  type HfSectionState,
} from '../src/renderer/hf-sections'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const pic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
/** a line of text, a picture on a line of its own, a picture floating beside text */
const STRIP =
  '<w:p><w:r><w:t>Quarterly review</w:t></w:r></w:p>' +
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1524000" cy="762000"/><wp:docPr id="11" name="Picture 11"/>${pic(11)}` +
  '</wp:inline></w:drawing></w:r></w:p>' +
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>' +
  `<wp:docPr id="12" name="Picture 12"/>${pic(12)}</wp:anchor></w:drawing></w:r>` +
  '<w:r><w:t>Text around the picture</w:t></w:r></w:p>'

type Kind = 'header' | 'footer'
async function opened(kind: Kind = 'header') {
  const bytes = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    [`${kind}Xml`]: STRIP,
    [`${kind}RelsXml`]: RELS,
  })
  const parsed = await parseDocx(bytes)
  const state: HfSectionState = {
    sections: readSections(parsed),
    edits: {},
    links: {},
    parsed: { hfParts: parsed.hfParts },
  }
  return { bytes, parsed, state, kind }
}
type Opened = Awaited<ReturnType<typeof opened>>

async function saved({ parsed, kind }: Opened, state: HfSectionState) {
  const plan = pmDocToSavePlan(blocksToPmDoc(parsed.blocks) as never, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks, hfSaveOptions(state))
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file(`word/${kind}1.xml`)!.async('string')
  const rels = await zip.file(`word/_rels/${kind}1.xml.rels`)!.async('string')
  /** where each picture of the part leads, in the order of the part */
  const leads = [...xml.matchAll(/<wp:docPr\b[^>]*?(?:\/>|>[\s\S]*?<\/wp:docPr>)/g)].map((m) => {
    const id = /<a:hlinkClick\b[^>]*r:id="([^"]+)"/.exec(m[0])?.[1]
    return id ? (new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`).exec(rels)?.[1] ?? '?') : null
  })
  return { bytes, xml, leads }
}
const apply = (state: HfSectionState, next: Pick<HfSectionState, 'edits' | 'links'> | null) => {
  expect(next).not.toBeNull()
  return { ...state, ...next! }
}
const shown = (state: HfSectionState, kind: Kind = 'header') =>
  (resolveHf(state, 0, kind, 'default').images ?? []).map(
    (img) =>
      `${img.floating ? 'floating' : 'own line'} #${img.hlinkDrawing}: ${img.hlink?.href ?? '-'}`,
  )
const link = (href: string): PictureHyperlink => ({ href })

describe.each(['header', 'footer'] as const)(
  'the link of a %s picture kept with the strip',
  (kind) => {
    it('is put on, shown, changed and taken off; the picture stays and the text keeps its bytes', async () => {
      const doc = await opened(kind)
      expect(shown(doc.state, kind)).toEqual(['own line #0: -', 'floating #1: -'])
      let state = apply(
        doc.state,
        withHfPictureHyperlink(doc.state, 0, kind, 'default', 0, link('https://example.com/a')),
      )
      state = apply(
        state,
        withHfPictureHyperlink(state, 0, kind, 'default', 1, link('https://example.com/b')),
      )
      expect(shown(state, kind)).toEqual([
        'own line #0: https://example.com/a',
        'floating #1: https://example.com/b',
      ])
      const first = await saved(doc, state)
      expect(first.leads).toEqual(['https://example.com/a', 'https://example.com/b'])
      const original = await (
        await JSZip.loadAsync(doc.bytes)
      )
        .file(`word/${kind}1.xml`)!
        .async('string')
      const bare = (xml: string) =>
        xml
          .replace(/<a:hlinkClick\b[^>]*\/>/g, '')
          .replace(/(<wp:docPr\b[^>]*)><\/wp:docPr>/g, '$1/>')
      expect(bare(first.xml)).toBe(original)

      state = apply(state, withHfPictureHyperlink(state, 0, kind, 'default', 0, link('#Summary')))
      state = apply(state, withHfPictureHyperlink(state, 0, kind, 'default', 1, null))
      expect(shown(state, kind)).toEqual(['own line #0: #Summary', 'floating #1: -'])
      const second = await saved(doc, state)
      expect(second.leads).toEqual(['#Summary', null])
      expect(second.xml.match(/<w:drawing>/g)).toHaveLength(2)
    })

    it('a link that changes nothing is no change of the strip', async () => {
      const doc = await opened(kind)
      expect(withHfPictureHyperlink(doc.state, 0, kind, 'default', 0, null)).toBeNull()
      const state = apply(
        doc.state,
        withHfPictureHyperlink(doc.state, 0, kind, 'default', 0, link('https://example.com/a')),
      )
      expect(
        withHfPictureHyperlink(state, 0, kind, 'default', 0, link('https://example.com/a')),
      ).toBeNull()
      // no picture of the part answers to the ordinal of a drawing that can hold no link
      expect(
        withHfPictureHyperlink(state, 0, kind, 'default', 7, link('https://x.test')),
      ).toBeNull()
    })

    it('goes with text typed into the strip before or after it, and with a move of the picture', async () => {
      const doc = await opened(kind)
      const typed = (state: HfSectionState, text: string): HfSectionState => {
        const value = resolveHf(state, 0, kind, 'default').value!
        const next: HeaderFooter = {
          ...value,
          text,
          paras: value.paras!.map((p, i) => (i === 0 ? { ...p, runs: [{ text }] } : p)),
        }
        delete next.pictureOnly
        return apply(state, withHfEdit(state, 0, kind, 'default', next))
      }
      // linked, then typed
      let state = apply(
        doc.state,
        withHfPictureHyperlink(doc.state, 0, kind, 'default', 0, link('https://example.com/a')),
      )
      state = typed(state, 'Annual review')
      state = apply(
        state,
        withHfPictureEdit(state, 0, kind, 'default', 1, { widthPx: 120, heightPx: 60 }),
      )
      // typed, then linked
      state = apply(
        state,
        withHfPictureHyperlink(state, 0, kind, 'default', 1, link('https://example.com/b')),
      )
      expect(shown(state, kind).sort()).toEqual([
        'floating #1: https://example.com/b',
        'own line #0: https://example.com/a',
      ])
      const out = await saved(doc, state)
      expect(out.xml).toContain('Annual review')
      expect(out.xml.match(/Text around the picture/g)).toHaveLength(1)
      expect([...out.leads].sort()).toEqual(['https://example.com/a', 'https://example.com/b'])
      // a content commit of an editor opened before the link was made keeps the link
      const stale = resolveHf(doc.state, 0, kind, 'default').value!
      expect(
        hfTextCommit({ ...stale, pictureHyperlinks: { 0: link('https://example.com/a') } }, stale)
          .pictureHyperlinks,
      ).toEqual({ 0: link('https://example.com/a') })
    })

    it('is one step of the history: undone and made again by the swap of the strip', async () => {
      const doc = await opened(kind)
      const after = apply(
        doc.state,
        withHfPictureHyperlink(doc.state, 0, kind, 'default', 0, link('https://example.com/a')),
      )
      const swaps = hfEditSwaps(doc.state.edits, after.edits, { era: doc.state.parsed })
      expect(swaps).toHaveLength(1)
      const step = new HfEditStep(swaps)
      const undone = {
        ...after,
        edits: replayHfEditSwaps(after, (step.invert() as HfEditStep).swaps),
      }
      expect(shown(undone, kind)[0]).toBe('own line #0: -')
      const redone = { ...undone, edits: replayHfEditSwaps(undone, step.swaps) }
      expect(shown(redone, kind)[0]).toBe('own line #0: https://example.com/a')
    })
  },
)

describe('Insert Link reaches the selected picture of a strip', () => {
  const editors: Editor[] = []
  afterEach(() => {
    setStripPictureLinkSource(null)
    for (const e of editors.splice(0)) e.destroy()
  })
  const editor = () => {
    const e = new Editor({
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Body' }] }],
      },
    })
    editors.push(e)
    return e
  }

  it('the picture of the strip comes before the caret of the text; its link is trimmed and set once', () => {
    const e = editor()
    expect(linkSubject(e).kind).toBe('text')
    const calls: Array<[PictureHyperlink | null, boolean | undefined]> = []
    const target: PictureLinkTarget = {
      editor: e,
      pos: -1,
      inline: false,
      link: null,
      strip: {
        set: (next, join) => {
          calls.push([next, join])
          return true
        },
      },
    }
    setStripPictureLinkSource(() => target)
    expect(selectedPictureLink(e)).toBe(target)
    expect(linkSubject(e)).toEqual({ kind: 'picture', target })
    expect(setPictureLink(target, { href: '  https://example.com/a  ', tooltip: ' Tip ' })).toBe(
      true,
    )
    expect(setPictureLink(target, { href: '   ' }, true)).toBe(true)
    expect(setPictureLink(target, null)).toBe(true)
    expect(calls).toEqual([
      [{ href: 'https://example.com/a', tooltip: 'Tip' }, undefined],
      [null, true],
      [null, undefined],
    ])
    // it is no node of the editor: no step of the editor links it
    expect(pictureLinkTr(e.state.tr, target, { href: 'https://example.com/a' })).toBe(false)
    setStripPictureLinkSource(() => null)
    expect(linkSubject(e).kind).toBe('text')
  })
})

describe('the pictures of a strip a press can select', () => {
  const set = {
    pageWidth: 12240,
    pageHeight: 15840,
    marginLeft: 1440,
    marginRight: 1440,
    marginTop: 1440,
    marginBottom: 1440,
    headerDist: 720,
    footerDist: 720,
  } as never
  const own = { dataUrl: 'data:image/png;base64,AA==', widthPx: 160, heightPx: 80, hlinkDrawing: 3 }

  it('one on a line of its own tells its ordinal, and its strip tells where it is shown', () => {
    const strip = makeGapHfEl({
      kind: 'footer',
      value: { text: '', paras: [{ runs: [{ text: 'Line' }] }] },
      images: [own, { ...own, hlinkDrawing: undefined }],
      pageNo: 2,
      pageTotal: 3,
      geom: hfStripGeom(set),
    })
    Object.assign(strip.dataset, {
      hfKind: 'footer',
      hfSection: '1',
      hfVariant: 'even',
      hfPageIdx: '4',
    })
    const pictures = Array.from(strip.querySelectorAll<HTMLElement>(HF_PICTURE_SELECTOR))
    // a picture that can hold no link (no wp:docPr) is not one a press selects
    expect(pictures).toHaveLength(1)
    expect(hfPictureTargetOf(pictures[0])).toEqual({
      kind: 'footer',
      section: 1,
      variant: 'even',
      pageIdx: 4,
      drawing: 3,
      fixed: true,
    })
    // on a strip that does not say where it is shown (a preview) it is not selected
    const loose = makeGapHfEl({
      kind: 'header',
      value: { text: '' },
      images: [own],
      pageNo: 1,
      pageTotal: 1,
    })
    expect(hfPictureTargetOf(loose.querySelector<HTMLElement>(HF_PICTURE_SELECTOR)!)).toBeNull()
  })

  it('a floating one tells the strip it floats from, a footer too; under a point the one in front wins', () => {
    const box = {
      pageW: 816,
      pageH: 1056,
      marginLeft: 96,
      marginRight: 96,
      marginTop: 96,
      marginBottom: 96,
      headerDist: 48,
      sectMarginTop: 96,
    }
    const float = {
      dataUrl: 'data:image/png;base64,AA==',
      widthPx: 160,
      heightPx: 80,
      floating: true,
      wrap: 'square' as const,
      posHRel: 'margin' as const,
      posXPx: 0,
      posVRel: 'paragraph' as const,
      posYPx: 0,
      drawing: 5,
      hlinkDrawing: 5,
    }
    const front = tagHfFloatEl(
      makeHfFloatImgEl(float, box, 'tail'),
      { section: 0, variant: 'default' },
      2,
      'footer',
    )
    // a floating picture of a footer is selected and linked, not moved
    expect(hfPictureTargetOf(front)).toEqual({
      kind: 'footer',
      section: 0,
      variant: 'default',
      pageIdx: 2,
      drawing: 5,
      fixed: true,
    })
    const head = tagHfFloatEl(
      makeHfFloatImgEl({ ...float, drawing: 6, behind: true }, box, 'lead'),
      { section: 0, variant: 'first' },
      0,
    )
    expect(hfPictureTargetOf(head)).toMatchObject({ kind: 'header', drawing: 6 })
    expect(hfPictureTargetOf(head)?.fixed).toBeUndefined()
    const root = document.createElement('div')
    root.append(head, front)
    const at = (el: HTMLElement, r: [number, number, number, number]) =>
      (el.getBoundingClientRect = () =>
        ({
          left: r[0],
          top: r[1],
          right: r[2],
          bottom: r[3],
          width: r[2] - r[0],
          height: r[3] - r[1],
        }) as DOMRect)
    at(head, [0, 0, 100, 100])
    at(front, [50, 50, 150, 150])
    expect(hfPictureAt(root, 60, 60, { behind: true, fixed: true })).toBe(front)
    expect(hfPictureAt(root, 10, 10, { behind: true, fixed: true })).toBe(head)
    // behind the text it is not reached from the body
    expect(hfPictureAt(root, 10, 10, { behind: false, fixed: false })).toBeNull()
    expect(hfPictureAt(root, 500, 500, { behind: true, fixed: true })).toBeNull()

    // a modified click: what lies over what decides whose link is followed
    const all = { editing: false, linked: () => true }
    const words = root.appendChild(document.createElement('p'))
    const link = words.appendChild(document.createElement('a'))
    link.setAttribute('href', 'https://example.com/text')
    const inLink = link.appendChild(document.createElement('span'))
    const field = words.appendChild(document.createElement('span'))
    field.dataset.instrField = 'REF mark \\h'
    const ofTheText = words.appendChild(document.createElement('img'))
    // a linked picture in front of the text covers the text: plain words, a
    // link, a field or a picture of the text under it change nothing
    for (const under of [words, inLink, field, ofTheText])
      expect(hfPictureFollowedAt(root, under, 60, 60, all)).toBe(front)
    // one in front without a link: nothing of a strip is followed there, the
    // one behind it neither
    const onlyBehindLinked = { editing: true, linked: (el: HTMLElement) => el === head }
    expect(hfPictureFollowedAt(root, words, 60, 60, onlyBehindLinked)).toBeNull()
    // one behind the text is covered by the text: followed only while a header
    // or footer is edited
    expect(hfPictureFollowedAt(root, words, 10, 10, all)).toBeNull()
    const editing = { editing: true, linked: () => true }
    expect(hfPictureFollowedAt(root, words, 10, 10, editing)).toBe(head)
    // and only where the pointer is on nothing of the text that answers itself
    for (const over of [inLink, field, ofTheText])
      expect(hfPictureFollowedAt(root, over, 10, 10, editing)).toBeNull()
    expect(
      hfPictureFollowedAt(root, words, 10, 10, { editing: true, linked: () => false }),
    ).toBeNull()
    expect(hfPictureFollowedAt(root, words, 500, 500, editing)).toBeNull()
  })
})
