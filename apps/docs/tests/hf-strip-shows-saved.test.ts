/**
 * What a header shows while it is edited is what is saved: a line of pictures,
 * the line of a floating picture, a paragraph of a text box in the line and
 * the text of a bound control stay where the file has them, in the open
 * editor, in the closed strip, in the saved part and when it is opened again.
 */
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import {
  PAGE_MARK,
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type HfImage,
  type HfParagraph,
  type SectionSettings,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { hfEditorSlot } from '../src/renderer/components/HeaderFooterArea'
import { hfPictureLines, hfStripGeom, makeGapHfEl } from '../src/renderer/editor/hf-dom'
import {
  hfEditablePara,
  mountHfEditor,
  type HfEditorHandle,
} from '../src/renderer/editor/hf-editor'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
const graphic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
const inlinePicture = (id: number) =>
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1524000" cy="762000"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `${graphic(id)}</wp:inline></w:drawing></w:r>`
const floatingPicture = (id: number) =>
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>' +
  `<wp:docPr id="${id}" name="Picture ${id}"/>${graphic(id)}</wp:anchor></w:drawing></w:r>`
const inlineBox = (id: number, inside: string) =>
  `<w:r><mc:AlternateContent ${MC}><mc:Choice Requires="wps"><w:drawing>` +
  '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1524000" cy="400000"/>' +
  `<wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic><a:graphicData uri="${WPS}">` +
  `<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>` +
  '<a:ext cx="1524000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${inside}</w:t></w:r></w:p>` +
  '</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>' +
  '</wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (inner: string) => `<w:p>${inner}</w:p>`
const line = (t: string) => para(text(t))
const PAGE_FIELD =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const control = (content: string, pr = '') =>
  `<w:sdt><w:sdtPr><w:id w:val="9"/>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const BINDING =
  '<w:dataBinding w:xpath="/ns0:coreProperties[1]/ns1:title[1]"' +
  ' w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/><w:text/>'

const geom = hfStripGeom({
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  marginTop: 1440,
  marginBottom: 1440,
  headerDist: 720,
  footerDist: 720,
} as SectionSettings)
const textOf = (p: HfParagraph) => p.runs.map((r) => r.text).join('')

/** the lines an element shows, top to bottom: `pictures n` for a line of pictures, else its text */
const shown = (el: Element) =>
  Array.from(el.children)
    .filter((c) => !c.classList.contains('page-hf-obstacle'))
    .map((c) =>
      c.classList.contains('page-hf-picture-line')
        ? `pictures ${c.children.length}`
        : (c.textContent ?? '').trim(),
    )
const closed = (value: HeaderFooter, images: HfImage[]) =>
  shown(makeGapHfEl({ kind: 'header', value, images, pageNo: 1, pageTotal: 1, geom }))
/** the paragraphs of the saved part: pictures in the line counted, floating ones not shown */
const savedLines = (xml: string) =>
  (
    xml
      .replace(
        /<w:txbxContent>[\s\S]*?<w:t>([^<]*)<\/w:t>[\s\S]*?<\/w:txbxContent>/g,
        '<w:t>$1</w:t>',
      )
      .match(/<w:p[ >][\s\S]*?<\/w:p>|<w:p\/>/g) ?? []
  ).map((p) => {
    const pictures = (p.match(/<wp:inline[\s>]/g) ?? []).length
    const words = [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
    return pictures && !/Text Box/.test(p) ? `pictures ${pictures}` : words
  })

const handles: HfEditorHandle[] = []
afterEach(() => {
  for (const h of handles.splice(0)) if (!h.editor.isDestroyed) h.exit()
})

async function open(inner: string) {
  const bytes = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    headerXml: inner,
    headerRelsXml: RELS,
  })
  const parsed = await parseDocx(bytes)
  const paras = parsed.headerParas ?? []
  const images = Object.values(parsed.hfParts ?? {})[0]?.images ?? []
  const value: HeaderFooter = {
    text: '',
    paras,
    pageNumber: paras.some((p) => textOf(p).includes(PAGE_MARK)),
  }
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '1',
    pageTotal: '1',
    spellcheck: false,
    pictureLines: hfPictureLines(images).lines,
    onCommit: () => {},
    onExit: () => host.remove(),
  })
  handles.push(handle)
  const editing = () => shown(host.querySelector('.page-hf-editor')!)
  /** the four views of the edit: the open editor, the closed strip, the saved part, the part reopened */
  const views = async () => {
    const next = handle.changed()!
    const saved = await saveDocx(parsed, [], { header: next })
    const xml = await (await JSZip.loadAsync(saved)).file('word/header1.xml')!.async('string')
    const again = await parseDocx(saved)
    const againImages = Object.values(again.hfParts ?? {})[0]?.images ?? []
    return {
      editing: editing(),
      closed: closed(next, images),
      saved: savedLines(xml),
      reopened: closed({ text: '', paras: again.headerParas ?? [] }, againImages),
      xml,
      next,
    }
  }
  return { parsed, value, images, editor: handle.editor, editing, views }
}

type Ed = HfEditorHandle['editor']
/** [start inside, end inside, start, end] of the k-th node of the doc */
const span = (editor: Ed, k: number) => {
  let out = [0, 0, 0, 0]
  editor.state.doc.forEach((node, offset, i) => {
    if (i === k) out = [offset + 1, offset + node.nodeSize - 1, offset, offset + node.nodeSize]
  })
  return out
}
const nodeOf = (editor: Ed, textOfNode: string) => {
  let at = -1
  editor.state.doc.forEach((node, _offset, i) => {
    if (node.textContent === textOfNode) at = i
  })
  return at
}
const EDITS: Record<string, (editor: Ed) => void> = {
  'a line deleted': (editor) => {
    const [, , from, to] = span(editor, nodeOf(editor, 'B'))
    editor.view.dispatch(editor.state.tr.delete(from, to))
  },
  'a line joined to the one before by Backspace': (editor) => {
    editor.commands.setTextSelection(span(editor, nodeOf(editor, 'C'))[0])
    editor.commands.keyboardShortcut('Backspace')
  },
  'a line moved to the end': (editor) => {
    const [, , from, to] = span(editor, nodeOf(editor, 'B'))
    const node = editor.state.doc.nodeAt(from)!
    const tr = editor.state.tr.delete(from, to)
    editor.view.dispatch(tr.insert(tr.doc.content.size, node))
  },
  'a line moved to the front': (editor) => {
    const [, , from, to] = span(editor, nodeOf(editor, 'D'))
    const node = editor.state.doc.nodeAt(from)!
    editor.view.dispatch(editor.state.tr.delete(from, to).insert(0, node))
  },
  'a new first line': (editor) => {
    const first = editor.schema.nodes.docParagraph.create(null, editor.schema.text('New'))
    editor.view.dispatch(editor.state.tr.insert(0, first))
  },
}
const AROUND = (middle: string) => line('A') + line('B') + middle + line('C') + line('D')
const MIDDLES: Record<string, string> = {
  'a line of pictures': para(inlinePicture(11)),
  'the line of a floating picture': para(floatingPicture(7)),
  'text beside a floating picture': para(floatingPicture(7) + text('Beside')),
  'a text box in the line': para(inlineBox(5, 'In the box')),
  'the text of a bound control': control(line('Bound title'), BINDING),
}

describe.each(Object.keys(MIDDLES))('%s between the lines of a header', (middle) => {
  it.each(Object.keys(EDITS))('shows what is saved after %s', async (edit) => {
    const strip = await open(AROUND(MIDDLES[middle]))
    const before = strip.editing()
    expect(before).toEqual(closed(strip.value, strip.images))
    EDITS[edit](strip.editor)
    const { editing, closed: shut, saved, reopened } = await strip.views()
    // Backspace below the empty line of a floating picture leaves that line standing
    const stays = middle === 'the line of a floating picture' && edit.includes('Backspace')
    if (!stays) expect(editing).not.toEqual(before)
    expect(shut).toEqual(editing)
    expect(saved).toEqual(editing)
    expect(reopened).toEqual(editing)
  })
})

describe('a text box in the line and a bound control while the header is edited', () => {
  it.each(['a text box in the line', 'the text of a bound control'])(
    '%s stays between its neighbours and is not edited',
    async (middle) => {
      const strip = await open(line('Above') + MIDDLES[middle] + line('Under'))
      const fixed = strip.value.paras![1]
      expect(hfEditablePara(fixed)).toBe(false)
      const words = textOf(fixed)
      expect(strip.editing()).toEqual(['Above', words, 'Under'])
      expect(closed(strip.value, strip.images)).toEqual(['Above', words, 'Under'])
      // the editor stands for the whole strip: nothing of it is drawn above or below
      expect(hfEditorSlot(strip.value.paras!)).toBe(0)
      const docTexts: string[] = []
      strip.editor.state.doc.forEach((node) => docTexts.push(node.textContent))
      expect(docTexts).toEqual(['Above', 'Under'])
      strip.editor.commands.insertContentAt(span(strip.editor, 1)[1], ', edited')
      const { editing, saved, xml } = await strip.views()
      expect(editing).toEqual(['Above', words, 'Under, edited'])
      expect(saved).toEqual(editing)
      expect(xml).toContain(MIDDLES[middle])
    },
  )
})

describe('Enter in a content control of a header', () => {
  const NUMBER = para(PAGE_FIELD)
  const outline = (xml: string) =>
    xml
      .replace(/^[\s\S]*?<w:hdr\b[^>]*>/, '')
      .replace(
        /<w:fldChar w:fldCharType="separate"\/>[\s\S]*?(?=<w:r><w:fldChar w:fldCharType="end")/g,
        '',
      )
      .replace(/<w:sdtPr>[\s\S]*?<\/w:sdtPr>/g, '')
      .replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '#')
      .replace(/<w:t[^>]*>([^<]*)<\/w:t>/g, '$1')
      .replace(/<w:sdt>/g, '(')
      .replace(/<\/w:sdt>/g, ')')
      .replace(/<w:p[ >]|<w:p\/>/g, '|')
      .replace(/<[^>]+>/g, '')

  it.each([
    ['the control and an empty line', control(NUMBER) + '<w:p/>', '', '|'],
    ['only the control', control(NUMBER), '', ''],
    ['a line above the control', line('Above') + control(NUMBER), '|Above', ''],
  ])('keeps the number in its control: %s', async (_name, inner, lead, rest) => {
    const k = lead ? 1 : 0
    const before = await open(inner)
    before.editor.commands.setTextSelection(span(before.editor, k)[0])
    before.editor.commands.keyboardShortcut('Enter')
    expect(outline((await before.views()).xml)).toBe(`${lead}(||#)${rest}`)

    const after = await open(inner)
    after.editor.commands.setTextSelection(span(after.editor, k)[1])
    after.editor.commands.keyboardShortcut('Enter')
    after.editor.commands.insertContent('Typed')
    expect(outline((await after.views()).xml)).toBe(`${lead}(|#|Typed)${rest}`)
  })
})

describe('a line of a header the user did not touch', () => {
  it('keeps its bytes when another line is typed in', async () => {
    const marked = para(
      `<w:bookmarkStart w:id="1" w:name="mark"/>${text('Marked')}<w:bookmarkEnd w:id="1"/>`,
    )
    const linked = para(
      `${floatingPicture(7)}<w:hyperlink w:anchor="top">${PAGE_FIELD}</w:hyperlink>`,
    )
    const strip = await open(line('Above') + marked + control(marked) + linked)
    strip.editor.commands.insertContentAt(span(strip.editor, 0)[1], ', edited')
    const { xml } = await strip.views()
    expect(xml).toContain('Above, edited')
    expect(xml).toContain(marked + control(marked) + linked)
  })
})

describe('a line split in two and then moved', () => {
  it('is saved in the order shown, one of the two in the control', async () => {
    const strip = await open(line('Above') + control(line('Inside')) + line('Under'))
    const { editor } = strip
    editor.commands.setTextSelection(span(editor, 1)[0] + 2)
    editor.commands.keyboardShortcut('Enter')
    const [, , from, to] = span(editor, 2)
    const node = editor.state.doc.nodeAt(from)!
    editor.view.dispatch(editor.state.tr.delete(from, to).insert(0, node))
    const first = await strip.views()
    expect(first.editing).toEqual(['side', 'Above', 'In', 'Under'])
    expect(first.saved).toEqual(first.editing)
    expect(first.reopened).toEqual(first.editing)
    expect(first.xml.match(/<w:sdt>/g)).toHaveLength(1)
  })
})

describe('text typed in the empty line of a floating picture', () => {
  const alone = para(floatingPicture(7))
  const lineOf = (strip: Awaited<ReturnType<typeof open>>) =>
    strip.value.paras!.findIndex((p) => p.lineOnly)

  it.each([
    ['between two lines', line('Above') + alone + line('Under'), ['Above', 'Typed', 'Under']],
    ['on the first line', alone + line('Under'), ['Typed', 'Under']],
    ['on the last line', line('Above') + alone, ['Above', 'Typed']],
    ['in a control', line('Above') + control(alone) + line('Under'), ['Above', 'Typed', 'Under']],
    [
      'in a control with another line',
      line('Above') + control(alone + line('In control')) + line('Under'),
      ['Above', 'Typed', 'In control', 'Under'],
    ],
  ])("stays in the picture's paragraph: %s", async (_name, inner, want) => {
    const strip = await open(inner)
    const k = lineOf(strip)
    strip.editor.commands.insertContentAt(span(strip.editor, k)[0], 'Typed')
    const { editing, closed: shut, reopened, xml } = await strip.views()
    expect(editing).toEqual(want)
    expect(shut).toEqual(want)
    expect(reopened).toEqual(want)
    // one paragraph holds the picture and the text, where the picture's paragraph stood
    expect(xml.match(/<wp:anchor /g)).toHaveLength(1)
    const held = /<w:p>(?:(?!<\/w:p>)[\s\S])*<wp:anchor [\s\S]*?<\/w:p>/.exec(xml)![0]
    expect(held).toContain('>Typed</w:t>')
    const inControl = /<w:sdtContent>[\s\S]*<\/w:sdtContent>/.exec(xml)?.[0] ?? ''
    expect(inControl.includes('<wp:anchor ')).toBe(inner.includes('<w:sdt>'))
    expect(inControl.includes('Typed')).toBe(inner.includes('<w:sdt>'))

    // a line split off it by Enter follows it, in the same control
    const again = await open(inner)
    again.editor.commands.insertContentAt(span(again.editor, k)[0], 'Typed')
    again.editor.commands.setTextSelection(span(again.editor, k)[1])
    again.editor.commands.keyboardShortcut('Enter')
    again.editor.commands.insertContent('More')
    const split = await again.views()
    const both = want.flatMap((t) => (t === 'Typed' ? ['Typed', 'More'] : [t]))
    expect(split.editing).toEqual(both)
    expect(split.closed).toEqual(both)
    expect(split.reopened).toEqual(both)
    expect(split.xml).toMatch(/<wp:anchor [\s\S]*>Typed<\/w:t>[\s\S]*>More<\/w:t>/)
  })
})
