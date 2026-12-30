/**
 * Insert Link on a selected picture links the picture, as in Word: the
 * picture stays the node it is (size, place, wrap, crop and alternative text
 * untouched), the link can be read back, changed and taken off, one undo
 * brings the picture back as it was, and the link is in the file after a save.
 */
import { Editor } from '@tiptap/core'
import type { Node as PmDocNode } from '@tiptap/pm/model'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import {
  parseDocx,
  readSections,
  saveDocx,
  type HfParagraph,
  type PictureHyperlink,
  type Run,
} from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { insertShapeAt } from '../src/renderer/components/ribbon-tabs'
import { arrangeStateOf } from '../src/renderer/editor/arrange-target'
import {
  blocksToPmDoc,
  inlineToRuns,
  pmDocToSavePlan,
  runsToInline,
  type PmNode,
} from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { selectSubEditorPicture } from '../src/renderer/editor/picture-bytes'
import {
  linkSubject,
  pictureLinkTr,
  selectedPictureLink,
  setPictureLink,
} from '../src/renderer/editor/picture-link'
import {
  hfSaveOptions,
  resolveHf,
  withHfEdit,
  type HfSectionState,
} from '../src/renderer/hf-sections'
import { commandRunner } from './helpers/ribbon-props'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const HLINK_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'

const graphic = (cNvPr = '<pic:cNvPr id="0" name="Picture 1"/>', embed = 'rId10') =>
  `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr>${cNvPr}<pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="${embed}"/><a:srcRect l="10000" r="5000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic>'

const inline = (docPr = '<wp:docPr id="1" name="Picture 1" descr="A logo"/>', cNvPr?: string) =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="952500" cy="476250"/>${docPr}${graphic(cNvPr)}</wp:inline></w:drawing>`

const anchored =
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>360000</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>120000</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="952500" cy="476250"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
  '<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1" descr="A photo"/><wp:cNvGraphicFramePr/>' +
  `${graphic()}</wp:anchor></w:drawing>`

const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const amongText = (drawing: string) =>
  `<w:p>${text('Before ')}<w:r>${drawing}</w:r>${text(' after.')}</w:p>`
const alone = (drawing: string) => `<w:p><w:r>${drawing}</w:r></w:p><w:p>${text('Text')}</w:p>`

const click = (rId: string, extra = '') => `<a:hlinkClick xmlns:a="${A_NS}" r:id="${rId}"${extra}/>`
const wordInline = inline(
  `<wp:docPr id="1" name="Picture 1" descr="A logo">${click('rId20')}</wp:docPr>`,
  '<pic:cNvPr id="0" name="Picture 1"><a:hlinkClick r:id="rId20"/></pic:cNvPr>',
)
const wordRels = `<Relationship Id="rId20" Type="${HLINK_TYPE}" Target="https://word.example/page" TargetMode="External"/>`

type Parsed = Awaited<ReturnType<typeof parseDocx>>

const firstPicture = (doc: PmDocNode): number => {
  let pos = -1
  doc.descendants((node, at) => {
    if (pos === -1 && (node.type.name === 'docInlineImage' || node.attrs.blockType === 'image'))
      pos = at
  })
  return pos
}

function editorOf(parsed: Parsed) {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const pos = firstPicture(editor.state.doc)
  if (pos >= 0)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  return { editor, pos }
}

async function open(bodyXml: string, extraRels = '') {
  const source = await buildDocx({ bodyXml, withImage: true, extraRels })
  const parsed = await parseDocx(source)
  return { ...editorOf(parsed), parsed, source }
}

async function save(editor: Editor, parsed: Parsed) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = [
    ...(await zip.file('word/_rels/document.xml.rels')!.async('string')).matchAll(
      /<Relationship\b[^>]*>/g,
    ),
  ].map((m) => ({
    id: /\bId="([^"]*)"/.exec(m[0])?.[1] ?? '',
    type: /\bType="([^"]*)"/.exec(m[0])?.[1] ?? '',
    target: (/\bTarget="([^"]*)"/.exec(m[0])?.[1] ?? '').replace(/&amp;/g, '&'),
    external: /TargetMode="External"/.test(m[0]),
  }))
  const reparsed = await parseDocx(bytes)
  const runs = reparsed.blocks.flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
  return {
    bytes,
    xml,
    reparsed,
    hyperlinks: rels.filter((r) => r.type === HLINK_TYPE),
    /** the address the first a:hlinkClick of the document leads to */
    clickTarget: rels.find((r) => r.id === /<a:hlinkClick\b[^>]*r:id="([^"]*)"/.exec(xml)?.[1])
      ?.target,
    image: runs.find((run: Run) => run.image)?.image,
    block: reparsed.blocks.find((b) => b.type === 'image'),
  }
}

const picked = (editor: Editor) => {
  const subject = linkSubject(editor)
  if (subject.kind !== 'picture') throw new Error(`no picture to link: ${subject.kind}`)
  return subject.target
}
const pictureNode = (editor: Editor) => editor.state.doc.nodeAt(firstPicture(editor.state.doc))!
/** what a link must leave alone */
const unlinked = (attrs: Record<string, unknown>) => {
  const { hlink: _hlink, imageHlink: _imageHlink, ...rest } = attrs
  return rest
}

const LINK: PictureHyperlink = { href: 'https://example.com/?a=1&b=2', tooltip: 'Open the site' }

describe('a link on a picture in a line of text', () => {
  it('keeps the picture, links it, and one undo brings it back', async () => {
    const { editor } = await open(amongText(inline()))
    const before = pictureNode(editor)
    const target = picked(editor)
    expect(target).toMatchObject({ inline: true, link: null })

    expect(setPictureLink(target, LINK)).toBe(true)
    const after = pictureNode(editor)
    expect(after.type.name).toBe('docInlineImage')
    expect(unlinked(after.attrs)).toEqual(unlinked(before.attrs))
    expect(after.attrs.hlink).toEqual(LINK)
    expect(editor.state.doc.textContent).toBe('Before  after.')
    // still the selected object, so the next command works on it
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    expect(picked(editor).link).toEqual(LINK)
    // the same link again is no change
    expect(setPictureLink(picked(editor), LINK)).toBe(false)

    editor.commands.undo()
    expect(pictureNode(editor).attrs).toEqual(before.attrs)
    expect(picked(editor).link).toBeNull()
    editor.destroy()
  })

  it('is in the file after a save, with the picture as it was', async () => {
    const { editor, parsed } = await open(amongText(inline()))
    setPictureLink(picked(editor), LINK)
    const out = await save(editor, parsed)
    expect(out.xml).not.toContain('aidocs-hlink:')
    expect(out.hyperlinks).toEqual([
      expect.objectContaining({ target: 'https://example.com/?a=1&b=2', external: true }),
    ])
    expect(out.clickTarget).toBe('https://example.com/?a=1&b=2')
    expect(out.image?.hyperlink).toEqual(LINK)
    expect(out.image).toMatchObject({ widthPx: 100, heightPx: 50 })
    for (const kept of ['descr="A logo"', '<a:srcRect l="10000" r="5000"/>', '<wp:inline '])
      expect(out.xml).toContain(kept)
    expect(out.xml).toContain('Before ')
    // opened again, the dialog has the address to show
    const again = editorOf(out.reparsed)
    expect(picked(again.editor).link).toEqual(LINK)
    // and a save with nothing changed keeps the file
    const second = await save(again.editor, out.reparsed)
    expect(second.xml).toBe(out.xml)
    editor.destroy()
    again.editor.destroy()
  })

  it('can be changed and taken off after the file is opened again', async () => {
    const { editor, parsed } = await open(amongText(inline()))
    setPictureLink(picked(editor), LINK)
    const first = await save(editor, parsed)
    const again = editorOf(first.reparsed)

    setPictureLink(picked(again.editor), { href: 'mailto:someone@example.com' })
    const changed = await save(again.editor, first.reparsed)
    expect(changed.image?.hyperlink).toEqual({ href: 'mailto:someone@example.com' })
    expect(changed.clickTarget).toBe('mailto:someone@example.com')

    const third = editorOf(changed.reparsed)
    setPictureLink(picked(third.editor), null)
    const removed = await save(third.editor, changed.reparsed)
    expect(removed.xml).not.toContain('hlinkClick')
    expect(removed.image?.hyperlink).toBeUndefined()
    expect(removed.image).toMatchObject({ widthPx: 100, heightPx: 50 })
    expect(removed.xml).toContain('descr="A logo"')
    for (const e of [editor, again.editor, third.editor]) e.destroy()
  })

  it('leads to a place in the document through a relationship inside the file', async () => {
    const { editor, parsed } = await open(amongText(inline()))
    setPictureLink(picked(editor), { href: '#Chapter_1' })
    const out = await save(editor, parsed)
    expect(out.hyperlinks).toEqual([
      expect.objectContaining({ target: '#Chapter_1', external: false }),
    ])
    expect(out.image?.hyperlink).toEqual({ href: '#Chapter_1' })
    editor.destroy()
  })
})

describe('a link on a picture text wraps around', () => {
  it('stays floating where it is, in the editor and in the file', async () => {
    const { editor, parsed } = await open(amongText(anchored))
    const before = pictureNode(editor)
    expect(before.attrs.wrap).toBeTruthy()
    setPictureLink(picked(editor), LINK)
    expect(unlinked(pictureNode(editor).attrs)).toEqual(unlinked(before.attrs))

    const out = await save(editor, parsed)
    expect(out.image?.hyperlink).toEqual(LINK)
    expect(out.image).toMatchObject({
      wrap: before.attrs.wrap,
      offsetXEmu: 360000,
      offsetYEmu: 120000,
      widthPx: 100,
      heightPx: 50,
    })
    for (const kept of ['<wp:wrapSquare wrapText="bothSides"/>', 'descr="A photo"', '<wp:anchor '])
      expect(out.xml).toContain(kept)
    // Word looks for a floating picture's link on the drawing, not around its run
    expect(out.xml).not.toContain('<w:hyperlink')
    expect(picked(editorOf(out.reparsed).editor).link).toEqual(LINK)
    editor.destroy()
  })
})

describe('a link on a picture paragraph', () => {
  it('links the picture alone in its paragraph as the character it is', async () => {
    const { editor, parsed } = await open(alone(inline()))
    const before = pictureNode(editor)
    expect(before.type.name).toBe('docInlineImage')
    expect(editor.state.doc.child(0).childCount).toBe(1)
    const target = picked(editor)
    expect(target).toMatchObject({ inline: true, link: null })
    setPictureLink(target, LINK)
    expect(unlinked(pictureNode(editor).attrs)).toEqual(unlinked(before.attrs))
    editor.commands.undo()
    expect(pictureNode(editor).attrs).toEqual(before.attrs)
    editor.commands.redo()

    const out = await save(editor, parsed)
    expect(out.xml).not.toContain('aidocs-hlink:')
    expect(out.clickTarget).toBe('https://example.com/?a=1&b=2')
    expect(out.block).toBeUndefined()
    expect(out.image?.hyperlink).toEqual(LINK)
    expect(out.image).toMatchObject({ widthPx: 100, heightPx: 50 })
    for (const kept of ['descr="A logo"', '<a:srcRect l="10000" r="5000"/>', '<wp:inline '])
      expect(out.xml).toContain(kept)
    const again = editorOf(out.reparsed)
    expect(picked(again.editor).link).toEqual(LINK)
    setPictureLink(picked(again.editor), null)
    const removed = await save(again.editor, out.reparsed)
    expect(removed.xml).not.toContain('hlinkClick')
    expect(removed.xml).toContain('descr="A logo"')
    expect(removed.image).toMatchObject({ widthPx: 100, heightPx: 50 })
    expect(removed.image?.hyperlink).toBeUndefined()
    editor.destroy()
    again.editor.destroy()
  })

  it('links the floating picture block of the file and keeps its size and alternative text', async () => {
    const { editor, parsed } = await open(alone(anchored))
    const before = pictureNode(editor)
    expect(before.type.name).toBe('docProtected')
    const target = picked(editor)
    expect(target).toMatchObject({ inline: false, link: null })
    setPictureLink(target, LINK)
    expect(unlinked(pictureNode(editor).attrs)).toEqual(unlinked(before.attrs))
    editor.commands.undo()
    expect(pictureNode(editor).attrs).toEqual(before.attrs)
    editor.commands.redo()

    const out = await save(editor, parsed)
    expect(out.xml).not.toContain('aidocs-hlink:')
    expect(out.clickTarget).toBe('https://example.com/?a=1&b=2')
    expect(out.block).toMatchObject({
      imageHlink: LINK,
      imageAlt: 'A photo',
      imageWidthPx: 100,
      imageHeightPx: 50,
      imageWrap: before.attrs.imageWrap,
    })
    const again = editorOf(out.reparsed)
    expect(picked(again.editor).link).toEqual(LINK)
    setPictureLink(picked(again.editor), null)
    const removed = await save(again.editor, out.reparsed)
    expect(removed.xml).not.toContain('hlinkClick')
    expect(removed.block).toMatchObject({ imageAlt: 'A photo', imageWidthPx: 100 })
    expect(removed.block?.imageHlink).toBeUndefined()
    editor.destroy()
    again.editor.destroy()
  })

  it('goes with a picture that leaves its line for a preset place on the page', async () => {
    // a cropped picture cannot be written again as a block; this one is whole
    const whole = inline().replace('<a:srcRect l="10000" r="5000"/>', '')
    const { editor, parsed } = await open(amongText(whole))
    setPictureLink(picked(editor), LINK)
    expect(arrangeStateOf(editor, null).canPosition).toBe(true)
    commandRunner(editor)('picture-position', 'left,top')
    const moved = pictureNode(editor)
    expect(moved.type.name).toBe('docProtected')
    expect(moved.attrs.imageHlink).toEqual(LINK)
    const out = await save(editor, parsed)
    expect(out.xml).not.toContain('aidocs-hlink:')
    expect(out.clickTarget).toBe('https://example.com/?a=1&b=2')
    editor.destroy()
  })
})

describe('a linked picture made in Word', () => {
  const body = `<w:p>${text('See ')}<w:hyperlink r:id="rId20" w:history="1"><w:r>${wordInline}</w:r></w:hyperlink>${text(' here.')}</w:p>`

  it('shows its address, and an untouched save keeps every byte of the document part', async () => {
    const { editor, parsed, source } = await open(body, wordRels)
    expect(picked(editor).link).toEqual({ href: 'https://word.example/page' })
    const out = await save(editor, parsed)
    const was = await (await JSZip.loadAsync(source)).file('word/document.xml')!.async('string')
    expect(out.xml).toBe(was)
    editor.destroy()
  })

  it('keeps the link when the text around it is edited', async () => {
    const { editor, parsed } = await open(body, wordRels)
    editor.view.dispatch(editor.state.tr.insertText('Look: ', 1))
    const out = await save(editor, parsed)
    expect(out.xml).toContain('Look: ')
    expect(out.image?.hyperlink).toEqual({ href: 'https://word.example/page' })
    expect(out.xml).toContain(
      `<wp:docPr id="1" name="Picture 1" descr="A logo">${click('rId20')}</wp:docPr>`,
    )
    expect(out.xml).toMatch(
      /<w:hyperlink r:id="[^"]+"[^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:drawing>/,
    )
    editor.destroy()
  })

  it('changes the drawing and the link around it together, and takes both off', async () => {
    const { editor, parsed } = await open(body, wordRels)
    setPictureLink(picked(editor), { href: 'https://new.example/' })
    expect(picked(editor).link).toEqual({ href: 'https://new.example/' })
    const changed = await save(editor, parsed)
    expect(changed.clickTarget).toBe('https://new.example/')
    expect(changed.image?.hyperlink).toEqual({ href: 'https://new.example/' })
    const wrapId = /<w:hyperlink r:id="([^"]+)"/.exec(changed.xml)?.[1]
    expect(changed.hyperlinks.find((r) => r.id === wrapId)?.target).toBe('https://new.example/')
    // the copy Word keeps on the picture follows
    const copyId = /<pic:cNvPr\b[^>]*><a:hlinkClick r:id="([^"]+)"/.exec(changed.xml)?.[1]
    expect(changed.hyperlinks.find((r) => r.id === copyId)?.target).toBe('https://new.example/')

    const again = editorOf(changed.reparsed)
    setPictureLink(picked(again.editor), null)
    expect(picked(again.editor).link).toBeNull()
    const removed = await save(again.editor, changed.reparsed)
    expect(removed.xml).not.toContain('hlinkClick')
    expect(removed.xml).not.toContain('<w:hyperlink')
    expect(removed.image).toMatchObject({ widthPx: 100, heightPx: 50 })
    editor.destroy()
    again.editor.destroy()
  })

  it('reads the link around a picture that has none of its own', async () => {
    const wrapped = `<w:p><w:hyperlink r:id="rId20"><w:r>${inline()}</w:r></w:hyperlink>${text(' tail')}</w:p>`
    const { editor } = await open(wrapped, wordRels)
    expect(pictureNode(editor).attrs.hlink).toBeNull()
    expect(picked(editor).link).toEqual({ href: 'https://word.example/page' })
    // taking it off leaves the picture, unlinked
    setPictureLink(picked(editor), null)
    expect(pictureNode(editor).marks).toHaveLength(0)
    expect(picked(editor).link).toBeNull()
    editor.destroy()
  })

  it('takes the link around it along to a preset place on the page', async () => {
    // a cropped picture cannot be written again as a block; this one is whole
    const whole = inline().replace('<a:srcRect l="10000" r="5000"/>', '')
    const wrapped = `<w:p>${text('See ')}<w:hyperlink r:id="rId20"><w:r>${whole}</w:r></w:hyperlink>${text(' tail')}</w:p>`
    const { editor, parsed } = await open(wrapped, wordRels)
    expect(pictureNode(editor).attrs.hlink).toBeNull()
    expect(arrangeStateOf(editor, null).canPosition).toBe(true)
    commandRunner(editor)('picture-position', 'left,top')
    const moved = pictureNode(editor)
    expect(moved.type.name).toBe('docProtected')
    // the block has no run to stand in a link: the address goes on the picture
    expect(moved.attrs.imageHlink).toEqual({ href: 'https://word.example/page' })
    expect(picked(editor).link).toEqual({ href: 'https://word.example/page' })
    const out = await save(editor, parsed)
    expect(out.xml).not.toContain('aidocs-hlink:')
    expect(out.clickTarget).toBe('https://word.example/page')
    expect(out.block).toMatchObject({ imageHlink: { href: 'https://word.example/page' } })
    // the link left the line with the picture
    expect(out.xml).not.toContain('<w:hyperlink')
    editor.destroy()
  })
})

describe('what Insert Link works on', () => {
  it('is the text when text is selected, and the picture when a picture is', async () => {
    const { editor, pos } = await open(amongText(inline()))
    expect(linkSubject(editor).kind).toBe('picture')
    expect(selectedPictureLink(editor)?.pos).toBe(pos)
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 2, 5)))
    expect(linkSubject(editor).kind).toBe('text')
    expect(selectedPictureLink(editor)).toBeNull()
    editor.destroy()
  })

  it('is nothing for an object that can hold no link, so its text cannot replace the object', async () => {
    const vml =
      '<w:pict><v:shape id="p1" style="width:75pt;height:37.5pt"><v:imagedata r:id="rId10"/></v:shape></w:pict>'
    for (const xml of [amongText(vml), alone(vml)]) {
      const { editor, pos } = await open(xml)
      expect(pos).toBeGreaterThanOrEqual(0)
      expect(linkSubject(editor).kind).toBe('none')
      editor.destroy()
    }
    const { editor } = await open(`<w:p>${text('Only text')}</w:p>`)
    insertShapeAt(editor, 'rect')
    let shape = -1
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === 'docProtected' && node.attrs.textboxes) shape = at
    })
    editor.view.dispatch(
      editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, shape)),
    )
    expect(linkSubject(editor).kind).toBe('none')
    editor.destroy()
  })

  it('adds nothing to a transaction when the link is the one the picture has', async () => {
    const { editor } = await open(amongText(inline()))
    const tr = editor.state.tr
    expect(pictureLinkTr(tr, picked(editor), null)).toBe(false)
    expect(pictureLinkTr(tr, picked(editor), { href: '   ' })).toBe(false)
    expect(tr.docChanged).toBe(false)
    editor.destroy()
  })
})

describe('a link on a picture of a header or a text box', () => {
  /** the picture of a story, linked through the editor's own run conversion */
  const linkRuns = (runs: Run[], link: PictureHyperlink | null): Run[] =>
    inlineToRuns(
      (runsToInline(runs) as PmNode[]).map((node) =>
        node.type === 'docInlineImage' ? { ...node, attrs: { ...node.attrs, hlink: link } } : node,
      ),
    )

  it('is written to the header part with a relationship of that part', async () => {
    const header = `<w:p>${text('Company ')}<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="12" name="Picture 12" descr="Mark"/>${graphic(undefined, 'rId1')}</wp:inline></w:drawing></w:r></w:p>`
    const bytes = await buildDocx({
      bodyXml: `<w:p>${text('body')}</w:p>`,
      withImage: true,
      headerXml: header,
      headerRelsXml:
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>',
    })
    const parsed = await parseDocx(bytes)
    const state: HfSectionState = {
      sections: readSections(parsed),
      edits: {},
      links: {},
      parsed: { hfParts: parsed.hfParts },
    }
    const value = resolveHf(state, 0, 'header', 'default').value!
    const paras: HfParagraph[] = value.paras!.map((p) => ({ ...p, runs: linkRuns(p.runs, LINK) }))
    const edit = withHfEdit(state, 0, 'header', 'default', { ...value, paras })
    expect(edit).not.toBeNull()
    const plan = pmDocToSavePlan(blocksToPmDoc(parsed.blocks) as never, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks, hfSaveOptions({ ...state, ...edit! }))
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('word/header1.xml')!.async('string')
    const rels = await zip.file('word/_rels/header1.xml.rels')!.async('string')
    expect(xml).not.toContain('aidocs-hlink:')
    const rId = /<a:hlinkClick\b[^>]*r:id="([^"]*)"/.exec(xml)?.[1]
    expect(rId).toBeTruthy()
    expect(rels).toContain(
      `<Relationship Id="${rId}" Type="${HLINK_TYPE}" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/>`,
    )
    expect(xml).toContain('descr="Mark"')
    expect(xml).toContain('Company ')
    // the document part has no relationship it does not use
    const docRels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(docRels).not.toContain('example.com')
    // opened again, the header's picture has its link
    const again = await parseDocx(saved)
    const reopened = resolveHf(
      { sections: readSections(again), edits: {}, links: {}, parsed: { hfParts: again.hfParts } },
      0,
      'header',
      'default',
    ).value!
    const run = reopened.paras!.flatMap((p) => p.runs).find((r) => r.image)!
    expect(run.image!.hyperlink).toEqual(LINK)
  })

  it('links a picture in a text box picked with a right-click, and the box hands it to the document', async () => {
    const box =
      '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<mc:Choice Requires="wps"><w:drawing><wp:anchor behindDoc="0" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/><wp:extent cx="3000000" cy="1700000"/>' +
      `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/>' +
      `<wps:txbx><w:txbxContent><w:p>${text('Boxed ')}<w:r>${inline()}</w:r></w:p></w:txbxContent></wps:txbx>` +
      '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p>${text('first')}</w:p>${box}<w:p>${text('last')}</w:p>`,
        withImage: true,
      }),
    )
    const host = document.createElement('div')
    document.body.appendChild(host)
    const main = new Editor({
      element: host,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const img = main.view.dom.querySelector('.doc-textbox img.doc-inline-img')
    expect(selectSubEditorPicture(main, img)).toBe(true)
    let at = -1
    main.state.doc.forEach((node, pos) => {
      if (node.type.name === 'docProtected') at = pos
    })
    // the box alone is an object that holds no link
    main.view.dispatch(main.state.tr.setSelection(NodeSelection.create(main.state.doc, at)))
    const target = picked(main)
    expect(target.editor).not.toBe(main)
    expect(target.link).toBeNull()
    expect(setPictureLink(target, LINK)).toBe(true)

    const out = await save(main, parsed)
    const boxXml = /<w:txbxContent>.*?<\/w:txbxContent>/s.exec(out.xml)![0]
    expect(boxXml).toContain('Boxed ')
    expect(boxXml.match(/<w:drawing>/g)).toHaveLength(1)
    expect(out.xml).not.toContain('aidocs-hlink:')
    const rId = /<a:hlinkClick\b[^>]*r:id="([^"]*)"/.exec(boxXml)?.[1]
    expect(out.hyperlinks.find((r) => r.id === rId)).toMatchObject({
      target: 'https://example.com/?a=1&b=2',
      external: true,
    })
    for (const kept of ['descr="A logo"', '<a:srcRect l="10000" r="5000"/>'])
      expect(boxXml).toContain(kept)
    // opened again, the box's picture has its link
    const again = editorOf(out.reparsed)
    const boxes = again.editor.state.doc.nodeAt(at)?.attrs.textboxes as
      Array<{ paras: Array<{ runs: Run[] }> }> | undefined
    const run = boxes?.flatMap((b) => b.paras.flatMap((p) => p.runs)).find((r) => r.image)
    expect(run?.image?.hyperlink).toEqual(LINK)
    main.destroy()
    again.editor.destroy()
    host.remove()
  })

  it('goes through the run conversion a text box commits its text with', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: amongText(inline()), withImage: true }),
    )
    const runs = parsed.blocks.flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
    const linked = linkRuns(runs, LINK)
    const image = linked.find((run) => run.image)!.image!
    expect(image.hyperlink).toEqual(LINK)
    expect(image.xml).toContain('aidocs-hlink:')
    // the committed runs come back into the box's editor as the link they hold now
    const back = linkRuns(linked, LINK).find((run) => run.image)!.image!
    expect(back.xml).toBe(image.xml)
    const off = linkRuns(linked, null).find((run) => run.image)!.image!
    expect(off.hyperlink).toBeUndefined()
    expect(off.xml).toBe(runs.find((run) => run.image)!.image!.xml)
  })
})
