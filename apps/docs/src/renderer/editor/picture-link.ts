/**
 * The hyperlink of the selected picture: Word keeps it on the picture, so
 * Insert Link on a picture links the picture and leaves it where it stands.
 */
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, type Transaction } from '@tiptap/pm/state'
import { samePictureHyperlink, type PictureHyperlink } from '@genoffice/docx-engine'
import { changePictureEditor } from './picture-bytes'

export interface PictureLinkTarget {
  /** the editor that holds the picture: the document, or the header, footer or text box being edited */
  editor: Editor
  pos: number
  /** it stands in a line of text (or floats from one), as against a picture paragraph */
  inline: boolean
  /** where it leads now; null when it has no link */
  link: PictureHyperlink | null
  /**
   * A picture of a header or footer that is no node of an editor: one on a
   * line of its own, or a floating one. Its link is kept with the strip;
   * `set` puts it there as one step of the document's history (`join`: as part
   * of the step before it), false when nothing changed. `editor` is then the
   * editor the focus goes back to.
   */
  strip?: { set: (link: PictureHyperlink | null, join?: boolean) => boolean }
}

/** the selected picture of a header or footer that is no node of an editor, when one is selected */
let stripPicture: (() => PictureLinkTarget | null) | null = null

/** tells Insert Link about the selected strip picture (null: none can be selected any more) */
export function setStripPictureLinkSource(source: (() => PictureLinkTarget | null) | null): void {
  stripPicture = source
}

/** the link a picture in a line of text stands in (a <w:hyperlink> around its run) */
function markLinkOf(node: PmNode): PictureHyperlink | null {
  const mark = node.marks.find((m) => m.type.name === 'link')
  const href = typeof mark?.attrs.href === 'string' ? mark.attrs.href : ''
  if (!href) return null
  const tooltip = typeof mark?.attrs.tooltip === 'string' ? mark.attrs.tooltip : ''
  return { href, ...(tooltip ? { tooltip } : {}) }
}

/** where a picture in a line of text leads: its own link first, as in Word, else the one it stands in */
export function runPictureLinkOf(node: PmNode): PictureHyperlink | null {
  return (node.attrs.hlink as PictureHyperlink | null) ?? markLinkOf(node)
}

// a link is kept on the drawing's wp:docPr: a VML picture has none, a rule is no picture, a group is several
const holdsLink = (attrs: PmNode['attrs']): boolean => {
  const xml = String(attrs.xml ?? '')
  return !attrs.rule && !attrs.layers && (!xml || /<wp:(?:inline|anchor)[\s>]/.test(xml))
}

function pictureAt(editor: Editor): PictureLinkTarget | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (node.type.name === 'docInlineImage') {
    if (!holdsLink(node.attrs) || !node.attrs.dataUrl) return null
    return { editor, pos: sel.from, inline: true, link: runPictureLinkOf(node) }
  }
  if (node.type.name !== 'docProtected' || node.attrs.blockType !== 'image') return null
  if (!node.attrs.imageDataUrl || node.attrs.imageNoHlink) return null
  return {
    editor,
    pos: sel.from,
    inline: false,
    link: (node.attrs.imageHlink as PictureHyperlink | null) ?? null,
  }
}

/**
 * The selected picture a link can be put on: one of the document, or of the
 * header, footer or text box being edited. Null when what is selected is not
 * a picture that can hold a link.
 */
export function selectedPictureLink(editor: Editor): PictureLinkTarget | null {
  // a selected picture of the strip itself comes first: the caret behind it selects nothing
  const strip = stripPicture?.()
  if (strip) return strip
  const target = changePictureEditor(editor)
  return target ? pictureAt(target) : null
}

/** what Insert Link works on: the text at the selection, the selected picture, or nothing */
export type LinkSubject =
  { kind: 'text' } | { kind: 'picture'; target: PictureLinkTarget } | { kind: 'none' }

/**
 * A selected picture takes the link itself. A picture or drawing object that
 * cannot hold one (a VML picture, a rule, a shape, a text box) takes none:
 * the link's text would replace it.
 */
export function linkSubject(editor: Editor): LinkSubject {
  const target = selectedPictureLink(editor)
  if (target) return { kind: 'picture', target }
  const holder = changePictureEditor(editor)
  if (holder && holder !== editor) return { kind: 'none' }
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return { kind: 'text' }
  const name = sel.node.type.name
  return name === 'docInlineImage' || name === 'docProtected' ? { kind: 'none' } : { kind: 'text' }
}

/** where the picture under a click leads, in whichever editor holds it; null when it has no link */
export function pictureLinkUnder(editor: Editor, target: EventTarget | null): string | null {
  const img = (target as Element | null)?.closest?.('img')
  if (!img) return null
  const root = img.closest('.ProseMirror') as (Element & { editor?: Editor }) | null
  const owner = root?.editor ?? editor
  if (owner.isDestroyed) return null
  let href: string | null = null
  owner.state.doc.descendants((node, pos) => {
    if (href !== null) return false
    const name = node.type.name
    if (name !== 'docInlineImage' && !(name === 'docProtected' && node.attrs.blockType === 'image'))
      return true
    if (!owner.view.nodeDOM(pos)?.contains(img)) return true
    const link =
      name === 'docInlineImage'
        ? runPictureLinkOf(node)
        : (node.attrs.imageHlink as PictureHyperlink | null)
    href = link?.href ?? ''
    return false
  })
  return href || null
}

/** a link as it is kept: no blanks around its address and its ScreenTip, null without an address */
function trimmedLink(link: PictureHyperlink | null): PictureHyperlink | null {
  const href = link?.href.trim() ?? ''
  const tooltip = link?.tooltip?.trim() ?? ''
  return href ? { href, ...(tooltip ? { tooltip } : {}) } : null
}

/**
 * The steps that link the picture to `link`, or take its link off (null),
 * added to `tr`. The picture stays the node it is: size, place, wrap, crop
 * and alternative text are untouched. False when nothing changes.
 */
export function pictureLinkTr(
  tr: Transaction,
  target: PictureLinkTarget,
  link: PictureHyperlink | null,
): boolean {
  const { pos } = target
  if (target.strip) return false
  const node = tr.doc.nodeAt(pos)
  if (!node) return false
  const next = trimmedLink(link)
  if (target.inline) {
    if (node.type.name !== 'docInlineImage') return false
    const mark = node.marks.find((m) => m.type.name === 'link')
    if (samePictureHyperlink(next, runPictureLinkOf(node)) && (!mark || next)) return false
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, hlink: next })
    // a <w:hyperlink> the picture stands in follows it, or goes with the link
    if (mark) {
      tr.removeMark(pos, pos + node.nodeSize, mark.type)
      if (next)
        tr.addMark(
          pos,
          pos + node.nodeSize,
          mark.type.create({
            ...mark.attrs,
            href: next.href,
            rId: null,
            anchor: null,
            docLocation: null,
            tooltip: next.tooltip ?? null,
          }),
        )
    }
  } else {
    if (node.type.name !== 'docProtected') return false
    if (samePictureHyperlink(next, node.attrs.imageHlink as PictureHyperlink | null)) return false
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, imageHlink: next })
  }
  tr.setSelection(NodeSelection.create(tr.doc, pos))
  return true
}

/**
 * Links the selected picture, or takes its link off, as one step of its editor's
 * history. `join`: a picture of a header or footer makes it part of the step
 * before it (the bookmark the link leads to).
 */
export function setPictureLink(
  target: PictureLinkTarget,
  link: PictureHyperlink | null,
  join?: boolean,
): boolean {
  if (target.strip) return target.strip.set(trimmedLink(link), join)
  const { editor } = target
  // a text box selected as an object is not typed in, yet its picture takes a link, as it takes new bytes
  const boxed = !!editor.view.dom.closest('.doc-textbox')
  if (!editor.isEditable && !boxed) return false
  const tr = editor.state.tr
  if (!pictureLinkTr(tr, target, link)) return false
  editor.view.dispatch(tr)
  // a text box hands its content to the document when it is asked to, as before a save
  if (boxed) window.dispatchEvent(new Event('ai-docs-commit-tables'))
  return true
}
