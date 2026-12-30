import type { Editor } from '@tiptap/core'
import { Fragment, type Node as PmNode, type ResolvedPos } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { NodeSelection, Selection, TextSelection, type Transaction } from '@tiptap/pm/state'
import { pictureLinkToken, withPictureLink } from '@genoffice/docx-engine'
import { heldPictureXml } from './convert'
import { dataUrlHead } from './picture-bytes'
import { picturePixelSize } from './picture-density'
import { pictureVectorAttr } from './picture-vectors'

export interface NewPicture {
  dataUrl: string
  /** the picture as an SVG data URL: what the page draws while the bitmap is this one */
  vectorUrl?: string
  base64: string
  mime: string
  widthPx: number
  heightPx: number
  label: string
  altText?: string
  /** the outside file the picture stays linked to */
  linkTarget?: string
}

/** a picture's drawing naming the file it is linked to, when it is */
const heldLinked = (xml: string, picture: NewPicture): string =>
  xml && picture.linkTarget ? withPictureLink(xml, pictureLinkToken(picture.linkTarget)) : xml

function cellDepthOf($pos: ResolvedPos): number {
  for (let depth = $pos.depth; depth > 0; depth--) {
    const name = $pos.node(depth).type.name
    if (name === 'docTableCell' || name === 'docTableHeader' || name === 'hfCell') return depth
  }
  return -1
}

const contentWidthPx = (dom: unknown): number => {
  if (!(dom instanceof HTMLElement)) return 0
  const style = getComputedStyle(dom)
  const pad = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight)
  return Math.floor(dom.clientWidth - (Number.isFinite(pad) ? pad : 0))
}

/** the column of a US Letter page: stands in while the page is not laid out */
const UNMEASURED_COLUMN_PX = 624

/** a table's box is the table's own width: its column is what the page layout gives it */
function tableColumnPx(table: HTMLElement): number {
  const style = getComputedStyle(table)
  const stated = (name: string) => parseFloat(style.getPropertyValue(name)) || 0
  return Math.floor(stated('--col-w') || stated('--doc-content-w'))
}

/**
 * The column a body block sits in (0 when not laid out). Its box is the column
 * less its indents in a column section too, where the layout states the width.
 */
function blockColumnPx(dom: unknown): number {
  // a section break's strip spans the page, whatever its section's margins
  if (!(dom instanceof HTMLElement) || dom.dataset.sectBreak) return 0
  if (dom.matches('table, .doc-table')) return tableColumnPx(dom)
  if (!(dom.offsetWidth > 0)) return 0
  const style = getComputedStyle(dom)
  const margins = parseFloat(style.marginLeft) + parseFloat(style.marginRight)
  return Math.floor(dom.offsetWidth + (Number.isFinite(margins) ? margins : 0))
}

/**
 * The body blocks a picture replacing the selection lands in or beside,
 * nearest first. A section ends at its break, so what replaces a range sits
 * in the section of the range's end.
 */
function landingBlocks({ $to, empty }: Selection): number[] {
  if ($to.depth > 0) return [$to.before(1)]
  // between blocks: the gap's two sides, or the last selected block and the one after
  const before = $to.nodeBefore ? [$to.pos - $to.nodeBefore.nodeSize] : []
  const after = $to.nodeAfter ? [$to.pos] : []
  return empty ? [...after, ...before] : [...before, ...after]
}

/**
 * The widest a new picture goes in at: the text column it lands in. Word fits
 * a wider picture to the column as it inserts it; one already in a file keeps
 * its stated size. 0 when the page is not laid out.
 */
export function pictureFitWidthPx(view: EditorView): number {
  const { $from } = view.state.selection
  const cellDepth = cellDepthOf($from)
  if (cellDepth > 0) return contentWidthPx(view.nodeDOM($from.before(cellDepth)))
  for (const pos of landingBlocks(view.state.selection)) {
    const column = blockColumnPx(view.nodeDOM(pos))
    if (column > 0) return column
  }
  return contentWidthPx(view.dom)
}

const fitted = (width: number, height: number, maxWidth: number): [number, number] =>
  width > maxWidth
    ? [Math.round(maxWidth), Math.max(1, Math.round((height * maxWidth) / width))]
    : [width, height]

/**
 * The size a pasted picture comes in at. Markup may state one side or none:
 * the picture's own pixels give the rest, in proportion. Null when neither
 * the markup nor the bytes say.
 */
function pastedSize(width: number, height: number, dataUrl: string): [number, number] | null {
  if (width > 0 && height > 0) return [width, height]
  const own = picturePixelSize(dataUrlHead(dataUrl))
  if (!own) return null
  if (width > 0) return [width, Math.max(1, Math.round((width * own.height) / own.width))]
  if (height > 0) return [Math.max(1, Math.round((height * own.width) / own.height)), height]
  return [own.width, own.height]
}

/** the attrs that hold a pasted in-line picture's size and bytes; null for any other node */
function pastedPictureKeys(node: PmNode): { w: string; h: string; src: string } | null {
  const a = node.attrs
  // a picture copied from a document brings its drawing and keeps the size it has there
  if (node.type.name === 'docInlineImage')
    return a.wrap || a.rule || a.xml ? null : { w: 'widthPx', h: 'heightPx', src: 'dataUrl' }
  if (node.type.name === 'docProtected' && a.blockType === 'image' && !a.imageWrap)
    return { w: 'imageWidthPx', h: 'imageHeightPx', src: 'imageDataUrl' }
  return null
}

/**
 * Pictures arriving from another program, sized and fitted to the column like
 * an inserted one (`maxWidth` 0: the page is not laid out, nothing to fit to).
 * Tables keep theirs: a cell is narrower than the column.
 */
export function fitPastedPictures(fragment: Fragment, maxWidth: number): Fragment {
  const out: PmNode[] = []
  fragment.forEach((node) => {
    const a = node.attrs
    const keys = pastedPictureKeys(node)
    const size = keys
      ? pastedSize(Number(a[keys.w]) || 0, Number(a[keys.h]) || 0, String(a[keys.src] ?? ''))
      : null
    if (keys && size) {
      const [width, height] = maxWidth > 0 ? fitted(...size, maxWidth) : size
      const same = width === a[keys.w] && height === a[keys.h]
      out.push(
        same
          ? node
          : node.type.create({ ...a, [keys.w]: width, [keys.h]: height }, node.content, node.marks),
      )
    } else if (node.type.spec.tableRole === 'table' || node.childCount === 0) {
      out.push(node)
    } else {
      out.push(node.copy(fitPastedPictures(node.content, maxWidth)))
    }
  })
  return Fragment.from(out)
}

/** usable width of the cell's box, from its live DOM (0 when not rendered) */
const cellContentWidthPx = (editor: Editor, cellPos: number): number =>
  contentWidthPx(editor.view.nodeDOM(cellPos))

/**
 * Pictures go into the text at the caret like characters, as Word inserts
 * them: side by side in the caret's paragraph, one undo step, none wider than
 * the column or cell. Where the selection is not in a paragraph (a selected
 * object) they take its place in a paragraph of their own. `select` leaves the
 * last one selected (Insert > Picture); otherwise the caret follows it (paste).
 */
function insertPictures(editor: Editor, pictures: NewPicture[], select: boolean): boolean {
  if (pictures.length === 0) return false
  // where the pictures land once the selection has given way
  const { $from } = clearedSelection(editor.state.tr).selection
  // the editor of a header, footer or text box: each run carries its drawing to the save
  const held = !editor.schema.nodes.docProtected
  if (!$from.parent.isTextblock && held) return false
  const cellDepth = cellDepthOf($from)
  const maxWidth =
    cellDepth > 0
      ? cellContentWidthPx(editor, $from.before(cellDepth))
      : held
        ? contentWidthPx(editor.view.dom)
        : pictureFitWidthPx(editor.view) || UNMEASURED_COLUMN_PX
  const { schema } = editor
  const runs = pictures.map(fitPicture(maxWidth)).map((picture) =>
    schema.nodes.docInlineImage.create({
      dataUrl: picture.dataUrl,
      vector: pictureVectorAttr(picture.dataUrl, picture.vectorUrl),
      ...(picture.altText ? { altText: picture.altText } : {}),
      ...(picture.linkTarget ? { link: picture.linkTarget } : {}),
      ...(held ? { xml: heldLinked(heldPictureXml(picture), picture) } : {}),
      widthPx: picture.widthPx,
      heightPx: picture.heightPx,
    }),
  )
  return (
    editor
      .chain()
      // a header's strip is already on screen; the default focus scroll jumps the page
      .focus(undefined, { scrollIntoView: !held })
      .command(({ tr }) => {
        const { from, to, $from: $at } = clearedSelection(tr).selection
        const inText = $at.parent.isTextblock
        const content = Fragment.from(runs)
        tr.replaceWith(from, to, inText ? content : schema.nodes.docParagraph.create(null, content))
        const end = from + content.size + (inText ? 0 : 1)
        const last = runs[runs.length - 1]
        tr.setSelection(
          select
            ? NodeSelection.create(tr.doc, end - last.nodeSize)
            : TextSelection.create(tr.doc, end),
        )
        return true
      })
      .run()
  )
}

/**
 * Selected text, cells or the whole document give way as they do to typing,
 * and the caret stands where the selection began (its first cell for cells).
 * A selected object stays: the pictures take its place.
 */
function clearedSelection(tr: Transaction): Transaction {
  const sel = tr.selection
  if (sel.empty || sel instanceof NodeSelection) return tr
  const start = Math.min(...sel.ranges.map((range) => range.$from.pos))
  tr.deleteSelection()
  return tr.setSelection(Selection.near(tr.doc.resolve(tr.mapping.map(start, -1)), 1))
}

/** the picture just before the caret, selected: what a drop leaves selected once all its files are in */
export function selectPictureBeforeCaret(editor: Editor): void {
  const { selection, tr } = editor.state
  const before = selection.empty ? selection.$from.nodeBefore : null
  if (before?.type.name !== 'docInlineImage') return
  editor.view.dispatch(
    tr.setSelection(NodeSelection.create(tr.doc, selection.from - before.nodeSize)),
  )
}

const fitPicture =
  (maxWidth: number) =>
  (picture: NewPicture): NewPicture => {
    // a cell or strip that is not laid out has no width to fit to
    if (!(maxWidth > 0)) return picture
    const [widthPx, heightPx] = fitted(picture.widthPx, picture.heightPx, maxWidth)
    return { ...picture, widthPx, heightPx }
  }

/** Insert > Icons: the icons sit in the caret's paragraph, the last one selected */
export function insertPicturesInLine(editor: Editor, pictures: NewPicture[]): boolean {
  return insertPictures(editor, pictures, true)
}

export function insertPictureAtSelection(
  editor: Editor,
  picture: NewPicture,
  select = false,
): boolean {
  return insertPictures(editor, [picture], select)
}
