import { Extension, type Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'

/**
 * Pages painted by their own picture keep their authored colours on the dark
 * page (dark-page.ts). A page-sized picture behind the text — a cover, or any
 * page of a PDF opened in Docs, whose background arrives as one picture — is
 * the page's paper: its text was set to contrast with that picture, not with
 * white paper, so remapping it for the dark paper turns white type on a navy
 * cover into near-black. Like a filled text box, the blocks of such a page are
 * a light island: the class below stops every dark twin rule in styles.css.
 *
 * A page runs from the block carrying the picture to the next block that
 * starts a page (w:pageBreakBefore, a section break).
 */
export const PAINTED_PAGE_CLASS = 'doc-painted-page'

/** share of the page a picture must cover, each way, to paint it */
const COVER_RATIO = 0.9
/** how far from the page's top-left corner (share of the page) it may start */
const ORIGIN_SLACK = 0.05
const EMU_PER_PX = 9525

export interface PageSizePx {
  width: number
  height: number
}

interface PaintedPagesStorage {
  pages: PageSizePx[]
}

declare module '@tiptap/core' {
  interface Storage {
    paintedPages: PaintedPagesStorage
  }
}

const pluginKey = new PluginKey<DecorationSet>('paintedPages')
const REFRESH = 'paintedPagesRefresh'

interface PictureGeom {
  wrap: unknown
  relH: unknown
  relV: unknown
  xEmu: unknown
  yEmu: unknown
  width: unknown
  height: unknown
}

function paintsPage(g: PictureGeom, pages: readonly PageSizePx[]): boolean {
  if (g.wrap !== 'behind' || g.relH !== 'page' || g.relV !== 'page') return false
  const w = Number(g.width)
  const h = Number(g.height)
  const x = Number(g.xEmu ?? 0) / EMU_PER_PX
  const y = Number(g.yEmu ?? 0) / EMU_PER_PX
  if (!(w > 0 && h > 0) || !Number.isFinite(x) || !Number.isFinite(y)) return false
  return pages.some(
    (p) =>
      w >= p.width * COVER_RATIO &&
      h >= p.height * COVER_RATIO &&
      Math.abs(x) <= p.width * ORIGIN_SLACK &&
      Math.abs(y) <= p.height * ORIGIN_SLACK,
  )
}

/** does the block carry a picture behind the text that covers its page? */
export function blockPaintsPage(node: PmNode, pages: readonly PageSizePx[]): boolean {
  const a = node.attrs
  if (
    paintsPage(
      {
        wrap: a.imageWrap,
        relH: a.imageRelH,
        relV: a.imageRelV,
        xEmu: a.imageOffsetXEmu,
        yEmu: a.imageOffsetYEmu,
        width: a.imageWidthPx,
        height: a.imageHeightPx,
      },
      pages,
    )
  )
    return true
  let found = false
  node.forEach((child) => {
    if (found || child.type.name !== 'docInlineImage') return
    const c = child.attrs
    found = paintsPage(
      {
        wrap: c.wrap,
        relH: c.relH,
        relV: c.relV,
        xEmu: c.offsetXEmu,
        yEmu: c.offsetYEmu,
        width: c.widthPx,
        height: c.heightPx,
      },
      pages,
    )
  })
  return found
}

function startsPage(node: PmNode): boolean {
  return (
    node.attrs.pageBreakBefore === true ||
    (node.type.name === 'docProtected' && node.attrs.label === 'Section break paragraph')
  )
}

/** the top-level blocks of every painted page, as node decorations */
export function paintedPageDecorations(doc: PmNode, pages: readonly PageSizePx[]): DecorationSet {
  if (pages.length === 0) return DecorationSet.empty
  const decorations: Decoration[] = []
  let painted = false
  doc.forEach((node, offset) => {
    if (startsPage(node)) painted = false
    if (!painted && blockPaintsPage(node, pages)) painted = true
    if (painted) {
      decorations.push(
        Decoration.node(offset, offset + node.nodeSize, { class: PAINTED_PAGE_CLASS }),
      )
    }
  })
  return decorations.length > 0 ? DecorationSet.create(doc, decorations) : DecorationSet.empty
}

export const PaintedPagesExtension = Extension.create<object, PaintedPagesStorage>({
  name: 'paintedPages',
  addStorage() {
    return { pages: [] }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    return [
      new Plugin<DecorationSet>({
        key: pluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply: (tr, old, _oldState, newState) =>
            tr.docChanged || tr.getMeta(REFRESH)
              ? paintedPageDecorations(newState.doc, storage.pages)
              : old,
        },
        props: {
          decorations: (state) => pluginKey.getState(state),
        },
      }),
    ]
  },
})

/** the page sizes (px) of the document's sections, which decide what covers a page */
export function setPaintedPageSizes(editor: Editor, pages: PageSizePx[]): void {
  const storage = editor.storage.paintedPages as PaintedPagesStorage | undefined
  if (!storage) return
  const same =
    storage.pages.length === pages.length &&
    storage.pages.every((p, i) => p.width === pages[i]!.width && p.height === pages[i]!.height)
  if (same) return
  storage.pages = pages
  if (!editor.isDestroyed) editor.view.dispatch(editor.state.tr.setMeta(REFRESH, true))
}
