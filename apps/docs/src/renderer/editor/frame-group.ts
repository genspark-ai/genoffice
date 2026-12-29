/**
 * Adjacent w:framePr paragraphs with the same frame geometry share one frame
 * in Word: they stack inside it and its height counts once. Each paragraph
 * here is its own box, so the members stack and the last one takes what is
 * left of the frame height, which is only known once the others are laid
 * out: a display-only decoration measured from the DOM.
 */
import { Extension } from '@tiptap/core'
import type { ParaFrame } from '@genoffice/docx-engine'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import { createLineRectsCache } from '../pagination-lines'
import { DOC_CSS_COMMITTED_EVENT, WRAP_WIDTHS_COMMITTED_EVENT } from './cjk-punct-shrink'
import { frameFloatSide, type FrameTextSide } from './para-frame'

export interface FrameGroup {
  frame: ParaFrame
  /** member paragraph positions, two or more */
  members: number[]
  textSide?: FrameTextSide | null
}

/** where a frame's height ends, by the first member's position */
export interface FrameFill {
  /** Vertical positions inside an auto-height page frame, in unzoomed px. */
  offsets?: number[]
  /** index of the member that takes what is left of the height; later ones are past it */
  at: number
  /** px left for that member */
  rest: number
  /** px between that member and the next, which its own margin no longer shows */
  gap?: number
}
type Fills = ReadonlyMap<number, FrameFill>

export const frameGroupKey = new PluginKey<Fills>('frameGroup')

const groupsOf = new WeakMap<ProseMirrorNode, FrameGroup[]>()
const pageFramesOf = new WeakMap<ProseMirrorNode, FrameGroup[]>()

/** Word keeps paragraphs in one frame across differing hSpace/vSpace/anchorLock */
function geometryKey(
  node: ProseMirrorNode,
): { key: string; frame: ParaFrame; textSide: FrameTextSide | null } | null {
  if (!node.isTextblock || !node.attrs.frame || node.attrs.textDirection) return null
  try {
    const f = JSON.parse(String(node.attrs.frame)) as ParaFrame
    if (!f || !(f.wTwips > 0)) return null
    const key = [
      f.wTwips,
      f.hTwips ?? '',
      f.hRule ?? '',
      f.xTwips,
      f.yTwips,
      f.hAnchor ?? '',
      f.vAnchor ?? '',
      f.wrap ?? '',
      f.xAlign ?? '',
      f.yAlign ?? '',
      f.pagePositioned ?? '',
      node.attrs.frameTextSide ?? '',
    ].join('/')
    return { key, frame: f, textSide: node.attrs.frameTextSide ?? null }
  } catch {
    return null
  }
}

export function frameGroups(doc: ProseMirrorNode): FrameGroup[] {
  let groups = groupsOf.get(doc)
  if (groups) return groups
  groups = []
  const found = groups
  const pages: FrameGroup[] = []
  const scan = (parent: ProseMirrorNode, start: number) => {
    let open: (FrameGroup & { key: string }) | null = null
    const finish = () => {
      if (!open) return
      if (open.members.length > 1) found.push(open)
      if (parent === doc && open.frame.pagePositioned) pages.push(open)
    }
    parent.forEach((child, offset) => {
      // a stray bookmark end between two paragraphs shows nothing and splits nothing
      if (child.attrs.invisibleMarker) return
      const pos = start + offset
      const g = geometryKey(child)
      if (g && open && open.key === g.key && !child.attrs.pageBreakBefore) {
        open.members.push(pos)
        return
      }
      finish()
      open = g ? { ...g, members: [pos] } : null
      if (!child.isTextblock && !child.isLeaf) scan(child, pos + 1)
    })
    finish()
  }
  scan(doc, 0)
  groupsOf.set(doc, groups)
  pageFramesOf.set(doc, pages)
  return groups
}

const px = (twips: number) => twips / 15

const pt = (twips: number) => `${(twips / 20).toFixed(2)}pt`

/** classes the measuring pass lifts (styles.css): the member held to the rest of an exact height, the ones past it */
export const HELD_CLASS = 'doc-frame-held'
export const PAST_CLASS = 'doc-frame-past'
const MEASURING_CLASS = 'frame-measuring'

/** what member `i` of `count` adds over its own frame styling; `fill` is undefined until measured */
export function frameMemberDeco(
  frame: ParaFrame,
  i: number,
  count: number,
  fill?: FrameFill,
  textSide?: FrameTextSide | null,
): { style?: string; class?: string } {
  // out of the flow but still a box: a caret that lands in it has somewhere to be
  if (fill && i > fill.at)
    return {
      style: 'position:absolute;height:0;min-height:0;overflow:hidden;visibility:hidden',
      class: PAST_CLASS,
    }
  const out: string[] = []
  const side = frameFloatSide(frame, textSide)
  if (i > 0) {
    if (side) out.push(`clear:${side}`)
    if (frame.vAnchor === 'text' && frame.yTwips > 0) out.push('margin-top:0')
  }
  if (i < count - 1 && frame.vSpaceTwips) out.push('margin-bottom:0')
  let held = false
  if (frame.hTwips) {
    const rest = fill && i === fill.at ? fill.rest : 0
    if (rest <= 0) out.push('height:auto', 'min-height:0', 'overflow:visible')
    else if (frame.hRule === 'exact') {
      held = true
      out.push(
        `height:${rest.toFixed(1)}px`,
        // restated: a decoration change drops the properties the previous one named
        'overflow:hidden',
        // the frame ends at its height: the member's space after is inside it
        `margin-bottom:${frame.vSpaceTwips ? pt(frame.vSpaceTwips) : '0'}`,
      )
    } else out.push('height:auto', `min-height:${rest.toFixed(1)}px`)
  }
  return { ...(out.length ? { style: out.join(';') } : {}), ...(held ? { class: HELD_CLASS } : {}) }
}

class FrameGroupView {
  private raf = 0
  private resizeObserver?: ResizeObserver
  private width = 0

  constructor(private view: EditorView) {
    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.schedule)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.schedule)
    document.fonts?.addEventListener('loadingdone', this.schedule)
    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        if (view.dom.offsetWidth === this.width) return
        this.width = view.dom.offsetWidth
        this.schedule()
      })
      this.resizeObserver.observe(view.dom)
    }
    this.schedule()
  }

  update() {
    this.schedule()
  }

  destroy() {
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.schedule)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.schedule)
    document.fonts?.removeEventListener('loadingdone', this.schedule)
    this.resizeObserver?.disconnect()
    if (this.raf) cancelAnimationFrame(this.raf)
  }

  private schedule = () => {
    if (this.raf) return
    this.raf = requestAnimationFrame(() => {
      this.raf = 0
      this.measure()
    })
  }

  private measure() {
    const { view } = this
    if (!view.dom.isConnected) return
    const groups = frameGroups(view.state.doc).filter(
      (g) => g.frame.hTwips || g.frame.pagePositioned,
    )
    const applied = frameGroupKey.getState(view.state) ?? new Map<number, FrameFill>()
    if (groups.length === 0 && applied.size === 0) return
    // PDF export parks the editor subtree: a layout read would lay it out again per print chunk
    if (view.dom.closest('.app.pv-exporting')) return
    const next = new Map<number, FrameFill>()
    let changed = false
    // held and hidden members are laid out by their text while they are read
    const lift = groups.some((g) => g.frame.hRule === 'exact' && applied.has(g.members[0]))
    const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
    if (lift) {
      obs?.stop()
      view.dom.classList.add(MEASURING_CLASS)
    }
    const fills = groups.map((g) => this.fillOf(g, applied.get(g.members[0])))
    if (lift) {
      view.dom.classList.remove(MEASURING_CLASS)
      obs?.start()
    }
    for (const [n, g] of groups.entries()) {
      const had = applied.get(g.members[0])
      const now = fills[n]
      // a group that is not laid out right now keeps what it has
      if (now === null) {
        if (had) next.set(g.members[0], had)
        continue
      }
      const same =
        !!had &&
        had.at === now.at &&
        had.offsets?.length === now.offsets?.length &&
        (!now.offsets || now.offsets.every((y, i) => Math.abs(y - had.offsets![i]) < 0.1)) &&
        Math.abs(now.rest - had.rest) < 0.5 &&
        Math.abs((now.gap ?? 0) - (had.gap ?? 0)) < 0.5
      if (!same) changed = true
      next.set(g.members[0], same ? had : now)
    }
    if (!changed && next.size === applied.size) return
    view.dispatch(view.state.tr.setMeta(frameGroupKey, next).setMeta('addToHistory', false))
  }

  /** null = not laid out right now (hidden, not mounted) */
  private fillOf(g: FrameGroup, had: FrameFill | undefined): FrameFill | null {
    const els = g.members.map((pos) => this.view.nodeDOM(pos))
    const first = els[0]
    if (!(first instanceof HTMLElement) || first.offsetWidth === 0) return null
    if (g.frame.pagePositioned) {
      if (!first.parentElement?.classList.contains('doc-frame-anchor')) return null
      // Each paragraph is absolutely positioned. Use its natural line boxes
      // and the larger of adjacent paragraph spacings, never its shifted Y.
      let bottom = 0
      let after = 0
      const offsets: number[] = []
      for (const [i, el] of els.entries()) {
        if (!(el instanceof HTMLElement)) return null
        const css = getComputedStyle(el)
        const before = parseFloat(css.marginTop) || 0
        const y = bottom + Math.max(before, after)
        offsets.push(y - before)
        const height = parseFloat(css.height) || el.offsetHeight
        const attrs = this.view.state.doc.nodeAt(g.members[i])?.attrs
        const pitch = attrs?.lineRule === 'exact' ? px(Number(attrs.lineRawTwips)) : 0
        // A fallback CJK face can extend the measured single line beyond the
        // exact pitch. Don't compound that overhang down a column of numbers.
        if (pitch > 0) {
          const zoom = el.getBoundingClientRect().width / el.offsetWidth || 1
          const lines = height < 1.5 * pitch ? 1 : createLineRectsCache()(el, zoom).length
          bottom = y + Math.max(1, lines) * pitch
        } else bottom = y + height
        after = parseFloat(css.marginBottom) || 0
      }
      return { at: els.length - 1, rest: 0, offsets }
    }
    const top = first.getBoundingClientRect().top
    // the boxes are drawn zoomed
    const drawn = first.getBoundingClientRect().width / first.offsetWidth || 1
    const height = px(g.frame.hTwips ?? 0)
    const exact = g.frame.hRule === 'exact'
    let y = 0
    let below = 0
    let shift = 0
    for (let i = 0; i < els.length; i++) {
      const el = els[i]
      if (!(el instanceof HTMLElement)) return null
      const above = y
      y = (el.getBoundingClientRect().top - top) / drawn + shift
      // the held member's own space after is off: the members below it sit that much off
      if (exact && had?.gap !== undefined && i === had.at + 1) {
        shift = had.gap - (y - below)
        y += shift
      }
      // starts at or past the end: the member before it ends the frame
      if (exact && i > 0 && y >= height - 0.5)
        return { at: i - 1, rest: height - above, gap: y - below }
      below = y + el.offsetHeight
    }
    return { at: els.length - 1, rest: height - y }
  }
}

export const FrameGroupExtension = Extension.create({
  name: 'frameGroup',
  addProseMirrorPlugins() {
    return [
      new Plugin<Fills>({
        key: frameGroupKey,
        state: {
          init: () => new Map(),
          apply(tr, old) {
            const meta = tr.getMeta(frameGroupKey) as Fills | undefined
            if (meta) return meta
            if (!tr.docChanged || old.size === 0) return old
            const mapped = new Map<number, FrameFill>()
            for (const [pos, fill] of old) mapped.set(tr.mapping.map(pos), fill)
            return mapped
          },
        },
        props: {
          decorations(state) {
            const groups = frameGroups(state.doc)
            const pages = pageFramesOf.get(state.doc) ?? []
            if (groups.length === 0 && pages.length === 0) return null
            const fills = frameGroupKey.getState(state)
            const decos: Decoration[] = []
            // Keep a zero-height anchor in document order. The page-relative
            // float pass can then place the editable paragraph in both the
            // continuous editor and each print clone, even after reflow.
            for (const { frame, members } of pages) {
              const offsets = fills?.get(members[0])?.offsets
              members.forEach((pos, i) => {
                const node = state.doc.nodeAt(pos)!
                const left = Number(node.attrs.indentLeft ?? 0)
                const right = Number(node.attrs.indentRight ?? 0)
                decos.push(
                  Decoration.node(pos, pos + node.nodeSize, {
                    nodeName: 'div',
                    class: node.attrs.pageBreakBefore
                      ? 'doc-frame-anchor page-break-before'
                      : 'doc-frame-anchor',
                    'data-pv-pagerel': '1',
                    style: [
                      `--frame-top:calc(${pt(frame.yTwips)} + ${offsets?.[i] ?? 0}px - var(--doc-margin-top,0px))`,
                      `--frame-left:${pt(left)}`,
                      `--frame-width:${pt(Math.max(1, frame.wTwips - left - right))}`,
                    ].join(';'),
                  }),
                )
              })
            }
            for (const g of groups) {
              const fill = fills?.get(g.members[0])
              g.members.forEach((pos, i) => {
                const deco = frameMemberDeco(g.frame, i, g.members.length, fill, g.textSide)
                if (!deco.style && !deco.class) return
                const node = state.doc.nodeAt(pos)!
                decos.push(Decoration.node(pos, pos + node.nodeSize, deco))
              })
            }
            return DecorationSet.create(state.doc, decos)
          },
        },
        view: (view) => new FrameGroupView(view),
      }),
    ]
  },
})
