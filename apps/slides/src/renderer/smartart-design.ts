/** What the SmartArt Design tab does to the real diagram that is selected, and the item picked in it. */
import type {
  GroupRenderNode,
  RenderNode,
  RenderTextLayout,
  SmartArtTextItem,
} from '@genoffice/pptx-render'
import {
  DGM_COLOR_CHOICES,
  type DgmColorChoice,
} from '../../../../packages/pptx-engine/src/dgm-colors'
import { canEditDgmNode } from '../../../../packages/pptx-engine/src/dgm-nodes'
import {
  DGM_QUICK_STYLES,
  type DgmQuickStyle,
} from '../../../../packages/pptx-engine/src/dgm-quick-styles'
import { REAL_DIAGRAM_LAYOUTS } from '../../../../packages/pptx-engine/src/smartart-layout'
import type { AddSmartArtOp, SmartArtEdit, SmartArtNodeAction } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { editCommitted, flushActiveEdit } from './active-edit'
import type { StringKey } from './i18n/locale'
import { SMARTART_GALLERY, type SmartArtDef } from './insert-presets'

export const smartArtColorChoice = (key: string): DgmColorChoice | undefined =>
  DGM_COLOR_CHOICES.find((c) => c.key === key)
export const smartArtQuickStyle = (key: string): DgmQuickStyle | undefined =>
  DGM_QUICK_STYLES.find((s) => s.key === key)

/** The label of a colour choice: PowerPoint's name for it, in the UI language */
export function colorChoiceLabel(c: DgmColorChoice): {
  key: StringKey
  params?: Record<string, number>
} {
  const n = typeof c.group === 'number' ? { n: c.group } : undefined
  switch (c.kind) {
    case 'dark1Outline':
      return { key: 'ribbonSmartArtDark1Outline' }
    case 'dark2Outline':
      return { key: 'ribbonSmartArtDark2Outline' }
    case 'dark2Fill':
      return { key: 'ribbonSmartArtDark2Fill' }
    case 'colorful':
      return { key: 'ribbonSmartArtColorfulAccents' }
    case 'outline':
      return { key: 'ribbonSmartArtColoredOutline', params: n }
    case 'fill':
      return { key: 'ribbonSmartArtColoredFill', params: n }
    case 'gradientRange':
      return { key: 'ribbonSmartArtGradientRange', params: n }
    case 'gradientLoop':
      return { key: 'ribbonSmartArtGradientLoop', params: n }
    case 'transparentRange':
      return { key: 'ribbonSmartArtTransparentRange', params: n }
    default: {
      const a = Number(c.kind.slice(5, 6))
      return { key: 'ribbonSmartArtColorfulRange', params: { a, b: a + 1 } }
    }
  }
}

export const QUICK_STYLE_LABEL: Record<string, StringKey> = {
  simple: 'ribbonSmartArtStyleSimple',
  whiteOutline: 'ribbonSmartArtStyleWhiteOutline',
  subtle: 'ribbonSmartArtStyleSubtle',
  moderate: 'ribbonSmartArtStyleModerate',
  intense: 'ribbonSmartArtStyleIntense',
  polished: 'ribbonSmartArtStylePolished',
  inset: 'ribbonSmartArtStyleInset',
  cartoon: 'ribbonSmartArtStyleCartoon',
  powder: 'ribbonSmartArtStylePowder',
  brickScene: 'ribbonSmartArtStyleBrickScene',
  flatScene: 'ribbonSmartArtStyleFlatScene',
  metallicScene: 'ribbonSmartArtStyleMetallicScene',
  sunsetScene: 'ribbonSmartArtStyleSunsetScene',
  birdsEyeScene: 'ribbonSmartArtStyleBirdsEyeScene',
}

export interface ChoiceSwatch {
  /** CSS colours of the document's theme */
  fill: string
  stroke: string
  opacity?: number
}

const mix = (a: string, b: string, part: number): string => {
  const at = (hex: string, i: number): number => parseInt(hex.slice(i, i + 2), 16)
  return [0, 2, 4]
    .map((i) =>
      Math.round(at(a, i) + (at(b, i) - at(a, i)) * part)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
}

/**
 * What a colour choice looks like on four nodes, for its picture in the gallery: the
 * colours of the document's theme, a range spread from the first node to the last.
 */
export function colorChoiceSwatches(
  c: DgmColorChoice,
  theme: Record<string, string>,
): ChoiceSwatch[] {
  const of = (name: string, fallback: string): string => theme[name] ?? fallback
  const lt = of('lt1', 'FFFFFF')
  const accent = (n: number): string =>
    of(`accent${n}`, ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'][n - 1]!)
  const four = (at: (i: number) => ChoiceSwatch): ChoiceSwatch[] => [0, 1, 2, 3].map(at)
  const css = (hex: string): string => `#${hex}`
  const outlined = (hex: string): ChoiceSwatch[] =>
    four(() => ({ fill: css(lt), stroke: css(hex) }))
  const filled = (hex: (i: number) => string, opacity?: (i: number) => number): ChoiceSwatch[] =>
    four((i) => ({
      fill: css(hex(i)),
      stroke: css(lt),
      ...(opacity ? { opacity: opacity(i) } : {}),
    }))
  switch (c.kind) {
    case 'dark1Outline':
      return outlined(of('dk1', '000000'))
    case 'dark2Outline':
      return outlined(of('dk2', '44546A'))
    case 'dark2Fill':
      return filled(() => of('dk2', '44546A'))
    case 'colorful':
      return filled((i) => accent(i + 2))
  }
  if (c.group === 'colorful') {
    const a = Number(c.kind.slice(5, 6))
    return filled((i) => mix(accent(a), accent(a + 1), i / 3))
  }
  const base = accent(c.group as number)
  const dark = mix(base, '000000', 0.2)
  const pale = mix(base, 'FFFFFF', 0.5)
  switch (c.kind) {
    case 'outline':
      return outlined(dark)
    case 'gradientRange':
      return filled((i) => mix(dark, pale, i / 3))
    case 'gradientLoop':
      return filled((i) => mix(dark, pale, [0, 0.5, 1, 0.5][i]!))
    case 'transparentRange':
      return filled(
        () => base,
        (i) => 0.9 - (0.5 * i) / 3,
      )
    default:
      return filled(() => base)
  }
}

/** One item picked inside the selected diagram, by its place in the tree */
export interface SmartArtPick {
  sourceId: string
  path: number[]
}

export type DiagramNode = GroupRenderNode & { smartArt: NonNullable<GroupRenderNode['smartArt']> }

export const diagramOf = (node: RenderNode | null | undefined): DiagramNode | null =>
  node?.type === 'group' && node.smartArt && !node.locked ? (node as DiagramNode) : null

/** Whether the diagram can be laid out again: its layout, its colours and its look are this app's to change */
export const canRelayDiagram = (node: DiagramNode | null): node is DiagramNode =>
  !!node && !node.smartArt.textOnly

/** Recolor Pictures in SmartArt Graphic has something to act on: a picture, or the option already on */
export const canRecolorPictures = (node: DiagramNode): boolean =>
  !!node.smartArt.recolor || !!node.smartArt.slots?.some((slot) => slot.filled)

/** The layouts Change Layout offers: every gallery layout that exists as a real diagram */
export const changeLayoutChoices = (): SmartArtDef[] =>
  SMARTART_GALLERY.filter((def) => def.layout in REAL_DIAGRAM_LAYOUTS)

/** The gallery layout a diagram is in */
export const galleryLayoutOf = (node: DiagramNode): AddSmartArtOp['layout'] | undefined =>
  Object.entries(REAL_DIAGRAM_LAYOUTS).find(([, key]) => key === node.smartArt.layout)?.[0] as
    AddSmartArtOp['layout'] | undefined

export interface OutlineLine {
  path: number[]
  text: string
  level: number
  /** the item's model id, when the diagram names its items */
  id?: string
}

/** The items as the lines of an outline, top to bottom; `ids` names them in that order */
export function outlineLines(
  items: readonly SmartArtTextItem[],
  ids: readonly string[] = [],
): OutlineLine[] {
  const walk = (list: readonly SmartArtTextItem[], prefix: number[]): OutlineLine[] =>
    list.flatMap((item, i) => [
      { path: [...prefix, i], text: item.text, level: prefix.length },
      ...walk(item.children ?? [], [...prefix, i]),
    ])
  return walk(items, []).map((line, i) => (ids[i] ? { ...line, id: ids[i] } : line))
}

const queues = new Map<string, Promise<unknown>>()

/**
 * Run the edits of one diagram one after another, whoever asks: the Text Pane's edits are
 * each addressed to an item the edit before may have moved, and the last of them may be
 * sent as the pane goes.
 */
export function queuedEdit<T>(key: string, edit: () => Promise<T>): Promise<T> {
  const next = (queues.get(key) ?? Promise.resolve()).then(edit, edit)
  queues.set(key, next)
  void next
    .catch(() => undefined)
    .then(() => {
      if (queues.get(key) === next) queues.delete(key)
    })
  return next
}

export const samePath = (a: readonly number[] | undefined, b: readonly number[]): boolean =>
  !!a && a.length === b.length && a.every((v, i) => v === b[i])

/**
 * The shapes that hold the text of items with none yet and nothing else: where `[Text]` is
 * shown while editing. An empty item whose shape also lists what is under it has its
 * prompt in the Text Pane only.
 */
export function emptySmartArtNodes(node: DiagramNode | null): DiagramNode['smartArt']['nodes'] {
  if (!node) return []
  const textAt = (path: readonly number[]): string | undefined => {
    let list: readonly SmartArtTextItem[] | undefined = node.smartArt.items
    let item: SmartArtTextItem | undefined
    for (const i of path) {
      item = list?.[i]
      list = item?.children
    }
    return item?.text
  }
  // a shape that lists what is under the item too has no room that is the item's alone
  // a half turn leaves the box where it is and the layout sets its text upright
  return node.smartArt.nodes.filter(
    (n) => n.own && !n.more && (n.rot ?? 0) % 180 === 0 && textAt(n.path) === '',
  )
}

export interface SmartArtPromptLine {
  x: number
  y: number
  w: number
  h: number
  align: 'left' | 'center' | 'right'
  fontSize: number
}

type TextShape = { box: { x: number; y: number; w: number; h: number }; text: RenderTextLayout }

/** The shape that draws the text of the item whose box is `n`: one of its own, inside the box */
function textShapeIn(
  node: DiagramNode,
  n: { x: number; y: number; w: number; h: number },
): TextShape | undefined {
  return node.children.find((c) => {
    const b = c.box
    return (
      !!(c as { text?: RenderTextLayout }).text &&
      b.x >= n.x - 1 &&
      b.y >= n.y - 1 &&
      b.x + b.w <= n.x + n.w + 1 &&
      b.y + b.h <= n.y + n.h + 1
    )
  }) as TextShape | undefined
}

interface SharedPara {
  top: number
  bottom: number
  height: number
  align?: string
  marL: number
  /** nothing is drawn on its first line */
  blank: boolean
}

/**
 * The paragraphs of a shape that lists the item at `path` and, in outline order, everything
 * under it, told apart item by item. Null when the two counts differ: the lines cannot be
 * told apart then.
 */
function sharedShapeLines(
  node: DiagramNode,
  path: readonly number[],
  text: RenderTextLayout,
): Array<{
  line: OutlineLine
  from: number
  count: number
  first: SharedPara
  last: SharedPara
}> | null {
  const under = outlineLines(node.smartArt.items, node.smartArt.ids).filter(
    (l) => l.path.length >= path.length && path.every((v, i) => l.path[i] === v),
  )
  const paras: SharedPara[] = []
  for (const line of text.lines) {
    const last = paras[paras.length - 1]
    if (line.paraStart === false && last) last.bottom = line.top + line.height
    else
      paras.push({
        top: line.top,
        bottom: line.top + line.height,
        height: line.height,
        marL: line.marLPx ?? 0,
        blank: !line.runs.some((r) => r.text.trim()),
        ...(line.align ? { align: line.align } : {}),
      })
  }
  // an item has a paragraph for each of its own, or one when its breaks are inside a paragraph
  const own = under.map((l) => l.text.split('\n').length)
  const spans =
    own.reduce((sum, n) => sum + n, 0) === paras.length
      ? own
      : under.length === paras.length
        ? under.map(() => 1)
        : null
  if (!spans) return null
  let from = 0
  return under.map((line, i) => {
    const at = {
      line,
      from,
      count: spans[i]!,
      first: paras[from]!,
      last: paras[from + spans[i]! - 1]!,
    }
    from += spans[i]!
    return at
  })
}

/**
 * Where `[Text]` goes in a shape that lists an item and what is under it: on each line
 * whose item is empty, the first being the item's own. Read from the drawn shape's text
 * layout; lines below the first that cannot be told apart are left to the Text Pane.
 */
export function emptySmartArtLines(node: DiagramNode | null): SmartArtPromptLine[] {
  if (!node) return []
  return node.smartArt.nodes.flatMap((n) => {
    if (!n.own || !n.more || (n.rot ?? 0) % 180 !== 0) return []
    const shape = textShapeIn(node, n)
    const text = shape?.text
    if (!shape || !text || text.vert) return []
    const at = (p: {
      top: number
      height: number
      align?: string
      marL?: number
    }): SmartArtPromptLine => {
      const align = p.align === 'center' || p.align === 'right' ? p.align : 'left'
      // a line under the item starts after its bullet
      const lead = align === 'left' ? (p.marL ?? 0) : 0
      return {
        x: shape.box.x + text.insets.l + lead,
        // a line's top counts from the top of the text area, inside the insets
        y: shape.box.y + text.insets.t + p.top,
        w: Math.max(1, shape.box.w - text.insets.l - text.insets.r - lead),
        h: p.height,
        align,
        fontSize: Math.max(6, p.height / 1.2),
      }
    }
    const lines = sharedShapeLines(node, n.path, text)
    if (lines)
      return lines
        .filter((l) => l.line.text === '' && l.first.blank)
        .map((l) => at(l.line.path.length === n.path.length ? { ...l.first, marL: 0 } : l.first))
    // the item's own line is there, empty, above the lines of what is under it
    const first = text.lines[0]
    const own = outlineLines(node.smartArt.items).find((l) => samePath(l.path, n.path))
    if (own?.text !== '' || !first || first.runs.some((r) => r.text.trim())) return []
    return [at(first)]
  })
}

export interface SmartArtInlinePlace {
  sourceId: string
  path: number[]
  id?: string
  text: string
  box: { x: number; y: number; w: number; h: number }
  fontSize: number
  /** set when `box` is the paragraph itself (wrapped lines included), not the whole shape */
  align?: 'left' | 'center' | 'right'
}

/**
 * The item at `path` as it can be edited where it stands: its own shape, upright. A shape
 * that lists the lines under the item too is edited one item at a time: the one whose
 * paragraphs are under `at` (group-local px), or the item itself; `path` may also name one of
 * those lines. Null when it is turned, is in no upright shape, or its lines cannot be told
 * apart; the Text Pane is the place for those. The box is in slide px.
 */
export function smartArtInlineTarget(
  node: DiagramNode,
  path: readonly number[],
  at?: { x: number; y: number },
): SmartArtInlinePlace | null {
  // the editor is an upright box on the slide: a turned or mirrored diagram goes to the Text Pane
  const { rotationDeg, flipH, flipV } = node.box
  if (node.smartArt.textOnly || rotationDeg || flipH || flipV) return null
  const shapeOf = (p: readonly number[]) =>
    node.smartArt.nodes.find((n) => n.own && (n.rot ?? 0) % 180 === 0 && samePath(n.path, p))
  // an item with no shape of its own is a line of the shape of the nearest item above it
  let held = path
  let shape = shapeOf(held)
  while (!shape && held.length > 1) {
    held = held.slice(0, -1)
    shape = shapeOf(held)
  }
  const item = outlineLines(node.smartArt.items, node.smartArt.ids).find((l) =>
    samePath(l.path, path),
  )
  if (!shape || !item || (held !== path && !shape.more)) return null
  const drawn = textShapeIn(node, shape)
  const text = drawn?.text
  if (!shape.more) {
    const lineHeight = text?.lines[0]?.height
    return {
      sourceId: node.sourceId,
      path: [...path],
      ...(item.id ? { id: item.id } : {}),
      text: item.text,
      box: { x: node.box.x + shape.x, y: node.box.y + shape.y, w: shape.w, h: shape.h },
      fontSize: lineHeight
        ? lineHeight / 1.2
        : Math.max(8, Math.min(24, shape.h * 0.3, shape.w * 0.18)),
    }
  }
  if (!drawn || !text || text.vert) return null
  const lines = sharedShapeLines(node, held, text)
  if (!lines) return null
  const y0 = drawn.box.y + text.insets.t
  let k = 0
  if (held !== path) k = lines.findIndex((l) => samePath(l.line.path, path))
  else if (at) {
    const hit = lines.findIndex((l) => at.y >= y0 + l.first.top && at.y < y0 + l.last.bottom)
    k = Math.max(0, hit)
  }
  const found = lines[k]
  if (!found) return null
  const { line, first, last } = found
  return {
    sourceId: node.sourceId,
    path: [...line.path],
    ...(line.id ? { id: line.id } : {}),
    text: line.text,
    box: {
      x: node.box.x + drawn.box.x + text.insets.l,
      y: node.box.y + y0 + first.top,
      w: Math.max(1, drawn.box.w - text.insets.l - text.insets.r),
      h: last.bottom - first.top,
    },
    fontSize: Math.max(6, first.height / 1.2),
    align: first.align === 'center' || first.align === 'right' ? first.align : 'left',
  }
}

/** The item under a point of the diagram (group-local px): the topmost shape that shows one */
export function smartArtNodeAt(node: DiagramNode, x: number, y: number): number[] | null {
  for (const n of [...node.smartArt.nodes].reverse()) {
    // a turned shape is hit where it is drawn: the point is turned back about the box's centre
    const cx = n.x + n.w / 2
    const cy = n.y + n.h / 2
    const a = (-(n.rot ?? 0) * Math.PI) / 180
    const dx = (x - cx) * Math.cos(a) - (y - cy) * Math.sin(a)
    const dy = (x - cx) * Math.sin(a) + (y - cy) * Math.cos(a)
    if (Math.abs(dx) <= n.w / 2 && Math.abs(dy) <= n.h / 2) return n.path
  }
  return null
}

/**
 * Where an action lands: on the item picked, or with none picked on the last top-level item
 * for a shape added after and the first for one added before. Null when the action needs a pick.
 */
export function actionTarget(
  node: DiagramNode,
  pick: SmartArtPick | null,
  action: SmartArtNodeAction,
): number[] | null {
  if (pick) return pick.path
  if (action === 'addAfter') return [node.smartArt.items.length - 1]
  if (action === 'addBefore') return [0]
  return null
}

/** Above and Below are for layouts whose levels are shapes of their own */
const LEVEL_LAYOUTS: ReadonlySet<string> = new Set(['organizationChart', 'hierarchyList'])

export function canSmartArtAction(
  node: DiagramNode | null,
  pick: SmartArtPick | null,
  action: SmartArtNodeAction,
): boolean {
  if (!node) return false
  // a layout this app cannot lay out keeps its items as they are: only their text changes
  if (node.smartArt.textOnly && action !== 'setText') return false
  if ((action === 'addAbove' || action === 'addBelow') && !LEVEL_LAYOUTS.has(node.smartArt.layout))
    return false
  if (action === 'addAssistant' && node.smartArt.layout !== 'organizationChart') return false
  const path = actionTarget(node, pick, action)
  return !!path && canEditDgmNode(node.smartArt.items, action, path, node.smartArt)
}

/** Layout is for a box picked in an Organization Chart, whatever is under it */
export const canSmartArtBranch = (node: DiagramNode | null, pick: SmartArtPick | null): boolean =>
  !!node &&
  !!pick &&
  pick.sourceId === node.sourceId &&
  !node.smartArt.textOnly &&
  node.smartArt.layout === 'organizationChart'

/**
 * Run one edit on a diagram. The slide comes back redrawn; the diagram (or what it was
 * converted to) stays selected, and for an action on an item that item is the pick.
 */
export async function smartArtEdit(
  ctx: ActionCtx,
  sourceId: string,
  edit: SmartArtEdit,
  slideIndex = ctx.current,
): Promise<{ sourceId: string; node?: number[] } | null> {
  await flushActiveEdit(ctx)
  await editCommitted(ctx)
  const r = await window.slidesApi.smartArtEdit({ slideIndex, sourceId, edit })
  if (!r) return null
  ctx.applySlide(slideIndex, r.slide)
  // an edit that lands after the user went elsewhere leaves their selection alone: where
  // they are is asked now, not of the context the call started with
  const now = ctx.latest()
  if (now.current !== slideIndex || !now.selectedIds.includes(sourceId)) {
    now.setDirty(true)
    return { sourceId: r.sourceId, ...(r.node ? { node: r.node } : {}) }
  }
  ctx.setSelectedIds([r.sourceId])
  ctx.setSmartArtPick(
    (edit.kind === 'node' || edit.kind === 'branch') && r.node
      ? { sourceId: r.sourceId, path: r.node }
      : null,
  )
  ctx.setDirty(true)
  return { sourceId: r.sourceId, ...(r.node ? { node: r.node } : {}) }
}

/** An action of the tab on the picked item of the selected diagram */
export function smartArtNodeAction(
  ctx: ActionCtx,
  action: SmartArtNodeAction,
  opts: { keepChildren?: boolean } = {},
): Promise<{ sourceId: string; node?: number[] } | null> {
  const node = diagramOf(ctx.selectedNode)
  const path = node && actionTarget(node, ctx.smartArtPick, action)
  if (!node || !path || !canSmartArtAction(node, ctx.smartArtPick, action))
    return Promise.resolve(null)
  return smartArtEdit(ctx, node.sourceId, {
    kind: 'node',
    action,
    node: path,
    ...(opts.keepChildren ? { keepChildren: true } : {}),
  })
}

/** `smartArtNode` for a format pick, when the pick is on one item of the one object targeted */
export const pickedSmartArtNode = (
  ctx: Pick<ActionCtx, 'smartArtPick'>,
  sourceIds: readonly string[],
): { smartArtNode?: number[] } =>
  ctx.smartArtPick && sourceIds.length === 1 && sourceIds[0] === ctx.smartArtPick.sourceId
    ? { smartArtNode: ctx.smartArtPick.path }
    : {}
