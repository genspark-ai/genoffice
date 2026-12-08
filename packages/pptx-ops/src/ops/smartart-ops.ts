/**
 * What PowerPoint's SmartArt Design tab does to a real diagram in one of this app's
 * layouts: an action on one node, another layout, another accent, the look taken off,
 * and the diagram converted to shapes or to text.
 */
import {
  convertDiagramToShapes,
  convertDiagramToText,
  DGM_ACCENTS,
  DGM_COLOR_CHOICES,
  DGM_QUICK_STYLES,
  dgmColorChoice,
  dgmQuickStyle,
  DGM_BRANCH_CHOICES,
  DGM_NODE_ACTIONS,
  editDiagramNode,
  realDiagramLayout,
  resetDiagram,
  setDiagramColors,
  setDiagramQuickStyle,
  setDiagramRecolorPictures,
  setDiagramLayout,
  setDiagramNodeBranch,
  setDiagramRightToLeft,
  type DgmBranchChoice,
  type DgmNodeAction,
  type PassthroughElement,
} from '@genoffice/pptx-engine'
import {
  GuidedError,
  register,
  resolveElement,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

/**
 * The diagram an op is for. `structure` refuses one in a layout this app cannot lay out,
 * whose text is all that can be changed.
 */
function reqDiagram(
  ctx: OpContext,
  op: Op,
  structure = true,
): { index: number; el: PassthroughElement } {
  const { index, el } = resolveElement(ctx, op)
  if (el.type !== 'passthrough' || !el.diagram) {
    throw new GuidedError(
      `op "${op.op}": element "${el.id}" is not a diagram this app can rewrite (a real diagram whose items it reads).`,
    )
  }
  if (structure && el.diagram.textOnly) {
    throw new GuidedError(
      `op "${op.op}": diagram "${el.id}" is in a layout this app cannot lay out. The text of its items can be changed (editSmartArtNode with "action": "setText"), its direction set (setSmartArtDirection) and it can be converted (convertSmartArt); nothing else.`,
    )
  }
  return { index, el }
}

/**
 * The item an op is for. `id` names it by its point, wherever it is now; else `node`: the
 * index of a top-level item, then of an item under it, and so on.
 */
export function reqNodePath(
  op: Op,
  items: ReadonlyArray<{ children?: unknown[] }>,
  ids: readonly string[] = [],
): number[] {
  if (op.id !== undefined) {
    const line = typeof op.id === 'string' ? ids.indexOf(op.id) : -1
    let seen = 0
    const find = (
      list: ReadonlyArray<{ children?: unknown[] }>,
      prefix: number[],
    ): number[] | null => {
      for (const [i, item] of list.entries()) {
        if (seen++ === line) return [...prefix, i]
        const deeper = find((item.children ?? []) as Array<{ children?: unknown[] }>, [
          ...prefix,
          i,
        ])
        if (deeper) return deeper
      }
      return null
    }
    const found = line < 0 ? null : find(items, [])
    if (!found) {
      throw new GuidedError(
        `op "${op.op}": the diagram has no item with "id" ${JSON.stringify(op.id)} (it may have been removed). Nothing was changed.`,
      )
    }
    return found
  }
  const path = op.node
  const ok =
    Array.isArray(path) && path.length > 0 && path.every((i) => Number.isInteger(i) && i >= 0)
  let list: ReadonlyArray<{ children?: unknown[] }> | undefined = items
  if (ok) {
    for (const i of path as number[]) {
      const next: { children?: unknown[] } | undefined = list?.[i]
      list = next ? ((next.children ?? []) as Array<{ children?: unknown[] }>) : undefined
      if (!next) break
    }
  }
  if (!ok || !list) {
    throw new GuidedError(
      `op "${op.op}" needs "node": the place of an item as indexes from the top, e.g. [1] for the second item or [1, 0] for the first item under it. This diagram has ${items.length} top-level item(s).`,
    )
  }
  return path as number[]
}

register({
  name: 'editSmartArtNode',
  validate(op, ctx) {
    const { el } = reqDiagram(ctx, op, op.action !== 'setText')
    if (!(DGM_NODE_ACTIONS as readonly unknown[]).includes(op.action)) {
      throw new GuidedError(
        `op "editSmartArtNode" needs "action": ${DGM_NODE_ACTIONS.join(' / ')}.`,
      )
    }
    reqNodePath(op, el.diagram!.items, el.diagram!.ids)
    if (op.text !== undefined && typeof op.text !== 'string') {
      throw new GuidedError('op "editSmartArtNode": "text" is a string.')
    }
    if (op.action === 'addAssistant' && el.diagram!.layout !== 'organizationChart') {
      throw new GuidedError(
        'op "editSmartArtNode": "action": "addAssistant" is for an item of an Organization Chart ("layout": "hierarchy").',
      )
    }
    if (op.action === 'setText' && typeof op.text !== 'string') {
      throw new GuidedError('op "editSmartArtNode": "action": "setText" needs "text".')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op, op.action !== 'setText')
    const r = editDiagramNode(
      ctx.opened,
      index,
      el.id,
      op.action as DgmNodeAction,
      reqNodePath(op, el.diagram!.items, el.diagram!.ids),
      {
        ...(typeof op.text === 'string' ? { text: op.text } : {}),
        ...(op.keepChildren === true ? { keepChildren: true } : {}),
      },
    )
    if (!r) {
      throw new GuidedError(
        el.diagram!.textOnly
          ? `op "editSmartArtNode": the text is already this, or the diagram's drawing has no shape that shows that item alone. Nothing was changed.`
          : `op "editSmartArtNode": "${String(op.action)}" does not apply to that item (the first cannot move before or be demoted, a top-level item cannot be promoted, the last item cannot be deleted, the text is already this). Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId, node: r.path } }
  },
})

register({
  name: 'setSmartArtBranch',
  validate(op, ctx) {
    const { el } = reqDiagram(ctx, op)
    if (el.diagram!.layout !== 'organizationChart') {
      throw new GuidedError(
        'op "setSmartArtBranch" is for an item of an Organization Chart ("layout": "hierarchy").',
      )
    }
    if (!(DGM_BRANCH_CHOICES as readonly unknown[]).includes(op.branch)) {
      throw new GuidedError(
        `op "setSmartArtBranch" needs "branch": ${DGM_BRANCH_CHOICES.join(' / ')}.`,
      )
    }
    reqNodePath(op, el.diagram!.items, el.diagram!.ids)
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op)
    const r = setDiagramNodeBranch(
      ctx.opened,
      index,
      el.id,
      reqNodePath(op, el.diagram!.items, el.diagram!.ids),
      op.branch as DgmBranchChoice,
    )
    if (!r) {
      throw new GuidedError(
        `op "setSmartArtBranch": that item of diagram "${el.id}" is already laid out "${String(op.branch)}". Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId, node: r.path } }
  },
})

function reqLayout(op: Op) {
  const layout = typeof op.layout === 'string' ? realDiagramLayout(op.layout) : null
  if (!layout) {
    throw new GuidedError(
      'op "setSmartArtLayout" needs "layout": a layout of "addSmartArt" that exists as a real diagram.',
    )
  }
  return layout
}

register({
  name: 'setSmartArtLayout',
  validate(op, ctx) {
    reqDiagram(ctx, op)
    reqLayout(op)
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op)
    const before = el.diagram!.foreign ? undefined : el.diagram!.layout
    const r = setDiagramLayout(ctx.opened, index, el.id, reqLayout(op))
    if (!r) {
      throw new GuidedError(
        `op "setSmartArtLayout": diagram "${el.id}" already has this layout. Nothing was changed.`,
      )
    }
    return {
      op,
      ...(before ? { before: { layout: before } } : {}),
      after: { elementId: r.elementId },
    }
  },
})

register({
  name: 'setSmartArtDirection',
  validate(op, ctx) {
    reqDiagram(ctx, op, false)
    if (typeof op.rtl !== 'boolean') {
      throw new GuidedError('op "setSmartArtDirection" needs "rtl": true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op, false)
    const r = setDiagramRightToLeft(ctx.opened, index, el.id, op.rtl as boolean)
    if (!r) {
      throw new GuidedError(
        `op "setSmartArtDirection": diagram "${el.id}" already runs that way, or its layout states no direction. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

/** The choice of Change Colors an op names: `colors`, or `accent` for its Colored Fill */
function reqColors(op: Op): string {
  const key =
    typeof op.colors === 'string'
      ? op.colors
      : (DGM_ACCENTS as readonly unknown[]).includes(op.accent)
        ? `accent${String(op.accent)}`
        : ''
  if (!dgmColorChoice(key)) {
    throw new GuidedError(
      `op "setSmartArtColors" needs "colors": one of ${DGM_COLOR_CHOICES.map((c) => c.key).join(' / ')}; or "accent": 1 to 6 for the Colored Fill of that accent.`,
    )
  }
  return key
}

const namesColors = (op: Op): boolean => op.colors !== undefined || op.accent !== undefined

register({
  name: 'setSmartArtColors',
  validate(op, ctx) {
    reqDiagram(ctx, op)
    if (op.recolorPictures !== undefined && typeof op.recolorPictures !== 'boolean') {
      throw new GuidedError('op "setSmartArtColors": "recolorPictures" is true or false.')
    }
    if (op.recolorPictures === undefined || namesColors(op)) reqColors(op)
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op)
    const colored = namesColors(op)
      ? setDiagramColors(ctx.opened, index, el.id, reqColors(op))
      : null
    const recolored =
      typeof op.recolorPictures === 'boolean'
        ? setDiagramRecolorPictures(ctx.opened, index, el.id, op.recolorPictures)
        : null
    if (!colored && !recolored) {
      throw new GuidedError(
        namesColors(op)
          ? `op "setSmartArtColors": diagram "${el.id}" already has these colours. Nothing was changed.`
          : `op "setSmartArtColors": the pictures of diagram "${el.id}" are that way already, or it has no picture to recolour. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: (colored ?? recolored)!.elementId } }
  },
})

register({
  name: 'setSmartArtStyle',
  validate(op, ctx) {
    reqDiagram(ctx, op)
    if (typeof op.style !== 'string' || !dgmQuickStyle(op.style)) {
      throw new GuidedError(
        `op "setSmartArtStyle" needs "style": one of ${DGM_QUICK_STYLES.map((s) => s.key).join(' / ')}.`,
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op)
    const r = setDiagramQuickStyle(ctx.opened, index, el.id, op.style as string)
    if (!r) {
      throw new GuidedError(
        `op "setSmartArtStyle": diagram "${el.id}" already has this style. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

register({
  name: 'resetSmartArt',
  validate(op, ctx) {
    reqDiagram(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op)
    const r = resetDiagram(ctx.opened, index, el.id)
    if (!r) {
      throw new GuidedError(
        `op "resetSmartArt": diagram "${el.id}" has no formatting of its own to take off. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

register({
  name: 'convertSmartArt',
  validate(op, ctx) {
    reqDiagram(ctx, op, false)
    if (op.to !== 'shapes' && op.to !== 'text') {
      throw new GuidedError('op "convertSmartArt" needs "to": "shapes" or "text".')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = reqDiagram(ctx, op, false)
    const r =
      op.to === 'shapes'
        ? convertDiagramToShapes(ctx.opened, index, el.id)
        : convertDiagramToText(ctx.opened, index, el.id)
    if (!r) throw new GuidedError('op "convertSmartArt": the diagram could not be converted.')
    return { op, before: { removed: [el.id] }, created: [r.elementId] }
  },
})
