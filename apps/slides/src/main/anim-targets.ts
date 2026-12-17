/**
 * The objects a slide's animations name, as the renderer addresses them: a top-level
 * element by its id, a member of a group by its id and its top-level group's.
 */
import {
  animDiagramPart,
  animOnDiagramPart,
  animTargets,
  groupMemberRows,
  type AnimTarget,
  type GroupMemberRow,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'

export interface AnimRef {
  id: string
  /** the top-level group the object is a member of */
  groupId?: string
  name: string
  /** absent for a hidden member: the model leaves it out */
  target?: AnimTarget
}

const flat = (rows: GroupMemberRow[]): GroupMemberRow[] =>
  rows.flatMap((r) => [r, ...flat(r.children ?? [])])

/** Looks an object up by its `<p:cNvPr id>`; undefined when it is not on the slide. */
export function animRefs(
  slide: Slide,
  nameOf: (el: SlideElement) => string,
): (spid: number) => AnimRef | undefined {
  const targets = animTargets(slide)
  // a hidden member is held in its group's bytes only; its effects stay in the list so
  // that writing the list back keeps them
  const held = (spid: number): AnimRef | undefined => {
    for (const top of slide.elements) {
      if (top.type !== 'group') continue
      const row = flat(groupMemberRows(top.anchor.originalXml)).find((r) => r.nvId === String(spid))
      if (row) return { id: `nv:${row.nvId}`, groupId: top.id, name: row.name }
    }
    return undefined
  }
  return (spid) => {
    const target = targets.get(spid)
    if (!target) return held(spid)
    const top = target.groups[0]
    return {
      id: target.el.id,
      ...(top ? { groupId: top.id } : {}),
      name: nameOf(target.el),
      target,
    }
  }
}

/**
 * The shapes of a diagram an effect on one of its parts plays on, by their ids in the
 * drawing, with the part's text. Undefined for an effect on the whole object, and for a
 * diagram whose drawing does not say which part each shape draws: that one plays whole.
 */
export function diagramPartOf(
  el: SlideElement,
  presetXml: string | undefined,
): { ids: string[]; text: string } | undefined {
  if (el.type !== 'passthrough' || !animOnDiagramPart(presetXml)) return undefined
  const shapes = el.previewShapes ?? []
  if (!shapes.some((sh) => sh.modelId)) return undefined
  const part = animDiagramPart(presetXml)
  const own = part ? shapes.filter((sh) => sh.modelId === part) : []
  const text = own
    .flatMap((sh) => ('text' in sh && sh.text ? sh.text.paragraphs : []))
    .map((p) => p.runs.map((r) => r.text).join(''))
    .join(' ')
    .trim()
  return { ids: own.map((sh) => sh.id), text }
}
