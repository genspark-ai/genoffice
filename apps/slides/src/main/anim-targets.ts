/**
 * The objects a slide's animations name, as the renderer addresses them: a top-level
 * element by its id, a member of a group by its id and its top-level group's.
 */
import {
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
