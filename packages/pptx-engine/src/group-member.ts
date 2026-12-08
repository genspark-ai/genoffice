/**
 * The members of a top-level group as the Selection Pane lists them, read from
 * the group's own bytes and addressed by their `<p:cNvPr id>`: the model leaves
 * a hidden member out, so a model id cannot name one.
 */
import type { GroupElement, Slide } from './types'
import { isLockedXml } from './object-lock'
import { unescapeXml } from './notes'
import {
  groupChildSlices,
  materializeSlide,
  patchNvPrTag,
  type GroupChildSlice,
  type NvPropsPatch,
  type OpenedPptx,
  type ReorderDirection,
} from './index'

export interface GroupMemberRow {
  nvId: string
  kind: 'shape' | 'picture' | 'group' | 'frame' | 'connector'
  name: string
  hidden: boolean
  locked: boolean
  /** back to front, as in the file */
  children?: GroupMemberRow[]
}

const KINDS: Record<string, GroupMemberRow['kind']> = {
  'p:sp': 'shape',
  'p:pic': 'picture',
  'p:grpSp': 'group',
  'p:graphicFrame': 'frame',
  'p:cxnSp': 'connector',
}

const isGroupXml = (xml: string): boolean => xml.startsWith('<p:grpSp')

/** A member's own tag; one in a markup-compatibility block is what its first branch holds, ink a picture. */
function ownTag(xml: string): string {
  const tag = /^<([\w:]+)/.exec(xml)?.[1] ?? ''
  if (tag !== 'mc:AlternateContent') return tag
  const inner = /<mc:Choice\b[^>]*>\s*<([\w:]+)/.exec(xml)?.[1] ?? ''
  return inner === 'p:contentPart' ? 'p:pic' : inner
}

/** Members of the group these bytes are, back to front, through the groups inside it. */
export function groupMemberRows(grpXml: string): GroupMemberRow[] {
  return groupChildSlices(grpXml).flatMap((slice): GroupMemberRow[] => {
    if (slice.nvId == null) return []
    const tag = /<p:cNvPr\b(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(slice.xml)?.[0] ?? ''
    const attr = (name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]
    const hidden = attr('hidden')
    const group = isGroupXml(slice.xml)
    return [
      {
        nvId: slice.nvId,
        kind: KINDS[ownTag(slice.xml)] ?? 'shape',
        name: unescapeXml(attr('name') ?? ''),
        hidden: hidden === '1' || hidden === 'true',
        locked: isLockedXml(slice.xml),
        ...(group ? { children: groupMemberRows(slice.xml) } : {}),
      },
    ]
  })
}

/** The group's bytes with `edit` applied to the sibling list that holds the member; null when it is not there. */
function editSiblings(
  grpXml: string,
  nvId: string,
  edit: (parentXml: string, siblings: GroupChildSlice[], at: number) => string | null,
): string | null {
  const siblings = groupChildSlices(grpXml)
  const at = siblings.findIndex((s) => s.nvId === nvId)
  if (at >= 0) return edit(grpXml, siblings, at)
  for (const s of siblings) {
    if (!isGroupXml(s.xml)) continue
    const inner = editSiblings(s.xml, nvId, edit)
    if (inner != null) return grpXml.slice(0, s.start) + inner + grpXml.slice(s.end)
  }
  return null
}

function commit(
  opened: OpenedPptx,
  slideIndex: number,
  groupId: string,
  nvId: string,
  edit: (parentXml: string, siblings: GroupChildSlice[], at: number) => string | null,
): { slide: Slide; groupId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  const at = slide ? slide.elements.findIndex((e) => e.id === groupId && e.type === 'group') : -1
  const grp = slide?.elements[at] as GroupElement | undefined
  if (!slide || !grp) return null
  const before = grp.anchor.originalXml
  const next = editSiblings(before, nvId, edit)
  if (next == null || next === before) return null
  grp.anchor.originalXml = next
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const again = fresh?.elements[at]
  return fresh && again ? { slide: fresh, groupId: again.id } : null
}

/**
 * Rename, hide/show or lock/unlock one member of a top-level group, at any
 * depth. The slide is reparsed; the answer names the group's new id.
 */
export function setGroupMemberNvProps(
  opened: OpenedPptx,
  slideIndex: number,
  groupId: string,
  nvId: string,
  patch: NvPropsPatch,
): { slide: Slide; groupId: string } | null {
  return commit(opened, slideIndex, groupId, nvId, (xml, siblings, at) => {
    const s = siblings[at]!
    return xml.slice(0, s.start) + patchNvPrTag(s.xml, patch) + xml.slice(s.end)
  })
}

/**
 * Move a member among the members of its own group: `to` is its place there
 * (0 = back) or a direction. What sits between the members stays where it is.
 */
export function moveGroupMember(
  opened: OpenedPptx,
  slideIndex: number,
  groupId: string,
  nvId: string,
  to: number | ReorderDirection,
): { slide: Slide; groupId: string } | null {
  return commit(opened, slideIndex, groupId, nvId, (xml, siblings, from) => {
    const last = siblings.length - 1
    const want =
      to === 'front'
        ? last
        : to === 'back'
          ? 0
          : to === 'forward'
            ? from + 1
            : to === 'backward'
              ? from - 1
              : to
    if (!Number.isInteger(want) || want < 0 || want > last || want === from) return null
    const moved = siblings[from]!
    const rest = siblings.filter((_, i) => i !== from)
    const shift = (pos: number) => (pos > moved.start ? pos - moved.xml.length : pos)
    const without = xml.slice(0, moved.start) + xml.slice(moved.end)
    const insertAt = want < rest.length ? shift(rest[want]!.start) : shift(rest[last - 1]!.end)
    return without.slice(0, insertAt) + moved.xml + without.slice(insertAt)
  })
}
