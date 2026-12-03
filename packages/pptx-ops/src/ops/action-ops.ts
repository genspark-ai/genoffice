/**
 * Action Settings: what a click on an object, or the pointer over it, does in
 * the show (a jump, a sound, the highlight).
 */
import {
  getElementActions,
  isFileLinkTarget,
  readCustomShows,
  setElementActions,
  type ElementActions,
  type NewElementAction,
} from '@genoffice/pptx-engine'
import {
  GuidedError,
  register,
  requireLinkTarget,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

const NAME = 'setAction'
const EVENTS = ['click', 'hover'] as const

interface ActionInput {
  link?: unknown
  sound?: { name?: unknown; wavBase64?: unknown } | 'keep'
  highlight?: unknown
}

function customShowLink(link: unknown): { id?: unknown; return?: unknown } | null {
  return link && typeof link === 'object' && (link as { kind?: unknown }).kind === 'customshow'
    ? (link as { id?: unknown })
    : null
}

/** A custom show the deck does not have is refused, unless the element already points at it. */
function requireKnownShows(ctx: OpContext, op: Op, has: () => ElementActions): void {
  for (const event of EVENTS) {
    const show = customShowLink((op[event] as ActionInput | null | undefined)?.link)
    if (!show || readCustomShows(ctx.opened).some((s) => s.id === show.id)) continue
    const had = has()[event]?.link
    if (had?.kind === 'customshow' && had.id === show.id) continue
    throw new GuidedError(`op "${NAME}" "${event}.link": no custom show has id ${show.id}.`)
  }
}

/** A file outside the deck is named by a file: URL or a relative path, never another scheme. */
/** A file outside the deck is named by a file: URL or a relative path, never another scheme. */
const isFileTarget = (target: unknown): target is string =>
  typeof target === 'string' && !!target.trim() && !target.includes('#') && isFileLinkTarget(target)

function fileLink(
  link: unknown,
): { kind: string; target?: unknown; slide?: unknown; title?: unknown; slideId?: unknown } | null {
  const kind = link && typeof link === 'object' ? (link as { kind?: unknown }).kind : undefined
  return kind === 'file' || kind === 'presentation' ? (link as { kind: string }) : null
}

function requireAction(event: string, value: unknown): void {
  if (value === null) return
  const usage = `op "${NAME}" "${event}" must be {link, sound?, highlight?} or null: "link" is a setLink target, {kind:"customshow",id,return?}, {kind:"file",target}, {kind:"presentation",target,slide?,title?} or null for none; "sound" is {name, wavBase64} with a WAV file, or "keep".`
  if (!value || typeof value !== 'object') throw new GuidedError(usage)
  const action = value as ActionInput
  if (action.link === undefined) throw new GuidedError(usage)
  const show = customShowLink(action.link)
  if (show) {
    if (
      !Number.isInteger(show.id) ||
      (show.id as number) < 0 ||
      (show.return !== undefined && typeof show.return !== 'boolean')
    ) {
      throw new GuidedError(
        `op "${NAME}" "${event}.link" {kind:"customshow"} needs "id", the id of a custom show ("slides read" lists them as customShows), and takes "return" (boolean).`,
      )
    }
  } else if (fileLink(action.link)) {
    const file = fileLink(action.link)!
    if (
      !isFileTarget(file.target) ||
      (file.slide !== undefined && (!Number.isInteger(file.slide) || (file.slide as number) < 1)) ||
      (file.title !== undefined && typeof file.title !== 'string') ||
      (file.slideId !== undefined &&
        (!Number.isInteger(file.slideId) || (file.slideId as number) < 1))
    ) {
      throw new GuidedError(
        `op "${NAME}" "${event}.link" {kind:"${file.kind}"} needs "target": a file: URL or a path relative to the deck${file.kind === 'presentation' ? ', and takes "slide" (from 1), "title" and "slideId"' : ''}.`,
      )
    }
  } else requireLinkTarget(NAME, action.link, `${event}.link`)
  const { sound } = action
  if (sound !== undefined && sound !== 'keep') {
    if (
      !sound ||
      typeof sound !== 'object' ||
      typeof sound.name !== 'string' ||
      !sound.name ||
      typeof sound.wavBase64 !== 'string' ||
      // every WAV opens with RIFF
      !sound.wavBase64.startsWith('UklGR')
    ) {
      throw new GuidedError(usage)
    }
  }
  if (action.highlight !== undefined && typeof action.highlight !== 'boolean') {
    throw new GuidedError(usage)
  }
}

function toAction(value: ActionInput | null): NewElementAction | null {
  if (!value) return null
  const { sound } = value
  return {
    link: value.link as NewElementAction['link'],
    ...(sound === 'keep'
      ? { sound: 'keep' as const }
      : sound
        ? {
            sound: {
              name: sound.name as string,
              bytes: new Uint8Array(Buffer.from(sound.wavBase64 as string, 'base64')),
            },
          }
        : {}),
    ...(value.highlight ? { highlight: true } : {}),
  }
}

register({
  name: NAME,
  validate(op, ctx) {
    if (op.click === undefined && op.hover === undefined) {
      throw new GuidedError(`op "${NAME}" needs "click" and/or "hover".`)
    }
    for (const event of EVENTS) if (op[event] !== undefined) requireAction(event, op[event])
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      requireKnownShows(ctx, op, () =>
        getElementActions(
          ctx.opened,
          index,
          resolveGroupChildId(slide, groupId, String(op.target?.el ?? '')),
          groupId,
        ),
      )
    } else {
      const { index, el } = resolveElement(ctx, op)
      requireKnownShows(ctx, op, () => getElementActions(ctx.opened, index, el.id))
    }
  },
  apply(op, ctx): OpRecord {
    const patch: Parameters<typeof setElementActions>[3] = {}
    for (const event of EVENTS) {
      if (op[event] !== undefined) patch[event] = toAction(op[event] as ActionInput | null)
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setElementActions(ctx.opened, index, id, patch, groupId)) {
        throw new GuidedError(
          `op "${NAME}": no member "${id}" that accepts actions in group "${groupId}".`,
        )
      }
    } else {
      const { index, el } = resolveElement(ctx, op)
      if (!setElementActions(ctx.opened, index, el.id, patch)) {
        throw new GuidedError(`op "${NAME}": element "${el.id}" does not accept actions.`)
      }
    }
    return {
      op,
      after: Object.fromEntries(
        EVENTS.filter((event) => op[event] !== undefined).map((event) => {
          const action = op[event] as ActionInput | null
          const sound = action?.sound
          return [
            event,
            action && {
              link: action.link,
              ...(sound ? { sound: sound === 'keep' ? 'keep' : sound.name } : {}),
              ...(action.highlight ? { highlight: true } : {}),
            },
          ]
        }),
      ),
    }
  },
})
