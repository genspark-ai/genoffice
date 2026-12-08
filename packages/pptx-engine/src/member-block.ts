/**
 * A group member PowerPoint writes as a markup-compatibility block: ink (a content part
 * with a picture of it), an extended chart or a 3D model (a frame with a picture of it).
 * The model reads one branch; a patch lands there, and the frame of the other follows.
 */
import { alternateContentBranches } from './generate'
import { syncInkFrame } from './ink'
import { syncModel3dFrame } from './model3d'
import type { PictureElement, SlideElement } from './types'

const FRAME_RE = /<([ap]):xfrm\b[^>]*>[\s\S]*?<\/\1:xfrm>/
const FALLBACK_FRAME_RE = /(<mc:Fallback\b[^>]*>[\s\S]*?)<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/

function syncFrames(xml: string, el: SlideElement): string {
  if (el.type === 'picture') {
    if (!xml.includes('<p14:xfrm')) return syncModel3dFrame(xml)
    const pad = (el as PictureElement).ink?.pad ?? { x: 0, y: 0 }
    return syncInkFrame(xml, el.transform, pad)
  }
  const frame = /<p:xfrm\b([^>]*)>([\s\S]*?)<\/p:xfrm>/.exec(xml)
  return frame
    ? xml.replace(
        FALLBACK_FRAME_RE,
        (_m, head: string) => `${head}<a:xfrm${frame[1]}>${frame[2]}</a:xfrm>`,
      )
    : xml
}

export function patchObjectBlock(
  xml: string,
  el: SlideElement,
  patch: (xml: string) => string,
): string {
  const branches = alternateContentBranches(xml)
  if (!branches) return xml
  const own =
    (el.type === 'picture'
      ? branches.find((b) => b.fallback)
      : branches.find((b) => !b.fallback && b.tag === 'p:graphicFrame')) ?? branches[0]!
  let out = ''
  let cursor = 0
  let moved = false
  for (const b of branches) {
    if (b !== own && b.tag !== own.tag) continue
    const before = xml.slice(b.start, b.end)
    const after = patch(before)
    if (b === own) moved = FRAME_RE.exec(before)?.[0] !== FRAME_RE.exec(after)?.[0]
    out += xml.slice(cursor, b.start) + after
    cursor = b.end
  }
  out += xml.slice(cursor)
  return moved ? syncFrames(out, el) : out
}
