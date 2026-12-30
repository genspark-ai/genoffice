/**
 * What a deck says, as the model writing its film reads it: each slide's text, tables and
 * pictures. A picture is an id and a size; its pixels stay here and go to the film's worker.
 */
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { textForModel } from '../ai/redact-view'
import type { FilmPicture } from './pictures'

const MAX_TEXT = 400
const MAX_PICTURES = 24
const MIN_PICTURE_PX = 240

const clip = (s: string): string => (s.length > MAX_TEXT ? `${s.slice(0, MAX_TEXT)}…` : s)

export interface FilmBrief {
  brief: { slides: Record<string, unknown>[] }
  /** Picture id → the image, so the film keeps its pictures however the deck changes later */
  pictures: Map<string, FilmPicture>
}

/** `kept` is the pictures of a film being changed: its script names them by these ids. */
export function filmBrief(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
  kept?: Map<string, FilmPicture>,
): FilmBrief {
  const pictures = new Map(kept)
  const idOf = new Map([...pictures].map(([id, p]) => [p.url, id]))
  const picture = (url: string | undefined): Record<string, unknown> | null => {
    const img = url ? images.get(url) : undefined
    if (!url || !img || Math.max(img.naturalWidth, img.naturalHeight) < MIN_PICTURE_PX) return null
    let id = idOf.get(url)
    if (!id) {
      if (pictures.size >= MAX_PICTURES) return null
      id = `p${pictures.size + 1}`
      idOf.set(url, id)
      pictures.set(id, { url, img })
    }
    return { picture: id, width: img.naturalWidth, height: img.naturalHeight }
  }
  const describe = (node: RenderNode, scale: number): Record<string, unknown>[] => {
    if (node.type === 'group') return node.children.flatMap((c) => describe(c, scale))
    if (node.type === 'picture') {
      if (node.redact || node.media) return []
      const p = picture(node.dataUrl)
      return p ? [p] : []
    }
    // master and layout furniture: page numbers, footers, logos' captions
    if (node.decoration) return []
    const text = textForModel(node).trim()
    if (!text) return []
    if (node.type === 'table') return [{ table: clip(text) }]
    if (node.type === 'chart') return [{ chart: clip(text) }]
    const run = node.type === 'shape' || node.type === 'text' ? node.text?.lines[0]?.runs[0] : null
    return [
      {
        text: clip(text),
        ...(run?.fontSizePx ? { size: Math.round(run.fontSizePx / scale) } : {}),
        ...(run?.color ? { color: `#${run.color.replace('#', '')}` } : {}),
      },
    ]
  }
  const shown = slides.filter((s) => !s.hidden)
  return {
    brief: {
      slides: shown.map((slide, i) => ({
        slide: i + 1,
        ...(slide.background.kind === 'solid'
          ? { background: `#${slide.background.color.replace('#', '')}` }
          : {}),
        elements: slide.nodes.flatMap((n) => describe(n, slide.scale || 1)),
      })),
    },
    pictures,
  }
}
