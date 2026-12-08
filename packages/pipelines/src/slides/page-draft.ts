import type { PageSpec, SpecElement } from './page-spec'

/**
 * The page a spec still being written already describes: the root object cut
 * after the last top-level element that is closed. Null until one is.
 */
export function draftPageSpecJson(raw: string): { json: string; elements: number } | null {
  const start = raw.indexOf('{')
  if (start < 0) return null
  let depth = 0
  let inString = false
  let escaped = false
  let stringFrom = -1
  let lastString = ''
  let inElements = false
  let elements = 0
  let cut = -1
  let arrayEnd = -1
  for (let i = start; i < raw.length; i++) {
    const c = raw[i]
    if (inString) {
      if (escaped) escaped = false
      else if (c === '\\') escaped = true
      else if (c === '"') {
        inString = false
        if (depth === 1) lastString = raw.slice(stringFrom, i)
      }
      continue
    }
    if (c === '"') {
      inString = true
      stringFrom = i + 1
    } else if (c === '{' || c === '[') {
      if (c === '[' && depth === 1 && lastString === 'elements' && arrayEnd < 0) inElements = true
      depth++
    } else if (c === '}' || c === ']') {
      depth--
      if (inElements && depth === 2 && c === '}') {
        elements++
        cut = i + 1
      } else if (inElements && depth === 1) {
        inElements = false
        arrayEnd = i + 1
      } else if (depth === 0) {
        return elements ? { json: raw.slice(start, i + 1), elements } : null
      }
    }
  }
  if (!elements) return null
  return arrayEnd >= 0
    ? { json: `${raw.slice(start, arrayEnd)}}`, elements }
    : { json: `${raw.slice(start, cut)}]}`, elements }
}

const PICTURE_PLACE_FILL = '#D9D9D9'

/** The spec with a plain box where each picture goes, so a draft is drawn without downloading any. */
export function withPicturePlaces(spec: PageSpec): PageSpec {
  return {
    ...spec,
    elements: spec.elements.map((el): SpecElement => {
      if (el.type !== 'image') return el
      const { x, y, w, h, rot } = el
      return {
        type: 'shape',
        shape: el.mask === 'ellipse' ? 'ellipse' : el.radius ? 'roundRect' : 'rect',
        fill: PICTURE_PLACE_FILL,
        x,
        y,
        w,
        h,
        ...(el.radius && el.mask !== 'ellipse' ? { radius: el.radius } : {}),
        ...(rot ? { rot } : {}),
      }
    }),
  }
}
