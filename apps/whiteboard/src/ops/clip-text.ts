import type { BoardObject } from './describe-board'

export type ClippedObject = BoardObject & { textTruncated?: true; textLength?: number }

/**
 * Cuts each object's text to `max` characters. A cut text ends in a marker and the
 * object says so, so a reader knows not to write the text back as the whole of it.
 */
export function clipObjectText(objects: readonly BoardObject[], max: number): ClippedObject[] {
  return objects.map((object) => {
    const { text } = object
    if (text === undefined || text.length <= max) return object
    return {
      ...object,
      text: `${text.slice(0, max)}…(+${text.length - max} chars)`,
      textTruncated: true,
      textLength: text.length,
    }
  })
}
