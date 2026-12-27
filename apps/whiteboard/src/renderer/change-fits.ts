import { shapeSchema, type Board } from '../shared/board'

/**
 * Whether the objects a change touched are ones a board holds. The main process keeps no board
 * with an object outside the format, nor any change after it, so a save would write the board
 * from before. Objects the board already had are not looked at again.
 */
export function changeFits(before: Board, next: Board): boolean {
  const pages = new Map(before.pages.map((item) => [item.id, item]))
  return next.pages.every((item) => {
    const was = pages.get(item.id)
    if (was === item) return true
    const had = new Set(was?.shapes)
    return item.shapes.every((shape) => had.has(shape) || shapeSchema.safeParse(shape).success)
  })
}
