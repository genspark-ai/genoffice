import { boardSchema, type Board, type Page, type Shape } from '../src/shared/board'

/** A page that holds `shapes`. */
export const pageWith = (shapes: Shape[] = [], id = 'page'): Page => ({ id, shapes })

/** A board of one page that holds `shapes`. */
export const onePage = (shapes: Shape[] = [], title = 'Board'): Board => ({
  format: 'genoffice-whiteboard',
  version: 2,
  title,
  branches: true,
  pages: [pageWith(shapes)],
})

/** The objects as the board schema reads them back; throws when a page cannot hold them. */
export const pageShapes = (shapes: unknown[]): Shape[] =>
  boardSchema.parse(onePage(shapes as Shape[])).pages[0].shapes
