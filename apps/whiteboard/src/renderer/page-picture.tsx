import { renderToStaticMarkup } from 'react-dom/server'
import type { Board, Canvas } from '../shared/board'
import type { PdfSheet } from '../shared/pdf-page'
import { ShapeView } from './ShapeView'
import { lineJumps } from './line-jumps'
import { pictureOf, type Picture } from './picture'

/**
 * A picture of a page that is not on screen, drawn as the board draws it. `mark` keeps the
 * ids its paints are found by apart from those of the other pictures in the same document.
 */
export function pagePicture(page: Canvas, mark: string): Picture {
  const hops = lineJumps(page.shapes, page.lineJumps)
  const markup = renderToStaticMarkup(
    <svg xmlns="http://www.w3.org/2000/svg">
      {page.shapes.map((shape) => (
        <ShapeView key={shape.id} shape={shape} jumps={hops.get(shape.id)} />
      ))}
    </svg>,
    { identifierPrefix: mark },
  )
  const drawn = new DOMParser().parseFromString(markup, 'image/svg+xml').documentElement
  return pictureOf(page.shapes, Array.from(drawn.children))
}

/** A sheet for every page of the board, empty ones too: sheet n is page n. */
export function pageSheets(board: Board): PdfSheet[] {
  return board.pages.map((page, at) => {
    const picture = pagePicture(page, `p${at}-`)
    return { svg: picture.markup, width: picture.pixelWidth, height: picture.pixelHeight }
  })
}
