import type { ImageWrap } from '../../src/types'

export const WRAP_CHOICES: ImageWrap[] = [
  'square-left',
  'square-right',
  'tight-left',
  'tight-right',
  'through-left',
  'through-right',
  'topBottom',
  'behind',
  'front',
]

const POLYGON =
  '<wp:wrapPolygon edited="1"><wp:start x="300" y="0"/><wp:lineTo x="0" y="9000"/>' +
  '<wp:lineTo x="21000" y="21600"/><wp:lineTo x="300" y="0"/></wp:wrapPolygon>'

const WRAP_TEXTS = ['bothSides', 'left', 'right', 'largest'] as const

const WRAP_ELEMENTS: Array<[string, string]> = [
  ['no wrap element', ''],
  ['wrapNone', '<wp:wrapNone/>'],
  ...WRAP_TEXTS.map((t): [string, string] => [
    `wrapSquare ${t}`,
    `<wp:wrapSquare wrapText="${t}"/>`,
  ]),
  ...WRAP_TEXTS.map((t): [string, string] => [
    `wrapTight ${t}`,
    `<wp:wrapTight wrapText="${t}">${POLYGON}</wp:wrapTight>`,
  ]),
  ...WRAP_TEXTS.map((t): [string, string] => [
    `wrapThrough ${t}`,
    `<wp:wrapThrough wrapText="${t}">${POLYGON}</wp:wrapThrough>`,
  ]),
  ['wrapTopAndBottom', '<wp:wrapTopAndBottom/>'],
]

const PLACES: Array<[string, string]> = [
  ...['left', 'center', 'right', 'inside', 'outside'].map((a): [string, string] => [
    `aligned ${a}`,
    `<wp:align>${a}</wp:align>`,
  ]),
  // either side of the midline the reader splits the page at
  ['offset left', '<wp:posOffset>476250</wp:posOffset>'],
  ['offset right', '<wp:posOffset>4000000</wp:posOffset>'],
]

const FRAMES = ['page', 'margin', 'column', 'character', 'leftMargin'] as const

const PICTURE =
  '<wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="1270000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic>'

export const INLINE_DRAWING =
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1905000" cy="1270000"/>${PICTURE}</wp:inline></w:drawing>`

/** what a wrap change must leave alone, told apart from what a rebuilt anchor starts with */
export const ANCHOR_OWN = 'distT="11" distB="22" distL="33" distR="44"'
export const ANCHOR_FLAGS = 'locked="1" layoutInCell="0" allowOverlap="0"'
export const PLACE_V =
  '<wp:positionV relativeFrom="page"><wp:posOffset>777777</wp:posOffset></wp:positionV>'

export interface AnchorShape {
  name: string
  drawing: string
  positionH: string
  /** centred in its column: read as a band whatever its wrap element is */
  columnCentre: boolean
}

export function anchorShapes(): AnchorShape[] {
  const shapes: AnchorShape[] = []
  for (const frame of FRAMES)
    for (const [placed, place] of PLACES)
      for (const [element, wrapXml] of WRAP_ELEMENTS)
        for (const behind of ['0', '1']) {
          const positionH = `<wp:positionH relativeFrom="${frame}">${place}</wp:positionH>`
          shapes.push({
            name: `${frame} frame, ${placed}, ${element}, behindDoc ${behind}`,
            positionH,
            columnCentre: frame === 'column' && placed === 'aligned center',
            drawing:
              `<w:drawing><wp:anchor ${ANCHOR_OWN} simplePos="0" relativeHeight="251658247" ` +
              `behindDoc="${behind}" ${ANCHOR_FLAGS}><wp:simplePos x="0" y="0"/>${positionH}${PLACE_V}` +
              `<wp:extent cx="1905000" cy="1270000"/>${wrapXml}${PICTURE}</wp:anchor></w:drawing>`,
          })
        }
  return shapes
}

/** a picture paragraph of its own (a picture block) and one sharing its line with text (a run picture) */
export const asBlock = (drawing: string) => `<w:p><w:r>${drawing}</w:r></w:p>`
export const asRun = (drawing: string) =>
  `<w:p><w:r><w:t>Text beside the picture.</w:t></w:r><w:r>${drawing}</w:r></w:p>`
