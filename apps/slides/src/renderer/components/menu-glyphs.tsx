import type { ReactNode } from 'react'
import { OFFICE_GLYPHS } from '@genoffice/ui/office-glyphs'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import type { TransitionVariant } from '../../shared/ipc'
import type { OutlineDash } from '../menu-orders'
import { SLIDES_GLYPHS } from './slides-glyphs'

/**
 * The 16px glyphs of the ribbon's dropdown rows. Rows the suite already draws
 * borrow that drawing; the rest are drawn here on the same grid: 1px lines,
 * paper fills, blue for the part the row acts on, corner marks as badge + knock.
 */

const row = (body: ReactNode, badge?: ReactNode, knock?: ReactNode): Glyph => ({
  box: 16,
  body: () => body,
  ...(badge ? { badge: () => badge } : {}),
  ...(knock ? { knock: () => knock } : {}),
})
const NO_STROKE = { stroke: 'none' }
const DASHED = { opacity: 0.6, strokeDasharray: '1.5 1.5' }
const blue = (d: string) => <path className="wd-s-blue" d={d} />
const paper = (d: string) => <path className="wd-f-paper" d={d} />
const soft = (d: string) => <path className="wd-f-blue-soft wd-s-blue" d={d} />
const box = (x: number, y: number, w: number, h: number) => paper(`M${x} ${y}h${w}v${h}h${-w}z`)
const softBox = (x: number, y: number, w: number, h: number) => soft(`M${x} ${y}h${w}v${h}h${-w}z`)

// ---- marks over the lower-right corner, with the clearance round them ----
const CORNER = <rect x="8.5" y="8.5" width="7.5" height="7.5" />
const PLUS = <path className="wd-s-green" d="M12.5 10v5M10 12.5h5" />
const CROSS = <path className="wd-s-red" d="M10.5 10.5l4 4M14.5 10.5l-4 4" />
const CHECK = blue('M9.8 12.5l2 2 3.2-4')
const CARET = blue('M12.5 10v5M11.2 10h2.6M11.2 15h2.6')
const RESET = blue('M14.8 12.5a2.4 2.4 0 1 1-.8-1.8M14.5 9.2v1.7h-1.7')
const LENS = (
  <g className="wd-s-blue">
    <circle className="wd-f-paper" cx="11" cy="11" r="2.5" />
    <path d="M13 13l2 2" />
  </g>
)
const LENS_CLEAR = (
  <>
    <circle cx="11" cy="11" r="4" />
    <rect x="11" y="11" width="5" height="5" />
  </>
)
const cornered = (body: ReactNode, mark: ReactNode) => row(body, mark, CORNER)
const zoomed = (body: ReactNode) => row(body, LENS, LENS_CLEAR)

const slide = box(1.5, 3.5, 13, 9)
/** a film frame `w` wide, perforated down both sides */
const film = (w: number) => (
  <>
    {box(1.5, 3.5, w, 9)}
    <path style={{ opacity: 0.55 }} d={`M4.5 3.5v9M${w - 1.5} 3.5v9`} />
    <g style={{ fill: 'currentColor', stroke: 'none' }}>
      {[5, 7.5, 10].map((y) => (
        <g key={y}>
          <rect x="2.5" y={y} width="1" height="1" />
          <rect x={w - 0.5} y={y} width="1" height="1" />
        </g>
      ))}
    </g>
  </>
)
const section = (
  <>
    {blue('M1.5 4V2.5h13V4')}
    {box(1.5, 6.5, 13, 7)}
  </>
)
const table = (
  <>
    {box(1.5, 2.5, 13, 11)}
    <path d="M1.5 6.2h13M1.5 9.8h13M5.8 2.5v11M10.2 2.5v11" />
  </>
)
const picture = (
  <>
    {box(1.5, 2.5, 13, 11)}
    <circle className="wd-f-orange-mark" style={NO_STROKE} cx="11" cy="5.8" r="1.2" />
    {blue('M1.5 11l3.7-4 3.3 3.3 2-2 4 3.7')}
  </>
)
const clipboard = (
  <>
    <path className="wd-f-tan" d="M2.5 2.5h9v12h-9z" />
    {box(4.5, 1.5, 5, 2)}
  </>
)

const lineStep = (step: number) => {
  const count = Math.floor(12 / step) + 1
  const top = Math.floor(8 - ((count - 1) * step) / 2) + 0.5
  return row(blue(Array.from({ length: count }, (_, i) => `M2 ${top + i * step}h12`).join('')))
}
const margins = (inset: number, dashed = false) =>
  row(
    <>
      {box(1.5, 1.5, 13, 13)}
      <rect
        className="wd-s-blue"
        style={dashed ? { strokeDasharray: '1.5 1.5' } : undefined}
        x={1.5 + inset}
        y={1.5 + inset}
        width={13 - 2 * inset}
        height={13 - 2 * inset}
      />
    </>,
  )
/** an eraser of half-width `r`, its rubber end down */
const eraser = (r: number, mark?: ReactNode) =>
  row(
    <>
      <rect className="wd-f-paper" x={8 - r} y="1.5" width={2 * r} height="8" />
      <path className="wd-f-purple-soft wd-s-purple" d={`M${8 - r} 6.5h${2 * r}v3h${-2 * r}z`} />
      {mark}
    </>,
  )
/** a box of the ratio w:h, as large as the 13px cell takes */
export const ratioGlyph = (w: number, h: number): Glyph => {
  const k = 13 / Math.max(w, h)
  const [bw, bh] = [w * k, h * k]
  return row(<rect className="wd-f-paper" x={8 - bw / 2} y={8 - bh / 2} width={bw} height={bh} />)
}

const UNION = 'M1.5 1.5h9v4h4v9h-9v-4h-4z'

const ROW_GLYPHS = {
  /** opens a pane or a dialog with the rest of the settings */
  options: row(
    <>
      <path d="M1.5 3.5h13M1.5 8h13M1.5 12.5h13" />
      <g className="wd-f-paper wd-s-blue">
        <circle cx="10.5" cy="3.5" r="1.5" />
        <circle cx="5" cy="8" r="1.5" />
        <circle cx="11.5" cy="12.5" r="1.5" />
      </g>
    </>,
  ),
  moreColors: row(
    <>
      {paper(
        'M8 14.5A6.5 6.5 0 1 1 14.5 8c0 2.6-1.8 2.8-3.4 2.8-1.2 0-1.8.6-1.8 1.7 0 1.2-.3 2-1.3 2z',
      )}
      <g style={NO_STROKE}>
        <circle className="wd-f-red" cx="5" cy="8.8" r="1.1" />
        <circle className="wd-f-orange-mark" cx="6.3" cy="5.2" r="1.1" />
        <circle className="wd-f-blue-mark" cx="10.3" cy="5.4" r="1.1" />
      </g>
    </>,
  ),

  // ---- Paste, Copy ----
  paste: row(
    clipboard,
    <>
      {box(6.5, 6.5, 8, 8)}
      {blue('M8.5 9h4M8.5 11.5h4')}
    </>,
    <rect x="5.5" y="5.5" width="10.5" height="10.5" />,
  ),
  pasteSpecial: row(
    clipboard,
    <>
      {box(6.5, 6.5, 8, 8)}
      {blue('M8.5 9h.1M8.5 11.8h.1M10.3 9h2.4M10.3 11.8h2.4')}
    </>,
    <rect x="5.5" y="5.5" width="10.5" height="10.5" />,
  ),
  copy: row(
    box(2.5, 1.5, 8, 10),
    box(5.5, 4.5, 8, 10),
    <rect x="5.5" y="4.5" width="8" height="10" />,
  ),
  duplicate: cornered(box(1.5, 1.5, 11, 11), PLUS),

  // ---- New Slide, Section ----
  duplicateSlide: row(
    box(1.5, 2.5, 10, 7),
    softBox(4.5, 6.5, 10, 7),
    <rect x="4.5" y="6.5" width="10" height="7" />,
  ),
  outline: OFFICE_GLYPHS.textFromFile,
  reuseSlides: row(
    <>
      {box(1.5, 1.5, 9, 6)}
      {box(5.5, 8.5, 9, 6)}
      {blue('M12.5 2.5v4M11 5l1.5 1.5L14 5')}
    </>,
  ),
  sectionAdd: cornered(section, PLUS),
  sectionRename: cornered(section, CARET),
  sectionRemove: cornered(section, CROSS),
  sectionRemoveAll: cornered(
    <>
      {blue('M1.5 3V1.5h13V3M1.5 9.5V8h13v1.5')}
      {box(1.5, 4.5, 13, 2)}
      {box(1.5, 11.5, 13, 3)}
    </>,
    CROSS,
  ),
  sectionCollapse: row(
    <>
      {box(1.5, 6.5, 13, 3)}
      {blue('M8 1v3.5M6.3 2.8 8 4.5l1.7-1.7M8 15v-3.5M6.3 13.2 8 11.5l1.7 1.7')}
    </>,
  ),
  sectionExpand: row(
    <>
      {box(1.5, 6.5, 13, 3)}
      {blue('M8 4.5V1M6.3 2.7 8 1l1.7 1.7M8 11.5V15M6.3 13.3 8 15l1.7-1.7')}
    </>,
  ),

  // ---- Paragraph ----
  spacing100: lineStep(2),
  spacing115: lineStep(2.5),
  spacing150: lineStep(3),
  spacing200: lineStep(4),
  spacing250: lineStep(5),
  spacing300: lineStep(6),
  spaceBefore: row(
    <>
      <path d="M2 9.5h12M2 12h12M2 14.5h8" />
      {blue('M8 7V1.5M6.3 3.2 8 1.5l1.7 1.7')}
    </>,
  ),
  spaceAfter: row(
    <>
      <path d="M2 1.5h12M2 4h12M2 6.5h8" />
      {blue('M8 9v5.5M6.3 12.8 8 14.5l1.7-1.7')}
    </>,
  ),
  moreColumns: OFFICE_GLYPHS.layoutColumns,
  moreDirection: OFFICE_GLYPHS.layoutTextDirection,
  moreAlign: SLIDES_GLYPHS.alignText16,

  // ---- Shapes ----
  changeShape: row(
    <>
      {box(1.5, 1.5, 7, 7)}
      <circle className="wd-f-blue-soft wd-s-blue" cx="11" cy="11" r="3.5" />
    </>,
  ),
  editPoints: SLIDES_GLYPHS.editShape,
  reroute: row(
    <>
      {box(1.5, 1.5, 4, 4)}
      {box(10.5, 10.5, 4, 4)}
      {blue('M7 3.5h5.5V9M11 7.5 12.5 9 14 7.5')}
    </>,
  ),
  mergeUnion: row(soft(UNION)),
  mergeCombine: row(
    <>
      {soft(UNION)}
      <path className="wd-f-paper wd-s-blue" d="M5.5 5.5h5v5h-5z" />
    </>,
  ),
  mergeFragment: row(
    <>
      {soft('M1.5 1.5h8v3h-5v5h-3z')}
      {soft('M6.5 6.5h3v3h-3z')}
      {soft('M14.5 14.5h-8v-3h5v-5h3z')}
    </>,
  ),
  mergeIntersect: row(
    <>
      <path style={DASHED} d={UNION} />
      {soft('M5.5 5.5h5v5h-5z')}
    </>,
  ),
  mergeSubtract: row(
    <>
      <path style={DASHED} d="M10.5 5.5h4v9h-9v-4" />
      {soft('M1.5 1.5h9v4h-5v5h-4z')}
    </>,
  ),
  fillPicture: row(picture),
  fillGradient: row(
    <>
      {box(1.5, 1.5, 13, 13)}
      <g className="wd-f-blue-mark" style={NO_STROKE}>
        <rect style={{ opacity: 0.25 }} x="2" y="5" width="12" height="3" />
        <rect style={{ opacity: 0.55 }} x="2" y="8" width="12" height="3" />
        <rect x="2" y="11" width="12" height="3" />
      </g>
    </>,
  ),
  fillSolid: row(softBox(1.5, 1.5, 13, 13)),
  fillTexture: row(
    <>
      <path className="wd-f-tan" d="M1.5 1.5h13v13h-13z" />
      <path d="M1.5 5.8h13M1.5 10.2h13M6 1.5v4.3M10.5 5.8v4.4M6 10.2v4.3" />
    </>,
  ),

  // ---- Effects ----
  fxPreset: row(
    <>
      {softBox(1.5, 3.5, 13, 9)}
      <path className="wd-f-paper" style={NO_STROKE} d="M3 5h10v2H3z" />
    </>,
  ),
  fxShadow: row(
    <>
      <rect className="wd-f-shade" style={NO_STROKE} x="5" y="5" width="10" height="10" />
      {box(1.5, 1.5, 10, 10)}
    </>,
  ),
  fxReflection: row(
    <>
      {box(2.5, 1.5, 11, 6)}
      <path className="wd-f-blue-soft" style={DASHED} d="M2.5 9.5h11v5h-11z" />
    </>,
  ),
  fxGlow: row(
    <>
      <rect
        className="wd-s-sky"
        style={{ opacity: 0.4, strokeWidth: 3.5 }}
        x="3.5"
        y="3.5"
        width="9"
        height="9"
      />
      {box(3.5, 3.5, 9, 9)}
    </>,
  ),
  fxSoftEdges: row(
    <>
      <rect className="wd-f-blue-soft" style={NO_STROKE} x="4" y="4" width="8" height="8" />
      <path style={DASHED} d="M1.5 1.5h13v13h-13z" />
    </>,
  ),
  fxBevel: row(
    <>
      {box(1.5, 1.5, 13, 13)}
      {soft('M5 5h6v6H5z')}
      <path d="M1.5 1.5 5 5M14.5 1.5 11 5M1.5 14.5 5 11M14.5 14.5 11 11" />
    </>,
  ),
  fxRotation: row(
    <>
      {paper('M3.5 4.5l7 2v7l-7-3z')}
      {blue('M6 1.8c4 0 8 2 8 5.7M12.3 6l1.7 1.7L15.4 6')}
    </>,
  ),
  fxTransform: row(blue('M1.5 6c4-5 9-5 13 0M1.5 13.5c4-5 9-5 13 0M1.5 6v7.5M14.5 6v7.5')),

  // ---- Picture ----
  crop: row(blue('M4.5 1v10.5H15M1 4.5h10.5V15')),
  cropAuto: row(
    <>
      <path style={DASHED} d="M1.5 1.5h13v13h-13z" />
      {softBox(4.5, 4.5, 7, 7)}
    </>,
  ),
  cropToShape: row(
    <>
      <path style={DASHED} d="M1.5 1.5h13v13h-13z" />
      <circle className="wd-f-blue-soft wd-s-blue" cx="8" cy="8" r="5" />
    </>,
  ),
  cropAspect: row(
    <>
      {box(1.5, 3.5, 13, 9)}
      {blue('M4 8V6h2M12 8v2h-2')}
    </>,
  ),
  cropFill: row(
    <>
      {softBox(1.5, 3.5, 13, 9)}
      {blue('M6.5 8h-3M5 6.5 3.5 8 5 9.5M9.5 8h3M11 6.5 12.5 8 11 9.5')}
    </>,
  ),
  cropFit: row(
    <>
      {box(1.5, 3.5, 13, 9)}
      {softBox(5.5, 3.5, 5, 9)}
    </>,
  ),
  cropReset: cornered(blue('M4.5 1v10.5H15M1 4.5h10.5V15'), RESET),
  pictureFile: row(
    <>
      <path className="wd-f-tan" d="M1.5 13.5v-11h5l1.5 2h6.5v9z" />
      {blue('M4 11.5l2.5-3 2 2 1.5-1.5 2 2.5')}
    </>,
  ),
  pictureClipboard: row(
    clipboard,
    <>
      {box(5.5, 7.5, 9, 7)}
      {blue('M5.5 13l2.7-2.7 2 2 1.3-1.3 3 2.5')}
    </>,
    <rect x="4.5" y="6.5" width="11.5" height="9.5" />,
  ),
  pictureCompress: row(
    <>
      {softBox(5.5, 5.5, 5, 5)}
      {blue(
        'M1.5 1.5l3 3M4.5 2v2.5H2M14.5 1.5l-3 3M11.5 2v2.5H14M1.5 14.5l3-3M4.5 14v-2.5H2M14.5 14.5l-3-3M11.5 14v-2.5H14',
      )}
    </>,
  ),
  pictureReset: cornered(picture, RESET),
  pictureResetSize: cornered(
    <>
      <path style={DASHED} d="M1.5 1.5h13v13h-13z" />
      {softBox(3.5, 3.5, 7, 7)}
    </>,
    RESET,
  ),
  transparentColor: row(
    <>
      {paper('M2 14l.8-3 6-6 2.2 2.2-6 6z')}
      {blue('M8 4l4 4M10 6l2.2-2.6a1.3 1.3 0 0 1 1.8 1.8L11.4 7.4')}
    </>,
  ),

  // ---- Slide Size ----
  size43: ratioGlyph(4, 3),
  size169: ratioGlyph(16, 9),
  sizeA4: row(
    <>
      {paper('M2.5 4.5h8.5l2.5 2.5v5h-11z')}
      <path d="M11 4.5V7h2.5" />
    </>,
  ),
  sizeA3: row(
    <>
      {box(1.5, 3.5, 13, 9)}
      <path className="wd-s-blue" style={{ strokeDasharray: '1.5 1.5' }} d="M8 3.5v9" />
    </>,
  ),
  sizeLandscape: OFFICE_GLYPHS.pageLandscape,
  sizePortrait: OFFICE_GLYPHS.pagePortrait,
  sizeCustom: row(
    <>
      {slide}
      {blue('M4.5 10.5l7-5M9 5.5h2.5V8M7 10.5H4.5V8')}
    </>,
  ),
  sizeDefault: cornered(slide, CHECK),

  // ---- Insert ----
  zoomSummary: zoomed(
    <>
      {box(1.5, 1.5, 5.5, 4)}
      {box(9, 1.5, 5.5, 4)}
      {box(1.5, 8.5, 5.5, 4)}
      {box(9, 8.5, 5.5, 4)}
    </>,
  ),
  zoomSection: zoomed(section),
  zoomSlide: zoomed(slide),
  audioFile: row(
    <>
      {paper('M1.5 6h3L8.5 2.5v11L4.5 10h-3z')}
      {blue('M10.5 6a3 3 0 0 1 0 4M12.5 4a6 6 0 0 1 0 8')}
    </>,
  ),
  audioRecord: row(
    <>
      <rect className="wd-f-paper" x="5.5" y="1.5" width="5" height="8" rx="2.5" />
      {blue('M3 7.5a5 5 0 0 0 10 0M8 12.5v2M5.5 14.5h5')}
    </>,
  ),
  insertTable: OFFICE_GLYPHS.table,

  // ---- Draw, Review ----
  eraserStroke: eraser(3, blue('M1.5 13.5c4-3 8 2 13-1')),
  eraserSmall: eraser(1.5, <circle className="wd-s-blue" cx="8" cy="13" r="1" />),
  eraserMedium: eraser(3, <circle className="wd-s-blue" cx="8" cy="13" r="2" />),
  eraserSegment: eraser(3, blue('M1 13.5h4M11 13.5h4')),
  inkHide: SLIDES_GLYPHS.hideInk,
  inkDeleteSlide: cornered(
    <>
      {slide}
      {blue('M3.5 9c2-4 3.5 2 5.5-2s2-1 3 0')}
    </>,
    CROSS,
  ),
  inkDeleteAll: cornered(
    <>
      <path d="M3.5 3.5v-2h11v8h-2" />
      {box(1.5, 3.5, 11, 9)}
      {blue('M3.5 9c1.5-4 3 2 4.5-2s2-1 2.5 0')}
    </>,
    CROSS,
  ),

  // ---- Slide Show, Animations ----
  clearCurrent: cornered(film(13), CROSS),
  clearAll: cornered(
    <>
      <path d="M3.5 3.5v-2h11v8h-2" />
      {film(11)}
    </>,
    CROSS,
  ),
  preview: SLIDES_GLYPHS.previewAnimation,
  autoPreview: row(
    <>
      <path className="wd-f-blue wd-s-blue" d="M6.5 5.5v5l4-2.5z" />
      {blue('M14 8a6 6 0 1 1-1.8-4.3M12.5 1.2v2.7H9.8')}
    </>,
  ),
  pathLocked: row(
    <>
      {box(3.5, 7.5, 9, 7)}
      {blue('M5.5 7.5V5a2.5 2.5 0 0 1 5 0v2.5')}
    </>,
  ),
  pathUnlocked: row(
    <>
      {box(3.5, 7.5, 9, 7)}
      {blue('M5.5 7.5V4a2.5 2.5 0 0 1 4.8-1')}
    </>,
  ),
  pathReverse: row(blue('M2 5.5h11M10.5 3 13 5.5 10.5 8M14 11.5H3M5.5 9 3 11.5 5.5 14')),
  seqOne: row(
    <>
      {softBox(1.5, 2.5, 13, 11)}
      <path d="M4 6h8M4 8h8M4 10h5" />
    </>,
  ),
  seqAll: row(
    <>
      {softBox(1.5, 2.5, 13, 3)}
      {softBox(1.5, 6.5, 13, 3)}
      {softBox(1.5, 10.5, 13, 3)}
    </>,
  ),
  seqParagraph: row(
    <>
      {softBox(1.5, 2.5, 13, 3)}
      {box(1.5, 6.5, 13, 3)}
      {box(1.5, 10.5, 13, 3)}
    </>,
  ),

  // ---- Table ----
  selectTable: row(
    <>
      {softBox(1.5, 2.5, 13, 11)}
      <path className="wd-s-blue" d="M1.5 6.2h13M1.5 9.8h13M5.8 2.5v11M10.2 2.5v11" />
    </>,
  ),
  selectColumn: row(
    <>
      {table}
      {soft('M5.8 2.5h4.4v11H5.8z')}
    </>,
  ),
  selectRow: row(
    <>
      {table}
      {soft('M1.5 6.2h13v3.6h-13z')}
    </>,
  ),
  deleteColumns: cornered(
    <>
      {table}
      {soft('M5.8 2.5h4.4v11H5.8z')}
    </>,
    CROSS,
  ),
  deleteRows: cornered(
    <>
      {table}
      {soft('M1.5 6.2h13v3.6h-13z')}
    </>,
    CROSS,
  ),
  deleteTable: cornered(table, CROSS),
  marginsNormal: margins(3),
  marginsNone: margins(0),
  marginsNarrow: margins(1.8),
  marginsWide: margins(4.5),
  marginsCustom: margins(3, true),

  // ---- SmartArt ----
  shapeAfter: row(
    <>
      {box(1.5, 5.5, 5, 5)}
      {softBox(9.5, 5.5, 5, 5)}
    </>,
  ),
  shapeBefore: row(
    <>
      {softBox(1.5, 5.5, 5, 5)}
      {box(9.5, 5.5, 5, 5)}
    </>,
  ),
  shapeAbove: row(
    <>
      {softBox(5.5, 1.5, 5, 5)}
      {box(5.5, 9.5, 5, 5)}
    </>,
  ),
  shapeBelow: row(
    <>
      {box(5.5, 1.5, 5, 5)}
      {softBox(5.5, 9.5, 5, 5)}
    </>,
  ),
  shapeAssistant: row(
    <>
      <path d="M8 5.5v5M6.5 10.5H8" />
      {box(5.5, 1.5, 5, 4)}
      {softBox(1.5, 8.5, 5, 4)}
    </>,
  ),
  branchStandard: row(
    <>
      <path d="M8 5.5V8M3.5 10.5V8h9v2.5" />
      {box(5.5, 1.5, 5, 4)}
      {softBox(1.5, 10.5, 4, 4)}
      {softBox(10.5, 10.5, 4, 4)}
    </>,
  ),
  branchBoth: row(
    <>
      <path d="M8 5.5v7M5.5 8.5h5M5.5 12.5h5" />
      {box(5.5, 1.5, 5, 4)}
      {softBox(1.5, 7.5, 4, 2)}
      {softBox(10.5, 7.5, 4, 2)}
      {softBox(1.5, 11.5, 4, 2)}
      {softBox(10.5, 11.5, 4, 2)}
    </>,
  ),
  branchLeft: row(
    <>
      <path d="M12.5 5.5v7M9.5 8.5h3M9.5 12.5h3" />
      {box(9.5, 1.5, 5, 4)}
      {softBox(3.5, 7.5, 6, 2)}
      {softBox(3.5, 11.5, 6, 2)}
    </>,
  ),
  branchRight: row(
    <>
      <path d="M3.5 5.5v7M3.5 8.5h3M3.5 12.5h3" />
      {box(1.5, 1.5, 5, 4)}
      {softBox(6.5, 7.5, 6, 2)}
      {softBox(6.5, 11.5, 6, 2)}
    </>,
  ),
  toText: OFFICE_GLYPHS.textBoxSimple,
  toShapes: OFFICE_GLYPHS.objUngroup,
  recolorPictures: row(
    picture,
    <circle className="wd-f-pink" cx="12" cy="12" r="2.5" />,
    <circle cx="12" cy="12" r="4" />,
  ),
} satisfies Record<string, Glyph>

export type RowGlyphName = keyof typeof ROW_GLYPHS
export const MENU_ROW_GLYPHS: Record<RowGlyphName, Glyph> = ROW_GLYPHS

/** The glyph column of a menu row; without a glyph it holds the row's place in the column */
export function MenuGlyph({ glyph }: { glyph?: Glyph | undefined }) {
  return (
    <span className="rb-menu-glyph" aria-hidden="true">
      {glyph && <WordGlyph glyph={glyph} size={16} />}
    </span>
  )
}

export function Mg({ name }: { name: RowGlyphName }) {
  return <MenuGlyph glyph={MENU_ROW_GLYPHS[name]} />
}

/** a row's glyph on its own, for a control that brings the column */
export const rowGlyph = (name: RowGlyphName) => (
  <WordGlyph glyph={MENU_ROW_GLYPHS[name]} size={16} />
)

// ---- Large framed previews: how the text will be arranged ----

/** A, B and C in thin strokes, each 8 x 13, set 10 apart */
const LETTERS = [
  'M0 13 4 0l4 13M1.5 8.5h5',
  'M.5 0v13h3.8a3.4 3.4 0 0 0 0-6.8H.5M4 6.2A3.1 3.1 0 0 0 4 0H.5',
  'M7.6 2.6a4 6.5 0 1 0 0 7.8',
]
const letters = (place: (i: number) => string) =>
  LETTERS.map((d, i) => (
    <path key={i} vectorEffect="non-scaling-stroke" transform={place(i)} d={d} />
  ))
/** the word ABC centred in the frame, turned as a whole */
const word = (turn: number, scale: number) => (
  <g transform={`translate(22 16) rotate(${turn}) scale(${scale}) translate(-14 -6.5)`}>
    {letters((i) => `translate(${i * 10} 0)`)}
  </g>
)
/** three bulleted lines of text, the first at `top` */
const bulleted = (top: number) =>
  [0, 5, 10].map((dy) => (
    <g key={dy}>
      <rect
        className="wd-f-blue-mark"
        style={NO_STROKE}
        x="4"
        y={top + dy - 1.5}
        width="3"
        height="3"
      />
      <path style={{ opacity: 0.55 }} d={`M10.5 ${top + dy}h29`} />
    </g>
  ))
const inColumns = (columns: ReadonlyArray<readonly [x: number, width: number]>) => (
  <path
    className="wd-s-blue"
    d={[6.5, 11.5, 16.5, 21.5, 26.5]
      .flatMap((y) => columns.map(([x, w]) => `M${x} ${y}h${w}`))
      .join('')}
  />
)

export const MENU_PREVIEWS = {
  horz: word(0, 1.25),
  vert: word(90, 0.93),
  vert270: word(-90, 0.93),
  wordArtVert: letters((i) => `translate(${22 - 4 * 0.6} ${2.9 + i * 9.2}) scale(0.6)`),
  top: bulleted(5.5),
  middle: bulleted(10.5),
  bottom: bulleted(16.5),
  columns1: inColumns([[5, 34]]),
  columns2: inColumns([
    [5, 15],
    [24, 15],
  ]),
  columns3: inColumns([
    [4.5, 9],
    [17.5, 9],
    [30.5, 9],
  ]),
} satisfies Record<string, ReactNode>
export type MenuPreviewName = keyof typeof MENU_PREVIEWS

export function MenuPreview({ name }: { name: MenuPreviewName }) {
  return (
    <svg
      className="wd-icon rb-menu-preview"
      width="44"
      height="32"
      viewBox="0 0 44 32"
      fill="none"
      stroke="currentColor"
      strokeWidth="1"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <rect className="wd-f-paper" x=".5" y=".5" width="43" height="31" />
      {MENU_PREVIEWS[name]}
    </svg>
  )
}

// ---- Effect Options: where the effect travels, or what it opens from ----

const ARROWS: Record<string, string> = {
  up: 'M8 12.5v-9M5 6.5l3-3 3 3',
  down: 'M8 3.5v9M5 9.5l3 3 3-3',
  left: 'M12.5 8h-9M6.5 5l-3 3 3 3',
  right: 'M3.5 8h9M9.5 5l3 3-3 3',
  upLeft: 'M11.5 11.5l-7-7M4.5 8.5v-4h4',
  upRight: 'M4.5 11.5l7-7M7.5 4.5h4v4',
  downLeft: 'M11.5 4.5l-7 7M4.5 7.5v4h4',
  downRight: 'M4.5 4.5l7 7M7.5 11.5h4v-4',
}
/** from a side is away from it */
const AWAY: ReadonlyArray<readonly [RegExp, string]> = [
  [/fromTopLeft$/i, 'downRight'],
  [/fromTopRight$/i, 'downLeft'],
  [/fromBottomLeft$/i, 'upRight'],
  [/fromBottomRight$/i, 'upLeft'],
  [/fromTop$/i, 'down'],
  [/fromBottom$/i, 'up'],
  [/fromLeft$/i, 'right'],
  [/fromRight$/i, 'left'],
]
const TOWARDS: ReadonlyArray<readonly [RegExp, string]> = [
  [/toTopLeft$/i, 'upLeft'],
  [/toTopRight$/i, 'upRight'],
  [/toBottomLeft$/i, 'downLeft'],
  [/toBottomRight$/i, 'downRight'],
  [/(toTop|^up|floatUp)$/i, 'up'],
  [/(toBottom|^down|floatDown)$/i, 'down'],
  [/(toLeft|^left|doubleLeft|singleLeft)$/i, 'left'],
  [/(toRight|^right|^across|doubleRight|singleRight)$/i, 'right'],
]
const page = box(1.5, 1.5, 13, 13)
const onPage = (over: ReactNode) =>
  row(
    <>
      {page}
      {over}
    </>,
  )
const OPTION_GLYPHS: Record<string, Glyph> = {
  ...Object.fromEntries(Object.entries(ARROWS).map(([k, d]) => [k, onPage(blue(d))])),
  horizontal: onPage(blue('M4 5h8M4 8h8M4 11h8')),
  vertical: onPage(blue('M5 4v8M8 4v8M11 4v8')),
  horizontalIn: onPage(blue('M8 3v3.5M6.5 5 8 6.5 9.5 5M8 13V9.5M6.5 11 8 9.5l1.5 1.5')),
  horizontalOut: onPage(blue('M8 6.5V3M6.5 4.5 8 3l1.5 1.5M8 9.5V13M6.5 11.5 8 13l1.5-1.5')),
  verticalIn: onPage(blue('M3 8h3.5M5 6.5 6.5 8 5 9.5M13 8H9.5M11 6.5 9.5 8l1.5 1.5')),
  verticalOut: onPage(blue('M6.5 8H3M4.5 6.5 3 8l1.5 1.5M9.5 8H13M11.5 6.5 13 8l-1.5 1.5')),
  in: onPage(blue('M3.5 3.5l3 3M6.5 4v2.5H4M12.5 12.5l-3-3M9.5 12V9.5H12')),
  out: onPage(blue('M6.5 6.5l-3-3M3.5 6V3.5H6M9.5 9.5l3 3M12.5 10v2.5H10')),
  circle: onPage(<circle className="wd-f-blue-soft wd-s-blue" cx="8" cy="8" r="4" />),
  box: onPage(soft('M4.5 4.5h7v7h-7z')),
  diamond: onPage(soft('M8 3.5 12.5 8 8 12.5 3.5 8z')),
  plus: onPage(soft('M6.5 4h3v2.5H12v3H9.5V12h-3V9.5H4v-3h2.5z')),
  wedge: onPage(soft('M8 12.5l-4-7h8z')),
  center: onPage(<circle className="wd-f-blue-mark wd-s-blue" cx="8" cy="8" r="1.5" />),
  leftDown: onPage(blue(ARROWS.downLeft!)),
  leftUp: onPage(blue(ARROWS.upLeft!)),
  rightDown: onPage(blue(ARROWS.downRight!)),
  rightUp: onPage(blue(ARROWS.upRight!)),
  clockwise: onPage(blue('M4 9a4 4 0 1 1 4 3.5M4 9l-1-2M4 9l2-1')),
  counterclockwise: onPage(blue('M12 9a4 4 0 1 0-4 3.5M12 9l1-2M12 9l-2-1')),
  plain: row(slide),
  smoothly: onPage(
    <rect
      className="wd-f-blue-soft"
      style={{ ...NO_STROKE, opacity: 0.8 }}
      x="4"
      y="4"
      width="8"
      height="8"
    />,
  ),
  throughBlack: onPage(
    <rect
      style={{ ...NO_STROKE, fill: 'currentColor', opacity: 0.8 }}
      x="4"
      y="4"
      width="8"
      height="8"
    />,
  ),
  byObject: onPage(
    <>
      {soft('M4 4h4v4H4z')}
      <circle className="wd-s-blue" cx="10.5" cy="10.5" r="2" />
    </>,
  ),
  byWord: onPage(blue('M4 6h3M9 6h3M4 10h5')),
  byChar: onPage(blue('M5 11.5 8 4.5l3 7M6 9.3h4')),
}

const lastWord = (id: string): string | undefined =>
  /(In|Out)$/.exec(id)?.[1]?.toLowerCase() ?? /^(in|out)(?=[A-Z])/.exec(id)?.[1]

/** The glyph of an Effect Options choice, by its id or its label's key; none for a plain amount */
export function effectOptionGlyph(id: string): Glyph | undefined {
  if (OPTION_GLYPHS[id]) return OPTION_GLYPHS[id]
  const way = [...AWAY, ...TOWARDS].find(([re]) => re.test(id))?.[1] ?? lastWord(id)
  return way ? OPTION_GLYPHS[way] : undefined
}

/** An animation's option row: a side is named by its label, which says from or to */
export const animOptionGlyph = (option: { id: string; label?: string }): Glyph | undefined =>
  effectOptionGlyph(
    option.label && /(From|To)(Top|Bottom|Left|Right)/.test(option.label)
      ? option.label
      : option.id,
  )

export const transitionVariantGlyph = (variant: TransitionVariant): Glyph =>
  effectOptionGlyph(variant) ?? OPTION_GLYPHS.plain!

// ---- Outline weight and dashes: the line itself ----

const DASH_UNITS: Record<OutlineDash, number[]> = {
  solid: [],
  sysDot: [1, 1],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
}

export function LinePreview({
  widthPt = 1.5,
  dash = 'solid',
}: {
  widthPt?: number
  dash?: OutlineDash
}) {
  const px = (widthPt * 4) / 3
  return (
    <svg className="rb-line-preview" width="56" height="10" viewBox="0 0 56 10" aria-hidden="true">
      <path
        d="M0 5h56"
        stroke="currentColor"
        strokeWidth={px}
        strokeDasharray={DASH_UNITS[dash].map((n) => n * px).join(' ') || undefined}
      />
    </svg>
  )
}
