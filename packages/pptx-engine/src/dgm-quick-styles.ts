/**
 * The choices of the SmartArt Styles gallery, each a quick style part of this app's own:
 * which of the theme's line, fill and effect styles the labels take, and for the styles
 * with depth the camera, the light and the shape's bevel and material.
 */
import { DGM_QUICK_STYLE_ID, DGM_STYLE_LABELS, type DgmStyleLabel } from './dgm-model'
import { DGM_NS } from './dgm-parts'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const OWN = DGM_QUICK_STYLE_ID.replace(/simple$/, '')
const NO_COLOR = '<a:scrgbClr r="0" g="0" b="0"/>'

export interface DgmQuickStyle {
  key: string
  id: string
  title: string
  category: 'simple' | '3D'
  /** indexes into the theme's line, fill and effect styles for a shape that is filled */
  line: number
  fill: number
  effect: number
  /** the scene the whole diagram stands in */
  camera?: string
  light?: { rig: string; dir: string }
  /** depth and bevel of a filled shape, in EMU, and what it is made of */
  bevel?: { w: number; h: number; prst?: string }
  depth?: number
  material?: string
  /** how far the shapes stand off the ground, in EMU */
  z?: number
}

const style = (s: Omit<DgmQuickStyle, 'id'>): DgmQuickStyle => ({ ...s, id: `${OWN}${s.key}` })

/** Every choice, in the order of PowerPoint's gallery */
export const DGM_QUICK_STYLES: readonly DgmQuickStyle[] = [
  style({ key: 'simple', title: 'Simple Fill', category: 'simple', line: 2, fill: 1, effect: 0 }),
  style({
    key: 'whiteOutline',
    title: 'White Outline',
    category: 'simple',
    line: 3,
    fill: 1,
    effect: 0,
  }),
  style({ key: 'subtle', title: 'Subtle Effect', category: 'simple', line: 0, fill: 2, effect: 1 }),
  style({
    key: 'moderate',
    title: 'Moderate Effect',
    category: 'simple',
    line: 0,
    fill: 2,
    effect: 2,
  }),
  style({
    key: 'intense',
    title: 'Intense Effect',
    category: 'simple',
    line: 0,
    fill: 3,
    effect: 3,
  }),
  style({
    key: 'polished',
    title: 'Polished',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    bevel: { w: 120900, h: 88900 },
  }),
  style({
    key: 'inset',
    title: 'Inset',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    bevel: { w: 139700, h: 139700, prst: 'relaxedInset' },
  }),
  style({
    key: 'cartoon',
    title: 'Cartoon',
    category: '3D',
    line: 1,
    fill: 1,
    effect: 0,
    bevel: { w: 50800, h: 50800, prst: 'hardEdge' },
    material: 'plastic',
  }),
  style({
    key: 'powder',
    title: 'Powder',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    bevel: { w: 139700, h: 139700, prst: 'divot' },
    material: 'powder',
  }),
  style({
    key: 'brickScene',
    title: 'Brick Scene',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    camera: 'perspectiveRelaxedModerately',
    depth: 190500,
    material: 'flat',
    z: 190500,
  }),
  style({
    key: 'flatScene',
    title: 'Flat Scene',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    camera: 'isometricOffAxis2Left',
    light: { rig: 'soft', dir: 't' },
    material: 'flat',
    z: 100000,
  }),
  style({
    key: 'metallicScene',
    title: 'Metallic Scene',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    camera: 'orthographicFront',
    light: { rig: 'balanced', dir: 't' },
    bevel: { w: 127000, h: 25400, prst: 'softRound' },
    material: 'metal',
  }),
  style({
    key: 'sunsetScene',
    title: 'Sunset Scene',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    camera: 'perspectiveRelaxedModerately',
    light: { rig: 'sunset', dir: 't' },
    bevel: { w: 101600, h: 101600 },
    depth: 50800,
  }),
  style({
    key: 'birdsEyeScene',
    title: 'Bird’s Eye Scene',
    category: '3D',
    line: 0,
    fill: 1,
    effect: 0,
    camera: 'perspectiveAbove',
    light: { rig: 'threePt', dir: 't' },
    bevel: { w: 63500, h: 25400 },
    depth: 63500,
  }),
]

export const dgmQuickStyle = (key: string): DgmQuickStyle | undefined =>
  DGM_QUICK_STYLES.find((s) => s.key === key)

/** The quick style part of a choice */
export function buildDgmChoiceQuickStyleXml(s: DgmQuickStyle): string {
  const scene =
    `<dgm:scene3d><a:camera prst="${s.camera ?? 'orthographicFront'}"/>` +
    `<a:lightRig rig="${s.light?.rig ?? 'threePt'}" dir="${s.light?.dir ?? 't'}"/></dgm:scene3d>`
  const attrs =
    (s.z ? ` z="${s.z}"` : '') +
    (s.depth ? ` extrusionH="${s.depth}"` : '') +
    (s.material ? ` prstMaterial="${s.material}"` : '')
  const bevel = s.bevel
    ? `<a:bevelT w="${s.bevel.w}" h="${s.bevel.h}"${s.bevel.prst ? ` prst="${s.bevel.prst}"` : ''}/>`
    : ''
  const solid = bevel ? `<dgm:sp3d${attrs}>${bevel}</dgm:sp3d>` : `<dgm:sp3d${attrs}/>`
  const label = (name: DgmStyleLabel): string => {
    const l = DGM_STYLE_LABELS[name]
    // a shape that is filled takes the style's line, fill and effect; a line or bare text
    // keeps what it has, and no depth
    const filled = l.fill > 0
    const refs =
      `<dgm:style><a:lnRef idx="${filled && l.line ? s.line : l.line}">${NO_COLOR}</a:lnRef>` +
      `<a:fillRef idx="${filled ? s.fill : 0}">${NO_COLOR}</a:fillRef>` +
      `<a:effectRef idx="${filled ? s.effect : 0}">${NO_COLOR}</a:effectRef>` +
      `<a:fontRef idx="minor"><a:schemeClr val="${l.text}"/></a:fontRef></dgm:style>`
    return `<dgm:styleLbl name="${name}">${scene}${filled ? solid : '<dgm:sp3d/>'}<dgm:txPr/>${refs}</dgm:styleLbl>`
  }
  return (
    `${XML_DECL}<dgm:styleDef xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}" uniqueId="${s.id}">` +
    `<dgm:title val="${s.title.replace('’', '&#8217;')}"/><dgm:desc val=""/>` +
    `<dgm:catLst><dgm:cat type="${s.category}" pri="10100"/></dgm:catLst>${scene}` +
    (Object.keys(DGM_STYLE_LABELS) as DgmStyleLabel[]).map(label).join('') +
    '</dgm:styleDef>'
  )
}

const base = (id: string): string => id.replace(/#\d+$/, '')
const OFFICE = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/'

/**
 * The choice a quick style part is: one of this app's by its id, or PowerPoint's own of the
 * same place in its gallery (`simple1`…`simple5`, `3d1`…`3d9`).
 */
export function dgmQuickStyleOf(
  quickStyleXml: string | null | undefined,
): DgmQuickStyle | undefined {
  const id = base(/\buniqueId="([^"]+)"/.exec(quickStyleXml ?? '')?.[1] ?? '')
  const own = DGM_QUICK_STYLES.find((s) => s.id === id)
  if (own) return own
  const office = /^(simple|3d)(\d+)$/i.exec(id.startsWith(OFFICE) ? id.slice(OFFICE.length) : '')
  if (!office) return undefined
  const at = Number(office[2]) - 1 + (office[1]!.toLowerCase() === '3d' ? 5 : 0)
  return office[1]!.toLowerCase() === 'simple' && at > 4 ? undefined : DGM_QUICK_STYLES[at]
}

// the widths of the three line styles of an Office theme, which PowerPoint writes out
const LINE_WIDTH = [6350, 12700, 19050]
const SHAPE = /<dsp:sp\b[^>]*>[\s\S]*?<\/dsp:sp>/g
const LINE = /<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/
const SOLID = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/
const ref = (name: string): RegExp =>
  new RegExp(`(<a:${name} idx=")(\\d+)(">)([\\s\\S]*?)(</a:${name}>)`)

/**
 * A drawing in a quick style: every shape that is filled takes the style's line (as
 * PowerPoint writes it: the width of that line style, or none), its fill and effect styles
 * of the theme, and its bevel, depth and scene. The fill of a style past the first is left
 * to the theme's fill style, in the shape's own colour; the first is the plain colour.
 */
export function styledDgmDrawing(drawingXml: string, s: DgmQuickStyle | undefined): string {
  if (!s || s.key === 'simple') return drawingXml
  // PowerPoint leaves the scene out where it is the plain one; a reader that draws the bevel
  // from the shape alone needs it said
  const scene =
    s.camera || s.light || s.bevel || s.depth
      ? `<a:scene3d><a:camera prst="${s.camera ?? 'orthographicFront'}"/>` +
        `<a:lightRig rig="${s.light?.rig ?? 'threePt'}" dir="${s.light?.dir ?? 't'}"/></a:scene3d>`
      : ''
  const attrs =
    (s.z ? ` z="${s.z}"` : '') +
    (s.depth ? ` extrusionH="${s.depth}"` : '') +
    (s.material ? ` prstMaterial="${s.material}"` : '')
  const bevel = s.bevel
    ? `<a:bevelT w="${s.bevel.w}" h="${s.bevel.h}"${s.bevel.prst ? ` prst="${s.bevel.prst}"` : ''}/>`
    : ''
  const solid = bevel ? `<a:sp3d${attrs}>${bevel}</a:sp3d>` : attrs ? `<a:sp3d${attrs}/>` : ''
  return drawingXml.replace(SHAPE, (sp) => {
    const style = /<dsp:style>[\s\S]*?<\/dsp:style>/.exec(sp)?.[0]
    const spPr = /<dsp:spPr>([\s\S]*?)<\/dsp:spPr>/.exec(sp)?.[1]
    if (!style || spPr == null || Number(ref('fillRef').exec(style)?.[2] ?? 0) < 1) return sp
    const outlined = Number(ref('lnRef').exec(style)?.[2] ?? 0) > 0
    const line = outlined ? s.line : 0
    let nextPr = spPr
    const ln = LINE.exec(nextPr)?.[0]
    if (ln && SOLID.test(ln)) {
      const color = SOLID.exec(ln)![0]
      nextPr = nextPr.replace(ln, () =>
        line ? `<a:ln w="${LINE_WIDTH[line - 1]}">${color}</a:ln>` : '<a:ln><a:noFill/></a:ln>',
      )
    }
    let nextStyle = style
      .replace(
        ref('lnRef'),
        (_m, a: string, _i: string, b: string, c: string, d: string) => a + line + b + c + d,
      )
      .replace(
        ref('effectRef'),
        (_m, a: string, _i: string, b: string, c: string, d: string) => a + s.effect + b + c + d,
      )
    const lnNow = LINE.exec(nextPr)?.[0]
    const rest = lnNow ? nextPr.replace(lnNow, '') : nextPr
    const fill = SOLID.exec(rest)
    nextStyle = nextStyle.replace(
      ref('fillRef'),
      (_m, a: string, _i: string, b: string, c: string, d: string) =>
        a + s.fill + b + (s.fill > 1 && fill ? fill[1] : c) + d,
    )
    if (s.fill > 1 && fill) nextPr = rest.replace(fill[0], '') + (lnNow ?? '')
    return sp
      .replace(
        `<dsp:spPr>${spPr}</dsp:spPr>`,
        () => `<dsp:spPr>${nextPr}${scene}${solid}</dsp:spPr>`,
      )
      .replace(style, () => nextStyle)
  })
}
