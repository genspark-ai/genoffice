/**
 * Recolor Pictures in SmartArt Graphic, as PowerPoint keeps it: a flag in the data model's
 * extension list, and on the blip of every picture a duotone of the colour the diagram's
 * colours part gives the shape the picture is in.
 */
import { listPosition } from './dgm-palette'

const RECOLOR_URI = '{C62137D5-CB1D-491B-B009-E17868A290BF}'
const DGM14_NS = 'http://schemas.microsoft.com/office/drawing/2010/diagram'
const RECOLOR_EXT = `<a:ext uri="${RECOLOR_URI}"><dgm14:recolorImg xmlns:dgm14="${DGM14_NS}" val="1"/></a:ext>`
const RECOLOR_EXT_RE = new RegExp(`<a:ext uri="${RECOLOR_URI}">[\\s\\S]*?</a:ext>`, 'g')

const PT = /<dgm:pt\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dgm:pt>)/g
const BLIP = /<a:blip\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:blip>)/g
const DUOTONE = /<a:duotone>[\s\S]*?<\/a:duotone>/g
const COLOR = /<a:(\w+Clr)\b([^>]*?)(?:\/>|>[\s\S]*?<\/a:\1>)/g
const NO_OFFSET = '<a:hueOff val="0"/><a:satOff val="0"/><a:lumOff val="0"/><a:alphaOff val="0"/>'
const DARK = '<a:shade val="20000"/><a:satMod val="200000"/>'
const LIGHT = '<a:tint val="12000"/><a:satMod val="190000"/>'

/** Whether the diagram's pictures are recoloured with it */
export const dgmRecolorsPictures = (dataXml: string): boolean =>
  /<\w+:recolorImg\b[^>]*\bval="(?:1|true)"/.test(dataXml)

/** The data part with the flag set or taken off; the model's other extensions stay */
export function withDgmRecolorFlag(dataXml: string, on: boolean): string {
  const at = dataXml.lastIndexOf('</dgm:ptLst>')
  const end = dataXml.lastIndexOf('</dgm:dataModel>')
  if (at < 0 || end < at) return dataXml
  const without = dataXml
    .slice(at, end)
    .replace(RECOLOR_EXT_RE, '')
    .replace(/<dgm:extLst>\s*<\/dgm:extLst>|<dgm:extLst\/>/, '')
  const tail = !on
    ? without
    : without.includes('</dgm:extLst>')
      ? without.replace(
          /<\/dgm:extLst>(?![\s\S]*<\/dgm:extLst>)/,
          () => `${RECOLOR_EXT}</dgm:extLst>`,
        )
      : `${without}<dgm:extLst>${RECOLOR_EXT}</dgm:extLst>`
  return dataXml.slice(0, at) + tail + dataXml.slice(end)
}

/**
 * The colour of the theme a shape of `label` is filled from, the `index`-th of `count`: the
 * colour of the label's fill list at its place, without what the list does to it.
 */
function placeColor(
  colorsXml: string | null | undefined,
  label: string | undefined,
  index: number,
  count: number,
): { tag: string; attrs: string } {
  const list = (name: string | undefined): RegExpExecArray | null =>
    name && colorsXml
      ? new RegExp(
          `<dgm:styleLbl\\b[^>]*\\bname="${name}"[^>]*>[\\s\\S]*?<dgm:fillClrLst\\b([^>]*?)>([\\s\\S]*?)<\\/dgm:fillClrLst>`,
        ).exec(colorsXml)
      : null
  const m = list(label) ?? list('node1')
  const colors = [...(m?.[2] ?? '').matchAll(COLOR)]
  if (!colors.length) return { tag: 'schemeClr', attrs: ' val="accent1"' }
  const meth = /\bmeth="(\w+)"/.exec(m![1]!)?.[1] ?? 'repeat'
  const at = Math.round(listPosition(meth, index, Math.max(count, 1), colors.length))
  const c = colors[Math.min(Math.max(at, 0), colors.length - 1)]!
  return { tag: c[1]!, attrs: c[2]!.replace(/\s*\/$/, '') }
}

const duotoneXml = ({ tag, attrs }: { tag: string; attrs: string }): string =>
  `<a:duotone><a:${tag}${attrs}>${NO_OFFSET}${DARK}</a:${tag}>` +
  `<a:${tag}${attrs}>${NO_OFFSET}${LIGHT}</a:${tag}></a:duotone>`

/**
 * The data part with every picture recoloured in the colour of its shape under
 * `colorsXml`, or with `on` false with no picture recoloured.
 */
export function recolorDgmPictures(
  dataXml: string,
  colorsXml: string | null | undefined,
  on: boolean,
): string {
  if (!dataXml.includes('<a:blip')) return dataXml
  return dataXml.replace(PT, (pt, attrs: string, body: string | undefined) => {
    if (!body?.includes('<a:blip')) return pt
    const prSet = /<dgm:prSet\b([^>]*)/.exec(body)?.[1] ?? ''
    const of = (name: string): string | undefined =>
      new RegExp(`\\s${name}="([^"]*)"`).exec(prSet)?.[1]
    const duotone = on
      ? duotoneXml(
          placeColor(
            colorsXml,
            of('presStyleLbl'),
            Number(of('presStyleIdx') ?? 0),
            Number(of('presStyleCnt') ?? 1),
          ),
        )
      : ''
    const next = body.replace(BLIP, (_blip, blipAttrs: string, inner: string | undefined) => {
      const rest = (inner ?? '').replace(DUOTONE, '')
      const open = `<a:blip${blipAttrs.replace(/\s*\/$/, '')}`
      return duotone || rest ? `${open}>${duotone}${rest}</a:blip>` : `${open}/>`
    })
    return `<dgm:pt${attrs}>${next}</dgm:pt>`
  })
}
