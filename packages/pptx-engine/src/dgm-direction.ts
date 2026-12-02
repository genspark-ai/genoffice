/**
 * Right to Left for a diagram in one of this app's layouts: the direction where PowerPoint
 * keeps it (the `dir` variable on the presentation point of the layout's root node), which
 * layouts say anything about it, and the mirror image their drawing then is.
 */
import { buildDgmLayoutXml } from './dgm-layouts'
import { dgmPartId, type DgmLayoutKey } from './dgm-model'

const PT = /<dgm:pt\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:pt>)/g
const attr = (attrs: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)?.[1]

const takes = new Map<DgmLayoutKey, boolean>()

/** Whether a layout's definition lays its nodes out differently for the other direction */
export function dgmLayoutTakesDirection(layout: DgmLayoutKey): boolean {
  let known = takes.get(layout)
  if (known == null) {
    known = buildDgmLayoutXml(layout).includes('func="var" arg="dir"')
    takes.set(layout, known)
  }
  return known
}

interface Root {
  docId: string
  /** the presentation point of the layout's root node, when the part has one */
  pres?: string
}

function rootOf(dataXml: string): Root | null {
  let docId: string | undefined
  for (const m of dataXml.matchAll(PT)) {
    if (attr(m[1]!, 'type') === 'doc') docId = attr(m[1]!, 'modelId')
  }
  if (!docId) return null
  for (const m of dataXml.matchAll(PT)) {
    if (attr(m[1]!, 'type') !== 'pres') continue
    // the root node's is the one that presents the document point and states the variable
    if (new RegExp(`presAssocID="${docId}"`).test(m[0]) && /<dgm:dir\b/.test(m[0]))
      return { docId, pres: m[0] }
  }
  return { docId }
}

/** Whether the diagram runs right to left */
export const dgmRightToLeft = (dataXml: string): boolean =>
  /<dgm:dir\b[^>]*\bval="rev"/.test(rootOf(dataXml)?.pres ?? '')

const newModelId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`

/**
 * The data part with its direction set. A root presentation point the part has keeps all
 * else it says; where there is none and the direction is the other one, the point is
 * written as PowerPoint writes it: named after the definition's root node, with that
 * node's variables, presenting the document point. Null when nothing changes.
 */
export function setDgmRightToLeft(
  dataXml: string,
  layoutXml: string,
  rtl: boolean,
  newId: () => string = newModelId,
): string | null {
  const root = rootOf(dataXml)
  if (!root || dgmRightToLeft(dataXml) === rtl) return null
  const dir = rtl ? '<dgm:dir val="rev"/>' : '<dgm:dir/>'
  if (root.pres) {
    return dataXml.replace(root.pres, () =>
      root.pres!.replace(/<dgm:dir\b[^>]*?(?:\/>|><\/dgm:dir>)/, () => dir),
    )
  }
  const node = /<dgm:layoutNode name="([^"]+)"[^>]*>\s*<dgm:varLst>([\s\S]*?)<\/dgm:varLst>/.exec(
    layoutXml,
  )
  if (!node || !/<dgm:dir\b/.test(node[2]!)) return null
  const presId = newId()
  const vars = node[2]!.replace(/<dgm:dir\b[^>]*?\/>/, () => dir)
  const pt =
    `<dgm:pt modelId="${presId}" type="pres"><dgm:prSet presAssocID="${root.docId}" presName="${node[1]}" presStyleCnt="0">` +
    `<dgm:presLayoutVars>${vars}</dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>`
  const cxn =
    `<dgm:cxn modelId="${newId()}" type="presOf" srcId="${root.docId}" destId="${presId}" srcOrd="0" destOrd="0" ` +
    `presId="${dgmPartId(layoutXml) ?? ''}"/>`
  if (!dataXml.includes('</dgm:ptLst>')) return null
  const withPt = dataXml.replace('</dgm:ptLst>', () => `${pt}</dgm:ptLst>`)
  return /<dgm:cxnLst\s*\/>/.test(withPt)
    ? withPt.replace(/<dgm:cxnLst\s*\/>/, () => `<dgm:cxnLst>${cxn}</dgm:cxnLst>`)
    : withPt.replace('</dgm:cxnLst>', () => `${cxn}</dgm:cxnLst>`)
}

// shapes that are their own mirror image: the rest are flipped where they stand
const SYMMETRIC = new Set(['rect', 'roundRect', 'ellipse', 'diamond', 'trapezoid', 'triangle'])
const FULL_TURN = 21600000

/** A drawing as its mirror image in a frame `cx` wide: text stays as it reads */
export function mirrorDgmDrawing(drawingXml: string, cx: number): string {
  const frame =
    (tag: string, flip: boolean): ((whole: string, ...g: string[]) => string) =>
    (_whole, attrs: string, x: string, y: string, w: string, h: string) => {
      const rot = Number(/\brot="(-?\d+)"/.exec(attrs)?.[1] ?? 0)
      let next = attrs.replace(/\s(?:rot|flipH)="[^"]*"/g, '')
      if (rot) next = ` rot="${(FULL_TURN - (rot % FULL_TURN)) % FULL_TURN}"${next}`
      if (flip !== /\bflipH="1"/.test(attrs)) next += ' flipH="1"'
      return (
        `<${tag}${next}><a:off x="${Math.round(cx) - Number(x) - Number(w)}" y="${y}"/>` +
        `<a:ext cx="${w}" cy="${h}"/>`
      )
    }
  const XFRM = (tag: string): RegExp =>
    new RegExp(
      `<${tag}\\b([^>]*)><a:off x="(-?\\d+)" y="(-?\\d+)"\\/><a:ext cx="(\\d+)" cy="(\\d+)"\\/>`,
    )
  return drawingXml.replace(/<dsp:sp\b[\s\S]*?<\/dsp:sp>/g, (sp) => {
    const prst = /<a:prstGeom prst="([^"]+)"/.exec(sp)?.[1] ?? ''
    return sp
      .replace(
        /\blIns="(\d+)"([^>]*?)\brIns="(\d+)"/,
        (_m, l: string, mid: string, r: string) => `lIns="${r}"${mid}rIns="${l}"`,
      )
      .replace(XFRM('a:xfrm'), frame('a:xfrm', !SYMMETRIC.has(prst)))
      .replace(XFRM('dsp:txXfrm'), frame('dsp:txXfrm', false))
  })
}
