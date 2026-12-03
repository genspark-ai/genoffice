/**
 * The colour choices of Change Colors, each a colours part of this app's own: which colours
 * of the theme the labels of its layouts take for fill, outline and text, one for all the
 * shapes of a label or a list spread over them.
 */
import { DGM_COLORS_ID, DGM_STYLE_LABELS, type DgmStyleLabel } from './dgm-model'
import { DGM_NS } from './dgm-parts'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const OWN = DGM_COLORS_ID.replace(/accent1$/, '')

/** How a list of several colours goes over the shapes: each in turn, there and back, or spread from first to last */
type Meth = 'repeat' | 'cycle' | 'span'

type Mod = readonly [name: string, val: number]
const clr = (scheme: string, ...mods: Mod[]): string =>
  mods.length
    ? `<a:schemeClr val="${scheme}">${mods.map(([n, v]) => `<a:${n} val="${v}"/>`).join('')}</a:schemeClr>`
    : `<a:schemeClr val="${scheme}"/>`
/** A colour with one more modifier, after those it has */
const withMod = (color: string, [name, val]: Mod): string =>
  color.endsWith('/>')
    ? color.replace(/\/>$/, `><a:${name} val="${val}"/></a:schemeClr>`)
    : color.replace(/<\/a:schemeClr>$/, `<a:${name} val="${val}"/></a:schemeClr>`)

export type DgmColorGroup = 'primary' | 'colorful' | 1 | 2 | 3 | 4 | 5 | 6
export type DgmColorKind =
  | 'dark1Outline'
  | 'dark2Outline'
  | 'dark2Fill'
  | 'colorful'
  | 'range2to3'
  | 'range3to4'
  | 'range4to5'
  | 'range5to6'
  | 'outline'
  | 'fill'
  | 'gradientRange'
  | 'gradientLoop'
  | 'transparentRange'

export interface DgmColorChoice {
  /** what the op and the gallery call it */
  key: string
  group: DgmColorGroup
  kind: DgmColorKind
  /** the id the part states: this app's own */
  id: string
  title: string
  category: string
}

interface Recipe {
  /** the colours of the shapes that are nodes, and how they go over them */
  fills: string[]
  meth: Meth
  lines: string[]
  /** the text on a node */
  text: string
  /** the colour the arrows, lines and shapes behind are tinted from */
  base: string
}

const LIGHT = clr('lt1')

function recipe(choice: DgmColorChoice): Recipe {
  const one = (base: string): Pick<Recipe, 'meth' | 'base'> => ({ meth: 'repeat', base })
  const filled = (fills: string[], meth: Meth, base: string): Recipe => ({
    fills,
    meth,
    lines: [LIGHT],
    text: 'lt1',
    base,
  })
  const outlined = (base: string, text: string): Recipe => ({
    fills: [LIGHT],
    lines: [clr(base, ['shade', 80000])],
    text,
    ...one(base),
  })
  const accents = (from: number, to: number): string[] =>
    Array.from({ length: to - from + 1 }, (_v, i) => clr(`accent${from + i}`))
  switch (choice.kind) {
    case 'dark1Outline':
      return outlined('dk1', 'dk1')
    case 'dark2Outline':
      return outlined('dk2', 'dk2')
    case 'dark2Fill':
      return filled([clr('dk2')], 'repeat', 'dk2')
    case 'colorful':
      return filled(accents(2, 6), 'repeat', 'accent2')
    case 'range2to3':
      return filled(accents(2, 3), 'span', 'accent2')
    case 'range3to4':
      return filled(accents(3, 4), 'span', 'accent3')
    case 'range4to5':
      return filled(accents(4, 5), 'span', 'accent4')
    case 'range5to6':
      return filled(accents(5, 6), 'span', 'accent5')
  }
  const accent = `accent${choice.group as number}`
  switch (choice.kind) {
    case 'outline':
      return outlined(accent, 'dk1')
    case 'gradientRange':
      return filled([clr(accent, ['shade', 80000]), clr(accent, ['tint', 50000])], 'span', accent)
    case 'gradientLoop':
      return filled([clr(accent, ['shade', 80000]), clr(accent, ['tint', 50000])], 'cycle', accent)
    case 'transparentRange':
      return filled([clr(accent, ['alpha', 90000]), clr(accent, ['alpha', 40000])], 'span', accent)
    default:
      return filled([clr(accent)], 'repeat', accent)
  }
}

const choice = (
  key: string,
  group: DgmColorGroup,
  kind: DgmColorKind,
  title: string,
  category: string,
): DgmColorChoice => ({ key, group, kind, id: `${OWN}${key}`, title, category })

const ACCENT_KINDS: ReadonlyArray<[DgmColorKind, string, string]> = [
  ['outline', 'Outline', 'Colored Outline'],
  // the first part this app wrote: its id has no more than the accent
  ['fill', '', 'Colored Fill'],
  ['gradientRange', 'Range', 'Gradient Range'],
  ['gradientLoop', 'Loop', 'Gradient Loop'],
  ['transparentRange', 'Clear', 'Transparent Gradient Range'],
]

/** Every choice, in the order of PowerPoint's gallery */
export const DGM_COLOR_CHOICES: readonly DgmColorChoice[] = [
  choice('dark1Outline', 'primary', 'dark1Outline', 'Dark 1 Outline', 'mainScheme'),
  choice('dark2Outline', 'primary', 'dark2Outline', 'Dark 2 Outline', 'mainScheme'),
  choice('dark2Fill', 'primary', 'dark2Fill', 'Dark 2 Fill', 'mainScheme'),
  choice('colorful', 'colorful', 'colorful', 'Colorful - Accent Colors', 'colorful'),
  ...([2, 3, 4, 5] as const).map((n) =>
    choice(
      `colorful${n}to${n + 1}`,
      'colorful',
      `range${n}to${n + 1}` as DgmColorKind,
      `Colorful Range - Accent Colors ${n} to ${n + 1}`,
      'colorful',
    ),
  ),
  ...([1, 2, 3, 4, 5, 6] as const).flatMap((n) =>
    ACCENT_KINDS.map(([kind, suffix, name]) =>
      choice(`accent${n}${suffix}`, n, kind, `${name} - Accent ${n}`, `accent${n}`),
    ),
  ),
]

export const dgmColorChoice = (key: string): DgmColorChoice | undefined =>
  DGM_COLOR_CHOICES.find((c) => c.key === key)

// what each label is to the nodes: one of them, or something tinted from the base colour
type Role =
  | 'node'
  | 'seeThrough'
  | 'arrow'
  | 'behind'
  | 'bare'
  | 'pale'
  | 'lightBox'
  | 'link'
  | 'photo'
  | 'over'
const ROLE: Record<DgmStyleLabel, Role> = {
  node1: 'node',
  alignNode1: 'node',
  vennNode1: 'seeThrough',
  sibTrans2D1: 'arrow',
  bgShp: 'behind',
  revTx: 'bare',
  alignAccFollowNode1: 'pale',
  fgAcc1: 'lightBox',
  parChTrans1D2: 'link',
  fgImgPlace1: 'photo',
  fgShp: 'over',
}

/** The colours part of a choice */
export function buildDgmChoiceColorsXml(c: DgmColorChoice): string {
  const r = recipe(c)
  const list = (name: string, colors: readonly string[], meth: Meth = 'repeat'): string =>
    colors.length
      ? `<dgm:${name} meth="${meth}">${colors.join('')}</dgm:${name}>`
      : `<dgm:${name}/>`
  const label = (
    name: DgmStyleLabel,
    fills: readonly string[],
    lines: readonly string[],
    text: string,
    meth: Meth = 'repeat',
  ): string =>
    `<dgm:styleLbl name="${name}">${list('fillClrLst', fills, meth)}${list('linClrLst', lines, meth)}` +
    `<dgm:effectClrLst/><dgm:txLinClrLst/>${list('txFillClrLst', [clr(text)])}<dgm:txEffectClrLst/></dgm:styleLbl>`
  const tinted = (pct: number): string => clr(r.base, ['tint', pct * 1000])
  const byRole = (name: DgmStyleLabel): string => {
    switch (ROLE[name]) {
      case 'node':
        // a node in a row of its like has its outline in its own colour where it is filled
        return label(
          name,
          r.fills,
          name === 'alignNode1' && r.text === 'lt1' ? r.fills : r.lines,
          r.text,
          r.meth,
        )
      case 'seeThrough':
        return label(
          name,
          // a fill that fades already keeps its own alpha
          r.fills.map((f) => (f.includes('<a:alpha ') ? f : withMod(f, ['alpha', 50000]))),
          r.lines,
          'tx1',
          r.meth,
        )
      case 'arrow':
        return label(name, [tinted(60)], [tinted(60)], 'lt1')
      case 'behind':
        return label(name, [tinted(40)], [tinted(40)], 'dk1')
      case 'bare':
        return label(name, [clr('lt1', ['alpha', 0])], [clr('lt1', ['alpha', 0])], 'tx1')
      case 'pale':
        return label(
          name,
          [clr(r.base, ['alpha', 90000], ['tint', 40000])],
          [clr(r.base, ['alpha', 90000], ['tint', 40000])],
          'dk1',
        )
      case 'lightBox':
        return label(name, [clr('lt1', ['alpha', 90000])], [clr(r.base)], 'dk1')
      case 'link':
        return label(name, [clr(r.base, ['shade', 60000])], [clr(r.base, ['shade', 60000])], 'tx1')
      case 'photo':
        return label(name, [tinted(50)], [LIGHT], 'lt1')
      case 'over':
        return label(name, [tinted(60)], [LIGHT], 'lt1')
    }
  }
  return (
    `${XML_DECL}<dgm:colorsDef xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}" uniqueId="${c.id}">` +
    `<dgm:title val="${c.title}"/><dgm:desc val=""/>` +
    `<dgm:catLst><dgm:cat type="${c.category}" pri="11200"/></dgm:catLst>` +
    (Object.keys(DGM_STYLE_LABELS) as DgmStyleLabel[]).map(byRole).join('') +
    '</dgm:colorsDef>'
  )
}

const baseId = (id: string): string => id.replace(/#\d+$/, '')
const OFFICE = 'urn:microsoft.com/office/officeart/2005/8/colors/'
const OFFICE_KIND = ['Outline', '', 'Range', 'Loop', 'Clear']

/**
 * The choice a colours part is: one of this app's by its id, or PowerPoint's own of the same
 * place in its gallery (`accent0_1`…`accent0_3`, `colorful1`…`colorful5`, `accentN_1`…`accentN_5`).
 */
export function dgmColorChoiceOf(colorsXml: string | null | undefined): DgmColorChoice | undefined {
  const id = baseId(/\buniqueId="([^"]+)"/.exec(colorsXml ?? '')?.[1] ?? '')
  const own = DGM_COLOR_CHOICES.find((c) => c.id === id)
  if (own || !id.startsWith(OFFICE)) return own
  const name = id.slice(OFFICE.length)
  const accent = /^accent(\d)_(\d)$/.exec(name)
  if (accent?.[1] === '0')
    return dgmColorChoice(
      ['dark1Outline', 'dark2Outline', 'dark2Fill'][Number(accent[2]) - 1] ?? '',
    )
  if (accent)
    return dgmColorChoice(`accent${accent[1]}${OFFICE_KIND[Number(accent[2]) - 1] ?? '?'}`)
  const colorful = /^colorful(\d)$/.exec(name)
  if (!colorful) return undefined
  const n = Number(colorful[1])
  return dgmColorChoice(n === 1 ? 'colorful' : `colorful${n}to${n + 1}`)
}
