/**
 * PowerPoint's slide transitions as data: gallery order and categories, the Effect Options
 * of each, and the element each choice is written as. No imports, so the renderer can share it.
 */

export const TRANSITION_GALLERY = {
  subtle: [
    'none',
    'morph',
    'fade',
    'push',
    'wipe',
    'split',
    'reveal',
    'cut',
    'randomBars',
    'shape',
    'pull',
    'cover',
    'flash',
  ],
  exciting: [
    'fallOver',
    'drape',
    'curtains',
    'wind',
    'prestige',
    'fracture',
    'crush',
    'peelOff',
    'pageCurl',
    'airplane',
    'origami',
    'dissolve',
    'checkerboard',
    'blinds',
    'clock',
    'ripple',
    'honeycomb',
    'glitter',
    'vortex',
    'shred',
    'switch',
    'flip',
    'gallery',
    'cube',
    'doors',
    'box',
    'comb',
    'zoom',
    'random',
  ],
  dynamic: ['pan', 'ferrisWheel', 'conveyor', 'rotate', 'window', 'orbit', 'flyThrough'],
} as const

export type TransitionCategory = keyof typeof TRANSITION_GALLERY
export type SlideTransitionKind = (typeof TRANSITION_GALLERY)[TransitionCategory][number]

export const TRANSITION_KINDS: readonly SlideTransitionKind[] = [
  ...TRANSITION_GALLERY.subtle,
  ...TRANSITION_GALLERY.exciting,
  ...TRANSITION_GALLERY.dynamic,
]

export type SlideTransitionVariant =
  | 'fromBottom'
  | 'fromLeft'
  | 'fromRight'
  | 'fromTop'
  | 'fromTopRight'
  | 'fromBottomRight'
  | 'fromTopLeft'
  | 'fromBottomLeft'
  | 'verticalOut'
  | 'horizontalIn'
  | 'horizontalOut'
  | 'verticalIn'
  | 'smoothly'
  | 'throughBlack'
  /** Cut straight to the next slide: PowerPoint's None */
  | 'plain'
  | 'smoothlyFromRight'
  | 'smoothlyFromLeft'
  | 'throughBlackFromRight'
  | 'throughBlackFromLeft'
  | 'vertical'
  | 'horizontal'
  | 'circle'
  | 'diamond'
  | 'plus'
  | 'in'
  | 'out'
  | 'left'
  | 'right'
  | 'doubleLeft'
  | 'doubleRight'
  | 'singleLeft'
  | 'singleRight'
  | 'clockwise'
  | 'counterclockwise'
  | 'wedge'
  | 'center'
  | 'hexagonsFromLeft'
  | 'hexagonsFromTop'
  | 'hexagonsFromRight'
  | 'hexagonsFromBottom'
  | 'diamondsFromLeft'
  | 'diamondsFromTop'
  | 'diamondsFromRight'
  | 'diamondsFromBottom'
  /** Morph: what is matched and moved between the two slides */
  | 'byObject'
  | 'byWord'
  | 'byChar'
  | 'stripsIn'
  | 'stripsOut'
  | 'particlesIn'
  | 'particlesOut'
  | 'inWithBounce'
  | 'outWithBounce'

type Ns = 'p' | 'p14' | 'p15'
type Attrs = Record<string, string>
interface Choice {
  variant: SlideTransitionVariant | null
  ns: Ns
  el: string
  attrs: Attrs
}

/** Attribute values the schema assumes when the file leaves them out. */
const DEFAULTS: Record<string, Attrs> = {
  push: { dir: 'l' },
  wipe: { dir: 'l' },
  cover: { dir: 'l' },
  pull: { dir: 'l' },
  split: { orient: 'horz', dir: 'out' },
  fade: { thruBlk: '0' },
  cut: { thruBlk: '0' },
  blinds: { dir: 'horz' },
  checker: { dir: 'horz' },
  comb: { dir: 'horz' },
  randomBar: { dir: 'horz' },
  strips: { dir: 'lu' },
  zoom: { dir: 'out' },
  wheel: { spokes: '4' },
  wheelReverse: { spokes: '4' },
  vortex: { dir: 'l' },
  switch: { dir: 'l' },
  flip: { dir: 'l' },
  gallery: { dir: 'l' },
  ferris: { dir: 'l' },
  conveyor: { dir: 'l' },
  ripple: { dir: 'center' },
  prism: { dir: 'l', isContent: '0', isInverted: '0' },
  doors: { dir: 'horz' },
  window: { dir: 'horz' },
  pan: { dir: 'l' },
  glitter: { dir: 'l', pattern: 'diamond' },
  warp: { dir: 'out' },
  flythrough: { dir: 'in', hasBounce: '0' },
  shred: { pattern: 'strip', dir: 'in' },
  reveal: { thruBlk: '0', dir: 'l' },
  prstTrans: { invX: '0', invY: '0' },
}

// dir is where the page travels: one that comes from the bottom moves up
const TRAVEL = {
  fromBottom: 'u',
  fromLeft: 'r',
  fromRight: 'l',
  fromTop: 'd',
  fromTopRight: 'ld',
  fromBottomRight: 'lu',
  fromTopLeft: 'rd',
  fromBottomLeft: 'ru',
} as const
type Side = keyof typeof TRAVEL

const SIDES_PUSH: Side[] = ['fromBottom', 'fromLeft', 'fromRight', 'fromTop']
const SIDES_WIPE: Side[] = ['fromRight', 'fromTop', 'fromLeft', 'fromBottom']
const SIDES_CUBE: Side[] = ['fromRight', 'fromBottom', 'fromLeft', 'fromTop']
const CORNERS: Side[] = ['fromTopRight', 'fromBottomRight', 'fromTopLeft', 'fromBottomLeft']

const c = (
  variant: SlideTransitionVariant | null,
  ns: Ns,
  el: string,
  attrs: Attrs = {},
): Choice => ({ variant, ns, el, attrs })
const sides = (list: Side[], ns: Ns, el: string, extra: Attrs = {}): Choice[] =>
  list.map((s) => c(s, ns, el, { ...extra, dir: TRAVEL[s] }))
const preset = (prst: string, plain: SlideTransitionVariant, mirrored: SlideTransitionVariant) => [
  c(plain, 'p15', 'prstTrans', { prst }),
  c(mirrored, 'p15', 'prstTrans', { prst, invX: '1' }),
]

/** Every choice of every kind, in PowerPoint's Effect Options order; the first is what a kind is applied as. */
const CHOICES: Record<Exclude<SlideTransitionKind, 'none' | 'morph'>, Choice[]> = {
  fade: [c('smoothly', 'p', 'fade'), c('throughBlack', 'p', 'fade', { thruBlk: '1' })],
  push: sides(SIDES_PUSH, 'p', 'push'),
  wipe: [...sides(SIDES_WIPE, 'p', 'wipe'), ...sides(CORNERS, 'p', 'strips')],
  split: [
    c('verticalOut', 'p', 'split', { orient: 'vert', dir: 'out' }),
    c('horizontalIn', 'p', 'split', { orient: 'horz', dir: 'in' }),
    c('horizontalOut', 'p', 'split', { orient: 'horz', dir: 'out' }),
    c('verticalIn', 'p', 'split', { orient: 'vert', dir: 'in' }),
  ],
  reveal: [
    c('smoothlyFromRight', 'p14', 'reveal', { dir: 'l' }),
    c('smoothlyFromLeft', 'p14', 'reveal', { dir: 'r' }),
    c('throughBlackFromRight', 'p14', 'reveal', { thruBlk: '1', dir: 'l' }),
    c('throughBlackFromLeft', 'p14', 'reveal', { thruBlk: '1', dir: 'r' }),
  ],
  cut: [c('plain', 'p', 'cut'), c('throughBlack', 'p', 'cut', { thruBlk: '1' })],
  randomBars: [
    c('vertical', 'p', 'randomBar', { dir: 'vert' }),
    c('horizontal', 'p', 'randomBar', { dir: 'horz' }),
  ],
  shape: [
    c('circle', 'p', 'circle'),
    c('diamond', 'p', 'diamond'),
    c('plus', 'p', 'plus'),
    c('in', 'p', 'zoom', { dir: 'in' }),
    c('out', 'p', 'zoom', { dir: 'out' }),
  ],
  pull: sides([...SIDES_WIPE, ...CORNERS], 'p', 'pull'),
  cover: sides([...SIDES_WIPE, ...CORNERS], 'p', 'cover'),
  flash: [c(null, 'p14', 'flash')],
  fallOver: preset('fallOver', 'left', 'right'),
  drape: preset('drape', 'left', 'right'),
  curtains: [c(null, 'p15', 'prstTrans', { prst: 'curtains' })],
  wind: preset('wind', 'right', 'left'),
  prestige: [c(null, 'p15', 'prstTrans', { prst: 'prestige' })],
  fracture: [c(null, 'p15', 'prstTrans', { prst: 'fracture' })],
  crush: [c(null, 'p15', 'prstTrans', { prst: 'crush' })],
  peelOff: preset('peelOff', 'left', 'right'),
  pageCurl: [
    ...preset('pageCurlDouble', 'doubleLeft', 'doubleRight'),
    ...preset('pageCurlSingle', 'singleLeft', 'singleRight'),
  ],
  airplane: preset('airplane', 'right', 'left'),
  origami: preset('origami', 'right', 'left'),
  dissolve: [c(null, 'p', 'dissolve')],
  checkerboard: [
    c('fromLeft', 'p', 'checker', { dir: 'horz' }),
    c('fromTop', 'p', 'checker', { dir: 'vert' }),
  ],
  blinds: [
    c('vertical', 'p', 'blinds', { dir: 'vert' }),
    c('horizontal', 'p', 'blinds', { dir: 'horz' }),
  ],
  clock: [
    c('clockwise', 'p', 'wheel', { spokes: '1' }),
    c('counterclockwise', 'p14', 'wheelReverse', { spokes: '1' }),
    c('wedge', 'p', 'wedge'),
  ],
  ripple: [
    c('center', 'p14', 'ripple', { dir: 'center' }),
    c('fromBottomLeft', 'p14', 'ripple', { dir: 'ru' }),
    c('fromBottomRight', 'p14', 'ripple', { dir: 'lu' }),
    c('fromTopRight', 'p14', 'ripple', { dir: 'ld' }),
    c('fromTopLeft', 'p14', 'ripple', { dir: 'rd' }),
  ],
  honeycomb: [c(null, 'p14', 'honeycomb')],
  glitter: (['hexagon', 'diamond'] as const).flatMap((pattern) =>
    (
      [
        ['FromLeft', 'l'],
        ['FromTop', 'u'],
        ['FromRight', 'r'],
        ['FromBottom', 'd'],
      ] as const
    ).map(([side, dir]) =>
      c(`${pattern}s${side}` as SlideTransitionVariant, 'p14', 'glitter', { pattern, dir }),
    ),
  ),
  vortex: sides(['fromLeft', 'fromTop', 'fromRight', 'fromBottom'], 'p14', 'vortex'),
  shred: [
    c('stripsIn', 'p14', 'shred', { pattern: 'strip', dir: 'in' }),
    c('stripsOut', 'p14', 'shred', { pattern: 'strip', dir: 'out' }),
    c('particlesIn', 'p14', 'shred', { pattern: 'rectangle', dir: 'in' }),
    c('particlesOut', 'p14', 'shred', { pattern: 'rectangle', dir: 'out' }),
  ],
  switch: [c('right', 'p14', 'switch', { dir: 'r' }), c('left', 'p14', 'switch', { dir: 'l' })],
  flip: [c('right', 'p14', 'flip', { dir: 'r' }), c('left', 'p14', 'flip', { dir: 'l' })],
  gallery: sides(['fromRight', 'fromLeft'], 'p14', 'gallery'),
  cube: sides(SIDES_CUBE, 'p14', 'prism'),
  doors: [
    c('vertical', 'p14', 'doors', { dir: 'vert' }),
    c('horizontal', 'p14', 'doors', { dir: 'horz' }),
  ],
  box: sides(SIDES_CUBE, 'p14', 'prism', { isInverted: '1' }),
  comb: [
    c('horizontal', 'p', 'comb', { dir: 'horz' }),
    c('vertical', 'p', 'comb', { dir: 'vert' }),
  ],
  zoom: [c('in', 'p14', 'warp', { dir: 'in' }), c('out', 'p14', 'warp', { dir: 'out' })],
  random: [c(null, 'p', 'random')],
  pan: sides(SIDES_PUSH, 'p14', 'pan'),
  ferrisWheel: sides(['fromRight', 'fromLeft'], 'p14', 'ferris'),
  conveyor: sides(['fromRight', 'fromLeft'], 'p14', 'conveyor'),
  rotate: sides(SIDES_CUBE, 'p14', 'prism', { isContent: '1' }),
  window: [
    c('vertical', 'p14', 'window', { dir: 'vert' }),
    c('horizontal', 'p14', 'window', { dir: 'horz' }),
  ],
  orbit: sides(SIDES_CUBE, 'p14', 'prism', { isContent: '1', isInverted: '1' }),
  flyThrough: [
    c('in', 'p14', 'flythrough', { dir: 'in' }),
    c('out', 'p14', 'flythrough', { dir: 'out' }),
    c('inWithBounce', 'p14', 'flythrough', { dir: 'in', hasBounce: '1' }),
    c('outWithBounce', 'p14', 'flythrough', { dir: 'out', hasBounce: '1' }),
  ],
}

type Played = keyof typeof CHOICES

/** Morph's Effect Options, as its option attribute names them: Objects, Words, Characters */
export const MORPH_OPTIONS: readonly SlideTransitionVariant[] = ['byObject', 'byWord', 'byChar']

/** Effect Options of a transition, in PowerPoint's menu order; empty when it has none. */
export function transitionVariantsOf(kind: SlideTransitionKind): readonly SlideTransitionVariant[] {
  if (kind === 'morph') return MORPH_OPTIONS
  const list = (CHOICES as Record<string, Choice[] | undefined>)[kind] ?? []
  return list.flatMap((ch) => (ch.variant ? [ch.variant] : []))
}

/** The choice a kind is applied with when none is named: the first of its Effect Options. */
export function defaultTransitionVariant(kind: SlideTransitionKind): SlideTransitionVariant | null {
  return transitionVariantsOf(kind)[0] ?? null
}

/** Kind names of earlier versions that are now one choice of a PowerPoint transition. */
const LEGACY_KINDS: Record<string, [SlideTransitionKind, SlideTransitionVariant]> = {
  circle: ['shape', 'circle'],
}

export function resolveTransitionKind(
  name: string,
  variant?: string,
): { kind: SlideTransitionKind; variant?: SlideTransitionVariant } | null {
  const legacy = LEGACY_KINDS[name]
  if (legacy) return { kind: legacy[0], variant: legacy[1] }
  if (!(TRANSITION_KINDS as readonly string[]).includes(name)) return null
  const kind = name as SlideTransitionKind
  const known = transitionVariantsOf(kind).find((v) => v === variant)
  return known ? { kind, variant: known } : { kind }
}

// the direction of these was always written out, default or not
const EXPLICIT = new Set(['push', 'wipe', 'cover', 'pull', 'split'])

/** The effect element of a kind (and choice) and the namespace it needs. */
export function transitionElement(
  kind: Played,
  variant?: SlideTransitionVariant | null,
): { ns: Ns; xml: string } {
  const list = CHOICES[kind]
  const ch = list.find((x) => x.variant === variant) ?? list[0]!
  const defaults = DEFAULTS[ch.el] ?? {}
  const attrs = Object.entries(ch.attrs)
    .filter(([k, v]) => EXPLICIT.has(ch.el) || defaults[k] !== v)
    .map(([k, v]) => ` ${k}="${v}"`)
    .join('')
  return { ns: ch.ns, xml: `<${ch.ns}:${ch.el}${attrs}/>` }
}

const BY_ELEMENT = new Map<string, Array<{ kind: Played; choice: Choice }>>()
for (const kind of Object.keys(CHOICES) as Played[]) {
  for (const choice of CHOICES[kind]) {
    const list = BY_ELEMENT.get(choice.el) ?? []
    list.push({ kind, choice })
    BY_ELEMENT.set(choice.el, list)
  }
}

const bool = (v: string) => (v === 'true' ? '1' : v === 'false' ? '0' : v)

/**
 * The kind and choice an effect element stands for. A known element in a form the
 * gallery does not offer (three spokes, a mirrored preset) keeps its kind with no choice.
 */
export function readTransitionElement(
  localName: string,
  attrs: Attrs,
): { kind: SlideTransitionKind; variant: SlideTransitionVariant | null } | null {
  if (localName === 'morph') {
    const option = attrs.option as SlideTransitionVariant | undefined
    return {
      kind: 'morph',
      variant: option && MORPH_OPTIONS.includes(option) ? option : 'byObject',
    }
  }
  const candidates = BY_ELEMENT.get(localName)
  if (!candidates) return null
  const actual: Attrs = { ...DEFAULTS[localName] }
  for (const [k, v] of Object.entries(attrs)) actual[k] = bool(v)
  const fits = (want: Attrs, keys: string[]) => keys.every((k) => (want[k] ?? '') === actual[k])
  const all = Object.keys(actual)
  const exact = candidates.find(({ choice }) =>
    fits({ ...DEFAULTS[localName], ...choice.attrs }, all),
  )
  if (exact) return { kind: exact.kind, variant: exact.choice.variant }
  // what tells kinds sharing an element apart; the rest only picks the choice
  const identity = all.filter((k) => k === 'prst' || k === 'isContent' || k === 'isInverted')
  const loose = candidates.find(({ choice }) =>
    fits({ ...DEFAULTS[localName], ...choice.attrs }, identity),
  )
  return loose ? { kind: loose.kind, variant: null } : null
}

/**
 * How long PowerPoint plays each transition when first applied, in ms. The 2010 and
 * 2012 effects are written with it; the older ones leave it to the reader.
 */
/** What PowerPoint writes for a new Random transition */
export const TRANSITION_RANDOM_MS = 1500

/**
 * The kinds PowerPoint writes with a speed and no duration; the times in
 * TRANSITION_DEFAULT_MS for these are this app's own.
 */
export const TRANSITION_SPEED_ONLY: Partial<Record<SlideTransitionKind, 'med' | 'slow'>> = {
  push: 'slow',
  wipe: 'slow',
  randomBars: 'slow',
  pull: 'med',
  cover: 'slow',
  flash: 'slow',
  clock: 'slow',
  comb: 'slow',
}

export const TRANSITION_DEFAULT_MS: Record<
  Exclude<SlideTransitionKind, 'none' | 'random'>,
  number
> = {
  morph: 2000,
  fade: 700,
  push: 500,
  wipe: 600,
  split: 1500,
  reveal: 3400,
  cut: 100,
  randomBars: 500,
  shape: 800,
  pull: 500,
  cover: 500,
  flash: 500,
  fallOver: 2000,
  drape: 2000,
  curtains: 6000,
  wind: 2000,
  prestige: 2000,
  fracture: 2000,
  crush: 2000,
  peelOff: 1250,
  pageCurl: 1250,
  airplane: 1250,
  origami: 3250,
  dissolve: 1200,
  checkerboard: 2500,
  blinds: 1600,
  clock: 1000,
  ripple: 1400,
  honeycomb: 4400,
  glitter: 3900,
  vortex: 4000,
  shred: 3000,
  switch: 1250,
  flip: 1250,
  gallery: 1600,
  cube: 1200,
  doors: 1400,
  box: 1600,
  comb: 1000,
  zoom: 900,
  pan: 1300,
  ferrisWheel: 2000,
  conveyor: 1600,
  rotate: 2000,
  window: 1500,
  orbit: 1600,
  flyThrough: 800,
}
