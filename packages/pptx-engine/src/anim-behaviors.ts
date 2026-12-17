/**
 * The behaviours inside one animation effect (<p:set>, <p:anim>, <p:animEffect>,
 * <p:animScale>, <p:animRot>, <p:animMotion>, <p:animClr>), read into plain data and
 * evaluated at a moment of the effect. Every player (preview, show, Presenter View,
 * video export) draws from the frame computed here.
 */
import { animPresetOf, expandPresetBody, motionPathTokenRe, presetStepMs } from './anim-presets'

interface Timing {
  delay: number
  /** Infinity for dur="indefinite" */
  dur: number
  accel: number
  decel: number
  autoRev: boolean
  /** fill="remove": the behaviour lets go of its value when it ends */
  remove: boolean
  tmFilter: Array<[number, number]> | null
}

export type AnimColorTarget = 'fill' | 'stroke' | 'text'
/** A colour as the file names it: a theme slot or sRGB hex. */
export type AnimColorRef = { scheme: string } | { rgb: string }

/** `shear` is xshear: the tangent of the slant, the top edge leaning left for a positive value */
type AnimAttr = 'x' | 'y' | 'w' | 'h' | 'rot' | 'shear'

export type AnimBehavior = Timing &
  (
    | { type: 'visibility'; visible: boolean }
    | { type: 'opacity'; value: number }
    | {
        type: 'anim'
        attr: AnimAttr
        frames: Array<{ tm: number; val: string; fmla?: string }>
        /** additive="base": the move is of the content under a reveal filter, which stays where it is */
        base: boolean
      }
    /** the text's own font style, set for as long as the behaviour holds */
    | { type: 'textStyle'; style: AnimTextStyle }
    | {
        type: 'textStyleSteps'
        key: 'bold' | 'italic' | 'underline'
        steps: Array<{ tm: number; on: boolean }>
      }
    /** style.fontSize: the text grows to this many times its size */
    | { type: 'fontSize'; to: number }
    /** by="…": the attribute moves by this much on top of where it is */
    | { type: 'animBy'; attr: AnimAttr; by: string }
    /** calcmode="discrete": the value jumps from step to step */
    | { type: 'visibilitySteps'; steps: Array<{ tm: number; visible: boolean }> }
    | {
        type: 'colorSteps'
        target: AnimColorTarget
        steps: Array<{ tm: number; color: AnimColorRef }>
      }
    | { type: 'filter'; out: boolean; filter: string }
    | {
        type: 'scale'
        from?: [number, number]
        to?: [number, number]
        by?: [number, number]
      }
    | { type: 'rot'; by: number }
    | { type: 'motion'; path: string }
    | { type: 'colorBy'; target: AnimColorTarget; hsl: [number, number, number] }
    | { type: 'colorTo'; target: AnimColorTarget; color: AnimColorRef }
  )

/** What an effect makes of the text's font while it plays. */
export interface AnimTextStyle {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  font?: string
}

export interface AnimEffectProgram {
  behaviors: AnimBehavior[]
  /** Length of the effect as written (ms) */
  durMs: number
  accel: number
  decel: number
  /**
   * The effect is played on each letter or word, `stepMs` after the one before. With no
   * wait they all start together, each on its own box.
   */
  build?: { unit: 'letter' | 'word'; stepMs: number; backwards: boolean }
}

const ANIM_ATTR: Record<string, AnimAttr> = {
  ppt_x: 'x',
  ppt_y: 'y',
  ppt_w: 'w',
  ppt_h: 'h',
  'style.rotation': 'rot',
  xshear: 'shear',
}
const COLOR_ATTR: Record<string, AnimColorTarget> = {
  fillcolor: 'fill',
  'stroke.color': 'stroke',
  'style.color': 'text',
}
/** Sets that only switch a solid fill or a line on: the colour behaviours beside them carry the change. */
const PASSIVE_SET = new Set(['fill.type', 'fill.on', 'stroke.on'])
/** A font style attribute and the value that turns it on. */
const TEXT_STYLE_ATTR: Record<string, { key: 'bold' | 'italic' | 'underline'; on: string }> = {
  'style.fontWeight': { key: 'bold', on: 'bold' },
  'style.fontStyle': { key: 'italic', on: 'italic' },
  'style.textDecorationUnderline': { key: 'underline', on: 'true' },
}
/** A stepped value lasts only as long as its behaviour unless that holds. */
const held = (inner: string): boolean => /<p:cTn\b[^>]*\bfill="hold"/.test(inner)
const FILTER_RE =
  /^(?:fade|dissolve|wedge|image|wipe\((?:up|down|left|right)\)|blinds\((?:horizontal|vertical)\)|checkerboard\((?:across|down)\)|randombar\((?:horizontal|vertical)\)|(?:circle|box|diamond|plus)\((?:in|out)\)|strips\((?:down|up)(?:Left|Right)\)|wheel\(\d\)|barn\((?:in|out)(?:Vertical|Horizontal)\))$/

const frac = (v: string | undefined): number => (v ? Number(v) / 100000 : 0)

function timingOf(inner: string): Timing | null {
  const m = /<p:cTn\b([^>]*?)\/?>(?:<p:stCondLst><p:cond delay="(\d+)"\/><\/p:stCondLst>)?/.exec(
    inner,
  )
  if (!m) return null
  const attrs = m[1]!
  if (/\b(?:repeatCount|repeatDur|spd)=/.test(attrs)) return null
  const dur = /\bdur="([^"]*)"/.exec(attrs)?.[1]
  const filter = /\btmFilter="([^"]*)"/.exec(attrs)?.[1]
  const tmFilter = filter
    ? filter
        .split(';')
        .map((pt) => pt.split(',').map(Number) as [number, number])
        .filter((pt) => pt.length === 2 && pt.every(Number.isFinite))
    : null
  return {
    delay: Number(m[2] ?? 0),
    dur: dur === undefined || dur === 'indefinite' ? Infinity : Number(dur),
    accel: frac(/\baccel="(\d+)"/.exec(attrs)?.[1]),
    decel: frac(/\bdecel="(\d+)"/.exec(attrs)?.[1]),
    autoRev: /\bautoRev="1"/.test(attrs),
    remove: /\bfill="remove"/.test(attrs),
    tmFilter: tmFilter && tmFilter.length > 1 ? tmFilter : null,
  }
}

function colorRefOf(xml: string): AnimColorRef | null {
  const scheme = /<a:schemeClr val="([^"]*)"\/>/.exec(xml)?.[1]
  if (scheme) return { scheme }
  const rgb = /<a:srgbClr val="([0-9A-Fa-f]{6})"\/>/.exec(xml)?.[1]
  return rgb ? { rgb } : null
}

const pair = (xml: string, tag: string): [number, number] | undefined => {
  const m = new RegExp(`<p:${tag} x="(-?\\d+)" y="(-?\\d+)"/>`).exec(xml)
  return m ? [Number(m[1]) / 100000, Number(m[2]) / 100000] : undefined
}

/**
 * The behaviours of an effect's <p:childTnLst> content; null when it holds anything the
 * player does not run (nested time nodes, text styles, repeats, unknown filters).
 */
export function parseAnimBehaviors(xml: string): AnimBehavior[] | null {
  if (/<p:(?:par|seq|excl|cmd|audio|video)\b/.test(xml)) return null
  const out: AnimBehavior[] = []
  const re =
    /<p:(set|animEffect|animScale|animRot|animMotion|animClr|anim)\b([^>]*)>([\s\S]*?)<\/p:\1>/g
  let last = 0
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (xml.slice(last, m.index).trim()) return null
    last = re.lastIndex
    const [, tag, attrs, inner] = m as unknown as [string, string, string, string]
    const t = timingOf(inner)
    if (!t) return null
    const names = [...inner.matchAll(/<p:attrName>([^<]*)<\/p:attrName>/g)].map((a) => a[1]!)
    const name = names[0] ?? ''
    if (tag === 'set') {
      const val = /<p:to><p:strVal val="([^"]*)"\/><\/p:to>/.exec(inner)?.[1]
      if (name === 'style.visibility' && val) {
        out.push({ ...t, type: 'visibility', visible: val !== 'hidden' })
      } else if (name === 'style.opacity' && val && Number.isFinite(Number(val))) {
        out.push({ ...t, type: 'opacity', value: Number(val) })
      } else if (COLOR_ATTR[name.toLowerCase()]) {
        const color = colorRefOf(inner)
        if (!color) return null
        // a set is there at once: Brush Color paints a letter, it does not blend it
        out.push({
          ...t,
          type: 'colorSteps',
          target: COLOR_ATTR[name.toLowerCase()]!,
          steps: [{ tm: 0, color }],
        })
      } else if (TEXT_STYLE_ATTR[name] && val) {
        const { key, on } = TEXT_STYLE_ATTR[name]!
        out.push({ ...t, type: 'textStyle', style: { [key]: val === on } })
      } else if (name === 'style.fontFamily' && val) {
        out.push({ ...t, type: 'textStyle', style: { font: val } })
      } else if (ANIM_ATTR[name] && val) {
        out.push({
          ...t,
          type: 'anim',
          attr: ANIM_ATTR[name]!,
          frames: [
            { tm: 0, val },
            { tm: 1, val },
          ],
          base: false,
        })
      } else if (!PASSIVE_SET.has(name)) return null
    } else if (tag === 'anim' && /calcmode="discrete"/.test(attrs)) {
      const tavs = [...inner.matchAll(/<p:tav tm="(\d+)"><p:val>([\s\S]*?)<\/p:val><\/p:tav>/g)]
      if (!tavs.length || tavs.length !== (inner.match(/<p:tav\b/g) ?? []).length) return null
      const timing = { ...t, remove: !held(inner) }
      if (name === 'style.visibility') {
        const steps = tavs.map((f) => ({
          tm: Number(f[1]) / 100000,
          visible: /<p:strVal val="visible"\/>/.test(f[2]!),
        }))
        out.push({ ...timing, type: 'visibilitySteps', steps })
      } else if (TEXT_STYLE_ATTR[name]) {
        const { key, on } = TEXT_STYLE_ATTR[name]!
        const steps = tavs.map((f) => ({
          tm: Number(f[1]) / 100000,
          on: new RegExp(`<p:strVal val="${on}"/>`).test(f[2]!),
        }))
        // a font style holds as the file says: Bold Flash ends on its last step
        out.push({ ...t, type: 'textStyleSteps', key, steps })
      } else if (COLOR_ATTR[name.toLowerCase()]) {
        const steps = tavs.map((f) => ({ tm: Number(f[1]) / 100000, color: colorRefOf(f[2]!) }))
        if (steps.some((st) => !st.color)) return null
        out.push({
          ...timing,
          type: 'colorSteps',
          target: COLOR_ATTR[name.toLowerCase()]!,
          steps: steps as Array<{ tm: number; color: AnimColorRef }>,
        })
      } else return null
    } else if (tag === 'anim' && names.length === 0) {
      // an empty attribute is Random Effect's placeholder: PowerPoint picks the effect when it plays
      if (!/<p:attrName\/>/.test(inner)) return null
    } else if (tag === 'anim' && name === 'style.fontSize') {
      const to = Number(/\bto="([^"]*)"/.exec(attrs)?.[1])
      if (!Number.isFinite(to) || to <= 0 || /\b(?:by|from)="/.test(attrs)) return null
      out.push({ ...t, type: 'fontSize', to })
    } else if (tag === 'anim' && /\b(?:by|from|to)="/.test(attrs)) {
      const attr = ANIM_ATTR[name]
      if (!attr || !/calcmode="lin"/.test(attrs) || /<p:tav\b/.test(inner)) return null
      const by = /\bby="([^"]*)"/.exec(attrs)?.[1]
      const from = /\bfrom="([^"]*)"/.exec(attrs)?.[1]
      const to = /\bto="([^"]*)"/.exec(attrs)?.[1]
      if (to) {
        // without a start the attribute moves from where the behaviours before have put it
        const start = from ?? (attr === 'rot' || attr === 'shear' ? '0' : `ppt_${attr}`)
        out.push({
          ...t,
          type: 'anim',
          attr,
          frames: [
            { tm: 0, val: start },
            { tm: 1, val: to },
          ],
          base: false,
        })
      } else if (by && !from) out.push({ ...t, type: 'animBy', attr, by })
      else return null
    } else if (tag === 'anim') {
      const attr = ANIM_ATTR[name]
      if (!attr || !/calcmode="lin"/.test(attrs)) return null
      const frames = [
        ...inner.matchAll(
          /<p:tav tm="(\d+)"(?: fmla="([^"]*)")?><p:val><p:(?:strVal|fltVal|intVal) val="([^"]*)"\/><\/p:val><\/p:tav>/g,
        ),
      ].map((f) => ({ tm: Number(f[1]) / 100000, val: f[3]!, ...(f[2] ? { fmla: f[2] } : {}) }))
      if (frames.length < 2 || frames.length !== (inner.match(/<p:tav\b/g) ?? []).length)
        return null
      const base = /<p:cBhvr\b[^>]*\badditive="base"/.test(inner) && (attr === 'x' || attr === 'y')
      out.push({ ...t, type: 'anim', attr, frames, base })
    } else if (tag === 'animEffect') {
      const filter = /\bfilter="([^"]*)"/.exec(attrs)?.[1] ?? ''
      if (!FILTER_RE.test(filter)) return null
      // the image filter repeats the opacity the set beside it already holds
      if (filter !== 'image')
        out.push({ ...t, type: 'filter', out: /\btransition="out"/.test(attrs), filter })
    } else if (tag === 'animScale') {
      const from = pair(inner, 'from')
      const to = pair(inner, 'to')
      const by = pair(inner, 'by')
      if (!to && !by) return null
      out.push({ ...t, type: 'scale', ...(from && { from }), ...(to && { to }), ...(by && { by }) })
    } else if (tag === 'animRot') {
      const by = /\bby="(-?\d+)"/.exec(attrs)?.[1]
      if (by === undefined || /\b(?:from|to)="/.test(attrs)) return null
      out.push({ ...t, type: 'rot', by: Number(by) / 60000 })
    } else if (tag === 'animMotion') {
      const path = /\bpath="([^"]*)"/.exec(attrs)?.[1]
      if (!path) return null
      out.push({ ...t, type: 'motion', path })
    } else {
      const target = COLOR_ATTR[name.toLowerCase()]
      if (!target) return null
      const hsl = /<p:by><p:hsl h="(-?\d+)" s="(-?\d+)" l="(-?\d+)"\/><\/p:by>/.exec(inner)
      const to = /<p:to>([\s\S]*?)<\/p:to>/.exec(inner)?.[1]
      const color = to ? colorRefOf(to) : null
      if (hsl) {
        out.push({
          ...t,
          type: 'colorBy',
          target,
          hsl: [Number(hsl[1]) / 60000, Number(hsl[2]) / 100000, Number(hsl[3]) / 100000],
        })
      } else if (color) out.push({ ...t, type: 'colorTo', target, color })
      else return null
    }
  }
  return xml.slice(last).trim() ? null : out
}

function programOf(headAttrs: string, body: string): AnimEffectProgram | null {
  // a repeat count plays the same program over (see parRepeat); the rest change what one pass is
  if (/\b(?:repeatDur|spd|autoRev)=/.test(headAttrs)) return null
  const behaviors = parseAnimBehaviors(body)
  if (!behaviors) return null
  const ends = behaviors
    .filter((b) => Number.isFinite(b.dur))
    .map((b) => b.delay + b.dur * (b.autoRev ? 2 : 1))
  return {
    behaviors,
    durMs: Math.max(0, ...ends),
    accel: frac(/\baccel="(\d+)"/.exec(headAttrs)?.[1]),
    decel: frac(/\bdecel="(\d+)"/.exec(headAttrs)?.[1]),
  }
}

const programCache = new Map<string, AnimEffectProgram | null>()

function cached(key: string, make: () => AnimEffectProgram | null): AnimEffectProgram | null {
  if (!programCache.has(key)) {
    if (programCache.size > 256) programCache.clear()
    programCache.set(key, make())
  }
  return programCache.get(key)!
}

/** What a PowerPoint preset kind plays; null for the effects animation.ts writes by hand. */
export function presetProgram(effect: string, variant?: string): AnimEffectProgram | null {
  const def = animPresetOf(effect, variant)
  if (!def) return null
  return cached(`kind:${effect}:${variant ?? ''}`, () => {
    const program = programOf(def.head, expandPresetBody(def.body, ''))
    if (!program || !def.iter || def.iter === 'none') return program
    const stepMs = presetStepMs(def, program.durMs)
    return stepMs > 0 || usesOwnBox(program.behaviors)
      ? { ...program, build: { unit: 'letter', stepMs, backwards: false } }
      : program
  })
}

/** What an effect <p:par> kept from a file plays; null when the player cannot run all of it. */
export function parProgram(par: string): AnimEffectProgram | null {
  return cached(par, () => {
    const head = /^<p:par>\s*<p:cTn\b([^>]*)>/.exec(par)
    const open = par.indexOf('<p:childTnLst>')
    const close = par.lastIndexOf('</p:childTnLst>')
    if (!head || open < 0 || close < open) return null
    const body = par
      .slice(open + '<p:childTnLst>'.length, close)
      .replace(/<p:tgtEl>[\s\S]*?<\/p:tgtEl>/g, '')
    const program = programOf(head[1]!, body)
    const build = program && buildOf(par.slice(0, open), program)
    return program && build ? { ...program, build } : program
  })
}

/** Timing > Repeat of an effect: a number of times, until the next click, or until the slide ends. */
export type AnimRepeat = number | 'untilNext' | 'forever'

/** How often an effect <p:par> kept from a file plays; null for once. */
export function parRepeat(par: string): AnimRepeat | null {
  const head = /^<p:par>\s*<p:cTn\b([^>]*)>/.exec(par)
  const count = head && /\brepeatCount="([^"]*)"/.exec(head[1]!)?.[1]
  if (!head || !count) return null
  if (count === 'indefinite') {
    const open = par.indexOf('<p:childTnLst>')
    const own = par.slice(head[0].length, open < 0 ? undefined : open)
    return /<p:endCondLst>[\s\S]*?\bevt="onNext"/.test(own) ? 'untilNext' : 'forever'
  }
  const times = Number(count) / 1000
  return Number.isFinite(times) && times > 1 ? times : null
}

const SIZED = /ppt_[wh]/

/** A move, size, turn or slant worked out from the target's own size or about its own centre. */
function usesOwnBox(behaviors: AnimBehavior[]): boolean {
  return behaviors.some((b) => {
    if (b.type === 'scale' || b.type === 'rot') return true
    const moved = b.type === 'anim' || b.type === 'animBy'
    if (!moved) return false
    if (b.attr !== 'x' && b.attr !== 'y') return true
    return b.type === 'animBy'
      ? SIZED.test(b.by)
      : b.frames.some((f) => SIZED.test(f.val) || SIZED.test(f.fmla ?? ''))
  })
}

function buildOf(beforeBody: string, program: AnimEffectProgram): AnimEffectProgram['build'] {
  const m = /<p:iterate\b([^>]*)>\s*<p:tm(Pct|Abs) val="(\d+)"\/>\s*<\/p:iterate>/.exec(beforeBody)
  const unit = { lt: 'letter', wd: 'word' }[/\btype="(\w+)"/.exec(m?.[1] ?? '')?.[1] ?? '']
  if (!m || !unit) return undefined
  const stepMs = m[2] === 'Pct' ? (Number(m[3]) / 100000) * program.durMs : Number(m[3])
  // pieces that start together look like the whole unless each plays on its own box
  if (!(stepMs > 0) && !(stepMs === 0 && usesOwnBox(program.behaviors))) return undefined
  return {
    unit: unit as 'letter' | 'word',
    stepMs,
    backwards: /\bbackwards="(?:1|true)"/.test(m[1]!),
  }
}

// ── Formulas ────────────────────────────────────────────────────────────

type Vars = Record<string, number>

const FUNCS: Record<string, (...a: number[]) => number> = {
  sin: Math.sin,
  cos: Math.cos,
  tan: Math.tan,
  abs: Math.abs,
  sqrt: Math.sqrt,
  min: Math.min,
  max: Math.max,
}

/** A PowerPoint animation formula: + - * / ^, brackets, sin/cos/…, pi, e, $ and (#)ppt_x … ppt_h. */
export function evalAnimFormula(src: string, vars: Vars): number {
  const tokens =
    src.match(/#?[A-Za-z_][\w.]*|\d*\.\d+(?:e-?\d+)?|\d+(?:e-?\d+)?|[-+*/^(),$]/g) ?? []
  let i = 0
  const peek = () => tokens[i]
  const primary = (): number => {
    const t = tokens[i++]
    if (t === undefined) return NaN
    if (t === '(') {
      const v = sum()
      i++
      return v
    }
    if (t === '-') return -power()
    if (t === '+') return power()
    if (t === '$') return vars.$ ?? 0
    if (/^[\d.]/.test(t)) return Number(t)
    if (t === 'pi') return Math.PI
    if (t === 'e') return Math.E
    const fn = FUNCS[t]
    if (fn && peek() === '(') {
      i++
      const args: number[] = []
      while (i < tokens.length && peek() !== ')') {
        args.push(sum())
        if (peek() === ',') i++
      }
      i++
      return fn(...args)
    }
    return vars[t] ?? NaN
  }
  const power = (): number => {
    const base = primary()
    if (peek() !== '^') return base
    i++
    return Math.pow(base, power())
  }
  const product = (): number => {
    let v = power()
    while (peek() === '*' || peek() === '/') {
      const op = tokens[i++]
      const r = power()
      v = op === '*' ? v * r : v / r
    }
    return v
  }
  function sum(): number {
    let v = product()
    while (peek() === '+' || peek() === '-') {
      const op = tokens[i++]
      const r = product()
      v = op === '+' ? v + r : v - r
    }
    return v
  }
  return sum()
}

// ── Evaluation ──────────────────────────────────────────────────────────

/** The target's own box: centre and size as fractions of the slide. */
export interface AnimBox {
  x: number
  y: number
  w: number
  h: number
}

export interface AnimColorChange {
  /** Hue turn (degrees) and saturation / lightness shifts (-1..1), already at this moment's share */
  hsl?: [number, number, number]
  to?: { color: AnimColorRef; t: number }
}

/** The target at one moment of an effect. */
export interface AnimFrame {
  /** Centre offset, fractions of the slide */
  dx: number
  dy: number
  /** Offset of the content inside its reveal filter (fractions of the slide) */
  innerDx: number
  innerDy: number
  scaleX: number
  scaleY: number
  rotationDeg: number
  /** Slant about the centre: a point `d` below it is moved `shearX * d` to the right */
  shearX: number
  opacity: number
  /** Set by a visibility behaviour that has started */
  visible?: boolean
  /** The text's font style and size while the effect holds them */
  text?: AnimTextStyle & { size?: number }
  /** Reveal filters in force: `t` is how far the filter has run (0..1), bringing the target in or taking it out */
  masks: Array<{ filter: string; t: number; out: boolean }>
  colors: Partial<Record<AnimColorTarget, AnimColorChange>>
}

/** PowerPoint's ease: speed ramps up over the first `accel` and down over the last `decel` of the time. */
function eased(u: number, accel: number, decel: number): number {
  if (accel + decel <= 0) return u
  const a = Math.min(accel, 1)
  const d = Math.min(decel, 1 - a)
  const v = 1 / (1 - a / 2 - d / 2)
  if (u < a) return (v * u * u) / (2 * a)
  if (u <= 1 - d) return v * (u - a / 2)
  return 1 - (v * (1 - u) * (1 - u)) / (2 * d)
}

function filtered(u: number, pts: Array<[number, number]> | null): number {
  if (!pts) return u
  for (let i = 1; i < pts.length; i++) {
    const [x0, y0] = pts[i - 1]!
    const [x1, y1] = pts[i]!
    if (u <= x1) return x1 > x0 ? y0 + ((y1 - y0) * (u - x0)) / (x1 - x0) : y1
  }
  return pts[pts.length - 1]![1]
}

/** Share of a behaviour done at `ms` of the effect; null before it starts or once it let go. */
function progressOf(b: Timing, ms: number): number | null {
  const local = ms - b.delay
  if (local < 0) return null
  let u: number
  if (!Number.isFinite(b.dur) || b.dur <= 0) u = 1
  else {
    const raw = local / b.dur
    if (b.autoRev) {
      if (raw >= 2 && b.remove) return null
      u = raw >= 2 ? 0 : raw > 1 ? 2 - raw : raw
    } else {
      if (raw >= 1 && b.remove) return null
      u = Math.min(1, raw)
    }
  }
  return filtered(eased(u, b.accel, b.decel), b.tmFilter)
}

/** Polyline of an animMotion path (M/L/C/Z, lower case relative), as offsets from its start. */
function motionPoints(path: string): Array<[number, number]> {
  const tokens = path.match(motionPathTokenRe('MLCZE')) ?? []
  const pts: Array<[number, number]> = []
  let i = 0
  let cmd = ''
  let cx = 0
  let cy = 0
  let sx = 0
  let sy = 0
  const num = () => Number(tokens[i++] ?? 0)
  while (i < tokens.length) {
    if (/^[A-Za-z]$/.test(tokens[i]!)) cmd = tokens[i++]!
    const rel = cmd === cmd.toLowerCase()
    const ox = rel ? cx : 0
    const oy = rel ? cy : 0
    const c = cmd.toUpperCase()
    if (c === 'M' || c === 'L') {
      cx = ox + num()
      cy = oy + num()
      if (c === 'M') {
        sx = cx
        sy = cy
        cmd = rel ? 'l' : 'L'
      }
      pts.push([cx, cy])
    } else if (c === 'C') {
      const p = [num(), num(), num(), num(), num(), num()].map((v, k) => v + (k % 2 ? oy : ox))
      for (let k = 1; k <= 16; k++) {
        const u = k / 16
        const v = 1 - u
        pts.push([
          v * v * v * cx + 3 * v * v * u * p[0]! + 3 * v * u * u * p[2]! + u * u * u * p[4]!,
          v * v * v * cy + 3 * v * v * u * p[1]! + 3 * v * u * u * p[3]! + u * u * u * p[5]!,
        ])
      }
      cx = p[4]!
      cy = p[5]!
    } else if (c === 'Z') {
      pts.push([sx, sy])
      cx = sx
      cy = sy
      cmd = ''
    } else if (c === 'E') break
    else i++
  }
  return pts.length ? pts : [[0, 0]]
}

function pointAlong(pts: Array<[number, number]>, q: number): [number, number] {
  let total = 0
  const lens = [0]
  for (let i = 1; i < pts.length; i++) {
    total += Math.hypot(pts[i]![0] - pts[i - 1]![0], pts[i]![1] - pts[i - 1]![1])
    lens.push(total)
  }
  if (total === 0) return pts[0]!
  const at = Math.min(1, Math.max(0, q)) * total
  let i = 1
  while (i < lens.length - 1 && lens[i]! < at) i++
  const seg = lens[i]! - lens[i - 1]!
  const u = seg > 0 ? (at - lens[i - 1]!) / seg : 0
  return [
    pts[i - 1]![0] + (pts[i]![0] - pts[i - 1]![0]) * u,
    pts[i - 1]![1] + (pts[i]![1] - pts[i - 1]![1]) * u,
  ]
}

const motionCache = new Map<string, Array<[number, number]>>()

const WIPE_TOWARD: Record<string, string> = { up: 'down', down: 'up', left: 'right', right: 'left' }

/**
 * A mask names the way its wipe travels. PowerPoint names the side a wipe starts from;
 * under content that slides in (Peek) the two are the same, the wipe standing still.
 */
const wipeToward = (filter: string): string =>
  filter.replace(/^wipe\((\w+)\)$/, (m, side: string) =>
    WIPE_TOWARD[side] ? `wipe(${WIPE_TOWARD[side]})` : m,
  )

/**
 * The target `ms` into the effect (on the effect's own clock, 0..durMs). Behaviours run
 * in file order on running values: a formula's `#ppt_x` is where the target sits on the
 * slide, a bare `ppt_x` where it was when the behaviour began (behaviours that begin
 * together read the same values).
 */
export function animFrameAt(program: AnimEffectProgram, ms: number, box: AnimBox): AnimFrame {
  const t =
    program.durMs > 0 && program.accel + program.decel > 0
      ? eased(Math.min(1, Math.max(0, ms / program.durMs)), program.accel, program.decel) *
        program.durMs
      : ms
  const cur = { x: box.x, y: box.y, w: box.w, h: box.h, rot: 0, shear: 0 }
  let sx = 1
  let sy = 1
  const frame: AnimFrame = {
    dx: 0,
    dy: 0,
    innerDx: 0,
    innerDy: 0,
    scaleX: 1,
    scaleY: 1,
    rotationDeg: 0,
    shearX: 0,
    opacity: 1,
    masks: [],
    colors: {},
  }
  const slid = program.behaviors.some((b) => b.type === 'anim' && b.base)
  let began = { ...cur }
  let beganAt = 0
  const varsFor = (b: Timing): Vars => {
    if (b.delay !== beganAt) {
      began = { ...cur }
      beganAt = b.delay
    }
    return varsOf(box, began)
  }
  for (const b of program.behaviors) {
    const u = progressOf(b, t)
    if (u === null) continue
    switch (b.type) {
      case 'visibility':
        frame.visible = b.visible
        break
      case 'opacity':
        frame.opacity *= b.value
        break
      case 'animBy': {
        const by = evalAnimFormula(b.by, varsFor(b))
        if (Number.isFinite(by)) cur[b.attr] += by * u
        break
      }
      case 'visibilitySteps':
        frame.visible = stepAt(b.steps, u).visible
        break
      case 'textStyle':
        frame.text = { ...frame.text, ...b.style }
        break
      case 'textStyleSteps':
        frame.text = { ...frame.text, [b.key]: stepAt(b.steps, u).on }
        break
      case 'fontSize':
        frame.text = { ...frame.text, size: (frame.text?.size ?? 1) * (1 + (b.to - 1) * u) }
        break
      case 'colorSteps':
        frame.colors[b.target] = { to: { color: stepAt(b.steps, u).color, t: 1 } }
        break
      case 'anim': {
        const vars = varsFor(b)
        let k = 1
        while (k < b.frames.length - 1 && b.frames[k]!.tm < u) k++
        const f0 = b.frames[k - 1]!
        const f1 = b.frames[k]!
        const share = f1.tm > f0.tm ? Math.min(1, Math.max(0, (u - f0.tm) / (f1.tm - f0.tm))) : 1
        const v0 = evalAnimFormula(f0.val, vars)
        const v1 = evalAnimFormula(f1.val, vars)
        const lin = v0 + (v1 - v0) * share
        const val = f0.fmla ? evalAnimFormula(f0.fmla, { ...vars, $: lin }) : lin
        if (!Number.isFinite(val)) break
        if (b.base && b.attr === 'x') frame.innerDx = val - box.x
        else if (b.base) frame.innerDy = val - box.y
        else cur[b.attr] = val
        break
      }
      case 'filter':
        if (b.filter === 'fade') frame.opacity *= b.out ? 1 - u : u
        else if (u < 1 || b.out)
          frame.masks.push({ filter: slid ? b.filter : wipeToward(b.filter), t: u, out: b.out })
        break
      case 'scale':
        if (b.by) {
          sx *= 1 + (b.by[0] - 1) * u
          sy *= 1 + (b.by[1] - 1) * u
        } else if (b.to) {
          const from = b.from ?? [sx, sy]
          sx = from[0] + (b.to[0] - from[0]) * u
          sy = from[1] + (b.to[1] - from[1]) * u
        }
        break
      case 'rot':
        cur.rot += b.by * u
        break
      case 'motion': {
        let pts = motionCache.get(b.path)
        if (!pts) {
          if (motionCache.size > 128) motionCache.clear()
          motionCache.set(b.path, (pts = motionPoints(b.path)))
        }
        const [px, py] = pointAlong(pts, u)
        // origin="layout": the path's 0,0 is where the target sits on the slide
        cur.x = box.x + px
        cur.y = box.y + py
        break
      }
      case 'colorBy':
        frame.colors[b.target] = { hsl: [b.hsl[0] * u, b.hsl[1] * u, b.hsl[2] * u] }
        break
      case 'colorTo':
        frame.colors[b.target] = { to: { color: b.color, t: u } }
        break
    }
  }
  frame.dx = cur.x - box.x
  frame.dy = cur.y - box.y
  frame.scaleX = (box.w > 0 ? cur.w / box.w : 1) * sx
  frame.scaleY = (box.h > 0 ? cur.h / box.h : 1) * sy
  frame.rotationDeg = cur.rot
  frame.shearX = cur.shear
  return frame
}

const varsOf = (box: AnimBox, cur: { x: number; y: number; w: number; h: number }): Vars => ({
  '#ppt_x': box.x,
  '#ppt_y': box.y,
  '#ppt_w': box.w,
  '#ppt_h': box.h,
  ppt_x: cur.x,
  ppt_y: cur.y,
  ppt_w: cur.w,
  ppt_h: cur.h,
})

/** The step in force at share `u` of a stepped behaviour. */
function stepAt<T extends { tm: number }>(steps: T[], u: number): T {
  let k = 0
  while (k < steps.length - 1 && steps[k + 1]!.tm <= u) k++
  return steps[k]!
}

/** The slide's colour map as PowerPoint's default has it. */
const SCHEME_ALIAS: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }

/**
 * The theme colours an effect names, looked up in a colour scheme (dk1, lt1, accent1 … ->
 * RRGGBB) and keyed the way the effect names them; undefined when it names none.
 */
export function animSchemeColors(
  program: AnimEffectProgram,
  scheme: Record<string, string>,
): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const b of program.behaviors) {
    const colors =
      b.type === 'colorTo'
        ? [b.color]
        : b.type === 'colorSteps'
          ? b.steps.map((st) => st.color)
          : []
    for (const color of colors) {
      if (!('scheme' in color)) continue
      const rgb = scheme[SCHEME_ALIAS[color.scheme] ?? color.scheme]
      if (rgb) out[color.scheme] = rgb
    }
  }
  return Object.keys(out).length ? out : undefined
}
