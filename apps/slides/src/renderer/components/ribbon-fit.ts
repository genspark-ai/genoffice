/**
 * PowerPoint's way of keeping the ribbon inside a narrowing window: each tab
 * has its own list of steps, taken one at a time until the band fits, and
 * given back in reverse as the window widens. A step acts on one group:
 *
 * - `icons`: its small rows keep only their icons.
 * - `rows`: its tall buttons marked `data-fit-row` become small labelled rows,
 *   three to a column; the unmarked ones stay tall (Insert > Illustrations
 *   keeps Shapes and Icons, stacks 3D Models / SmartArt / Chart).
 * - `stack`: `rows` without the labels, a column of small icons.
 * - `fold`: the whole group becomes one button that drops it down.
 *
 * The first three are CSS behind the group's `data-rbfit` attribute, so they
 * can be tried and measured before the frame paints. A fold changes the
 * markup and needs a render; the fit loop stops there and resumes once the
 * folded group is on screen.
 */

export type FitKind = 'icons' | 'rows' | 'stack' | 'fold'

/** a bare group id folds that group; a pair names the step */
export type FitStep = string | readonly [group: string, kind: Exclude<FitKind, 'fold'>]

export const FIT_ATTR = 'data-rbfit'

export function stepGroup(step: FitStep): string {
  return typeof step === 'string' ? step : step[0]
}

export function stepKind(step: FitStep): FitKind {
  return typeof step === 'string' ? 'fold' : step[1]
}

/** the layout steps make no sense on the icon-only compact band */
export function stepsFor(steps: readonly FitStep[], compact: boolean): FitStep[] {
  return compact ? steps.filter((s) => stepKind(s) === 'fold') : [...steps]
}

/**
 * The `data-rbfit` value of every group the steps touch once the first
 * `level` of them are taken: the CSS steps, space separated, or null for a
 * group with none or a folded one (its drop-down shows the group whole).
 */
export function fitAttrs(steps: readonly FitStep[], level: number): Map<string, string | null> {
  const kinds = new Map<string, Set<FitKind>>()
  for (const step of steps) kinds.set(stepGroup(step), new Set())
  for (const step of steps.slice(0, level)) kinds.get(stepGroup(step))!.add(stepKind(step))
  const attrs = new Map<string, string | null>()
  for (const [group, set] of kinds) {
    if (set.has('fold') || set.size === 0) {
      attrs.set(group, null)
      continue
    }
    const value = new Set<string>()
    if (set.has('rows') || set.has('stack')) value.add('rows')
    if (set.has('icons') || set.has('stack')) value.add('icons')
    attrs.set(group, [...value].join(' '))
  }
  return attrs
}

/** groups folded once the first `level` steps are taken */
export function foldedGroups(steps: readonly FitStep[], level: number): string[] {
  return steps
    .slice(0, level)
    .filter((s) => stepKind(s) === 'fold')
    .map(stepGroup)
}

/** px the band must spare before a step is given back, so a borderline width cannot flip-flop */
export const UNFOLD_SLACK = 8

/**
 * The level the band should be at. `measure(level)` lays the CSS steps of
 * that level out (folds stay as rendered) and returns the width the groups
 * take. `need` remembers, per level, the width the band took one level
 * down; a step is given back only once the band has that much room again.
 * Taking steps stops after a fold (it needs a render first). Giving back a
 * CSS step is checked on the spot; giving back a fold is checked after its
 * render, when an overflow takes it again.
 */
export function nextFitLevel(o: {
  steps: readonly FitStep[]
  level: number
  room: number
  measure: (level: number) => number
  need: Map<number, number>
}): number {
  const { steps, room, measure, need } = o
  let level = Math.min(o.level, steps.length)
  let moved = false
  while (level < steps.length) {
    const used = measure(level)
    if (used <= room) break
    need.set(level + 1, used)
    level += 1
    moved = true
    if (stepKind(steps[level - 1]!) === 'fold') return level
  }
  if (moved) return level
  while (level > 0) {
    const width = need.get(level)
    if (width === undefined || width > room - UNFOLD_SLACK) break
    if (stepKind(steps[level - 1]!) === 'fold') return level - 1
    if (measure(level - 1) > room) break
    level -= 1
  }
  return level
}
