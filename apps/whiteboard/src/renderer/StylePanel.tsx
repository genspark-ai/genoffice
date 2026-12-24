import type { ReactNode } from 'react'
import type { Shape } from '../shared/board'
import { FL_STACK, Icon, type IconName } from './icons'
import { useI18n } from './i18n/locale'
import { styleOf, styleScope, type StylePatch, type StyleScope } from './style'

const SIZES = [10, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 64]
const WIDTHS = [0.5, 1, 2, 3, 4, 6, 8, 12]
const OPACITIES = [1, 0.8, 0.6, 0.4, 0.2]
const DASHES = { solid: '────', dash: '— — —', dot: '· · · · ·', dashDot: '— · — ·' }
const ENDS = { none: '──', end: '─→', both: '←→' }
const HEADS = { open: '→', triangle: '▶', oval: '●', diamond: '◆' }
/** The look of a line jump, drawn over a crossing, for its menus. */
export const JUMP_GLYPHS = { arc: '──⌒──', gap: '── ──', square: '──⊓──', sharp: '──∧──' }

/** The look of the selected objects; each control shows the first object that has that part. */
export function StylePanel({
  shapes,
  colors,
  apply,
}: {
  shapes: readonly Shape[]
  colors: readonly string[]
  apply(patch: StylePatch): void
}) {
  const { t } = useI18n()
  const open = shapes.filter((shape) => !shape.locked)
  const scopes = open.map(styleScope)
  const first = (part: keyof StyleScope) => {
    const at = scopes.findIndex((scope) => scope[part])
    return at < 0 ? undefined : styleOf(open[at]!)
  }
  const text = first('text')
  const size = first('size')
  const side = first('align')
  const outline = first('outline')
  const width = first('width')
  const dash = first('dash')
  const fill = first('fill')
  const arrow = first('arrow')

  const toggle = (icon: IconName, label: string, pressed: boolean, patch: StylePatch) => (
    <button
      className="icon-button"
      type="button"
      key={icon}
      data-tip={label}
      aria-label={label}
      aria-pressed={pressed}
      onClick={() => apply(patch)}
    >
      <Icon name={icon} size={FL_STACK} />
    </button>
  )
  const chips = (
    label: string,
    now: string,
    pick: (color: string) => StylePatch,
    more?: ReactNode,
  ) => (
    <div className="style-row style-colors" role="group" aria-label={label}>
      <span>{label}</span>
      <span className="style-chips">
        {colors.map((color) => (
          <button
            className="color-chip"
            type="button"
            key={color}
            style={{ backgroundColor: color }}
            title={color}
            aria-label={`${label} ${color}`}
            aria-pressed={now.toLowerCase() === color}
            onClick={() => apply(pick(color))}
          />
        ))}
        {more}
      </span>
    </div>
  )
  const choice = <Value extends string | number>(
    label: string,
    now: Value | undefined,
    values: readonly Value[],
    show: (value: Value) => string,
    pick: (value: Value) => StylePatch,
    /** the options drawn as small pictures (styles.css `.wb-pic-<name>`); their text stays the accessible name */
    picture?: 'dash' | 'ends' | 'head' | 'jump',
  ) => (
    <label className="setting-row">
      {label}
      <SelectFrame picture={picture} value={now}>
        <select
          value={now === undefined ? '' : String(now)}
          onChange={(event) => {
            const value = values.find((item) => String(item) === event.target.value)
            if (value !== undefined) apply(pick(value))
          }}
        >
          {now === undefined ? (
            <option value="" />
          ) : (
            !values.includes(now) && <option value={String(now)}>{show(now)}</option>
          )}
          {values.map((value) => (
            <option key={value} value={String(value)}>
              {show(value)}
            </option>
          ))}
        </select>
      </SelectFrame>
    </label>
  )
  const keys = <Key extends string>(table: Record<Key, string>) => Object.keys(table) as Key[]
  const number = (value: number) => String(Math.round(value * 10) / 10)

  return (
    <>
      {size && choice(t('fontSize'), size.fontSize, SIZES, number, (fontSize) => ({ fontSize }))}
      {text && (
        <div className="style-row">
          <span className="style-buttons">
            {toggle('bold', t('bold'), text.bold, { bold: !text.bold })}
            {toggle('italic', t('italic'), text.italic, { italic: !text.italic })}
          </span>
          {side && (
            <span className="style-buttons" role="group" aria-label={t('alignHeading')}>
              {toggle('alignLeft', t('alignLeft'), side.align === 'left', { align: 'left' })}
              {toggle('alignCenter', t('alignCenter'), side.align === 'center', {
                align: 'center',
              })}
              {toggle('alignRight', t('alignRight'), side.align === 'right', { align: 'right' })}
            </span>
          )}
        </div>
      )}
      {text && chips(t('textColor'), text.textColor, (textColor) => ({ textColor }))}
      {outline &&
        chips(
          t('lineColor'),
          outline.stroke,
          (stroke) => ({ stroke }),
          <button
            className="color-chip color-none"
            type="button"
            title={t('lineNone')}
            aria-label={t('lineNone')}
            aria-pressed={outline.stroke === 'none'}
            onClick={() => apply({ stroke: 'none' })}
          />,
        )}
      {width &&
        choice(t('lineWidth'), width.strokeWidth, WIDTHS, number, (strokeWidth) => ({
          strokeWidth,
        }))}
      {dash &&
        choice(
          t('lineDash'),
          dash.dash,
          keys(DASHES),
          (value) => DASHES[value],
          (value) => ({ dash: value }),
          'dash',
        )}
      {arrow &&
        choice(
          t('arrowEnds'),
          arrow.ends,
          keys(ENDS),
          (value) => ENDS[value],
          (ends) => ({ ends }),
          'ends',
        )}
      {arrow &&
        arrow.ends !== 'none' &&
        choice(
          t('arrowHead'),
          arrow.head,
          keys(HEADS),
          (value) => HEADS[value],
          (head) => ({ head }),
          'head',
        )}
      {arrow &&
        choice(
          t('lineJumps'),
          arrow.jump,
          ['board', 'never', ...keys(JUMP_GLYPHS)] as const,
          (value) =>
            value === 'board'
              ? t('jumpFollowBoard')
              : value === 'never'
                ? t('jumpNever')
                : JUMP_GLYPHS[value],
          (jump) => ({ jump }),
          'jump',
        )}
      {fill && (
        <label className="setting-row">
          {t('noFill')}
          <input
            className="wb-check"
            type="checkbox"
            checked={fill.noFill}
            onChange={(event) => apply({ noFill: event.target.checked })}
          />
        </label>
      )}
      {fill &&
        !fill.noFill &&
        choice(
          t('fillOpacity'),
          fill.fillOpacity,
          OPACITIES,
          (value) => `${Math.round(value * 100)}%`,
          (fillOpacity) => ({ fillOpacity }),
        )}
    </>
  )
}

/**
 * The frame round a native select, styled as Docs' dropdown (styles.css). It stays a
 * native select, so keyboard, screen readers and form semantics are the platform's;
 * `picture` names the set of small pictures its options are drawn as, and `data-value`
 * lets the closed control show the current one.
 */
export function SelectFrame({
  picture,
  value,
  children,
}: {
  picture?: 'dash' | 'ends' | 'head' | 'jump'
  value?: string | number
  children: ReactNode
}) {
  return (
    <span
      className={`wb-select${picture ? ` wb-pic wb-pic-${picture}` : ''}`}
      data-value={value === undefined ? '' : String(value)}
    >
      {children}
    </span>
  )
}

/** Whether any of the objects has a look to set. */
export function styleable(shapes: readonly Shape[]): boolean {
  return shapes.some(
    (shape) => !shape.locked && Object.values(styleScope(shape)).some((part) => part),
  )
}
