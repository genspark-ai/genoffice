import { Dropdown } from '@genoffice/ui'
import type { ReactNode } from 'react'
import { ARROW_HEADS, type LineEnd, type Shape } from '../shared/board'
import { FL_STACK, Icon, type IconName } from './icons'
import { colorName } from './color-names'
import { useI18n } from './i18n/locale'
import { linePicture, type LinePictures } from './line-pictures'
import { fontOf } from './ShapeView'
import { styleOf, styleScope, type StylePatch, type StyleScope } from './style'
import { fontChoices, useSystemFonts } from './system-fonts'

const SIZES = [10, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 64]
const WIDTHS = [0.5, 1, 2, 3, 4, 6, 8, 12]
const OPACITIES = [1, 0.8, 0.6, 0.4, 0.2]
const DASHES = { solid: '────', dash: '— — —', dot: '· · · · ·', dashDot: '— · — ·' }
// what an end of a line shows, as its option says it where the pictures are not drawn
const LINE_ENDS: Record<LineEnd, string> = {
  none: '──',
  open: '→',
  triangle: '▶',
  oval: '●',
  diamond: '◆',
  hollowTriangle: '▷',
  hollowDiamond: '◇',
  hollowOval: '○',
  bar: '┤',
  cross: '✕',
  one: '┼',
  onlyOne: '╫',
  many: '⋲',
  zeroOrOne: '○┼',
  oneOrMany: '┼⋲',
  zeroOrMany: '○⋲',
}
const LINE_END_ORDER: readonly LineEnd[] = ['none', 'open', ...ARROW_HEADS]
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
  const { t, lang } = useI18n()
  const system = useSystemFonts()
  const open = shapes.filter((shape) => !shape.locked)
  const scopes = open.map(styleScope)
  const first = (part: keyof StyleScope) => {
    const at = scopes.findIndex((scope) => scope[part])
    return at < 0 ? undefined : styleOf(open[at]!)
  }
  const text = first('text')
  const size = first('size')
  const side = first('align')
  const stand = first('valign')
  const outline = first('outline')
  const width = first('width')
  const dash = first('dash')
  const fill = first('fill')
  const arrow = first('arrow')
  const avoid = first('avoid')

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
            title={colorName(t, color)}
            aria-label={`${label} ${colorName(t, color)}`}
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
    /** the options drawn as small pictures; their text stays the accessible name */
    picture?: LinePictures,
  ) => (
    <label className="setting-row">
      {label}
      <Dropdown
        typeToPick
        ariaLabel={label}
        value={now === undefined ? '' : String(now)}
        options={[...(now === undefined || values.includes(now) ? [] : [now]), ...values].map(
          (value) => ({
            value: String(value),
            label: show(value),
            render: picture && linePicture(picture, String(value)),
          }),
        )}
        onPick={(picked) => {
          const value = values.find((item) => String(item) === picked)
          if (value !== undefined) apply(pick(value))
        }}
      />
    </label>
  )
  const keys = <Key extends string>(table: Record<Key, string>) => Object.keys(table) as Key[]
  const number = (value: number) => String(Math.round(value * 10) / 10)

  return (
    <>
      {text && (
        <label className="setting-row">
          {t('fontFamily')}
          <Dropdown
            ariaLabel={t('fontFamily')}
            searchPlaceholder={t('fontSearch')}
            value={text.font}
            options={[
              { value: '', label: t('fontDefault') },
              ...fontChoices(lang, system, text.font).map((font) => ({
                value: font,
                label: font,
                render: <span style={{ fontFamily: fontOf(font) }}>{font}</span>,
              })),
            ]}
            onPick={(font) => apply({ font })}
          />
        </label>
      )}
      {size && choice(t('fontSize'), size.fontSize, SIZES, number, (fontSize) => ({ fontSize }))}
      {text && (
        <div className="style-row">
          <span className="style-buttons">
            {toggle('bold', t('bold'), text.bold, { bold: !text.bold })}
            {toggle('italic', t('italic'), text.italic, { italic: !text.italic })}
            {toggle('underline', t('underline'), text.underline, { underline: !text.underline })}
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
      {stand && (
        <div className="style-row">
          <span className="style-buttons" role="group" aria-label={t('textVertical')}>
            {toggle('objAlignTop', t('textTop'), stand.valign === 'top', { valign: 'top' })}
            {toggle('objAlignMiddle', t('textMiddle'), stand.valign === 'middle', {
              valign: 'middle',
            })}
            {toggle('objAlignBottom', t('textBottom'), stand.valign === 'bottom', {
              valign: 'bottom',
            })}
          </span>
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
          t('lineStart'),
          arrow.startHead,
          LINE_END_ORDER,
          (value) => LINE_ENDS[value],
          (startHead) => ({ startHead }),
          'start',
        )}
      {arrow &&
        choice(
          t('lineEnd'),
          arrow.endHead,
          LINE_END_ORDER,
          (value) => LINE_ENDS[value],
          (endHead) => ({ endHead }),
          'end',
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
      {avoid && (
        <label className="setting-row">
          {t('avoidObjects')}
          <input
            type="checkbox"
            checked={avoid.avoid}
            onChange={(event) => apply({ avoid: event.target.checked })}
          />
        </label>
      )}
      {fill && (
        <label className="setting-row">
          {t('noFill')}
          <input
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

/** The text size and Bold, on the selection bar itself; nothing for objects without text. */
export function QuickText({
  shapes,
  apply,
}: {
  shapes: readonly Shape[]
  apply(patch: StylePatch): void
}) {
  const { t } = useI18n()
  const open = shapes.filter((shape) => !shape.locked)
  const text = open.find((shape) => styleScope(shape).text)
  const sized = open.find((shape) => styleScope(shape).size)
  if (!text) return null
  const size = sized && Math.round(styleOf(sized).fontSize * 10) / 10
  const { bold } = styleOf(text)
  return (
    <>
      <span className="divider" />
      {size !== undefined && (
        <Dropdown
          className="quick-size"
          ariaLabel={t('fontSize')}
          tip={t('fontSize')}
          value={String(size)}
          options={[...(SIZES.includes(size) ? [] : [size]), ...SIZES].map((value) => ({
            value: String(value),
            label: String(value),
          }))}
          onPick={(picked) => apply({ fontSize: Number(picked) })}
        />
      )}
      <button
        className="icon-button"
        type="button"
        data-tip={t('bold')}
        aria-label={t('bold')}
        aria-pressed={bold}
        onClick={() => apply({ bold: !bold })}
      >
        <Icon name="bold" size={FL_STACK} />
      </button>
    </>
  )
}

/** Whether any of the objects has a look to set. */
export function styleable(shapes: readonly Shape[]): boolean {
  return shapes.some(
    (shape) => !shape.locked && Object.values(styleScope(shape)).some((part) => part),
  )
}
