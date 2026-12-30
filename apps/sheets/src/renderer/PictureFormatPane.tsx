/**
 * The Format Picture pane, with what Sheets can change of a picture: size
 * and rotation, how it follows the cells, and its alt text. Double-clicking a
 * picture opens it. Values are taken on Enter and on leaving the field.
 */
import { useEffect, useRef, useState, type ReactNode } from 'react'

import { SpinField, stepOnGrid } from '@genoffice/ui'
import {
  DECIMALS,
  UNIT_STEP,
  UNIT_SUFFIX,
  emuToTwips,
  formatLength,
  parseLengthEmu,
  toUnit,
  twipsPerUnit,
  twipsToEmu,
} from '@genoffice/ui/measurement'
import { useMeasurementUnit } from '@genoffice/ui/use-measurement-unit'

import type { WorkbookVisualObject } from '../shared/desktop-api'
import { FormatPaneFrame, FormatPaneSection } from './format-pane-parts'
import { useI18n } from './i18n/locale'
import type { SizeDialogResult } from './VisualDialogs'
import { EMU_PER_PIXEL, type ShapeEditChanges } from './WorkbookVisuals'

type EditAs = NonNullable<WorkbookVisualObject['editAs']>
type SectionId = 'size' | 'properties' | 'alt'

export interface PictureFormatPaneProps {
  readonly visual: WorkbookVisualObject
  /// Unzoomed frame in sheet pixels (the true, unrotated frame).
  readonly frame: { readonly width: number; readonly height: number } | null
  /// The picture is not selected, or its drawing cannot be edited.
  readonly disabled: boolean
  readonly onSize: (result: SizeDialogResult) => void
  readonly onEdit: (changes: ShapeEditChanges) => void
  readonly onClose: () => void
}

function Field({
  label,
  display,
  parse,
  step,
  onCommit,
}: {
  readonly label: string
  readonly display: string
  readonly parse: (raw: string) => number | null
  readonly step: (from: number, direction: 1 | -1) => number
  readonly onCommit: (value: number) => void
}): React.JSX.Element {
  const ref = useRef<HTMLInputElement>(null)
  useEffect(() => {
    if (ref.current) ref.current.value = display
  }, [display])
  return (
    <label className="pfp-row">
      <span>{label}</span>
      <SpinField
        onStep={(direction) => {
          const from = parse(ref.current?.value ?? '') ?? parse(display)
          if (from !== null) onCommit(step(from, direction))
        }}
      >
        <input
          ref={ref}
          type="text"
          inputMode="decimal"
          defaultValue={display}
          aria-label={label}
          onKeyDown={(event) => {
            if (event.key === 'Enter') event.currentTarget.blur()
            if (event.key === 'Escape') {
              event.currentTarget.value = display
              event.currentTarget.blur()
            }
          }}
          onBlur={(event) => {
            const raw = event.currentTarget.value.trim()
            if (raw === display) return
            const value = parse(raw)
            event.currentTarget.value = display
            if (value !== null) onCommit(value)
          }}
        />
      </SpinField>
    </label>
  )
}

export function PictureFormatPane({
  visual,
  frame,
  disabled,
  onSize,
  onEdit,
  onClose,
}: PictureFormatPaneProps): React.JSX.Element {
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const [lockAspect, setLockAspect] = useState(true)
  const rotation = visual.rotation ?? 0
  // file pictures without editAs are one-cell/absolute anchors, which carry no placement mode
  const editAs = visual.editAs ?? (visual.id.startsWith('added-') ? 'twoCell' : undefined)

  const section = (id: SectionId, title: string, body: ReactNode): React.JSX.Element => (
    <FormatPaneSection id={`picture:${id}`} title={title} disabled={disabled}>
      {body}
    </FormatPaneSection>
  )

  const lengthField = (label: string, side: 'width' | 'height'): ReactNode => {
    if (!frame) return null
    const other = side === 'width' ? 'height' : 'width'
    return (
      <Field
        label={label}
        display={formatLength(emuToTwips(frame[side] * EMU_PER_PIXEL), unit, UNIT_SUFFIX[unit])}
        parse={(raw) => {
          const emu = parseLengthEmu(raw, unit, UNIT_SUFFIX)
          return emu !== null && emu >= EMU_PER_PIXEL ? emu / EMU_PER_PIXEL : null
        }}
        step={(from, direction) => {
          const shown = Number(
            toUnit(emuToTwips(from * EMU_PER_PIXEL), unit).toFixed(DECIMALS[unit]),
          )
          const next = stepOnGrid(shown, direction, {
            step: UNIT_STEP[unit],
            min: UNIT_STEP[unit],
            max: Number.MAX_SAFE_INTEGER,
          })
          return twipsToEmu(next * twipsPerUnit(unit)) / EMU_PER_PIXEL
        }}
        onCommit={(value) => {
          const scale = lockAspect && frame[side] > 0 ? value / frame[side] : 1
          const size = { width: frame.width, height: frame.height, rotation }
          onSize({ size: { ...size, [side]: value, [other]: Math.max(1, frame[other] * scale) } })
        }}
      />
    )
  }

  const placement = (value: EditAs, label: string): React.JSX.Element => (
    <label className="pfp-check">
      <input
        type="radio"
        name="picture-edit-as"
        checked={editAs === value}
        onChange={() => onSize({ editAs: value })}
      />
      {label}
    </label>
  )

  return (
    <FormatPaneFrame
      className="picture-format-pane"
      title={t('appTabPictureFormat')}
      onClose={onClose}
    >
      {frame &&
        section(
          'size',
          t('dlgSizeSection'),
          <>
            {lengthField(t('dlgSizeHeight'), 'height')}
            {lengthField(t('dlgSizeWidth'), 'width')}
            <Field
              label={t('dlgSizeRotation')}
              display={`${Math.round(rotation * 100) / 100}°`}
              parse={(raw) => {
                const typed = raw.replace('°', '').replace(',', '.').trim()
                return typed && Number.isFinite(Number(typed)) ? Number(typed) : null
              }}
              step={(from, direction) => from + direction}
              onCommit={(value) =>
                onSize({ size: { width: frame.width, height: frame.height, rotation: value } })
              }
            />
            <label className="pfp-check">
              <input
                type="checkbox"
                checked={lockAspect}
                onChange={(event) => setLockAspect(event.target.checked)}
              />
              {t('dlgSizeLockAspect')}
            </label>
          </>,
        )}
      {editAs !== undefined &&
        section(
          'properties',
          t('dlgSizeProperties'),
          <>
            {placement('twoCell', t('dlgSizeMoveAndSize'))}
            {placement('oneCell', t('dlgSizeMoveOnly'))}
            {placement('absolute', t('dlgSizeFixed'))}
          </>,
        )}
      {section(
        'alt',
        t('dlgAltTextTitle'),
        <>
          <p className="pfp-note">{t('dlgAltTextHint')}</p>
          <textarea
            key={visual.altText ?? ''}
            rows={4}
            aria-label={t('dlgAltTextTitle')}
            defaultValue={visual.altText ?? ''}
            onBlur={(event) => {
              const next = event.currentTarget.value.trim()
              if (next !== (visual.altText ?? '')) onEdit({ altText: next })
            }}
          />
        </>,
      )}
    </FormatPaneFrame>
  )
}
