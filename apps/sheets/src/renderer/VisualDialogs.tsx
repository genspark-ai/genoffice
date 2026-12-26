/**
 * Picture/shape right-click dialogs: Edit Alt Text, Size and Properties,
 * Hyperlink. Each hands a ShapeEditChanges back to the app.
 */
import { useState } from 'react'

import { dialogTitle, fieldLabel, NumberSpin } from '@genoffice/ui'
import {
  DECIMALS,
  UNIT_SUFFIX,
  emuToTwips,
  toUnit,
  twipsPerUnit,
  twipsToEmu,
  type MeasurementUnit,
} from '@genoffice/ui/measurement'
import { useMeasurementUnit } from '@genoffice/ui/use-measurement-unit'

import type { WorkbookVisualObject } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'
import type { VisualDialogKind } from './visual-arrange-actions'
import { EMU_PER_PIXEL, type ShapeEditChanges } from './WorkbookVisuals'

// Size fields speak the app-wide measurement unit (Settings ▸ General)
const pxToLength = (px: number, unit: MeasurementUnit): number =>
  toUnit(emuToTwips(px * EMU_PER_PIXEL), unit)
const lengthToPx = (value: number, unit: MeasurementUnit): number =>
  twipsToEmu(value * twipsPerUnit(unit)) / EMU_PER_PIXEL
const format = (value: number, decimals = 2): string =>
  (Math.round(value * 10 ** decimals) / 10 ** decimals).toString()

/// Size and Properties commits size/rotation and placement in one apply so
/// they land as a single undo step.
export interface SizeDialogResult {
  size?: { width: number; height: number; rotation: number }
  editAs?: NonNullable<WorkbookVisualObject['editAs']>
}

export interface VisualDialogProps {
  readonly kind: VisualDialogKind
  readonly visual: WorkbookVisualObject
  /// Unzoomed frame in sheet pixels (the true, unrotated frame).
  readonly frame: { readonly width: number; readonly height: number } | null
  readonly onApply: (changes: ShapeEditChanges | SizeDialogResult) => void
  readonly onClose: () => void
}

export function VisualDialog(props: VisualDialogProps): React.JSX.Element {
  if (props.kind === 'alt-text') return <AltTextDialog {...props} />
  if (props.kind === 'hyperlink') return <HyperlinkDialog {...props} />
  return <SizePropertiesDialog {...props} />
}

function Frame({
  title,
  onClose,
  onApply,
  applyDisabled = false,
  secondary,
  children,
}: {
  readonly title: string
  readonly onClose: () => void
  readonly onApply: () => void
  readonly applyDisabled?: boolean
  /// a button at the start of the footer
  readonly secondary?: React.ReactNode
  readonly children: React.ReactNode
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        {...modal}
        className="modal dlg visual-dialog"
        role="dialog"
        aria-label={title}
        onKeyDown={(event) => {
          modal.onKeyDown(event)
          if (
            event.key === 'Enter' &&
            !(event.target instanceof HTMLButtonElement) &&
            !(event.target instanceof HTMLTextAreaElement)
          ) {
            event.preventDefault()
            onApply()
          }
        }}
      >
        <h2>{dialogTitle(title)}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">{children}</div>
        </div>
        <div className="modal-actions">
          {secondary && (
            <>
              {secondary}
              <span className="dlg-actions-gap" />
            </>
          )}
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={applyDisabled} onClick={onApply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function AltTextDialog({ visual, onApply, onClose }: VisualDialogProps): React.JSX.Element {
  const { t } = useI18n()
  const [text, setText] = useState(visual.altText ?? '')
  const apply = (): void => {
    if (text.trim() !== (visual.altText ?? '')) onApply({ altText: text.trim() })
    onClose()
  }
  return (
    <Frame title={t('dlgAltTextTitle')} onClose={onClose} onApply={apply}>
      <p className="dlg-note">{t('dlgAltTextHint')}</p>
      <textarea
        className="dlg-input"
        autoFocus
        rows={4}
        aria-label={t('dlgAltTextTitle')}
        value={text}
        onChange={(event) => setText(event.target.value)}
      />
    </Frame>
  )
}

function HyperlinkDialog({ visual, onApply, onClose }: VisualDialogProps): React.JSX.Element {
  const { t } = useI18n()
  const [address, setAddress] = useState(visual.hyperlink ?? '')
  const apply = (): void => {
    const next = address.trim()
    if (next !== (visual.hyperlink ?? '')) onApply({ hyperlink: next })
    onClose()
  }
  return (
    <Frame
      title={t('dlgHyperlinkTitle')}
      onClose={onClose}
      onApply={apply}
      secondary={
        visual.hyperlink && (
          <button
            type="button"
            onClick={() => {
              onApply({ hyperlink: '' })
              onClose()
            }}
          >
            {t('dlgHyperlinkRemove')}
          </button>
        )
      }
    >
      <div className="dlg-grid dlg-one">
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('dlgHyperlinkAddress'))}</span>
          <input
            type="url"
            autoFocus
            value={address}
            placeholder="https://"
            onChange={(event) => setAddress(event.target.value)}
          />
        </label>
      </div>
    </Frame>
  )
}

function SizePropertiesDialog({
  visual,
  frame,
  onApply,
  onClose,
}: VisualDialogProps): React.JSX.Element {
  const { t } = useI18n()
  const canResize = frame !== null && visual.kind !== 'chart'
  // the unit the dialog opened in; a change in Settings while it is open would reinterpret typed numbers
  const openedUnit = useMeasurementUnit()
  const [unit] = useState(openedUnit)
  const [width, setWidth] = useState(format(pxToLength(frame?.width ?? 0, unit), DECIMALS[unit]))
  const [height, setHeight] = useState(format(pxToLength(frame?.height ?? 0, unit), DECIMALS[unit]))
  const [lockAspect, setLockAspect] = useState(visual.kind === 'image')
  const [rotation, setRotation] = useState(format(visual.rotation ?? 0))
  // Session objects save as two-cell anchors; file objects without editAs
  // are one-cell/absolute anchors, which carry no placement mode.
  const initialEditAs = visual.editAs ?? (visual.id.startsWith('added-') ? 'twoCell' : undefined)
  const [editAs, setEditAs] = useState(initialEditAs)
  const [error, setError] = useState<FieldFailure<'height' | 'width' | 'rotation'> | null>(null)
  const { slot, invalid } = useErrorSlot(error)
  const ratio = frame && frame.height > 0 ? frame.width / frame.height : 1
  const stepAttr = String(10 ** -DECIMALS[unit])

  const onWidth = (value: string): void => {
    setWidth(value)
    setError(null)
    const n = Number(value)
    if (lockAspect && Number.isFinite(n) && n > 0) setHeight(format(n / ratio, DECIMALS[unit]))
  }
  const onHeight = (value: string): void => {
    setHeight(value)
    setError(null)
    const n = Number(value)
    if (lockAspect && Number.isFinite(n) && n > 0) setWidth(format(n * ratio, DECIMALS[unit]))
  }

  const apply = (): void => {
    const nextWidth = lengthToPx(Number(width), unit)
    const nextHeight = lengthToPx(Number(height), unit)
    const nextRotation = Number(rotation)
    const isLength = (px: number): boolean => Number.isFinite(px) && px >= 1
    const field =
      canResize && !isLength(nextHeight)
        ? 'height'
        : canResize && !isLength(nextWidth)
          ? 'width'
          : Number.isFinite(nextRotation)
            ? null
            : 'rotation'
    if (field !== null) {
      const digits = 10 ** DECIMALS[unit]
      const min = Math.ceil(pxToLength(1, unit) * digits) / digits
      setError({
        field,
        text: field === 'rotation' ? t('dlgSizeNumber') : t('dlgSizeMin', { min }),
      })
      return
    }
    const result: SizeDialogResult = {}
    if (editAs !== undefined && editAs !== initialEditAs) result.editAs = editAs
    if (canResize && frame) {
      const sizeChanged =
        Math.abs(nextWidth - frame.width) > 0.5 || Math.abs(nextHeight - frame.height) > 0.5
      if (sizeChanged || nextRotation !== (visual.rotation ?? 0)) {
        result.size = { width: nextWidth, height: nextHeight, rotation: nextRotation }
      }
    }
    if (result.size || result.editAs) onApply(result)
    onClose()
  }

  const placement = (value: NonNullable<WorkbookVisualObject['editAs']>, label: string) => (
    <label className="dlg-check">
      <input
        type="radio"
        name="visual-edit-as"
        checked={editAs === value}
        onChange={() => setEditAs(value)}
      />
      {label}
    </label>
  )

  return (
    <Frame
      title={t('dlgSizeTitle')}
      onClose={onClose}
      onApply={apply}
      applyDisabled={error !== null}
    >
      {canResize && (
        <section className="dlg-group">
          <h3>{t('dlgSizeSection')}</h3>
          <div className="dlg-grid dlg-one">
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('dlgSizeHeight'))}</span>
              <NumberSpin unit={UNIT_SUFFIX[unit]}>
                <input
                  type="number"
                  step={stepAttr}
                  min={stepAttr}
                  autoFocus
                  value={height}
                  {...invalid('height')}
                  onChange={(event) => onHeight(event.target.value)}
                />
              </NumberSpin>
            </label>
            {slot('height')}
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('dlgSizeWidth'))}</span>
              <NumberSpin unit={UNIT_SUFFIX[unit]}>
                <input
                  type="number"
                  step={stepAttr}
                  min={stepAttr}
                  value={width}
                  {...invalid('width')}
                  onChange={(event) => onWidth(event.target.value)}
                />
              </NumberSpin>
            </label>
            {slot('width')}
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('dlgSizeRotation'))}</span>
              <NumberSpin unit="°">
                <input
                  type="number"
                  step="1"
                  value={rotation}
                  {...invalid('rotation')}
                  onChange={(event) => {
                    setRotation(event.target.value)
                    setError(null)
                  }}
                />
              </NumberSpin>
            </label>
            {slot('rotation')}
            <label className="dlg-check dlg-beside">
              <input
                type="checkbox"
                checked={lockAspect}
                onChange={(event) => setLockAspect(event.target.checked)}
              />
              {t('dlgSizeLockAspect')}
            </label>
            {slot('end')}
          </div>
        </section>
      )}
      {editAs !== undefined && (
        <section className="dlg-group">
          <h3>{t('dlgSizeProperties')}</h3>
          <div className="dlg-check-list" role="radiogroup" aria-label={t('dlgSizeProperties')}>
            {placement('twoCell', t('dlgSizeMoveAndSize'))}
            {placement('oneCell', t('dlgSizeMoveOnly'))}
            {placement('absolute', t('dlgSizeFixed'))}
          </div>
        </section>
      )}
    </Frame>
  )
}
