import { useEffect, useState, type ReactNode } from 'react'
import { formatLength, parseLengthEmu } from '@genoffice/ui/measurement'

import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'

/**
 * Table Layout's Row / Column size field: the picked rows' (columns') size in the
 * app-wide unit; empty when they differ. Enter or leaving the field applies it.
 * PowerPoint shows these two with a glyph and no text; the name is for assistive use.
 */
export function TableSizeField({
  label,
  icon,
  px,
  viewScale,
  onCommit,
}: {
  label: string
  icon: ReactNode
  px: number | null
  viewScale: number
  onCommit: (px: number) => void
}) {
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const shown = px == null ? '' : formatLength((px / viewScale) * 15, unit, suffixes[unit])
  const [draft, setDraft] = useState(shown)
  useEffect(() => setDraft(shown), [shown])
  const commit = () => {
    if (draft === shown) return
    const emu = parseLengthEmu(draft, unit, suffixes)
    if (emu === null || emu <= 0) setDraft(shown)
    else onCommit((emu / 9525) * viewScale)
  }
  return (
    <label className="rb-row" data-tip={label}>
      <span className="rb-label" aria-hidden="true">
        {icon}
      </span>
      <input
        className="rb-input-sm"
        aria-label={label}
        value={draft}
        onChange={(e) => setDraft(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === 'Enter') e.currentTarget.blur()
          else if (e.key === 'Escape') setDraft(shown)
        }}
      />
    </label>
  )
}
