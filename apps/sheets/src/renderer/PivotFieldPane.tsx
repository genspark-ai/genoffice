import { useEffect, useRef, useState } from 'react'

import { Dropdown, NumberSpin } from '@genoffice/ui'
import type {
  PivotAggregation,
  PivotShowDataAs,
} from '@genoffice/xlsx-gateway/domain/pivot-value-modes'

import { useI18n, type StringKey, type TFunc } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import {
  PIVOT_AREAS,
  areaLength,
  isFieldUsed,
  moveChip,
  removeChip,
  setFieldGrouping,
  setFieldLabelFilter,
  setPageItem,
  showAsUsesBaseField,
  showAsUsesBaseItem,
  toggleField,
  updateValueSpec,
  type PivotArea,
  type PivotChipRef,
  type PivotDragSource,
  type PivotField,
  type PivotGroupingOption,
  type PivotLabelFilterOption,
  type PivotLayoutModel,
  type PivotValueFilterOption,
  type PivotValueSpec,
} from './pivot-field-model'
import { PanelGlyph } from './panel-glyphs'

/// Excel's PivotTable Fields task pane: the field list on top, the four drop
/// areas below. Chips drag between and within areas (pointer events) and
/// carry a ▾ menu with the move/remove/settings commands.

const AREA_LABELS: Record<PivotArea, StringKey> = {
  filters: 'dlgPivotAreaFilters',
  columns: 'dlgPivotAreaColumns',
  rows: 'dlgPivotAreaRows',
  values: 'dlgPivotAreaValues',
}

const MOVE_TO_LABELS: Record<PivotArea, StringKey> = {
  filters: 'dlgPivotMoveToFilters',
  columns: 'dlgPivotMoveToColumns',
  rows: 'dlgPivotMoveToRows',
  values: 'dlgPivotMoveToValues',
}

/// Every Excel "Summarize Values By" entry; the engine covers the first seven.
const AGG_OPTIONS: readonly { value: string; labelKey: StringKey; supported: boolean }[] = [
  { value: 'sum', labelKey: 'dlgPivotAggSum', supported: true },
  { value: 'count', labelKey: 'dlgPivotAggCount', supported: true },
  { value: 'average', labelKey: 'dlgPivotAggAverage', supported: true },
  { value: 'max', labelKey: 'dlgPivotAggMax', supported: true },
  { value: 'min', labelKey: 'dlgPivotAggMin', supported: true },
  { value: 'product', labelKey: 'dlgPivotAggProduct', supported: true },
  { value: 'countNums', labelKey: 'dlgPivotAggCountNums', supported: true },
  { value: 'stdDev', labelKey: 'dlgPivotAggStdDev', supported: true },
  { value: 'stdDevp', labelKey: 'dlgPivotAggStdDevp', supported: true },
  { value: 'var', labelKey: 'dlgPivotAggVar', supported: true },
  { value: 'varp', labelKey: 'dlgPivotAggVarp', supported: true },
]

/// Every Excel "Show Values As" entry; '' = No Calculation. All fifteen modes
/// are baked by the pivot engine (percent spellings map to OOXML on save).
const SHOW_AS_OPTIONS: readonly { value: string; labelKey: StringKey; supported: boolean }[] = [
  { value: '', labelKey: 'dlgPivotShowAsNormal', supported: true },
  { value: 'percentOfTotal', labelKey: 'dlgPivotShowAsPctTotal', supported: true },
  { value: 'percentOfCol', labelKey: 'dlgPivotShowAsPctCol', supported: true },
  { value: 'percentOfRow', labelKey: 'dlgPivotShowAsPctRow', supported: true },
  { value: 'percentOf', labelKey: 'dlgPivotShowAsPctOf', supported: true },
  { value: 'percentOfParentRow', labelKey: 'dlgPivotShowAsPctParentRow', supported: true },
  { value: 'percentOfParentCol', labelKey: 'dlgPivotShowAsPctParentCol', supported: true },
  { value: 'percentOfParent', labelKey: 'dlgPivotShowAsPctParent', supported: true },
  { value: 'difference', labelKey: 'dlgPivotShowAsDifference', supported: true },
  { value: 'percentDiff', labelKey: 'dlgPivotShowAsPctDifference', supported: true },
  { value: 'runTotal', labelKey: 'dlgPivotShowAsRunningTotal', supported: true },
  {
    value: 'percentOfRunningTotal',
    labelKey: 'dlgPivotShowAsPctRunningTotal',
    supported: true,
  },
  { value: 'rankAscending', labelKey: 'dlgPivotShowAsRankAsc', supported: true },
  { value: 'rankDescending', labelKey: 'dlgPivotShowAsRankDesc', supported: true },
  { value: 'index', labelKey: 'dlgPivotShowAsIndex', supported: true },
]

/// Dropdown value for "(All)"; a NUL prefix cannot collide with a source label
/// (blank members are the empty string).
const ALL_ITEMS = '\u0000all'

function fieldLabel(t: TFunc, fields: readonly PivotField[], fieldIndex: number): string {
  return fields[fieldIndex]?.label ?? t('appFieldN', { n: fieldIndex + 1 })
}

function valueCaption(t: TFunc, fields: readonly PivotField[], value: PivotValueSpec): string {
  if (value.name?.trim()) return value.name
  if (value.formula !== undefined) return value.calcName?.trim() || t('dlgPivotCalcNamePlaceholder')
  const agg = AGG_OPTIONS.find((option) => option.value === value.agg)
  return t('dlgPivotValueCaption', {
    agg: agg ? t(agg.labelKey) : value.agg,
    field: fieldLabel(t, fields, value.fieldIndex),
  })
}

function chipLabel(
  t: TFunc,
  fields: readonly PivotField[],
  model: PivotLayoutModel,
  ref: PivotChipRef,
): string {
  switch (ref.area) {
    case 'filters':
      return fieldLabel(t, fields, model.filters[ref.index]?.fieldIndex ?? -1)
    case 'columns':
      return fieldLabel(t, fields, model.columns[ref.index] ?? -1)
    case 'rows':
      return fieldLabel(t, fields, model.rows[ref.index] ?? -1)
    case 'values': {
      const value = model.values[ref.index]
      return value ? valueCaption(t, fields, value) : ''
    }
  }
}

interface DragState {
  readonly source: PivotDragSource
  readonly label: string
  readonly startX: number
  readonly startY: number
  readonly x: number
  readonly y: number
  readonly active: boolean
  readonly over: { area: PivotArea; index: number } | null
}

interface MenuState {
  readonly ref: PivotChipRef
  readonly x: number
  readonly y: number
}

type SettingsTarget = PivotChipRef

export function PivotFieldPane({
  fields,
  model,
  onModelChange,
  deferred,
  onDeferredChange,
  dirty,
  error,
  onUpdate,
  onClose,
  onGetFieldMembers,
}: {
  readonly fields: readonly PivotField[]
  readonly model: PivotLayoutModel
  readonly onModelChange: (next: PivotLayoutModel) => void
  readonly deferred: boolean
  readonly onDeferredChange: (deferred: boolean) => void
  /// Deferred changes not yet applied.
  readonly dirty: boolean
  readonly error: string | null
  readonly onUpdate: () => void
  readonly onClose: () => void
  readonly onGetFieldMembers: (fieldIndex: number) => string[]
}): React.JSX.Element {
  const { t } = useI18n()
  const paneRef = useRef<HTMLDivElement>(null)
  const [drag, setDrag] = useState<DragState | null>(null)
  const [menu, setMenu] = useState<MenuState | null>(null)
  const [settings, setSettings] = useState<SettingsTarget | null>(null)
  const dragRef = useRef(drag)
  dragRef.current = drag
  const dragging = drag !== null

  const beginDrag = (event: React.PointerEvent, source: PivotDragSource, label: string): void => {
    if (event.button !== 0) return
    setMenu(null)
    setDrag({
      source,
      label,
      startX: event.clientX,
      startY: event.clientY,
      x: event.clientX,
      y: event.clientY,
      active: false,
      over: null,
    })
  }

  useEffect(() => {
    if (!dragging) return
    const dropTarget = (x: number, y: number): { area: PivotArea; index: number } | null => {
      const element = document.elementFromPoint(x, y)
      const areaElement = element?.closest<HTMLElement>('[data-pivot-area]')
      const area = areaElement?.dataset['pivotArea'] as PivotArea | undefined
      if (!areaElement || !area || !PIVOT_AREAS.includes(area)) return null
      const chips = [...areaElement.querySelectorAll<HTMLElement>('[data-chip-index]')]
      for (const chip of chips) {
        const rect = chip.getBoundingClientRect()
        if (y < rect.top + rect.height / 2)
          return { area, index: Number(chip.dataset['chipIndex']) }
      }
      return { area, index: chips.length }
    }
    const onMove = (event: PointerEvent): void => {
      const current = dragRef.current
      if (!current) return
      const active =
        current.active ||
        Math.abs(event.clientX - current.startX) > 4 ||
        Math.abs(event.clientY - current.startY) > 4
      setDrag({
        ...current,
        x: event.clientX,
        y: event.clientY,
        active,
        over: active ? dropTarget(event.clientX, event.clientY) : null,
      })
    }
    const onUp = (): void => {
      const current = dragRef.current
      setDrag(null)
      if (!current?.active || !current.over) return
      onModelChange(moveChip(model, fields, current.source, current.over))
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
    window.addEventListener('pointercancel', onUp)
    return () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      window.removeEventListener('pointercancel', onUp)
    }
  }, [dragging, model, fields, onModelChange])

  useEffect(() => {
    if (!menu) return
    const close = (event: Event): void => {
      if ((event.target as HTMLElement | null)?.closest('.pivot-chip-menu')) return
      setMenu(null)
    }
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setMenu(null)
    }
    document.addEventListener('pointerdown', close, true)
    document.addEventListener('keydown', onKey)
    return () => {
      document.removeEventListener('pointerdown', close, true)
      document.removeEventListener('keydown', onKey)
    }
  }, [menu])

  const runMenu = (ref: PivotChipRef, action: () => void): void => {
    setMenu(null)
    action()
  }

  const menuItems = (
    ref: PivotChipRef,
  ): { label: string; disabled?: boolean; onPick: () => void }[] => {
    const length = areaLength(model, ref.area)
    const move = (index: number) => () =>
      onModelChange(moveChip(model, fields, ref, { area: ref.area, index }))
    const fieldIndex =
      ref.area === 'values'
        ? (model.values[ref.index]?.fieldIndex ?? -1)
        : ref.area === 'filters'
          ? (model.filters[ref.index]?.fieldIndex ?? -1)
          : ref.area === 'rows'
            ? (model.rows[ref.index] ?? -1)
            : (model.columns[ref.index] ?? -1)
    const items: { label: string; disabled?: boolean; onPick: () => void }[] = [
      { label: t('dlgPivotMoveUp'), disabled: ref.index === 0, onPick: move(ref.index - 1) },
      {
        label: t('dlgPivotMoveDown'),
        disabled: ref.index >= length - 1,
        onPick: move(ref.index + 2),
      },
      { label: t('dlgPivotMoveToBeginning'), disabled: ref.index === 0, onPick: move(0) },
      {
        label: t('dlgPivotMoveToEnd'),
        disabled: ref.index >= length - 1,
        onPick: move(length),
      },
    ]
    for (const area of PIVOT_AREAS) {
      if (area === ref.area) continue
      // Calculated fields only ever live in Values.
      if (fieldIndex < 0 && area !== 'values') continue
      items.push({
        label: t(MOVE_TO_LABELS[area]),
        onPick: () =>
          onModelChange(moveChip(model, fields, ref, { area, index: areaLength(model, area) })),
      })
    }
    items.push({
      label: t('dlgPivotRemoveField'),
      onPick: () => onModelChange(removeChip(model, ref)),
    })
    items.push({
      label: ref.area === 'values' ? t('dlgPivotValueFieldSettings') : t('dlgPivotFieldSettings'),
      onPick: () => setSettings(ref),
    })
    return items
  }

  const renderChip = (ref: PivotChipRef): React.JSX.Element => {
    const label = chipLabel(t, fields, model, ref)
    const isDragSource =
      drag?.active === true &&
      drag.source.area === ref.area &&
      (drag.source as PivotChipRef).index === ref.index
    const page = ref.area === 'filters' ? model.filters[ref.index] : undefined
    return (
      <div
        key={`${ref.area}-${ref.index}`}
        className={`pivot-chip${isDragSource ? ' is-dragging' : ''}`}
        data-chip-index={ref.index}
        onPointerDown={(event) => {
          if ((event.target as HTMLElement).closest('button')) return
          beginDrag(event, ref, label)
        }}
      >
        <span className="pivot-chip-label" title={label}>
          {label}
          {page !== undefined && (
            <small>{page.item === null ? t('dlgPivotAllItems') : page.item}</small>
          )}
        </span>
        <button
          type="button"
          aria-label={t('dlgPivotFieldMenu', { name: label })}
          aria-haspopup="menu"
          onClick={(event) => {
            const rect = event.currentTarget.getBoundingClientRect()
            setMenu({ ref, x: rect.right, y: rect.bottom })
          }}
        >
          ▾
        </button>
      </div>
    )
  }
  const renderArea = (area: PivotArea): React.JSX.Element => {
    const length = areaLength(model, area)
    const isOver = drag?.active === true && drag.over?.area === area
    const chips: React.JSX.Element[] = []
    for (let index = 0; index < length; index += 1) {
      if (isOver && drag.over?.index === index) {
        chips.push(<div key={`marker-${index}`} className="pivot-drop-marker" />)
      }
      chips.push(renderChip({ area, index }))
    }
    if (isOver && drag.over?.index === length) {
      chips.push(<div key="marker-end" className="pivot-drop-marker" />)
    }
    return (
      <section
        key={area}
        className={`pivot-area${isOver ? ' is-drop-target' : ''}`}
        data-pivot-area={area}
      >
        <strong>{t(AREA_LABELS[area])}</strong>
        <div className="pivot-area-chips">{chips}</div>
      </section>
    )
  }
  return (
    <div className="pivot-fields-pane" ref={paneRef} role="complementary">
      <header>
        <span>{t('dlgPivotPaneTitle')}</span>
        <button type="button" data-tip={t('appClose')} aria-label={t('appClose')} onClick={onClose}>
          <PanelGlyph name="close" />
        </button>
      </header>
      <div className="pivot-field-list gs-controls">
        <strong>{t('dlgPivotPaneFieldList')}</strong>
        <ul>
          {fields.map((field, fieldIndex) => (
            <li
              key={fieldIndex}
              onPointerDown={(event) => {
                if ((event.target as HTMLElement).tagName === 'INPUT') return
                beginDrag(event, { area: 'list', fieldIndex }, field.label)
              }}
            >
              <label>
                <input
                  type="checkbox"
                  checked={isFieldUsed(model, fieldIndex)}
                  onChange={() => onModelChange(toggleField(model, fields, fieldIndex))}
                />
                <span title={field.label}>{field.label}</span>
              </label>
            </li>
          ))}
        </ul>
      </div>
      <div className="pivot-areas">
        <strong>{t('dlgPivotPaneDragHint')}</strong>
        <div className="pivot-area-grid">{PIVOT_AREAS.map(renderArea)}</div>
      </div>
      {error && (
        <p className="dialog-error" role="alert">
          {error}
        </p>
      )}
      <footer className="gs-controls">
        <label>
          <input
            type="checkbox"
            checked={deferred}
            onChange={(event) => onDeferredChange(event.target.checked)}
          />
          {t('dlgPivotDeferUpdate')}
        </label>
        <button type="button" className="gs-btn primary" disabled={!dirty} onClick={onUpdate}>
          {t('dlgPivotUpdate')}
        </button>
      </footer>
      {drag?.active && (
        <div className="pivot-drag-ghost" style={{ left: drag.x + 8, top: drag.y + 8 }}>
          {drag.label}
        </div>
      )}
      {menu && (
        <div className="pivot-chip-menu" role="menu" style={{ left: menu.x, top: menu.y }}>
          {menuItems(menu.ref).map((item, index) => (
            <button
              key={index}
              type="button"
              role="menuitem"
              disabled={item.disabled}
              onClick={() => runMenu(menu.ref, item.onPick)}
            >
              {item.label}
            </button>
          ))}
        </div>
      )}
      {settings &&
        (settings.area === 'values' ? (
          <ValueFieldSettingsDialog
            fields={fields}
            model={model}
            value={model.values[settings.index]!}
            onGetFieldMembers={onGetFieldMembers}
            onApply={(patch) => onModelChange(updateValueSpec(model, settings.index, patch))}
            onClose={() => setSettings(null)}
          />
        ) : (
          <FieldSettingsDialog
            fields={fields}
            model={model}
            target={settings}
            members={
              settings.area === 'filters'
                ? onGetFieldMembers(model.filters[settings.index]?.fieldIndex ?? -1)
                : []
            }
            onModelChange={onModelChange}
            onClose={() => setSettings(null)}
          />
        ))}
    </div>
  )
}

type ValueTab = 'summarize' | 'showAs' | 'filter'

function ValueFieldSettingsDialog({
  fields,
  model,
  value,
  onGetFieldMembers,
  onApply,
  onClose,
}: {
  readonly fields: readonly PivotField[]
  readonly model: PivotLayoutModel
  readonly value: PivotValueSpec
  readonly onGetFieldMembers: (fieldIndex: number) => string[]
  readonly onApply: (patch: Partial<PivotValueSpec>) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [draft, setDraft] = useState<PivotValueSpec>(value)
  const modal = useModalDialog(onClose)
  const [tab, setTab] = useState<ValueTab>(value.formula === undefined ? 'summarize' : 'showAs')
  const isCalc = draft.formula !== undefined
  const sourceName = isCalc ? (draft.calcName ?? '') : fieldLabel(t, fields, draft.fieldIndex)
  // Base-field modes: the picker lists the current row/column fields (Excel's
  // base field must sit on an axis); the base-item picker lists the chosen
  // field's members.
  const baseFieldCandidates = [...model.rows, ...model.columns]
  const usesBaseField = showAsUsesBaseField(draft.showDataAs)
  const usesBaseItem = showAsUsesBaseItem(draft.showDataAs)
  const baseFieldIndex = usesBaseField
    ? ((baseFieldCandidates.includes(draft.baseFieldIndex ?? -1)
        ? draft.baseFieldIndex
        : baseFieldCandidates[0]) ?? -1)
    : -1
  const baseMembers = usesBaseItem && baseFieldIndex >= 0 ? onGetFieldMembers(baseFieldIndex) : []
  const baseItem = usesBaseItem
    ? ((baseMembers.includes(draft.baseItem ?? '\u0000') ? draft.baseItem : baseMembers[0]) ?? '')
    : undefined
  const option = (
    key: string,
    label: string,
    active: boolean,
    onPick: () => void,
    disabled = false,
  ): React.JSX.Element => (
    <button
      key={key}
      type="button"
      role="option"
      aria-selected={active}
      className={active ? 'active' : undefined}
      disabled={disabled}
      onClick={onPick}
    >
      {label}
    </button>
  )
  const tabs = [
    ...(isCalc ? [] : [{ id: 'summarize' as const, label: t('dlgPivotSummarizeBy') }]),
    { id: 'showAs' as const, label: t('dlgPivotShowAs') },
    { id: 'filter' as const, label: t('dlgPivotFilterTab') },
  ]
  const panels: Record<ValueTab, React.JSX.Element> = {
    summarize: (
      <div className="dlg-list" role="listbox" aria-label={t('dlgPivotSummarizeBy')}>
        {AGG_OPTIONS.map(({ value: agg, labelKey, supported }) =>
          option(
            agg,
            supported ? t(labelKey) : `${t(labelKey)} — ${t('dlgPivotNotSupportedYet')}`,
            draft.agg === agg,
            () => setDraft({ ...draft, agg: agg as PivotAggregation }),
            !supported,
          ),
        )}
      </div>
    ),
    showAs: (
      <>
        <div className="dlg-field">
          <Dropdown
            ariaLabel={t('dlgPivotShowAs')}
            value={draft.showDataAs ?? ''}
            options={SHOW_AS_OPTIONS.map((option) => ({
              value: option.value,
              label: option.supported
                ? t(option.labelKey)
                : `${t(option.labelKey)} — ${t('dlgPivotNotSupportedYet')}`,
              disabled: !option.supported,
            }))}
            onPick={(mode) =>
              setDraft({
                ...draft,
                showDataAs: mode === '' ? undefined : (mode as PivotShowDataAs),
                // A new mode re-anchors the pickers: keep the base field for
                // the modes that use one, drop it otherwise.
                baseFieldIndex: mode === '' ? undefined : draft.baseFieldIndex,
                baseItem: mode === '' ? undefined : draft.baseItem,
              })
            }
          />
        </div>
        {/* like Excel, both lists stand there and wake up for the calculations that use them */}
        <div className="pivot-base">
          <div className="dlg-above">
            <span className="dlg-label">{t('dlgPivotBaseField')}</span>
            <div className="dlg-list" role="listbox" aria-label={t('dlgPivotBaseField')}>
              {baseFieldCandidates.map((fieldIndex) =>
                option(
                  String(fieldIndex),
                  fieldLabel(t, fields, fieldIndex),
                  fieldIndex === baseFieldIndex,
                  () => setDraft({ ...draft, baseFieldIndex: fieldIndex, baseItem: undefined }),
                  !usesBaseField,
                ),
              )}
            </div>
          </div>
          <div className="dlg-above">
            <span className="dlg-label">{t('dlgPivotBaseItem')}</span>
            <div className="dlg-list" role="listbox" aria-label={t('dlgPivotBaseItem')}>
              {baseMembers.map((member) =>
                option(
                  `m${member}`,
                  member === '' ? t('appBlank') : member,
                  member === baseItem,
                  () => setDraft({ ...draft, baseItem: member }),
                ),
              )}
            </div>
          </div>
        </div>
      </>
    ),
    filter: (
      <ValueFilterFields
        filter={draft.filter}
        onChange={(filter) => setDraft({ ...draft, filter })}
      />
    ),
  }
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg pivot-settings-dlg value-settings-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgPivotValueFieldSettingsTitle', { name: sourceName })}
      >
        <h2>{t('dlgPivotValueFieldSettingsTitle', { name: sourceName })}</h2>
        <div className="pivot-field-head">
          {!isCalc && <p>{t('dlgPivotSourceName', { name: sourceName })}</p>}
          <div className="dlg-grid dlg-one">
            {isCalc && (
              <>
                <label className="dlg-field">
                  <span className="dlg-label">{t('dlgPivotCalcNamePlaceholder')}</span>
                  <input
                    type="text"
                    value={draft.calcName ?? ''}
                    onChange={(event) => setDraft({ ...draft, calcName: event.target.value })}
                  />
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{t('dlgPivotCalcFormulaPlaceholder')}</span>
                  <input
                    type="text"
                    value={draft.formula ?? ''}
                    onChange={(event) => setDraft({ ...draft, formula: event.target.value })}
                  />
                </label>
              </>
            )}
            <label className="dlg-field">
              <span className="dlg-label">{t('dlgPivotCustomName')}</span>
              <input
                type="text"
                autoFocus
                placeholder={valueCaption(t, fields, { ...draft, name: undefined })}
                value={draft.name ?? ''}
                onChange={(event) =>
                  setDraft({
                    ...draft,
                    name: event.target.value === '' ? undefined : event.target.value,
                  })
                }
              />
            </label>
          </div>
        </div>
        <div className="dlg-tabs" role="tablist">
          {tabs.map(({ id, label }) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={id === tab}
              className={id === tab ? 'active' : undefined}
              onClick={() => setTab(id)}
            >
              {label}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          {tabs.map(({ id, label }) => (
            <div
              key={id}
              className={id === tab ? 'dlg-panel' : 'dlg-panel tab-hidden'}
              role="tabpanel"
              aria-label={label}
              aria-hidden={id !== tab}
            >
              {panels[id]}
            </div>
          ))}
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            onClick={() => {
              onApply({
                agg: draft.agg,
                showDataAs: draft.showDataAs,
                ...(usesBaseField && baseFieldIndex >= 0 ? { baseFieldIndex } : {}),
                ...(usesBaseItem && baseFieldIndex >= 0 ? { baseItem } : {}),
                name: draft.name?.trim() || undefined,
                calcName: draft.calcName,
                formula: draft.formula,
                filter: draft.filter,
              })
              onClose()
            }}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function ValueFilterFields({
  filter,
  onChange,
}: {
  readonly filter: PivotValueFilterOption | undefined
  readonly onChange: (filter: PivotValueFilterOption | undefined) => void
}): React.JSX.Element {
  const { t } = useI18n()
  return (
    <>
      <label className="dlg-field dlg-above">
        <span className="dlg-label">{t('dlgPivotValueFilter')}</span>
        <Dropdown
          value={filter?.op ?? ''}
          options={[
            { value: '', label: t('dlgPivotFilterNone') },
            { value: 'top', label: t('dlgPivotFilterTopN') },
            { value: 'greaterThan', label: t('dlgPivotFilterGreaterThan') },
            { value: 'between', label: t('dlgPivotFilterBetween') },
          ]}
          onPick={(picked) => {
            const op = picked as PivotValueFilterOption['op'] | ''
            if (op === '') onChange(undefined)
            else if (op === 'top') onChange({ op, count: filter?.count ?? 10 })
            else if (op === 'greaterThan') onChange({ op, from: filter?.from ?? 0 })
            else onChange({ op, from: filter?.from ?? 0, to: filter?.to ?? 100 })
          }}
        />
      </label>
      {filter && (
        <div className="dlg-grid dlg-one">
          {filter?.op === 'top' && (
            <label className="dlg-field">
              <span className="dlg-label">{t('dlgPivotTopNCount')}</span>
              <NumberSpin>
                <input
                  type="number"
                  min={1}
                  value={filter.count ?? 10}
                  onChange={(event) => onChange({ op: 'top', count: Number(event.target.value) })}
                />
              </NumberSpin>
            </label>
          )}
          {filter?.op === 'greaterThan' && (
            <label className="dlg-field">
              <span className="dlg-label">{t('dlgPivotGreaterThanValue')}</span>
              <NumberSpin>
                <input
                  type="number"
                  value={filter.from ?? 0}
                  onChange={(event) =>
                    onChange({ op: 'greaterThan', from: Number(event.target.value) })
                  }
                />
              </NumberSpin>
            </label>
          )}
          {filter?.op === 'between' && (
            <>
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgPivotBetweenFrom')}</span>
                <NumberSpin>
                  <input
                    type="number"
                    value={filter.from ?? 0}
                    onChange={(event) =>
                      onChange({
                        op: 'between',
                        from: Number(event.target.value),
                        to: filter.to ?? 100,
                      })
                    }
                  />
                </NumberSpin>
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgPivotBetweenTo')}</span>
                <NumberSpin>
                  <input
                    type="number"
                    value={filter.to ?? 100}
                    onChange={(event) =>
                      onChange({
                        op: 'between',
                        from: filter.from ?? 0,
                        to: Number(event.target.value),
                      })
                    }
                  />
                </NumberSpin>
              </label>
            </>
          )}
        </div>
      )}
    </>
  )
}

/// Row/column fields: grouping and label filter. Report filters: the selected
/// item.
function FieldSettingsDialog({
  fields,
  model,
  target,
  members,
  onModelChange,
  onClose,
}: {
  readonly fields: readonly PivotField[]
  readonly model: PivotLayoutModel
  readonly target: PivotChipRef
  readonly members: readonly string[]
  readonly onModelChange: (next: PivotLayoutModel) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  const fieldIndex =
    target.area === 'filters'
      ? (model.filters[target.index]?.fieldIndex ?? -1)
      : target.area === 'rows'
        ? (model.rows[target.index] ?? -1)
        : (model.columns[target.index] ?? -1)
  const name = fieldLabel(t, fields, fieldIndex)
  const [grouping, setGrouping] = useState<PivotGroupingOption | null>(
    model.groupings[fieldIndex] ?? null,
  )
  const [labelFilter, setLabelFilter] = useState<PivotLabelFilterOption | null>(
    model.labelFilters[fieldIndex] ?? null,
  )
  const [item, setItem] = useState<string | null>(model.filters[target.index]?.item ?? null)
  const groupingValue =
    grouping === null ? '' : grouping.kind === 'date' ? `date:${grouping.dateUnit}` : 'range'
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg pivot-settings-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgPivotFieldSettingsTitle', { name })}
      >
        <h2>{t('dlgPivotFieldSettingsTitle', { name })}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              {target.area === 'filters' ? (
                <label className="dlg-field">
                  <span className="dlg-label">{t('dlgPivotReportFilterItem')}</span>
                  <Dropdown
                    value={item ?? ALL_ITEMS}
                    options={[
                      { value: ALL_ITEMS, label: t('dlgPivotAllItems') },
                      ...members.map((member) => ({
                        value: member,
                        label: member === '' ? t('appBlank') : member,
                      })),
                    ]}
                    onPick={(picked) => setItem(picked === ALL_ITEMS ? null : picked)}
                  />
                </label>
              ) : (
                <>
                  <label className="dlg-field">
                    <span className="dlg-label">{t('dlgPivotGrouping')}</span>
                    <Dropdown
                      value={groupingValue}
                      options={[
                        { value: '', label: t('dlgPivotGroupNone') },
                        { value: 'date:year', label: t('dlgPivotGroupYear') },
                        { value: 'date:quarter', label: t('dlgPivotGroupQuarter') },
                        { value: 'date:month', label: t('dlgPivotGroupMonth') },
                        { value: 'range', label: t('dlgPivotGroupRange') },
                      ]}
                      onPick={(picked) => {
                        if (picked === '') setGrouping(null)
                        else if (picked === 'range')
                          setGrouping({
                            kind: 'range',
                            rangeStep: grouping?.kind === 'range' ? grouping.rangeStep : 100,
                          })
                        else
                          setGrouping({
                            kind: 'date',
                            dateUnit: picked.slice('date:'.length) as 'year' | 'quarter' | 'month',
                          })
                      }}
                    />
                  </label>
                  {grouping?.kind === 'range' && (
                    <label className="dlg-field">
                      <span className="dlg-label">{t('dlgPivotRangeStep')}</span>
                      <NumberSpin>
                        <input
                          type="number"
                          min={1}
                          value={grouping.rangeStep}
                          onChange={(event) =>
                            setGrouping({ kind: 'range', rangeStep: Number(event.target.value) })
                          }
                        />
                      </NumberSpin>
                    </label>
                  )}
                  <label className="dlg-field">
                    <span className="dlg-label">{t('dlgPivotLabelFilter')}</span>
                    <Dropdown
                      value={labelFilter?.op ?? ''}
                      options={[
                        { value: '', label: t('dlgPivotFilterNone') },
                        { value: 'equal', label: t('dlgPivotFilterEqual') },
                        { value: 'contains', label: t('dlgPivotFilterContains') },
                        { value: 'beginsWith', label: t('dlgPivotFilterBeginsWith') },
                      ]}
                      onPick={(picked) => {
                        const op = picked as PivotLabelFilterOption['op'] | ''
                        setLabelFilter(op === '' ? null : { op, value: labelFilter?.value ?? '' })
                      }}
                    />
                  </label>
                  {labelFilter && (
                    <label className="dlg-field">
                      <span className="dlg-label">{t('dlgPivotLabelFilterText')}</span>
                      <input
                        type="text"
                        placeholder={t('dlgPivotFilterTextPlaceholder')}
                        value={labelFilter.value}
                        onChange={(event) =>
                          setLabelFilter({ op: labelFilter.op, value: event.target.value })
                        }
                      />
                    </label>
                  )}
                </>
              )}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            onClick={() => {
              if (target.area === 'filters') {
                onModelChange(setPageItem(model, target.index, item))
              } else {
                onModelChange(
                  setFieldLabelFilter(
                    setFieldGrouping(model, fieldIndex, grouping),
                    fieldIndex,
                    labelFilter,
                  ),
                )
              }
              onClose()
            }}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
