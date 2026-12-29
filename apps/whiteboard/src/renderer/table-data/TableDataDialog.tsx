import { Dropdown, dialogTitle, useModalKeys } from '@genoffice/ui'
import { useId, useMemo, useState } from 'react'
import { MAX_PAGE_OBJECTS, type Shape } from '../../shared/board'
import { ShapeView } from '../ShapeView'
import { bounds } from '../geometry'
import { useI18n } from '../i18n/locale'
import { MAX_DETAILS, detectMapping, fitMapping, folded, type TableMapping } from './columns'
import { tableShapes, tableSpec, updatedFromTable } from './diagram'
import type { Table } from './rows'

const STORE = 'whiteboard.tableMappings'
const KEPT = 20
const NONE = ''

// the mapping last used for a table with these headings
function remembered(headings: readonly string[]): TableMapping | undefined {
  try {
    const all = JSON.parse(localStorage.getItem(STORE) ?? '{}') as Record<string, TableMapping>
    const mapping = all[headings.map(folded).join('\n')]
    return mapping && fitMapping({ ...mapping, header: true }, headings.length)
  } catch {
    return
  }
}

function remember(headings: readonly string[], mapping: TableMapping) {
  try {
    const all = JSON.parse(localStorage.getItem(STORE) ?? '{}') as Record<string, TableMapping>
    const sign = headings.map(folded).join('\n')
    delete all[sign]
    const kept = Object.entries(all).slice(-(KEPT - 1))
    localStorage.setItem(STORE, JSON.stringify(Object.fromEntries([...kept, [sign, mapping]])))
  } catch {
    // the mapping is only a convenience
  }
}

/**
 * A table as a diagram: which column is what, with the diagram it makes shown as it is
 * chosen. On a page that holds objects drawn from these rows it offers to bring them up to
 * the table instead.
 */
export function TableDataDialog({
  table,
  shapes,
  dark,
  pasted,
  onInsert,
  onUpdate,
  onText,
  onClose,
}: {
  table: Table
  // the page's objects, some of which an earlier copy of the table may have drawn
  shapes: Shape[]
  // the board is shown dark
  dark: boolean
  // the table came from the clipboard, where it can be pasted as its words instead
  pasted: boolean
  onInsert(make: (origin: { x: number; y: number }, id: () => string) => Shape[]): void
  onUpdate(next: Shape[]): void
  onText(): void
  onClose(): void
}) {
  const { t } = useI18n()
  const { rows } = table
  const [mapping, setMapping] = useState(
    () => (detectMapping(rows).header ? remembered(rows[0]) : undefined) ?? detectMapping(rows),
  )
  const modalKeys = useModalKeys(onClose, { restoreFocus: true })
  const titleId = useId()
  const width = rows[0].length
  const set = (change: Partial<TableMapping>) => setMapping((now) => ({ ...now, ...change }))
  const { spec, mentioned } = useMemo(() => tableSpec(rows, mapping), [rows, mapping])
  // more than a page holds is not laid out: the layout takes long, and the page would refuse it
  const tooMany = spec.nodes.length + spec.edges.length > MAX_PAGE_OBJECTS
  const preview = useMemo(() => {
    if (tooMany) return []
    let next = 0
    return tableShapes(spec, { x: 0, y: 0 }, () => `table-preview-${++next}`)
  }, [spec, tooMany])
  const update = useMemo(
    () =>
      tooMany
        ? undefined
        : updatedFromTable(shapes, spec, () => crypto.randomUUID(), mapping.links),
    [shapes, spec, mapping.links, tooMany],
  )
  const box = preview.length ? bounds(preview) : { x: 0, y: 0, width: 1, height: 1 }
  const pad = Math.max(box.width, box.height) * 0.03 + 8
  const items = spec.nodes.length
  const lines = spec.edges.length

  const label = (column: number) => {
    const heading = mapping.header ? rows[0][column] : ''
    const sample = rows[mapping.header ? 1 : 0]?.[column]
    const name = heading || t('tableColumn', { n: column + 1 })
    return !heading && sample ? `${name} (${sample.slice(0, 24)})` : name
  }
  const columns = Array.from({ length: width }, (_, column) => ({
    value: String(column),
    label: label(column),
  }))
  const optional = [{ value: NONE, label: t('tableNone') }, ...columns]
  const column = (
    key: 'id' | 'to' | 'label' | 'lane' | 'shape',
    title: string,
    disabled = false,
  ) => (
    <label className="dlg-field">
      <span className="dlg-label">{title}</span>
      <Dropdown
        typeToPick
        ariaLabel={title}
        disabled={disabled}
        value={mapping[key] === undefined ? NONE : String(mapping[key])}
        options={optional}
        onPick={(value) =>
          setMapping(({ [key]: _was, ...rest }) => ({
            ...rest,
            ...(value === NONE ? {} : { [key]: Number(value) }),
          }))
        }
      />
    </label>
  )
  const used = new Set([
    mapping.name,
    mapping.id,
    mapping.to,
    mapping.label,
    mapping.lane,
    mapping.shape,
  ])
  const extra = columns.filter(({ value }) => !used.has(Number(value)))
  const done = () => {
    if (mapping.header) remember(rows[0], mapping)
  }
  const insert = () => {
    done()
    onInsert((origin, id) => tableShapes(spec, origin, id))
  }
  const changes = update && update.shapes !== shapes

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="modal dlg table-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
      >
        <h2 id={titleId}>{dialogTitle(t('tableTitle'))}</h2>
        <div className="dlg-body table-dialog-body">
          <div className="table-dialog-form">
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={mapping.header}
                  onChange={(event) => setMapping(detectMapping(rows, event.target.checked))}
                />
                {t('tableHeader')}
              </label>
            </div>
            <div className="dlg-panel">
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{t('tableName')}</span>
                  <Dropdown
                    typeToPick
                    ariaLabel={t('tableName')}
                    value={String(mapping.name)}
                    options={columns}
                    onPick={(value) => set({ name: Number(value) })}
                  />
                </label>
                {column('to', t('tableTo'))}
              </div>
              <div className="dlg-check-list" role="radiogroup" aria-label={t('tableTo')}>
                {(['parent', 'next'] as const).map((links) => (
                  <label key={links} className="dlg-check">
                    <input
                      type="radio"
                      name="table-links"
                      disabled={mapping.to === undefined}
                      checked={mapping.links === links}
                      onChange={() => set({ links })}
                    />
                    {t(links === 'parent' ? 'tableLinksParent' : 'tableLinksNext')}
                  </label>
                ))}
              </div>
              <div className="dlg-grid">
                {column('id', t('tableId'))}
                {column('label', t('tableLabel'), mapping.to === undefined)}
                {column('lane', t('tableLane'))}
                {column('shape', t('tableShape'))}
              </div>
              {extra.length > 0 && (
                <fieldset className="dlg-check-list table-dialog-details">
                  <legend>{t('tableDetails')}</legend>
                  {extra.map(({ value, label: name }) => {
                    const at = Number(value)
                    const on = mapping.details.includes(at)
                    return (
                      <label key={value} className="dlg-check">
                        <input
                          type="checkbox"
                          checked={on}
                          disabled={!on && mapping.details.length >= MAX_DETAILS}
                          onChange={() =>
                            set({
                              details: on
                                ? mapping.details.filter((item) => item !== at)
                                : [...mapping.details, at].sort((a, b) => a - b),
                            })
                          }
                        />
                        {name}
                      </label>
                    )
                  })}
                </fieldset>
              )}
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{t('tableLayout')}</span>
                  <Dropdown
                    ariaLabel={t('tableLayout')}
                    value={mapping.layout}
                    options={[
                      { value: 'auto', label: t('tableLayoutAuto') },
                      { value: 'tree', label: t('tableLayoutTree') },
                      { value: 'layered', label: t('tableLayoutFlow') },
                      { value: 'mindmap', label: t('tableLayoutMind') },
                    ]}
                    onPick={(layout) => set({ layout })}
                  />
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{t('tableDirection')}</span>
                  <Dropdown
                    ariaLabel={t('tableDirection')}
                    value={mapping.direction}
                    options={[
                      { value: 'down', label: t('tableDown') },
                      { value: 'right', label: t('tableRight') },
                    ]}
                    onPick={(direction) => set({ direction })}
                  />
                </label>
              </div>
            </div>
          </div>
          <div className="table-dialog-side">
            <svg
              className={`table-dialog-preview${dark ? ' board-dark' : ''}`}
              role="img"
              aria-label={t('tableCount', { items, lines })}
              viewBox={`${box.x - pad} ${box.y - pad} ${box.width + 2 * pad} ${box.height + 2 * pad}`}
            >
              {preview.map((shape) => (
                <ShapeView key={shape.id} shape={shape} />
              ))}
            </svg>
            <p className="table-dialog-note" aria-live="polite">
              {t('tableCount', { items, lines })}
            </p>
            {tooMany && <p className="table-dialog-note">{t('errTooManyObjects')}</p>}
            {mentioned.length > 0 && (
              <p className="table-dialog-note">
                {t('tableMentioned', {
                  n: mentioned.length,
                  names: mentioned.slice(0, 5).join(', ') + (mentioned.length > 5 ? '…' : ''),
                })}
              </p>
            )}
            {table.more > 0 && (
              <p className="table-dialog-note">{t('tableMore', { n: table.more })}</p>
            )}
            {update && (
              <p className="table-dialog-note table-dialog-update">
                {changes
                  ? t('tableUpdateNote', {
                      changed: update.changed,
                      added: update.added,
                      removed: update.removed,
                    })
                  : t('tableUpToDate')}
              </p>
            )}
          </div>
        </div>
        <div className="modal-actions">
          {pasted && (
            <button type="button" className="table-dialog-text" onClick={onText}>
              {t('tablePasteText')}
            </button>
          )}
          <button type="button" onClick={onClose}>
            {t('cancel')}
          </button>
          {update ? (
            <>
              <button
                type="button"
                className={update.likely ? undefined : 'btn-primary'}
                disabled={!items || tooMany}
                onClick={insert}
              >
                {t('tableInsertNew')}
              </button>
              <button
                type="button"
                className={update.likely ? 'btn-primary' : undefined}
                disabled={!changes}
                onClick={() => {
                  done()
                  onUpdate(update.shapes)
                }}
              >
                {t('tableUpdate')}
              </button>
            </>
          ) : (
            <button
              type="button"
              className="btn-primary"
              disabled={!items || tooMany}
              onClick={insert}
            >
              {t('tableInsert')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
