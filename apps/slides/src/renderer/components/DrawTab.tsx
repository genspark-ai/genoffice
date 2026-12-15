import React, { useRef } from 'react'
import { InkPenGlyph } from '@genoffice/ui'
import { HIGHLIGHTER_ALPHA, isPenKind, type InkPenKind, type InkTool } from '../ink'
import { ERASER_KINDS, type EraserKind } from '../ink-erase'
import type { CommandId } from '../../shared/commands'
import { colorsFor, newInkPreset, widthsFor, type InkPreset } from '../ink-presets'
import { useI18n } from '../i18n/locale'
import { BIG, Group, RbCaret, closeSiblingPanels, type RibbonPanelKey } from './ribbon-shared'
import { IconCursor, IconEraser, IconLasso, IconPalette, IconPlus, IconTrash } from './icons'

/** which Draw-tab popup is open: one pen slot's properties, the Add menu, or the Eraser menu */
export type PenPanel = `slot:${string}` | 'add' | 'eraser'

const ERASER_LABEL = {
  stroke: 'ribbonEraserStroke',
  small: 'ribbonEraserSmall',
  medium: 'ribbonEraserMedium',
  segment: 'ribbonEraserSegment',
} as const

interface DrawTabProps {
  hasDoc: boolean
  tool: InkTool
  onTool: (tool: InkTool) => void
  presets: InkPreset[]
  activeId: string
  onPresets: (presets: InkPreset[]) => void
  onActivate: (id: string) => void
  eraser: EraserKind
  onCommand: (id: CommandId, payload?: string) => void
  panel: PenPanel | null
  setPanel: (panel: PenPanel | null) => void
  closePanels: (keep: RibbonPanelKey[]) => void
}

/**
 * Draw tab, same model as apps/docs: a row of remembered pens, each with its own
 * kind / color / thickness. Clicking a slot arms that pen, clicking the armed
 * slot opens its properties; Add appends a pen, highlighter or pencil.
 */
export function RibbonDrawTab({
  hasDoc,
  tool,
  onTool,
  presets,
  activeId,
  onPresets,
  onActivate,
  eraser,
  onCommand,
  panel,
  setPanel,
  closePanels,
}: DrawTabProps) {
  const { t } = useI18n()
  const colorInputs = useRef(new Map<string, HTMLInputElement>())
  const drawing = isPenKind(tool)
  const kindLabel = (kind: InkPenKind) =>
    kind === 'highlighter'
      ? t('ribbonHighlighter')
      : kind === 'pencil'
        ? t('ribbonPencil')
        : t('ribbonPen')
  const update = (id: string, patch: Partial<InkPreset>) =>
    onPresets(presets.map((p) => (p.id === id ? { ...p, ...patch } : p)))
  const remove = (id: string) => {
    const rest = presets.filter((p) => p.id !== id)
    onPresets(rest)
    if (id === activeId) {
      onActivate(rest[0]!.id)
      if (drawing) onTool(rest[0]!.kind)
    }
    setPanel(null)
  }
  const add = (kind: InkPenKind) => {
    const preset = newInkPreset(kind)
    onPresets([...presets, preset])
    onActivate(preset.id)
    onTool(kind)
    setPanel(null)
  }
  const pickSlot = (preset: InkPreset) => {
    if (drawing && preset.id === activeId) {
      setPanel(panel === `slot:${preset.id}` ? null : `slot:${preset.id}`)
      return
    }
    setPanel(null)
    onActivate(preset.id)
    onTool(preset.kind)
  }
  const onTriggerDown = (e: React.MouseEvent<HTMLElement>) => {
    e.stopPropagation()
    closeSiblingPanels(e, closePanels, 'pen')
  }

  return (
    <>
      <Group label={t('ribbonGroupDrawTools')}>
        <button
          className={`rb-big ${tool === 'select' ? 'active' : ''}`}
          disabled={!hasDoc}
          data-tip={t('ribbonSelectTip')}
          onClick={() => {
            setPanel(null)
            onTool('select')
          }}
        >
          <span className="rb-big-icon">
            <IconCursor size={BIG} />
          </span>
          <span>{t('ribbonGroupSelect')}</span>
        </button>
        <div className="rb-drop-wrap">
          <button
            className={`rb-big rb-split ${tool === 'eraser' ? 'active armed' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonEraserTip')}
            onClick={() => {
              setPanel(null)
              if (tool === 'eraser') onTool('select')
              else onCommand('ink-eraser', eraser)
            }}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <IconEraser size={BIG} />
              </span>
              <span
                className={`rb-caret-hit${panel === 'eraser' ? ' active' : ''}`}
                role="button"
                aria-label={t('ribbonEraserKinds')}
                data-tip={t('ribbonEraserKinds')}
                onMouseDown={onTriggerDown}
                onClick={(e) => {
                  e.stopPropagation()
                  if (hasDoc) setPanel(panel === 'eraser' ? null : 'eraser')
                }}
              >
                <RbCaret />
              </span>
            </span>
            <span>{t('ribbonEraser')}</span>
          </button>
          {panel === 'eraser' && (
            <div className="rb-drop rb-menu" role="menu" onMouseDown={(e) => e.stopPropagation()}>
              {ERASER_KINDS.map((kind) => (
                <button
                  key={kind}
                  role="menuitemradio"
                  aria-checked={eraser === kind}
                  className={eraser === kind ? 'active' : ''}
                  onClick={() => {
                    setPanel(null)
                    onCommand('ink-eraser', kind)
                  }}
                >
                  {t(ERASER_LABEL[kind])}
                </button>
              ))}
            </div>
          )}
        </div>
        <button
          className={`rb-big ${tool === 'lasso' ? 'active armed' : ''}`}
          disabled={!hasDoc}
          aria-pressed={tool === 'lasso'}
          data-tip={t('ribbonLassoSelectTip')}
          onClick={() => {
            setPanel(null)
            onCommand('ink-lasso')
          }}
        >
          <span className="rb-big-icon">
            <IconLasso size={BIG} />
          </span>
          <span>{t('ribbonLassoSelect')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <div className="ribbon-group">
        <div className="ribbon-group-items ink-pens">
          {presets.map((preset) => {
            const armed = drawing && preset.id === activeId
            const open = panel === `slot:${preset.id}`
            const widths = widthsFor(preset.kind)
            const colors = colorsFor(preset.kind)
            const alpha = preset.kind === 'highlighter' ? HIGHLIGHTER_ALPHA : 1
            return (
              <div key={preset.id} className="rb-drop-wrap">
                <button
                  className={`ink-pen-slot ${armed ? 'active armed' : ''}`}
                  disabled={!hasDoc}
                  data-tip={`${kindLabel(preset.kind)} · ${t('ribbonInkWidthTip', { w: preset.width })}`}
                  aria-label={kindLabel(preset.kind)}
                  onMouseDown={onTriggerDown}
                  onClick={() => pickSlot(preset)}
                >
                  {/* one glyph family for every pen (@genoffice/ui): the outline
                      stays the toolbar ink and the pen's colour fills the tip
                      alone, so a pale ink such as the yellow highlighter still
                      reads on the band */}
                  <span
                    className="ink-pen-glyph"
                    style={{ '--ink-pen-color': `#${preset.color}` } as React.CSSProperties}
                  >
                    <InkPenGlyph kind={preset.kind} size={28} />
                  </span>
                  {/* the armed pen's second half: its own hover step, like a
                      split button's caret; the click is the slot's own */}
                  {armed && (
                    <span className="ink-pen-caret" aria-hidden="true">
                      <RbCaret />
                    </span>
                  )}
                  {/* a colour swatch, one height for every pen (styles.css), as
                      in Docs: sized by stroke width the row read as uneven bars */}
                  <span className="ink-pen-bar" style={{ background: `#${preset.color}` }} />
                </button>
                {/* lives outside the popup: the native picker blurs the window, which
                    dismisses the popup, and an unmounted input would tear the picker down */}
                <input
                  ref={(el) => {
                    if (el) colorInputs.current.set(preset.id, el)
                    else colorInputs.current.delete(preset.id)
                  }}
                  type="color"
                  className="ink-pen-color-input"
                  tabIndex={-1}
                  aria-hidden="true"
                  value={`#${preset.color}`}
                  onChange={(e) =>
                    update(preset.id, { color: e.target.value.slice(1).toUpperCase() })
                  }
                />
                {open && (
                  <div className="rb-drop ink-pen-pop" onMouseDown={(e) => e.stopPropagation()}>
                    <div className="ink-pen-preview">
                      <span
                        style={{
                          // alpha in the colour, not `opacity`: the hairline
                          // around the stroke sample stays crisp
                          background: `color-mix(in srgb, #${preset.color} ${alpha * 100}%, transparent)`,
                          height: preset.width,
                        }}
                      />
                    </div>
                    <div className="ink-pen-section">{t('ribbonInkThickness')}</div>
                    <div className="ink-widths">
                      {widths.map((w, i) => (
                        <button
                          key={w}
                          className={`ink-width ${preset.width === w ? 'active' : ''}`}
                          data-tip={t('ribbonInkWidthTip', { w })}
                          aria-label={t('ribbonInkWidthTip', { w })}
                          onClick={() => update(preset.id, { width: w })}
                        >
                          <span
                            className="ink-width-dot"
                            style={{
                              width: 4 + i * 3,
                              height: 4 + i * 3,
                              background: `#${preset.color}`,
                            }}
                          />
                        </button>
                      ))}
                    </div>
                    <div className="ink-pen-section">{t('ribbonInkColors')}</div>
                    <div className="ink-pen-grid">
                      {colors.map((hex) => (
                        <button
                          key={hex}
                          className={`ink-swatch ${preset.color === hex ? 'active' : ''}`}
                          style={{ background: `#${hex}` }}
                          data-tip={`#${hex}`}
                          aria-label={`#${hex}`}
                          onClick={() => update(preset.id, { color: hex })}
                        />
                      ))}
                    </div>
                    <button
                      className="ink-pen-item ink-pen-more"
                      onClick={() => colorInputs.current.get(preset.id)?.click()}
                    >
                      <IconPalette size={16} />
                      {t('ribbonMoreColors')}
                    </button>
                    <button
                      className="ink-pen-item ink-pen-delete"
                      disabled={presets.length <= 1}
                      onClick={() => remove(preset.id)}
                    >
                      <IconTrash size={16} />
                      {t('ribbonInkDelete')}
                    </button>
                  </div>
                )}
              </div>
            )
          })}
          <div className="rb-drop-wrap">
            <button
              className={`rb-big ink-pen-add ${panel === 'add' ? 'active' : ''}`}
              disabled={!hasDoc}
              data-tip={t('ribbonInkAddTip')}
              onMouseDown={onTriggerDown}
              onClick={() => setPanel(panel === 'add' ? null : 'add')}
            >
              <span className="rb-big-icon">
                <IconPlus size={BIG} />
                <RbCaret />
              </span>
              <span>{t('ribbonInkAdd')}</span>
            </button>
            {panel === 'add' && (
              <div className="rb-drop ink-pen-pop" onMouseDown={(e) => e.stopPropagation()}>
                {(['pen', 'highlighter', 'pencil'] as const).map((kind) => (
                  <button key={kind} className="ink-pen-item" onClick={() => add(kind)}>
                    <InkPenGlyph kind={kind} size={18} />
                    {kindLabel(kind)}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupPens')}</div>
      </div>
    </>
  )
}
