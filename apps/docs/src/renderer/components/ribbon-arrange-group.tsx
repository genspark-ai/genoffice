import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import type { ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import { WRAP_OPTIONS } from './ContextMenu'
import { getActiveSubEditor } from '../editor/active-editor'
import { selectedPictureGeometry } from '../editor/picture-props'
import { selectedShapeSize } from '../editor/shape-size'
import { arrangeStateOf, wrapModeOf } from '../editor/arrange-target'
import { canGroupObjects, canUngroupObjects } from '../editor/object-group'
import { useI18n, type StringKey } from '../i18n/locale'
import type { ActionCommandId } from '../../shared/commands'
import { NONE } from '../commands/menu-commands'
import { RbCommand, useRunCommand } from './ribbon-command'
import { PRESET_H, PRESET_V } from './MenuDialogs'
import { AlignObjectsMenu } from './ribbon-align-menu'
import { IconCaret } from './icons'
import { WordIcon, type WordIconName } from './word-icons'
import { toggleDropdown, type SetDropdown } from './ribbon-tabs'

/** each wrap's glyph, by its picture-wrap value; '' is in line with the text */
const WRAP_ICONS: Record<string, WordIconName> = {
  '': 'wrapInline',
  square: 'wrapSquare',
  tight: 'wrapTight',
  through: 'wrapThrough',
  topBottom: 'wrapTopBottom',
  behind: 'wrapBehind',
  front: 'wrapFront',
}

const ORDER_ICONS: Record<string, WordIconName> = {
  forward: 'orderForward',
  front: 'orderFront',
  backward: 'orderBackward',
  back: 'orderBack',
}

const PLACE_X = { left: 6, center: 15, right: 24 }
const PLACE_Y = { top: 6, center: 18, bottom: 30 }
const TEXT_LINES = [7, 11, 15, 19, 23, 27, 31, 35, 39]

/** A small page of text with the picture in its place; without one, the picture is in a line. */
function PositionPage({ h, v }: { h?: keyof typeof PLACE_X; v?: keyof typeof PLACE_Y }) {
  const x = h ? PLACE_X[h] : 6
  const y = v ? PLACE_Y[v] : 14
  const lines = TEXT_LINES.map((at) => {
    if (at < y - 1 || at > y + 11) return `M6 ${at}h28`
    // in line, only the line the picture stands on goes on beside it
    if (!h) return at === 23 ? `M18 ${at}h16` : ''
    return (x > 6 ? `M6 ${at}H${x - 2}` : '') + (x < 24 ? `M${x + 12} ${at}H34` : '')
  }).join('')
  return (
    <svg width="40" height="46" viewBox="0 0 40 46" aria-hidden="true">
      <rect className="pos-page" x="0.5" y="0.5" width="39" height="45" />
      <path className="pos-lines" d={lines} />
      <rect className="pos-picture" x={x + 0.5} y={y + 0.5} width="9" height="9" />
    </svg>
  )
}

/** Word's Arrange group, the same on Layout and on the tab of the selected object */
export function ArrangeGroup({
  editor,
  hasDoc,
  dropdown,
  setDropdown,
}: {
  editor: Editor
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown
}) {
  const { t } = useI18n()
  const runCommand = useRunCommand()
  const pick = (id: ActionCommandId, payload?: string) => {
    runCommand(id, payload)
    setDropdown(() => null)
  }
  const state = arrangeStateOf(editor, getActiveSubEditor())
  const canWrap = hasDoc && state.canWrap
  const canPosition = hasDoc && state.canPosition
  const canOrder = hasDoc && state.canOrder
  const canGroup = hasDoc && canGroupObjects(editor.state)
  const canUngroup = hasDoc && canUngroupObjects(editor.state)
  const currentWrap = state.wrap
  // Size and Position has the layout, the turn and the size of what is selected
  const hasOptions = !!selectedPictureGeometry(editor) || !!selectedShapeSize(editor)
  const onShape = state.kind === 'shape' || state.kind === 'pictureFrame'
  // Word's two stacking buttons each open the step and the jump to the end
  const order = (
    name: 'arrange-forward' | 'arrange-backward',
    step: [StringKey, string],
    end: [StringKey, string],
    icon: ReactNode,
  ) => (
    <div className="rb-split-wrap">
      <button
        className="rb-big"
        disabled={!canOrder}
        data-tip={t(step[0])}
        onClick={() => toggleDropdown(setDropdown, name)}
      >
        <span className="rb-big-icon">
          {icon}
          <IconCaret />
        </span>
        <span>{t(step[0])}</span>
      </button>
      {dropdown === name && (
        <div data-rb-panel="" className="layout-menu rb-icon-menu">
          {[step, end].map(([label, payload]) => (
            <button key={payload} onClick={() => pick('arrange-order', payload)}>
              <WordIcon name={ORDER_ICONS[payload]} />
              <b>{t(label)}</b>
            </button>
          ))}
        </div>
      )}
    </div>
  )

  return (
    <RibbonGroup ownItems label={t('ribbonGroupArrange')}>
      <div className="ribbon-group-items">
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            disabled={!canPosition}
            data-tip={t('ribbonPosition')}
            onClick={() => toggleDropdown(setDropdown, 'arrange-pos')}
          >
            <span className="rb-big-icon">
              <WordIcon name="arrangePosition" />
              <IconCaret />
            </span>
            <span>{t('ribbonPosition')}</span>
          </button>
          {dropdown === 'arrange-pos' && (
            <div data-rb-panel="" className="layout-menu rb-icon-menu pos-menu">
              <div className="layout-menu-head">{t('ribbonPositionInline')}</div>
              <div className="pos-grid">
                <button
                  className={`pos-cell pos-inline${currentWrap ? '' : ' active'}`}
                  data-tip={t('ribbonPositionInline')}
                  aria-label={t('ribbonPositionInline')}
                  onClick={() => pick('picture-wrap', NONE)}
                >
                  <PositionPage />
                </button>
              </div>
              <div className="layout-menu-head">{t('ribbonPositionWrapped')}</div>
              <div className="pos-grid">
                {PRESET_V.map((v) =>
                  PRESET_H.map((h) => {
                    const name = `${t(v.label)} · ${t(h.label)}`
                    const here = state.posH === h.value && state.posV === v.value
                    return (
                      <button
                        key={`${v.value}-${h.value}`}
                        className={`pos-cell ph-${h.value} pv-${v.value}${here ? ' active' : ''}`}
                        data-tip={name}
                        aria-label={name}
                        onClick={() => pick('picture-position', `${h.value},${v.value}`)}
                      >
                        <PositionPage h={h.value} v={v.value} />
                      </button>
                    )
                  }),
                )}
              </div>
              <div className="rb-menu-sep" />
              <button
                className="pos-more"
                disabled={!hasOptions}
                onClick={() => pick('picture-size-position')}
              >
                <b>{t('ribbonMoreLayoutOptions')}</b>
              </button>
            </div>
          )}
        </div>
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            disabled={!canWrap}
            data-tip={t('ribbonWrapText')}
            onClick={() => toggleDropdown(setDropdown, 'arrange-wrap')}
          >
            <span className="rb-big-icon">
              <WordIcon name="arrangeWrap" />
              <IconCaret />
            </span>
            <span>{t('ribbonWrapText')}</span>
          </button>
          {dropdown === 'arrange-wrap' && (
            <div data-rb-panel="" className="layout-menu rb-icon-menu">
              {WRAP_OPTIONS.map((opt) => (
                <button
                  key={String(opt.value)}
                  className={wrapModeOf(currentWrap) === opt.value ? 'active' : ''}
                  disabled={!!opt.picturesOnly && onShape}
                  onClick={() => pick('picture-wrap', opt.value ?? NONE)}
                >
                  <WordIcon name={WRAP_ICONS[opt.value ?? '']} />
                  <b>{t(opt.labelKey)}</b>
                </button>
              ))}
              <div className="rb-menu-sep" />
              <button
                className="pos-more"
                disabled={!hasOptions}
                onClick={() => pick('picture-size-position')}
              >
                <b>{t('ribbonMoreLayoutOptions')}</b>
              </button>
            </div>
          )}
        </div>
        {order(
          'arrange-forward',
          ['appBringForward', 'forward'],
          ['appBringToFront', 'front'],
          <WordIcon name="arrangeForward" />,
        )}
        {order(
          'arrange-backward',
          ['appSendBackward', 'backward'],
          ['appSendToBack', 'back'],
          <WordIcon name="arrangeBackward" />,
        )}
        <RbCommand cmd="format-selection-pane" look="big">
          <WordIcon name="arrangeSelectionPane" />
        </RbCommand>
        <AlignObjectsMenu
          editor={editor}
          hasDoc={hasDoc}
          dropdown={dropdown}
          setDropdown={setDropdown}
          look="big"
          opensEmpty
        />
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            disabled={!canGroup && !canUngroup}
            data-tip={t('ribbonArrangeGroup')}
            onClick={() => toggleDropdown(setDropdown, 'arrange-group')}
          >
            <span className="rb-big-icon">
              <WordIcon name="arrangeGroup" />
              <IconCaret />
            </span>
            <span>{t('ribbonArrangeGroup')}</span>
          </button>
          {dropdown === 'arrange-group' && (
            <div data-rb-panel="" className="layout-menu rb-icon-menu">
              <button disabled={!canGroup} onClick={() => pick('arrange-group', 'group')}>
                <WordIcon name="objGroup" />
                <b>{t('ribbonArrangeGroup')}</b>
              </button>
              <button disabled={!canUngroup} onClick={() => pick('arrange-group', 'ungroup')}>
                <WordIcon name="objUngroup" />
                <b>{t('ribbonArrangeUngroup')}</b>
              </button>
            </div>
          )}
        </div>
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            disabled={!hasDoc || !(state.canRotate || state.canFlip)}
            data-tip={t('ribbonArrangeRotate')}
            onClick={() => toggleDropdown(setDropdown, 'arrange-rotate')}
          >
            <span className="rb-big-icon">
              <WordIcon name="arrangeRotate" />
              <IconCaret />
            </span>
            <span>{t('ribbonArrangeRotate')}</span>
          </button>
          {dropdown === 'arrange-rotate' && (
            <div data-rb-panel="" className="layout-menu rb-icon-menu">
              <button disabled={!state.canRotate} onClick={() => pick('picture-rotate', '90')}>
                <WordIcon name="rotateRight" />
                {t('ribbonRotateRight')}
              </button>
              <button disabled={!state.canRotate} onClick={() => pick('picture-rotate', '-90')}>
                <WordIcon name="rotateLeft" />
                {t('ribbonRotateLeft')}
              </button>
              <button disabled={!state.canFlip} onClick={() => pick('picture-flip', 'v')}>
                <WordIcon name="flipVertical" />
                {t('ribbonFlipV')}
              </button>
              <button disabled={!state.canFlip} onClick={() => pick('picture-flip', 'h')}>
                <WordIcon name="flipHorizontal" />
                {t('ribbonFlipH')}
              </button>
              <div className="rb-menu-sep" />
              <button
                className="pos-more"
                disabled={!hasOptions}
                onClick={() => pick('picture-size-position')}
              >
                <b>{t('ribbonMoreRotationOptions')}</b>
              </button>
            </div>
          )}
        </div>
      </div>
      <div className="ribbon-group-label">{t('ribbonGroupArrange')}</div>
    </RibbonGroup>
  )
}
