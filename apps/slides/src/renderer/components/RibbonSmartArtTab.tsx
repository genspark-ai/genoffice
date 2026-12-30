/** SmartArt Design tab of the slides ribbon: PowerPoint's controls, in its order, for a real diagram. */
import { Fragment, type Dispatch, type ReactNode, type SetStateAction } from 'react'
import type { CommandId } from '../../shared/commands'
import type { SmartArtBranch, SmartArtNodeAction } from '../../shared/ipc'
import { DGM_COLOR_CHOICES } from '../../../../../packages/pptx-engine/src/dgm-colors'
import { DGM_QUICK_STYLES } from '../../../../../packages/pptx-engine/src/dgm-quick-styles'
import { useI18n, type StringKey } from '../i18n/locale'
import {
  canRecolorPictures,
  canRelayDiagram,
  canSmartArtAction,
  canSmartArtBranch,
  colorChoiceLabel,
  colorChoiceSwatches,
  QUICK_STYLE_LABEL,
  changeLayoutChoices,
  galleryLayoutOf,
  type DiagramNode,
  type SmartArtPick,
} from '../smartart-design'
import { SmartArtChoicePreview, SmartArtPreview } from './gallery-previews'
import { Mg, rowGlyph, type RowGlyphName } from './menu-glyphs'
import { Og, Sg, GLYPH_ROW } from './ribbon-glyphs'
import {
  BIG,
  Group,
  RbCaret,
  closeSiblingPanels,
  type InsertDropKey,
  type RibbonPanelKey,
} from './ribbon-shared'

const COLOR_GROUPS = ['primary', 'colorful', 1, 2, 3, 4, 5, 6] as const

/** how many layouts the strip shows before the rest of the gallery */
const STRIP = 3

interface Props {
  node: DiagramNode
  pick: SmartArtPick | null
  paneOpen: boolean
  /** the theme's six accents, RRGGBB */
  accents: string[]
  /** the colours of the document's theme by name, RRGGBB: what the galleries are drawn in */
  theme?: Record<string, string>
  onCommand: (id: CommandId, payload?: string) => void
  insertDrop: InsertDropKey | null
  setInsertDrop: Dispatch<SetStateAction<InsertDropKey | null>>
  closePanels: (keep: RibbonPanelKey[]) => void
}

const ADD_SHAPE: ReadonlyArray<[string, SmartArtNodeAction, StringKey, RowGlyphName]> = [
  ['after', 'addAfter', 'ribbonSmartArtAddShapeAfter', 'shapeAfter'],
  ['before', 'addBefore', 'ribbonSmartArtAddShapeBefore', 'shapeBefore'],
  ['above', 'addAbove', 'ribbonSmartArtAddShapeAbove', 'shapeAbove'],
  ['below', 'addBelow', 'ribbonSmartArtAddShapeBelow', 'shapeBelow'],
  ['assistant', 'addAssistant', 'ribbonSmartArtAddAssistant', 'shapeAssistant'],
]

// PowerPoint's order; none of them is ever shown checked
const BRANCHES: ReadonlyArray<[SmartArtBranch, StringKey, RowGlyphName]> = [
  ['standard', 'ribbonSmartArtBranchStandard', 'branchStandard'],
  ['both', 'ribbonSmartArtBranchBoth', 'branchBoth'],
  ['leftHanging', 'ribbonSmartArtBranchLeftHanging', 'branchLeft'],
  ['rightHanging', 'ribbonSmartArtBranchRightHanging', 'branchRight'],
]

export function RibbonSmartArtTab({
  node,
  pick,
  paneOpen,
  accents,
  theme = {},
  onCommand,
  insertDrop,
  setInsertDrop,
  closePanels,
}: Props) {
  const { t } = useI18n()
  const can = (action: SmartArtNodeAction): boolean => canSmartArtAction(node, pick, action)
  const layouts = changeLayoutChoices()
  // a diagram in a layout this app cannot lay out: its text and Convert only
  const relay = canRelayDiagram(node)
  const current = galleryLayoutOf(node)
  // the strip starts at the diagram's own layout, as a gallery scrolled to its pick
  const at = Math.max(
    0,
    Math.min(
      layouts.findIndex((d) => d.layout === current),
      layouts.length - STRIP,
    ),
  )
  const run = (id: CommandId, payload?: string): void => {
    setInsertDrop(null)
    onCommand(id, payload)
  }
  const drop = (
    key: InsertDropKey,
    icon: ReactNode,
    label: string,
    content: ReactNode,
    disabled = false,
  ) => (
    <div className="rb-drop-wrap">
      <button
        className={`rb-big ${insertDrop === key ? 'active' : ''}`}
        disabled={disabled}
        data-tip={label}
        data-smartart={key}
        onMouseDown={(e) => {
          e.stopPropagation()
          closeSiblingPanels(e, closePanels, 'insert')
        }}
        // command-exempt: opens this control's own menu
        onClick={() => setInsertDrop((v) => (v === key ? null : key))}
      >
        <span className="rb-big-icon">
          {icon}
          <RbCaret />
        </span>
        <span>{label}</span>
      </button>
      {insertDrop === key && (
        <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
          {content}
        </div>
      )}
    </div>
  )
  const small = (
    id: CommandId,
    icon: ReactNode,
    label: string,
    enabled: boolean,
    checked?: boolean,
  ) => (
    <button
      className={`rb-small ${checked ? 'active' : ''}`}
      disabled={!enabled}
      data-smartart={id}
      {...(checked === undefined ? {} : { role: 'checkbox', 'aria-checked': checked })}
      onClick={() => run(id)}
    >
      {icon}
      <span>{label}</span>
    </button>
  )
  const layoutButton = (def: (typeof layouts)[number], inMenu: boolean) => (
    <button
      key={def.layout}
      className={
        inMenu
          ? def.layout === current
            ? 'active'
            : ''
          : `rb-big ${def.layout === current ? 'active' : ''}`
      }
      disabled={!relay}
      data-smartart-layout={def.layout}
      aria-pressed={def.layout === current}
      {...(inMenu ? {} : { 'data-tip': def.label })}
      onClick={() => run('smartart-layout', def.layout)}
    >
      <span className={inMenu ? 'rb-menu-glyph rb-menu-thumb' : 'rb-big-icon'}>
        <SmartArtPreview layout={def.layout} width={40} />
      </span>
      {inMenu ? def.label : <span>{def.label}</span>}
    </button>
  )
  const style = node.smartArt.style
  // the strip starts at the diagram's own style, as the layouts' does
  const styleAt = Math.max(
    0,
    Math.min(
      DGM_QUICK_STYLES.findIndex((q) => q.key === style),
      DGM_QUICK_STYLES.length - STRIP,
    ),
  )
  const accent1 = `#${theme.accent1 ?? accents[0]}`
  // the galleries draw the diagram's own layout: each colour choice under the style it has,
  // each style in the colours it has
  const paper = `#${theme.lt1 ?? 'FFFFFF'}`
  const colorChoice = DGM_COLOR_CHOICES.find((c) => c.key === node.smartArt.colors)
  const ownSwatches = colorChoice
    ? colorChoiceSwatches(colorChoice, theme)
    : [{ fill: accent1, stroke: paper }]
  const ownLook = DGM_QUICK_STYLES.find((q) => q.key === style) ?? DGM_QUICK_STYLES[0]!
  const styleButton = (q: (typeof DGM_QUICK_STYLES)[number], inMenu: boolean) => (
    <button
      key={q.key}
      className={
        inMenu ? (q.key === style ? 'active' : '') : `rb-big ${q.key === style ? 'active' : ''}`
      }
      disabled={!relay}
      role={inMenu ? 'menuitemradio' : undefined}
      aria-checked={inMenu ? q.key === style : undefined}
      aria-pressed={inMenu ? undefined : q.key === style}
      data-smartart-style={q.key}
      {...(inMenu ? {} : { 'data-tip': t(QUICK_STYLE_LABEL[q.key]!) })}
      onClick={() => run('smartart-style', q.key)}
    >
      <span className={inMenu ? 'rb-menu-glyph rb-menu-thumb' : 'rb-big-icon'}>
        {current ? (
          <SmartArtChoicePreview layout={current} swatches={ownSwatches} look={q} paper={paper} />
        ) : (
          <span
            className="rb-sa-style"
            data-line={q.line}
            data-fill={q.fill}
            data-depth={q.category === '3D' ? (q.camera ? 'scene' : 'bevel') : undefined}
            style={{ ['--rb-sa-sample' as string]: accent1 }}
          />
        )}
      </span>
      {inMenu ? t(QUICK_STYLE_LABEL[q.key]!) : <span>{t(QUICK_STYLE_LABEL[q.key]!)}</span>}
    </button>
  )
  return (
    <>
      <Group label={t('ribbonGroupSmartArtCreate')} groupId="smartCreate">
        {drop(
          'saAddShape',
          <Og name="smartArtAddShape" size={BIG} />,
          t('ribbonSmartArtAddShape'),
          <div className="rb-menu">
            {ADD_SHAPE.map(([payload, action, key, glyph]) => (
              <button
                key={payload}
                disabled={!can(action)}
                data-smartart-add={payload}
                onClick={() => run('smartart-add-shape', payload)}
              >
                <Mg name={glyph} />
                {t(key)}
              </button>
            ))}
          </div>,
          !can('addAfter') && !can('addBefore'),
        )}
        <div className="rb-col">
          {small(
            'smartart-add-bullet',
            <Og name="smartArtAddBullet" size={GLYPH_ROW} />,
            t('ribbonSmartArtAddBullet'),
            can('addBullet'),
          )}
          {small(
            'smartart-text-pane',
            <Og name="smartArtTextPane" size={GLYPH_ROW} />,
            t('ribbonSmartArtTextPane'),
            true,
            paneOpen,
          )}
        </div>
        <div className="rb-col">
          {small(
            'smartart-promote',
            <Og name="indentDec" size={GLYPH_ROW} />,
            t('ribbonIndentDec'),
            can('promote'),
          )}
          {small(
            'smartart-demote',
            <Og name="indentInc" size={GLYPH_ROW} />,
            t('ribbonIndentInc'),
            can('demote'),
          )}
          {small(
            'smartart-right-to-left',
            <Og name="smartArtRightToLeft" size={GLYPH_ROW} />,
            t('ribbonSmartArtRightToLeft'),
            true,
            !!node.smartArt.rtl,
          )}
        </div>
        <div className="rb-col">
          {small(
            'smartart-move-before',
            <Og name="smartArtMoveBefore" size={GLYPH_ROW} />,
            t('ribbonSmartArtMoveBefore'),
            can('moveBefore'),
          )}
          {small(
            'smartart-move-after',
            <Og name="smartArtMoveAfter" size={GLYPH_ROW} />,
            t('ribbonSmartArtMoveAfter'),
            can('moveAfter'),
          )}
          <div className="rb-drop-wrap">
            <button
              className={`rb-small ${insertDrop === 'saBranch' ? 'active' : ''}`}
              disabled={!canSmartArtBranch(node, pick)}
              data-smartart="saBranch"
              aria-haspopup="menu"
              aria-expanded={insertDrop === 'saBranch'}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'insert')
              }}
              // command-exempt: opens this control's own menu
              onClick={() => setInsertDrop((v) => (v === 'saBranch' ? null : 'saBranch'))}
            >
              <Og name="smartArtLayout" size={GLYPH_ROW} />
              <span>{t('ribbonSmartArtBranchLayout')}</span>
              <RbCaret />
            </button>
            {insertDrop === 'saBranch' && (
              <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                <div className="rb-menu" role="menu">
                  {BRANCHES.map(([branch, key, glyph]) => (
                    <button
                      key={branch}
                      role="menuitem"
                      data-smartart-branch={branch}
                      onClick={() => run('smartart-branch', branch)}
                    >
                      <Mg name={glyph} />
                      {t(key)}
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupSmartArtLayouts')}>
        {layouts.slice(at, at + STRIP).map((def) => layoutButton(def, false))}
        <div className="rb-drop-wrap">
          <button
            className={`rb-gallery-more ${insertDrop === 'saLayouts' ? 'active' : ''}`}
            disabled={!relay}
            aria-label={t('ribbonSmartArtChangeLayout')}
            data-tip={t('ribbonSmartArtChangeLayout')}
            data-smartart="saLayouts"
            onMouseDown={(e) => {
              e.stopPropagation()
              closeSiblingPanels(e, closePanels, 'insert')
            }}
            // command-exempt: opens the rest of this gallery
            onClick={() => setInsertDrop((v) => (v === 'saLayouts' ? null : 'saLayouts'))}
          >
            <RbCaret />
          </button>
          {insertDrop === 'saLayouts' && (
            <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
              <div className="rb-menu rb-menu-wide">
                {layouts.map((def) => layoutButton(def, true))}
              </div>
            </div>
          )}
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupSmartArtStyles')}>
        {drop(
          'saColors',
          <Sg name="changeColors" size={BIG} />,
          t('ribbonChangeColors'),
          <div className="rb-menu rb-sa-colors">
            {COLOR_GROUPS.map((group) => (
              <Fragment key={String(group)}>
                <div className="rb-menu-cat">
                  {group === 'primary'
                    ? t('ribbonSmartArtColorsPrimary')
                    : group === 'colorful'
                      ? t('ribbonSmartArtColorsColorful')
                      : t('ribbonSmartArtAccent', { n: group })}
                </div>
                {DGM_COLOR_CHOICES.filter((c) => c.group === group).map((c) => {
                  const label = colorChoiceLabel(c)
                  return (
                    <button
                      key={c.key}
                      className={node.smartArt.colors === c.key ? 'active' : ''}
                      role="menuitemradio"
                      aria-checked={node.smartArt.colors === c.key}
                      data-smartart-colors={c.key}
                      onClick={() => run('smartart-colors', c.key)}
                    >
                      {current ? (
                        <span className="rb-menu-glyph rb-menu-thumb" aria-hidden="true">
                          <SmartArtChoicePreview
                            layout={current}
                            swatches={colorChoiceSwatches(c, theme)}
                            look={ownLook}
                            paper={paper}
                          />
                        </span>
                      ) : (
                        <span className="rb-menu-glyph rb-sa-swatches" aria-hidden="true">
                          {colorChoiceSwatches(c, theme).map((sw, i) => (
                            <span
                              key={i}
                              style={{
                                background: sw.fill,
                                borderColor: sw.stroke,
                                ...(sw.opacity == null ? {} : { opacity: sw.opacity }),
                              }}
                            />
                          ))}
                        </span>
                      )}
                      {t(label.key, label.params)}
                    </button>
                  )
                })}
              </Fragment>
            ))}
            <div className="rb-menu-sep" />
            <button
              className={node.smartArt.recolor ? 'active' : ''}
              role="menuitemcheckbox"
              aria-checked={!!node.smartArt.recolor}
              disabled={!canRecolorPictures(node)}
              data-smartart-recolor=""
              onClick={() => run('smartart-recolor-pictures')}
            >
              {/* as wide as the thumbnails above, so the names line up */}
              <span className="rb-menu-glyph rb-menu-thumb" aria-hidden="true">
                {rowGlyph('recolorPictures')}
              </span>
              {t('ribbonSmartArtRecolorPictures')}
            </button>
          </div>,
          !relay,
        )}
        {DGM_QUICK_STYLES.slice(styleAt, styleAt + STRIP).map((q) => styleButton(q, false))}
        <div className="rb-drop-wrap">
          <button
            className={`rb-gallery-more ${insertDrop === 'saStyles' ? 'active' : ''}`}
            disabled={!relay}
            aria-label={t('ribbonSmartArtQuickStyles')}
            data-tip={t('ribbonSmartArtQuickStyles')}
            data-smartart="saStyles"
            onMouseDown={(e) => {
              e.stopPropagation()
              closeSiblingPanels(e, closePanels, 'insert')
            }}
            // command-exempt: opens the rest of this gallery
            onClick={() => setInsertDrop((v) => (v === 'saStyles' ? null : 'saStyles'))}
          >
            <RbCaret />
          </button>
          {insertDrop === 'saStyles' && (
            <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
              <div className="rb-menu rb-menu-wide">
                {DGM_QUICK_STYLES.map((q) => styleButton(q, true))}
              </div>
            </div>
          )}
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonReset')}>
        <button
          className="rb-big"
          disabled={!relay}
          data-tip={t('ribbonSmartArtResetGraphic')}
          data-smartart="smartart-reset"
          onClick={() => run('smartart-reset')}
        >
          <span className="rb-big-icon">
            <Og name="smartArtReset" size={BIG} />
          </span>
          <span>{t('ribbonSmartArtResetGraphic')}</span>
        </button>
        {drop(
          'saConvert',
          <Sg name="smartArtToText" size={BIG} />,
          t('ribbonSmartArtConvert'),
          <div className="rb-menu">
            <button data-smartart-convert="text" onClick={() => run('smartart-convert', 'text')}>
              <Mg name="toText" />
              {t('ribbonSmartArtConvertToText')}
            </button>
            <button
              data-smartart-convert="shapes"
              onClick={() => run('smartart-convert', 'shapes')}
            >
              <Mg name="toShapes" />
              {t('ribbonSmartArtConvertToShapes')}
            </button>
          </div>,
        )}
      </Group>
    </>
  )
}
