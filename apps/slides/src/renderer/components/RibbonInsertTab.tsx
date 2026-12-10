/** Insert tab of the slides ribbon. Extracted from Ribbon.tsx. */
import { Fragment, type ReactNode } from 'react'
import type { InsertKind } from '../../shared/ipc'
import { platformShortcuts } from '@genoffice/i18n'
import { WORDART_PRESETS, wordArtStrokePx } from '@genoffice/ui'
import {
  CHART_CATEGORIES,
  EQUATION_GALLERY,
  ICON_COLORS,
  ICON_GALLERY,
  SHAPE_GALLERY,
  SMARTART_GALLERY,
} from '../insert-presets'
import type { StringKey } from '../i18n/locale'
import { ChartKindThumb } from './ChartTypeDialog'
import { TableInsertDialog } from './InsertDialogs'
import { ShapePreview, SmartArtPreview } from './gallery-previews'
import {
  Icon3d,
  IconAction,
  IconAudio,
  IconChart,
  IconComment,
  IconDateTime,
  IconEquation,
  IconSymbol,
  IconFooter,
  IconIconLib,
  IconLink,
  IconNewSlide,
  IconObject,
  IconPageNumber,
  IconPicture,
  IconScreenRec,
  IconScreenshot,
  IconShapes,
  IconSmartArt,
  IconTable,
  IconTextBox,
  IconVideo,
  IconWordArt,
  IconZoomJump,
} from './icons'
import { saveEditSelection } from '../TextEditOverlay'
import {
  BIG,
  Group,
  LayoutList,
  NewSlideMore,
  RbCaret,
  closeSiblingPanels,
  type RibbonTabCtx,
} from './ribbon-shared'

/** The New Slide screentip shows the platform's real chord: ⇧⌘N on mac, Ctrl+M elsewhere. */
const IS_MAC = navigator.platform.toLowerCase().includes('mac')

const ZOOM_LABEL = {
  summary: 'ribbonZoomSummary',
  section: 'ribbonZoomSection',
  slide: 'ribbonZoomSlide',
} as const

export function InsertShapeGallery({ onPick }: { onPick: (kind: InsertKind) => void }) {
  return (
    <div className="rb-shape-gallery">
      {SHAPE_GALLERY.map((group) => (
        <div key={group.group}>
          <div className="rb-drop-title">{group.group}</div>
          <div className="rb-shape-grid">
            {group.shapes.map((s) => (
              <button
                key={s.prst}
                className="rb-shape-cell"
                data-tip={s.label}
                aria-label={s.label}
                onClick={() => onPick(s.prst as InsertKind)}
              >
                <ShapePreview prst={s.prst} size={18} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  )
}

export function RibbonInsertTab({ rb }: { rb: RibbonTabCtx }) {
  const {
    closePanels,
    editing,
    hasDoc,
    hasSelection,
    layouts,
    layoutSize,
    onAddSlide,
    onAddSlideWithLayout,
    onPickShape,
    onInsertChart,
    onInsertField,
    onInsertIcon,
    onInsertImage,
    onInsertMedia,
    onInsertModel3d,
    onInsertSmartArt,
    onInsertTable,
    onInsertWordArt,
    onOpenZoom,
    hasSections,
    onNewComment,
    onOpenEquation,
    onInsertEquation,
    onEquationPress,
    onCommand,
    collapsedGroups,
    collapseOpen,
    setCollapseOpen,
    onOpenHeaderFooter,
    onOpenLink,
    onToggleScreenRecord,
    recording,
    dropBig,
    iconColor,
    layoutOpen,
    setIconColor,
    setInsertDrop,
    setLayoutOpen,
    setTableDialogOpen,
    setTableHover,
    setTableOpen,
    t,
    tableDialogOpen,
    tableHover,
    tableOpen,
  } = rb
  const fold = (groupId: string, icon: ReactNode) => ({
    collapsed: collapsedGroups.includes(groupId),
    open: collapseOpen === groupId,
    onToggle: () => {
      closePanels(['collapse'])
      setCollapseOpen((v) => (v === groupId ? null : groupId))
    },
    icon,
  })
  return (
    <>
      <Group label={t('ribbonGroupSlides')}>
        <div className="rb-drop-wrap">
          <button
            className="rb-big rb-split"
            disabled={!hasDoc}
            onClick={onAddSlide}
            data-tip={platformShortcuts(t('ribbonNewSlideTip'))}
            data-tip-kbd={IS_MAC ? '⇧⌘N' : 'Ctrl+M'}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <IconNewSlide size={BIG} />
              </span>
              <span
                className={`rb-caret-hit${layoutOpen ? ' active' : ''}`}
                data-tip={t('ribbonChooseLayoutNew')}
                onMouseDown={(e) => {
                  e.stopPropagation()
                  closeSiblingPanels(e, closePanels, 'layout')
                }}
                onClick={(e) => {
                  e.stopPropagation()
                  if (hasDoc) setLayoutOpen((v) => !v)
                }}
              >
                <RbCaret />
              </span>
            </span>
            <span>{t('ribbonNewSlide')}</span>
          </button>
          {layoutOpen && (
            <div className="rb-drop rb-layout-panel" onMouseDown={(e) => e.stopPropagation()}>
              <div className="rb-drop-title">{t('ribbonChooseLayoutNew')}</div>
              <LayoutList
                layouts={layouts}
                size={layoutSize}
                onPick={(path) => {
                  setLayoutOpen(false)
                  onAddSlideWithLayout(path)
                }}
              />
              <NewSlideMore
                onRun={(cmd) => {
                  setLayoutOpen(false)
                  onCommand(cmd)
                }}
              />
            </div>
          )}
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupTable')}>
        <div className="rb-drop-wrap">
          <button
            className={`rb-big ${tableOpen ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonInsertTableTip')}
            onMouseDown={(e) => {
              e.stopPropagation()
              closeSiblingPanels(e, closePanels, 'table')
            }}
            onClick={() => setTableOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <IconTable size={BIG} />
              <RbCaret />
            </span>
            <span>{t('ribbonGroupTable')}</span>
          </button>
          {tableOpen && (
            <div className="rb-drop rb-table-picker" onMouseDown={(e) => e.stopPropagation()}>
              <div className="rb-table-picker-label">
                {tableHover.r > 0
                  ? t('ribbonTableSize', { r: tableHover.r, c: tableHover.c })
                  : t('ribbonTablePickerHint')}
              </div>
              <div className="rb-table-grid" onMouseLeave={() => setTableHover({ r: 0, c: 0 })}>
                {Array.from({ length: 8 }, (_, r) =>
                  Array.from({ length: 10 }, (_, c) => (
                    <button
                      key={`${r}-${c}`}
                      className={`rb-table-cell ${r < tableHover.r && c < tableHover.c ? 'on' : ''}`}
                      onMouseEnter={() => setTableHover({ r: r + 1, c: c + 1 })}
                      onClick={() => {
                        setTableOpen(false)
                        onInsertTable(r + 1, c + 1)
                      }}
                    />
                  )),
                )}
              </div>
              <button
                className="rb-table-custom"
                onClick={() => {
                  setTableOpen(false)
                  setTableDialogOpen(true)
                }}
              >
                {t('ribbonTableInsertDialog')}
              </button>
            </div>
          )}
          {tableDialogOpen && (
            <TableInsertDialog
              onInsert={(rows, cols) => {
                setTableDialogOpen(false)
                onInsertTable(rows, cols)
              }}
              onClose={() => setTableDialogOpen(false)}
            />
          )}
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupImages')}
        groupId="insertImages"
        collapse={fold('insertImages', <IconPicture size={BIG} />)}
      >
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={onInsertImage}
          data-tip={t('ribbonPictureTip')}
        >
          <span className="rb-big-icon">
            <IconPicture size={BIG} />
          </span>
          <span>{t('ribbonPicture')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onCommand('insert-screenshot')}
          data-tip={t('ribbonScreenshotTip')}
        >
          <span className="rb-big-icon">
            <IconScreenshot size={BIG} />
          </span>
          <span>{t('ribbonScreenshot')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupIllustrations')}
        groupId="insertIllustrations"
        collapse={fold('insertIllustrations', <IconShapes size={BIG} />)}
      >
        {dropBig(
          'shapes',
          <IconShapes size={BIG} />,
          t('ribbonShapes'),
          t('ribbonShapesTip'),
          <InsertShapeGallery
            onPick={(kind) => {
              setInsertDrop(null)
              onPickShape(kind)
            }}
          />,
        )}
        {dropBig(
          'icons',
          <IconIconLib size={BIG} />,
          t('ribbonIcons'),
          t('ribbonIconsTip'),
          <div className="rb-icon-gallery">
            <div className="rb-icon-colors">
              {ICON_COLORS.map((c) => (
                <button
                  key={c}
                  className={`rb-swatch ${iconColor === c ? 'on' : ''}`}
                  style={{ background: c }}
                  data-tip={c}
                  aria-label={c}
                  onClick={() => setIconColor(c)}
                />
              ))}
            </div>
            <div className="rb-icon-grid">
              {ICON_GALLERY.map((def) => (
                <button
                  key={def.name}
                  className="rb-icon-cell"
                  data-tip={def.name}
                  aria-label={def.name}
                  onClick={() => {
                    setInsertDrop(null)
                    onInsertIcon(def, iconColor)
                  }}
                >
                  <svg
                    viewBox="0 0 24 24"
                    width={22}
                    height={22}
                    fill="none"
                    stroke={iconColor}
                    strokeWidth={1.5}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    dangerouslySetInnerHTML={{ __html: def.body }}
                  />
                </button>
              ))}
            </div>
          </div>,
        )}
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={onInsertModel3d}
          data-tip={t('ribbon3dModelTip')}
          data-fit-row
        >
          <span className="rb-big-icon">
            <Icon3d size={BIG} />
          </span>
          <span>{t('ribbon3dModel')}</span>
        </button>
        {dropBig(
          'smartart',
          <IconSmartArt size={BIG} />,
          'SmartArt',
          t('ribbonSmartArtTip'),
          <div className="rb-menu rb-menu-wide">
            {SMARTART_GALLERY.map((def) => (
              <button
                key={def.layout}
                onClick={() => {
                  setInsertDrop(null)
                  onInsertSmartArt(def)
                }}
              >
                <span className="rb-menu-glyph rb-menu-thumb">
                  <SmartArtPreview layout={def.layout} width={40} />
                </span>
                {def.label}
              </button>
            ))}
          </div>,
          undefined,
          true,
        )}
        {dropBig(
          'chart',
          <IconChart size={BIG} />,
          t('ribbonChart'),
          t('ribbonChartTip'),
          <div className="rb-menu rb-menu-wide">
            {CHART_CATEGORIES.map((category) => (
              <Fragment key={category.title}>
                <div className="rb-menu-cat">{t(category.title)}</div>
                {category.groups.map((group) => (
                  <Fragment key={group.title}>
                    <div className="rb-menu-subhead">{t(group.title)}</div>
                    {group.kinds.map(([kind, label]) => (
                      <button
                        key={kind}
                        onClick={() => {
                          setInsertDrop(null)
                          onInsertChart(kind)
                        }}
                      >
                        <span className="rb-menu-glyph rb-menu-thumb">
                          <ChartKindThumb kind={kind} width={40} />
                        </span>
                        {t(label)}
                      </button>
                    ))}
                  </Fragment>
                ))}
              </Fragment>
            ))}
          </div>,
          undefined,
          true,
        )}
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupLinks')}
        groupId="insertLinks"
        collapse={fold('insertLinks', <IconLink size={BIG} />)}
      >
        {dropBig(
          'zoom',
          <IconZoomJump size={BIG} />,
          t('ribbonZoomJump'),
          t('ribbonZoomJumpTip'),
          <div className="rb-menu">
            {(['summary', 'section', 'slide'] as const).map((mode) => (
              <button
                key={mode}
                disabled={mode === 'section' && !hasSections}
                onClick={() => {
                  setInsertDrop(null)
                  onOpenZoom(mode)
                }}
              >
                {t(ZOOM_LABEL[mode])}
              </button>
            ))}
          </div>,
        )}
        <button
          className="rb-big"
          data-keep-edit=""
          disabled={!hasDoc || (!hasSelection && !editing)}
          onMouseDown={(e) => {
            // While editing, keep the editor selection alive so the link applies to it (run-level)
            if (editing) {
              e.preventDefault()
              saveEditSelection()
            }
          }}
          onClick={onOpenLink}
          title={hasSelection || editing ? t('ribbonLinkTip') : t('ribbonLinkTipDisabled')}
        >
          <span className="rb-big-icon">
            <IconLink size={BIG} />
          </span>
          <span>{t('ribbonLink')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc || !hasSelection || editing}
          onClick={() => onCommand('action-settings')}
          data-tip={t('ribbonActionTip')}
        >
          <span className="rb-big-icon">
            <IconAction size={BIG} />
          </span>
          <span>{t('ribbonAction')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupComments')}>
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={onNewComment}
          data-tip={t('ribbonNewCommentTip')}
        >
          <span className="rb-big-icon">
            <IconComment size={BIG} />
          </span>
          <span>{t('ribbonComment')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonShapeGroupText')}
        groupId="insertText"
        collapse={fold('insertText', <IconTextBox size={BIG} />)}
      >
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onPickShape('textbox')}
          data-tip={t('ribbonInsertTextBoxTip')}
        >
          <span className="rb-big-icon">
            <IconTextBox size={BIG} />
          </span>
          <span>{t('ribbonTextBox')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={onOpenHeaderFooter}
          data-tip={t('ribbonHeaderFooterTip')}
        >
          <span className="rb-big-icon">
            <IconFooter size={BIG} />
          </span>
          <span>{t('ribbonHeaderFooter')}</span>
        </button>
        {dropBig(
          'wordart',
          <IconWordArt size={BIG} />,
          t('ribbonWordArt'),
          t('ribbonWordArtTip'),
          <div className="rb-wordart-grid">
            {WORDART_PRESETS.map((p) => (
              <button
                key={p.id}
                className="rb-wordart-cell"
                data-tip={t(p.nameKey as StringKey)}
                style={{
                  color: p.fill,
                  WebkitTextStroke: p.outline
                    ? `${wordArtStrokePx(p.outline.widthEmu)}px ${p.outline.color}`
                    : undefined,
                  fontWeight: p.bold ? 800 : 400,
                  fontStyle: p.italic ? 'italic' : undefined,
                }}
                onClick={() => {
                  setInsertDrop(null)
                  onInsertWordArt(p)
                }}
              >
                {t('ribbonWordArtPreviewChar')}
              </button>
            ))}
          </div>,
        )}
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onInsertField('datetime')}
          data-tip={t('ribbonDateTimeTip')}
          data-fit-row
        >
          <span className="rb-big-icon">
            <IconDateTime size={BIG} />
          </span>
          <span>{t('ribbonDateTime')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onInsertField('slidenum')}
          data-tip={t('ribbonSlideNumberTip')}
          data-fit-row
        >
          <span className="rb-big-icon">
            <IconPageNumber size={BIG} />
          </span>
          <span>{t('ribbonSlideNumber')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onCommand('insert-object')}
          data-tip={t('ribbonObjectTip')}
          data-fit-row
        >
          <span className="rb-big-icon">
            <IconObject size={BIG} />
          </span>
          <span>{t('ribbonObject')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupSymbols')}
        groupId="insertSymbols"
        collapse={fold('insertSymbols', <IconEquation size={BIG} />)}
      >
        {/* the press is where the caret is still in the text an equation would go into */}
        <span className="rb-drop-wrap" onMouseDownCapture={onEquationPress}>
          {dropBig(
            'equation',
            <IconEquation size={BIG} />,
            t('ribbonEquation'),
            t('ribbonEquationTip'),
            <div className="rb-menu rb-menu-wide" role="menu">
              {EQUATION_GALLERY.map((eq) => (
                <button
                  key={eq.key}
                  role="menuitem"
                  onClick={() => {
                    setInsertDrop(null)
                    onInsertEquation(eq.latex)
                  }}
                >
                  {eq.label}
                </button>
              ))}
              <div className="rb-menu-sep" />
              <button
                role="menuitem"
                onClick={() => {
                  setInsertDrop(null)
                  onOpenEquation()
                }}
              >
                {t('ribbonInsertNewEquation')}
              </button>
            </div>,
          )}
        </span>
        <button
          className="rb-big"
          disabled={!hasDoc || !editing}
          // the caret stays in the text the symbol goes into
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onCommand('insert-symbol')}
        >
          <span className="rb-big-icon">
            <IconSymbol size={BIG} />
          </span>
          <span>{t('ribbonSymbol')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupMedia')}
        groupId="insertMedia"
        collapse={{
          collapsed: collapsedGroups.includes('insertMedia'),
          open: collapseOpen === 'insertMedia',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'insertMedia' ? null : 'insertMedia'))
          },
          icon: <IconVideo size={BIG} />,
        }}
      >
        <button
          className="rb-big"
          disabled={!hasDoc}
          onClick={() => onInsertMedia('video')}
          data-tip={t('ribbonVideoTip')}
        >
          <span className="rb-big-icon">
            <IconVideo size={BIG} />
          </span>
          <span>{t('ribbonVideo')}</span>
        </button>
        {dropBig(
          'audio',
          <IconAudio size={BIG} />,
          t('ribbonAudio'),
          t('ribbonAudioTip'),
          <div className="rb-menu" role="menu">
            <button
              role="menuitem"
              onClick={() => {
                setInsertDrop(null)
                onInsertMedia('audio')
              }}
            >
              {t('ribbonAudioFromFile')}
            </button>
            <button
              role="menuitem"
              onClick={() => {
                setInsertDrop(null)
                onCommand('record-audio')
              }}
            >
              {t('ribbonRecordAudio')}
            </button>
          </div>,
        )}
        <button
          className={`rb-big ${recording ? 'active rb-recording' : ''}`}
          disabled={!hasDoc}
          onClick={onToggleScreenRecord}
          data-tip={recording ? t('ribbonStopRecTip') : t('ribbonScreenRecTip')}
        >
          <span className="rb-big-icon">
            <IconScreenRec size={BIG} />
          </span>
          <span>{recording ? t('ribbonStopRec') : t('ribbonScreenRec')}</span>
        </button>
      </Group>
    </>
  )
}
