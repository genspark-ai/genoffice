/** Home tab of the slides ribbon. Extracted from Ribbon.tsx. */
import { Fragment, useState } from 'react'
import { platformShortcuts } from '@genoffice/i18n'
import {
  ColorPicker,
  isSymbolFontFamily,
  partitionFontFamilies,
  useScrollWindow,
} from '@genoffice/ui'
import { saveEditSelection } from '../TextEditOverlay'
import { armColorInput } from '../color-input'
import { displayFontFamily } from '../konva-adapter'
import { useSystemFontFamilies } from '../system-fonts'
import { useFontCatalog } from '../font-manager'
import { parseLengthEmu } from '@genoffice/ui/measurement'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'
import {
  GensparkMark,
  IconAiBeautify,
  IconArrange,
  IconPicture,
  IconRefresh,
  IconShapes,
  IconTextBox,
  IconAiFactCheck,
  IconAiImage,
  IconAlignCenter,
  IconAlignJustify,
  IconAlignLeft,
  IconDirLtr,
  IconDirRtl,
  IconAlignRight,
  IconBullets,
  IconClearFormat,
  IconCopy,
  IconCut,
  IconFind,
  IconFormatPainter,
  IconGrowFont,
  IconIndentDec,
  IconIndentInc,
  IconColumns,
  IconLineSpacing,
  IconNewSlide,
  IconNumbered,
  IconPaste,
  IconPlayCurrent,
  IconPlayFromStart,
  IconPosition,
  IconSection,
  IconShrinkFont,
  IconSlideLayout,
  IconSubscript,
  IconSuperscript,
} from './icons'
import { IconAlignText, IconConvertSmartArt, IconTextDirection } from './icons'
import { SmartArtPreview } from './gallery-previews'
import { CONVERT_SMARTART } from '../insert-presets'
import { InsertShapeGallery } from './RibbonInsertTab'
import type { CommandId } from '../../shared/commands'
import { ARRANGE_SECTIONS } from '../commands/arrange-menu'
import { ArrangeRows } from './ArrangeMenu'
import { onMenuArrowKeys } from './RibbonSubmenu'
import type { StringKey } from '../i18n/locale'
import {
  BIG,
  STACK_ICON,
  FONT_FAMILIES,
  FONT_SIZES,
  Group,
  LayoutList,
  NewSlideMore,
  RbCaret,
  TEXT_COLORS,
  closeSiblingPanels,
  type RibbonTabCtx,
} from './ribbon-shared'
import { AlignTextMenu, TextDirectionMenu } from './ribbon-shared'
import {
  BULLET_HANG_PRESETS,
  BULLET_PRESETS,
  EXTRA_BULLET_SYMBOLS,
  NUMBER_PRESETS,
  bulletRunText,
} from '../bullet-presets'

/** The New Slide screentip shows the platform's real chord: ⇧⌘N on mac, Ctrl+M elsewhere. */
const IS_MAC = navigator.platform.toLowerCase().includes('mac')

// Off macOS the window hides the menu bar, so the entries PowerPoint keeps
// only there (slide show, format pane, find) stay on the ribbon
const MENU_BAR_VISIBLE = IS_MAC

/** what a Section menu row needs: nothing, any section in the deck, or one around the current slide */
const SECTION_ITEMS: ReadonlyArray<readonly [CommandId, StringKey, 'none' | 'any' | 'current']> = [
  ['add-section', 'ribbonAddSection', 'none'],
  ['rename-section', 'appCtxRenameSection', 'current'],
  ['remove-section', 'appCtxRemoveSection', 'current'],
  ['remove-all-sections', 'appCtxRemoveAllSections', 'any'],
  ['collapse-sections', 'appCtxCollapseAll', 'any'],
  ['expand-sections', 'appCtxExpandAll', 'any'],
]

// Symbol fonts (Wingdings & co.) render their own name as pictographs, so the
// picker shows those names in the UI font (like Word) instead of the font itself.
const fontPreviewFamily = (f: string): string | undefined =>
  isSymbolFontFamily(f) ? undefined : displayFontFamily(f)

export function RibbonHomeTab({ rb }: { rb: RibbonTabCtx }) {
  const {
    aiOpen,
    brushMode,
    arrange,
    canPaste,
    curBulletChar,
    curAlign,
    curRtl,
    textBody,
    canConvertSmartArt,
    curFontFamily,
    curFontSizeMixed,
    curFontSizePt,
    deckEmpty,
    editing,
    formatOpen,
    hasBrushFormat,
    hasDoc,
    currentInSection,
    hasSections,
    hasSelection,
    hasTextSelection,
    homeShapeControls,
    insertDrop: homeDrop,
    layouts,
    layoutSize,
    onAddSlide,
    onAddSlideWithLayout,
    onAiPreset,
    onAlign,
    onDirection,
    onCommand,
    onCopy,
    onCut,
    onElementTextColor,
    onFindReplace,
    onFontFamily,
    onFontSize,
    onFormat,
    onFormatBrushClick,
    onFormatBrushDoubleClick,
    onParagraphFormat,
    onPaste,
    onPickShape,
    onSetLayout,
    onSlideShow,
    onStrike,
    onTextColor,
    onTextToggle,
    onToggleAi,
    onToggleFormat,
    arrangeOpen,
    closePanels,
    collapseOpen,
    collapsedGroups,
    colorOpen,
    commitFontDraft,
    commitSizeDraft,
    fmtBtn,
    fontDraft,
    fontOpen,
    setFontDraft,
    lastBulletColor,
    lastColor,
    layoutOpen,
    layoutPickOpen,
    lineSpacingOpen,
    onCustomBulletColor,
    onCustomTextColor,
    paraOpen,
    setArrangeOpen,
    setCollapseOpen,
    setColorOpen,
    setFontOpen,
    setInsertDrop,
    setLastColor,
    setLayoutOpen,
    setLayoutPickOpen,
    setLineSpacingOpen,
    setParaOpen,
    setSizeDraft,
    setSizeOpen,
    setSlideShowFromStart,
    setSlideShowOpen,
    sizeDraft,
    sizeOpen,
    slideShowFromStart,
    slideShowOpen,
    t,
  } = rb
  const [hangDraft, setHangDraft] = useState('')
  // Typed-ahead font query: only what the user actually typed filters the menu
  // (opening via the caret or focusing shows the full list)
  const [fontFilter, setFontFilter] = useState('')
  const { families: allSystemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  const {
    catalog: fontCatalog,
    busy: fontBusy,
    failed: fontFailed,
    load: loadFontCatalog,
    download: downloadFont,
    installLocal: installLocalFonts,
  } = useFontCatalog()
  // Store fonts are invisible to queryLocalFonts, so installed catalog families
  // count as known even though the enumeration misses them.
  const installedCatalogFamilies = fontCatalog.filter((c) => c.installed).map((c) => c.family)
  // Candidates the machine proves absent drop out; when enumeration is
  // unavailable the full candidate list stays visible.
  const { builtin: fontFamilies, system: systemFontFamilies } = partitionFontFamilies(
    FONT_FAMILIES,
    allSystemFontFamilies,
    installedCatalogFamilies,
  )
  // Catalog families stay listed after install (store fonts are invisible to
  // queryLocalFonts). Installed ones dedupe against the built-in/system sections;
  // uninstalled ones always show here so built-in names like Noto Sans JP keep an
  // in-picker download path (the built-in row is hidden below while uninstalled).
  const catalogFonts = fontCatalog.filter(
    (c) =>
      !c.installed || (!FONT_FAMILIES.includes(c.family) && !systemFontFamilies.includes(c.family)),
  )
  const uninstalledCatalog = new Set(fontCatalog.filter((c) => !c.installed).map((c) => c.family))
  const matchesFontFilter = (f: string) =>
    !fontFilter.trim() || f.toLowerCase().includes(fontFilter.trim().toLowerCase())
  const fontMenuWindow = useScrollWindow(fontOpen)
  let fontRow = 0
  const previewAt = (f: string) =>
    fontMenuWindow.inWindow(fontRow++) ? fontPreviewFamily(f) : undefined
  // a download row has no preview but still occupies a row of the scroller
  const skipRow = () => {
    fontRow++
    return undefined
  }
  // typed in the app-wide unit (Settings ▸ General); any other unit suffix also reads
  const lengthUnit = useMeasurementUnit()
  const lengthSuffixes = unitSuffixes(t)
  const commitHangDraft = () => {
    const emu = parseLengthEmu(hangDraft, lengthUnit, lengthSuffixes)
    if (emu === null || emu < 0 || !hasSelection) return
    onParagraphFormat({ bulletHangEmu: emu })
  }
  const [symDraft, setSymDraft] = useState('')
  const commitSymDraft = () => {
    const ch = [...symDraft.trim()][0]
    if (!ch || !hasSelection) return
    onParagraphFormat({ bullet: 'char', bulletChar: ch })
  }
  const [startDraft, setStartDraft] = useState('')
  const commitStartDraft = () => {
    const n = parseInt(startDraft, 10)
    if (!Number.isInteger(n) || n < 1 || !hasSelection) return
    onParagraphFormat({ startAt: n })
  }
  const pickBulletPicture = async () => {
    const picked = await window.slidesApi.pickPictureFile()
    if (picked) onParagraphFormat({ bullet: 'blip', bulletImage: picked })
  }
  const draftKeys = (commit: () => void) => (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      commit()
    } else if (e.key === 'Escape') {
      e.preventDefault()
      e.currentTarget.blur()
    }
  }
  // a pick from the folded AI group closes its panel, like any menu
  const closeAiFold = () => {
    if (collapseOpen === 'ai') setCollapseOpen(null)
  }
  return (
    <>
      <Group
        label="Genspark AI"
        groupId="ai"
        collapse={{
          collapsed: collapsedGroups.includes('ai'),
          open: collapseOpen === 'ai',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'ai' ? null : 'ai'))
          },
          icon: <GensparkMark size={26} />,
        }}
      >
        <button
          className={`rb-big ai-entry${aiOpen ? ' active' : ''}`}
          data-tip={t('aiOpenAssistant')}
          onClick={() => {
            closeAiFold()
            onToggleAi()
          }}
        >
          <span className="rb-big-icon">
            <GensparkMark size={26} />
          </span>
          <span>Genspark AI</span>
        </button>
        <button
          className="rb-big ai-entry"
          disabled={!hasDoc || deckEmpty}
          data-tip={t('aiBeautifyBtn')}
          onClick={() => {
            closeAiFold()
            onAiPreset(t('aiBeautifyPrompt'), { slideShot: true })
          }}
        >
          <span className="rb-big-icon">
            <span className="ai-feature-icon" aria-hidden="true">
              <IconAiBeautify />
            </span>
          </span>
          <span>{t('aiBeautifyBtn')}</span>
        </button>
        <button
          className="rb-big ai-entry"
          disabled={!hasDoc || deckEmpty}
          data-tip={t('aiFactCheckBtn')}
          onClick={() => {
            closeAiFold()
            onAiPreset(t('aiFactCheckPrompt'))
          }}
        >
          <span className="rb-big-icon">
            <span className="ai-feature-icon" aria-hidden="true">
              <IconAiFactCheck />
            </span>
          </span>
          <span>{t('aiFactCheckBtn')}</span>
        </button>
        <button
          className="rb-big ai-entry"
          disabled={!hasDoc || deckEmpty}
          data-tip={t('aiImageBtn')}
          onClick={() => {
            closeAiFold()
            onAiPreset(t('aiImagePrompt'))
          }}
        >
          <span className="rb-big-icon">
            <span className="ai-feature-icon" aria-hidden="true">
              <IconAiImage />
            </span>
          </span>
          <span>{t('aiImageBtn')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupClipboard')}
        groupId="clipboard"
        collapse={{
          collapsed: collapsedGroups.includes('clipboard'),
          open: collapseOpen === 'clipboard',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'clipboard' ? null : 'clipboard'))
          },
          icon: <IconPaste size={BIG} />,
        }}
      >
        <div className="rb-drop-wrap">
          <button
            className="rb-big rb-split"
            disabled={!hasDoc || !canPaste}
            onClick={onPaste}
            data-tip={canPaste ? t('ribbonPasteTip') : t('ribbonPasteTipDisabled')}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <IconPaste size={BIG} />
              </span>
              <span
                className={`rb-caret-hit${homeDrop === 'paste' ? ' active' : ''}`}
                // the caret stays in the text being edited, which Paste Special pastes into
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  closeSiblingPanels(e, closePanels, 'insert')
                }}
                onClick={(e) => {
                  e.stopPropagation()
                  setInsertDrop((v) => (v === 'paste' ? null : 'paste'))
                }}
              >
                <RbCaret />
              </span>
            </span>
            <span>{t('ribbonPaste')}</span>
          </button>
          {homeDrop === 'paste' && (
            <div
              className="rb-drop rb-menu"
              onMouseDown={(e) => {
                e.preventDefault()
                e.stopPropagation()
              }}
            >
              <button
                onClick={() => {
                  setInsertDrop(null)
                  onPaste()
                }}
              >
                {t('ribbonPaste')}
              </button>
              <button
                onClick={() => {
                  setInsertDrop(null)
                  onCommand('paste-special')
                }}
              >
                {t('ribbonPasteSpecial')}
              </button>
            </div>
          )}
        </div>
        <div className="rb-col rb-clip-col">
          <button
            className="rb-icon"
            disabled={!hasSelection}
            onClick={onCut}
            data-tip={t('ribbonCutTip')}
            aria-label={t('ribbonCutTip')}
          >
            <IconCut size={14} />
          </button>
          <div className="rb-drop-wrap rb-clip-split">
            <button
              className="rb-icon"
              disabled={!hasSelection}
              onClick={onCopy}
              data-tip={t('ribbonCopyTip')}
              aria-label={t('ribbonCopyTip')}
            >
              <IconCopy size={14} />
            </button>
            <button
              className={`rb-icon rb-clip-caret${homeDrop === 'copy' ? ' active' : ''}`}
              disabled={!hasSelection}
              aria-label={t('appCtxCopy')}
              aria-haspopup="menu"
              onMouseDown={(e) => {
                e.preventDefault()
                e.stopPropagation()
                if (!hasSelection) return
                closeSiblingPanels(e, closePanels, 'insert')
                setInsertDrop((v) => (v === 'copy' ? null : 'copy'))
              }}
            >
              <RbCaret />
            </button>
            {homeDrop === 'copy' && (
              <div
                className="rb-drop rb-menu"
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                }}
              >
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onCopy()
                  }}
                >
                  {t('appCtxCopy')}
                </button>
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onCommand('duplicate')
                  }}
                >
                  {t('ribbonDuplicate')}
                </button>
              </div>
            )}
          </div>
          <button
            className={`rb-icon${brushMode ? ' on' : ''}`}
            disabled={!hasSelection}
            data-tip={
              !hasSelection
                ? t('ribbonBrushTipNoSelection')
                : brushMode === 'continuous'
                  ? t('ribbonBrushTipContinuous')
                  : brushMode === 'once'
                    ? t('ribbonBrushTipOnce')
                    : hasBrushFormat
                      ? t('ribbonBrushTipHasFormat')
                      : t('ribbonBrushTipDefault')
            }
            aria-label={
              !hasSelection
                ? t('ribbonBrushTipNoSelection')
                : brushMode === 'continuous'
                  ? t('ribbonBrushTipContinuous')
                  : brushMode === 'once'
                    ? t('ribbonBrushTipOnce')
                    : hasBrushFormat
                      ? t('ribbonBrushTipHasFormat')
                      : t('ribbonBrushTipDefault')
            }
            onClick={onFormatBrushClick}
            onDoubleClick={(e) => {
              e.preventDefault()
              onFormatBrushDoubleClick()
            }}
          >
            <IconFormatPainter size={14} />
          </button>
        </div>
      </Group>
      <div className="ribbon-sep" />
      {!MENU_BAR_VISIBLE && (
        <>
          <Group
            label={t('ribbonTabSlideShow')}
            groupId="homeShow"
            collapse={{
              collapsed: collapsedGroups.includes('homeShow'),
              open: collapseOpen === 'homeShow',
              onToggle: () => {
                closePanels(['collapse'])
                setCollapseOpen((v) => (v === 'homeShow' ? null : 'homeShow'))
              },
              icon: <IconPlayFromStart size={BIG} />,
            }}
          >
            <div className="rb-drop-wrap">
              <button
                className="rb-big rb-split"
                disabled={!hasDoc}
                onClick={() => onSlideShow(slideShowFromStart)}
                data-tip={t(slideShowFromStart ? 'ribbonFromBeginningTip' : 'ribbonFromCurrentTip')}
              >
                <span className="rb-big-icon">
                  <span className="rb-split-main">
                    {slideShowFromStart ? (
                      <IconPlayFromStart size={BIG} />
                    ) : (
                      <IconPlayCurrent size={BIG} />
                    )}
                  </span>
                  <span
                    className={`rb-caret-hit${slideShowOpen ? ' active' : ''}`}
                    onMouseDown={(e) => {
                      e.stopPropagation()
                      closeSiblingPanels(e, closePanels, 'slideShow')
                    }}
                    onClick={(e) => {
                      e.stopPropagation()
                      if (hasDoc) setSlideShowOpen((v) => !v)
                    }}
                  >
                    <RbCaret />
                  </span>
                </span>
                <span>{t(slideShowFromStart ? 'ribbonFromBeginning' : 'ribbonFromCurrent')}</span>
              </button>
              {slideShowOpen && (
                <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                  <button
                    onClick={() => {
                      setSlideShowOpen(false)
                      setSlideShowFromStart(true)
                      onSlideShow(true)
                    }}
                    data-tip={t('ribbonFromBeginningTip')}
                  >
                    <span className="rb-menu-glyph">
                      <IconPlayFromStart size={20} />
                    </span>
                    {t('ribbonFromBeginning')}
                  </button>
                  <button
                    onClick={() => {
                      setSlideShowOpen(false)
                      setSlideShowFromStart(false)
                      onSlideShow(false)
                    }}
                    data-tip={t('ribbonFromCurrentTip')}
                  >
                    <span className="rb-menu-glyph">
                      <IconPlayCurrent size={20} />
                    </span>
                    {t('ribbonFromCurrent')}
                  </button>
                </div>
              )}
            </div>
          </Group>
          <div className="ribbon-sep" />
        </>
      )}
      <Group
        label={t('ribbonGroupSlides')}
        groupId="slides"
        collapse={{
          collapsed: collapsedGroups.includes('slides'),
          open: collapseOpen === 'slides',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'slides' ? null : 'slides'))
          },
          icon: <IconNewSlide size={BIG} />,
        }}
      >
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
        <div className="rb-col rb-stack3">
          <div className="rb-drop-wrap">
            <button
              className={`rb-small ${layoutPickOpen ? 'active' : ''}`}
              disabled={!hasDoc}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'layoutPick')
              }}
              onClick={() => setLayoutPickOpen((v) => !v)}
              data-tip={t('ribbonLayoutTip')}
              aria-label={t('ribbonLayout')}
            >
              <IconSlideLayout size={STACK_ICON} />
              <span>{t('ribbonLayout')}</span>
              <RbCaret />
            </button>
            {layoutPickOpen && (
              <div className="rb-drop rb-layout-drop" onMouseDown={(e) => e.stopPropagation()}>
                <div className="rb-drop-title">{t('ribbonChooseLayoutChange')}</div>
                <LayoutList
                  layouts={layouts}
                  size={layoutSize}
                  onPick={(path) => {
                    setLayoutPickOpen(false)
                    onSetLayout(path)
                  }}
                />
              </div>
            )}
          </div>
          <button
            className="rb-small"
            disabled={!hasDoc}
            onClick={() => onCommand('reset-slide')}
            data-tip={t('appCtxResetSlide')}
            aria-label={t('ribbonReset')}
          >
            <IconRefresh size={STACK_ICON} />
            <span>{t('ribbonReset')}</span>
          </button>
          <div className="rb-drop-wrap">
            <button
              className={`rb-small ${homeDrop === 'section' ? 'active' : ''}`}
              disabled={!hasDoc}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'insert')
              }}
              onClick={() => setInsertDrop((v) => (v === 'section' ? null : 'section'))}
              data-tip={t('ribbonAddSectionTip')}
              aria-label={t('ribbonSection')}
            >
              <IconSection size={STACK_ICON} />
              <span>{t('ribbonSection')}</span>
              <RbCaret />
            </button>
            {homeDrop === 'section' && (
              <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                {SECTION_ITEMS.map(([cmd, labelKey, needs]) => (
                  <button
                    key={cmd}
                    disabled={
                      needs === 'current' ? !currentInSection : needs === 'any' && !hasSections
                    }
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand(cmd)
                    }}
                  >
                    {t(labelKey)}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupFont')}
        groupId="font"
        collapse={{
          collapsed: collapsedGroups.includes('font'),
          open: collapseOpen === 'font',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'font' ? null : 'font'))
          },
          icon: <IconGrowFont size={BIG} />,
        }}
      >
        <div className="rb-col">
          <div className="rb-row">
            <div className="rb-drop-wrap">
              <div
                className={`rb-font-btn rb-font-name rb-size-combo ${fontOpen ? 'active' : ''}${
                  !editing && !hasTextSelection ? ' rb-combo-disabled' : ''
                }`}
              >
                {/* Editable font field (combobox): any font name, Enter applies.
                    Same selection dance as the size combobox */}
                <input
                  className="rb-size-input rb-font-input"
                  data-keep-edit=""
                  disabled={!editing && !hasTextSelection}
                  data-tip={
                    editing || hasTextSelection ? t('ribbonGroupFont') : t('ribbonFontTipDisabled')
                  }
                  value={fontDraft ?? curFontFamily ?? ''}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    if (editing) saveEditSelection()
                  }}
                  onFocus={(e) => {
                    setFontDraft(curFontFamily ?? '')
                    setFontFilter('')
                    e.target.select()
                  }}
                  onChange={(e) => {
                    setFontDraft(e.target.value)
                    setFontFilter(e.target.value)
                    // Ribbon menus are mutually exclusive: close any open sibling
                    // popup (size/color/...) before opening the font list — but not
                    // the folded group's panel this input sits in
                    closePanels(
                      e.target.closest('.rb-drop') ? ['font', 'collapse', 'para'] : ['font'],
                    )
                    loadSystemFonts()
                    loadFontCatalog()
                    setFontOpen(true)
                  }}
                  onBlur={() => {
                    setFontDraft(null)
                    setFontFilter('')
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault()
                      commitFontDraft()
                      e.currentTarget.blur()
                    } else if (e.key === 'Escape') {
                      e.preventDefault()
                      e.currentTarget.blur()
                    }
                  }}
                />
                <button
                  className="rb-size-caret"
                  disabled={!editing && !hasTextSelection}
                  data-tip={
                    editing || hasTextSelection ? t('ribbonGroupFont') : t('ribbonFontTipDisabled')
                  }
                  aria-label={
                    editing || hasTextSelection ? t('ribbonGroupFont') : t('ribbonFontTipDisabled')
                  }
                  onMouseDown={(e) => {
                    e.preventDefault()
                    e.stopPropagation()
                    if (editing || hasTextSelection) {
                      closeSiblingPanels(e, closePanels, 'font')
                      setFontFilter('')
                      if (!fontOpen) {
                        loadSystemFonts()
                        loadFontCatalog()
                      }
                      setFontOpen((v) => !v)
                    }
                  }}
                >
                  <RbCaret />
                </button>
              </div>
              {fontOpen && (
                <div
                  className="rb-drop rb-menu rb-menu-scroll rb-font-menu"
                  ref={fontMenuWindow.ref}
                  onScroll={fontMenuWindow.onScroll}
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  {(curFontFamily &&
                  !fontFamilies.includes(curFontFamily) &&
                  !systemFontFamilies.includes(curFontFamily)
                    ? [curFontFamily, ...fontFamilies]
                    : fontFamilies
                  )
                    .filter(matchesFontFilter)
                    // Built-in names that are uninstalled catalog fonts render in the
                    // downloadable section instead (apply-only would set a missing font)
                    .filter((f) => f === curFontFamily || !uninstalledCatalog.has(f))
                    .map((f) => (
                      <button
                        key={f}
                        className={f === curFontFamily ? 'on' : ''}
                        style={{ fontFamily: previewAt(f) }}
                        onMouseDown={(e) => {
                          e.preventDefault()
                          onFontFamily(f)
                          setFontOpen(false)
                        }}
                      >
                        {f}
                      </button>
                    ))}
                  {systemFontFamilies.some(matchesFontFilter) && (
                    <>
                      <div className="rb-menu-group-label">{t('ribbonFontsSystem')}</div>
                      {systemFontFamilies.filter(matchesFontFilter).map((f) => (
                        <button
                          key={f}
                          className={f === curFontFamily ? 'on' : ''}
                          style={{ fontFamily: previewAt(f) }}
                          onMouseDown={(e) => {
                            e.preventDefault()
                            onFontFamily(f)
                            setFontOpen(false)
                          }}
                        >
                          {f}
                        </button>
                      ))}
                    </>
                  )}
                  {catalogFonts.some((c) => matchesFontFilter(c.family)) && (
                    <>
                      <div className="rb-menu-group-label">{t('ribbonFontsDownloadable')}</div>
                      {catalogFonts
                        .filter((c) => matchesFontFilter(c.family))
                        .map((c) =>
                          c.installed ? (
                            <button
                              key={c.family}
                              className={c.family === curFontFamily ? 'on' : ''}
                              style={{ fontFamily: previewAt(c.family) }}
                              onMouseDown={(e) => {
                                e.preventDefault()
                                onFontFamily(c.family)
                                setFontOpen(false)
                              }}
                            >
                              {c.family}
                            </button>
                          ) : (
                            <button
                              key={c.family}
                              className="rb-font-download"
                              style={{ fontFamily: skipRow() }}
                              disabled={fontBusy.has(c.family)}
                              onMouseDown={(e) => {
                                e.preventDefault()
                                void downloadFont(c.family).then((ok) => {
                                  if (ok) {
                                    onFontFamily(c.family)
                                    setFontOpen(false)
                                  }
                                })
                              }}
                            >
                              {c.family}
                              <span className="rb-font-download-tag">
                                {fontBusy.has(c.family)
                                  ? t('ribbonFontDownloading')
                                  : fontFailed.has(c.family)
                                    ? t('ribbonFontDownloadFailed')
                                    : '⤓'}
                              </span>
                            </button>
                          ),
                        )}
                    </>
                  )}
                  <button
                    className="rb-font-install-local"
                    onMouseDown={(e) => {
                      e.preventDefault()
                      void installLocalFonts().then((families) => {
                        if (families.length === 1) onFontFamily(families[0]!)
                        if (families.length) setFontOpen(false)
                      })
                    }}
                  >
                    {t('ribbonFontInstallLocal')}
                  </button>
                </div>
              )}
            </div>
            <div className="rb-drop-wrap">
              <div
                className={`rb-font-btn rb-font-size rb-size-combo ${sizeOpen ? 'active' : ''}${
                  !editing && !hasTextSelection ? ' rb-combo-disabled' : ''
                }`}
              >
                {/* Editable size field (combobox): any positive pt value, Enter applies.
                          data-keep-edit: focusing it doesn't commit the text edit; the saved selection
                          is restored on apply so the size hits the selection */}
                <input
                  className="rb-size-input"
                  data-keep-edit=""
                  disabled={!editing && !hasTextSelection}
                  data-tip={
                    editing || hasTextSelection
                      ? t('ribbonFontSizeTip')
                      : t('ribbonFontSizeTipDisabled')
                  }
                  value={
                    sizeDraft ??
                    (curFontSizePt != null ? `${curFontSizePt}${curFontSizeMixed ? '+' : ''}` : '')
                  }
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    if (editing) saveEditSelection()
                  }}
                  onFocus={(e) => {
                    setSizeDraft(curFontSizePt != null ? String(curFontSizePt) : '')
                    e.target.select()
                  }}
                  onChange={(e) => setSizeDraft(e.target.value)}
                  onBlur={() => setSizeDraft(null)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault()
                      commitSizeDraft()
                      e.currentTarget.blur()
                    } else if (e.key === 'Escape') {
                      e.preventDefault()
                      e.currentTarget.blur()
                    }
                  }}
                />
                <button
                  className="rb-size-caret"
                  disabled={!editing && !hasTextSelection}
                  data-tip={t('ribbonFontSizeTip')}
                  aria-label={t('ribbonFontSizeTip')}
                  onMouseDown={(e) => {
                    e.preventDefault()
                    e.stopPropagation()
                    if (editing || hasTextSelection) {
                      closeSiblingPanels(e, closePanels, 'size')
                      setSizeOpen((v) => !v)
                    }
                  }}
                >
                  <RbCaret />
                </button>
              </div>
              {sizeOpen && (
                <div
                  className="rb-drop rb-menu rb-menu-scroll rb-size-menu"
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  {FONT_SIZES.map((s) => (
                    <button
                      key={s}
                      className={s === curFontSizePt ? 'on' : ''}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        onFontSize(s)
                        setSizeOpen(false)
                      }}
                    >
                      {s}
                    </button>
                  ))}
                </div>
              )}
            </div>
            {fmtBtn('fontSizeUp', <IconGrowFont size={18} />, t('ribbonGrowFont'))}
            {fmtBtn('fontSizeDown', <IconShrinkFont size={18} />, t('ribbonShrinkFont'))}
            {fmtBtn(
              'removeFormat',
              <IconClearFormat size={18} />,
              t('ribbonClearFormatting'),
              'rb-push-right',
            )}
          </div>
          <div className="rb-row">
            {(
              [
                ['bold', <b key="b">B</b>, t('ribbonBold')],
                ['italic', <i key="i">I</i>, t('ribbonItalic')],
                ['underline', <u key="u">U</u>, t('ribbonUnderline')],
              ] as const
            ).map(([kind, label, title]) => (
              <button
                key={kind}
                className="rb-icon"
                disabled={!editing && !hasSelection}
                data-tip={title}
                aria-label={title}
                onMouseDown={(e) => {
                  e.preventDefault()
                  // While editing change the selection; with only elements selected toggle the whole box
                  if (editing) onFormat(kind)
                  else if (hasSelection) onTextToggle(kind)
                }}
              >
                {label}
              </button>
            ))}
            <button
              className="rb-icon"
              disabled={!editing && !hasSelection}
              data-tip={t('ribbonStrikethrough')}
              onMouseDown={(e) => {
                e.preventDefault()
                if (editing) onFormat('strikeThrough')
                else if (hasSelection) onStrike()
              }}
            >
              <s>ab</s>
            </button>
            {fmtBtn('superscript', <IconSuperscript size={18} />, t('ribbonSuperscript'))}
            {fmtBtn('subscript', <IconSubscript size={18} />, t('ribbonSubscript'))}
            <span className="rb-mini-sep" />
            <div className="rb-drop-wrap">
              <button
                className="rb-icon"
                disabled={!editing && !hasSelection}
                data-tip={t('ribbonFontColor')}
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  if (editing || hasSelection) {
                    closeSiblingPanels(e, closePanels, 'color')
                    setColorOpen((v) => !v)
                  }
                }}
              >
                <span className="rb-font-color">
                  A<span className="rb-color-underbar" style={{ background: lastColor }} />
                </span>
                <span className="rb-font-caret">
                  <RbCaret />
                </span>
              </button>
              {colorOpen && (
                /* data-keep-edit: interacting with the palette (incl. the native
                   More Colors picker) must not commit the text edit */
                <div
                  className="rb-color-pop"
                  data-keep-edit=""
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  <ColorPicker
                    value={lastColor}
                    strings={{
                      themeColors: t('ribbonThemeColorsSection'),
                      standardColors: t('ribbonStandardColors'),
                      moreColors: t('ribbonMoreColors'),
                    }}
                    onPick={(hex, theme) => {
                      if (!hex) return
                      setLastColor(hex)
                      if (editing) onTextColor(hex, theme)
                      else onElementTextColor(hex, theme)
                      setColorOpen(false)
                    }}
                    moreInputProps={{
                      onPointerDown: (e) => {
                        armColorInput(e.currentTarget)
                        if (editing) saveEditSelection()
                      },
                      // debounced apply + selection restore (native picker fires
                      // onChange continuously while dragging)
                      onChange: (e) => onCustomTextColor(e.currentTarget.value),
                    }}
                  />
                </div>
              )}
            </div>
          </div>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupParagraph')}>
        <div className="rb-drop-wrap">
          <button
            className={`rb-big ${paraOpen ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonGroupParagraph')}
            data-keep-edit=""
            onMouseDown={(e) => {
              e.stopPropagation()
              closeSiblingPanels(e, closePanels, 'para')
              if (editing) saveEditSelection()
            }}
            onClick={() => setParaOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <IconAlignLeft size={BIG} />
              <RbCaret />
            </span>
            <span>{t('ribbonGroupParagraph')}</span>
          </button>
          {paraOpen && (
            <div
              className="rb-drop rb-para-drop"
              data-keep-edit=""
              onMouseDown={(e) => e.stopPropagation()}
            >
              <div className="rb-col">
                <div className="rb-row">
                  <button
                    className="rb-icon"
                    disabled={!hasSelection}
                    data-tip={t('ribbonBullets')}
                    aria-label={t('ribbonBullets')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) onParagraphFormat({ bullet: 'char' })
                    }}
                  >
                    <IconBullets size={20} />
                  </button>
                  <button
                    className="rb-icon"
                    disabled={!hasSelection}
                    data-tip={t('ribbonNumbering')}
                    aria-label={t('ribbonNumbering')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) onParagraphFormat({ bullet: 'number' })
                    }}
                  >
                    <IconNumbered size={20} />
                  </button>
                  <button
                    className="rb-icon"
                    disabled={!hasSelection}
                    data-tip={t('ribbonIndentDec')}
                    aria-label={t('ribbonIndentDec')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) onParagraphFormat({ indentDelta: -1 })
                    }}
                  >
                    <IconIndentDec size={20} />
                  </button>
                  <button
                    className="rb-icon"
                    disabled={!hasSelection}
                    data-tip={t('ribbonIndentInc')}
                    aria-label={t('ribbonIndentInc')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) onParagraphFormat({ indentDelta: 1 })
                    }}
                  >
                    <IconIndentInc size={20} />
                  </button>
                </div>
                <div className="rb-para-label">{t('ribbonBulletChar')}</div>
                <div className="rb-bullet-grid">
                  <button
                    className={`rb-bullet-tile rb-bullet-tile-none ${curBulletChar === '' ? 'on' : ''}`}
                    disabled={!hasSelection}
                    data-tip={t('ribbonNone')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) onParagraphFormat({ bullet: 'none' })
                    }}
                  >
                    {t('ribbonNone')}
                  </button>
                  {BULLET_PRESETS.map((p) => (
                    <button
                      key={p.glyph}
                      className={`rb-bullet-tile ${curBulletChar === bulletRunText(p.char, p.font) ? 'on' : ''}`}
                      disabled={!hasSelection}
                      data-tip={t('ribbonBulletChar')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection)
                          onParagraphFormat({
                            bullet: 'char',
                            bulletChar: p.char,
                            bulletFont: p.font,
                          })
                      }}
                    >
                      {[0, 1, 2].map((i) => (
                        <span key={i} className="rb-bullet-tile-row">
                          <span className="rb-bullet-tile-glyph">{p.glyph}</span>
                          <span className="rb-bullet-tile-bar" />
                        </span>
                      ))}
                    </button>
                  ))}
                </div>
                <div className="rb-row rb-bullet-custom">
                  {EXTRA_BULLET_SYMBOLS.map((ch) => (
                    <button
                      key={ch}
                      className={`rb-bullet-sym ${curBulletChar === ch ? 'on' : ''}`}
                      disabled={!hasSelection}
                      data-tip={t('ribbonBulletCustom')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection) onParagraphFormat({ bullet: 'char', bulletChar: ch })
                      }}
                    >
                      {ch}
                    </button>
                  ))}
                  <input
                    className="rb-bullet-hang rb-bullet-sym-input"
                    disabled={!hasSelection}
                    data-tip={t('ribbonBulletCustomTip')}
                    placeholder={t('ribbonBulletCustom')}
                    value={symDraft}
                    onMouseDown={(e) => e.stopPropagation()}
                    onChange={(e) => setSymDraft(e.target.value)}
                    onKeyDown={draftKeys(commitSymDraft)}
                  />
                  <button
                    className={`rb-bullet-hang ${curBulletChar === '#img' ? 'on' : ''}`}
                    disabled={!hasSelection}
                    data-tip={t('ribbonBulletPicture')}
                    onMouseDown={(e) => {
                      e.preventDefault()
                      if (hasSelection) void pickBulletPicture()
                    }}
                  >
                    {t('ribbonBulletPicture')}
                  </button>
                </div>
                <div className="rb-para-label">{t('ribbonNumberStyle')}</div>
                <div className="rb-bullet-grid">
                  {NUMBER_PRESETS.map((p) => (
                    <button
                      key={p.numType}
                      className={`rb-bullet-tile ${curBulletChar === `#num:${p.numType}` ? 'on' : ''}`}
                      disabled={!hasSelection}
                      data-tip={t('ribbonNumberStyle')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection)
                          onParagraphFormat({ bullet: 'number', numType: p.numType })
                      }}
                    >
                      {p.sample.map((s, i) => (
                        <span key={i} className="rb-bullet-tile-row">
                          <span className="rb-bullet-tile-glyph rb-bullet-tile-num">{s}</span>
                          <span className="rb-bullet-tile-bar" />
                        </span>
                      ))}
                    </button>
                  ))}
                  <input
                    className="rb-bullet-hang rb-bullet-start-input"
                    type="number"
                    min={1}
                    disabled={!hasSelection}
                    data-tip={t('ribbonNumberStartAtTip')}
                    placeholder={t('ribbonNumberStartAt')}
                    value={startDraft}
                    onMouseDown={(e) => e.stopPropagation()}
                    onChange={(e) => setStartDraft(e.target.value)}
                    onKeyDown={draftKeys(commitStartDraft)}
                  />
                </div>
                <div className="rb-para-label">{t('ribbonBulletHang')}</div>
                <div className="rb-row">
                  {BULLET_HANG_PRESETS.map(([key, emu]) => (
                    <button
                      key={key}
                      className="rb-bullet-hang"
                      disabled={!hasSelection}
                      data-tip={t('ribbonBulletHang')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection) onParagraphFormat({ bulletHangEmu: emu })
                      }}
                    >
                      {t(key)}
                    </button>
                  ))}
                  <input
                    className="rb-bullet-hang rb-bullet-hang-input"
                    disabled={!hasSelection}
                    data-tip={t('ribbonBulletHangCustomTip', {
                      unit: lengthSuffixes[lengthUnit],
                    })}
                    placeholder={lengthSuffixes[lengthUnit]}
                    value={hangDraft}
                    onMouseDown={(e) => e.stopPropagation()}
                    onChange={(e) => setHangDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') {
                        e.preventDefault()
                        commitHangDraft()
                      } else if (e.key === 'Escape') {
                        e.preventDefault()
                        e.currentTarget.blur()
                      }
                    }}
                  />
                </div>
                <div className="rb-para-label">{t('ribbonBulletSize')}</div>
                <div className="rb-row">
                  {[75, 90, 100, 125, 150].map((pct) => (
                    <button
                      key={pct}
                      className="rb-bullet-hang"
                      disabled={!hasSelection}
                      data-tip={t('ribbonBulletSize')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection) onParagraphFormat({ bulletSizePct: pct })
                      }}
                    >
                      {pct}%
                    </button>
                  ))}
                </div>
                <div className="rb-para-label">{t('ribbonBulletColor')}</div>
                <div className="rb-row rb-bullet-colors">
                  {TEXT_COLORS.map((c) => (
                    <button
                      key={c}
                      className="rb-swatch"
                      style={{ background: c }}
                      disabled={!hasSelection}
                      data-tip={c}
                      aria-label={c}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (hasSelection) onParagraphFormat({ bulletColor: c })
                      }}
                    />
                  ))}
                  <label
                    className="rb-color-more rb-bullet-color-more"
                    data-tip={t('ribbonMoreColors')}
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <input
                      type="color"
                      value={lastBulletColor}
                      onPointerDown={(e) => armColorInput(e.currentTarget)}
                      onChange={(e) => {
                        if (hasSelection) onCustomBulletColor(e.target.value)
                      }}
                    />
                    {t('ribbonMoreColors')}
                  </label>
                </div>
                <div className="rb-row">
                  {(
                    [
                      ['left', <IconAlignLeft key="l" size={20} />, t('ribbonAlignLeft')],
                      ['center', <IconAlignCenter key="c" size={20} />, t('ribbonAlignCenter')],
                      ['right', <IconAlignRight key="r" size={20} />, t('ribbonAlignRight')],
                      ['justify', <IconAlignJustify key="j" size={20} />, t('ribbonAlignJustify')],
                    ] as const
                  ).map(([align, icon, label]) => (
                    <button
                      key={align}
                      className={`rb-icon ${curAlign === align ? 'active' : ''}`}
                      disabled={!editing && !hasSelection}
                      data-tip={label}
                      aria-label={label}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (editing || hasSelection) onAlign(align)
                      }}
                    >
                      {icon}
                    </button>
                  ))}
                  <span className="rb-mini-sep" />
                  {(
                    [
                      [false, <IconDirLtr key="ltr" size={20} />, t('ribbonDirLtr')],
                      [true, <IconDirRtl key="rtl" size={20} />, t('ribbonDirRtl')],
                    ] as const
                  ).map(([rtl, icon, label]) => (
                    <button
                      key={rtl ? 'rtl' : 'ltr'}
                      className={`rb-icon ${curRtl === rtl ? 'active' : ''}`}
                      disabled={!editing && !hasSelection}
                      data-tip={label}
                      aria-label={label}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        if (editing || hasSelection) onDirection(rtl)
                      }}
                    >
                      {icon}
                    </button>
                  ))}
                  <span className="rb-mini-sep" />
                  <div className="rb-drop-wrap">
                    <button
                      className={`rb-icon ${lineSpacingOpen ? 'active' : ''}`}
                      disabled={!hasSelection}
                      data-tip={t('ribbonLineSpacing')}
                      aria-label={t('ribbonLineSpacing')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        e.stopPropagation()
                        if (hasSelection) {
                          closeSiblingPanels(e, closePanels, 'lineSpacing')
                          setLineSpacingOpen((v) => !v)
                        }
                      }}
                    >
                      <IconLineSpacing size={20} />
                    </button>
                    {lineSpacingOpen && (
                      <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                        {(
                          [
                            [100, '1.0'],
                            [115, '1.15'],
                            [150, '1.5'],
                            [200, '2.0'],
                            [250, '2.5'],
                            [300, '3.0'],
                          ] as const
                        ).map(([pct, label]) => (
                          <button
                            key={pct}
                            onMouseDown={(e) => {
                              e.preventDefault()
                              onParagraphFormat({ lineSpacingPct: pct })
                              setLineSpacingOpen(false)
                            }}
                          >
                            {label}
                          </button>
                        ))}
                        <div className="rb-menu-sep" />
                        {/* free pt values: the op plumbing has carried
                            spaceBeforePt/spaceAfterPt all along */}
                        {(
                          [
                            ['ribbonSpaceBefore', 'spaceBeforePt'],
                            ['ribbonSpaceAfter', 'spaceAfterPt'],
                          ] as const
                        ).map(([labelKey, field]) => (
                          <label key={field} className="rb-menu-input">
                            <span>{t(labelKey)}</span>
                            <input
                              type="text"
                              inputMode="decimal"
                              placeholder="pt"
                              aria-label={t(labelKey)}
                              onMouseDown={() => {
                                if (editing) saveEditSelection()
                              }}
                              onKeyDown={(e) => {
                                if (e.key !== 'Enter') return
                                const pt = Number(e.currentTarget.value.trim().replace(',', '.'))
                                if (!Number.isFinite(pt) || pt < 0 || pt > 500) return
                                onParagraphFormat({ [field]: pt })
                                setLineSpacingOpen(false)
                              }}
                            />
                          </label>
                        ))}
                      </div>
                    )}
                  </div>
                  <div className="rb-drop-wrap">
                    <button
                      className={`rb-icon ${homeDrop === 'columns' ? 'active' : ''}`}
                      disabled={!hasSelection}
                      data-tip={t('ribbonTdColumns')}
                      aria-label={t('ribbonTdColumns')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        e.stopPropagation()
                        if (!hasSelection) return
                        closeSiblingPanels(e, closePanels, 'insert')
                        setInsertDrop((v) => (v === 'columns' ? null : 'columns'))
                      }}
                    >
                      <IconColumns size={20} />
                    </button>
                    {homeDrop === 'columns' && (
                      <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                        {(
                          [
                            ['1', 'ribbonTdColOne'],
                            ['2', 'ribbonTdColTwo'],
                            ['3', 'ribbonTdColThree'],
                          ] as const
                        ).map(([count, labelKey]) => (
                          <button
                            key={count}
                            onMouseDown={(e) => {
                              e.preventDefault()
                              setInsertDrop(null)
                              onCommand('columns', count)
                            }}
                          >
                            {t(labelKey)}
                          </button>
                        ))}
                        <div className="rb-menu-sep" />
                        <button
                          onMouseDown={(e) => {
                            e.preventDefault()
                            setInsertDrop(null)
                            onCommand('columns-dialog')
                          }}
                        >
                          {t('ribbonTdMoreColumns')}
                        </button>
                      </div>
                    )}
                  </div>
                  {(
                    [
                      [
                        'textDirection',
                        'ribbonTextDirection',
                        <IconTextDirection key="d" size={20} />,
                      ],
                      ['alignText', 'ribbonAlignText', <IconAlignText key="a" size={20} />],
                    ] as const
                  ).map(([key, labelKey, icon]) => {
                    const pick = (payload: string) => {
                      setInsertDrop(null)
                      // the pane it opens sits under this panel
                      if (payload === 'options') setParaOpen(false)
                      onCommand(key === 'textDirection' ? 'text-direction' : 'text-anchor', payload)
                    }
                    return (
                      <div key={key} className="rb-drop-wrap">
                        <button
                          className={`rb-icon ${homeDrop === key ? 'active' : ''}`}
                          disabled={!textBody?.has}
                          data-tip={t(labelKey)}
                          aria-label={t(labelKey)}
                          onMouseDown={(e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            if (!textBody?.has) return
                            closeSiblingPanels(e, closePanels, 'insert')
                            setInsertDrop((v) => (v === key ? null : key))
                          }}
                        >
                          {icon}
                        </button>
                        {homeDrop === key && (
                          <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                            {key === 'textDirection' ? (
                              <TextDirectionMenu vert={textBody?.vert ?? null} onPick={pick} />
                            ) : (
                              <AlignTextMenu anchor={textBody?.anchor ?? null} onPick={pick} />
                            )}
                          </div>
                        )}
                      </div>
                    )
                  })}
                  <div className="rb-drop-wrap">
                    <button
                      className={`rb-icon ${homeDrop === 'convertSmartArt' ? 'active' : ''}`}
                      disabled={!canConvertSmartArt}
                      data-tip={t('ribbonConvertToSmartArt')}
                      aria-label={t('ribbonConvertToSmartArt')}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        e.stopPropagation()
                        if (!canConvertSmartArt) return
                        closeSiblingPanels(e, closePanels, 'insert')
                        setInsertDrop((v) => (v === 'convertSmartArt' ? null : 'convertSmartArt'))
                      }}
                    >
                      <IconConvertSmartArt size={20} />
                    </button>
                    {homeDrop === 'convertSmartArt' && (
                      <div
                        className="rb-drop rb-menu rb-menu-wide rb-convert-smartart"
                        onMouseDown={(e) => e.stopPropagation()}
                      >
                        {CONVERT_SMARTART.map((def) => (
                          <button
                            key={def.layout}
                            data-layout={def.layout}
                            onMouseDown={(e) => {
                              e.preventDefault()
                              setInsertDrop(null)
                              setParaOpen(false)
                              onCommand('convert-to-smartart', def.layout)
                            }}
                          >
                            <span className="rb-menu-glyph rb-menu-thumb">
                              <SmartArtPreview layout={def.layout} width={40} />
                            </span>
                            {t(def.key)}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonInsert')}
        groupId="homeInsert"
        collapse={{
          collapsed: collapsedGroups.includes('homeInsert'),
          open: collapseOpen === 'homeInsert',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'homeInsert' ? null : 'homeInsert'))
          },
          icon: <IconShapes size={BIG} />,
        }}
      >
        <div className="rb-col rb-stack3">
          <button
            className="rb-small"
            disabled={!hasDoc}
            onClick={() => onCommand('insert-picture')}
            data-tip={t('ribbonPictureTip')}
            aria-label={t('ribbonPicture')}
          >
            <IconPicture size={STACK_ICON} />
            <span>{t('ribbonPicture')}</span>
          </button>
          <div className="rb-drop-wrap">
            <button
              className={`rb-small ${homeDrop === 'shapes' ? 'active' : ''}`}
              disabled={!hasDoc}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'insert')
              }}
              onClick={() => setInsertDrop((v) => (v === 'shapes' ? null : 'shapes'))}
              data-tip={t('ribbonShapesTip')}
              aria-label={t('ribbonShapes')}
            >
              <IconShapes size={STACK_ICON} />
              <span>{t('ribbonShapes')}</span>
              <RbCaret />
            </button>
            {homeDrop === 'shapes' && (
              <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                <InsertShapeGallery
                  onPick={(kind) => {
                    setInsertDrop(null)
                    onPickShape(kind)
                  }}
                />
              </div>
            )}
          </div>
          <button
            className="rb-small"
            disabled={!hasDoc}
            onClick={() => onCommand('insert-text-box')}
            data-tip={t('ribbonInsertTextBoxTip')}
            aria-label={t('ribbonTextBox')}
          >
            <IconTextBox size={STACK_ICON} />
            <span>{t('ribbonTextBox')}</span>
          </button>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group
        label={t('ribbonGroupDrawing')}
        groupId="drawing"
        collapse={{
          collapsed: collapsedGroups.includes('drawing'),
          open: collapseOpen === 'drawing',
          onToggle: () => {
            closePanels(['collapse'])
            setCollapseOpen((v) => (v === 'drawing' ? null : 'drawing'))
          },
          icon: <IconArrange size={BIG} />,
        }}
      >
        <div className="rb-drop-wrap">
          <button
            className={`rb-big ${arrangeOpen ? 'active' : ''}`}
            disabled={!hasDoc}
            data-tip={t('ribbonAlignMenuTip')}
            onMouseDown={(e) => {
              e.stopPropagation()
              closeSiblingPanels(e, closePanels, 'arrange')
            }}
            onClick={() => setArrangeOpen((v) => !v)}
          >
            <span className="rb-big-icon">
              <IconArrange size={BIG} />
              <RbCaret />
            </span>
            <span>{t('ribbonGroupArrange')}</span>
          </button>
          {arrangeOpen && (
            <div
              className="rb-drop rb-menu rb-menu-wide rb-arrange-menu"
              data-rb-menu=""
              onKeyDown={onMenuArrowKeys}
              onMouseDown={(e) => e.stopPropagation()}
            >
              {ARRANGE_SECTIONS.map((section, si) => (
                <Fragment key={si}>
                  {section.title && <div className="rb-drop-title">{t(section.title)}</div>}
                  <ArrangeRows
                    rows={section.rows}
                    state={arrange}
                    onRun={(cmd, payload) => {
                      setArrangeOpen(false)
                      onCommand(cmd, payload)
                    }}
                  />
                </Fragment>
              ))}
            </div>
          )}
        </div>
        <div className="rb-col rb-stack3">{homeShapeControls}</div>
      </Group>
      {!MENU_BAR_VISIBLE && (
        <>
          <div className="ribbon-sep" />
          <Group
            label={t('ribbonGroupEditing')}
            groupId="homeEditing"
            collapse={{
              collapsed: collapsedGroups.includes('homeEditing'),
              open: collapseOpen === 'homeEditing',
              onToggle: () => {
                closePanels(['collapse'])
                setCollapseOpen((v) => (v === 'homeEditing' ? null : 'homeEditing'))
              },
              icon: <IconFind size={BIG} />,
            }}
          >
            <button
              className={`rb-big ${formatOpen ? 'active' : ''}`}
              disabled={!hasDoc}
              onClick={onToggleFormat}
              data-tip={t('ribbonFormatPaneTip')}
            >
              <span className="rb-big-icon">
                <IconPosition size={BIG} />
              </span>
              <span>{t('ribbonFormatPane')}</span>
            </button>
            <div className="ribbon-sep" />
            <button
              className="rb-big"
              disabled={!hasDoc}
              onClick={onFindReplace}
              data-tip={platformShortcuts('⌘F')}
            >
              <span className="rb-big-icon">
                <IconFind size={BIG} />
              </span>
              <span>{t('ribbonFindReplace')}</span>
            </button>
          </Group>
        </>
      )}
    </>
  )
}
