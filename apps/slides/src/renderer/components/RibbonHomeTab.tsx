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
  IconAiFactCheck,
  IconAiImage,
  IconAiNarratedVideo,
  IconAiShortFilm,
} from './icons'
import { Fl, Og, Sg, GLYPH_ROW, FL_SMALL } from './ribbon-glyphs'
import { SmartArtTiles } from './tile-galleries'
import { CONVERT_SMARTART } from '../insert-presets'
import { InsertShapeGallery } from './RibbonInsertTab'
import type { CommandId } from '../../shared/commands'
import { ARRANGE_SECTIONS } from '../commands/arrange-menu'
import { ArrangeRows } from './ArrangeMenu'
import { onMenuArrowKeys } from './RibbonSubmenu'
import { MenuPreview, Mg, type RowGlyphName } from './menu-glyphs'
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
const SECTION_GLYPHS: Partial<Record<CommandId, RowGlyphName>> = {
  'add-section': 'sectionAdd',
  'rename-section': 'sectionRename',
  'remove-section': 'sectionRemove',
  'remove-all-sections': 'sectionRemoveAll',
  'collapse-sections': 'sectionCollapse',
  'expand-sections': 'sectionExpand',
}
/** the rows that open a new block of the Section menu */
const SECTION_BLOCKS: ReadonlySet<CommandId> = new Set(['remove-section', 'collapse-sections'])

// Symbol fonts (Wingdings & co.) render their own name as pictographs, so the
// picker shows those names in the UI font (like Word) instead of the font itself.
const fontPreviewFamily = (f: string): string | undefined =>
  isSymbolFontFamily(f) ? undefined : displayFontFamily(f)

/**
 * Genspark on a card of its own beside the band, on every tab: one split button
 * as in Docs, the glyph half opens and closes the assistant, the ⌄ lists the
 * one-click AI actions
 */
export function RibbonAiCard({ rb, locked }: { rb: RibbonTabCtx; locked: boolean | undefined }) {
  const {
    aiOpen,
    deckEmpty,
    hasDoc,
    insertDrop: homeDrop,
    onAiPreset,
    onNarrGenerate,
    onFilm,
    onToggleAi,
    closePanels,
    setInsertDrop,
    t,
  } = rb
  return (
    <div className="ribbon-body ribbon-ai-card" inert={locked}>
      <Group label="Genspark" groupId="ai">
        <div className="rb-drop-wrap">
          <button
            className={`rb-big rb-split ai-entry${aiOpen ? ' active' : ''}`}
            data-tip={t('aiOpenAssistant')}
            onClick={() => onToggleAi()}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <GensparkMark size={26} />
              </span>
              <span
                className={`rb-caret-hit${homeDrop === 'aiActions' ? ' active' : ''}`}
                role="button"
                aria-label="Genspark"
                aria-haspopup="menu"
                aria-expanded={homeDrop === 'aiActions'}
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  closeSiblingPanels(e, closePanels, 'insert')
                }}
                onClick={(e) => {
                  e.stopPropagation()
                  setInsertDrop((v) => (v === 'aiActions' ? null : 'aiActions'))
                }}
              >
                <RbCaret />
              </span>
            </span>
            <span>Genspark</span>
          </button>
          {homeDrop === 'aiActions' && (
            <div
              className="rb-drop rb-menu rb-ai-menu"
              role="menu"
              // no preventDefault: picking an action takes focus, which commits
              // the text being edited before the AI reads the slide
              onMouseDown={(e) => e.stopPropagation()}
            >
              {(
                [
                  [
                    'aiBeautifyBtn',
                    <IconAiBeautify key="b" />,
                    () => onAiPreset(t('aiBeautifyPrompt'), { slideShot: true }),
                  ],
                  [
                    'aiFactCheckBtn',
                    <IconAiFactCheck key="f" />,
                    () => onAiPreset(t('aiFactCheckPrompt')),
                  ],
                  ['aiImageBtn', <IconAiImage key="i" />, () => onAiPreset(t('aiImagePrompt'))],
                  ['narrAiBtn', <IconAiNarratedVideo key="n" />, () => onNarrGenerate()],
                  ['filmAiBtn', <IconAiShortFilm key="s" />, () => onFilm()],
                ] as const
              ).map(([label, icon, run]) => (
                <button
                  key={label}
                  role="menuitem"
                  disabled={!hasDoc || deckEmpty}
                  onClick={() => {
                    setInsertDrop(null)
                    run()
                  }}
                >
                  <span className="rb-menu-glyph ai-feature-icon" aria-hidden="true">
                    {icon}
                  </span>
                  {t(label)}
                </button>
              ))}
            </div>
          )}
        </div>
      </Group>
    </div>
  )
}

export function RibbonHomeTab({ rb }: { rb: RibbonTabCtx }) {
  const {
    brushMode,
    arrange,
    canPaste,
    curBulletChar,
    curAlign,
    curRtl,
    curTextFmt,
    onTextFmtChanged,
    textBody,
    textMarks,
    canConvertSmartArt,
    curFontFamily,
    curFontSizeMixed,
    curFontSizePt,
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
    onPreviewStyle,
    onSetLayout,
    onSlideShow,
    onStrike,
    onTextColor,
    onTextToggle,
    onToggleFormat,
    arrangeOpen,
    closePanels,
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
    setArrangeOpen,
    setColorOpen,
    setFontOpen,
    setInsertDrop,
    setLastColor,
    setLayoutOpen,
    setLayoutPickOpen,
    setLineSpacingOpen,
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
  return (
    <>
      <Group label={t('ribbonGroupClipboard')} groupId="clipboard">
        <div className="rb-drop-wrap">
          <button
            className="rb-big rb-split"
            disabled={!hasDoc || !canPaste}
            onClick={onPaste}
            data-tip={canPaste ? t('ribbonPasteTip') : t('ribbonPasteTipDisabled')}
          >
            <span className="rb-big-icon">
              <span className="rb-split-main">
                <Og name="paste" size={BIG} />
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
                <Mg name="paste" />
                {t('ribbonPaste')}
              </button>
              <div className="rb-menu-sep" />
              <button
                onClick={() => {
                  setInsertDrop(null)
                  onCommand('paste-special')
                }}
              >
                <Mg name="pasteSpecial" />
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
            <Fl name="cut" size={STACK_ICON} />
          </button>
          <div className="rb-drop-wrap rb-clip-split">
            <button
              className="rb-icon"
              disabled={!hasSelection}
              onClick={onCopy}
              data-tip={t('ribbonCopyTip')}
              aria-label={t('ribbonCopyTip')}
            >
              <Fl name="copy" size={STACK_ICON} />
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
                  <Mg name="copy" />
                  {t('appCtxCopy')}
                </button>
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onCommand('duplicate')
                  }}
                >
                  <Mg name="duplicate" />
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
            <Og name="formatPainter" size={STACK_ICON} />
          </button>
        </div>
      </Group>
      <div className="ribbon-sep" />
      {!MENU_BAR_VISIBLE && (
        <>
          <Group label={t('ribbonTabSlideShow')} groupId="homeShow">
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
                      <Sg name="playFromStart" size={BIG} />
                    ) : (
                      <Sg name="playFromCurrent" size={BIG} />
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
                      <Sg name="playFromStart16" size={STACK_ICON} />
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
                      <Sg name="playFromCurrent16" size={STACK_ICON} />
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
      <Group label={t('ribbonGroupSlides')} groupId="slides">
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
                <Sg name="newSlide" size={BIG} />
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
              <Sg name="slideLayout16" size={STACK_ICON} />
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
            <Fl name="reset" size={STACK_ICON} />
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
              <Sg name="section" size={STACK_ICON} />
              <span>{t('ribbonSection')}</span>
              <RbCaret />
            </button>
            {homeDrop === 'section' && (
              <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                {SECTION_ITEMS.map(([cmd, labelKey, needs]) => (
                  <Fragment key={cmd}>
                    {SECTION_BLOCKS.has(cmd) && <div className="rb-menu-sep" />}
                    <button
                      disabled={
                        needs === 'current' ? !currentInSection : needs === 'any' && !hasSections
                      }
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand(cmd)
                      }}
                    >
                      <Mg name={SECTION_GLYPHS[cmd]!} />
                      {t(labelKey)}
                    </button>
                  </Fragment>
                ))}
              </div>
            )}
          </div>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupFont')} groupId="font">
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
                    // Keyboard/Tab focus bypasses onMouseDown, so save the Range here too
                    if (editing) saveEditSelection()
                    setFontDraft(curFontFamily ?? '')
                    setFontFilter('')
                    e.target.select()
                  }}
                  onChange={(e) => {
                    setFontDraft(e.target.value)
                    setFontFilter(e.target.value)
                    // Ribbon menus are mutually exclusive: close any open sibling
                    // popup (size/color/...) before opening the font list
                    closePanels(['font'])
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
                    if (editing) saveEditSelection()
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
            {fmtBtn('fontSizeUp', <Og name="growFont" size={GLYPH_ROW} />, t('ribbonGrowFont'))}
            {fmtBtn(
              'fontSizeDown',
              <Og name="shrinkFont" size={GLYPH_ROW} />,
              t('ribbonShrinkFont'),
            )}
            {/* PowerPoint ends the first row with Clear All Formatting, after a rule */}
            <span className="rb-mini-sep" />
            {fmtBtn(
              'removeFormat',
              <Og name="clearFormat" size={GLYPH_ROW} />,
              t('ribbonClearFormatting'),
            )}
          </div>
          <div className="rb-row">
            {(
              [
                ['bold', 'bold', t('ribbonBold')],
                ['italic', 'italic', t('ribbonItalic')],
                ['underline', 'underline', t('ribbonUnderline')],
              ] as const
            ).map(([kind, glyph, title]) => (
              <button
                key={kind}
                // a format in force sits on the grey pressed plate, as in PowerPoint and Docs
                className={`rb-icon${curTextFmt?.[kind] ? ' active' : ''}`}
                disabled={!editing && !hasSelection}
                data-tip={title}
                aria-label={title}
                aria-pressed={!!curTextFmt?.[kind]}
                onMouseDown={(e) => {
                  e.preventDefault()
                  // While editing change the selection; with only elements selected toggle the whole box
                  if (editing) {
                    onFormat(kind)
                    onTextFmtChanged?.()
                  } else if (hasSelection) onTextToggle(kind)
                }}
              >
                <Og name={glyph} small />
              </button>
            ))}
            <button
              className={`rb-icon${curTextFmt?.strike ? ' active' : ''}`}
              disabled={!editing && !hasSelection}
              data-tip={t('ribbonStrikethrough')}
              aria-label={t('ribbonStrikethrough')}
              aria-pressed={!!curTextFmt?.strike}
              onMouseDown={(e) => {
                e.preventDefault()
                if (editing) {
                  onFormat('strikeThrough')
                  onTextFmtChanged?.()
                } else if (hasSelection) onStrike()
              }}
            >
              <Og name="strike" small />
            </button>
            {fmtBtn(
              'superscript',
              <Og name="superscript" small />,
              t('ribbonSuperscript'),
              undefined,
              !!curTextFmt?.superscript,
            )}
            {fmtBtn(
              'subscript',
              <Og name="subscript" small />,
              t('ribbonSubscript'),
              undefined,
              !!curTextFmt?.subscript,
            )}
            <span className="rb-mini-sep" />
            <div className="rb-drop-wrap">
              <button
                className="rb-icon"
                disabled={!editing && !hasSelection}
                data-tip={t('ribbonFontColor')}
                aria-label={t('ribbonFontColor')}
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  if (editing || hasSelection) {
                    closeSiblingPanels(e, closePanels, 'color')
                    setColorOpen((v) => !v)
                  }
                }}
              >
                {/* the same Font Color glyph as Docs: an A over the colour bar, which is
                    the document colour last picked */}
                <Og name="fontColor" accent={lastColor} size={GLYPH_ROW} />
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
                    onPreview={(hex) => {
                      if (hex && !editing) onPreviewStyle?.({ kind: 'textColor', color: hex })
                      else onPreviewStyle?.(null)
                    }}
                    onPick={(hex, theme) => {
                      onPreviewStyle?.(null)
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
      {/* PowerPoint's Paragraph group: two rows on the band, not a button
          that opens a panel. Row one: Bullets ⌄, Numbering ⌄, list levels, Line
          Spacing, Columns; row two: the alignments, the text direction, Text
          Direction, Align Text and Convert to SmartArt. The bullet and numbering
          libraries and options are the ⌄ menus of their split buttons. */}
      <Group label={t('ribbonGroupParagraph')} groupId="paragraph">
        <div className="rb-col rb-para-rows">
          <div className="rb-row">
            <div className="rb-drop-wrap rb-isplit">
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
                <Og name="bullets" size={GLYPH_ROW} />
              </button>
              <button
                className={`rb-isplit-caret${homeDrop === 'bulletLib' ? ' active' : ''}`}
                disabled={!hasSelection}
                data-tip={t('ribbonBullets')}
                aria-label={t('ribbonBullets')}
                aria-haspopup="menu"
                aria-expanded={homeDrop === 'bulletLib'}
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  if (!hasSelection) return
                  // the library's fields (custom symbol, Start At) take focus:
                  // keep the paragraphs the caret is in
                  if (editing) saveEditSelection()
                  closeSiblingPanels(e, closePanels, 'insert')
                  setInsertDrop((v) => (v === 'bulletLib' ? null : 'bulletLib'))
                }}
              >
                <RbCaret />
              </button>
              {homeDrop === 'bulletLib' && (
                <div
                  className="rb-drop rb-para-drop rb-list-drop"
                  data-keep-edit=""
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  <div className="rb-col">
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
                  </div>
                </div>
              )}
            </div>
            <div className="rb-drop-wrap rb-isplit">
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
                <Og name="numbering" size={GLYPH_ROW} />
              </button>
              <button
                className={`rb-isplit-caret${homeDrop === 'numberLib' ? ' active' : ''}`}
                disabled={!hasSelection}
                data-tip={t('ribbonNumbering')}
                aria-label={t('ribbonNumbering')}
                aria-haspopup="menu"
                aria-expanded={homeDrop === 'numberLib'}
                onMouseDown={(e) => {
                  e.preventDefault()
                  e.stopPropagation()
                  if (!hasSelection) return
                  // the library's fields (custom symbol, Start At) take focus:
                  // keep the paragraphs the caret is in
                  if (editing) saveEditSelection()
                  closeSiblingPanels(e, closePanels, 'insert')
                  setInsertDrop((v) => (v === 'numberLib' ? null : 'numberLib'))
                }}
              >
                <RbCaret />
              </button>
              {homeDrop === 'numberLib' && (
                <div
                  className="rb-drop rb-para-drop rb-list-drop"
                  data-keep-edit=""
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  <div className="rb-col">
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
                  </div>
                </div>
              )}
            </div>
            <span className="rb-mini-sep" />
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
              <Og name="indentDec" size={GLYPH_ROW} />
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
              <Og name="indentInc" size={GLYPH_ROW} />
            </button>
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
                <Og name="lineSpacing" size={GLYPH_ROW} />
                <span className="rb-caret-inline">
                  <RbCaret />
                </span>
              </button>
              {lineSpacingOpen && (
                /* data-keep-edit: the Space Before / After fields take focus, and
                   the edit they act on must stay open (TextEditOverlay's blur) */
                <div
                  className="rb-drop rb-menu"
                  data-keep-edit=""
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  {(
                    [
                      [100, '1.0', 'spacing100'],
                      [115, '1.15', 'spacing115'],
                      [150, '1.5', 'spacing150'],
                      [200, '2.0', 'spacing200'],
                      [250, '2.5', 'spacing250'],
                      [300, '3.0', 'spacing300'],
                    ] as const
                  ).map(([pct, label, glyph]) => (
                    <button
                      key={pct}
                      className={textMarks?.lineSpacingPct === pct ? 'active' : ''}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        onParagraphFormat({ lineSpacingPct: pct })
                        setLineSpacingOpen(false)
                      }}
                    >
                      <Mg name={glyph} />
                      {label}
                    </button>
                  ))}
                  <div className="rb-menu-sep" />
                  {/* free pt values: the op plumbing has carried
                      spaceBeforePt/spaceAfterPt all along */}
                  {(
                    [
                      ['ribbonSpaceBefore', 'spaceBeforePt', 'spaceBefore'],
                      ['ribbonSpaceAfter', 'spaceAfterPt', 'spaceAfter'],
                    ] as const
                  ).map(([labelKey, field, glyph]) => (
                    <label key={field} className="rb-menu-input">
                      <Mg name={glyph} />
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
                <Og name="layoutColumns" size={GLYPH_ROW} />
                <span className="rb-caret-inline">
                  <RbCaret />
                </span>
              </button>
              {homeDrop === 'columns' && (
                <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                  {(
                    [
                      ['1', 'ribbonTdColOne', 'columns1'],
                      ['2', 'ribbonTdColTwo', 'columns2'],
                      ['3', 'ribbonTdColThree', 'columns3'],
                    ] as const
                  ).map(([count, labelKey, preview]) => (
                    <button
                      key={count}
                      className={`rb-preview-row rb-preview-small${textMarks?.columns === Number(count) ? ' active' : ''}`}
                      onMouseDown={(e) => {
                        e.preventDefault()
                        setInsertDrop(null)
                        onCommand('columns', count)
                      }}
                    >
                      <MenuPreview name={preview} />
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
                    <Mg name="moreColumns" />
                    {t('ribbonTdMoreColumns')}
                  </button>
                </div>
              )}
            </div>
          </div>
          <div className="rb-row">
            {(
              [
                ['left', <Og key="l" name="alignLeft" size={GLYPH_ROW} />, t('ribbonAlignLeft')],
                [
                  'center',
                  <Og key="c" name="alignCenter" size={GLYPH_ROW} />,
                  t('ribbonAlignCenter'),
                ],
                ['right', <Og key="r" name="alignRight" size={GLYPH_ROW} />, t('ribbonAlignRight')],
                [
                  'justify',
                  <Og key="j" name="alignJustify" size={GLYPH_ROW} />,
                  t('ribbonAlignJustify'),
                ],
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
                [false, <Fl key="ltr" name="dirLtr" size={FL_SMALL} />, t('ribbonDirLtr')],
                [true, <Fl key="rtl" name="dirRtl" size={FL_SMALL} />, t('ribbonDirRtl')],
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
            {(
              [
                [
                  'textDirection',
                  'ribbonTextDirection',
                  <Og key="d" name="layoutTextDirection" size={GLYPH_ROW} />,
                ],
                [
                  'alignText',
                  'ribbonAlignText',
                  <Sg key="a" name="alignText16" size={GLYPH_ROW} />,
                ],
              ] as const
            ).map(([key, labelKey, icon]) => {
              const pick = (payload: string) => {
                setInsertDrop(null)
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
                    <span className="rb-caret-inline">
                      <RbCaret />
                    </span>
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
                <Sg name="convertSmartArt" size={GLYPH_ROW} />
                <span className="rb-caret-inline">
                  <RbCaret />
                </span>
              </button>
              {homeDrop === 'convertSmartArt' && (
                <div
                  className="rb-drop rb-menu rb-menu-wide rb-tiles rb-tiles-smartart rb-convert-smartart"
                  onMouseDown={(e) => e.stopPropagation()}
                >
                  <SmartArtTiles
                    items={CONVERT_SMARTART}
                    label={(def) => t(def.key)}
                    tileProps={(def) => ({
                      'data-layout': def.layout,
                      onMouseDown: (e) => {
                        e.preventDefault()
                        setInsertDrop(null)
                        onCommand('convert-to-smartart', def.layout)
                      },
                    })}
                  />
                </div>
              )}
            </div>
          </div>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonInsert')} groupId="homeInsert">
        <div className="rb-col rb-stack3">
          <button
            className="rb-small"
            disabled={!hasDoc}
            onClick={() => onCommand('insert-picture')}
            data-tip={t('ribbonPictureTip')}
            aria-label={t('ribbonPicture')}
          >
            <Og name="picture" size={STACK_ICON} />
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
              <Og name="shapes" size={STACK_ICON} />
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
            <Og name="textBox" size={STACK_ICON} />
            <span>{t('ribbonTextBox')}</span>
          </button>
        </div>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('ribbonGroupDrawing')} groupId="drawing">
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
              <Sg name="arrange" size={BIG} />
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
                  {si > 0 && <div className="rb-menu-sep" />}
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
          <Group label={t('ribbonGroupEditing')} groupId="homeEditing">
            <button
              className={`rb-big ${formatOpen ? 'active' : ''}`}
              disabled={!hasDoc}
              onClick={onToggleFormat}
              data-tip={t('ribbonFormatPaneTip')}
            >
              <span className="rb-big-icon">
                <Sg name="formatPane" size={BIG} />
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
                <Sg name="findReplace" size={BIG} />
              </span>
              <span>{t('ribbonFindReplace')}</span>
            </button>
          </Group>
        </>
      )}
    </>
  )
}
