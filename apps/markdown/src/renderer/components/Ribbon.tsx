import { useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import { useEditorState } from '@tiptap/react'
import {
  Dropdown,
  RibbonAiButton,
  RibbonCollapseButton,
  RibbonEdgeScroll,
  RibbonExpandButton,
  useDismissablePopover,
  useRibbonCollapse,
} from '@genoffice/ui'
import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { RIBBON_GROUP_LABELS } from '@genoffice/ui/ribbon-group-labels'
import { useI18n } from '../i18n/locale'
import {
  MARKDOWN_THEME_IDS,
  type BuiltinMarkdownTheme,
  type MarkdownTheme,
  type UserMarkdownThemeInfo,
} from '../../shared/markdown-theme'
import type { MarkdownPageSize } from '../../shared/markdown-page'
import type { StringKey } from '../i18n/locale'
import { GensparkMark } from '../ai/AiPanel'
import { uiOp, type BlockType, type ListKind, type StylableMark } from '../editor/ops'
import { installRibbonFit } from './ribbon-fit'
import { IconCaret, IconCheck, IconRedo, IconSave, IconUndo } from './icons'
import { DocsIcon, FL_STACK, MdFluentIcon, MdIcon } from './md-ribbon-icons'
import { shortcutTip, MD_KEYS } from './md-shortcuts'

interface Props {
  editor: Editor | null
  disabled: boolean
  dirty: boolean
  onSave: () => void
  onFind: () => void
  autoSave: boolean
  onToggleAutoSave: (on: boolean) => void
  imageEnabled: boolean
  onInsertImage: () => void
  /** open the image host configuration (genoffice#388) */
  onImageHost: () => void
  frontmatterOpen: boolean
  onToggleFrontmatter: () => void
  /** the markdown source view, distinct from the .txt/.json `sourceMode` */
  sourceViewOpen: boolean
  onToggleSource: () => void
  outlineOpen: boolean
  onToggleOutline: () => void
  hasOutline: boolean
  backlinksOpen: boolean
  tagsOpen: boolean
  onToggleTags: () => void
  onToggleBacklinks: () => void
  onOpenGraph: () => void
  /** put a `[[Note#^id]]` for the block at the caret on the clipboard */
  onCopyBlockLink: () => void
  /** open/refresh the shell versions drawer for this document (2026-12-24) */
  onVersionsToggle?: () => void
  spellcheck: boolean
  onToggleSpellcheck: () => void
  mdTheme: MarkdownTheme
  onMarkdownTheme: (theme: MarkdownTheme) => void
  /** themes from CSS files in the themes folder (genoffice#3170) */
  userThemes?: UserMarkdownThemeInfo[]
  onOpenThemesFolder?: () => void
  mdPageSize: MarkdownPageSize
  onMarkdownPageSize: (size: MarkdownPageSize) => void
  aiOpen: boolean
  onToggleAi: () => void
  onAiPreset: (instruction: string) => void
  /**
   * A .txt/.json is edited as source, so every button that formats a block
   * document is hidden rather than left there to act on a document that does
   * not exist. Save, find, autosave and the AI panel still apply.
   */
  sourceMode?: boolean
  /** source mode: history lives in CodeMirror, not the TipTap editor */
  sourceHistory?: { canUndo: boolean; canRedo: boolean; undo(): void; redo(): void }
  /** withheld spans: right-click a selection to hide it from the model */
  redactEnabled: boolean
  onToggleRedact: (on: boolean) => void
}

type BlockStyle = 'paragraph' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6' | 'quote' | 'codeBlock'

const STYLE_LABEL: Record<BlockStyle, StringKey> = {
  paragraph: 'styleParagraph',
  h1: 'styleH1',
  h2: 'styleH2',
  h3: 'styleH3',
  h4: 'styleH4',
  h5: 'styleH5',
  h6: 'styleH6',
  quote: 'styleQuote',
  codeBlock: 'styleCodeBlock',
}

function applyBlockStyle(editor: Editor, style: BlockStyle): void {
  const type: BlockType =
    style === 'quote'
      ? 'blockquote'
      : style === 'paragraph' || style === 'codeBlock'
        ? style
        : 'heading'
  const level = type === 'heading' ? Number(style.slice(1)) : undefined
  uiOp(editor, { op: 'setBlockType', target: 'selection', type, ...(level ? { level } : {}) })
}

const toggleStyle = (editor: Editor | null, style: StylableMark) =>
  editor && uiOp(editor, { op: 'setStyle', target: 'selection', style, mode: 'toggle' })

const toggleList = (editor: Editor | null, list: ListKind) =>
  editor && uiOp(editor, { op: 'toggleList', target: 'selection', list })

/** the swatch Docs' Highlight glyph carries: Word's default yellow (a document colour) */
const HIGHLIGHT_SWATCH = '#ffff00'

/** doc + sparkle / pen + sparkle / lines + sparkle / map: the Docs AI menu's own glyphs */
function AiFeatureIcon({ kind }: { kind: 'summarize' | 'polish' | 'tidy' | 'mindmap' }) {
  return (
    <svg
      viewBox="0 0 24 24"
      width="16"
      height="16"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.5"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {kind === 'summarize' && (
        <>
          <path d="M13.88 21H12H6A1.5 1.5 0 0 1 4.5 19.5V4.5A1.5 1.5 0 0 1 6 3H18A1.5 1.5 0 0 1 19.5 4.5V9V12V13" />
          <path d="M8 7H16" />
          <path d="M8 10.2H14" />
          <path d="M8 13.4H12" />
        </>
      )}
      {kind === 'polish' && (
        <>
          <path d="M5.00012 20.7481L8.80319 20.7482L21.7482 7.80317L17.945 4L5 16.945L5.00012 20.7481Z" />
          <path d="M15.1406 6.80469L18.9438 10.6079" />
          <path d="M8 3L8.22106 3.59745C8.51094 4.38087 8.65589 4.77259 8.94166 5.05833C9.22743 5.34409 9.61914 5.48903 10.4026 5.77893L11 6L10.4026 6.22107C9.61914 6.51097 9.22743 6.65592 8.94166 6.94167C8.65589 7.22741 8.51094 7.61913 8.22106 8.40255L8 9L7.77894 8.40255C7.48906 7.61913 7.34411 7.22741 7.05834 6.94167C6.77257 6.65592 6.38086 6.51097 5.59743 6.22107L5 6L5.59743 5.77893C6.38086 5.48903 6.77257 5.34409 7.05834 5.05833C7.34411 4.77259 7.48906 4.38087 7.77894 3.59745L8 3Z" />
        </>
      )}
      {kind === 'tidy' && (
        <>
          <path d="M4 5H20" />
          <path d="M4 9H16" />
          <path d="M4 13H11" />
          <path d="M4 17H10" />
        </>
      )}
      {kind === 'mindmap' && (
        <>
          <rect x="2.5" y="9.5" width="6" height="5" rx="1.5" />
          <rect x="15.5" y="4" width="6" height="5" rx="1.5" />
          <rect x="15.5" y="15" width="6" height="5" rx="1.5" />
          <path d="M8.5 12h3.5M12 12V6.5h3.5M12 12v5.5h3.5" />
        </>
      )}
      {kind !== 'polish' && kind !== 'mindmap' && (
        <path d="M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z" />
      )}
    </svg>
  )
}

/**
 * The current item's check in a ribbon menu: Docs' menu check (its icon
 * library's IconCheck) standing in the leading slot, where Docs' font name and
 * size menus put theirs, so the labels stay aligned whichever item is checked.
 */
function MenuCheck() {
  return (
    <span className="md-theme-check" aria-hidden="true">
      <IconCheck size={14} />
    </span>
  )
}

const MARKDOWN_THEME_LABELS: Record<Exclude<BuiltinMarkdownTheme, 'default'>, string> = {
  'notion-light': 'Notion Light',
  'notion-dark': 'Notion Dark',
  'drake-dark': 'Drake Dark',
  blubook: 'Blubook',
  nord: 'Nord',
  newsprint: 'Newsprint',
}

/** Paper theme picker: a ribbon button with a small theme list. Selecting a
 *  theme persists through the caller and re-scopes the paper via
 *  data-markdown-theme (see markdown-themes.css). */
function ThemePicker({
  mdTheme,
  disabled,
  onPick,
  userThemes = [],
  onOpenFolder,
}: {
  mdTheme: MarkdownTheme
  disabled?: boolean
  onPick: (theme: MarkdownTheme) => void
  userThemes?: UserMarkdownThemeInfo[]
  onOpenFolder?: () => void
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current],
  })
  return (
    <div className="md-theme-wrap" data-fit-row ref={wrapRef}>
      <BigBtn
        title={t('mdThemeTitle')}
        label={t('mdThemeTitle')}
        active={open}
        disabled={disabled}
        menu
        onClick={() => setOpen((v) => !v)}
      >
        <DocsIcon name="designThemes" />
      </BigBtn>
      {open && (
        <div className="md-theme-menu" role="menu" aria-label={t('mdThemeTitle')}>
          {(
            [
              'default',
              ...MARKDOWN_THEME_IDS.filter((id) => id !== 'default'),
            ] as BuiltinMarkdownTheme[]
          ).map((id) => (
            <button
              key={id}
              type="button"
              role="menuitemradio"
              aria-checked={mdTheme === id}
              className={`md-theme-item${mdTheme === id ? ' on' : ''}`}
              onClick={() => {
                setOpen(false)
                if (id !== mdTheme) onPick(id)
              }}
            >
              {mdTheme === id && <MenuCheck />}
              {id === 'default' ? t('mdThemeDefault') : MARKDOWN_THEME_LABELS[id]}
            </button>
          ))}
          {userThemes.length > 0 && (
            <div className="md-theme-section" role="presentation">
              {t('mdThemeUserSection')}
            </div>
          )}
          {userThemes.map((theme) => (
            <button
              key={theme.id}
              type="button"
              role="menuitemradio"
              aria-checked={mdTheme === theme.id}
              className={`md-theme-item${mdTheme === theme.id ? ' on' : ''}`}
              onClick={() => {
                setOpen(false)
                if (theme.id !== mdTheme) onPick(theme.id)
              }}
            >
              {mdTheme === theme.id && <MenuCheck />}
              {theme.name}
            </button>
          ))}
          {onOpenFolder && (
            <>
              <div className="md-theme-sep" role="separator" />
              <button
                type="button"
                role="menuitem"
                className="md-theme-action"
                onClick={() => {
                  setOpen(false)
                  onOpenFolder()
                }}
              >
                {t('mdThemeOpenFolder')}
              </button>
            </>
          )}
        </div>
      )}
    </div>
  )
}

/** Page geometry (genoffice#2950): the reading width follows the picked sheet and the
    PDF export prints on it. 'auto' keeps the stock reading width. */
function PageSizePicker({
  mdPageSize,
  disabled,
  onPick,
}: {
  mdPageSize: MarkdownPageSize
  disabled?: boolean
  onPick: (size: MarkdownPageSize) => void
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current],
  })
  const items: Array<{ id: MarkdownPageSize; label: string }> = [
    { id: 'auto', label: t('mdPageSizeAuto') },
    { id: 'a4', label: `A4 · ${t('mdPageSizePortrait')}` },
    { id: 'a4-landscape', label: `A4 · ${t('mdPageSizeLandscape')}` },
    { id: 'letter', label: `Letter · ${t('mdPageSizePortrait')}` },
    { id: 'letter-landscape', label: `Letter · ${t('mdPageSizeLandscape')}` },
  ]
  return (
    <div className="md-theme-wrap" data-fit-row ref={wrapRef}>
      <BigBtn
        title={t('mdPageSizeTitle')}
        label={t('mdPageSizeTitle')}
        active={open}
        disabled={disabled}
        menu
        onClick={() => setOpen((v) => !v)}
      >
        <DocsIcon name="layoutSize" />
      </BigBtn>
      {open && (
        <div className="md-theme-menu" role="menu" aria-label={t('mdPageSizeTitle')}>
          {items.map(({ id, label }) => (
            <button
              key={id}
              type="button"
              role="menuitemradio"
              aria-checked={mdPageSize === id}
              className={`md-theme-item${mdPageSize === id ? ' on' : ''}`}
              onClick={() => {
                setOpen(false)
                if (id !== mdPageSize) onPick(id)
              }}
            >
              {mdPageSize === id && <MenuCheck />}
              {label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

/**
 * A small icon button on the two format rows: Docs' `.rb-icon` form, a 24 x 22
 * plate round an 18-20px glyph. `aria-label` stays the bare name (tests and
 * screen readers look it up), the hover tip adds the shortcut, as in Word.
 */
function IconBtn({
  title,
  tip,
  active,
  disabled,
  onClick,
  children,
}: {
  title: string
  tip?: string
  active?: boolean
  disabled?: boolean
  onClick: () => void
  children: ReactNode
}) {
  return (
    <button
      type="button"
      className={`rb-btn rb-icon${active ? ' active' : ''}`}
      data-tip={tip ?? title}
      aria-label={title}
      aria-pressed={active}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
    </button>
  )
}

/**
 * A big button: the 32px glyph on its plate, the caption under it, on the
 * suite's two lines. `menu` marks one that opens a menu: Word's ⌄ stands
 * beside the glyph, on the same plate, and the button says it has a popup.
 */
function BigBtn({
  title,
  tip,
  label,
  active,
  disabled,
  menu,
  row,
  onClick,
  children,
}: {
  title: string
  /** the hover tip when it says more than the name (the name with its key) */
  tip?: string
  label: string
  active?: boolean
  disabled?: boolean
  menu?: boolean
  /** becomes a small row when the band runs short of room */
  row?: boolean
  onClick: () => void
  children: ReactNode
}) {
  return (
    <button
      type="button"
      data-fit-row={row ? '' : undefined}
      className={`rb-big${active ? ' active' : ''}`}
      data-tip={tip ?? title}
      aria-label={title}
      aria-haspopup={menu ? 'menu' : undefined}
      aria-expanded={menu ? !!active : undefined}
      aria-pressed={!menu && active !== undefined ? active : undefined}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      <span className="rb-big-icon">
        {children}
        {menu && <IconCaret />}
      </span>
      <span>{label}</span>
    </button>
  )
}

/**
 * A small button with its name beside the 16px glyph, stacked two or three to
 * a column: the form the Docs, Sheets and Slides ribbons give secondary
 * commands. A switch (`active` given) is Word's grey pressed plate when on.
 */
function SmallBtn({
  title,
  tip,
  label,
  active,
  disabled,
  onClick,
  children,
}: {
  title: string
  /** the hover tip when it says more than the name (the name with its key) */
  tip?: string
  label: string
  active?: boolean
  disabled?: boolean
  onClick: () => void
  children: ReactNode
}) {
  return (
    <button
      type="button"
      className={`rb-small${active ? ' active' : ''}`}
      data-tip={tip ?? title}
      aria-label={title}
      aria-pressed={active}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
      <span className="rb-small-label">{label}</span>
    </button>
  )
}

/**
 * Genspark AI as one split button, as on the Docs ribbon (Home ▸ Genspark AI):
 * the glyph half opens and closes the panel, the ⌄ lists the one-click AI
 * actions. Those need text to work on, so they stay greyed out on an empty
 * document and wherever the block editor is not the one being edited.
 */
function AiSplit({
  aiOpen,
  disabled,
  presetsOff,
  onToggleAi,
  presets,
}: {
  aiOpen: boolean
  disabled: boolean
  presetsOff: boolean
  onToggleAi: () => void
  presets: ReadonlyArray<{
    kind: 'summarize' | 'polish' | 'tidy' | 'mindmap'
    label: string
    run: () => void
  }>
}) {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement | null>(null)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [wrapRef.current],
  })
  return (
    <div className="rb-split-wrap rb-big-split rb-ai-split" ref={wrapRef}>
      <button
        type="button"
        className={`rb-big ai-entry${aiOpen ? ' active' : ''}`}
        data-tip={t('aiOpenAssistant')}
        disabled={disabled}
        onMouseDown={(e) => e.preventDefault()}
        // inside the menu's own wrapper, where a click does not dismiss the
        // menu: close it here, or it stays open over the panel
        onClick={() => {
          setOpen(false)
          onToggleAi()
        }}
      >
        <span className="rb-big-icon">
          <GensparkMark size={26} />
        </span>
        <span>Genspark</span>
      </button>
      <button
        type="button"
        className={`rb-big-split-caret${open ? ' active' : ''}`}
        aria-label="Genspark"
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={disabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => setOpen((v) => !v)}
      >
        <IconCaret />
      </button>
      {open && (
        <div className="rb-drop-menu md-ai-menu" role="menu" aria-label="Genspark">
          {presets.map((p) => (
            <button
              key={p.kind}
              type="button"
              role="menuitem"
              className="md-ai-menu-item"
              disabled={presetsOff}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setOpen(false)
                p.run()
              }}
            >
              <AiFeatureIcon kind={p.kind} />
              {p.label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

export function Ribbon({
  editor,
  disabled,
  dirty,
  onSave,
  onFind,
  autoSave,
  onToggleAutoSave,
  imageEnabled,
  onInsertImage,
  onImageHost,
  frontmatterOpen,
  onToggleFrontmatter,
  sourceViewOpen,
  onToggleSource,
  outlineOpen,
  onToggleOutline,
  hasOutline,
  backlinksOpen,
  tagsOpen,
  onToggleTags,
  onToggleBacklinks,
  onOpenGraph,
  onCopyBlockLink,
  onVersionsToggle,
  spellcheck,
  onToggleSpellcheck,
  mdTheme,
  onMarkdownTheme,
  userThemes,
  onOpenThemesFolder,
  mdPageSize,
  onMarkdownPageSize,
  aiOpen,
  onToggleAi,
  onAiPreset,
  sourceMode = false,
  sourceHistory,
  redactEnabled,
  onToggleRedact,
}: Props) {
  const { t, lang } = useI18n()
  const groupLabel = RIBBON_GROUP_LABELS[lang]
  const collapse = useRibbonCollapse('mdapp.ribbonCollapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density, as on the Docs ribbon
    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  // a narrow window takes spacing, then shrinks and folds the groups, before the band scrolls
  const ribbonRoot = collapse.rootRef
  useEffect(() => {
    const root = ribbonRoot.current
    return root ? installRibbonFit(root) : undefined
  }, [ribbonRoot])

  const [linkOpen, setLinkOpen] = useState(false)
  const [linkUrl, setLinkUrl] = useState('')
  const linkInputRef = useRef<HTMLInputElement>(null)
  const linkAnchorRef = useRef<HTMLSpanElement>(null)

  const state = useEditorState({
    editor,
    selector: ({ editor: e }) => {
      if (!e) return null
      const style: BlockStyle = e.isActive('codeBlock')
        ? 'codeBlock'
        : e.isActive('blockquote')
          ? 'quote'
          : e.isActive('heading')
            ? (`h${e.getAttributes('heading').level}` as BlockStyle)
            : 'paragraph'
      return {
        style,
        empty: e.isEmpty,
        bold: e.isActive('bold'),
        italic: e.isActive('italic'),
        strike: e.isActive('strike'),
        highlight: e.isActive('highlight'),
        code: e.isActive('code'),
        link: e.isActive('link'),
        bullet: e.isActive('bulletList'),
        ordered: e.isActive('orderedList'),
        task: e.isActive('taskList'),
        canUndo: e.can().undo(),
        canRedo: e.can().redo(),
      }
    },
  })

  useEffect(() => {
    if (linkOpen) linkInputRef.current?.focus()
  }, [linkOpen])

  useDismissablePopover(linkOpen, () => setLinkOpen(false), {
    inside: () => [linkAnchorRef.current],
  })

  // editor-shaped commands stand down while the pane hides the selection;
  // Save As never does, and Find only while the source view hides its target
  const off = disabled || sourceMode || sourceViewOpen || !editor || !state
  const findOff = disabled || sourceViewOpen

  const openLink = () => {
    if (!editor) return
    setLinkUrl(String(editor.getAttributes('link').href ?? ''))
    setLinkOpen((v) => !v)
  }

  const applyLink = () => {
    if (!editor) return
    uiOp(editor, { op: 'setLink', target: 'selection', href: linkUrl.trim() || null })
    setLinkOpen(false)
  }

  // polish/tidy act on the selection when one exists (read at click time; the
  // mousedown preventDefault keeps the selection alive); summarize stays whole-doc
  const hasSelection = () => !(editor?.state.selection.empty ?? true)
  const aiPresets = [
    {
      kind: 'summarize' as const,
      label: t('aiSummarizeBtn'),
      run: () => onAiPreset(t('aiSummarizePrompt')),
    },
    {
      kind: 'polish' as const,
      label: t('aiPolishBtn'),
      run: () => onAiPreset(t(hasSelection() ? 'aiPolishSelectionPrompt' : 'aiPolishPrompt')),
    },
    {
      kind: 'tidy' as const,
      label: t('aiTidyBtn'),
      run: () => onAiPreset(t(hasSelection() ? 'aiTidySelectionPrompt' : 'aiTidyPrompt')),
    },
    {
      kind: 'mindmap' as const,
      label: t('aiMindMapBtn'),
      run: () => onAiPreset(t('aiMindMapPrompt')),
    },
  ]

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      {/* quick-access row above the toolbar: AutoSave / save / undo / redo / find, in Office order */}
      <div className="ribbon-tabs">
        <RibbonAiButton
          state={collapse}
          open={aiOpen}
          tip={t('aiOpenAssistant')}
          disabled={disabled}
          onToggle={onToggleAi}
        />
        <label className={`autosave-toggle${autoSave ? ' on' : ''}`} data-tip={t('autoSaveTip')}>
          <span className="autosave-text">{t('autoSave')}</span>
          <span className="autosave-knob" />
          <input
            type="checkbox"
            aria-label={t('autoSave')}
            checked={autoSave}
            onChange={(e) => onToggleAutoSave(e.target.checked)}
          />
        </label>
        <button
          type="button"
          className="qa-btn"
          data-tip={t('save')}
          aria-label={t('save')}
          disabled={disabled || !dirty}
          onMouseDown={(e) => e.preventDefault()}
          onClick={onSave}
        >
          <IconSave size={16} />
        </button>
        <button
          type="button"
          className="qa-btn"
          data-tip={shortcutTip(t('undo'), MD_KEYS.undo)}
          aria-label={t('undo')}
          disabled={sourceHistory ? !sourceHistory.canUndo : off || !state?.canUndo}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() =>
            sourceHistory ? sourceHistory.undo() : editor?.chain().focus().undo().run()
          }
        >
          <IconUndo size={16} />
        </button>
        <button
          type="button"
          className="qa-btn"
          data-tip={shortcutTip(t('redo'), MD_KEYS.redo)}
          aria-label={t('redo')}
          disabled={sourceHistory ? !sourceHistory.canRedo : off || !state?.canRedo}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() =>
            sourceHistory ? sourceHistory.redo() : editor?.chain().focus().redo().run()
          }
        >
          <IconRedo size={16} />
        </button>
        {onVersionsToggle && (
          <button
            className="qa-btn qa-versions"
            data-tip={t('versionsHistory')}
            aria-label={t('versionsHistory')}
            onMouseDown={(e) => e.preventDefault()}
            onClick={onVersionsToggle}
          >
            {/* clock with a rewind arrow: version history (same glyph as the
                shell tab-strip entry, 2026-12-24) */}
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M12 7.5v4.5l3.2 1.9"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
              <path
                d="M20.5 12a8.5 8.5 0 1 1-2.6-6.1"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
              />
              <path
                d="M18.4 2.6v3.6h-3.6"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>
        )}
        <button
          type="button"
          className="qa-btn qa-find"
          data-tip={t('findTip')}
          aria-label={t('findTip')}
          disabled={findOff}
          onMouseDown={(e) => e.preventDefault()}
          onClick={onFind}
        >
          <MdFluentIcon name="search" size={FL_STACK} />
        </button>
        <span className="ribbon-tabs-spacer" />
        <RibbonExpandButton state={collapse} label={t('ribbonExpand')} />
      </div>

      {/* Genspark AI: one split, as Home ▸ Genspark AI on the Docs ribbon */}
      <div className="ribbon-body ribbon-ai-card">
        <div className="ribbon-group rb-ai-group">
          <div className="ribbon-group-items">
            <AiSplit
              aiOpen={aiOpen}
              disabled={disabled}
              presetsOff={off || !!state?.empty}
              onToggleAi={onToggleAi}
              presets={aiPresets}
            />
          </div>
        </div>
      </div>
      <div className="ribbon-body" data-ribbon-body="">
        {/* text format: Word's Font / Paragraph rows. Block level on top (the
            style field, as Word's font-name field, and the three lists, as
            Word's Paragraph row), inline marks under it in Word's order
            (B I S, highlight), then the Markdown-only code mark and the link */}
        {!sourceMode && (
          <RibbonGroup
            id="font"
            label={groupLabel.font}
            icon={<DocsIcon name="bold" />}
            itemsClassName="rb-font-group"
          >
            <div className="rb-row">
              <Dropdown
                className="rb-style"
                value={state?.style ?? 'paragraph'}
                disabled={off}
                options={(Object.keys(STYLE_LABEL) as BlockStyle[]).map((s) => ({
                  value: s,
                  label: t(STYLE_LABEL[s]),
                }))}
                onPick={(s) => editor && applyBlockStyle(editor, s)}
              />
              <IconBtn
                title={t('bulletList')}
                tip={shortcutTip(t('bulletList'), MD_KEYS.bulletList)}
                active={state?.bullet}
                disabled={off}
                onClick={() => toggleList(editor, 'bullet')}
              >
                <DocsIcon name="bullets" />
              </IconBtn>
              <IconBtn
                title={t('orderedList')}
                tip={shortcutTip(t('orderedList'), MD_KEYS.orderedList)}
                active={state?.ordered}
                disabled={off}
                onClick={() => toggleList(editor, 'ordered')}
              >
                <DocsIcon name="numbering" />
              </IconBtn>
              <IconBtn
                title={t('taskList')}
                tip={shortcutTip(t('taskList'), MD_KEYS.taskList)}
                active={state?.task}
                disabled={off}
                onClick={() => toggleList(editor, 'task')}
              >
                <MdIcon name="taskList" />
              </IconBtn>
            </div>
            <div className="rb-row">
              <IconBtn
                title={t('bold')}
                tip={shortcutTip(t('bold'), MD_KEYS.bold)}
                active={state?.bold}
                disabled={off}
                onClick={() => toggleStyle(editor, 'bold')}
              >
                <DocsIcon name="bold" />
              </IconBtn>
              <IconBtn
                title={t('italic')}
                tip={shortcutTip(t('italic'), MD_KEYS.italic)}
                active={state?.italic}
                disabled={off}
                onClick={() => toggleStyle(editor, 'italic')}
              >
                <DocsIcon name="italic" />
              </IconBtn>
              <IconBtn
                title={t('strike')}
                tip={shortcutTip(t('strike'), MD_KEYS.strike)}
                active={state?.strike}
                disabled={off}
                onClick={() => toggleStyle(editor, 'strike')}
              >
                <DocsIcon name="strike" />
              </IconBtn>
              <IconBtn
                title={t('highlight')}
                tip={shortcutTip(t('highlight'), MD_KEYS.highlight)}
                active={state?.highlight}
                disabled={off}
                onClick={() => toggleStyle(editor, 'highlight')}
              >
                <DocsIcon name="highlight" accent={HIGHLIGHT_SWATCH} />
              </IconBtn>
              <IconBtn
                title={t('inlineCode')}
                tip={shortcutTip(t('inlineCode'), MD_KEYS.inlineCode)}
                active={state?.code}
                disabled={off}
                onClick={() => toggleStyle(editor, 'code')}
              >
                <MdIcon name="inlineCode" />
              </IconBtn>
              <span className="rb-link-anchor" data-group-stay ref={linkAnchorRef}>
                <IconBtn
                  title={t('link')}
                  tip={shortcutTip(t('link'), MD_KEYS.link)}
                  active={state?.link}
                  disabled={off}
                  onClick={openLink}
                >
                  <DocsIcon name="link" />
                </IconBtn>
                {linkOpen && (
                  <span className="rb-link-pop" onMouseDown={(e) => e.stopPropagation()}>
                    <input
                      ref={linkInputRef}
                      value={linkUrl}
                      placeholder={t('linkPlaceholder')}
                      onChange={(e) => setLinkUrl(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' && linkUrl.trim()) applyLink()
                        if (e.key === 'Escape') setLinkOpen(false)
                      }}
                    />
                    <button type="button" disabled={!linkUrl.trim()} onClick={applyLink}>
                      {t('linkApply')}
                    </button>
                  </span>
                )}
              </span>
            </div>
          </RibbonGroup>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {/* insert: Word's Insert order (Table, Pictures), then the divider */}
        {!sourceMode && (
          <RibbonGroup id="insert" label={groupLabel.insert}>
            <BigBtn
              title={t('insertTable')}
              label={t('capTable')}
              disabled={off}
              onClick={() => editor && uiOp(editor, { op: 'insertTable', after: 'selection' })}
            >
              <DocsIcon name="table" />
            </BigBtn>
            <BigBtn
              row
              title={t('insertImage')}
              label={t('capImage')}
              disabled={off || !imageEnabled}
              onClick={onInsertImage}
            >
              <DocsIcon name="picture" />
            </BigBtn>
            <BigBtn
              row
              title={t('insertHr')}
              label={t('insertHr')}
              disabled={off}
              onClick={() =>
                editor && uiOp(editor, { op: 'insertHorizontalRule', after: 'selection' })
              }
            >
              <MdIcon name="divider" />
            </BigBtn>
          </RibbonGroup>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {/* view: the source view is a mode of the whole pane (a big switch, as
            Word's View ▸ Views); the outline and the properties are panes shown
            beside the page (a small pair, as Word's navigation pane) */}
        {!sourceMode && (
          <RibbonGroup id="view" label={groupLabel.view}>
            <BigBtn
              title={t('sourceView')}
              tip={shortcutTip(t('sourceView'), MD_KEYS.sourceView)}
              label={t('sourceView')}
              active={sourceViewOpen}
              disabled={disabled}
              onClick={onToggleSource}
            >
              <MdIcon name="sourceView" />
            </BigBtn>
            <div className="rb-col rb-pair">
              <SmallBtn
                title={t('outline')}
                label={t('outline')}
                active={outlineOpen}
                disabled={disabled || (!hasOutline && !outlineOpen)}
                onClick={onToggleOutline}
              >
                <DocsIcon name="viewNavPane" />
              </SmallBtn>
              <SmallBtn
                title={t('fmProperties')}
                label={t('fmProperties')}
                active={frontmatterOpen}
                disabled={disabled}
                onClick={onToggleFrontmatter}
              >
                <MdIcon name="properties" />
              </SmallBtn>
            </div>
          </RibbonGroup>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {/* notes: what links this note to the others */}
        {!sourceMode && (
          <RibbonGroup id="organize" label={groupLabel.organize}>
            <div className="rb-col rb-pair">
              <SmallBtn
                title={t('backlinks')}
                label={t('backlinks')}
                active={backlinksOpen}
                disabled={disabled}
                onClick={onToggleBacklinks}
              >
                <MdIcon name="backlinks" />
              </SmallBtn>
              <SmallBtn
                title={t('tags')}
                label={t('tags')}
                active={tagsOpen}
                disabled={disabled}
                onClick={onToggleTags}
              >
                <MdIcon name="tags" />
              </SmallBtn>
            </div>
            <div className="rb-col rb-pair">
              <SmallBtn
                title={t('graph')}
                label={t('graph')}
                disabled={disabled}
                onClick={onOpenGraph}
              >
                <MdIcon name="graph" />
              </SmallBtn>
              <SmallBtn
                title={t('blockLink')}
                tip={shortcutTip(t('blockLink'), MD_KEYS.blockLink)}
                label={t('blockLink')}
                disabled={off}
                onClick={onCopyBlockLink}
              >
                <MdIcon name="blockLink" />
              </SmallBtn>
            </div>
          </RibbonGroup>
        )}

        {!sourceMode && <div className="rb-sep" />}

        {/* options: switches and one settings dialog, three small rows. Not the
            band's last group: its bottom row would stand in the corner the collapse
            chevron owns, where a big button's caption ends above it. */}
        <RibbonGroup id="tools" label={groupLabel.tools}>
          <div className="rb-col">
            <SmallBtn
              title={t('spellcheck')}
              label={t('spellcheck')}
              active={spellcheck}
              disabled={disabled}
              onClick={onToggleSpellcheck}
            >
              <DocsIcon name="reviewSpelling" />
            </SmallBtn>
            {!sourceMode && (
              <SmallBtn
                title={t('redactEnable')}
                label={t('capRedact')}
                active={redactEnabled}
                disabled={disabled}
                onClick={() => onToggleRedact(!redactEnabled)}
              >
                <MdFluentIcon name="hideFromAi" size={FL_STACK} />
              </SmallBtn>
            )}
            {!sourceMode && (
              <SmallBtn
                title={t('imageHostTitle')}
                label={t('imageHostTitle')}
                onClick={onImageHost}
              >
                <MdIcon name="imageHost" />
              </SmallBtn>
            )}
          </div>
        </RibbonGroup>

        <div className="rb-sep" />

        {/* page: captioned drop-downs, as Design ▸ Themes and Layout ▸ Size in Word */}
        <RibbonGroup id="document" label={groupLabel.document}>
          <ThemePicker
            mdTheme={mdTheme}
            disabled={disabled || sourceMode || sourceViewOpen}
            onPick={onMarkdownTheme}
            userThemes={userThemes}
            onOpenFolder={onOpenThemesFolder}
          />
          <PageSizePicker
            mdPageSize={mdPageSize}
            disabled={disabled || sourceMode || sourceViewOpen}
            onPick={onMarkdownPageSize}
          />
        </RibbonGroup>
      </div>
      <RibbonEdgeScroll />
      <RibbonCollapseButton state={collapse} label={t('ribbonCollapse')} />
    </div>
  )
}
