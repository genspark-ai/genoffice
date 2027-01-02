import { showToast } from '../components/toast-bus'
import {
  aiPanelWidthAtPointer,
  AiModelPicker,
  type AiModelPickerBridge,
  AiSkillChips,
  AiSkillsMenu,
  AiQueueStrip,
  AI_QUEUE_LABELS,
  AiUsageChip,
  AiWorkSession,
  addTokenUsage,
  planWorkSessions,
  type AiTokenUsageView,
  useAiStreamScroll,
  useChatRunQueue,
  aiReplyStyleSuffix,
} from '@genoffice/ui'
import { useEffect, useMemo, useRef, useState } from 'react'
import { aiRevisionAuthor } from './revision-author'
import type { Editor } from '@tiptap/core'
import type { Block } from '@genoffice/docx-engine'
import {
  AgentLoop,
  composeSkills,
  withAttachedSkills,
  createKnowledgeBaseSkill,
  streamText,
  type AgentImage,
  type KbFileInfo,
  type MindMapTreeNode,
} from '@genoffice/agent-core'
import { redactTextBetween, type RedactableNode } from './redact-view'
import { imageGenerationAvailable, mediaAnalysisAvailable } from '@genoffice/ai-provider/browser'
import type { AiSettings, AttachmentAddResult, AttachmentMeta } from '../../shared/ipc'
import { ATTACHMENT_IMAGE_EXTS } from '../../shared/ipc'
import {
  AI_PANEL_WIDTH_DEFAULT,
  AttachmentCardIcon,
  clampAiPanelWidth,
  fileImageIcon,
  formatAttachmentSize,
  loadAiPanelWidth,
  saveAiPanelWidth,
  SentAttachments,
  truncateCardName,
} from '@genoffice/ui'
import type { PmNode } from '../editor/convert'
import { TABLE_TRAILING_SKIP } from '../editor/extensions'
import { PERM_REGIONS_LOAD } from '../editor/perm-regions'
import { SECTION_GUARD_PASS } from '../editor/section-edit-guard'
import { countWords, findNumId, type NumIds } from './protocol'
import { DOC_NAV_SCHEME, navigateToBlock, parseDocNavHref } from './doc-nav'
import {
  markDocSeen,
  type AiCommentsAccess,
  type AiDocExtras,
  type AiHeaderFooterAccess,
} from './tools'
import type { AiPageSetupAccess } from './page-setup'
import type { AiNotesAccess } from './note-ops'
import { createDocsSkill } from './docs-skill'
import { MindMapCard } from './MindMapCard'
import { insertPictureAtSelection } from '../editor/insert-picture'
import {
  buildDocWriterRequest,
  countFragmentBlocks,
  DOC_MAX_CHARS,
  extractFragment,
  type AiDocWriter,
} from './doc-writer'
import { EditQueueCard } from './EditQueueCard'
import {
  buildQueueInstruction,
  buildQueueSummary,
  liveItems,
  resolveQueue,
  type DocsEditQueueItem,
} from './edit-queue'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import type { RevisionRange } from '../editor/revisions'
import type { ReviewEntry } from '../editor/revision-filters'
import { groupReviewEntries, type ReviewGroup } from '../editor/review-groups'
import { KIND_LABEL } from '../components/ReviewingPane'
import { STORY_LABEL } from '../editor/story-revisions'
import { DOCS_CONTINUE_INSTRUCTION } from './continuation'
import { waitForFullContent } from '../phased-content'
import { currentDocGeneration } from '../file-actions'
import { createFilesSkill } from './files-skill'
import { createSkillsSkill } from './skills-skill'
import { boundChatHistory } from './chat-retention'
import { createElectronTransport } from './transport'
import { useI18n, t as tModule, aiLangDirective, type StringKey } from '../i18n/locale'
import { createFileNav, Markdown } from '@genoffice/ui'
import {
  GensparkChat,
  GensparkComposer,
  GensparkEmptyState,
  GensparkLoginButton,
  GensparkMark,
  GensparkPanel,
  GensparkRetryIcon,
  AiRollbackButton,
  AiRolledBackNote,
  AiScopeQuote,
  AiTypingIndicator,
  markRolledBack,
  settleRolledBack,
  unmarkRolledBack,
  type AiScopeQuoteData,
} from '@genoffice/ui'
import { IconNewChat, IconSidebarCollapse, IconTrackChangesPill } from '../components/icons'

const jsonByDoc = new WeakMap<object, RedactableNode>()

/** The document as JSON, once per document: the scope chip asks on every
 *  selection change, and serialising a long document each time made a drag
 *  across text stutter. */
function redactableDoc(editor: Editor): RedactableNode {
  const { doc } = editor.state
  let json = jsonByDoc.get(doc)
  if (!json) {
    json = doc.toJSON() as RedactableNode
    jsonByDoc.set(doc, json)
  }
  return json
}

interface ToolActivity {
  name: string
  summary: string
  /** still executing: rendered as a spinner chip, replaced in place when the tool finishes */
  running?: boolean
  isError?: boolean
  /** Tool output (truncated on the UI side); when set, the row can be expanded for details */
  output?: string
  /** running with a live progress label (a write streaming in): drawn as the pulsing row under the timeline */
  live?: boolean
}

/** Max characters of tool output in the UI expansion panel */
const TOOL_OUTPUT_MAX_CHARS = 2000

/** progress chip refresh while a write streams */
const CHIP_UPDATE_MS = 400

/** Widest a mind map picture is placed into the document; narrower maps keep
 *  their layout size (the markdown app's diagram fallback width). */
const MIND_MAP_PICTURE_MAX_WIDTH_PX = 620

/** Rasterize the baked mind-map SVG at 2x and insert it as a picture. */
async function insertSvgAsPng(
  editor: Editor,
  svg: string,
  size: { width: number; height: number },
  label: string,
): Promise<void> {
  const dataUrl = await new Promise<string>((resolve, reject) => {
    const blobUrl = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }))
    const img = new Image()
    img.onload = () => {
      URL.revokeObjectURL(blobUrl)
      const canvas = document.createElement('canvas')
      canvas.width = Math.round(size.width * 2)
      canvas.height = Math.round(size.height * 2)
      const ctx = canvas.getContext('2d')
      if (!ctx) {
        reject(new Error('canvas 2d context unavailable'))
        return
      }
      ctx.scale(2, 2)
      ctx.drawImage(img, 0, 0)
      resolve(canvas.toDataURL('image/png'))
    }
    img.onerror = () => {
      URL.revokeObjectURL(blobUrl)
      reject(new Error('the mind map SVG could not be rasterized'))
    }
    img.src = blobUrl
  })
  const scale = Math.min(1, MIND_MAP_PICTURE_MAX_WIDTH_PX / Math.max(1, size.width))
  insertPictureAtSelection(editor, {
    dataUrl,
    base64: dataUrl.slice(dataUrl.indexOf(',') + 1),
    mime: 'image/png',
    widthPx: Math.max(1, Math.round(size.width * scale)),
    heightPx: Math.max(1, Math.round(size.height * scale)),
    label,
  })
}

/** Cap on tool args/output persisted in the transcript (the store layer has another 16k truncation fallback) */
const PERSIST_TOOL_FIELD_MAX = 16_000

/** Tool args → JSON string (truncated; returns undefined on serialization failure, doesn't block persistence) */
/** the selection as the scope chip quotes it; empty when nothing with text is selected */
function scopeSelectionText(editor: Editor): string {
  const { from, to, empty } = editor.state.selection
  if (empty) return ''
  return redactTextBetween(redactableDoc(editor), from, to, '\n').replace(/\s+/g, ' ').trim()
}

function safeJsonInput(input: unknown): string | undefined {
  try {
    const s = JSON.stringify(input)
    return s && s !== '{}' ? s.slice(0, PERSIST_TOOL_FIELD_MAX) : undefined
  } catch {
    return undefined
  }
}

interface ChatEntry {
  role: 'user' | 'assistant'
  text: string
  error?: string
  streaming?: boolean
  turnLimit?: boolean
  /** the run failed because Genspark is signed out — render an inline sign-in button */
  loginRequired?: boolean
  /** tool executions performed during this assistant turn */
  tools?: ToolActivity[]
  /** interactive mind map from generate_mindmap's side-channel display (session-only;
   * the persisted transcript keeps the tool call, so a reopened file can regenerate) */
  mindmap?: MindMapTreeNode
  /** document state before this turn's first edit — rendered as an inline roll-back action */
  snapshot?: PmNode
  /** this turn's edits were rolled back: the footer says so where it has no action to offer */
  rolledBack?: boolean
  /** the roll-back was started from this reply and can still be undone from it: the footer offers that instead */
  rollbackUndo?: boolean
  /** attachments consumed from the composer by this user message (read-only echo chips) */
  attachments?: AttachmentMeta[]
  /** skills the user attached to this message from the composer menu */
  skills?: string[]
  /** the selection this user message targeted, frozen at send */
  scope?: AiScopeQuoteData
  /** tokens the provider billed for this reply, summed across its turns (absent when unreported) */
  usage?: AiTokenUsageView
}

/** longest selection excerpt echoed on a user bubble */
const SCOPE_TEXT_MAX = 200

/** clickable starter prompts for the empty state (fill the input, do not send) —
 * blank documents get generation starters, documents with content get edit starters */
const DRAFT_STARTER_PROMPTS: StringKey[] = [
  'aiStarterWeeklyReport',
  'aiStarterLaunchPost',
  'aiStarterEventOutline',
]
const EDIT_STARTER_PROMPTS: StringKey[] = [
  'aiStarterSummarize',
  'aiStarterPolishAll',
  'aiStarterContinue',
  'aiStarterFillTemplate',
]

/** resizable panel width: persisted, clamped so neither pane collapses */
const PANEL_WIDTH_KEY = 'docs-ai-panel-width'

/** persisted UI preference: highlight AI edits in yellow and ask for confirmation */

/** Clipboard bitmap MIME → attachment extension (corresponds to ATTACHMENT_IMAGE_EXTS) */
const PASTE_MIME_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
}

/** File-type icons for attachment cards (Genspark attachment icon set); exts the
 *  attachment allowlist doesn't accept yet are mapped ahead so they light up when added */

export { aiRevisionAuthor }

interface AiPanelProps {
  editor: Editor
  blocks: Block[]
  settings: AiSettings
  /** the document has no text yet — the empty-state copy offers drafting instead of editing */
  docEmpty?: boolean
  /** fallback numbering ids for documents created from the blank template */
  numIdFallback?: NumIds | null
  /** preset instruction pushed from the ribbon or start screen; autoRun sends it immediately */
  preset?: {
    text: string
    nonce: number
    autoRun?: boolean
    attachments?: AttachmentMeta[]
  } | null
  /** false shows only the collapsed rail; the component stays mounted so panel state survives */
  open?: boolean
  /** true suppresses even the collapsed rail (the "show the AI sidebar" setting is off) */
  hideRail?: boolean
  /** expand from the collapsed rail */
  onExpand?: () => void
  /** collapse the panel to the sidebar rail */
  onCollapse?: () => void
  /** Absolute path of the currently open file (used for chat-history persistence) */
  filePath?: string | null
  /** queued selection-scoped edits (owned by App, which also owns the anchors) */
  editQueue?: DocsEditQueueItem[]
  onQueueEditInstruction?: (qid: string, instruction: string) => void
  onQueueRemove?: (qid: string) => void
  onQueueClear?: () => void
  /** scroll to and select the anchored passage */
  onQueueFocus?: (qid: string) => void
  /** submission consumed these items: drop them and their anchors */
  onQueueConsume?: (qids: string[]) => void
  /** comments store for the AI comment tools (read/reply/resolve) */
  commentsAccess?: AiCommentsAccess
  /** header/footer state for the set_header_footer tool and per-turn context */
  hfAccess?: AiHeaderFooterAccess
  /** section store for set_page_setup / insert_section_break and the page-setup context line */
  pageSetupAccess?: AiPageSetupAccess
  /** style catalog and watermark stores for define_style / applyStyle / set_watermark */
  docExtras?: AiDocExtras
  /** footnote / endnote lists for insert_footnote, insert_endnote, delete_note, read_notes */
  notesAccess?: AiNotesAccess
  /** the document's Track Changes state (shared with the Review ribbon and status bar) */
  trackChanges?: boolean
  /** protection (read-only or forced trackedChanges): the pill and the accept / reject bar cannot act */
  trackChangesLocked?: boolean
  onTrackChangesToggle?: () => void
  /** pending revisions in the document, drives the accept-all / reject-all bar */
  revisionCount?: number
  onRevisions?: (action: 'accept' | 'reject') => void
  /** the pending revisions one by one (Reviewing Pane data) for the expandable list under the bar */
  reviewEntries?: ReviewEntry[]
  activeReviewIndex?: number
  onRevisionSelect?: (rev: RevisionRange) => void
  /** one listed change: the revisions it stands for resolve together */
  onRevisionRanges?: (action: 'accept' | 'reject', revs: RevisionRange[]) => void
}

const EMPTY_REVIEW: ReviewEntry[] = []
const EMPTY_GROUPS: ReviewGroup[] = []

/** what a listed change is called; a revision listed on its own keeps the reviewing pane's name for it */
const GROUP_KIND_LABEL: Record<Exclude<ReviewGroup['kind'], 'single'>, StringKey> = {
  replace: 'aiRevisionKindReplace',
  // "added", not the reviewing pane's "insert": a row says what changed, it is not a step to run
  insert: 'aiRevisionKindInsert',
  delete: 'appRevKindDel',
  format: 'appRevKindFormat',
}

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.desktop.getAiSettings(),
  setSettings: (settings) => window.desktop.setAiSettings(settings),
  onSettingsChanged: (handler) => window.desktop.onAiSettingsChanged(handler),
  gskLoggedIn: () => window.desktop.aiGskStatus().then((s) => !!s?.loggedIn),
  openModelSettings: () => window.desktop.openAiModelSettings().catch(() => {}),
}

export function AiPanel({
  editor,
  blocks,
  settings,
  docEmpty,
  numIdFallback,
  preset,
  open = true,
  hideRail = false,
  onExpand,
  onCollapse,
  filePath,
  editQueue = [],
  onQueueEditInstruction,
  onQueueRemove,
  onQueueClear,
  onQueueFocus,
  onQueueConsume,
  commentsAccess,
  hfAccess,
  pageSetupAccess,
  docExtras,
  notesAccess,
  trackChanges = false,
  trackChangesLocked = false,
  onTrackChangesToggle,
  revisionCount = 0,
  onRevisions,
  reviewEntries = EMPTY_REVIEW,
  activeReviewIndex = -1,
  onRevisionSelect,
  onRevisionRanges,
}: AiPanelProps) {
  const { t, lang } = useI18n()
  // Panel chrome follows the UI language; message text follows its own content (dir=auto below)
  const isRtl = lang === 'ar' || lang === 'he'
  const [input, setInput] = useState('')
  const [busy, setBusy] = useState(false)
  /** messages queued while a reply runs; the pump re-runs them through runWith on settle */
  const msgQueue = useChatRunQueue<{
    attachments: AttachmentMeta[]
    scope: AiScopeQuoteData | null
  }>({
    busy,
    submit: (text, meta) => {
      const loop = loopRef.current
      if (!loop || loop.busy || pendingSendRef.current) return false
      runWith(text, text, meta.attachments, meta.scope)
      return true
    },
  })
  /** Wall-clock start of the current run, drives the elapsed badge */
  const runStartedAtRef = useRef(0)
  /** the same start as render state: the running work-session row counts up from it */
  const [workSince, setWorkSince] = useState<number | null>(null)
  /** a send waiting on a phased open's tail; Stop / New chat abort it before it runs */
  const pendingSendRef = useRef<{ aborted: boolean } | null>(null)
  // snapshot of the starred files feeding the knowledge-base skill; refreshed
  // on mount and before each send so a freshly starred file is answerable
  const kbFilesRef = useRef<KbFileInfo[]>([])
  const refreshKbFiles = (): Promise<void> => {
    if (typeof window.desktop?.kbList !== 'function') return Promise.resolve()
    return window.desktop
      .kbList()
      .then((files) => {
        kbFilesRef.current = files
      })
      .catch(() => undefined)
  }
  const [chat, setChat] = useState<ChatEntry[]>([])
  /** a streamed write stopped early: the draft stays in the document until the user keeps or discards it */
  const [activePartial, setActivePartial] = useState<{ blocks: number } | null>(null)
  const partialResolverRef = useRef<((keep: boolean) => void) | null>(null)
  /** bumped by New chat / unmount: a writer resuming after its abort must not open the keep card */
  const writerEpochRef = useRef(0)
  /** Past conversation restored from JSONL (read-only transcript, not fed to the model) */
  const [historicChat, setHistoricChat] = useState<ChatEntry[]>([])
  const [copiedIdx, setCopiedIdx] = useState<number | null>(null)
  const [revisionListOpen, setRevisionListOpen] = useState(false)
  // the list shows changes, not recorded revisions: a rewrite's deleted and
  // inserted text are one row (see review-groups)
  const reviewGroups = useMemo(
    () =>
      editor && reviewEntries.length
        ? groupReviewEntries(editor.state.doc, reviewEntries)
        : EMPTY_GROUPS,
    [editor, reviewEntries],
  )
  // while a reply is still editing the document nothing can be resolved:
  // accepting a deletion removes its paragraphs, and the reply's next edit
  // would land on block numbers it read before they went. Looking is free —
  // the list opens and its rows still go to their change
  const reviewLocked = trackChangesLocked || busy
  const revisionListShown = revisionListOpen && reviewGroups.length > 0
  const [attachments, setAttachments] = useState<AttachmentMeta[]>([])
  const [attachedSkills, setAttachedSkills] = useState<string[]>([])
  const [attachNotice, setAttachNotice] = useState<string | null>(null)
  /** data-URL previews for image attachments, keyed by path (Genspark composer thumbnails) */
  const [attachmentPreviews, setAttachmentPreviews] = useState<Record<string, string>>({})
  /** image paths with a read already issued — one readAttachmentImage per attach, even while pending */
  const previewRequestedRef = useRef(new Set<string>())
  /** Attachments consumed by earlier sends this session: sending clears the composer, but the
      files skill must keep reading them mid-run and in follow-up turns. Deduped by path
      against the live composer list. */
  const sentAttachmentsRef = useRef<AttachmentMeta[]>([])
  useEffect(() => {
    void refreshKbFiles()
  }, [])

  // A browser-approved Genspark login landed (from this panel's sign-in button
  // or any other surface): confirm it where the user is and retire the inline
  // sign-in buttons — nothing else in an editor view changes visibly on login.
  useEffect(
    () =>
      window.desktop?.onGskLoginLanded?.(() => {
        gskLoggedInRef.current = true
        setChat((prev) =>
          prev.some((e) => e.loginRequired)
            ? prev.map((e) => (e.loginRequired ? { ...e, loginRequired: false } : e))
            : prev,
        )
        showToast(tModule('aiGskLoginOk'), 'success')
      }),
    [],
  )

  useEffect(() => {
    // previews cover the composer plus every image echoed on a sent/history message
    // (history chips re-read the file by its stored path; a deleted file keeps the placeholder)
    const wanted = [
      ...attachments,
      ...chat.flatMap((e) => e.attachments ?? []),
      ...historicChat.flatMap((e) => e.attachments ?? []),
    ]
    const alive = new Set(wanted.map((a) => a.path))
    // drop previews (and request markers) of removed attachments, so memory is reclaimed and a re-attach re-reads
    setAttachmentPreviews((prev) => {
      const stale = Object.keys(prev).filter((p) => !alive.has(p))
      if (stale.length === 0) return prev
      const next = { ...prev }
      for (const p of stale) delete next[p]
      return next
    })
    for (const p of previewRequestedRef.current) {
      if (!alive.has(p)) previewRequestedRef.current.delete(p)
    }
    for (const a of wanted) {
      if (!ATTACHMENT_IMAGE_EXTS.has(a.ext) || previewRequestedRef.current.has(a.path)) continue
      previewRequestedRef.current.add(a.path)
      void window.desktop
        .readAttachmentImage(a.path)
        .then((r) => {
          if (!previewRequestedRef.current.has(a.path)) return // removed while the read was in flight
          if (r.ok && r.base64 && r.mime) {
            setAttachmentPreviews((prev) => ({
              ...prev,
              [a.path]: `data:${r.mime};base64,${r.base64}`,
            }))
          }
        })
        .catch(() => {
          // A rejected read (bridge error, teardown race) must not leave the
          // path marked requested forever — that would permanently skip the
          // thumbnail with no retry. Clear it so the next effect run retries.
          previewRequestedRef.current.delete(a.path)
        })
    }
  }, [attachments, chat, historicChat])
  /** paints the strip's scrollbar thumb while the user scrolls it (cleared 800ms after the last event) */
  const attachScrollFadeRef = useRef(0)
  const onAttachmentsScroll = (e: React.UIEvent<HTMLDivElement>): void => {
    const el = e.currentTarget
    el.classList.add('is-scrolling')
    window.clearTimeout(attachScrollFadeRef.current)
    attachScrollFadeRef.current = window.setTimeout(() => el.classList.remove('is-scrolling'), 800)
  }
  const [dragOver, setDragOver] = useState(false)
  // preferred = the user's chosen width (the only value persisted); panelWidth =
  // what fits the current window. Deriving the display width from the preference
  // means a transiently small window never permanently shrinks the panel.
  const preferredWidthRef = useRef(loadAiPanelWidth(PANEL_WIDTH_KEY) ?? AI_PANEL_WIDTH_DEFAULT)
  const [panelWidth, setPanelWidth] = useState(() => clampAiPanelWidth(preferredWidthRef.current))
  const [resizing, setResizing] = useState(false)
  const asideRef = useRef<HTMLElement>(null)

  // The .ai-dock wrapper owns the animated width (Excel-parity 180ms slide);
  // it tracks the resizable panel width through this variable
  // `open` dep: the aside ref only exists while expanded
  useEffect(() => {
    const dock = asideRef.current?.closest('.ai-dock') as HTMLElement | null
    dock?.style.setProperty('--ai-panel-width', `${panelWidth}px`)
  }, [panelWidth, open])

  // Re-derive the display width on window resize (max is 60% of the window);
  // growing the window back restores the preferred width
  useEffect(() => {
    const onResize = () => setPanelWidth(clampAiPanelWidth(preferredWidthRef.current))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])
  // a pending keep/discard must not outlive the panel: settle it as discard
  useEffect(
    () => () => {
      writerEpochRef.current++
      partialResolverRef.current?.(false)
      partialResolverRef.current = null
    },
    [],
  )
  // bumped on selection/doc changes so the scope hint & quick actions stay fresh
  const [, setScopeTick] = useState(0)
  /** the scope chip's expandable preview of the selected text */
  const [scopePreviewOpen, setScopePreviewOpen] = useState(false)
  const logRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  /** false once the user scrolls up to read; re-arms near the bottom */
  const stickToBottomRef = useRef(true)
  /** projectId/chatId of the current chat */
  const chatRefIds = useRef<{ projectId: string; chatId: string } | null>(null)

  // latest props for the loop's closures (the loop instance outlives renders)
  const editorRef = useRef(editor)
  editorRef.current = editor
  const settingsRef = useRef(settings)
  settingsRef.current = settings
  /** gsk login state for the generate_image gate (refreshed on mount and window focus) */
  const gskLoggedInRef = useRef(false)
  useEffect(() => {
    let alive = true
    const refresh = () => {
      // tests render the panel without a preload bridge
      void window.desktop
        ?.aiGskStatus?.()
        .then((s) => {
          if (alive) gskLoggedInRef.current = !!s?.loggedIn
        })
        .catch(() => {})
    }
    refresh()
    window.addEventListener('focus', refresh)
    return () => {
      alive = false
      window.removeEventListener('focus', refresh)
    }
  }, [])
  const blocksRef = useRef(blocks)
  blocksRef.current = blocks
  const numIdFallbackRef = useRef(numIdFallback)
  numIdFallbackRef.current = numIdFallback
  const attachmentsRef = useRef(attachments)
  attachmentsRef.current = attachments
  const attachedSkillsRef = useRef(attachedSkills)
  attachedSkillsRef.current = attachedSkills
  /** attachments consumed by the most recent send — retry resends the same set */
  const lastAttachmentsRef = useRef<AttachmentMeta[]>([])
  /** the scope quote of the last send, so a retry reuses it instead of re-reading the live selection */
  const lastScopeRef = useRef<AiScopeQuoteData | undefined>(undefined)
  /** composer attachments plus everything already sent this session (deduped by path) */
  const availableAttachments = (): AttachmentMeta[] => {
    const seen = new Set<string>()
    return [...sentAttachmentsRef.current, ...attachmentsRef.current].filter((a) =>
      seen.has(a.path) ? false : (seen.add(a.path), true),
    )
  }
  const trackChangesRef = useRef(trackChanges)
  trackChangesRef.current = trackChanges
  /** "Selection only" (genoffice#3161): off by default; a send with a selection then carries only that selection */
  const [selectionOnly, setSelectionOnly] = useState(false)
  const selectionOnlyRef = useRef(selectionOnly)
  selectionOnlyRef.current = selectionOnly
  /** the run about to start is limited to the selection; read by the docs skill as its context is built */
  const scopedRunRef = useRef(false)
  const commentsAccessRef = useRef(commentsAccess)
  commentsAccessRef.current = commentsAccess
  const hfAccessRef = useRef(hfAccess)
  hfAccessRef.current = hfAccess
  const pageSetupAccessRef = useRef(pageSetupAccess)
  pageSetupAccessRef.current = pageSetupAccess
  const docExtrasRef = useRef(docExtras)
  docExtrasRef.current = docExtras
  const notesAccessRef = useRef(notesAccess)
  notesAccessRef.current = notesAccess

  /** drop every aiChanged flag; silent = skip undo history (auto-accept path) */
  const clearAiHighlights = (silent = false) => {
    const view = editorRef.current.view
    let tr = view.state.tr
    let touched = false
    view.state.doc.forEach((node, offset) => {
      if (node.attrs.aiChanged) {
        tr = tr.setNodeMarkup(offset, undefined, { ...node.attrs, aiChanged: false })
        touched = true
      }
    })
    if (silent) tr = tr.setMeta('addToHistory', false)
    if (touched) {
      view.dispatch(tr)
      // AI-pipeline housekeeping, not a user edit: keep the freshness baseline current
      markDocSeen(editorRef.current)
    }
  }
  /** The writer needs the user's original request even when the run resumes with Continue. */
  const instructionRef = useRef('')
  /** document state before the run's first edit — attached to the turn's final
      segment at run end (mid-turn segments never show the action toolbar) */
  const runSnapshotRef = useRef<PmNode | null>(null)
  /** the last roll-back while it can still be undone: the document it replaced (as content to
      put back, and as the node to recognize) and the one it left */
  const rollbackUndoRef = useRef<{
    before: PmNode
    beforeDoc: Editor['state']['doc']
    afterDoc: Editor['state']['doc']
  } | null>(null)
  /** last sent instruction, for one-click retry */
  const lastInstructionRef = useRef('')
  /** Tool activity of the whole run (with args/output, accumulated across turns) — for full
      transcript persistence, and so persisting needn't do side effects inside a setState updater */
  const runToolsRef = useRef<
    Array<{ name: string; summary: string; isError?: boolean; input?: string; output?: string }>
  >([])
  /** tokens billed so far in the in-flight run (summed across turns; usage chips read it live) */
  const runUsageRef = useRef<AiTokenUsageView | undefined>(undefined)
  /** tokens billed across the panel's session (the composer chip) */
  const [sessionUsage, setSessionUsage] = useState<AiTokenUsageView | undefined>(undefined)

  // ── Chat-history persistence ────────────────────────────────────────────
  useEffect(() => {
    const api = (window as Window & { projectApi?: typeof window.projectApi }).projectApi
    if (!api) return
    const tempChatId = `unsaved-${Date.now()}`
    void api
      .resolveChat({ filePath: filePath ?? null, tempChatId })
      .then((ids) => {
        chatRefIds.current = ids
        return api.loadChat({ projectId: ids.projectId, chatId: ids.chatId, limit: 200 })
      })
      .then((msgs) => {
        if (msgs.length === 0) return
        setHistoricChat(
          msgs.map((m) => ({
            role: m.role,
            text: m.text,
            tools: m.tools?.map((t) => ({
              name: t.name,
              summary: t.summary,
              isError: t.isError,
              output: t.output ? t.output.slice(0, TOOL_OUTPUT_MAX_CHARS) : undefined,
            })),
            // stored metadata only: no thumbnail read for history, the chips render name/size
            attachments: m.attachments
              ?.filter((a) => a.path)
              .map((a) => ({
                name: a.name,
                path: a.path ?? '',
                ext: a.ext ?? '',
                sizeBytes: a.sizeBytes ?? 0,
              })),
            ...(m.scope ? { scope: m.scope } : {}),
          })),
        )
        // restore model context: follow-ups after reopening a file continue the previous conversation (only when the loop is idle with no history)
        loopRef.current?.restore(msgs.map((m) => ({ role: m.role, text: m.text })))
      })
      .catch(() => {
        /* history load failures are silent */
      })
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  /** After an unsaved document's first save yields a real path, bind the unsaved-* history to that file (recoverable by path on reopen) */
  useEffect(() => {
    const ids = chatRefIds.current
    const api = (window as Window & { projectApi?: typeof window.projectApi }).projectApi
    if (!api || !ids || !filePath || !ids.chatId.startsWith('unsaved-')) return
    void api
      .rebindChat({ projectId: ids.projectId, tempChatId: ids.chatId, newFilePath: filePath })
      .then((r) => {
        if (r?.chatId) chatRefIds.current = r
      })
      .catch(() => {
        /* silent */
      })
  }, [filePath])

  const persistMessage = (
    role: 'user' | 'assistant',
    text: string,
    tools?: Array<{
      name: string
      summary: string
      isError?: boolean
      input?: string
      output?: string
    }>,
    attachments?: AttachmentMeta[],
    scope?: AiScopeQuoteData,
  ) => {
    const ids = chatRefIds.current
    const api = (window as Window & { projectApi?: typeof window.projectApi }).projectApi
    if (!ids || !api) return
    void api
      .appendChat({
        projectId: ids.projectId,
        chatId: ids.chatId,
        role,
        text,
        ...(tools && tools.length > 0 ? { tools } : {}),
        ...(attachments && attachments.length > 0
          ? {
              attachments: attachments.map((a) => ({
                name: a.name,
                path: a.path,
                ext: a.ext,
                sizeBytes: a.sizeBytes,
              })),
            }
          : {}),
        ...(scope ? { scope } : {}),
      })
      .catch(() => {
        /* silent */
      })
  }

  const patchLastAssistant = (
    patch: Partial<ChatEntry> | ((last: ChatEntry) => Partial<ChatEntry>),
  ) => {
    setChat((prev) => {
      const next = [...prev]
      const last = next[next.length - 1]
      if (!last || last.role !== 'assistant') return prev
      next[next.length - 1] = { ...last, ...(typeof patch === 'function' ? patch(last) : patch) }
      // bounded: this is where a finished run's full-document snapshot lands
      return boundChatHistory(next)
    })
  }

  const transportRef = useRef<ReturnType<typeof createElectronTransport> | null>(null)
  if (!transportRef.current)
    transportRef.current = createElectronTransport(() => settingsRef.current)

  /**
   * Long-form writing: one tool-less request whose reply is the fragment, streamed
   * into the document as a draft by the tool. A stream that stops early leaves the
   * user a keep-or-discard choice; a stream that produced nothing is retried once.
   */
  const runDocWriter: AiDocWriter['write'] = async (spec, onProgress, signal) => {
    const { system, user } = buildDocWriterRequest(
      { ...spec, instruction: instructionRef.current },
      aiLangDirective(),
    )
    const epoch = writerEpochRef.current
    let closed = false
    let chipTimer: ReturnType<typeof setTimeout> | null = null
    let latest = ''
    const updateChip = () => {
      chipTimer = null
      if (closed) return
      const blocks = countFragmentBlocks(latest)
      patchLastAssistant((last) => ({
        tools: last.tools?.map((tl) =>
          tl.running
            ? { ...tl, summary: tModule('aiWritingDocument', { blocks }), live: true }
            : tl,
        ),
      }))
    }
    const attempt = () =>
      streamText({
        transport: transportRef.current!,
        system,
        user,
        signal,
        maxChars: DOC_MAX_CHARS,
        extract: (raw) => ({ text: extractFragment(raw) }),
        onProgress: (html) => {
          if (closed) return
          latest = html
          onProgress(html)
          if (chipTimer === null) chipTimer = setTimeout(updateChip, CHIP_UPDATE_MS)
        },
      })
    let outcome = await attempt()
    if (outcome.status === 'empty' && !signal?.aborted) outcome = await attempt()
    closed = true
    if (chipTimer !== null) clearTimeout(chipTimer)
    if (outcome.status === 'complete') return { ok: true, html: outcome.text }
    if (outcome.status === 'empty') return { ok: false, error: outcome.error }
    if (epoch !== writerEpochRef.current) return { ok: false, error: 'the chat was reset' }
    // the draft stays in the document while the user decides
    const keep = await new Promise<boolean>((resolve) => {
      partialResolverRef.current = resolve
      setActivePartial({ blocks: countFragmentBlocks(outcome.text) })
    })
    return keep
      ? { ok: true, html: outcome.text, truncated: true }
      : {
          ok: false,
          error: `${outcome.reason}${outcome.error ? `: ${outcome.error}` : ''}; the user discarded the partial content`,
        }
  }
  const runDocWriterRef = useRef(runDocWriter)
  runDocWriterRef.current = runDocWriter

  const decidePartial = (keep: boolean): void => {
    partialResolverRef.current?.(keep)
    partialResolverRef.current = null
    setActivePartial(null)
  }
  /** New chat / unmount: discard an open keep card and keep a still-settling writer from opening one */
  const abandonWriter = (): void => {
    writerEpochRef.current++
    decidePartial(false)
  }

  const loopRef = useRef<AgentLoop<PmNode> | null>(null)
  if (!loopRef.current) {
    const numIds = (): NumIds => ({
      bullet: findNumId(blocksRef.current, 'bullet') ?? numIdFallbackRef.current?.bullet ?? null,
      ordered: findNumId(blocksRef.current, 'ordered') ?? numIdFallbackRef.current?.ordered ?? null,
    })
    loopRef.current = new AgentLoop<PmNode>({
      transport: transportRef.current,
      systemSuffix: () => aiReplyStyleSuffix(aiLangDirective),
      skill: composeSkills('docs+files+skills', '', [
        // the reader's starred files; empty while the user stars nothing —
        // buildContext then returns '' and the skill stays out of the way.
        // Mounted only when the bridge carries the kb channel at all: a test
        // mock or an older preload must not grow tools that cannot execute.
        ...(typeof window.desktop?.kbList === 'function'
          ? [
              createKnowledgeBaseSkill({
                listFiles: () => kbFilesRef.current,
                search: (query, limit) => window.desktop.kbSearch({ q: query, limit }),
                read: (path, offset) => window.desktop.kbRead(path, offset),
              }),
            ]
          : []),
        createDocsSkill(
          () => editorRef.current,
          numIds,
          () => (trackChangesRef.current ? { author: aiRevisionAuthor() } : undefined),
          () => commentsAccessRef.current,
          () => hfAccessRef.current,
          () => imageGenerationAvailable(settingsRef.current, gskLoggedInRef.current),
          () => ({
            write: (spec, onProgress, signal) => runDocWriterRef.current(spec, onProgress, signal),
          }),
          () => pageSetupAccessRef.current,
          () => docExtrasRef.current,
          () => notesAccessRef.current,
          () => mediaAnalysisAvailable(settingsRef.current, gskLoggedInRef.current),
          () => scopedRunRef.current,
        ),
        createFilesSkill(availableAttachments),
        createSkillsSkill(),
      ]),
      captureSnapshot: () => editorRef.current.getJSON() as PmNode,
      events: {
        onText: (text) => patchLastAssistant({ text }),
        onToolStart: (call) => {
          // Live "running" chip: replaced in place by onToolExecuted
          patchLastAssistant((last) => ({
            tools: [
              ...(last.tools ?? []),
              { name: call.name, summary: call.name.replace(/[_-]+/g, ' '), running: true },
            ],
          }))
        },
        onToolExecuted: ({ call, execution, snapshotBefore }) => {
          // The run's first pre-edit state wins so one roll-back undoes the whole run
          if (snapshotBefore && !runSnapshotRef.current) runSnapshotRef.current = snapshotBefore
          if (execution.mutated) {
            // tracking off: accept immediately (same tick, so the yellow never paints);
            // tracking on: revisions stay pending, handled in the Review tab
            if (!trackChangesRef.current) clearAiHighlights(true)
          }
          // mind maps ride the UI-only display side channel onto the message
          const display = execution.display
          const mindmap = display?.kind === 'mindmap' ? display.tree : undefined
          runToolsRef.current.push({
            name: call.name,
            summary: execution.summary,
            isError: execution.isError,
            input: safeJsonInput(call.input),
            output: execution.output
              ? execution.output.slice(0, PERSIST_TOOL_FIELD_MAX)
              : undefined,
          })
          patchLastAssistant((last) => {
            // Swap out the running placeholder pushed by onToolStart (parse-fail calls have none)
            const tools = [...(last.tools ?? [])]
            if (tools.at(-1)?.running) tools.pop()
            return {
              tools: [
                ...tools,
                {
                  name: call.name,
                  summary: execution.summary,
                  isError: execution.isError,
                  output: execution.output
                    ? execution.output.slice(0, TOOL_OUTPUT_MAX_CHARS)
                    : undefined,
                },
              ],
              ...(mindmap ? { mindmap } : {}),
            }
          })
        },
        onTurnEnd: () => {
          patchLastAssistant({ streaming: false })
          setChat((prev) =>
            boundChatHistory([...prev, { role: 'assistant', text: '', streaming: true }]),
          )
        },
        onUsage: (usage) => {
          runUsageRef.current = addTokenUsage(runUsageRef.current, usage)
          setSessionUsage((prev) => addTokenUsage(prev, usage))
          patchLastAssistant({ usage: runUsageRef.current })
        },
        onDone: ({ text, cancelled, turnLimit, truncated }) => {
          // module-level t: the loop instance is created only once; the component's t goes stale with the first-render closure
          const baseText = turnLimit
            ? [text, tModule('aiTurnLimit')].filter(Boolean).join('\n\n')
            : text || (cancelled ? tModule('aiStopped') : '')
          const finalText = truncated
            ? [baseText, tModule('aiTruncatedNote')].filter(Boolean).join('\n\n')
            : baseText
          patchLastAssistant((last) => ({
            streaming: false,
            turnLimit,
            text: finalText || (last.tools?.length ? last.text : tModule('aiNoReply')),
            // A stop mid-tool can leave a running placeholder behind — drop it
            tools: last.tools?.filter((tl) => !tl.running),
            snapshot: runSnapshotRef.current ?? undefined,
          }))
          setBusy(false)
          // App listens: a run that generated content into a never-saved document
          // triggers a silent first save with a content-derived file name
          window.dispatchEvent(new Event('ai-docs-run-done'))
          // persist outside the updater (a double-invoked updater would write history twice); tools stores the whole run's full activity.
          // Edits-only runs (tools ran, no text) persist too, or the whole turn vanishes from the restored transcript
          if (!cancelled && (finalText || runToolsRef.current.length > 0)) {
            persistMessage('assistant', finalText, runToolsRef.current)
          }
        },
        onError: (error) => {
          setChat((prev) => {
            const next = [...prev]
            const last = next.at(-1)
            if (last?.role === 'assistant') {
              next[next.length - 1] = {
                ...last,
                streaming: false,
                error,
                tools: last.tools?.filter((tl) => !tl.running),
                snapshot: runSnapshotRef.current ?? undefined,
              }
            }
            return boundChatHistory(next)
          })
          // Signed-out failures get an inline sign-in button; detected via
          // gsk status rather than matching the localized error text — but only
          // when Genspark is the provider: a BYOK user's error (e.g. their own
          // provider's rate limit) must not advertise a Genspark sign-in (genoffice#1948)
          void window.desktop
            .aiGskStatus()
            .then((status) => {
              if (status.loggedIn) return
              if ((settingsRef.current?.provider ?? 'genspark') !== 'genspark') return
              setChat((prev) => {
                const next = [...prev]
                const last = next.at(-1)
                if (last?.role === 'assistant' && last.error) {
                  next[next.length - 1] = { ...last, loginRequired: true }
                }
                return next
              })
            })
            .catch(() => {})
          setBusy(false)
        },
      },
    })
  }

  useEffect(() => {
    if (!preset) return
    // into the composer first, so the run consumes them like picked files; by path, safe when the effect runs twice
    if (preset.attachments?.length) {
      const seen = new Set(attachmentsRef.current.map((a) => a.path))
      const merged = [
        ...attachmentsRef.current,
        ...preset.attachments.filter((a) => !seen.has(a.path)),
      ]
      attachmentsRef.current = merged
      setAttachments(merged)
    }
    const running = loopRef.current?.busy || pendingSendRef.current
    if (preset.autoRun && !running) runWith(preset.text)
    else if (preset.autoRun) {
      // a run is under way: the request waits in the composer, after what is typed there
      setInput((typed) => (typed.trim() ? `${typed}\n${preset.text}` : preset.text))
      inputRef.current?.focus()
    } else {
      setInput(preset.text)
      inputRef.current?.focus()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [preset?.nonce])

  // keep the scope hint & quick actions in sync with the editor selection
  useEffect(() => {
    const bump = () => {
      if (editor.state.selection.empty) setScopePreviewOpen(false)
      setScopeTick((t) => t + 1)
    }
    editor.on('selectionUpdate', bump)
    editor.on('update', bump)
    return () => {
      editor.off('selectionUpdate', bump)
      editor.off('update', bump)
    }
  }, [editor])

  // A roll-back stays undoable from its reply until the document changes again. Undo in the
  // editor takes the roll-back back as well, so the reply follows that; any other change
  // retires the offer.
  useEffect(() => {
    const onDocChange = () => {
      const pending = rollbackUndoRef.current
      if (!pending) return
      const doc = editor.state.doc
      if (doc.eq(pending.afterDoc)) return
      rollbackUndoRef.current = null
      const undone = doc.eq(pending.beforeDoc)
      setChat((prev) => (undone ? unmarkRolledBack(prev) : settleRolledBack(prev)))
    }
    editor.on('update', onDocChange)
    return () => {
      editor.off('update', onDocChange)
    }
  }, [editor])

  // scope chip data, recomputed per render (the scope tick above keeps it fresh)
  const selectionText = scopeSelectionText(editor)
  const hasScopeSelection = selectionText.length > 0

  /** the × on the scope chip: collapse the selection so the run targets the whole document */
  const clearScopeSelection = () => {
    editor.commands.setTextSelection(editor.state.selection.to)
  }

  const selectionScopeQuote = (): AiScopeQuoteData | undefined => {
    const { from, to, empty } = editor.state.selection
    if (empty) return undefined
    const text = redactTextBetween(redactableDoc(editor), from, to, ' ').replace(/\s+/g, ' ').trim()
    if (!text) return undefined
    const words = countWords(text)
    return {
      label: selectionOnlyRef.current
        ? t('aiScopeOnlyQuote', { words })
        : t('aiScopeSelection', { words }),
      text: text.length > SCOPE_TEXT_MAX ? `${text.slice(0, SCOPE_TEXT_MAX)}…` : text,
    }
  }

  // the frozen-range highlight ends with the run, or as soon as the editor is focused again
  useEffect(() => {
    if (!busy) setInactiveSelectionShown(editor, false)
  }, [busy, editor])
  useEffect(() => {
    const off = () => setInactiveSelectionShown(editor, false)
    editor.on('focus', off)
    return () => {
      editor.off('focus', off)
    }
  }, [editor])

  /** [label](docnav://block/N) links in replies select and scroll to that block */
  const docNav = {
    scheme: DOC_NAV_SCHEME,
    onNavigate: (href: string) => {
      const index = parseDocNavHref(href)
      if (index !== null) navigateToBlock(editorRef.current, index)
    },
  }
  // [name](filenav:///abs/path) citations open the cited file in its own app
  const fileNav = createFileNav((path, page) => {
    void window.desktop.openSourcePath(path, page !== undefined ? { page } : undefined)
  })

  // `open` dep: re-expanding lands on messages streamed while collapsed
  // a sent query rests at the top of the stream; the reply follows unless the reader scrolls up
  const onLogScroll = useAiStreamScroll(logRef, stickToBottomRef, [chat, open])

  const run = () => runWith(input.trim(), input.trim(), undefined, undefined, true)

  /** Image attachments are read as base64 and go multimodal with this user message (≤5MB per image, max 20) */
  const MAX_IMAGES_PER_MESSAGE = 20
  const collectImageAttachments = async (atts: AttachmentMeta[]): Promise<AgentImage[]> => {
    const imageAtts = atts.filter((a) => ATTACHMENT_IMAGE_EXTS.has(a.ext))
    const images: AgentImage[] = []
    const failures: string[] = []
    for (const att of imageAtts.slice(0, MAX_IMAGES_PER_MESSAGE)) {
      const result = await window.desktop.readAttachmentImage(att.path)
      if (result.ok && result.base64 && result.mime) {
        images.push({ base64: result.base64, mime: result.mime })
      } else {
        failures.push(result.error ?? t('aiImageReadFail', { name: att.name }))
      }
    }
    if (imageAtts.length > MAX_IMAGES_PER_MESSAGE) {
      failures.push(t('aiTooManyImages', { max: MAX_IMAGES_PER_MESSAGE }))
    }
    if (failures.length > 0) {
      setAttachNotice(failures.join(';'))
      window.setTimeout(() => setAttachNotice(null), 5000)
    }
    return images
  }

  const runWith = (
    instruction: string,
    displayInstruction = instruction,
    attachmentsOverride?: AttachmentMeta[],
    /** null = a retry that had no scope; undefined = capture the live selection */
    retryScope?: AiScopeQuoteData | null,
    /** only the composer's own send takes the attached skills along */
    attachSkills = false,
  ) => {
    const loop = loopRef.current
    if (!instruction || !loop || loop.busy || pendingSendRef.current) return
    setInput('')
    // The message consumes the composer attachments: they ride along (echoed on the
    // bubble, images multimodal, files via the files skill) and the composer clears.
    const sentAtts = attachmentsOverride ?? attachmentsRef.current
    if (!attachmentsOverride && sentAtts.length > 0) {
      const seen = new Set(sentAttachmentsRef.current.map((a) => a.path))
      sentAttachmentsRef.current = [
        ...sentAttachmentsRef.current,
        ...sentAtts.filter((a) => !seen.has(a.path)),
      ]
      setAttachments([])
    }
    lastAttachmentsRef.current = sentAtts
    // skills ride with this one message only: the chips clear like attachments do
    const sentSkills = attachSkills ? attachedSkillsRef.current : []
    if (sentSkills.length > 0) setAttachedSkills([])
    // the queue batch and the continue action carry their own display text: no selection quote
    const scope =
      retryScope !== undefined
        ? (retryScope ?? undefined)
        : displayInstruction === instruction
          ? selectionScopeQuote()
          : undefined
    lastScopeRef.current = scope
    // the popover input / composer own the DOM selection now: keep the targeted range visible until the run ends
    if (scope) setInactiveSelectionShown(editor, true)
    if (instruction !== DOCS_CONTINUE_INSTRUCTION) instructionRef.current = instruction
    lastInstructionRef.current = instruction
    runToolsRef.current = []
    runSnapshotRef.current = null
    runUsageRef.current = undefined
    stickToBottomRef.current = true
    setChat((prev) =>
      boundChatHistory([
        ...prev,
        {
          role: 'user',
          text: displayInstruction,
          ...(sentAtts.length > 0 ? { attachments: sentAtts } : {}),
          ...(sentSkills.length > 0 ? { skills: sentSkills } : {}),
          ...(scope ? { scope } : {}),
        },
        { role: 'assistant', text: '', streaming: true },
      ]),
    )
    runStartedAtRef.current = Date.now()
    setWorkSince(runStartedAtRef.current)
    setBusy(true)
    // claimed before the async image read so Stop / New chat can flag this send at any point
    const generation = currentDocGeneration()
    const pending = { aborted: false }
    pendingSendRef.current = pending
    persistMessage('user', instruction, undefined, sentAtts, scope)
    // a rejected image read must not strand the run (busy would stay true forever): degrade to a no-image send
    void collectImageAttachments(sentAtts)
      .catch((): AgentImage[] => {
        setAttachNotice(t('aiImagesSendFailed'))
        window.setTimeout(() => setAttachNotice(null), 5000)
        return []
      })
      // a phased open still streaming its tail: the context must describe the whole document
      .then(async (images) => {
        await Promise.all([waitForFullContent(), refreshKbFiles()])
        // a newer send (after New chat) owns the panel now: leave its state alone
        if (pendingSendRef.current !== pending) return
        const body =
          !pending.aborted && currentDocGeneration() === generation
            ? await withSkillBodies(instruction, sentSkills)
            : instruction
        // Skill loading can also outlive a stop, new chat, or document switch.
        if (pendingSendRef.current !== pending) return
        pendingSendRef.current = null
        // the wait ended because another document replaced this one, or the
        // user stopped / reset the chat meanwhile: nothing to run
        if (pending.aborted || currentDocGeneration() !== generation) {
          setChat((prev) =>
            prev.filter(
              (m, i) => !(i === prev.length - 1 && m.role === 'assistant' && m.streaming),
            ),
          )
          setBusy(false)
          return
        }
        // decided in the same tick the skill builds its context, from the same selection.
        // Only a selection the scope chip shows (one with text) scopes the run.
        const scopedRun =
          selectionOnlyRef.current && scopeSelectionText(editorRef.current).length > 0
        scopedRunRef.current = scopedRun
        return loop.run(body, images, scopedRun ? { isolated: true } : undefined)
      })
  }

  /** the attached skills' full text in front of the request; a skill that vanished is skipped */
  const withSkillBodies = async (instruction: string, names: readonly string[]) => {
    if (names.length === 0) return instruction
    const bodies = await Promise.all(
      names.map(async (name) => {
        try {
          return { name, body: await window.desktop.skillText(name) }
        } catch {
          return null
        }
      }),
    )
    return withAttachedSkills(
      instruction,
      bodies.filter((b): b is { name: string; body: string } => b !== null),
    )
  }

  const listSkillsForMenu = async () =>
    (await window.desktop.skillsList()).map(({ name, description }) => ({ name, description }))
  const toggleSkill = (name: string) =>
    setAttachedSkills((prev) =>
      prev.includes(name) ? prev.filter((n) => n !== name) : [...prev, name],
    )

  const cancel = () => {
    msgQueue.hold()
    if (pendingSendRef.current) pendingSendRef.current.aborted = true
    loopRef.current?.cancel()
  }

  /** submit every still-anchored queued edit as one batch run */
  const sendQueue = () => {
    const loop = loopRef.current
    if (!loop || loop.busy || pendingSendRef.current || editQueue.length === 0) return
    const entries = liveItems(resolveQueue(editorRef.current, editQueue))
    if (entries.length === 0) {
      onQueueClear?.()
      return
    }
    const instruction = buildQueueInstruction(entries)
    const display = buildQueueSummary(t('aiQueueSubmitted', { count: entries.length }), entries)
    // consumed at send: the run rewrites the anchored passages, which would
    // orphan the anchors anyway; a failed run is retried via the retry action
    onQueueConsume?.(editQueue.map((item) => item.qid))
    runWith(instruction, display)
  }

  const retry = () =>
    runWith(
      lastInstructionRef.current,
      lastInstructionRef.current,
      lastAttachmentsRef.current,
      lastScopeRef.current ?? null,
    )

  const continueRun = () => runWith(DOCS_CONTINUE_INSTRUCTION, t('aiContinue'))

  /** Enter while a reply runs: the draft joins the queue above the composer */
  const enqueueDraft = () => {
    const text = input.trim()
    if (!text) return
    // snapshot + consume the composer attachments exactly like a send does: the
    // queued message owns them, and pump time hands them to runWith as an override
    const attachments = attachmentsRef.current
    if (attachments.length > 0) {
      const seen = new Set(sentAttachmentsRef.current.map((a) => a.path))
      sentAttachmentsRef.current = [
        ...sentAttachmentsRef.current,
        ...attachments.filter((a) => !seen.has(a.path)),
      ]
      setAttachments([])
    }
    msgQueue.enqueue(text, { attachments, scope: selectionScopeQuote() ?? null })
    setInput('')
  }

  const newChat = () => {
    msgQueue.clear()
    if (pendingSendRef.current) {
      pendingSendRef.current.aborted = true
      pendingSendRef.current = null
    }
    abandonWriter()
    loopRef.current?.reset()
    setBusy(false)
    rollbackUndoRef.current = null
    setChat([])
    // Restored history is painted above the live turn: without this the
    // previous conversation survives "New chat" on screen (#195).
    setHistoricChat([])
    // Unsent composer attachments would otherwise ride into the next chat's
    // file context (availableAttachments merges sent + live). The typed
    // draft itself is kept — only staged files are dropped.
    setAttachments([])
    setAttachedSkills([])
    setAttachNotice(null)
    sentAttachmentsRef.current = []
    inputRef.current?.focus()
  }

  const copyMessage = (text: string, idx: number) => {
    void navigator.clipboard.writeText(text)
    setCopiedIdx(idx)
    window.setTimeout(() => setCopiedIdx((cur) => (cur === idx ? null : cur)), 1200)
  }

  const mergeAttachments = (result: AttachmentAddResult | null) => {
    if (!result) return
    if (result.accepted.length > 0) {
      setAttachments((prev) => {
        const seen = new Set(prev.map((a) => a.path))
        return [...prev, ...result.accepted.filter((a) => !seen.has(a.path))]
      })
    }
    if (result.rejected.length > 0) {
      setAttachNotice(result.rejected.join(';'))
      window.setTimeout(() => setAttachNotice(null), 5000)
    }
  }

  const pickAttachments = async () => mergeAttachments(await window.desktop.pickAttachments())

  const onDrop = async (e: React.DragEvent) => {
    e.preventDefault()
    e.stopPropagation()
    setDragOver(false)
    const paths = Array.from(e.dataTransfer.files)
      .map((f) => window.desktop.getPathForFile(f))
      .filter(Boolean)
    if (paths.length > 0) mergeAttachments(await window.desktop.addAttachmentPaths(paths))
  }

  /** Files pasted into the input: ones with a local path go through regular attachments; pure bitmaps like screenshots hit a temp file first */
  const onPasteFiles = async (files: File[]) => {
    const paths: string[] = []
    for (const f of files) {
      const p = window.desktop.getPathForFile(f)
      if (p) {
        paths.push(p)
        continue
      }
      const ext = PASTE_MIME_EXT[f.type] ?? f.name.split('.').pop()?.toLowerCase() ?? 'bin'
      mergeAttachments(await window.desktop.addPastedImage(await f.arrayBuffer(), ext))
    }
    if (paths.length > 0) mergeAttachments(await window.desktop.addAttachmentPaths(paths))
  }

  const removeAttachment = (path: string) =>
    setAttachments((prev) => prev.filter((a) => a.path !== path))

  const toggleTrackChanges = () => {
    if (trackChangesLocked) return
    onTrackChangesToggle?.()
  }

  /** Replace the whole document with a kept copy, as loading one does */
  const putDocument = (content: PmNode) => {
    editor
      .chain()
      .setMeta(TABLE_TRAILING_SKIP, true)
      .setMeta(PERM_REGIONS_LOAD, true)
      .setMeta(SECTION_GUARD_PASS, true)
      .setContent(content as never)
      .run()
  }

  const rollback = (entryIdx: number, snapshot: PmNode) => {
    // an earlier roll-back can no longer be undone: this one starts from the document as it is
    rollbackUndoRef.current = null
    const before = editor.getJSON() as PmNode
    const beforeDoc = editor.state.doc
    putDocument(snapshot)
    rollbackUndoRef.current = { before, beforeDoc, afterDoc: editor.state.doc }
    // The document rewound to before this turn: this reply and every later one say so
    setChat((prev) => markRolledBack(prev, entryIdx))
  }

  /** Put back the document the last roll-back replaced */
  const undoRollback = () => {
    const pending = rollbackUndoRef.current
    if (busy || !pending) return
    rollbackUndoRef.current = null
    putDocument(pending.before)
    setChat((prev) => unmarkRolledBack(prev))
  }

  const resizeCleanupRef = useRef<(() => void) | null>(null)
  useEffect(() => () => resizeCleanupRef.current?.(), [])

  /** Drag the inner panel edge to resize from the selected window side. */
  const startResize = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault()
    const resizer = e.currentTarget
    setResizing(true)
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    const onMove = (ev: PointerEvent) => {
      const w = clampAiPanelWidth(aiPanelWidthAtPointer(ev.clientX))
      preferredWidthRef.current = w
      setPanelWidth(w)
    }
    let done = false
    const cleanup = () => {
      if (done) return
      done = true
      resizeCleanupRef.current = null
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', cleanup)
      window.removeEventListener('pointercancel', cleanup)
      resizer.removeEventListener('lostpointercapture', cleanup)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
      setResizing(false)
      saveAiPanelWidth(PANEL_WIDTH_KEY, preferredWidthRef.current)
    }
    resizeCleanupRef.current = cleanup
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', cleanup)
    window.addEventListener('pointercancel', cleanup)
    // lostpointercapture also fires if the resizer is unmounted mid-drag (panel collapse)
    resizer.addEventListener('lostpointercapture', cleanup)
    resizer.setPointerCapture(e.pointerId)
  }

  // collapsed: rail only — after all hooks, so the instance and its state survive
  if (!open) {
    // the sidebar setting is off: nothing to show until an explicit AI action opens the panel
    if (hideRail) return null
    return (
      <button
        className="ai-rail"
        data-tip={t('appExpandAiPanel')}
        aria-label={t('appExpandAiPanel')}
        onClick={onExpand}
      >
        <GensparkMark size={22} />
      </button>
    )
  }

  // which assistant rounds share one work-session row (cheap: one pass over the bounded transcript)
  const workPlan = planWorkSessions(chat)

  return (
    <GensparkPanel
      ref={asideRef}
      title={t('aiPanelTitle')}
      style={{ width: '100%' }}
      dir={isRtl ? 'rtl' : undefined}
      className={`${dragOver ? 'ai-panel-dragover' : ''}${resizing ? ' ai-panel-resizing' : ''}`}
      onDragOver={(e) => {
        if (e.dataTransfer.types.includes('Files')) {
          e.preventDefault()
          e.stopPropagation()
          setDragOver(true)
        }
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setDragOver(false)
      }}
      onDrop={onDrop}
      leading={
        <div
          className="ai-panel-resizer"
          onPointerDown={startResize}
          role="separator"
          aria-orientation="vertical"
          aria-label={t('aiPanelTitle')}
        />
      }
      actions={
        <>
          {(chat.length > 0 || historicChat.length > 0) && (
            <button
              className="ai-header-btn"
              onClick={newChat}
              data-tip={t('aiNewChatTitle')}
              aria-label={t('aiNewChatTitle')}
            >
              <IconNewChat size={15} />
            </button>
          )}
          {onCollapse && (
            <button
              className="ai-header-btn ai-panel-collapse"
              onClick={onCollapse}
              data-tip={t('aiCollapseTitle')}
              aria-label={t('aiCollapseTitle')}
            >
              <IconSidebarCollapse size={15} />
            </button>
          )}
        </>
      }
    >
      <GensparkChat ref={logRef} onScroll={onLogScroll}>
        {/* past conversation (read-only transcript, not fed to the model), shown continuously with the current turn */}
        {historicChat.length > 0 && (
          <>
            {historicChat.map((entry, i) => (
              <div key={`h${i}`} className={`ai-msg ai-msg-${entry.role} ai-msg-historic`}>
                {entry.role === 'user' && entry.scope && <AiScopeQuote scope={entry.scope} />}
                {entry.role === 'user' && entry.attachments && entry.attachments.length > 0 && (
                  <SentAttachments atts={entry.attachments} previews={attachmentPreviews} />
                )}
                {entry.role === 'user' && entry.skills && (
                  <AiSkillChips lang={lang} names={entry.skills} />
                )}
                {entry.tools && entry.tools.length > 0 && (
                  <AiWorkSession
                    steps={entry.tools}
                    running={false}
                    since={null}
                    workingLabel={t('aiGroupWorking')}
                    doneLabel={t('aiWorkedSteps', { n: entry.tools.length })}
                  />
                )}
                {entry.text && (
                  <div dir="auto">
                    <Markdown text={entry.text} navs={[docNav, fileNav]} />
                  </div>
                )}
              </div>
            ))}
            <div className="ai-history-sep">{t('aiHistorySep')}</div>
          </>
        )}
        {chat.length === 0 && historicChat.length === 0 && (
          <GensparkEmptyState
            title={t(docEmpty ? 'aiEmptyDraftTitle' : 'aiEmptyTitle')}
            body={
              <>
                {t(docEmpty ? 'aiEmptyDraftBody1' : 'aiEmptyBody1')}{' '}
                {t(docEmpty ? 'aiEmptyDraftBody2' : 'aiEmptyBody2')}
              </>
            }
            prompts={(docEmpty ? DRAFT_STARTER_PROMPTS : EDIT_STARTER_PROMPTS).map((p) => ({
              label: t(p),
              onSelect: () => {
                setInput(t(p))
                inputRef.current?.focus()
              },
            }))}
          />
        )}
        {chat.map((entry, i) => {
          const isLast = i === chat.length - 1
          // Action row appears once per completed reply: on the turn's final segment only
          // (mid-turn segments have a following assistant entry; the live turn ends when !busy)
          const nextEntry = chat[i + 1]
          const turnEnded = nextEntry ? nextEntry.role === 'user' : !busy
          const showToolbar =
            entry.role === 'assistant' &&
            !entry.streaming &&
            turnEnded &&
            // edits-only turns have no text but still carry the rollback point
            !!(entry.text || entry.error || entry.snapshot || entry.rolledBack)
          // Rounds with no prose between them share one work session, drawn by the first
          const sessionSpan = workPlan.owners.get(i)
          const inSession = sessionSpan !== undefined || workPlan.absorbed.has(i)
          const sessionSteps = sessionSpan?.flatMap((j) => chat[j]?.tools ?? [])
          // still working while the live turn's tail is part of this session (a step
          // is running, or the model is deciding the next one)
          const sessionRunning =
            busy && sessionSpan !== undefined && sessionSpan.at(-1) === chat.length - 1
          // the request's token total shows once, at the end of its reply's action row, after
          // the run ends (earlier rounds only hold running subtotals of the same figure)
          const showUsage = entry.role === 'assistant' && !!entry.usage && turnEnded
          // the session row carries the running state for its rounds
          const showTyping =
            entry.role === 'assistant' && !entry.text && !!entry.streaming && !inSession
          const showContinue = !!entry.turnLimit && isLast && !busy
          if (
            entry.role === 'assistant' &&
            !entry.text &&
            !entry.error &&
            !sessionSteps &&
            !showTyping &&
            !showUsage &&
            !showToolbar &&
            !showContinue &&
            !entry.mindmap &&
            !entry.loginRequired
          ) {
            return null
          }
          return (
            <div
              key={i}
              className={`ai-msg ai-msg-${entry.role}${entry.role === 'assistant' && entry.streaming ? ' ai-msg-streaming' : ''}`}
            >
              {entry.role === 'user' && entry.scope && <AiScopeQuote scope={entry.scope} />}
              {entry.role === 'user' && entry.attachments && entry.attachments.length > 0 && (
                <SentAttachments atts={entry.attachments} previews={attachmentPreviews} />
              )}
              {entry.role === 'user' && entry.skills && (
                <AiSkillChips lang={lang} names={entry.skills} />
              )}
              {showTyping ? (
                <span className="ai-typing-row">
                  <AiTypingIndicator
                    label={chat[i - 1]?.role === 'assistant' ? t('aiWorking') : t('aiThinking')}
                  />
                </span>
              ) : entry.role === 'assistant' ? (
                entry.text && (
                  <div dir="auto">
                    <Markdown text={entry.text} navs={[docNav, fileNav]} />
                  </div>
                )
              ) : (
                <span dir="auto">{entry.text}</span>
              )}
              {sessionSteps && (
                <AiWorkSession
                  steps={sessionSteps}
                  running={sessionRunning}
                  since={sessionRunning ? workSince : null}
                  workingLabel={t('aiGroupWorking')}
                  doneLabel={t('aiWorkedSteps', {
                    n: sessionSteps.filter((step) => !step.running).length,
                  })}
                />
              )}
              {entry.mindmap && (
                <MindMapCard
                  tree={entry.mindmap}
                  onAsk={(label) => {
                    setInput(t('aiMindMapAskPrompt', { label }))
                    inputRef.current?.focus()
                  }}
                  onJumpBlock={(index) => navigateToBlock(editorRef.current, index)}
                  onInsert={(svg, size) => {
                    const editor = editorRef.current
                    if (!editor || !entry.mindmap) return
                    insertSvgAsPng(editor, svg, size, t('aiMindMapTitle')).catch((err: unknown) =>
                      showToast(err instanceof Error ? err.message : String(err), 'error'),
                    )
                  }}
                />
              )}
              {entry.error && (
                <div className="ai-msg-error">{t('aiErrorPrefix', { error: entry.error })}</div>
              )}
              {entry.loginRequired && (
                <GensparkLoginButton onClick={() => void window.desktop.aiGskLogin()}>
                  {t('aiGskLoginBtn')}
                </GensparkLoginButton>
              )}
              {/* reply footer: actions lead, the request's token total rests at the far end */}
              {(showToolbar || showUsage) && (
                <div className="ai-msg-toolbar">
                  {entry.text && (
                    <button
                      className="ai-msg-tool-btn"
                      onClick={() => copyMessage(entry.text, i)}
                      aria-label={t('aiCopyReplyTitle')}
                      data-tip={t('aiCopyReplyTitle')}
                    >
                      {copiedIdx === i ? (
                        <svg
                          width="14"
                          height="14"
                          viewBox="0 0 24 24"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.8"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        >
                          <polyline points="20 6 9 17 4 12" />
                        </svg>
                      ) : (
                        <svg
                          className="ai-copy-glyph"
                          width="18"
                          height="18"
                          viewBox="0 0 20 20"
                          fill="none"
                        >
                          <path
                            d="M14.6113 5.34253C16.0608 5.3428 17.2363 6.518 17.2363 7.96753V15.5066C17.2361 16.956 16.0607 18.1313 14.6113 18.1316H7.07227C5.62267 18.1316 4.44751 16.9561 4.44727 15.5066V7.96753C4.44732 6.51783 5.62255 5.34253 7.07227 5.34253H14.6113ZM7.07227 6.59253C6.31291 6.59253 5.69732 7.20819 5.69727 7.96753V15.5066C5.69751 16.2658 6.31302 16.8816 7.07227 16.8816H14.6113C15.3703 16.8813 15.9861 16.2656 15.9863 15.5066V7.96753C15.9863 7.20835 15.3705 6.5928 14.6113 6.59253H7.07227ZM10.0176 2.8689C10.3626 2.86905 10.6426 3.14882 10.6426 3.4939C10.6425 3.83888 10.3626 4.11874 10.0176 4.1189H4.59961C3.84022 4.1189 3.22461 4.73451 3.22461 5.4939V11.324C3.22433 11.6689 2.94461 11.949 2.59961 11.949C2.25461 11.949 1.97489 11.6689 1.97461 11.324V5.4939C1.97461 4.04415 3.14987 2.8689 4.59961 2.8689H10.0176Z"
                            fill="currentColor"
                          />
                        </svg>
                      )}
                    </button>
                  )}
                  {showToolbar && isLast && !busy && lastInstructionRef.current && (
                    <button
                      className="ai-msg-tool-btn"
                      onClick={retry}
                      aria-label={t('aiRegenerateTitle')}
                      data-tip={t('aiRegenerateTitle')}
                    >
                      <GensparkRetryIcon />
                    </button>
                  )}
                  {entry.rolledBack && !entry.rollbackUndo && (
                    <>
                      <span className="ai-rollback-sep" aria-hidden />
                      <AiRolledBackNote label={t('aiRolledBack')} />
                    </>
                  )}
                  {entry.rollbackUndo && (
                    <>
                      <span className="ai-rollback-sep" aria-hidden />
                      <AiRollbackButton
                        reapply
                        label={t('aiRollbackUndo')}
                        disabled={busy}
                        onClick={undoRollback}
                      />
                    </>
                  )}
                  {entry.snapshot && !entry.rolledBack && (
                    <>
                      {/* hairline between reply actions (icons) and the document action (icon+label);
                          CSS shows it only when an icon button actually precedes it */}
                      <span className="ai-rollback-sep" aria-hidden />
                      <AiRollbackButton
                        label={t('aiRollback')}
                        disabled={busy}
                        onClick={() => rollback(i, entry.snapshot!)}
                      />
                    </>
                  )}
                  {showUsage && entry.usage && (
                    <AiUsageChip usage={entry.usage} conversation={sessionUsage} lang={lang} />
                  )}
                </div>
              )}
              {showContinue && (
                <button className="ai-continue-btn" onClick={continueRun}>
                  {t('aiContinue')}
                </button>
              )}
            </div>
          )
        })}
      </GensparkChat>

      <div className="ai-composer">
        {attachNotice && <div className="ai-attach-notice">{attachNotice}</div>}
        {activePartial && (
          <div className="ai-queue ai-partial-card" role="group" aria-label={t('aiPartialTitle')}>
            <div className="ai-queue-head">
              <span className="ai-queue-title">{t('aiPartialTitle')}</span>
            </div>
            <div className="ai-queue-hint">
              {t('aiPartialBody', { blocks: activePartial.blocks })}
            </div>
            <div className="ai-queue-foot">
              <button
                type="button"
                className="ai-queue-discard"
                onClick={() => decidePartial(false)}
              >
                {t('aiPartialDiscard')}
              </button>
              <button type="button" className="ai-queue-send" onClick={() => decidePartial(true)}>
                {t('aiPartialAdopt')}
              </button>
            </div>
          </div>
        )}
        {revisionCount > 0 && (
          <div className="ai-revision-bar" role="group" aria-label={t('aiRevisionBarTitle')}>
            <button
              type="button"
              className={`ai-revision-count${revisionListShown ? ' open' : ''}`}
              disabled={reviewGroups.length === 0}
              aria-expanded={revisionListShown}
              onClick={() => setRevisionListOpen((v) => !v)}
            >
              {/* the rows below are what is counted; with no list to show, the document's own count */}
              {t('aiRevisionCount', { count: reviewGroups.length || revisionCount })}
              {reviewGroups.length > 0 && <span className="ai-revision-chevron" aria-hidden />}
            </button>
            <button
              type="button"
              className="ai-queue-discard"
              disabled={reviewLocked}
              onClick={() => onRevisions?.('reject')}
            >
              {t('aiRevisionRejectAll')}
            </button>
            <button
              type="button"
              className="ai-queue-send"
              disabled={reviewLocked}
              onClick={() => onRevisions?.('accept')}
            >
              {t('aiRevisionAcceptAll')}
            </button>
            {revisionListShown && (
              <div className="ai-revision-list">
                {reviewGroups.map((g) => {
                  const first = g.entries[0]!.rev
                  const revs = g.entries.map((e) => e.rev)
                  const active = g.entries.some((e) => e.index === activeReviewIndex)
                  // going to a change selects all of it in the document, so where it
                  // is and how much it covers show there, not only where it starts
                  const span = first.story
                    ? first
                    : {
                        ...first,
                        from: Math.min(...revs.map((r) => r.from)),
                        to: Math.max(...revs.map((r) => r.to)),
                      }
                  return (
                    <div
                      key={first.story?.id ?? `${first.from}-${first.kind}-${first.author}`}
                      className={`ai-revision-row${active ? ' active' : ''}`}
                      onClick={() => onRevisionSelect?.(span)}
                    >
                      {/* what the change is, then its text; a rewrite shows the text
                          that goes over the text that comes; a change outside the
                          body says where */}
                      <span className="ai-revision-row-kind">
                        {t(g.kind === 'single' ? KIND_LABEL[first.kind] : GROUP_KIND_LABEL[g.kind])}
                      </span>
                      <span className="ai-revision-row-main">
                        {g.kind === 'replace' ? (
                          <span className="ai-revision-row-pair">
                            <del className="ai-revision-row-text">{g.text}</del>
                            <ins className="ai-revision-row-text">{g.newText}</ins>
                          </span>
                        ) : (
                          g.text && <span className="ai-revision-row-text">{g.text}</span>
                        )}
                        {first.story && (
                          <span className="ai-revision-row-where">
                            {t(STORY_LABEL[first.story.kind])}
                          </span>
                        )}
                      </span>
                      <div className="ai-revision-row-actions">
                        <button
                          type="button"
                          className="ai-revision-reject"
                          disabled={reviewLocked}
                          onClick={(ev) => {
                            ev.stopPropagation()
                            onRevisionRanges?.('reject', revs)
                          }}
                        >
                          {t('appRevReject')}
                        </button>
                        <button
                          type="button"
                          className="ai-revision-accept"
                          disabled={reviewLocked}
                          onClick={(ev) => {
                            ev.stopPropagation()
                            onRevisionRanges?.('accept', revs)
                          }}
                        >
                          {t('appRevAccept')}
                        </button>
                      </div>
                    </div>
                  )
                })}
              </div>
            )}
          </div>
        )}
        <EditQueueCard
          items={editQueue}
          editor={editor}
          busy={busy}
          onEditInstruction={(qid, text) => onQueueEditInstruction?.(qid, text)}
          onRemove={(qid) => onQueueRemove?.(qid)}
          onDiscardAll={() => onQueueClear?.()}
          onSend={sendQueue}
          onFocus={(qid) => onQueueFocus?.(qid)}
        />
        <GensparkComposer
          queueStrip={
            <AiQueueStrip
              items={msgQueue.queued}
              labels={AI_QUEUE_LABELS[lang]}
              onUpdate={msgQueue.update}
              onRemove={msgQueue.remove}
              onClear={msgQueue.clear}
              paused={msgQueue.paused}
              onTogglePause={msgQueue.togglePaused}
              onMove={msgQueue.move}
            />
          }
          onQueue={enqueueDraft}
          queuePlaceholder={AI_QUEUE_LABELS[lang].queuePlaceholder}
          header={
            (hasScopeSelection || attachments.length > 0 || attachedSkills.length > 0) && (
              <>
                <AiSkillChips lang={lang} names={attachedSkills} onRemove={toggleSkill} />
                {hasScopeSelection && (
                  <div className="ai-scope-row">
                    <span className="ai-scope-hint">
                      <button
                        type="button"
                        className="ai-scope-label"
                        onClick={() => setScopePreviewOpen((v) => !v)}
                        aria-expanded={scopePreviewOpen}
                        data-tip={t('aiScopeSelectionTip')}
                      >
                        {t('aiScopeSelection', { words: countWords(selectionText) })}
                      </button>
                      <button
                        type="button"
                        className="ai-scope-clear"
                        onClick={clearScopeSelection}
                        data-tip={t('aiScopeClearTitle')}
                        aria-label={t('aiScopeClearTitle')}
                      >
                        <svg width="12" height="12" viewBox="0 0 32 32" aria-hidden>
                          <path
                            d="M24 9.4L22.6 8L16 14.6L9.4 8L8 9.4l6.6 6.6L8 22.6L9.4 24l6.6-6.6l6.6 6.6l1.4-1.4l-6.6-6.6L24 9.4z"
                            fill="currentColor"
                          />
                        </svg>
                      </button>
                    </span>
                    <button
                      type="button"
                      className={`ai-track-btn ai-scope-only-btn${selectionOnly ? ' on' : ''}`}
                      onClick={() => setSelectionOnly((v) => !v)}
                      aria-pressed={selectionOnly}
                      data-tip={t(selectionOnly ? 'aiScopeOnlyOnTitle' : 'aiScopeOnlyOffTitle')}
                    >
                      <span className="ai-track-label">{t('aiScopeOnly')}</span>
                    </button>
                    {scopePreviewOpen && (
                      <div className="ai-scope-preview">
                        {selectionText.length > 400
                          ? `${selectionText.slice(0, 400)}…`
                          : selectionText}
                      </div>
                    )}
                  </div>
                )}
                {attachments.length > 0 && (
                  <div className="ai-attachments" onScroll={onAttachmentsScroll}>
                    {attachments.map((a) =>
                      ATTACHMENT_IMAGE_EXTS.has(a.ext) ? (
                        <span key={a.path} className="ai-attachment-thumb" data-tip={a.path}>
                          {attachmentPreviews[a.path] ? (
                            <img src={attachmentPreviews[a.path]} alt={a.name} />
                          ) : (
                            <span className="ai-attachment-thumb-pending" aria-hidden>
                              <img src={fileImageIcon} alt="" />
                            </span>
                          )}
                          <button
                            className="ai-attachment-thumb-remove"
                            onClick={() => removeAttachment(a.path)}
                            data-tip={t('aiRemoveAttachmentTitle')}
                            aria-label={t('aiRemoveAttachmentTitle')}
                          >
                            <svg width="16" height="16" viewBox="0 0 32 32" aria-hidden>
                              <path
                                d="M24 9.4L22.6 8L16 14.6L9.4 8L8 9.4l6.6 6.6L8 22.6L9.4 24l6.6-6.6l6.6 6.6l1.4-1.4l-6.6-6.6L24 9.4z"
                                fill="currentColor"
                                stroke="currentColor"
                                strokeWidth="0.25"
                              />
                            </svg>
                          </button>
                        </span>
                      ) : (
                        <span key={a.path} className="ai-attachment-card" data-tip={a.path}>
                          <span className="ai-attachment-card-icon">
                            <AttachmentCardIcon ext={a.ext} />
                          </span>
                          <span className="ai-attachment-card-meta">
                            <span className="ai-attachment-card-name">
                              {truncateCardName(a.name)}
                            </span>
                            <span className="ai-attachment-card-size">
                              {formatAttachmentSize(a.sizeBytes)}
                            </span>
                          </span>
                          <button
                            className="ai-attachment-thumb-remove"
                            onClick={() => removeAttachment(a.path)}
                            data-tip={t('aiRemoveAttachmentTitle')}
                            aria-label={t('aiRemoveAttachmentTitle')}
                          >
                            <svg width="16" height="16" viewBox="0 0 32 32" aria-hidden>
                              <path
                                d="M24 9.4L22.6 8L16 14.6L9.4 8L8 9.4l6.6 6.6L8 22.6L9.4 24l6.6-6.6l6.6 6.6l1.4-1.4l-6.6-6.6L24 9.4z"
                                fill="currentColor"
                                stroke="currentColor"
                                strokeWidth="0.25"
                              />
                            </svg>
                          </button>
                        </span>
                      ),
                    )}
                  </div>
                )}
              </>
            )
          }
          value={input}
          busy={busy}
          placeholder={t('aiInputPlaceholder')}
          hintIdle={t('aiHintIdle')}
          hintBusy={t('aiHintBusy')}
          hintIdleTitle={t('aiHintIdleTitle')}
          sendLabel={t('aiSend')}
          stopLabel={t('aiStop')}
          textareaRef={inputRef}
          onChange={setInput}
          onSend={run}
          onStop={cancel}
          onPasteFiles={(files) => void onPasteFiles(files)}
          footerStart={
            <>
              <AiSkillsMenu
                lang={lang}
                listSkills={listSkillsForMenu}
                selected={attachedSkills}
                onToggle={toggleSkill}
                onAddFile={() => void pickAttachments()}
                onManage={() => void window.desktop.openSkillsSettings?.()}
              />
              <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />
              <button
                type="button"
                className={`ai-track-btn${trackChanges ? ' on' : ''}`}
                onClick={toggleTrackChanges}
                aria-pressed={trackChanges}
                disabled={trackChangesLocked}
                data-tip={trackChanges ? t('aiTrackOnTitle') : t('aiTrackOffTitle')}
              >
                {/* 18px: draws about 14 x 15px, the size (and area) of the lined icons in Genspark's pills */}
                <IconTrackChangesPill size={18} />
                <span className="ai-track-label">{t('aiTrackChanges')}</span>
              </button>
            </>
          }
        />
      </div>
    </GensparkPanel>
  )
}
