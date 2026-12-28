import {
  aiPanelWidthAtPointer,
  AiModelPicker,
  type AiModelPickerBridge,
  AiSkillChips,
  AiSkillsMenu,
  useImeEnterGuard,
  AiWorkSession,
  GensparkRetryIcon,
  planWorkSessions,
  aiReplyStyleSuffix,
  ReplyStylePicker,
} from '@genoffice/ui'
import React, { useEffect, useRef, useState } from 'react'
import {
  AgentLoop,
  composeSkills,
  withAttachedSkills,
  IPC_STREAM_SILENCE_TIMEOUT_MS,
  type AgentImage,
  type ToolDisplay,
} from '@genoffice/agent-core'
import type { RenderSlide } from '@genoffice/pptx-render'
import {
  activeMediaConfig,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
} from '@genoffice/ai-provider/browser'
import { generatedImageDisplayUrl } from '@genoffice/electron-utils/generated-image-url'
import type { AiSettings, AttachmentAddResult, AttachmentMeta } from '../../shared/ipc'
import { ATTACHMENT_IMAGE_EXTS } from '../../shared/ipc'
import {
  AI_PANEL_WIDTH_DEFAULT,
  AttachmentCardIcon,
  clampAiPanelWidth,
  fileImageIcon,
  formatAttachmentSize,
  SentAttachments,
  truncateCardName,
} from '@genoffice/ui'
import {
  createSlidesSkill,
  type DeckAccess,
  type ClarifyQuestion,
  type DeckProgressEvent,
} from './slides-skill'
import {
  imagePickRequest,
  outlineRequest,
  pageRejectedFollowUp,
  pageRequest,
  parseImagePick,
  parseImagePickSearch,
  styleRequest,
} from '@genoffice/pipelines/slides/prompts'
import { parseDeckStyle } from '@genoffice/pipelines/slides/deck-style'
import { generatePage, pagePromptVariant, pageRequestsWithCap } from './page-generate'
import { createPageDraftBoard, createPageDraftFeed, type PageDraft } from './page-draft'
import {
  buildFontMenu,
  withNamedFamilies,
  prepareStyleFonts,
  rewriteSpecFonts,
  scriptOfText,
  type FontOption,
  type StyleFonts,
} from './style-fonts'
import { loadSystemFontFamilies } from '../system-fonts'
import { generateOutline } from './outline-generate'
import { EditQueueCard } from './EditQueueCard'
import { deriveDeckProgressView, type DeckProgressSnapshot } from './deck-progress-view'
import {
  buildPageInstruction,
  groupByPage,
  resolveQueue,
  type EditQueueItem,
  type ResolveFailure,
} from './edit-queue'
import { createFilesSkill } from './files-skill'
import { createElectronTransport } from './transport'
import { renderSlidesToPngBase64 } from '../export-render'
import {
  isQcEnabled,
  isUnsupportedImageInputError,
  mergeQcPages,
  NO_SCREENSHOT_NOTE,
  qcGaveNoVerdict,
  qcSlidePage,
  QC_MAX_TRUNCATED_IN_A_ROW,
  screenshotAllowed,
  settingsSupportVision,
} from './slide-qc'
import { useI18n, t as tGlobal, aiLangDirective, getLang, type TFunc } from '../i18n/locale'
import {
  AiQueueStrip,
  AI_QUEUE_LABELS,
  AiScopeQuote,
  AiUsageChip,
  Markdown,
  addTokenUsage,
  useAiPanelPrefs,
  useAiStreamScroll,
  useChatRunQueue,
  type AiScopeQuoteData,
  type AiTokenUsageView,
  AiRollbackButton,
  AiRolledBackNote,
  markRolledBack,
  settleRolledBack,
  unmarkRolledBack,
  IconComposerEnter,
  IconComposerStop,
  IconNewChat,
  IconSidebarCollapse,
} from '@genoffice/ui'
import { GensparkMark } from '../components/icons'
import { showToast } from '../components/toast-bus'

interface ToolActivity {
  name: string
  summary: string
  /** still executing: rendered as a spinner chip, replaced in place when the tool finishes */
  running?: boolean
  isError?: boolean
  /** Full tool output (truncated to 2000 chars) */
  output?: string
  /**
   * Side-channel display data: structured UI data filled by tools, not in LLM context.
   * Takes priority over name-based inference.
   */
  display?: ToolDisplay
}

/** Max stored chars of tool output (UI-side truncation, doesn't affect what the LLM receives) */
const TOOL_OUTPUT_MAX_CHARS = 2000

/** Clipboard bitmap MIME → attachment extension (matches ATTACHMENT_IMAGE_EXTS) */
const PASTE_MIME_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
}

/** File-type icons for attachment cards (Genspark attachment icon set); exts the
 *  attachment allowlist doesn't accept yet are mapped ahead so they light up when added */

/** Cap on tool args/output persisted to the transcript (the store layer has another 16k truncation fallback) */
const PERSIST_TOOL_FIELD_MAX = 16_000

/** Tool args → JSON string (truncated; returns undefined on serialization failure, doesn't block persistence) */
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
  /** the run failed because Genspark is signed out — render an inline sign-in button */
  loginRequired?: boolean
  tools?: ToolActivity[]
  /** Generation progress card (only one per turn, replaced in real time) */
  deckProgress?: DeckProgressSnapshot
  /** Id of the main-process rollback point for this turn's deck edits — rendered as an inline roll-back action */
  snapshot?: number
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

/** The deck as text: two decks that render the same compare equal */
const deckKey = (deck: RenderSlide[]): string => JSON.stringify(deck)

/** Empty deck → generation starters; deck with content → polish starters */
const starterPrompts = (t: TFunc, deckEmpty: boolean): string[] =>
  deckEmpty
    ? [t('aiStarterGenReport'), t('aiStarterGenLaunch'), t('aiStarterGenTraining')]
    : [t('aiStarterPolishTitle'), t('aiStarterTighten'), t('aiStarterProofread')]

interface AiPanelProps {
  slides: RenderSlide[]
  current: number
  selectedIds: string[]
  /** no slide carries real content yet — the empty-state copy offers generation instead of polish */
  deckEmpty?: boolean
  /** Decoded image cache from App (SlideThumb needs it) — powers AI-vision slide screenshots */
  images: Map<string, HTMLImageElement>
  applySlide: (slideIndex: number, updated: RenderSlide) => void
  applyDeck: (slides: RenderSlide[], goTo?: number) => void
  fitWidthPx: number
  settings: AiSettings
  /** Preset instruction pushed from the ribbon/start screen; sent immediately when autoRun. When displayText exists the chat bubble shows only it while the full text still goes to the model.
      attachments are local files added in the start-screen input, taking effect with the first message.
      slideShot attaches a rendering of the current slide so the model sees what it's editing (AI Beautify) */
  preset?: {
    text: string
    nonce: number
    autoRun?: boolean
    displayText?: string
    attachments?: AttachmentMeta[]
    slideShot?: boolean
    scope?: AiScopeQuoteData
  } | null
  /** false shows only the collapsed rail; the component stays mounted so panel state survives */
  open?: boolean
  /** the sidebar setting is off: render nothing while collapsed instead of the rail */
  hideRail?: boolean
  /** expand from the collapsed rail */
  onExpand?: () => void
  onCollapse?: () => void
  /** Visible rollback action; uses the same main-process history as Cmd/Ctrl+Z. */
  onUndo?: () => void
  /** Callback to update the path after AI generation lands on disk (title bar sync) */
  onPathChange?: (path: string) => void
  /** The page being written, as far as it is; null when none is */
  onPageDraft?: (draft: PageDraft | null) => void
  /** Flush pending editor state (e.g. the speaker-notes draft) right before an AI run edits the deck, so a stale draft cannot overwrite what the run writes */
  onBeforeRun?: () => Promise<void> | void
  /** Generation progress callback (for the canvas top progress bar) */
  onDeckProgress?: (event: DeckProgressEvent | null) => void
  /** Absolute path of the currently open file (for chat history persistence) */
  currentFilePath?: string | null
  /** Pending element-scoped edits; owned by App, which also holds selection/navigation */
  editQueue?: EditQueueItem[]
  onQueueEditInstruction?: (key: string, instruction: string) => void
  onQueueRemove?: (key: string) => void
  onQueueClear?: () => void
  /** Jump to the item's page and select its elements */
  onQueueFocus?: (key: string) => void
  /** Drop the items a submission finished with (successful and unrunnable alike) */
  onQueueConsume?: (keys: string[]) => void
}

/** Some locales already end the label with an ellipsis — normalize to exactly one. */
function withEllipsis(label: string): string {
  return `${label.replace(/(?:…|\.{3})+$/u, '')}…`
}

/** Two-phase waiting→thinking indicator (mirrors AiTypingIndicator in packages/ui):
 *  grow/shrink blue dots first, then after ~1.2s only the shimmering "Thinking…" text — never both at once. */
function AiTypingIndicator({ label }: { readonly label: string }) {
  const [elapsed, setElapsed] = useState(0)
  const [showLabel, setShowLabel] = useState(false)

  useEffect(() => {
    const phase = setTimeout(() => setShowLabel(true), 1200)
    const timer = setInterval(() => setElapsed((s) => s + 1), 1000)
    return () => {
      clearTimeout(phase)
      clearInterval(timer)
    }
  }, [])

  return (
    <span className="ai-typing" role="status" aria-label={label}>
      {showLabel ? (
        <span className="ai-typing-label">
          {withEllipsis(label)}
          {elapsed >= 3 && (
            <span className="ai-typing-elapsed" aria-hidden>{` · ${elapsed}s`}</span>
          )}
        </span>
      ) : (
        <span className="ai-typing-dots" aria-hidden>
          <span className="ai-typing-dot-slot">
            <span className="ai-typing-dot-grow" />
          </span>
          <span className="ai-typing-dot-slot">
            <span className="ai-typing-dot-shrink" />
          </span>
        </span>
      )}
    </span>
  )
}

// Resizable panel width: always opens at the default (drag-resize lasts for
// the session only). A persisted width used to be restored here; the stale
// key is dropped so old (possibly bug-shrunken) values never come back.
localStorage.removeItem('slides-ai-panel-width')

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.slidesApi.getAiSettings(),
  setSettings: (settings) => window.slidesApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.slidesApi.onAiSettingsChanged(handler),
  gskLoggedIn: () => window.slidesApi.aiGskStatus().then((s) => !!s?.loggedIn),
  openModelSettings: () => window.slidesApi.openAiModelSettings().catch(() => {}),
}

const IMAGE_PICK_SILENCE_MS = 30000
const PAGE_DRAFT_INTERVAL_MS = 250

export function AiPanel({
  slides,
  current,
  selectedIds,
  deckEmpty,
  images,
  applySlide,
  applyDeck,
  fitWidthPx,
  settings,
  preset,
  open = true,
  hideRail = false,
  onExpand,
  onCollapse,
  onPathChange,
  onPageDraft,
  onBeforeRun,
  onDeckProgress,
  currentFilePath,
  editQueue,
  onQueueEditInstruction,
  onQueueRemove,
  onQueueClear,
  onQueueFocus,
  onQueueConsume,
}: AiPanelProps) {
  const { t, lang } = useI18n()
  // Panel chrome follows the UI language; message text follows its own content (dir=auto below)
  const isRtl = lang === 'ar' || lang === 'he'
  const [input, setInput] = useState('')
  // Shared AI panel pref (Settings → General): the bespoke slides composer
  // must honor it like the shared AiComposer does.
  const { spellcheck } = useAiPanelPrefs()
  const [busy, setBusy] = useState(false)
  useEffect(() => {
    if (!busy) pageDraftsRef.current?.clear()
  }, [busy])
  useEffect(() => () => pageDraftsRef.current?.clear(), [])
  /** messages queued while a reply runs; the pump re-runs them through runWith on settle */
  const msgQueue = useChatRunQueue<{
    attachments: AttachmentMeta[]
    scope: AiScopeQuoteData | undefined
  }>({
    busy,
    submit: (text, meta) => {
      // the QC pass edits the deck with busy=false: refuse and let the pump retry
      if (qcRunningRef.current || runStartingRef.current) return false
      const loop = loopRef.current
      if (!loop || loop.busy) return false
      runWith(text, text, { attachments: meta.attachments, scope: meta.scope })
      return true
    },
  })
  const [chat, setChat] = useState<ChatEntry[]>([])
  /** Past conversation restored from JSONL (read-only transcript, not fed to the model) */
  const [historicChat, setHistoricChat] = useState<ChatEntry[]>([])
  const [copiedIdx, setCopiedIdx] = useState<number | null>(null)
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
  // preferred = the user's chosen width (session only); panelWidth = what fits
  // the current window. Deriving the display width from the preference means a
  // transiently small window never permanently shrinks the panel.
  const preferredWidthRef = useRef(AI_PANEL_WIDTH_DEFAULT)
  const [panelWidth, setPanelWidth] = useState(() => clampAiPanelWidth(preferredWidthRef.current))
  const asideRef = useRef<HTMLElement>(null)

  // The .ai-dock wrapper owns the animated width (Excel-parity 180ms slide);
  // it tracks the resizable panel width through this variable
  // `open` dep: the aside ref only exists while expanded
  useEffect(() => {
    const dock = asideRef.current?.closest('.ai-dock') as HTMLElement | null
    dock?.style.setProperty('--ai-panel-width', `${panelWidth}px`)
  }, [panelWidth, open])
  const [resizing, setResizing] = useState(false)

  // Re-derive the display width on window resize (max is 60% of the window);
  // growing the window back restores the preferred width
  useEffect(() => {
    const onResize = () => setPanelWidth(clampAiPanelWidth(preferredWidthRef.current))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])
  /* Answered clarify receipts (answered-state card): view-only record, not chat data */
  const [clarifyAnswers, setClarifyAnswers] = useState<
    Array<{ afterIdx: number; qa: Array<{ q: string; a: string }> }>
  >([])
  const logRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const ime = useImeEnterGuard()
  /** Stop following once the user scrolls up; re-attach when near the bottom */
  const stickToBottomRef = useRef(true)
  /** Current chat's projectId/chatId, set after resolve succeeds */
  const chatRefIds = useRef<{ projectId: string; chatId: string } | null>(null)

  // The loop instance survives across renders; closures read refs for the latest state
  const slidesRef = useRef(slides)
  slidesRef.current = slides
  const currentRef = useRef(current)
  currentRef.current = current
  const selectedRef = useRef(selectedIds)
  selectedRef.current = selectedIds
  const applySlideRef = useRef(applySlide)
  applySlideRef.current = applySlide
  const applyDeckRef = useRef(applyDeck)
  applyDeckRef.current = applyDeck
  const onBeforeRunRef = useRef(onBeforeRun)
  onBeforeRunRef.current = onBeforeRun
  const onPathChangeRef = useRef(onPathChange)
  onPathChangeRef.current = onPathChange
  const onPageDraftRef = useRef(onPageDraft)
  onPageDraftRef.current = onPageDraft
  const pageDraftsRef = useRef<ReturnType<typeof createPageDraftBoard> | null>(null)
  pageDraftsRef.current ??= createPageDraftBoard((draft) => onPageDraftRef.current?.(draft))
  const pageDrafts = pageDraftsRef.current
  const onDeckProgressRef = useRef(onDeckProgress)
  onDeckProgressRef.current = onDeckProgress
  const settingsRef = useRef(settings)
  settingsRef.current = settings

  /** gsk login state for the cloud-tools gate (refreshed on mount and window focus) */
  const gskLoggedInRef = useRef(false)
  useEffect(() => {
    let alive = true
    const refresh = () => {
      void window.slidesApi
        ?.aiGskStatus()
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

  // A browser-approved Genspark login landed (from this panel's sign-in button
  // or any other surface): confirm it where the user is and retire the inline
  // sign-in buttons — nothing else in an editor view changes visibly on login.
  useEffect(
    () =>
      window.slidesApi?.onGskLoginLanded?.(() => {
        gskLoggedInRef.current = true
        setChat((prev) =>
          prev.some((e) => e.loginRequired)
            ? prev.map((e) => (e.loginRequired ? { ...e, loginRequired: false } : e))
            : prev,
        )
        showToast(tGlobal('aiGskLoginOk'), 'success')
      }),
    [],
  )
  const imagesRef = useRef(images)
  imagesRef.current = images
  const attachedSkillsRef = useRef(attachedSkills)
  attachedSkillsRef.current = attachedSkills
  const attachmentsRef = useRef(attachments)
  attachmentsRef.current = attachments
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
  // Paths of text attachments already read via read_attachment — generate_deck refuses to run
  // while any current text attachment is still unread
  const readAttachmentPathsRef = useRef<Set<string>>(new Set())

  const instructionRef = useRef('')
  const lastInstructionRef = useRef('')
  /** Paired with lastInstructionRef: keeps the bubble showing only the user's request on retries */
  const lastDisplayTextRef = useRef<string | undefined>(undefined)
  /** Mirror of the last turn's (the final reply's turn) tool activity — used when persisting the assistant message,
      avoiding side effects inside the setState updater (StrictMode double-invokes updaters, duplicating history writes) */
  const lastTurnToolsRef = useRef<ToolActivity[]>([])
  /** Tool activity of the whole run (with args/output, accumulated across turns) — for full transcript persistence */
  const runToolsRef = useRef<
    Array<{ name: string; summary: string; isError?: boolean; input?: string; output?: string }>
  >([])
  /** Last streamed text of the current turn: the only copy left when a run dies before onDone */
  const streamedTextRef = useRef('')
  /** tokens billed so far in the in-flight run (summed across turns) */
  const runUsageRef = useRef<AiTokenUsageView | undefined>(undefined)
  /** tokens billed across the panel's session (the composer chip) */
  const [sessionUsage, setSessionUsage] = useState<AiTokenUsageView | undefined>(undefined)

  // ── Chat history persistence ──────────────────────────────────────────────
  /** Resolve chatId and load history on first mount (AiPanel resets by key; no need to watch currentFilePath changes) */
  useEffect(() => {
    const api = (window as Window & { projectApi?: typeof window.projectApi }).projectApi
    if (!api) return
    const tempChatId = `unsaved-${Date.now()}`
    void api
      .resolveChat({ filePath: currentFilePath ?? null, tempChatId })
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
        // Restore model context: follow-ups after reopening a file continue the earlier conversation (only when the loop is idle with no history)
        loopRef.current?.restore(msgs.map((m) => ({ role: m.role, text: m.text })))
      })
      .catch(() => {
        /* History load failures are silent */
      })
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  /** After an unsaved draft lands and gets a real path, bind the unsaved-* history to that file (recoverable by path on reopen) */
  useEffect(() => {
    const ids = chatRefIds.current
    const api = (window as Window & { projectApi?: typeof window.projectApi }).projectApi
    if (!api || !ids || !currentFilePath || !ids.chatId.startsWith('unsaved-')) return
    void api
      .rebindChat({
        projectId: ids.projectId,
        tempChatId: ids.chatId,
        newFilePath: currentFilePath,
      })
      .then((r) => {
        if (r?.chatId) chatRefIds.current = r
      })
      .catch(() => {
        /* Silent */
      })
  }, [currentFilePath])

  /** Persist one message (fails silently). tools include args/output (truncated by the store layer); attachments store metadata only. */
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
        /* Silent */
      })
  }

  /**
   * Record a run that ended without a usable reply. Deliberately not the chat
   * history: agent-core rolls a failed turn out of the model context, so storing
   * it there would feed it straight back on the next reopen.
   */
  const logRunFailure = (kind: 'error' | 'stopped', error?: string) => {
    void window.slidesApi
      .aiLogRunFailure({
        kind,
        instruction: instructionRef.current,
        streamed: streamedTextRef.current,
        ...(error ? { error } : {}),
        ...(runToolsRef.current.length > 0
          ? { tools: runToolsRef.current.map((tl) => tl.name) }
          : {}),
        ...(runStartedAtRef.current > 0
          ? { durationMs: Date.now() - runStartedAtRef.current }
          : {}),
      })
      .catch(() => {
        /* Diagnostics are best-effort */
      })
  }

  // Resolved when the user submits/cancels; the AI takes the answer and continues.
  const [activeClarify, setActiveClarify] = useState<ClarifyQuestion[] | null>(null)
  const clarifyResolverRef = useRef<((r: { answers: string; cancelled?: boolean }) => void) | null>(
    null,
  )

  /** Synchronous re-entry guard between runWith trigger and loop.run (see the comment inside runWith) */
  const runStartingRef = useRef(false)
  /**
   * Resolves the in-flight queue page run: AgentLoop reports completion through
   * events rather than a promise, so onDone/onError hand the outcome back here.
   */
  const queueRunResolverRef = useRef<((ok: boolean) => void) | null>(null)
  /** Pages landed by this run's generation calls, pending the post-generation layout QC pass */
  const qcPagesRef = useRef<number[]>([])
  const qcAbortRef = useRef<AbortController | null>(null)
  const qcRunningRef = useRef(false)
  /** Latest runQcPass closure; the loop's onDone (built once) calls through this ref */
  const runQcPassRef = useRef<() => Promise<void>>(() => Promise.resolve())
  /** DeckAccess reused by the QC pass (same executors as the main loop's slides skill) */
  const accessRef = useRef<DeckAccess | null>(null)
  /** Wall-clock start of the current run, drives the elapsed badge */
  const runStartedAtRef = useRef(0)
  /** the same start as render state: the running work-session row counts up from it */
  const [workSince, setWorkSince] = useState<number | null>(null)
  const historyBatchActiveRef = useRef(false)
  const inputEditedSinceRunRef = useRef(false)
  /** This run's rollback batch — carried onto the QC entry when a QC pass
      follows (mid-turn segments never show the action toolbar) */
  const runSnapshotIdRef = useRef<number | null>(null)
  /** the last roll-back while it can still be undone: the deck it replaced and the one it left, as text to compare */
  const rollbackUndoRef = useRef<{ before: string; after: string } | null>(null)
  /** a revert or a reapply is on its way through the main process: the two never overlap, so
      each one sees the deck and the pending record the other left behind */
  const rollbackInFlightRef = useRef(false)

  const patchLastAssistant = (
    patch: Partial<ChatEntry> | ((last: ChatEntry) => Partial<ChatEntry>),
  ) => {
    setChat((prev) => {
      const next = [...prev]
      const last = next[next.length - 1]
      if (!last || last.role !== 'assistant') return prev
      next[next.length - 1] = { ...last, ...(typeof patch === 'function' ? patch(last) : patch) }
      return next
    })
  }

  /** Update the last assistant message's progress card in real time (no spam; the same card updates in place). */
  const patchProgressInLastAssistant = (
    updater: (prev: DeckProgressSnapshot) => DeckProgressSnapshot,
  ) => {
    setChat((prev) => {
      const next = [...prev]
      const last = next[next.length - 1]
      if (!last || last.role !== 'assistant') return prev
      next[next.length - 1] = { ...last, deckProgress: updater(last.deckProgress ?? {}) }
      return next
    })
  }

  const finishHistoryBatch = async () => {
    if (!historyBatchActiveRef.current) return
    historyBatchActiveRef.current = false
    const id = await window.slidesApi.endHistoryBatch()
    if (typeof id !== 'number') return
    runSnapshotIdRef.current = id
    patchLastAssistant({ snapshot: id })
  }

  const rollback = async (snapshotId: number) => {
    if (rollbackInFlightRef.current) return
    rollbackInFlightRef.current = true
    try {
      const before = deckKey(slidesRef.current)
      const restored = await window.slidesApi.aiSnapshotRestore(snapshotId)
      if (!restored) {
        // Evicted from the main-process snapshot ring — retire the dead action. The deck did
        // not move, so an earlier roll-back is still the newest undo step and stays undoable.
        setChat((prev) =>
          prev.map((e) => (e.snapshot === snapshotId ? { ...e, snapshot: undefined } : e)),
        )
        return
      }
      applyDeckRef.current(restored, Math.min(currentRef.current, restored.length - 1))
      // this roll-back starts from the deck as it was, so it replaces an earlier one that could
      // still be undone (markRolledBack settles that one's replies below)
      rollbackUndoRef.current = { before, after: deckKey(restored) }
      // The deck rewound to before this batch: this reply and every later one say so
      setChat((prev) => {
        const at = prev.findIndex((e) => e.snapshot === snapshotId)
        return at < 0 ? prev : markRolledBack(prev, at)
      })
    } finally {
      rollbackInFlightRef.current = false
    }
  }

  /** Put back the deck the last roll-back replaced: the roll-back is the newest undo step */
  const undoRollback = async () => {
    const pending = rollbackUndoRef.current
    if (busy || !pending || rollbackInFlightRef.current) return
    rollbackInFlightRef.current = true
    try {
      rollbackUndoRef.current = null
      // changed since without this panel hearing of it: too late to undo from here
      const restored =
        deckKey(slidesRef.current) === pending.after ? await window.slidesApi.undo() : null
      if (!restored) {
        setChat((prev) => settleRolledBack(prev))
        return
      }
      applyDeckRef.current(restored, Math.min(currentRef.current, restored.length - 1))
      // The step undone has to be the roll-back itself. If another change landed while the call
      // was in flight, the deck that came back is not the one the roll-back replaced: the edits
      // are not back, so the replies keep saying they were rolled back.
      const reapplied = deckKey(restored) === pending.before
      setChat((prev) => (reapplied ? unmarkRolledBack(prev) : settleRolledBack(prev)))
    } finally {
      rollbackInFlightRef.current = false
    }
  }

  // A roll-back stays undoable from its reply until the deck changes again. Undo in the
  // editor takes the roll-back back as well, so the reply follows that; any other change
  // retires the offer.
  useEffect(() => {
    const pending = rollbackUndoRef.current
    if (!pending) return
    const now = deckKey(slides)
    if (now === pending.after) return
    rollbackUndoRef.current = null
    const undone = now === pending.before
    setChat((prev) => (undone ? unmarkRolledBack(prev) : settleRolledBack(prev)))
  }, [slides])

  const loopRef = useRef<AgentLoop | null>(null)
  if (!loopRef.current) {
    // Send one LLM request, aggregating streaming deltas into complete text. Shared by in-tool per-page/planning.
    // - On timeout/user stop (signal abort) call aiStreamCancel to cancel the main-process stream, leaving no orphan requests.
    // errKind marks failures a retry will not help (timeout/empty output/user stop)
    type LlmResult = {
      ok: boolean
      text?: string
      error?: string
      errKind?: 'timeout' | 'empty' | 'stopped'
      /** the turn stopped at the output cap: `text` is cut off, or was never begun */
      truncated?: boolean
    }
    type LlmRequestOptions = {
      /** How much of the start of `user` other requests repeat word for word */
      cachePrefixChars?: number
      /** The model has begun to answer */
      onStarted?: () => void
      /** The answer so far, on every piece of it that arrives */
      onText?: (text: string) => void
      images?: AgentImage[]
    }
    const runLlmAttempt = (
      settings: AiSettings,
      system: string,
      user: string,
      timeoutMs: number,
      signal?: AbortSignal,
      maxTokens?: number,
      opts: LlmRequestOptions = {},
    ): Promise<LlmResult> =>
      new Promise((resolve) => {
        if (signal?.aborted) {
          resolve({ ok: false, error: tGlobal('aiErrStopped'), errKind: 'stopped' })
          return
        }
        const requestId = crypto.randomUUID()
        let buf = ''
        let settled = false
        const finish = (r: LlmResult, cancelUpstream = false) => {
          if (settled) return
          settled = true
          clearTimeout(to)
          signal?.removeEventListener('abort', onAbort)
          unsub()
          // On timeout/abort the main-process stream keeps running; it must be cancelled explicitly or orphan streams eat proxy concurrency
          if (cancelUpstream) void window.slidesApi.aiStreamCancel(requestId)
          resolve(r)
        }
        const onAbort = () =>
          finish({ ok: false, error: tGlobal('aiErrStopped'), errKind: 'stopped' }, true)
        // Silence watchdog, not a total-duration cap: long generations legitimately run
        // for many minutes, and the main process re-arms us with keepalive pings on wire
        // activity. Firing means the turn is dead (main stall / lost chunks).
        let to: ReturnType<typeof setTimeout> | undefined
        const armTimeout = () => {
          clearTimeout(to)
          to = setTimeout(
            () =>
              finish(
                {
                  ok: false,
                  error: tGlobal('aiErrTimeout', { ms: timeoutMs }),
                  errKind: 'timeout',
                },
                true,
              ),
            timeoutMs,
          )
        }
        armTimeout()
        const unsub = window.slidesApi.onAiStream((chunk) => {
          if (chunk.requestId !== requestId) return
          armTimeout() // any chunk (including pings) proves the turn is alive
          // a ping can be the proxy's headers alone, sent before the model has the request
          if (chunk.type !== 'ping') opts.onStarted?.()
          if (chunk.type === 'delta') {
            buf += chunk.text ?? ''
            opts.onText?.(buf)
          } else if (chunk.type === 'done') {
            const truncated = chunk.stopReason === 'max_tokens' ? { truncated: true } : {}
            finish(
              buf.trim()
                ? { ok: true, text: buf, ...truncated }
                : {
                    ok: false,
                    text: buf,
                    error: tGlobal('aiErrEmptyOutput'),
                    errKind: 'empty',
                    ...truncated,
                  },
            )
          } else if (chunk.type === 'error')
            finish({
              ok: false,
              error: chunk.error ?? tGlobal('aiErrUnknown'),
              // Empty gateway streams surface as errors now (ai-provider stream.ts
              // tags them with this suffix); keep classifying them as empty output
              // so retry ladders fail fast instead of burning billed attempts
              ...(chunk.error?.includes('(empty stream)') ? { errKind: 'empty' as const } : {}),
            })
        })
        signal?.addEventListener('abort', onAbort, { once: true })
        // If invoke itself rejects (IPC-layer failure), fail immediately instead of waiting out the timeout
        window.slidesApi
          .aiStream({
            requestId,
            settings,
            system,
            messages: [
              {
                role: 'user',
                text: user,
                ...(opts.cachePrefixChars ? { cachePrefixChars: opts.cachePrefixChars } : {}),
                ...(opts.images?.length ? { images: opts.images } : {}),
              },
            ],
            ...(maxTokens ? { maxTokens } : {}),
          })
          .catch((e) =>
            finish({
              ok: false,
              error: tGlobal('aiErrRequestFailed', {
                msg: e instanceof Error ? e.message : String(e),
              }),
            }),
          )
      })
    const runLlmOnce = (
      system: string,
      user: string,
      timeoutMs = IPC_STREAM_SILENCE_TIMEOUT_MS,
      signal?: AbortSignal,
      maxTokens?: number,
      opts?: LlmRequestOptions,
    ): Promise<LlmResult> =>
      runLlmAttempt(settingsRef.current, system, user, timeoutMs, signal, maxTokens, opts)

    // Fonts a generated deck may name: loaded once, then every Style Skill is settled onto them
    // (names mapped, catalog families downloaded) before a page is measured in its fonts.
    let fontMenu: Promise<FontOption[]> | null = null
    const loadFontMenu = (): Promise<FontOption[]> =>
      (fontMenu ??= Promise.all([
        Promise.resolve(window.slidesApi.fontCatalog?.() ?? []).catch(() => []),
        loadSystemFontFamilies(),
      ]).then(([catalog, system]) => buildFontMenu(catalog, system)))
    const fontMenuFor = (said: string): Promise<FontOption[]> =>
      Promise.all([loadFontMenu(), loadSystemFontFamilies()]).then(([menu, system]) =>
        withNamedFamilies(menu, system, said, getLang()),
      )
    const settledStyles = new Map<string, Promise<StyleFonts & { menu: FontOption[] }>>()
    const settleStyleFonts = (style: string, deckText: string) => {
      let settled = settledStyles.get(style)
      if (!settled) {
        if (settledStyles.size > 20) settledStyles.clear()
        // The style's own text counts: a family it names that this machine has is kept
        settled = fontMenuFor(`${deckText} ${style}`).then(async (menu) => {
          const fonts = await prepareStyleFonts(
            style,
            menu,
            scriptOfText(deckText, getLang()),
            (family) =>
              Promise.resolve(window.slidesApi.fontDownload?.(family)).then((r) => r?.ok === true),
          )
          return { ...fonts, menu }
        })
        settledStyles.set(style, settled)
      }
      return settled
    }

    const access: DeckAccess = {
      getSlides: () => slidesRef.current,
      getCurrent: () => currentRef.current,
      getDeckSize: () => window.slidesApi.getSlideSize().catch(() => null),
      // A queue run names its targets explicitly; whatever is selected on the
      // canvas right now is unrelated and would only compete with them
      getSelectedIds: () => (queueRunResolverRef.current ? [] : selectedRef.current),
      applySlide: (i, updated) => applySlideRef.current(i, updated),
      applyDeck: (all, goTo) => applyDeckRef.current(all, goTo),
      landGeneratedPages: async (
        pageMarkers: string[],
        mode?: 'replace' | 'append' | 'insert_at',
        deckName?: string,
        insertAt?: number,
      ) => {
        try {
          const res = await window.slidesApi.landGeneratedPages(
            pageMarkers,
            fitWidthPx,
            mode,
            insertAt,
            deckName,
          )
          if (res && 'slides' in res && Array.isArray(res.slides)) {
            const appendedFrom =
              'appendedFrom' in res && typeof res.appendedFrom === 'number' ? res.appendedFrom : 0
            const insertedIndex =
              'insertedIndex' in res && typeof res.insertedIndex === 'number'
                ? res.insertedIndex
                : undefined
            const fallbackReason =
              'fallbackReason' in res && typeof res.fallbackReason === 'string'
                ? res.fallbackReason
                : undefined
            const imageFailures =
              'imageFailures' in res && Array.isArray(res.imageFailures)
                ? res.imageFailures
                : undefined
            applyDeckRef.current(res.slides, insertedIndex ?? appendedFrom)
            // When the draft lands successfully, path is the real path; notify App to update the title bar
            if (res.path) onPathChangeRef.current?.(res.path)
            qcPagesRef.current = mergeQcPages(qcPagesRef.current, mode ?? 'replace', {
              pages: res.slides.length,
              appendedFrom,
              ...(insertedIndex !== undefined ? { insertedIndex } : {}),
            })
            return {
              ok: true,
              pages: res.slides.length,
              appendedFrom,
              insertedIndex,
              fallbackReason,
              imageFailures,
            }
          }
          return {
            ok: false,
            error:
              'error' in (res || {})
                ? (res as { error: string }).error
                : tGlobal('aiErrGenerateFailed'),
          }
        } catch (e) {
          return { ok: false, error: e instanceof Error ? e.message : String(e) }
        } finally {
          pageDrafts.dropWritten()
        }
      },
      regenerateSlide: async (slideIndex: number, marker: string) => {
        try {
          const res = await window.slidesApi.landGeneratedPages(
            [marker],
            fitWidthPx,
            'replace_at',
            slideIndex,
          )
          if (res && 'slides' in res && Array.isArray(res.slides)) {
            applyDeckRef.current(res.slides, slideIndex)
            if (res.path) onPathChangeRef.current?.(res.path)
            qcPagesRef.current = mergeQcPages(qcPagesRef.current, 'replace_at', {
              pages: res.slides.length,
              insertedIndex: slideIndex,
            })
            return {
              ok: true,
              imageFailures:
                'imageFailures' in res && Array.isArray(res.imageFailures)
                  ? res.imageFailures
                  : undefined,
            }
          }
          return {
            ok: false,
            error:
              'error' in (res || {})
                ? (res as { error: string }).error
                : tGlobal('aiErrRegenFailed'),
          }
        } catch (e) {
          return { ok: false, error: e instanceof Error ? e.message : String(e) }
        } finally {
          pageDrafts.dropWritten()
        }
      },
      askClarification: (questions: ClarifyQuestion[]) => {
        return new Promise<{ answers: string; cancelled?: boolean }>((resolve) => {
          clarifyResolverRef.current = resolve
          setActiveClarify(questions)
        })
      },
      // Single-page generation: one LLM request through the app's own AI transport writes a
      // structured JSON slide spec, and the main process builds it directly into a one-slide
      // pptx with pptx-engine primitives.
      generatePageLocal: async (args) => {
        const fonts = await settleStyleFonts(
          args.style,
          `${args.topic ?? ''} ${args.title} ${args.brief}`,
        )
        const variant = pagePromptVariant()
        const {
          system: sys,
          user: userMsg,
          sharedChars,
        } = pageRequest({
          ...args,
          style: fonts.style,
          variant,
        })
        const pageOp = {
          style: fonts.style,
          ...(args.slideSize ? { size: args.slideSize } : {}),
        }
        const specFonts = (spec: string) =>
          rewriteSpecFonts(spec, fonts.menu, fonts.body, fonts.slots)
        const draft = createPageDraftFeed({
          build: async (partial, have) =>
            (await window.slidesApi.localPageDraft?.({
              partial: specFonts(partial),
              have,
              fitWidthPx,
              ...pageOp,
            })) ?? null,
          show: (slide) =>
            pageDrafts.show(args.pageIndex, {
              slide,
              ...(args.draftAt !== undefined ? { at: args.draftAt } : {}),
            }),
          intervalMs: PAGE_DRAFT_INTERVAL_MS,
        })
        // only the first spec that builds is drawn as it arrives: a repair replaces the page whole
        let built = false
        let written = false
        try {
          const res = await generatePage(userMsg, {
            variant,
            llm: pageRequestsWithCap(settingsRef.current, (user, cap) => {
              if (!built) draft.restart()
              return runLlmOnce(sys, user, 120000, args.signal, cap, {
                cachePrefixChars: sharedChars,
                ...(args.onResponseStarted ? { onStarted: args.onResponseStarted } : {}),
                ...(built ? {} : { onText: draft.push }),
              })
            }),
            build: async (specJson) => {
              const page = await window.slidesApi.localGeneratePage({
                specJson: specFonts(specJson),
                ...pageOp,
                ...(args.imageAlternates ? { imageAlternates: args.imageAlternates } : {}),
              })
              if (page.ok && page.marker) built = true
              return page
            },
            aborted: () => args.signal?.aborted === true,
            failedRequestDelayMs: 2000,
            emptyOutputError: tGlobal('aiErrEmptyOutput'),
            unknownError: tGlobal('aiErrUnknown'),
          })
          written = res.ok && !!res.marker
          return res
        } finally {
          draft.close()
          if (written) pageDrafts.written(args.pageIndex)
          else pageDrafts.drop(args.pageIndex)
        }
      },
      // ── In-tool planning: given topic+page count, the LLM produces a structured outline (batched recursion scheduled by the skill).
      // Fixes "missing pages at the input side" at the root: the main agent doesn't hand-write dozens of pages of pages JSON.
      // In-tool independent Style Skill generation: one focused LLM call thinking only about the design system.
      generateStyleSkill: async (a) => {
        const said = `${a.topic} ${a.styleHint ?? ''} ${a.questionnaire ?? ''} ${a.context ?? ''}`
        const { system: sys, user: userMsg } = styleRequest({
          ...a,
          fonts: await fontMenuFor(said),
        })
        // The style is a JSON object; one that does not read gets its error back once. Text
        // that still is not one is kept as it is: a deck can be designed from a style in prose.
        let text = ''
        let followUp = ''
        for (let attempt = 0; attempt < 2 && !a.signal?.aborted; attempt++) {
          const r = await runLlmOnce(sys, userMsg + followUp, undefined, a.signal)
          if (!r.ok || !r.text) {
            if (text) break
            // A request that failed outright, or whose reasoning used up the whole answer, gets
            // one more try; a timeout or a stop does not
            const final = r.errKind === 'timeout' || r.errKind === 'stopped'
            if (final || attempt > 0)
              return { ok: false, error: r.error ?? tGlobal('aiErrEmptyOutput') }
            continue
          }
          text = r.text.trim()
          const parsed = parseDeckStyle(text)
          if (parsed.ok) break
          followUp = pageRejectedFollowUp(parsed.error)
        }
        if (!text) return { ok: false, error: tGlobal('aiErrStopped') }
        const fonts = await settleStyleFonts(text, said)
        return { ok: true, styleSkill: fonts.style }
      },
      planDeckOutline: async (a) => {
        // style is already produced independently by generateStyleSkill; this function only outputs core_hook + per-page outlines (layout chosen per the Style Skill).
        const { system: sys, user: userMsg } = outlineRequest(a)
        return generateOutline(userMsg, {
          llm: (user) => runLlmOnce(sys, user, undefined, a.signal),
          aborted: () => a.signal?.aborted === true,
          laterBatch: a.continueFrom !== undefined,
          emptyOutputError: tGlobal('aiErrEmptyOutput'),
          stoppedError: tGlobal('aiErrStopped'),
        })
      },
      fitWidthPx,
      layoutCheckFollows: isQcEnabled,
      onProgress: (event: DeckProgressEvent) => {
        // Notify the App layer to update the canvas top progress bar
        onDeckProgressRef.current?.(event)
        // Update the progress card in the chat stream (replaced in place, no new message)
        patchProgressInLastAssistant((prev) => {
          if (event.stage === 'style') {
            return {
              ...prev,
              style: { label: event.label, status: event.status, summary: event.summary },
            }
          }
          if (event.stage === 'plan') {
            return {
              ...prev,
              plan: {
                label: event.label,
                done: event.done,
                total: event.total,
                status: event.status,
                summary: event.summary,
              },
            }
          }
          if (event.stage === 'images') {
            return {
              ...prev,
              images: {
                label: event.label,
                done: event.done,
                total: event.total,
                status: event.status,
                summary: event.summary,
              },
            }
          }
          if (event.stage === 'pages') {
            return {
              ...prev,
              pages: {
                label: event.label,
                done: event.done,
                total: event.total,
                status: event.status,
                summary: event.summary,
                items: event.pages,
              },
            }
          }
          if (event.stage === 'done') {
            return {
              ...prev,
              finalTotal: event.total,
              isDone: true,
              doneSummary: event.summary,
              ...(event.outcome ? { doneOutcome: event.outcome } : {}),
            }
          }
          return prev
        })
      },
      // An answer takes seconds; a look that stalls gives up and the search order stands
      pickImages: async ({ title, brief, query, candidates, signal }) => {
        if (!settingsSupportVision(settingsRef.current)) return null
        const thumbs = await window.slidesApi.imageThumbs([...candidates]).catch(() => [])
        // the model numbers what it is shown: `shown[n]` is the candidate picture n+1 is
        const shown = candidates.flatMap((_, i) => (thumbs[i] ? [i] : []))
        if (shown.length === 0) return null
        const { system, user } = imagePickRequest({ title, brief, query, count: shown.length })
        const r = await runLlmOnce(system, user, IMAGE_PICK_SILENCE_MS, signal, undefined, {
          images: shown.map((i) => thumbs[i]!),
        })
        const picked = r.ok && r.text ? parseImagePick(r.text, shown.length) : null
        if (!picked) return null
        const searchAgain = picked.length ? null : parseImagePickSearch(r.text!)
        return { suited: picked.map((n) => shown[n]!), ...(searchAgain ? { searchAgain } : {}) }
      },
      searchImages: async (query: string, maxResults: number) => {
        try {
          const r = await window.slidesApi.imageSearch(query, maxResults)
          return r.images
            .filter((im) => im.imageUrl)
            .map((im) => ({
              url: im.imageUrl,
              ...(im.width && im.height ? { width: im.width, height: im.height } : {}),
            }))
        } catch {
          return []
        }
      },
      saveSidecar: async (data) => {
        try {
          await window.slidesApi.saveStyleSidecar(data)
        } catch {
          /* fail-open */
        }
      },
      loadSidecar: async () => {
        try {
          return await window.slidesApi.loadStyleSidecar()
        } catch {
          return null
        }
      },
      saveStyleTemplate: async (name, data) => {
        try {
          return await window.slidesApi.saveStyleTemplate(name, data)
        } catch {
          return { ok: false, error: String('') }
        }
      },
      createDocument: (request) => window.slidesApi.createDocument(request),
      listStyleTemplates: async () => {
        try {
          return await window.slidesApi.listStyleTemplates()
        } catch {
          return []
        }
      },
      loadStyleTemplate: async (name) => {
        try {
          return await window.slidesApi.loadStyleTemplate(name)
        } catch {
          return { ok: false, error: String('') }
        }
      },
      imageGenAvailable: () =>
        imageGenerationAvailable(settingsRef.current, gskLoggedInRef.current),
      generatePicture: {
        // a user-key image model hands back a local file, which the page build does not read
        available: () =>
          imageGenerationAvailable(settingsRef.current, gskLoggedInRef.current) &&
          !(settingsRef.current && activeMediaConfig(settingsRef.current, 'image')),
        make: async (prompt, aspectRatio) => {
          const r = await window.slidesApi.generateImage({ prompt, aspectRatio })
          return r.url && /^https?:\/\//i.test(r.url) ? r.url : null
        },
      },
      mediaAnalysisAvailable: () =>
        mediaAnalysisAvailable(settingsRef.current, gskLoggedInRef.current),
      unreadTextAttachments: () =>
        availableAttachments()
          .filter(
            (a) => !ATTACHMENT_IMAGE_EXTS.has(a.ext) && !readAttachmentPathsRef.current.has(a.path),
          )
          .map((a) => a.name),
      resolveAttachmentImage: async (name) => {
        const images = availableAttachments().filter((a) => ATTACHMENT_IMAGE_EXTS.has(a.ext))
        const match =
          images.find((a) => a.name === name) ??
          images.find((a) => a.name.toLowerCase() === name.toLowerCase())
        if (!match) {
          const names = images.map((a) => a.name)
          return {
            ok: false as const,
            error: names.length
              ? `No image attachment named "${name}". Available image attachments: ${names.join(', ')}`
              : 'This conversation has no image attachments.',
          }
        }
        try {
          const r = await window.desktop.readAttachmentImage(match.path)
          if (!r.ok || !r.base64)
            return {
              ok: false as const,
              error: `Failed to read attachment "${match.name}"${r.error ? `: ${r.error}` : ''}`,
            }
          return { ok: true as const, base64: r.base64, ext: match.ext }
        } catch {
          return { ok: false as const, error: `Failed to read attachment "${match.name}"` }
        }
      },
    }
    accessRef.current = access
    loopRef.current = new AgentLoop({
      transport: createElectronTransport(() => settingsRef.current),
      systemSuffix: () => aiReplyStyleSuffix(aiLangDirective),
      skill: composeSkills('slides+files', '', [
        createSlidesSkill(access),
        createFilesSkill(availableAttachments, (path) => readAttachmentPathsRef.current.add(path)),
      ]),
      events: {
        onText: (text) => {
          streamedTextRef.current = text
          patchLastAssistant({ text })
        },
        onToolStart: (call) => {
          // Live "running" chip: replaced in place by onToolExecuted
          const activity: ToolActivity = {
            name: call.name,
            summary: call.name.replace(/[_-]+/g, ' '),
            running: true,
          }
          patchLastAssistant((last) => ({ tools: [...(last.tools ?? []), activity] }))
        },
        onToolExecuted: ({ call, execution }) => {
          const activity: ToolActivity = {
            name: call.name,
            summary: execution.summary,
            isError: execution.isError,
            output: execution.output ? execution.output.slice(0, TOOL_OUTPUT_MAX_CHARS) : undefined,
            // Side channel: display comes from tools, not into LLM context, UI only
            display: execution.display,
          }
          lastTurnToolsRef.current.push(activity)
          if (!execution.display) {
            runToolsRef.current.push({
              name: call.name,
              summary: execution.summary,
              isError: execution.isError,
              input: safeJsonInput(call.input),
              output: execution.output
                ? execution.output.slice(0, PERSIST_TOOL_FIELD_MAX)
                : undefined,
            })
          }
          patchLastAssistant((last) => {
            // Swap out the running placeholder pushed by onToolStart (parse-fail calls have none)
            const tools = [...(last.tools ?? [])]
            if (tools.at(-1)?.running) tools.pop()
            return { tools: [...tools, activity] }
          })
        },
        onTurnEnd: () => {
          lastTurnToolsRef.current = []
          patchLastAssistant({ streaming: false })
          setChat((prev) => [...prev, { role: 'assistant', text: '', streaming: true }])
        },
        onUsage: (usage) => {
          runUsageRef.current = addTokenUsage(runUsageRef.current, usage)
          setSessionUsage((prev) => addTokenUsage(prev, usage))
          patchLastAssistant({ usage: runUsageRef.current })
        },
        onDone: ({ text, cancelled, turnLimit, truncated }) => {
          const baseText = turnLimit
            ? [text, tGlobal('aiTurnLimit')].filter(Boolean).join('\n\n')
            : text || (cancelled ? tGlobal('aiStoppedNote') : '')
          const finalText = truncated
            ? [baseText, tGlobal('aiTruncatedNote')].filter(Boolean).join('\n\n')
            : baseText
          const ranTools = runToolsRef.current.length > 0
          setChat((prev) => {
            const next = [...prev]
            const last = next.at(-1)
            if (!last || last.role !== 'assistant') return prev
            // Tool-heavy runs often end with an empty closing turn. Earlier
            // bubbles already show the executed work — drop the empty trailing
            // bubble instead of mislabeling the whole run as "no content".
            if (!finalText && !last.text && !last.tools?.length && ranTools) {
              next.pop()
              return next
            }
            next[next.length - 1] = {
              ...last,
              streaming: false,
              text: finalText || (last.tools?.length ? last.text : tGlobal('aiNoResponse')),
              // A stop mid-tool can leave a running placeholder behind — drop it
              tools: last.tools?.filter((tl) => !tl.running),
            }
            return next
          })
          void finishHistoryBatch().finally(() => {
            setBusy(false)
            // Post-generation layout QC: only after a completed run that landed generated pages
            if (cancelled) qcPagesRef.current = []
            else if (qcPagesRef.current.length > 0) void runQcPassRef.current()
            // After the batch closes, so the next queued page opens a fresh one
            const resolveQueueRun = queueRunResolverRef.current
            queueRunResolverRef.current = null
            resolveQueueRun?.(!cancelled)
          })
          // Persist the assistant message (deckProgress not stored; tools store the whole run's full activity) —
          // side effects outside the updater (StrictMode double-invokes updaters, duplicating history writes)
          if (!cancelled && (finalText || runToolsRef.current.length > 0)) {
            persistMessage('assistant', finalText, runToolsRef.current)
          }
          // A stop with nothing streamed is just the user changing their mind; a stop
          // over half-written output is the case worth keeping (runaway repetition)
          if (cancelled && streamedTextRef.current) logRunFailure('stopped')
        },
        onError: (error) => {
          logRunFailure('error', error)
          qcPagesRef.current = []
          setChat((prev) => {
            const next = [...prev]
            const last = next.at(-1)
            if (last?.role === 'assistant') {
              next[next.length - 1] = {
                ...last,
                streaming: false,
                error,
                tools: last.tools?.filter((tl) => !tl.running),
              }
            }
            return next
          })
          // Signed-out failures get an inline sign-in button; detected via
          // gsk status rather than matching the localized error text — but only
          // when Genspark is the provider: a BYOK user's error (e.g. their own
          // provider's rate limit) must not advertise a Genspark sign-in (genoffice#1948)
          void window.slidesApi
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
          void finishHistoryBatch().finally(() => {
            setBusy(false)
            const resolveQueueRun = queueRunResolverRef.current
            queueRunResolverRef.current = null
            resolveQueueRun?.(false)
          })
        },
      },
    })
  }

  const presetNonceRef = useRef(0)
  useEffect(() => {
    // once per nonce: a StrictMode double run would take the run it has just started for another one
    if (!preset || preset.nonce === presetNonceRef.current) return
    presetNonceRef.current = preset.nonce
    // Attachments from the start screen: merge into attachments first (ref updated synchronously so this runWith can read them),
    // then trigger the run. Deduplicated by path.
    if (preset.attachments && preset.attachments.length > 0) {
      const seen = new Set(attachmentsRef.current.map((a) => a.path))
      const merged = [
        ...attachmentsRef.current,
        ...preset.attachments.filter((a) => !seen.has(a.path)),
      ]
      attachmentsRef.current = merged
      setAttachments(merged)
    }
    const running = loopRef.current?.busy || runStartingRef.current || qcRunningRef.current
    if (preset.autoRun && !running)
      runWith(preset.text, preset.displayText, {
        slideShot: preset.slideShot ?? false,
        ...(preset.scope ? { scope: preset.scope } : {}),
      })
    else if (preset.autoRun) {
      // a run is under way: the request waits in the composer as the user phrased it, after what is typed there
      const waiting = preset.displayText ?? preset.text
      setInput((typed) => (typed.trim() ? `${typed}\n${waiting}` : waiting))
      inputRef.current?.focus()
    } else {
      setInput(preset.text)
      inputRef.current?.focus()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [preset?.nonce])

  // `open` dep: re-expanding lands on messages streamed while collapsed
  // a sent query rests at the top of the stream; the reply follows unless the reader scrolls up
  const onLogScroll = useAiStreamScroll(logRef, stickToBottomRef, [chat, open])

  // Input box auto-sizes, up to seven lines (keep in sync with the CSS max-height);
  // empty clears the inline height outright so the CSS min-height governs
  // (a hidden-at-measure pass can leave a stale value), same as the shared AiComposer.
  useEffect(() => {
    const ta = inputRef.current
    if (!ta) return
    if (input === '') {
      ta.style.height = ''
      return
    }
    ta.style.height = 'auto'
    ta.style.height = `${Math.min(ta.scrollHeight, 168)}px`
    // `open` dep: re-measure after expand restores a draft
  }, [input, open])

  const run = () => runWith(input.trim(), undefined, { attachSkills: true })

  /** Enter while a reply runs: the draft joins the queue above the composer */
  const enqueueDraft = () => {
    const text = input.trim()
    if (!text) return
    // snapshot + consume the composer attachments exactly like a send does
    const attachments = attachmentsRef.current
    if (attachments.length > 0) {
      const seen = new Set(sentAttachmentsRef.current.map((a) => a.path))
      sentAttachmentsRef.current = [
        ...sentAttachmentsRef.current,
        ...attachments.filter((a) => !seen.has(a.path)),
      ]
      setAttachments([])
      attachmentsRef.current = []
    }
    const scope =
      selectedRef.current.length > 0
        ? {
            label: `${t('aiScopeSlide', { n: current + 1 })} · ${t('aiScopeSelection', { count: selectedRef.current.length })}`,
          }
        : undefined
    msgQueue.enqueue(text, { attachments, scope })
    setInput('')
  }

  /** Image attachments read as base64, sent multimodally with this user message (≤5MB per image, max 20; isomorphic to docs) */
  const MAX_IMAGES_PER_MESSAGE = 20
  const collectImageAttachments = async (atts: AttachmentMeta[]): Promise<AgentImage[]> => {
    const imageAtts = atts.filter((a) => ATTACHMENT_IMAGE_EXTS.has(a.ext))
    const images: AgentImage[] = []
    const failures: string[] = []
    for (const att of imageAtts.slice(0, MAX_IMAGES_PER_MESSAGE)) {
      try {
        const result = await window.desktop.readAttachmentImage(att.path)
        if (result.ok && result.base64 && result.mime) {
          images.push({ base64: result.base64, mime: result.mime })
        } else {
          failures.push(result.error ?? t('aiReadFailed', { name: att.name }))
        }
      } catch {
        failures.push(t('aiReadFailed', { name: att.name }))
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

  /** Current slide rendered at pixelRatio 1 (vision-friendly size); null when rendering fails */
  /**
   * A rendered picture of the slide, when sending one is safe.
   *
   * A screenshot is the one outbound path that no text projection can reach:
   * the renderer tints a withheld run, it does not replace it, so the words are
   * in the bitmap. There is no mask to put over them — a picture has no spans.
   * So a slide that withholds anything gets no picture, and the caller says so,
   * rather than the model receiving an image it was never shown the text of.
   */
  const captureSlideShot = async (pageIndex: number): Promise<AgentImage | null> => {
    const slide = slidesRef.current[pageIndex]
    if (!slide) return null
    if (!screenshotAllowed(slide)) return null
    try {
      const [png] = await renderSlidesToPngBase64([slide], imagesRef.current, 1)
      return png ? { base64: png, mime: 'image/png' } : null
    } catch {
      return null
    }
  }

  const runWith = (
    instruction: string,
    displayText?: string,
    opts?: {
      slideShot?: boolean
      attachments?: AttachmentMeta[]
      scope?: AiScopeQuoteData
      /** resend of the last message: quote what it quoted */
      retry?: boolean
      /** only the composer's own send takes the attached skills along */
      attachSkills?: boolean
    },
  ) => {
    const loop = loopRef.current
    // runStartingRef: loop.run is called only after attachments are read asynchronously, during which loop.busy is still false,
    // so duplicate triggers must be blocked synchronously (e.g. StrictMode double-running the preset autoRun effect),
    // otherwise two sets of bubbles get pushed and the earlier assistant placeholder stays at "thinking" forever.
    // qcRunningRef: the post-generation QC pass edits the deck outside the main loop — no concurrent runs
    if (!instruction || !loop || loop.busy || runStartingRef.current || qcRunningRef.current) return
    runStartingRef.current = true
    setInput('')
    // The message consumes the composer attachments: they ride along (echoed on the
    // bubble, images multimodal, files via the files skill) and the composer clears.
    const sentAtts = opts?.attachments ?? attachmentsRef.current
    if (!opts?.attachments && sentAtts.length > 0) {
      const seen = new Set(sentAttachmentsRef.current.map((a) => a.path))
      sentAttachmentsRef.current = [
        ...sentAttachmentsRef.current,
        ...sentAtts.filter((a) => !seen.has(a.path)),
      ]
      setAttachments([])
      attachmentsRef.current = []
    }
    lastAttachmentsRef.current = sentAtts
    // skills ride with this one message only: the chips clear like attachments do
    const sentSkills = opts?.attachSkills ? attachedSkillsRef.current : []
    if (sentSkills.length > 0) setAttachedSkills([])
    inputEditedSinceRunRef.current = false
    instructionRef.current = instruction
    lastInstructionRef.current = instruction
    lastDisplayTextRef.current = displayText
    lastTurnToolsRef.current = []
    runToolsRef.current = []
    streamedTextRef.current = ''
    runSnapshotIdRef.current = null
    runUsageRef.current = undefined
    stickToBottomRef.current = true
    // Internal orchestration prompts (like generate_deck step notes) skip the chat bubble and go only to the model
    const shown = displayText ?? instruction
    // a composer send with elements selected is scoped to them; Send now hands its frozen targets over explicitly
    const scope = opts?.retry
      ? lastScopeRef.current
      : (opts?.scope ??
        (displayText === undefined && selectedRef.current.length > 0
          ? {
              label: `${t('aiScopeSlide', { n: current + 1 })} · ${t('aiScopeSelection', { count: selectedRef.current.length })}`,
            }
          : undefined))
    lastScopeRef.current = scope
    setChat((prev) => [
      // Fallback: clear leftover streaming flags on history entries, avoiding orphan "thinking" placeholders
      ...prev.map((e) => (e.role === 'assistant' && e.streaming ? { ...e, streaming: false } : e)),
      {
        role: 'user',
        text: shown,
        ...(sentAtts.length > 0 ? { attachments: sentAtts } : {}),
        ...(sentSkills.length > 0 ? { skills: sentSkills } : {}),
        ...(scope ? { scope } : {}),
      },
      { role: 'assistant', text: '', streaming: true },
    ])
    runStartedAtRef.current = Date.now()
    setWorkSince(runStartedAtRef.current)
    setBusy(true)
    // Persist the user message (store display text + attachment metadata; loop.restore rebuilds model context on file reopen)
    persistMessage('user', shown, undefined, sentAtts, scope)
    void collectImageAttachments(sentAtts)
      .then(async (images) => {
        // AI Beautify sends the current slide's rendering along, so the model sees what it edits;
        // the note rides on the model instruction only — the chat bubble stays the localized preset text
        let modelInstruction = await withSkillBodies(instruction, sentSkills)
        if (opts?.slideShot && settingsSupportVision(settingsRef.current)) {
          const shot = await captureSlideShot(currentRef.current)
          if (shot) {
            images.push(shot)
            modelInstruction += `\n\n(Attached image: the current rendering of this slide, slideIndex ${currentRef.current}. Use it to spot visual issues the element inventory can't show.)`
          } else {
            // said rather than omitted: a model told nothing assumes it has the
            // rendering and reasons about text it cannot see
            modelInstruction += `\n\n(${NO_SCREENSHOT_NOTE})`
          }
        }
        // Clear the flag before run: loop.run sets running synchronously, leaving no re-entry window
        runStartingRef.current = false
        await onBeforeRunRef.current?.()
        if (await window.slidesApi.beginHistoryBatch()) historyBatchActiveRef.current = true
        loop.run(modelInstruction, images)
      })
      .catch(() => {
        runStartingRef.current = false
        void finishHistoryBatch().finally(() => setBusy(false))
      })
  }

  /** the attached skills' full text in front of the request; a skill that vanished is skipped */
  const withSkillBodies = async (instruction: string, names: readonly string[]) => {
    if (names.length === 0) return instruction
    const bodies = await Promise.all(
      names.map(async (name) => {
        try {
          return { name, body: await window.slidesApi.skillText(name) }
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
    (await window.slidesApi.skillsList()).map(({ name, description }) => ({ name, description }))
  const toggleSkill = (name: string) =>
    setAttachedSkills((prev) =>
      prev.includes(name) ? prev.filter((n) => n !== name) : [...prev, name],
    )

  /** One page of a queue submission — runWith's bookkeeping minus the composer and the user bubble */
  const runQueuePage = (instruction: string) =>
    new Promise<boolean>((resolve) => {
      const loop = loopRef.current
      if (!loop || loop.busy || runStartingRef.current || qcRunningRef.current) {
        resolve(false)
        return
      }
      runStartingRef.current = true
      instructionRef.current = instruction
      lastInstructionRef.current = instruction
      lastDisplayTextRef.current = undefined
      lastTurnToolsRef.current = []
      runToolsRef.current = []
      streamedTextRef.current = ''
      runSnapshotIdRef.current = null
      runUsageRef.current = undefined
      stickToBottomRef.current = true
      setChat((prev) => [
        ...prev.map((e) =>
          e.role === 'assistant' && e.streaming ? { ...e, streaming: false } : e,
        ),
        { role: 'assistant', text: '', streaming: true },
      ])
      runStartedAtRef.current = Date.now()
      setWorkSince(runStartedAtRef.current)
      setBusy(true)
      queueRunResolverRef.current = resolve
      void Promise.resolve(onBeforeRunRef.current?.())
        .then(() => window.slidesApi.beginHistoryBatch())
        .then((ok) => {
          if (ok) historyBatchActiveRef.current = true
          runStartingRef.current = false
          loop.run(instruction)
        })
        .catch(() => {
          runStartingRef.current = false
          queueRunResolverRef.current = null
          void finishHistoryBatch().finally(() => setBusy(false))
          resolve(false)
        })
    })

  const SKIP_REASON_KEY: Record<
    ResolveFailure,
    'aiQueueSkipDeleted' | 'aiQueueSkipAmbiguous' | 'aiQueueSkipNested'
  > = {
    deleted: 'aiQueueSkipDeleted',
    ambiguous: 'aiQueueSkipAmbiguous',
    nested: 'aiQueueSkipNested',
  }

  /**
   * Submit the whole queue. Anchors are resolved now, not when they were
   * queued, so deletions and page moves in between are absorbed here. Each page
   * is its own run (and its own undo batch): the agent keeps a workable turn
   * budget per page, and a failure leaves the untouched pages queued.
   */
  const sendEditQueue = async () => {
    const items = editQueue ?? []
    const loop = loopRef.current
    if (items.length === 0 || !loop || loop.busy || runStartingRef.current || qcRunningRef.current)
      return
    const resolved = resolveQueue(slidesRef.current, items)
    const groups = groupByPage(resolved)
    const skipped = resolved.filter((r) => !r.ok)
    const runnableCount = resolved.length - skipped.length

    const lines = [
      t('aiQueueSubmitted', { count: runnableCount }),
      ...groups.flatMap((g) =>
        g.entries.map(
          (e) => `${t('aiScopeSlide', { n: g.slideIndex + 1 })} · ${e.item.instruction}`,
        ),
      ),
      ...skipped.map(
        (r) =>
          `${t('aiScopeSlide', { n: r.item.slideIndex + 1 })} · ${r.item.instruction} — ${t(
            SKIP_REASON_KEY[r.reason],
          )}`,
      ),
    ]
    const shown = lines.join('\n')
    stickToBottomRef.current = true
    setChat((prev) => [
      ...prev.map((e) => (e.role === 'assistant' && e.streaming ? { ...e, streaming: false } : e)),
      { role: 'user', text: shown },
    ])
    persistMessage('user', shown)

    // Unrunnable entries leave the queue right away: re-resolving them would fail
    // the same way, and the transcript already explains why
    if (skipped.length > 0) onQueueConsume?.(skipped.map((r) => r.item.key))
    for (let i = 0; i < groups.length; i++) {
      const group = groups[i]!
      const ok = await runQueuePage(buildPageInstruction(group, groups.length, i + 1))
      if (!ok) break // stopped or failed: the remaining pages stay queued for a retry
      onQueueConsume?.(group.entries.map((e) => e.item.key))
    }
  }

  /**
   * Post-generation layout QC: each page landed by this run gets one focused pass in a fresh
   * AgentLoop. Vision models receive screenshot + inventory; text-only models receive only
   * deterministic geometry evidence. Each page's edits sit in their own history batch; if the
   * deterministic audit says the page got worse, that batch is rolled back. Progress streams
   * into one assistant chat entry.
   */
  const runQcPass = async () => {
    const pages = qcPagesRef.current
    qcPagesRef.current = []
    const access = accessRef.current
    if (pages.length === 0 || !access || qcRunningRef.current || !isQcEnabled()) return
    qcRunningRef.current = true
    const controller = new AbortController()
    qcAbortRef.current = controller
    const transport = createElectronTransport(() => settingsRef.current)
    const header = tGlobal('aiQcStart', { count: pages.length })
    const lines: string[] = []
    const renderEntry = () => [header, ...lines].join('\n')
    setWorkSince(Date.now())
    setBusy(true)
    stickToBottomRef.current = true
    // The QC entry demotes the run's reply to a mid-turn segment, whose action
    // toolbar never shows — carry its rollback point onto this entry instead
    // (settled in the finally below; runSnapshotIdRef keeps the id meanwhile)
    setChat((prev) => [
      ...prev.map((e, i) =>
        i === prev.length - 1 && e.snapshot != null ? { ...e, snapshot: undefined } : e,
      ),
      { role: 'assistant', text: header, streaming: true },
    ])
    // First kept QC batch — the run's own batch takes precedence (it is earlier,
    // so restoring it rewinds past the QC edits too)
    let qcSnapshotId: number | null = null
    // A custom endpoint may claim generic OpenAI-compatible vision support but reject the
    // first image. Fall back for that page and keep the rest of this pass geometry-only.
    let forceGeometryOnly = false
    let truncatedInARow = 0
    try {
      for (const page of pages) {
        if (controller.signal.aborted) break
        if (truncatedInARow >= QC_MAX_TRUNCATED_IN_A_ROW) {
          lines.push(tGlobal('aiQcPageSkipped', { n: page + 1 }))
          patchLastAssistant({ text: renderEntry() })
          continue
        }
        const useScreenshot = !forceGeometryOnly && settingsSupportVision(settingsRef.current)
        const shot = useScreenshot ? await captureSlideShot(page) : null
        if (useScreenshot && !shot) {
          if (slidesRef.current[page]) lines.push(tGlobal('aiQcPageSkipped', { n: page + 1 }))
          continue
        }
        const batchOpened = await window.slidesApi.beginHistoryBatch()
        let result = await qcSlidePage({
          access,
          transport,
          pageIndex: page,
          screenshot: shot,
          systemSuffix: () => aiReplyStyleSuffix(aiLangDirective),
          signal: controller.signal,
        })
        if (shot && result.error && isUnsupportedImageInputError(result.error)) {
          forceGeometryOnly = true
          result = await qcSlidePage({
            access,
            transport,
            pageIndex: page,
            screenshot: null,
            systemSuffix: () => aiReplyStyleSuffix(aiLangDirective),
            signal: controller.signal,
          })
        }
        const batchId = batchOpened ? await window.slidesApi.endHistoryBatch() : null
        if (controller.signal.aborted) break
        truncatedInARow = qcGaveNoVerdict(result) ? truncatedInARow + 1 : 0
        if (qcGaveNoVerdict(result)) {
          console.warn(`[slides-qc] page ${page + 1} skipped: the check ended at the output cap`)
          lines.push(tGlobal('aiQcPageSkipped', { n: page + 1 }))
        } else if (result.error) {
          // QC is optional polish. Keep provider/network details in diagnostics instead of
          // exposing a noisy raw API error in the completed generation transcript.
          console.warn(`[slides-qc] page ${page + 1} skipped:`, result.error)
          lines.push(tGlobal('aiQcPageSkipped', { n: page + 1 }))
        } else if (result.edited && result.postIssues > result.preIssues) {
          // The fix made the deterministic audit worse — undo this page's batch
          if (typeof batchId === 'number') {
            const restored = await window.slidesApi.aiSnapshotRestore(batchId)
            if (restored)
              applyDeckRef.current(restored, Math.min(currentRef.current, restored.length - 1))
          }
          lines.push(tGlobal('aiQcPageReverted', { n: page + 1 }))
        } else if (result.edited) {
          const summary =
            result.reply && result.reply.toUpperCase() !== 'OK'
              ? result.reply
              : tGlobal('aiQcPageFixedDefault')
          lines.push(tGlobal('aiQcPageFixed', { n: page + 1, summary }))
          if (typeof batchId === 'number' && qcSnapshotId == null) qcSnapshotId = batchId
        } else {
          lines.push(tGlobal('aiQcPageOk', { n: page + 1 }))
        }
        patchLastAssistant({ text: renderEntry() })
      }
      if (controller.signal.aborted) lines.push(tGlobal('aiQcStopped'))
    } finally {
      qcRunningRef.current = false
      qcAbortRef.current = null
      const finalText = renderEntry()
      patchLastAssistant({
        streaming: false,
        text: finalText,
        snapshot: runSnapshotIdRef.current ?? qcSnapshotId ?? undefined,
      })
      persistMessage('assistant', finalText)
      setBusy(false)
    }
  }
  runQcPassRef.current = runQcPass

  /** Finish pending survey cards as "skipped" (called on stop/new conversation, avoiding leftover cards and orphan promises) */
  const dismissClarify = () => {
    clarifyResolverRef.current?.({ answers: '', cancelled: true })
    clarifyResolverRef.current = null
    setActiveClarify(null)
  }

  const cancel = () => {
    msgQueue.hold()
    dismissClarify()
    qcAbortRef.current?.abort()
    loopRef.current?.cancel()
  }

  // Abort a QC pass still running when the panel unmounts (new file / panel remount by key)
  useEffect(() => () => qcAbortRef.current?.abort(), [])

  const retry = () =>
    runWith(lastInstructionRef.current, lastDisplayTextRef.current, {
      attachments: lastAttachmentsRef.current,
      retry: true,
    })

  const newChat = () => {
    msgQueue.clear()
    dismissClarify()
    qcAbortRef.current?.abort()
    loopRef.current?.reset()
    setBusy(false)
    rollbackUndoRef.current = null
    setChat([])
    // Same as docs (#195): the restored transcript is painted above the live
    // turn, so it must clear too — otherwise the old conversation survives.
    setHistoricChat([])
    // Answered clarifications are transcript too: they render under their
    // original message index, so stale entries would re-attach to unrelated
    // new messages after an index collision.
    setClarifyAnswers([])
    // Unsent composer attachments would otherwise ride into the next chat's
    // file context (availableAttachments merges sent + live), mirroring docs.
    setAttachments([])
    setAttachedSkills([])
    setAttachNotice(null)
    sentAttachmentsRef.current = []
    readAttachmentPathsRef.current.clear()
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

  /** Files pasted into the input box: those with local paths go the regular attachment route; pure bitmaps like screenshots land in a temp file first */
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
    if (hideRail) return null
    return (
      <button
        className="ai-rail"
        data-tip={t('appAiRailExpand')}
        aria-label={t('appAiRailExpand')}
        onClick={onExpand}
      >
        <GensparkMark size={22} />
      </button>
    )
  }

  // which assistant rounds share one work-session row (one pass over the transcript)
  const workPlan = planWorkSessions(chat)

  return (
    <aside
      ref={asideRef}
      style={{ width: '100%' }}
      className={`ai-panel${dragOver ? ' ai-panel-dragover' : ''}${resizing ? ' ai-panel-resizing' : ''}`}
      dir={isRtl ? 'rtl' : undefined}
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
    >
      <div
        className="ai-panel-resizer"
        onPointerDown={startResize}
        role="separator"
        aria-orientation="vertical"
        aria-label={t('aiPanelTitle')}
      />
      <div className="ai-panel-header">
        <span className="ai-panel-title">
          <GensparkMark size={22} />
          {t('aiPanelTitle')}
        </span>
        <div className="ai-panel-header-actions">
          {(chat.length > 0 || historicChat.length > 0) && (
            <button
              className="ai-header-btn"
              onClick={newChat}
              data-tip={t('aiNewChat')}
              aria-label={t('aiNewChat')}
            >
              <IconNewChat size={15} />
            </button>
          )}
          {onCollapse && (
            <button
              className="ai-header-btn ai-panel-collapse"
              onClick={onCollapse}
              data-tip={t('aiCollapsePanel')}
              aria-label={t('aiCollapsePanel')}
            >
              <IconSidebarCollapse size={15} />
            </button>
          )}
        </div>
      </div>

      <div ref={logRef} className="ai-chat" onScroll={onLogScroll}>
        {/* Past conversation (read-only transcript, not fed to the model), displayed continuously with the current turn */}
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
                    hasDetail={toolHasDetail}
                    renderDetail={renderToolDetail}
                  />
                )}
                {entry.text && (
                  <div dir="auto">
                    <Markdown text={entry.text} />
                  </div>
                )}
              </div>
            ))}
            <div className="ai-history-sep">{t('aiHistorySep')}</div>
          </>
        )}
        {chat.length === 0 && historicChat.length === 0 && (
          <div className="ai-chat-empty">
            <div className="ai-chat-empty-title">
              {t(deckEmpty ? 'aiEmptyGenTitle' : 'aiEmptyTitle')}
            </div>
            <div className="ai-chat-empty-body">
              {t(deckEmpty ? 'aiEmptyGenBody1' : 'aiEmptyBody1')}{' '}
              {t(deckEmpty ? 'aiEmptyGenBody2' : 'aiEmptyBody2')}
            </div>
            <div className="ai-starter-list">
              {starterPrompts(t, deckEmpty ?? false).map((p) => (
                <button
                  key={p}
                  className="ai-starter"
                  onClick={() => {
                    setInput(p)
                    inputRef.current?.focus()
                  }}
                >
                  {p}
                </button>
              ))}
            </div>
          </div>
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
            (!!(entry.text || entry.error) || entry.snapshot != null || !!entry.rolledBack)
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
          const hasClarify = clarifyAnswers.some((c) => c.afterIdx === i)
          if (
            entry.role === 'assistant' &&
            !entry.text &&
            !entry.error &&
            !sessionSteps &&
            !showTyping &&
            !showUsage &&
            !showToolbar &&
            !entry.loginRequired &&
            !entry.deckProgress &&
            !hasClarify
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
                    label={chat[i - 1]?.role === 'assistant' ? t('aiContinuing') : t('aiThinking')}
                  />
                </span>
              ) : entry.role === 'assistant' ? (
                entry.text && (
                  <div dir="auto">
                    <Markdown text={entry.text} />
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
                  hasDetail={toolHasDetail}
                  renderDetail={renderToolDetail}
                />
              )}
              {entry.error && (
                <div className="ai-msg-error">{t('aiMsgError', { error: entry.error })}</div>
              )}
              {entry.loginRequired && (
                <button className="ai-login-btn" onClick={() => void window.slidesApi.aiGskLogin()}>
                  {t('aiGskLoginBtn')}
                </button>
              )}
              {entry.deckProgress && <DeckProgressCard progress={entry.deckProgress} />}
              {/* reply footer: actions lead, the request's token total rests at the far end */}
              {(showToolbar || showUsage) && (
                <div className="ai-msg-toolbar">
                  {entry.text && (
                    <button
                      className="ai-msg-tool-btn"
                      onClick={() => copyMessage(entry.text, i)}
                      aria-label={t('aiCopyReply')}
                      data-tip={t('aiCopyReply')}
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
                      aria-label={t('aiRegenerate')}
                      data-tip={t('aiRegenerate')}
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
                        onClick={() => void undoRollback()}
                      />
                    </>
                  )}
                  {entry.snapshot != null && !entry.rolledBack && (
                    <>
                      {/* hairline between reply actions (icons) and the document action (icon+label);
                          CSS shows it only when an icon button actually precedes it */}
                      <span className="ai-rollback-sep" aria-hidden />
                      <AiRollbackButton
                        label={t('aiRollback')}
                        disabled={busy}
                        onClick={() => void rollback(entry.snapshot!)}
                      />
                    </>
                  )}
                  {showUsage && entry.usage && (
                    <AiUsageChip usage={entry.usage} conversation={sessionUsage} lang={lang} />
                  )}
                </div>
              )}
              {clarifyAnswers
                .filter((c) => c.afterIdx === i)
                .map((c, k) => (
                  <div key={`ca${k}`} className="ai-clarify-answered">
                    {c.qa.map((pair, m) => (
                      <div key={m} className="ai-clarify-answered-row">
                        <div className="ai-clarify-answered-q">{pair.q}</div>
                        <div className="ai-clarify-answered-a">{pair.a}</div>
                      </div>
                    ))}
                  </div>
                ))}
            </div>
          )
        })}
        {activeClarify && (
          <div className="ai-clarify-chip" role="status">
            <span className="ai-clarify-chip-eyebrow">{t('aiClarifyTitle')}</span>
            <span className="ai-clarify-chip-arrow" aria-hidden>
              ↓
            </span>
          </div>
        )}
      </div>

      {activeClarify ? (
        /* Docked in the composer slot with the composer's own outer spacing */
        <div className="ai-composer">
          <ClarifyCard
            questions={activeClarify}
            onSubmit={(answers, qa) => {
              clarifyResolverRef.current?.({ answers })
              clarifyResolverRef.current = null
              setActiveClarify(null)
              setClarifyAnswers((prev) => [...prev, { afterIdx: chat.length - 1, qa }])
            }}
            onSkip={() => {
              clarifyResolverRef.current?.({ answers: '', cancelled: true })
              clarifyResolverRef.current = null
              setActiveClarify(null)
            }}
          />
        </div>
      ) : (
        <div className="ai-composer">
          {editQueue && editQueue.length > 0 && (
            <EditQueueCard
              items={editQueue}
              slides={slides}
              busy={busy}
              onEditInstruction={(key, instruction) => onQueueEditInstruction?.(key, instruction)}
              onRemove={(key) => onQueueRemove?.(key)}
              onDiscardAll={() => onQueueClear?.()}
              onFocus={(key) => onQueueFocus?.(key)}
              onSend={() => void sendEditQueue()}
            />
          )}
          {attachNotice && <div className="ai-attach-notice">{attachNotice}</div>}
          <div className="ai-input-box">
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
            <AiSkillChips lang={lang} names={attachedSkills} onRemove={toggleSkill} />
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
                        data-tip={t('aiRemoveAttachment')}
                        aria-label={t('aiRemoveAttachment')}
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
                        <span className="ai-attachment-card-name">{truncateCardName(a.name)}</span>
                        <span className="ai-attachment-card-size">
                          {formatAttachmentSize(a.sizeBytes)}
                        </span>
                      </span>
                      <button
                        className="ai-attachment-thumb-remove"
                        onClick={() => removeAttachment(a.path)}
                        data-tip={t('aiRemoveAttachment')}
                        aria-label={t('aiRemoveAttachment')}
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
            <textarea
              ref={inputRef}
              value={input}
              dir="auto"
              spellCheck={spellcheck}
              data-slides-ai-input="true"
              data-deck-undo-ready={!busy && !inputEditedSinceRunRef.current ? 'true' : 'false'}
              placeholder={
                busy
                  ? AI_QUEUE_LABELS[lang].queuePlaceholder
                  : t(deckEmpty ? 'aiInputPlaceholderGen' : 'aiInputPlaceholder')
              }
              onChange={(e) => {
                inputEditedSinceRunRef.current = true
                setInput(e.target.value)
              }}
              onCompositionStart={ime.handleCompositionStart}
              onCompositionEnd={ime.handleCompositionEnd}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && !e.shiftKey) {
                  e.preventDefault()
                  if (ime.isImeConfirm(e.nativeEvent)) return
                  if (busy) enqueueDraft()
                  else run()
                } else if (e.key === 'Escape' && busy) {
                  e.preventDefault()
                  cancel()
                }
              }}
              onPaste={(e) => {
                const files = Array.from(e.clipboardData.files)
                if (files.length === 0) return
                e.preventDefault()
                void onPasteFiles(files)
              }}
              rows={1}
            />
            <div className="ai-input-footer">
              <AiSkillsMenu
                lang={lang}
                listSkills={listSkillsForMenu}
                selected={attachedSkills}
                onToggle={toggleSkill}
                onAddFile={() => void pickAttachments()}
                onManage={() => void window.slidesApi.openSkillsSettings?.().catch(() => {})}
              />
              <ReplyStylePicker lang={lang} />
              <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />
              {busy ? (
                <button
                  className="ai-send-btn ai-stop-btn"
                  onClick={cancel}
                  data-tip={t('aiStopGeneration')}
                  aria-label={t('aiStop')}
                >
                  <IconComposerStop />
                </button>
              ) : (
                <button
                  className="ai-send-btn"
                  onClick={run}
                  disabled={!input.trim()}
                  data-tip={t('aiSend')}
                  aria-label={t('aiSend')}
                >
                  <IconComposerEnter />
                </button>
              )}
            </div>
          </div>
        </div>
      )}
    </aside>
  )
}

/** Image URL regex: starts with http(s), extension is a common image format */
const IMAGE_URL_RE = /https?:\/\/[^\s"'<>]+\.(?:jpg|jpeg|png|webp|gif|bmp|svg)(?:\?[^\s"'<>]*)?/gi

/** URL regex (inline link detection) */
const URL_RE = /https?:\/\/[^\s"'<>]+/g

/** Extract the list of image URLs from tool output */
function extractImageUrls(text: string): string[] {
  return Array.from(new Set(Array.from(text.matchAll(IMAGE_URL_RE), (m) => m[0])))
}

/** Open external links (Electron renderer: window.open target=_blank, Electron routes external links to the system browser) */
function openExternal(url: string) {
  window.open(url, '_blank', 'noreferrer')
}

/** Split text into plain-text and link fragments by URL */
function renderLineWithLinks(line: string, keyPrefix: string): React.ReactNode {
  const parts: React.ReactNode[] = []
  let last = 0
  const re = new RegExp(URL_RE.source, 'g')
  let m: RegExpExecArray | null
  while ((m = re.exec(line)) !== null) {
    if (m.index > last) parts.push(line.slice(last, m.index))
    const url = m[0]
    parts.push(
      <a
        key={`${keyPrefix}-${m.index}`}
        href={url}
        className="ai-tool-output-link"
        onClick={(e) => {
          e.preventDefault()
          openExternal(url)
        }}
      >
        {url}
      </a>,
    )
    last = m.index + url.length
  }
  if (last < line.length) parts.push(line.slice(last))
  return parts
}

/** a finished step opens when it left text output or structured display data */
function toolHasDetail(tool: ToolActivity): boolean {
  return !!(
    tool.output ||
    tool.display?.items?.length ||
    (tool.display?.kind === 'text' && tool.display.text)
  )
}

/** an opened step shows the deck's own output panel (images, slide lists, text) */
function renderToolDetail(tool: ToolActivity): React.JSX.Element {
  return <ToolOutputPanel name={tool.name} output={tool.output ?? ''} display={tool.display} />
}

/** Tool output panel: prefer display side-channel data, falling back to name-based inference + output text */
function ToolOutputPanel({
  name,
  output,
  display,
}: {
  name: string
  output: string
  display?: ToolDisplay
}) {
  // ── Preferred: structured display data filled by the tool ──
  if (display?.kind === 'images' && display.items && display.items.length > 0) {
    return (
      <div className="ai-tool-output ai-tool-output-images">
        {display.items.map((item, i) => (
          <ImageThumb key={i} url={item.url} title={item.title} />
        ))}
      </div>
    )
  }

  if (display?.kind === 'links' && display.items && display.items.length > 0) {
    return (
      <div className="ai-tool-output ai-tool-output-links">
        {display.items.map((item, i) => (
          <div key={i} className="ai-tool-output-link-row">
            <a
              className="ai-tool-output-link"
              href={item.url}
              onClick={(e) => {
                e.preventDefault()
                openExternal(item.url)
              }}
              data-tip={item.url}
            >
              {item.title || item.url}
            </a>
          </div>
        ))}
      </div>
    )
  }

  if (display?.kind === 'text' && display.text) {
    return <div className="ai-tool-output ai-tool-output-pre">{display.text}</div>
  }

  // ── Fallback: name-based inference (backward compatible, used when display is missing) ──
  const isImageSearch = /image_search|搜图|image.*search/i.test(name)
  const isWebSearch = /web_search|search_web|网页.*搜索|搜索|browse/i.test(name)

  if (isImageSearch) {
    const urls = extractImageUrls(output)
    if (urls.length > 0) {
      return (
        <div className="ai-tool-output ai-tool-output-images">
          {urls.map((url, i) => (
            <ImageThumb key={i} url={url} />
          ))}
        </div>
      )
    }
  }

  if (isWebSearch) {
    const lines = output.split('\n')
    return (
      <div className="ai-tool-output ai-tool-output-text">
        {lines.map((line, i) => (
          <div key={i} className="ai-tool-output-line">
            {renderLineWithLinks(line, String(i))}
          </div>
        ))}
      </div>
    )
  }

  // Default: pre-wrap plain text
  return <div className="ai-tool-output ai-tool-output-pre">{output}</div>
}

/** Single thumbnail: broken images auto-hide */
function ImageThumb({ url, title }: { url: string; title?: string }) {
  const [hidden, setHidden] = useState(false)
  if (hidden) return null
  return (
    <button
      className="ai-tool-output-img-btn"
      onClick={() => openExternal(url)}
      data-tip={title ?? url}
    >
      <img
        src={generatedImageDisplayUrl(url)}
        alt={title ?? ''}
        loading="lazy"
        onError={() => setHidden(true)}
      />
    </button>
  )
}

/** Generation progress card: structured step archive (style → plan → images → pages → done) */
function DeckProgressCard({ progress }: { progress: DeckProgressSnapshot }) {
  const { t } = useI18n()
  // Collapsed by default: while generating only the one-line head shows (fewer concurrent loaders);
  // expanding is a view-only toggle
  const [open, setOpen] = useState(false)
  const { head, steps } = deriveDeckProgressView(progress, t)
  const pages = progress.pages

  if (steps.length === 0) return null

  return (
    <div className="deck-progress-card">
      <button
        type="button"
        className="deck-progress-head"
        aria-expanded={open}
        onClick={() => setOpen(!open)}
      >
        {head.tone === 'running' && <span className="deck-progress-spinner" aria-hidden />}
        {head.tone === 'done' ? (
          <span className="deck-progress-done">{head.text}</span>
        ) : (
          <span className={`deck-progress-title${head.tone === 'error' ? ' is-error' : ''}`}>
            {head.text}
          </span>
        )}
        <span className={`ai-tool-chip-caret${open ? ' open' : ''}`} aria-hidden>
          ›
        </span>
      </button>
      <div className={`deck-progress-body${open ? ' open' : ''}`}>
        <div className="deck-progress-body-inner">
          <div className="deck-progress-steps">
            {steps.map((step) => (
              <div key={step.key} className="deck-progress-step">
                <span className={`deck-progress-icon ${step.stepStatus}`}>
                  {step.stepStatus === 'running' ? (
                    <span className="deck-progress-spinner" />
                  ) : step.stepStatus === 'stopped' ? (
                    <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
                      <path
                        d="M2.5 6h7"
                        stroke="currentColor"
                        strokeWidth="0.75"
                        strokeLinecap="round"
                      />
                    </svg>
                  ) : step.stepStatus === 'done' ? (
                    <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
                      <path
                        d="M2 6l3 3 5-5"
                        stroke="currentColor"
                        strokeWidth="0.75"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                  ) : (
                    <svg width="11" height="11" viewBox="0 0 12 12" fill="none">
                      <path
                        d="M2 2l8 8M10 2l-8 8"
                        stroke="currentColor"
                        strokeWidth="0.75"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                  )}
                </span>
                <span className="deck-progress-step-label">{step.label}</span>
              </div>
            ))}
          </div>
          {pages && pages.items.length > 0 && (
            <div className="deck-progress-pages">
              {pages.items.map((p, i) => (
                <div key={i} className={`deck-progress-page-item deck-progress-page-${p.status}`}>
                  <span className="deck-progress-page-icon">
                    {p.status === 'done'
                      ? '✓'
                      : p.status === 'error'
                        ? '✗'
                        : p.status === 'running'
                          ? '⋯'
                          : '·'}
                  </span>
                  <span className="deck-progress-page-title">{`${t('aiPageN', { n: i + 1 })}${p.title ? '·' + p.title : ''}`}</span>
                  {p.status === 'error' && p.error && (
                    <span className="deck-progress-page-error-text" data-tip={p.error}>
                      {p.error}
                    </span>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  )
}

/** Survey card: options clickable per question (single/multi), with "decide for me" and "Other (fill in)". */
function ClarifyCard({
  questions,
  onSubmit,
  onSkip,
}: {
  questions: ClarifyQuestion[]
  onSubmit: (answers: string, qa: Array<{ q: string; a: string }>) => void
  onSkip: () => void
}) {
  const { t } = useI18n()
  const decideAnswer = t('aiClarifyDecideAnswer')
  // Per question: set of selected options + the "Other" free text
  const [picked, setPicked] = useState<Record<string, Set<string>>>({})
  const [other, setOther] = useState<Record<string, string>>({})
  // Latest selections for the delayed auto-submit (the timer closure would otherwise
  // read the pre-click state and drop the final pick)
  const pickedRef = useRef(picked)
  pickedRef.current = picked
  const otherRef = useRef(other)
  otherRef.current = other
  // Pager view-state (one question at a time): back-nav limited to visited range,
  // single-select auto-advances after a beat, typing cancels the pending advance
  const [qIdx, setQIdx] = useState(0)
  const [furthest, setFurthest] = useState(0)
  const [slideDir, setSlideDir] = useState<'next' | 'prev'>('next')
  const advanceTimerRef = useRef<number | null>(null)

  const cancelAdvance = () => {
    if (advanceTimerRef.current) {
      window.clearTimeout(advanceTimerRef.current)
      advanceTimerRef.current = null
    }
  }

  const goTo = (i: number) => {
    cancelAdvance()
    const clamped = Math.max(0, Math.min(i, questions.length - 1))
    setSlideDir(clamped >= qIdx ? 'next' : 'prev')
    setQIdx(clamped)
    setFurthest((f) => Math.max(f, clamped))
  }

  // Single-select: picking advances; picking on the LAST question submits after the
  // same beat (typing in "Other" or navigating cancels the pending action)
  const scheduleAdvance = (from: number) => {
    cancelAdvance()
    const last = from >= questions.length - 1
    advanceTimerRef.current = window.setTimeout(() => {
      advanceTimerRef.current = null
      if (last) submit()
      else goTo(from + 1)
    }, 250)
  }

  useEffect(() => cancelAdvance, [])

  const toggle = (qid: string, opt: string, multi?: boolean, exclusive?: boolean) => {
    setPicked((prev) => {
      const cur = new Set(prev[qid] ?? [])
      if (multi) {
        if (exclusive) {
          cur.clear()
          cur.add(opt)
        } else {
          cur.delete(decideAnswer)
          if (cur.has(opt)) cur.delete(opt)
          else cur.add(opt)
        }
      } else {
        cur.clear()
        cur.add(opt)
      }
      return { ...prev, [qid]: cur }
    })
  }

  const submit = () => {
    const qa = questions.map((q) => {
      const chosen = [...(pickedRef.current[q.id] ?? [])]
      const ot = (otherRef.current[q.id] ?? '').trim()
      if (ot) chosen.push(ot)
      const ans = chosen.length ? chosen.join('、') : t('aiClarifyDecideAnswer')
      return { q: q.label, a: ans }
    })
    onSubmit(qa.map(({ q, a }) => `${q}: ${a}`).join('\n'), qa)
  }

  const q = questions[qIdx]
  const isLast = qIdx === questions.length - 1
  const selCount = picked[q.id]?.size ?? 0
  const hasAnswer = selCount > 0 || !!other[q.id]?.trim()

  const renderOpt = (opt: string, label: string) => (
    <button
      key={opt}
      className={`ai-clarify-opt${q.multi ? ' multi' : ''}${picked[q.id]?.has(opt) ? ' ai-clarify-opt-on' : ''}`}
      role={q.multi ? 'checkbox' : 'radio'}
      aria-checked={picked[q.id]?.has(opt) ?? false}
      onClick={() => {
        const isDecide = opt === decideAnswer
        toggle(q.id, opt, q.multi, isDecide)
        if (isDecide) {
          setOther((prev) => ({ ...prev, [q.id]: '' }))
          scheduleAdvance(qIdx)
        } else if (q.multi) {
          cancelAdvance()
        } else {
          scheduleAdvance(qIdx)
        }
      }}
    >
      <span className="ai-clarify-opt-box" aria-hidden />
      <span className="ai-clarify-opt-label">{label}</span>
      {!q.multi && (
        <span className="ai-clarify-opt-arrow" aria-hidden>
          ›
        </span>
      )}
    </button>
  )

  return (
    <div className="ai-clarify-card">
      <div className="ai-clarify-head">
        <span className="ai-clarify-head-label">{t('aiClarifyTitle')}</span>
        <span className="ai-clarify-head-progress" aria-live="polite">
          {`${qIdx + 1} / ${questions.length}`}
        </span>
        <span className="ai-clarify-head-arrows">
          <button
            type="button"
            className="ai-clarify-head-arrow"
            disabled={qIdx === 0}
            onClick={() => goTo(qIdx - 1)}
            aria-label={t('aiClarifyPrev')}
          >
            ‹
          </button>
          <button
            type="button"
            className="ai-clarify-head-arrow"
            disabled={qIdx >= furthest || !hasAnswer}
            onClick={() => goTo(qIdx + 1)}
            aria-label={t('aiClarifyNext')}
          >
            ›
          </button>
        </span>
      </div>
      <div key={q.id} className={`ai-clarify-q slide-${slideDir}`}>
        <div className="ai-clarify-question-head">
          <div className="ai-clarify-label">{q.label}</div>
          {q.multi && <span className="ai-clarify-multi-badge">{t('aiClarifyMulti')}</span>}
        </div>
        {q.description && <div className="ai-clarify-desc">{q.description}</div>}
        <div className="ai-clarify-opts">
          {q.options.map((opt) => renderOpt(opt, opt))}
          {renderOpt(decideAnswer, t('aiClarifyDecide'))}
        </div>
        <input
          className="ai-clarify-other"
          placeholder={t('aiClarifyOther')}
          value={other[q.id] ?? ''}
          onChange={(e) => {
            cancelAdvance()
            const value = e.target.value
            setOther((p) => ({ ...p, [q.id]: value }))
            if (value.trim()) {
              setPicked((prev) => {
                const cur = new Set(prev[q.id] ?? [])
                cur.delete(decideAnswer)
                return { ...prev, [q.id]: cur }
              })
            }
          }}
        />
      </div>
      <div className={`ai-clarify-actions${q.multi ? ' multi' : ''}`}>
        {q.multi && selCount > 0 && (
          <span className="ai-clarify-count">{t('aiClarifySelected', { n: selCount })}</span>
        )}
        <span className="ai-clarify-actions-btns">
          <button className="ai-clarify-skip" onClick={onSkip}>
            {t('aiClarifySkip')}
          </button>
          {isLast ? (
            <button className="ai-clarify-submit" onClick={submit} disabled={!hasAnswer}>
              {t('aiClarifySubmit')}
            </button>
          ) : (
            /* Multi-select waits for an explicit Next; single-select advances by picking. */
            q.multi && (
              <button
                type="button"
                className="ai-clarify-next"
                onClick={() => goTo(qIdx + 1)}
                disabled={!hasAnswer}
                aria-label={t('aiClarifyNext')}
              >
                <span>{t('aiClarifyNext')}</span>
                <span className="ai-clarify-next-arrow" aria-hidden>
                  →
                </span>
              </button>
            )
          )}
        </span>
      </div>
    </div>
  )
}
