import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  createIpcTransport,
  streamText,
  withAttachedSkills,
  type AgentImage,
} from '@genoffice/agent-core'
import {
  endpointSupportsVision,
  isUnsupportedImageInputError,
} from '@genoffice/ai-provider/browser'
import type { Lang } from '@genoffice/i18n'
import {
  AI_PICTURE_LABELS,
  AiModelPicker,
  AiRollbackButton,
  AiSkillChips,
  AiSkillsMenu,
  AiTypingIndicator,
  AttachedPictures,
  AttachedPicturesNotice,
  GensparkChat,
  GensparkComposer,
  GensparkEmptyState,
  GensparkLoginButton,
  GensparkPanel,
  GensparkRetryIcon,
  IconSidebarCollapse,
  IconNewChat,
  SentPictures,
  useAiPanelPrefs,
  useAttachedPictures,
  type AttachedPicture,
} from '@genoffice/ui'
import type { WhiteboardAiApi, WhiteboardApi } from '../../shared/api'
import { fitPicture } from './fit-picture'
import { boardPicture } from './board-picture'
import { FL_STACK, Icon } from '../icons'
import { summarizeOps, type OpName, type RejectedOp, type RejectReason } from '../../ops'
import {
  BOARD_SYSTEM_PROMPT,
  PICTURE_PROMPT,
  buildBoardRequest,
  changesBoard,
  drawingBegun,
  parseBoardReply,
  type BoardReply,
  type Titled,
} from './board-assistant'
import type { Board, Canvas } from '../../shared/board'
import type { ReplyState } from './reply-state'
import type { StringKey } from '../i18n/locale'
import { translateFor } from '../i18n/locale'

interface Request {
  prompt: string
  user: string
  // the object each short id in `user` stands for
  ids: ReadonlyMap<string, string>
  page: string
  // the objects in `user`, which a model that takes images is also shown
  pictured?: Canvas
  // the pictures attached to this message, and those of the messages before it
  pictures?: readonly AttachedPicture[]
  earlier?: readonly AttachedPicture[]
  // the skills attached to this message, whose text goes in front of it
  skills?: readonly string[]
  // asked again for another reply in place of the last one
  again?: boolean
}

// follow-ups go on about a picture sent before; this many of the latest go along
const MOST_EARLIER = 4

const OP_LABEL: Record<OpName, StringKey> = {
  add: 'aiOpAdd',
  update: 'aiOpEdit',
  move: 'aiOpMove',
  resize: 'aiOpResize',
  rotate: 'aiOpRotate',
  delete: 'aiOpDelete',
  connect: 'aiOpConnect',
  disconnect: 'aiOpDisconnect',
  lock: 'aiOpLock',
  unlock: 'aiOpUnlock',
  order: 'aiOpOrder',
  style: 'aiOpStyle',
  align: 'aiOpAlign',
  distribute: 'aiOpDistribute',
  group: 'aiOpGroup',
  ungroup: 'aiOpUngroup',
  layout: 'aiOpLayout',
  diagram: 'aiOpAdd',
  sequence: 'aiOpAdd',
  topic: 'menuAddSubtopic',
  reparent: 'aiOpMove',
  mindmap: 'mindMake',
  structure: 'panelStructure',
  theme: 'color',
  mark: 'panelMarkers',
  label: 'labelsField',
  fold: 'menuCollapseTopic',
  boundary: 'mindBoundary',
  summary: 'mindSummary',
  relate: 'mindRelationship',
  copy: 'menuDuplicate',
  link: 'panelLink',
  reshape: 'tableShape',
  picture: 'addImage',
  pool: 'tplSwimlane',
  lane: 'laneAdd',
  table: 'tableTitle',
}
const WHY: Record<RejectReason, StringKey> = {
  invalid: 'aiWhyInvalid',
  missing: 'aiWhyMissing',
  locked: 'aiWhyLocked',
  unsupported: 'aiWhyUnsupported',
  limit: 'aiWhyLimit',
}

interface FailedRequest extends Request {
  error: string
  needsLogin: boolean
}

interface Message {
  prompt: string
  reply: BoardReply
  request: Request
  // the board as the reply left it, once it is on the board
  made?: Board
  rejected?: RejectedOp[]
}

export function AiPanel({
  api,
  lang,
  open,
  hasModelSettings,
  board,
  page,
  selection,
  asked,
  generatePicture,
  view,
  onClose,
  onInsert,
  whenFree,
  replyState,
  onUndo,
  onRedo,
}: {
  api: WhiteboardAiApi
  lang: Lang
  open: boolean
  hasModelSettings: boolean
  board: Titled
  /** the page `board` is: a reply goes onto the page it was asked on */
  page: string
  selection: ReadonlySet<string>
  /** a request spoken to voice control: sent as it arrives */
  asked?: { text: string; nonce: number }
  /** absent where no image can be generated: the assistant is then not told about pictures */
  generatePicture?: WhiteboardApi['generatePicture']
  /** the part of the board on screen, which "the top right corner" is a corner of */
  view(): { x: number; y: number; width: number; height: number } | undefined
  onClose(): void
  onInsert(
    reply: BoardReply,
    ids: ReadonlyMap<string, string>,
    page: string,
  ): false | { applied: boolean; rejected: RejectedOp[]; made?: Board }
  /** settles once nobody is typing, dragging or presenting on the board */
  whenFree(signal: AbortSignal): Promise<void>
  replyState(made: Board): ReplyState
  /** both false when the reply is not the step next to undo or redo */
  onUndo(made: Board): boolean
  onRedo(made: Board): boolean
}) {
  const t = translateFor(lang)
  const { side } = useAiPanelPrefs()
  const modelBridge = useMemo(
    () => ({
      getSettings: api.getSettings,
      setSettings: api.setSettings,
      onSettingsChanged: api.onSettingsChanged,
      gskLoggedIn: async () => (await api.gskStatus()).loggedIn,
      openModelSettings: hasModelSettings ? api.openModelSettings : undefined,
    }),
    [api, hasModelSettings],
  )
  const [draft, setDraft] = useState('')
  const pictures = useAttachedPictures(modelBridge, lang)
  const [history, setHistory] = useState<Message[]>([])
  const [skills, setSkills] = useState<readonly string[]>([])
  const [waitingForLogin, setWaitingForLogin] = useState(false)
  const [busy, setBusy] = useState(false)
  const [receiving, setReceiving] = useState(false)
  const [drawing, setDrawing] = useState(false)
  const [replacing, setReplacing] = useState(false)
  const [copied, setCopied] = useState<number>()
  const [pendingPrompt, setPendingPrompt] = useState('')
  const [pendingPictures, setPendingPictures] = useState<readonly AttachedPicture[]>()
  const [pendingSkills, setPendingSkills] = useState<readonly string[]>()
  const [error, setError] = useState('')
  const [failed, setFailed] = useState<FailedRequest>()
  const run = useRef<AbortController | null>(null)
  const input = useRef<HTMLTextAreaElement | null>(null)
  const scroll = useRef<HTMLDivElement | null>(null)
  const pickPictures = useRef<HTMLInputElement | null>(null)

  const refreshStatus = useCallback(async () => {
    try {
      const result = await api.gskStatus()
      if (result.loggedIn) setWaitingForLogin(false)
      return result.loggedIn
    } catch {
      return undefined
    }
  }, [api])

  useEffect(() => {
    if (!open) return
    void refreshStatus()
    window.addEventListener('focus', refreshStatus)
    const unsubscribe = api.onSettingsChanged(() => void refreshStatus())
    return () => {
      unsubscribe()
      window.removeEventListener('focus', refreshStatus)
    }
  }, [api, open, refreshStatus])

  useEffect(() => {
    if (!open || !waitingForLogin) return
    const poll = window.setInterval(() => void refreshStatus(), 1500)
    const timeout = window.setTimeout(() => setWaitingForLogin(false), 180000)
    return () => {
      window.clearInterval(poll)
      window.clearTimeout(timeout)
    }
  }, [open, waitingForLogin, refreshStatus])

  useEffect(
    () => () => {
      const active = run.current
      run.current = null
      active?.abort()
    },
    [],
  )
  useEffect(() => {
    if (open) input.current?.focus({ preventScroll: true })
  }, [open])
  useEffect(() => {
    const body = scroll.current
    if (open && body) body.scrollTop = body.scrollHeight
  }, [open, receiving, history, pendingPrompt, failed])

  async function login() {
    setError('')
    setWaitingForLogin(true)
    try {
      await api.gskLogin()
    } catch {
      setWaitingForLogin(false)
      setError(t('aiSignInFailed'))
    }
  }

  async function send(retry?: Request, spoken?: string) {
    const prompt = retry?.prompt ?? (spoken ?? draft).trim().slice(0, 2000)
    if (!prompt || run.current) return
    const written = !retry && spoken === undefined
    const sent = written ? pictures.take() : []
    const sentSkills = written ? skills : []
    if (sentSkills.length) setSkills([])
    const earlier = history.flatMap((item) => item.request.pictures ?? []).slice(-MOST_EARLIER)
    const request: Request = retry ?? {
      prompt,
      page,
      ...buildBoardRequest(board, selection, prompt, history, view(), {
        now: sent.length,
        earlier: earlier.length,
      }),
      ...(sent.length ? { pictures: sent } : {}),
      ...(earlier.length ? { earlier } : {}),
      ...(sentSkills.length ? { skills: sentSkills } : {}),
    }
    const controller = new AbortController()
    run.current = controller
    if (written) setDraft('')
    setBusy(true)
    setReplacing(Boolean(request.again))
    setPendingPrompt(prompt)
    setPendingPictures(request.pictures)
    setPendingSkills(request.skills)
    setFailed(undefined)
    setError('')
    setReceiving(false)
    setDrawing(false)
    const fail = (message: string, needsLogin = false) =>
      setFailed({ ...request, error: message, needsLogin })
    const signInMessage = t('aiSignedOut')
    try {
      const settings = await api.getSettings()
      if (controller.signal.aborted) return
      if (settings.provider === 'genspark' && (await refreshStatus()) === false) {
        if (!controller.signal.aborted) fail(signInMessage, true)
        return
      }
      if (controller.signal.aborted) return
      const sees = endpointSupportsVision(settings)
      // answered without its picture, the message would read as if it had been looked at
      if (request.pictures && !sees) {
        fail(AI_PICTURE_LABELS[lang].noVision)
        return
      }
      const transport = createIpcTransport({
        onStream: api.onStream,
        start: api.stream,
        cancel: (requestId) => void api.cancel(requestId).catch(() => {}),
        getSettings: () => settings,
        unknownErrorText: () => t('aiRequestFailed'),
        timeoutErrorText: () => t('aiTimeout'),
        creditsErrorText: () => t('aiCredits'),
      })
      const picture = request.pictured && sees ? await boardPicture(request.pictured) : undefined
      if (controller.signal.aborted) return
      // a skill removed since the message was written is left out
      const bodies = await Promise.all(
        (request.skills ?? []).map((name) =>
          api.skillText(name).then(
            (body) => [{ name, body }],
            () => [],
          ),
        ),
      )
      if (controller.signal.aborted) return
      const user = withAttachedSkills(request.user, bodies.flat())
      const ask = (images?: AgentImage[]) =>
        streamText({
          transport,
          system: generatePicture
            ? `${BOARD_SYSTEM_PROMPT} ${PICTURE_PROMPT}`
            : BOARD_SYSTEM_PROMPT,
          user,
          ...(images ? { images } : {}),
          signal: controller.signal,
          maxChars: 22000,
          extract: (text) => ({ text }),
          onProgress: (text) => {
            setReceiving(true)
            if (drawingBegun(text)) setDrawing(true)
          },
        })
      const attachments = sees
        ? [...(request.earlier ?? []), ...(request.pictures ?? [])].map(({ image }) => image)
        : []
      const images = [...(picture ? [picture] : []), ...attachments]
      let result = await ask(images.length ? images : undefined)
      // an endpoint that takes no images after all is asked again with the list alone
      if (
        images.length &&
        result.status !== 'complete' &&
        result.error &&
        isUnsupportedImageInputError(result.error) &&
        !controller.signal.aborted
      ) {
        if (request.pictures) {
          fail(AI_PICTURE_LABELS[lang].noVision)
          return
        }
        result = await ask()
      }
      if (controller.signal.aborted) return
      if (result.status !== 'complete') {
        const stillSignedIn = settings.provider === 'genspark' ? await refreshStatus() : undefined
        if (controller.signal.aborted) return
        if (stillSignedIn === false) fail(signInMessage, true)
        else fail(result.error ?? t('aiIncomplete'))
        return
      }
      const reply = parseBoardReply(result.text)
      if (reply.picture && generatePicture) {
        // generation cannot be cancelled: Stop leaves it behind instead of waiting it out
        const stopped = new Promise<undefined>((resolve) =>
          controller.signal.addEventListener('abort', () => resolve(undefined), { once: true }),
        )
        const made = await Promise.race([
          generatePicture(reply.picture.prompt, reply.picture.aspect),
          stopped,
        ])
        if (!made || controller.signal.aborted) return
        if (!made.dataUrl) {
          fail(made.error || t('aiRequestFailed'))
          return
        }
        reply.image = await fitPicture(made.dataUrl)
        if (controller.signal.aborted) return
      }
      const last = request.again ? past.current.at(-1) : undefined
      let outcome: ReturnType<typeof onInsert> = false
      // what was asked for goes straight onto the board; an answer in text stays in the chat
      if (changesBoard(reply)) {
        if (spoken === undefined) await onto.current.whenFree(controller.signal)
        if (controller.signal.aborted) return
        const made = last?.made
        const cleared = made && onto.current.onUndo(made)
        outcome = onto.current.onInsert(reply, request.ids, request.page)
        if (cleared && !(outcome && outcome.applied)) onto.current.onRedo(made)
      }
      const message: Message = {
        prompt,
        reply,
        request,
        ...(outcome ? { made: outcome.made, rejected: outcome.rejected } : {}),
      }
      // a reply still on the board keeps its place in the chat
      const stands = last?.made && onto.current.replyState(last.made)
      const replaces = last && stands !== 'latest' && stands !== 'kept'
      setHistory((all) => [...(replaces ? all.slice(0, -1) : all), message])
    } catch {
      if (!controller.signal.aborted) fail(t('aiUnreadable'))
    } finally {
      if (run.current === controller) {
        run.current = null
        setBusy(false)
        setPendingPrompt('')
        setPendingPictures(undefined)
        setPendingSkills(undefined)
        setReceiving(false)
        if (controller.signal.aborted && written) {
          setDraft((current) => current || prompt)
          pictures.putBack(sent)
          setSkills((current) => (current.length ? current : sentSkills))
        }
      }
    }
  }

  // a reply lands on the board as it is by then, not as it was when asked for
  const onto = useRef({ onInsert, whenFree, replyState, onUndo, onRedo })
  onto.current = { onInsert, whenFree, replyState, onUndo, onRedo }
  const past = useRef(history)
  past.current = history
  const sendSpoken = useRef(send)
  sendSpoken.current = send
  useEffect(() => {
    if (asked) void sendSpoken.current(undefined, asked.text)
  }, [asked])

  function copyAnswer(text: string, index: number) {
    void navigator.clipboard.writeText(text)
    setCopied(index)
    window.setTimeout(() => setCopied((now) => (now === index ? undefined : now)), 1200)
  }

  function putBack(item: Message, index: number) {
    if (item.made && onRedo(item.made)) return
    const outcome = onInsert(item.reply, item.request.ids, item.request.page)
    if (!outcome) return
    setHistory((all) =>
      all.map((message, i) =>
        i === index ? { ...message, made: outcome.made, rejected: outcome.rejected } : message,
      ),
    )
  }

  function toggleSkill(name: string) {
    setSkills((now) => (now.includes(name) ? now.filter((one) => one !== name) : [...now, name]))
  }

  function startDraft(text: string) {
    setDraft(text)
    input.current?.focus()
  }

  function resetChat() {
    const active = run.current
    run.current = null
    active?.abort()
    setBusy(false)
    setPendingPrompt('')
    setPendingPictures(undefined)
    setPendingSkills(undefined)
    setSkills([])
    setReceiving(false)
    setHistory([])
    setFailed(undefined)
    setError('')
    setDraft('')
    pictures.take()
    input.current?.focus()
  }

  return (
    <GensparkPanel
      className="whiteboard-ai"
      data-side={side}
      hidden={!open}
      title="Genspark"
      aria-label="Genspark"
      actions={
        <>
          {(history.length > 0 || failed) && (
            <button
              className="ai-header-btn"
              type="button"
              title={t('aiNewChat')}
              aria-label={t('aiNewChat')}
              onClick={resetChat}
            >
              <IconNewChat size={15} />
            </button>
          )}
          <button
            className="ai-header-btn ai-panel-collapse"
            type="button"
            onClick={onClose}
            aria-label={t('aiClosePanel')}
            title={t('aiClosePanel')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </>
      }
    >
      <GensparkChat ref={scroll}>
        {history.length === 0 && !busy && !failed && (
          <GensparkEmptyState
            title={t('aiEmptyTitle')}
            body={
              <>
                {t('aiEmptyHintTopic')} {t('aiEmptyHintHelp')}
              </>
            }
            prompts={[
              {
                label: t('aiPromptBrainstorm'),
                onSelect: () => startDraft(t('aiPromptBrainstormDraft')),
              },
              {
                label: t('aiPromptFlowchart'),
                onSelect: () => startDraft(t('aiPromptFlowchartDraft')),
              },
              {
                label: t('aiPromptTree'),
                onSelect: () => startDraft(t('aiPromptTreeDraft')),
              },
              // the rest work on what is on the page
              ...(board.shapes.length
                ? [
                    {
                      label: t('aiPromptSummarize'),
                      onSelect: () => startDraft(t('aiPromptSummarizeDraft')),
                    },
                    {
                      label: t('aiPromptGroup'),
                      onSelect: () => startDraft(t('aiPromptGroupDraft')),
                    },
                    {
                      label: t('aiPromptActions'),
                      onSelect: () => startDraft(t('aiPromptActionsDraft')),
                    },
                  ]
                : []),
            ]}
          />
        )}
        {(busy && replacing ? history.slice(0, -1) : history).map((item, index) => (
          <Fragment key={index}>
            <div className="ai-msg ai-msg-user" dir="auto">
              <SentPictures pictures={item.request.pictures} />
              {item.request.skills && <AiSkillChips lang={lang} names={item.request.skills} />}
              {item.prompt}
            </div>
            <div className="ai-msg ai-msg-assistant">
              {item.reply.answer && <div dir="auto">{item.reply.answer}</div>}
              {item.reply.image && (
                <img className="whiteboard-ai-picture" src={item.reply.image.src} alt="" />
              )}
              {item.reply.groups.map((group, groupIndex) => (
                <div className="whiteboard-ai-group" key={groupIndex} dir="auto">
                  <strong>{group.title}</strong>
                  <ul>
                    {group.notes.map((note, noteIndex) => (
                      <li key={noteIndex}>{note}</li>
                    ))}
                  </ul>
                </div>
              ))}
              {summarizeOps(item.reply.ops ?? []).length > 0 && (
                <div className="whiteboard-ai-ops" dir="auto">
                  {summarizeOps(item.reply.ops ?? [])
                    .map(({ op, count }) => t(OP_LABEL[op], { n: count }))
                    .join(' · ')}
                </div>
              )}
              {item.rejected && item.rejected.length > 0 && (
                <div className="whiteboard-ai-rejected" role="status" dir="auto">
                  {t('aiOpsRejected', { n: item.rejected.length })}
                  <ul>
                    {[...new Set(item.rejected.map((entry) => entry.reason))].map((reason) => (
                      <li key={reason}>{t(WHY[reason])}</li>
                    ))}
                  </ul>
                </div>
              )}
              {!changesBoard(item.reply) && (
                <div className="whiteboard-ai-ops">{t('aiTextOnly')}</div>
              )}
              <div className="ai-msg-toolbar">
                {item.reply.answer && (
                  <button
                    className="ai-msg-tool-btn"
                    type="button"
                    onClick={() => copyAnswer(item.reply.answer, index)}
                    title={t('aiCopyReply')}
                    aria-label={t('aiCopyReply')}
                  >
                    {copied === index ? (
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
                {index === history.length - 1 && !busy && !failed && (
                  <button
                    className="ai-msg-tool-btn"
                    type="button"
                    onClick={() => void send({ ...item.request, again: true })}
                    title={t('aiRegenerate')}
                    aria-label={t('aiRegenerate')}
                  >
                    <GensparkRetryIcon />
                  </button>
                )}
                {!item.made ? (
                  <>
                    <span className="ai-rollback-sep" aria-hidden />
                    <button
                      className="ai-rollback-btn"
                      type="button"
                      onClick={() => putBack(item, index)}
                    >
                      <Icon name="insert" size={FL_STACK} />
                      <span className="ai-rollback-label">
                        {t(item.reply.ops?.length ? 'aiApply' : 'aiInsert')}
                      </span>
                    </button>
                  </>
                ) : (
                  ['latest', 'undone'].includes(replyState(item.made)) && (
                    <>
                      <span className="ai-rollback-sep" aria-hidden />
                      {replyState(item.made) === 'undone' ? (
                        <AiRollbackButton
                          reapply
                          label={t('aiRollbackUndo')}
                          disabled={busy}
                          onClick={() => putBack(item, index)}
                        />
                      ) : (
                        <AiRollbackButton
                          label={t('aiRollback')}
                          disabled={busy}
                          onClick={() => item.made && onUndo(item.made)}
                        />
                      )}
                    </>
                  )
                )}
              </div>
            </div>
          </Fragment>
        ))}
        {busy && (
          <>
            <div className="ai-msg ai-msg-user" dir="auto">
              <SentPictures pictures={pendingPictures} />
              {pendingSkills && <AiSkillChips lang={lang} names={pendingSkills} />}
              {pendingPrompt}
            </div>
            <div className="ai-msg ai-msg-assistant" role="status">
              <AiTypingIndicator
                label={t(drawing ? 'aiDrawing' : receiving ? 'aiGenerating' : 'aiConnecting')}
              />
            </div>
          </>
        )}
        {failed && (
          <>
            <div className="ai-msg ai-msg-user" dir="auto">
              <SentPictures pictures={failed.pictures} />
              {failed.skills && <AiSkillChips lang={lang} names={failed.skills} />}
              {failed.prompt}
            </div>
            <div className="ai-msg ai-msg-assistant">
              <div className="ai-msg-error" role="alert">
                {failed.error}
              </div>
              {failed.needsLogin && (
                <GensparkLoginButton disabled={waitingForLogin} onClick={() => void login()}>
                  {waitingForLogin ? t('aiWaitingSignIn') : t('aiSignIn')}
                </GensparkLoginButton>
              )}
              <div className="ai-msg-toolbar">
                <button
                  className="ai-msg-tool-btn"
                  type="button"
                  onClick={() => void send(failed)}
                  title={t('aiRetry')}
                  aria-label={t('aiRetry')}
                >
                  <GensparkRetryIcon />
                </button>
              </div>
            </div>
          </>
        )}
        {error && (
          <div className="ai-msg ai-msg-assistant ai-msg-error" role="alert">
            {error}
          </div>
        )}
      </GensparkChat>
      <div className="ai-composer">
        <AttachedPicturesNotice state={pictures} />
        <input
          ref={pickPictures}
          type="file"
          accept="image/*"
          multiple
          hidden
          onChange={(event) => {
            pictures.paste(Array.from(event.target.files ?? []))
            event.target.value = ''
          }}
        />
        <GensparkComposer
          queueStrip={<AttachedPictures state={pictures} lang={lang} />}
          header={<AiSkillChips lang={lang} names={skills} onRemove={toggleSkill} />}
          onPasteFiles={pictures.paste}
          waiting={pictures.reading > 0}
          value={draft}
          busy={busy}
          textareaRef={input}
          placeholder={t('aiPlaceholder')}
          ariaLabel={t('aiAsk')}
          hintIdle={t('aiHintIdle')}
          hintBusy={t('aiGenerating')}
          sendLabel={t('aiSend')}
          stopLabel={t('aiStop')}
          onChange={(text) => setDraft(text.slice(0, 2000))}
          onSend={() => void send()}
          onStop={() => run.current?.abort()}
          footerStart={
            <>
              <AiSkillsMenu
                lang={lang}
                listSkills={api.skillsList}
                selected={skills}
                onToggle={toggleSkill}
                onAddFile={() => pickPictures.current?.click()}
                onManage={() => void api.openSkillsSettings().catch(() => {})}
              />
              <AiModelPicker bridge={modelBridge} lang={lang} />
            </>
          }
        />
      </div>
    </GensparkPanel>
  )
}
