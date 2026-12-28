import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { createIpcTransport, streamText } from '@genoffice/agent-core'
import type { Lang } from '@genoffice/i18n'
import {
  AiModelPicker,
  AiTypingIndicator,
  GensparkChat,
  GensparkComposer,
  GensparkEmptyState,
  GensparkLoginButton,
  GensparkPanel,
  GensparkRetryIcon,
  IconSidebarCollapse,
  IconNewChat,
  useAiPanelPrefs,
} from '@genoffice/ui'
import type { WhiteboardAiApi, WhiteboardApi } from '../../shared/api'
import { fitPicture } from './fit-picture'
import { FL_STACK, Icon } from '../icons'
import { summarizeOps, type OpName, type RejectedOp, type RejectReason } from '../../ops'
import {
  BOARD_SYSTEM_PROMPT,
  PICTURE_PROMPT,
  buildBoardRequest,
  parseBoardReply,
  type BoardReply,
  type Titled,
} from './board-assistant'
import type { StringKey } from '../i18n/locale'
import { translateFor } from '../i18n/locale'

interface Request {
  prompt: string
  user: string
  // the object each short id in `user` stands for
  ids: ReadonlyMap<string, string>
  page: string
}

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
  ids: ReadonlyMap<string, string>
  page: string
  inserted?: boolean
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
}: {
  api: WhiteboardAiApi
  lang: Lang
  open: boolean
  hasModelSettings: boolean
  board: Titled
  /** the page `board` is: a reply goes onto the page it was asked on */
  page: string
  selection: ReadonlySet<string>
  /** a request spoken to voice control: sent as it arrives, and its reply goes onto the board */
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
  ): false | { applied: boolean; rejected: RejectedOp[] }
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
  const [history, setHistory] = useState<Message[]>([])
  const [scope, setScope] = useState<'auto' | 'board' | 'none'>('auto')
  const [waitingForLogin, setWaitingForLogin] = useState(false)
  const [busy, setBusy] = useState(false)
  const [receiving, setReceiving] = useState(false)
  const [pendingPrompt, setPendingPrompt] = useState('')
  const [error, setError] = useState('')
  const [failed, setFailed] = useState<FailedRequest>()
  const run = useRef<AbortController | null>(null)
  const input = useRef<HTMLTextAreaElement | null>(null)
  const scroll = useRef<HTMLDivElement | null>(null)
  const selectionScope = selection.size > 0
  const sendScope = scope === 'auto' ? (selectionScope ? 'selection' : 'board') : scope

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
    const request = retry ?? {
      prompt,
      page,
      ...buildBoardRequest(board, selection, sendScope, prompt, history, view()),
    }
    const controller = new AbortController()
    run.current = controller
    if (!retry && spoken === undefined) setDraft('')
    setBusy(true)
    setPendingPrompt(prompt)
    setFailed(undefined)
    setError('')
    setReceiving(false)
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
      const transport = createIpcTransport({
        onStream: api.onStream,
        start: api.stream,
        cancel: (requestId) => void api.cancel(requestId).catch(() => {}),
        getSettings: () => settings,
        unknownErrorText: () => t('aiRequestFailed'),
        timeoutErrorText: () => t('aiTimeout'),
        creditsErrorText: () => t('aiCredits'),
      })
      const result = await streamText({
        transport,
        system: generatePicture ? `${BOARD_SYSTEM_PROMPT} ${PICTURE_PROMPT}` : BOARD_SYSTEM_PROMPT,
        user: request.user,
        signal: controller.signal,
        maxChars: 22000,
        extract: (text) => ({ text }),
        onProgress: () => setReceiving(true),
      })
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
      // nobody is at the panel to press Apply for a spoken request
      const outcome = spoken !== undefined && insert.current(reply, request.ids, request.page)
      setHistory((last) => [
        ...last,
        {
          prompt,
          reply,
          ids: request.ids,
          page: request.page,
          ...(outcome ? { inserted: outcome.applied, rejected: outcome.rejected } : {}),
        },
      ])
    } catch {
      if (!controller.signal.aborted) fail(t('aiUnreadable'))
    } finally {
      if (run.current === controller) {
        run.current = null
        setBusy(false)
        setPendingPrompt('')
        setReceiving(false)
        if (controller.signal.aborted && !retry && spoken === undefined) {
          setDraft((current) => current || prompt)
        }
      }
    }
  }

  const insert = useRef(onInsert)
  insert.current = onInsert
  const sendSpoken = useRef(send)
  sendSpoken.current = send
  useEffect(() => {
    if (asked) void sendSpoken.current(undefined, asked.text)
  }, [asked])

  function startDraft(text: string, useBoard = false) {
    if (useBoard) setScope('auto')
    setDraft(text)
    input.current?.focus()
  }

  function resetChat() {
    const active = run.current
    run.current = null
    active?.abort()
    setBusy(false)
    setPendingPrompt('')
    setReceiving(false)
    setHistory([])
    setFailed(undefined)
    setError('')
    setDraft('')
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
              {
                label: t('aiPromptSummarize'),
                onSelect: () => startDraft(t('aiPromptSummarizeDraft'), true),
              },
              {
                label: t('aiPromptGroup'),
                onSelect: () => startDraft(t('aiPromptGroupDraft'), true),
              },
              {
                label: t('aiPromptActions'),
                onSelect: () => startDraft(t('aiPromptActionsDraft'), true),
              },
            ]}
          />
        )}
        {history.map((item, index) => (
          <Fragment key={index}>
            <div className="ai-msg ai-msg-user" dir="auto">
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
              <button
                className="whiteboard-ai-insert"
                type="button"
                disabled={item.inserted}
                onClick={() => {
                  const outcome = onInsert(item.reply, item.ids, item.page)
                  if (outcome)
                    setHistory((last) =>
                      last.map((message, i) =>
                        i === index
                          ? { ...message, inserted: outcome.applied, rejected: outcome.rejected }
                          : message,
                      ),
                    )
                }}
              >
                <Icon name={item.inserted ? 'inserted' : 'insert'} size={FL_STACK} />
                {item.reply.ops?.length
                  ? t(item.inserted ? 'aiApplied' : 'aiApply')
                  : t(item.inserted ? 'aiInserted' : 'aiInsert')}
              </button>
            </div>
          </Fragment>
        ))}
        {busy && (
          <>
            <div className="ai-msg ai-msg-user" dir="auto">
              {pendingPrompt}
            </div>
            <div className="ai-msg ai-msg-assistant" role="status">
              <AiTypingIndicator label={receiving ? t('aiGenerating') : t('aiConnecting')} />
            </div>
          </>
        )}
        {failed && (
          <>
            <div className="ai-msg ai-msg-user" dir="auto">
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
        <GensparkComposer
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
              <AiModelPicker bridge={modelBridge} lang={lang} />
              {/* the scope menu wears the model pill's look: same caret glyph, in the same place */}
              <span className="whiteboard-ai-context-pill">
                <select
                  className="whiteboard-ai-context"
                  aria-label={t('aiScopeLabel')}
                  value={scope === 'auto' && !selectionScope ? 'board' : scope}
                  disabled={busy}
                  onChange={(event) => setScope(event.target.value as typeof scope)}
                >
                  {selectionScope && (
                    <option value="auto">{t('aiScopeSelection', { n: selection.size })}</option>
                  )}
                  <option value="board">{t('aiScopeBoard')}</option>
                  <option value="none">{t('aiScopeNone')}</option>
                </select>
                <svg
                  className="whiteboard-ai-context-caret"
                  width="12"
                  height="12"
                  viewBox="0 0 12 12"
                  aria-hidden
                >
                  <path
                    d="M3 4.5 6 7.5l3-3"
                    fill="none"
                    stroke="currentColor"
                    strokeWidth="1.5"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              </span>
            </>
          }
        />
      </div>
    </GensparkPanel>
  )
}
