import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { createIpcTransport, streamText } from '@genoffice/agent-core'
import { normalizeLang } from '@genoffice/i18n'
import {
  AiModelPicker,
  AiPanelSideButton,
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
import type { DrawAiApi } from '../../shared/api'
import type { DrawDoc, DrawEditor } from '../../shared/doc'
import {
  DRAWIO_SYSTEM_PROMPT,
  EXCALIDRAW_SYSTEM_PROMPT,
  buildDrawPrompt,
  parseDrawReply,
  streamNarrative,
  tryParseDrawReply,
  type DrawAiReply,
} from './draw-assistant'
import type { StreamCounts } from './stream-insert'

const NO_COUNTS: StreamCounts = { shapes: 0, edges: 0, skipped: 0 }

interface Request {
  prompt: string
  user: string
}

interface FailedRequest extends Request {
  error: string
  needsLogin: boolean
}

interface Message {
  prompt: string
  reply: DrawAiReply
  inserted?: boolean
  partial?: boolean
  counts?: StreamCounts
}

export function AiPanel({
  api,
  language,
  open,
  hasModelSettings,
  editor,
  getDoc,
  onClose,
  onInsert,
  onStreamStart,
  onStreamText,
  onStreamEnd,
}: {
  api: DrawAiApi
  language: string
  open: boolean
  hasModelSettings: boolean
  editor: DrawEditor
  getDoc(): DrawDoc
  onClose(): void
  onInsert(reply: DrawAiReply): boolean
  onStreamStart(): void
  onStreamText(text: string): StreamCounts
  onStreamEnd(): Promise<StreamCounts>
}) {
  const lang = normalizeLang(language)
  const t = (en: string, zh: string) => (lang.startsWith('zh') ? zh : en)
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
  const [includeCanvas, setIncludeCanvas] = useState(true)
  const [waitingForLogin, setWaitingForLogin] = useState(false)
  const [busy, setBusy] = useState(false)
  const [receiving, setReceiving] = useState(false)
  const [pendingPrompt, setPendingPrompt] = useState('')
  const [error, setError] = useState('')
  const [failed, setFailed] = useState<FailedRequest>()
  const [liveText, setLiveText] = useState('')
  const [liveCounts, setLiveCounts] = useState<StreamCounts>(NO_COUNTS)
  const run = useRef<AbortController | null>(null)
  const input = useRef<HTMLTextAreaElement | null>(null)
  const scroll = useRef<HTMLDivElement | null>(null)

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
  }, [open, receiving, history, pendingPrompt, failed, liveText, liveCounts])

  async function login() {
    setError('')
    setWaitingForLogin(true)
    try {
      await api.gskLogin()
    } catch {
      setWaitingForLogin(false)
      setError(t('Could not open Genspark sign-in.', '无法打开 Genspark 登录。'))
    }
  }

  async function send(retry?: Request) {
    const prompt = retry?.prompt ?? draft.trim().slice(0, 2000)
    if (!prompt || run.current) return
    const request = retry ?? {
      prompt,
      user: buildDrawPrompt(getDoc(), editor, prompt, history, includeCanvas),
    }
    const controller = new AbortController()
    run.current = controller
    if (!retry) setDraft('')
    setBusy(true)
    setPendingPrompt(prompt)
    setFailed(undefined)
    setError('')
    setReceiving(false)
    setLiveText('')
    setLiveCounts(NO_COUNTS)
    let latest = ''
    let lastAt = 0
    let progressTimer = 0
    let streamStarted = false
    let streamEnded = false
    const publish = () => {
      progressTimer = 0
      lastAt = Date.now()
      setLiveText(latest)
      try {
        setLiveCounts(onStreamText(latest))
      } catch {
        // A malformed delta must not stop the stream.
      }
    }
    const publishNow = () => {
      if (progressTimer) window.clearTimeout(progressTimer)
      publish()
    }
    const progress = (text: string) => {
      latest = text
      if (!progressTimer && Date.now() - lastAt > 120) publish()
      else if (!progressTimer) progressTimer = window.setTimeout(publish, 120)
    }
    const fail = (message: string, needsLogin = false) =>
      setFailed({ ...request, error: message, needsLogin })
    const signInMessage = t(
      'You are signed out of Genspark. Sign in below, then retry.',
      '未登录 Genspark。请点击下方「登录 Genspark」，完成登录后重试。',
    )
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
        unknownErrorText: () =>
          t('Genspark could not complete the request.', 'Genspark 未能完成请求。'),
        timeoutErrorText: () => t('Genspark did not respond in time.', 'Genspark 响应超时。'),
        creditsErrorText: () => t('Your Genspark credits are exhausted.', 'Genspark 积分已用完。'),
      })
      onStreamStart()
      streamStarted = true
      const result = await streamText({
        transport,
        system: editor === 'drawio' ? DRAWIO_SYSTEM_PROMPT : EXCALIDRAW_SYSTEM_PROMPT,
        user: request.user,
        signal: controller.signal,
        maxChars: 32000,
        extract: (text) => ({ text }),
        onProgress: progress,
        onActivity: () => setReceiving(true),
      })
      publishNow()
      const counts = await onStreamEnd()
      streamEnded = true
      setLiveCounts(counts)
      if (result.status === 'complete') {
        const reply = parseDrawReply(result.text, editor)
        const streamed = counts.shapes + counts.edges > 0
        const inserted = streamed ? true : onInsert(reply)
        setHistory((last) => [...last, { prompt, reply, inserted, counts }])
        return
      }
      if (result.status === 'partial') {
        if (controller.signal.aborted) {
          const parsed = tryParseDrawReply(result.text, editor)
          const answer = streamNarrative(result.text, editor)
          const reply: DrawAiReply =
            parsed ??
            (editor === 'drawio'
              ? { kind: 'drawio', xml: '', answer }
              : { kind: 'excalidraw', elements: [], answer })
          setHistory((last) => [
            ...last,
            {
              prompt,
              reply,
              inserted: counts.shapes + counts.edges > 0,
              partial: true,
              counts,
            },
          ])
          return
        }
        const stillSignedIn = settings.provider === 'genspark' ? await refreshStatus() : undefined
        if (stillSignedIn === false) fail(signInMessage, true)
        else
          fail(
            result.error ??
              t(
                'Genspark returned an incomplete reply. Try a smaller request.',
                'Genspark 返回不完整，请试试范围更小的请求。',
              ),
          )
        return
      }
      fail(
        result.error ??
          t(
            'Genspark returned an empty reply. Try a smaller request.',
            'Genspark 没有返回内容，请重试。',
          ),
      )
    } catch {
      if (!controller.signal.aborted)
        fail(t('Could not read the Genspark reply. Try again.', '无法读取 Genspark 回复，请重试。'))
    } finally {
      if (progressTimer) window.clearTimeout(progressTimer)
      if (streamStarted && !streamEnded) void onStreamEnd().catch(() => {})
      if (run.current === controller) {
        run.current = null
        setBusy(false)
        setPendingPrompt('')
        setReceiving(false)
        setLiveText('')
        setLiveCounts(NO_COUNTS)
      }
    }
  }

  function startDraft(text: string) {
    setDraft(text)
    input.current?.focus()
  }

  function resetChat() {
    run.current?.abort()
    setHistory([])
    setFailed(undefined)
    setError('')
    setDraft('')
    input.current?.focus()
  }

  return (
    <GensparkPanel
      className="draw-ai"
      data-side={side}
      hidden={!open}
      title="Genspark"
      aria-label="Genspark AI"
      actions={
        <>
          <AiPanelSideButton lang={lang} onMove={api.setPanelSide} />
          {(history.length > 0 || failed) && (
            <button
              className="ai-header-btn"
              type="button"
              title={t('New chat', '新建对话')}
              aria-label={t('New chat', '新建对话')}
              onClick={resetChat}
            >
              <IconNewChat size={16} />
            </button>
          )}
          <button
            className="ai-header-btn ai-panel-collapse"
            type="button"
            onClick={onClose}
            aria-label={t('Close AI panel', '关闭 AI 面板')}
            title={t('Close AI panel', '关闭 AI 面板')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </>
      }
    >
      <GensparkChat ref={scroll}>
        {history.length === 0 && !busy && !failed && (
          <GensparkEmptyState
            title={t('Draw with AI', '用 AI 画图')}
            body={
              <>
                {t('Describe the diagram you need.', '描述你需要的图，AI 会在当前编辑器中绘制。')}
                <br />
                {t(
                  'Works in both draw.io and Excalidraw modes.',
                  'draw.io 与 Excalidraw 两种模式都可用。',
                )}
              </>
            }
            prompts={[
              {
                label: t('Flowchart', '流程图'),
                onSelect: () =>
                  startDraft(t('Create a flowchart for ', '帮我画一个流程图，主题是：')),
              },
              {
                label: t('Mind map', '思维导图'),
                onSelect: () =>
                  startDraft(t('Create a mind map about ', '帮我画一个思维导图，主题是：')),
              },
              {
                label: t('System architecture', '系统架构图'),
                onSelect: () =>
                  startDraft(
                    t('Create a system architecture diagram for ', '帮我画一个系统架构图：'),
                  ),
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
              {item.counts && (item.counts.shapes > 0 || item.counts.edges > 0) && (
                <div className="ai-stream-counts">
                  {t(
                    `${item.counts.shapes} shapes · ${item.counts.edges} connections`,
                    `${item.counts.shapes} 个图形 · ${item.counts.edges} 条连线`,
                  )}
                  {item.counts.skipped > 0 &&
                    t(
                      ` · ${item.counts.skipped} unconnected edges skipped`,
                      ` · ${item.counts.skipped} 条未连上的线已跳过`,
                    )}
                </div>
              )}
              {item.partial ? (
                <div className="ai-stream-stopped">
                  {item.inserted
                    ? t(
                        'Stopped. The generated shapes stay on the canvas.',
                        '已停止，已绘制的图形保留在画布上。',
                      )
                    : t('Stopped.', '已停止。')}
                </div>
              ) : (
                <button
                  className="draw-ai-insert"
                  type="button"
                  disabled={item.inserted}
                  onClick={() => {
                    if (onInsert(item.reply))
                      setHistory((last) =>
                        last.map((message, i) =>
                          i === index ? { ...message, inserted: true } : message,
                        ),
                      )
                  }}
                >
                  {item.inserted ? t('Inserted', '已插入') : t('Insert into canvas', '插入画布')}
                </button>
              )}
            </div>
          </Fragment>
        ))}
        {busy && (
          <>
            <div className="ai-msg ai-msg-user" dir="auto">
              {pendingPrompt}
            </div>
            <div className="ai-msg ai-msg-assistant" role="status">
              {streamNarrative(liveText, editor) ? (
                <div dir="auto">{streamNarrative(liveText, editor)}</div>
              ) : !(liveCounts.shapes || liveCounts.edges) ? (
                <AiTypingIndicator
                  label={
                    receiving
                      ? t('Receiving the reply', '正在接收回复')
                      : t('Waiting for the first reply', '等待首段回复')
                  }
                />
              ) : null}
              {(liveCounts.shapes > 0 || liveCounts.edges > 0) && (
                <div className="ai-stream-counts">
                  {t(
                    `Drawing ${liveCounts.shapes} shapes · ${liveCounts.edges} connections`,
                    `正在绘制 ${liveCounts.shapes} 个图形 · ${liveCounts.edges} 条连线`,
                  )}
                </div>
              )}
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
                  {waitingForLogin
                    ? t('Waiting for sign-in…', '等待登录…')
                    : t('Sign in to Genspark', '登录 Genspark')}
                </GensparkLoginButton>
              )}
              <div className="ai-msg-toolbar">
                <button
                  className="ai-msg-tool-btn"
                  type="button"
                  onClick={() => void send(failed)}
                  title={t('Retry', '重试')}
                  aria-label={t('Retry', '重试')}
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
          placeholder={t(
            'Describe the diagram to create or ask a question',
            '描述要绘制的图形，或直接提问',
          )}
          ariaLabel={t('Ask Genspark', '问问 Genspark')}
          hintIdle={t('Enter to send', '回车发送')}
          hintBusy={t('Generating', '生成中')}
          sendLabel={t('Send', '发送')}
          stopLabel={t('Stop', '停止')}
          onChange={(text) => setDraft(text.slice(0, 2000))}
          onSend={() => void send()}
          onStop={() => run.current?.abort()}
          footerStart={
            <>
              <AiModelPicker bridge={modelBridge} lang={lang} />
              <select
                className="draw-ai-context"
                aria-label={t('Canvas context', '画布上下文')}
                value={includeCanvas ? 'canvas' : 'none'}
                disabled={busy}
                onChange={(event) => setIncludeCanvas(event.target.value === 'canvas')}
              >
                <option value="canvas">{t('Include canvas content', '发送画布内容')}</option>
                <option value="none">{t('No canvas content', '不发送画布内容')}</option>
              </select>
            </>
          }
        />
      </div>
    </GensparkPanel>
  )
}
