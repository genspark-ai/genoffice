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
import type { WhiteboardAiApi } from '../../shared/api'
import type { Board } from '../../shared/board'
import { Icon } from '../icons'
import {
  BOARD_SYSTEM_PROMPT,
  buildBoardPrompt,
  parseBoardReply,
  type BoardReply,
} from './board-assistant'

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
  reply: BoardReply
  inserted?: boolean
}

export function AiPanel({
  api,
  language,
  open,
  hasModelSettings,
  board,
  selection,
  onClose,
  onInsert,
}: {
  api: WhiteboardAiApi
  language: string
  open: boolean
  hasModelSettings: boolean
  board: Board
  selection: ReadonlySet<string>
  onClose(): void
  onInsert(reply: BoardReply): boolean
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
  const sendScope = scope === 'auto' ? (selectionScope ? 'selection' : 'none') : scope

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
      setError(t('Could not open Genspark sign-in.', '无法打开 Genspark 登录。'))
    }
  }

  async function send(retry?: Request) {
    const prompt = retry?.prompt ?? draft.trim().slice(0, 2000)
    if (!prompt || run.current) return
    const request = retry ?? {
      prompt,
      user: buildBoardPrompt(board, selection, sendScope, prompt, history),
    }
    const controller = new AbortController()
    run.current = controller
    if (!retry) setDraft('')
    setBusy(true)
    setPendingPrompt(prompt)
    setFailed(undefined)
    setError('')
    setReceiving(false)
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
      const result = await streamText({
        transport,
        system: BOARD_SYSTEM_PROMPT,
        user: request.user,
        signal: controller.signal,
        maxChars: 22000,
        extract: (text) => ({ text }),
        onActivity: () => setReceiving(true),
      })
      if (controller.signal.aborted) return
      if (result.status !== 'complete') {
        const stillSignedIn = settings.provider === 'genspark' ? await refreshStatus() : undefined
        if (controller.signal.aborted) return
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
      const reply = parseBoardReply(result.text)
      setHistory((last) => [...last, { prompt, reply }])
    } catch {
      if (!controller.signal.aborted)
        fail(t('Could not read the Genspark reply. Try again.', '无法读取 Genspark 回复，请重试。'))
    } finally {
      if (run.current === controller) {
        run.current = null
        setBusy(false)
        setPendingPrompt('')
        setReceiving(false)
        if (controller.signal.aborted && !retry) setDraft((current) => current || prompt)
      }
    }
  }

  function startDraft(text: string, useBoard = false) {
    if (useBoard) setScope(selectionScope ? 'auto' : 'board')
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
      className="whiteboard-ai"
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
            title={t('Explore ideas with AI', '用 AI 梳理白板思路')}
            body={
              <>
                {t(
                  'Describe a topic, or select sticky notes.',
                  '描述一个主题，或选中需要整理的便签。',
                )}
                <br />
                {t(
                  'Genspark can help you brainstorm and organize.',
                  'Genspark 可以帮你发散想法和整理白板。',
                )}
              </>
            }
            prompts={[
              {
                label: t('Brainstorm ideas', '头脑风暴'),
                onSelect: () => startDraft(t('Brainstorm ideas for ', '帮我为以下主题发散创意：')),
              },
              {
                label: t('Summarize the board', '总结白板内容'),
                onSelect: () =>
                  startDraft(
                    t(
                      'Summarize the board content and suggest next steps.',
                      '总结白板内容，并给出下一步建议。',
                    ),
                    true,
                  ),
              },
              {
                label: t('Group sticky notes by theme', '按主题归类便签'),
                onSelect: () =>
                  startDraft(
                    t(
                      'Group the sticky notes into themes. Keep the original ideas.',
                      '把便签按主题归类，保留原始想法。',
                    ),
                    true,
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
              <button
                className="whiteboard-ai-insert"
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
                <Icon name={item.inserted ? 'board' : 'add'} />
                {item.inserted ? t('Inserted', '已插入') : t('Insert into board', '插入白板')}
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
              <AiTypingIndicator
                label={receiving ? t('Generating', '生成中') : t('Connecting', '连接中')}
              />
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
            'Describe what to create or ask a question',
            '描述白板创作要求，或直接提问',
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
                className="whiteboard-ai-context"
                aria-label={t('Send text from', '发送文字范围')}
                value={scope}
                disabled={busy}
                onChange={(event) => setScope(event.target.value as typeof scope)}
              >
                <option value="auto">
                  {selectionScope
                    ? t(`Selection (${selection.size})`, `当前选区（${selection.size}）`)
                    : t('No selection', '未选择对象')}
                </option>
                <option value="board">{t('Entire board', '整个白板')}</option>
                <option value="none">{t('No board content', '不发送白板内容')}</option>
              </select>
            </>
          }
        />
      </div>
    </GensparkPanel>
  )
}
