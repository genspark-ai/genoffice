import { DEFAULT_AI_PANEL_PREFS, normalizeAiPanelPrefs } from '@genoffice/ui/ai-panel-prefs'
import { ipcMain, shell } from 'electron'
import { abortOnDestroyed } from '@genoffice/electron-utils'
import {
  defaultAiSettings,
  sanitizeAiSettings,
  streamForProvider,
  type AiStreamChunk,
} from '@genoffice/ai-provider'
import {
  ensureGenofficeLogin,
  gskApiKey,
  hasGskAuth,
  noteGskCallFailure,
  setGenofficeLoginOpener,
} from '@genoffice/ai-search'
import { z } from 'zod'
import { AI_CHANNELS as ai } from '../shared/api'

const turn = z.object({
  requestId: z.string().uuid(),
  system: z.string().max(12000),
  messages: z.tuple([
    z.object({
      role: z.literal('user'),
      // the board, and in front of it the text of the skills attached to the message
      text: z.string().max(400000),
      images: z
        .array(z.object({ base64: z.string().max(16_000_000), mime: z.literal('image/png') }))
        .max(1)
        .optional(),
    }),
  ]),
})

/** Standalone dev has no shell AI handlers. It uses the same Genspark login and default model. */
export function registerStandaloneAi(): void {
  const active = new Map<string, AbortController>()
  const openLogin = (url: string) => {
    void shell.openExternal(url)
  }
  setGenofficeLoginOpener(openLogin)
  let settings = defaultAiSettings()
  let panelPrefs = DEFAULT_AI_PANEL_PREFS
  ipcMain.handle(ai.settings, () => settings)
  ipcMain.handle(ai.setSettings, ({ sender, senderFrame }, value: unknown) => {
    if (senderFrame !== sender.mainFrame) return
    const next = sanitizeAiSettings(value)
    if (next?.provider !== 'genspark') return
    settings = {
      ...settings,
      providers: { ...settings.providers, genspark: next.providers.genspark },
    }
    sender.send(ai.settingsChanged)
  })
  ipcMain.handle(ai.panelPrefs, () => panelPrefs)
  ipcMain.handle(ai.setPanelPrefs, ({ sender, senderFrame }, patch: { side?: unknown }) => {
    if (senderFrame !== sender.mainFrame) return panelPrefs
    panelPrefs = normalizeAiPanelPrefs({ ...panelPrefs, side: patch?.side })
    sender.send(ai.panelPrefsChanged, panelPrefs)
    return panelPrefs
  })
  ipcMain.handle(ai.status, () => ({ loggedIn: hasGskAuth() }))
  ipcMain.handle(ai.login, ({ sender, senderFrame }) => {
    if (senderFrame === sender.mainFrame) ensureGenofficeLogin(openLogin)
  })
  ipcMain.handle(ai.cancel, ({ sender }, id: unknown) => {
    if (typeof id === 'string') active.get(`${sender.id}:${id}`)?.abort()
  })
  ipcMain.handle(ai.stream, async ({ sender, senderFrame }, input: unknown) => {
    if (senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard AI frame.')
    const { requestId, system, messages } = turn.parse(input)
    const key = `${sender.id}:${requestId}`
    const send = (chunk: Omit<AiStreamChunk, 'requestId'>) => {
      if (!sender.isDestroyed()) sender.send(ai.chunk, { requestId, ...chunk })
    }
    const apiKey = gskApiKey()
    if (!apiKey) {
      send({ type: 'error', error: 'Sign in to Genspark first.' })
      return
    }
    const controller = new AbortController()
    active.set(key, controller)
    const unwatch = abortOnDestroyed(sender, controller)
    try {
      const { providers } = settings
      let stopReason: string | undefined
      let lastPing = 0
      await streamForProvider(
        'genspark',
        { ...providers.genspark, apiKey },
        system,
        messages,
        [],
        4096,
        {
          signal: controller.signal,
          onDelta: (text) => send({ type: 'delta', text }),
          onToolCall: () => {},
          onStopReason: (reason) => {
            stopReason = reason
          },
          onActivity: () => {
            if (Date.now() - lastPing < 5000) return
            lastPing = Date.now()
            send({ type: 'ping' })
          },
        },
      )
      send({ type: 'done', stopReason })
    } catch (error) {
      if (controller.signal.aborted) send({ type: 'done' })
      else {
        noteGskCallFailure(apiKey, error)
        send({ type: 'error', error: error instanceof Error ? error.message : String(error) })
      }
    } finally {
      unwatch()
      active.delete(key)
    }
  })
}
