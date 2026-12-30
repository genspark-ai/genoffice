import { test, expect, type Page } from '@playwright/test'
import { createServer, type ServerResponse } from 'node:http'
import type { AddressInfo } from 'node:net'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Voice control on a whiteboard: a shape drawn by dragging on the board, and the assistant
 * panel stopped by voice. One local stand-in answers for both models; the panel's never finishes.
 */

type Call = [name: string, args: object] | string

async function fakeModels(script: Call[]) {
  const panel: ServerResponse[] = []
  const requests: string[] = []
  const server = createServer((request, response) => {
    let body = ''
    request.on('data', (chunk) => (body += chunk))
    request.on('end', () => {
      if (request.url?.startsWith('/panel')) return void panel.push(response)
      requests.push(body)
      const next = script.shift() ?? 'Done.'
      response.setHeader('Content-Type', 'application/json')
      const message =
        typeof next === 'string'
          ? { role: 'assistant', content: next }
          : {
              role: 'assistant',
              content: null,
              tool_calls: [
                {
                  id: `c${requests.length}`,
                  type: 'function',
                  function: { name: next[0], arguments: JSON.stringify(next[1]) },
                },
              ],
            }
      response.end(JSON.stringify({ choices: [{ message }] }))
    })
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  const url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`
  return {
    url,
    requests,
    panelAsked: () => panel.length,
    close: () => {
      server.closeAllConnections()
      server.close()
    },
  }
}

interface Logged {
  kind: string
  outcome?: string
  actions?: Array<{ tool: string; ok: boolean; summary: string }>
}

async function start(url: string, videoDir: string) {
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-voice-panel-'))
  const source = join(userDataDir, 'plan.whiteboard')
  await writeFile(source, JSON.stringify(onePage([], 'plan')))
  await writeFile(
    join(userDataDir, 'voice-models.json'),
    JSON.stringify({
      fast: { provider: 'custom', custom: { baseUrl: `${url}/v1`, apiKey: 'k', model: 'fake' } },
    }),
  )
  await writeFile(
    join(userDataDir, 'ai-settings.json'),
    JSON.stringify({
      provider: 'custom',
      providers: { custom: { apiKey: 'k', baseUrl: `${url}/panel`, model: 'fake' } },
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    userDataDir,
    videoDir,
    openFile: source,
    env: {
      GENOFFICE_VOICE_CONTROL: '1',
      GENOFFICE_AUTH_DIR: await mkdtemp(join(tmpdir(), 'genoffice-voice-auth-')),
      GSK_API_KEY: '',
    },
  })
  const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
  const voice = await waitForPageWithUrl(launched.app, 'voice.html')
  const log = async (kind: string): Promise<Logged[]> =>
    (await readFile(join(userDataDir, 'voice-log.jsonl'), 'utf8').catch(() => ''))
      .split('\n')
      .filter(Boolean)
      .map((line) => JSON.parse(line) as Logged)
      .filter((entry) => entry.kind === kind)
  return { launched, board, voice, log }
}

async function say(voice: Page, text: string): Promise<void> {
  await voice.locator('#text').fill(text)
  await voice.locator('#form').evaluate((form: HTMLFormElement) => form.requestSubmit())
}

const HAND_OVER: Call = [
  'ask_assistant',
  { prompt: 'Draw the plan of a house', say: 'Handed over.' },
]

test.describe('voice control on a whiteboard', () => {
  test.setTimeout(120_000)

  test('draws a shape by dragging on the board', async () => {
    const model = await fakeModels([
      ['drag_screen', { x: 420, y: 300, to_x: 560, to_y: 400, what: 'a rectangle' }],
      'Drawn.',
    ])
    const { launched, board, voice, log } = await start(model.url, 'voice-board-drag')
    try {
      await board.locator('.tools button[aria-label="Shapes"]').click()
      await board
        .locator('.popup-shapes')
        .getByRole('button', { name: 'Rectangle', exact: true })
        .click()
      await say(voice, 'Draw a rectangle')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      expect((await log('command'))[0]!.actions).toMatchObject([{ tool: 'drag_screen', ok: true }])
      await expect(board.locator('[data-shape]')).toHaveCount(1)
      const box = (await board.locator('[data-shape]').boundingBox())!
      expect(box.width / box.height).toBeCloseTo(1.4, 1)
    } finally {
      await closeAndSaveVideo(launched, 'voice-board-drag')
      model.close()
    }
  })

  test('a stop word ends what the panel was handed, a wait does not', async () => {
    const model = await fakeModels([HAND_OVER])
    const { launched, board, voice, log } = await start(model.url, 'voice-panel-stop')
    const stop = board.locator('.ai-stop-btn')
    try {
      await say(voice, 'Draw the plan of a house')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      await expect.poll(() => model.panelAsked()).toBeGreaterThan(0)
      await expect(stop).toBeVisible()

      await say(voice, 'wait')
      await board.waitForTimeout(1500)
      await expect(stop).toBeVisible()

      await say(voice, 'stop')
      await expect(stop).toHaveCount(0)
      await expect
        .poll(async () => (await log('panel')).map((entry) => entry.outcome))
        .toEqual(['stopped by the user'])
      expect(model.requests).toHaveLength(1)
    } finally {
      await closeAndSaveVideo(launched, 'voice-panel-stop')
      model.close()
    }
  })

  test('a drag that ends below the screenshot is refused', async () => {
    const model = await fakeModels([
      ['drag_screen', { x: 420, y: 300, to_x: 560, to_y: 5000, what: 'a rectangle' }],
      'It could not be drawn.',
    ])
    const { launched, board, voice, log } = await start(model.url, 'voice-board-drag-out')
    try {
      await board.locator('.tools button[aria-label="Shapes"]').click()
      await board
        .locator('.popup-shapes')
        .getByRole('button', { name: 'Rectangle', exact: true })
        .click()
      await say(voice, 'Draw a rectangle')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      expect((await log('command'))[0]!.actions).toMatchObject([{ tool: 'drag_screen', ok: false }])
      await expect(board.locator('[data-shape]')).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'voice-board-drag-out')
      model.close()
    }
  })

  test('a panel that did not stop is found by the next stop', async () => {
    const model = await fakeModels([HAND_OVER])
    const { launched, board, voice, log } = await start(model.url, 'voice-panel-stop-again')
    const stop = board.locator('.ai-stop-btn')
    try {
      await say(voice, 'Draw the plan of a house')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      await expect(stop).toBeVisible()
      await board.evaluate(() => {
        const block = (event: Event): void => event.stopPropagation()
        window.addEventListener('click', block, true)
        Object.assign(window, { unblock: () => window.removeEventListener('click', block, true) })
      })
      await say(voice, 'stop')
      await expect(voice.getByText('did not stop')).toBeVisible({ timeout: 10_000 })
      await expect(stop).toBeVisible()
      await board.evaluate(() => (window as unknown as { unblock(): void }).unblock())
      await say(voice, 'stop')
      await expect(stop).toHaveCount(0)
      await expect
        .poll(async () => (await log('panel')).map((entry) => entry.outcome))
        .toEqual(['stopped by the user'])
    } finally {
      await closeAndSaveVideo(launched, 'voice-panel-stop-again')
      model.close()
    }
  })

  test('the panel is stopped when asked for in a sentence', async () => {
    const model = await fakeModels([HAND_OVER, ['stop_assistant', { say: 'It has stopped.' }]])
    const { launched, board, voice, log } = await start(model.url, 'voice-panel-stop-asked')
    const stop = board.locator('.ai-stop-btn')
    try {
      await say(voice, 'Draw the plan of a house')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      await expect(stop).toBeVisible()
      await say(voice, 'Make the panel leave that drawing')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(2)
      expect((await log('command'))[1]!.actions).toMatchObject([
        { tool: 'stop_assistant', ok: true },
      ])
      await expect(stop).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'voice-panel-stop-asked')
      model.close()
    }
  })
})
