import { test, expect, type Page } from '@playwright/test'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * A stop in words no list has, said while a command runs. The model is a local
 * stand-in: it holds the steps it is told to, and its verdict.
 */

const DOC = resolve(__dirname, 'assets/justify-pagegap-fr.docx')
const VERDICT_PROMPT = 'answer with one word: JOIN, STOP or GO'

interface Model {
  server: Server
  url: string
  /** answers the question whether what was said is a stop */
  verdict(word: string): void
  asked(): number
  steps(): number
  /** lets the held step go: something can be said before it */
  release(): void
}

async function fakeModel({ hold = [2], fail = 0, last = 3 } = {}): Promise<Model> {
  let steps = 0
  const waiting: Array<(word: string) => void> = []
  let asked = 0
  let release = (): void => {}
  const server = createServer((request, response) => {
    let body = ''
    request.on('data', (chunk) => (body += chunk))
    request.on('end', () => {
      const send = (message: object): void => {
        response.setHeader('Content-Type', 'application/json')
        response.end(JSON.stringify({ choices: [{ message }] }))
      }
      if (body.includes(VERDICT_PROMPT)) {
        asked += 1
        waiting.push((word) => send({ role: 'assistant', content: word }))
        return
      }
      steps += 1
      const id = `c${steps}`
      const failed = steps === fail
      const done = steps > last
      const answer = (): void => {
        if (failed) response.statusCode = 500
        send(
          done
            ? { role: 'assistant', content: 'All done.' }
            : {
                role: 'assistant',
                content: null,
                tool_calls: [
                  {
                    id,
                    type: 'function',
                    function: { name: 'move_view', arguments: '{"to":"next"}' },
                  },
                ],
              },
        )
      }
      if (hold.includes(steps)) release = answer
      else answer()
    })
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  return {
    server,
    url: `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1`,
    verdict: (word) => waiting.splice(0).forEach((reply) => reply(word)),
    asked: () => asked,
    steps: () => steps,
    release: () => release(),
  }
}

interface Logged {
  kind: string
  stop?: boolean
  error?: string
  reply?: string
  did?: string[]
}

async function start(model: Model, videoDir: string) {
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-voice-stop-'))
  await writeFile(
    join(userDataDir, 'voice-models.json'),
    JSON.stringify({
      fast: { provider: 'custom', custom: { baseUrl: model.url, apiKey: 'k', model: 'fake' } },
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    userDataDir,
    videoDir,
    openFile: DOC,
    env: {
      GENOFFICE_VOICE_CONTROL: '1',
      GENOFFICE_AUTH_DIR: await mkdtemp(join(tmpdir(), 'genoffice-voice-auth-')),
      GSK_API_KEY: '',
    },
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.ProseMirror').first()).toBeVisible()
  const voice = await waitForPageWithUrl(launched.app, 'voice.html')
  const log = async (kind: string): Promise<Logged[]> =>
    (await readFile(join(userDataDir, 'voice-log.jsonl'), 'utf8').catch(() => ''))
      .split('\n')
      .filter(Boolean)
      .map((line) => JSON.parse(line) as Logged)
      .filter((entry) => entry.kind === kind)
  return { launched, voice, log }
}

async function say(voice: Page, text: string): Promise<void> {
  await voice.locator('#text').fill(text)
  await voice.locator('#text').press('Enter')
}

test.describe('a stop in other words', () => {
  test.setTimeout(120_000)

  test('ends the command with no further step', async () => {
    const model = await fakeModel()
    const { launched, voice, log } = await start(model, 'voice-stop')
    try {
      await say(voice, 'Page through the document and check it')
      // the first step has run once the model is asked for the second
      await expect.poll(() => model.steps()).toBe(2)
      await say(voice, 'that is quite enough')
      await expect.poll(() => model.asked()).toBe(1)
      // the second step is refused, the third waits for the verdict
      model.release()
      await expect.poll(() => model.steps()).toBe(3)
      await voice.waitForTimeout(1000)
      expect(model.steps()).toBe(3)
      model.verdict('STOP')
      await expect.poll(async () => (await log('command')).length).toBe(1)
      expect((await log('command'))[0]).toMatchObject({ error: 'interrupted' })
      expect((await log('command'))[0]!.did).toHaveLength(1)
      expect(await log('stop')).toMatchObject([{ stop: true }])
      expect(model.steps()).toBe(3)
    } finally {
      await closeAndSaveVideo(launched, 'voice-stop')
      model.server.close()
    }
  })

  test('goes on when what was said is no stop', async () => {
    const model = await fakeModel()
    const { launched, voice, log } = await start(model, 'voice-stop-go')
    try {
      await say(voice, 'Page through the document and check it')
      await expect.poll(() => model.steps()).toBe(2)
      await say(voice, 'and look at the pictures too')
      await expect.poll(() => model.asked()).toBe(1)
      model.release()
      await expect.poll(() => model.steps()).toBe(3)
      model.verdict('GO')
      await expect.poll(async () => (await log('command')).length, { timeout: 30_000 }).toBe(1)
      expect((await log('command'))[0]!.error).toBeUndefined()
      expect((await log('command'))[0]!.reply).toBe('All done.')
      expect(await log('stop')).toMatchObject([{ stop: false }])
    } finally {
      await closeAndSaveVideo(launched, 'voice-stop-go')
      model.server.close()
    }
  })

  test('a verdict that comes after its command does not touch the next one', async () => {
    const model = await fakeModel({ hold: [2, 4], last: 2 })
    const { launched, voice, log } = await start(model, 'voice-stop-late')
    try {
      await say(voice, 'Page through the document and check it')
      await expect.poll(() => model.steps()).toBe(2)
      await say(voice, 'that is quite enough')
      await expect.poll(() => model.asked()).toBe(1)
      model.release()
      await expect.poll(async () => (await log('command')).length).toBe(1)
      await say(voice, 'Count the pictures in it')
      await expect.poll(() => model.steps()).toBe(4)
      model.verdict('STOP')
      await voice.waitForTimeout(500)
      model.release()
      await expect.poll(async () => (await log('command')).length).toBe(2)
      expect((await log('command'))[1]).toMatchObject({ reply: 'All done.' })
      expect(await log('stop')).toEqual([])
    } finally {
      await closeAndSaveVideo(launched, 'voice-stop-late')
      model.server.close()
    }
  })

  test('a stop its command failed before hearing is not carried out as a command', async () => {
    const model = await fakeModel({ fail: 2 })
    const { launched, voice, log } = await start(model, 'voice-stop-unheard')
    try {
      await say(voice, 'Page through the document and check it')
      await expect.poll(() => model.steps()).toBe(2)
      await say(voice, 'that is quite enough')
      await expect.poll(() => model.asked()).toBe(1)
      model.release()
      await expect.poll(() => model.steps()).toBe(3)
      model.verdict('STOP')
      await expect.poll(async () => (await log('command')).length).toBe(2)
      expect((await log('command'))[1]).toMatchObject({ error: 'interrupted', did: [] })
    } finally {
      await closeAndSaveVideo(launched, 'voice-stop-unheard')
      model.server.close()
    }
  })
})
