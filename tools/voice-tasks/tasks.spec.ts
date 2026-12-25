import { test, expect } from '@playwright/test'
import { appendFileSync, copyFileSync, mkdtempSync, readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, waitForPageWithUrl } from '../../e2e/helpers'
import { HARD, leftovers, openFor, sceneDir, shows, startSite, TASKS } from './tasks'

const DOC = resolve(__dirname, '../../e2e/assets/justify-pagegap-fr.docx')
const OUT = process.env.VOICE_TASKS_OUT ?? join(tmpdir(), 'voice-tasks.jsonl')

interface Command {
  kind: string
  said: string
  reply: string
  error?: string
  ms: number
  actions: Array<{ tool: string; ok: boolean; ms: number; summary: string }>
  model?: { rounds: number; ms: number }
}

const commands = (userDataDir: string): Command[] => {
  try {
    return readFileSync(join(userDataDir, 'voice-log.jsonl'), 'utf8')
      .split('\n')
      .filter(Boolean)
      .map((line) => JSON.parse(line) as Command)
      .filter((entry) => entry.kind === 'command')
  } catch {
    return []
  }
}

test.skip(
  process.env.VOICE_TASKS_GO !== '1' || process.platform !== 'darwin',
  'takes over the mouse and the keyboard: set VOICE_TASKS_GO=1 on macOS',
)

const root = mkdtempSync(join(tmpdir(), 'voice-tasks-'))

for (const task of process.env.VOICE_TASKS_SET === 'hard' ? HARD : TASKS) {
  test(task.id, async () => {
    const site = await startSite()
    const dir = sceneDir(root, task.id)
    const doc = join(dir, 'harbor.docx')
    copyFileSync(DOC, doc)
    const { app, userDataDir } = await launchShell({
      onboardingSeen: true,
      videoDir: 'voice-tasks',
      openFile: doc,
      settings: { defaultSaveDir: dir },
      env: { GENOFFICE_VOICE_CONTROL: '1' },
    })
    const closers: Array<() => void> = []
    const tidy = leftovers(site)
    try {
      const docs = await waitForPageWithUrl(app, '://docs/')
      await expect(docs.locator('.ProseMirror').first()).toBeVisible()
      const voice = await waitForPageWithUrl(app, 'voice.html')
      for (const entry of task.prepare({ dir, site })) {
        closers.push(openFor(entry))
        await expect.poll(() => shows(entry.app), { timeout: 20_000 }).toBe(true)
      }
      await voice.waitForTimeout(3000)
      // sent without a key press: the application the task is about stays in front
      await voice.locator('#text').evaluate((node, line) => {
        const input = node as HTMLInputElement
        input.value = line
        input.dispatchEvent(new Event('input', { bubbles: true }))
        input.form!.requestSubmit()
      }, task.say)
      await expect
        .poll(() => commands(userDataDir).length, { timeout: 150_000, intervals: [500] })
        .toBeGreaterThan(0)
      const command = commands(userDataDir)[0]!
      // a page or a file may still be on its way when the reply is spoken
      const done = async (): Promise<boolean> => {
        const document = await docs.locator('.ProseMirror').first().innerText()
        return task.done({ dir, site, reply: command.reply, document })
      }
      await expect
        .poll(done, { timeout: 3000 })
        .toBe(true)
        .catch(() => {})
      const result = {
        id: task.id,
        done: await done(),
        reply: command.reply,
        ...(command.error ? { error: command.error } : {}),
        ms: command.ms,
        rounds: command.model?.rounds,
        steps: command.actions.map((a) => `${a.tool}${a.ok ? '' : '!'}: ${a.summary}`),
      }
      appendFileSync(OUT, `${JSON.stringify(result)}\n`)
      expect(result.done, command.reply).toBe(true)
    } finally {
      for (const close of closers) close()
      tidy()
      // a document the task wrote to asks whether to save it, and the app waits for the answer
      const child = app.process()
      // one that has exited already announces nothing more
      if (child.exitCode === null && child.signalCode === null) {
        const gone = new Promise<void>((resolve) => child.once('exit', () => resolve()))
        void app.close().catch(() => {})
        const timer = setTimeout(() => child.kill('SIGKILL'), 5000)
        await gone
        clearTimeout(timer)
      }
      site.server.close()
    }
  })
}
