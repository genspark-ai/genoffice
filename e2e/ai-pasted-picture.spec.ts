/**
 * A picture pasted into the AI message box of the Markdown and PDF apps: it
 * stands over the text, goes with the message and stays in the conversation.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, closeAndSaveVideo, screenshotPath, waitForPageWithUrl } from './helpers'

interface Sent {
  role: string
  text: string
  images: string[]
}

const SEES = { provider: 'openai', model: 'gpt-6.1-terra' }
const TEXT_ONLY = { provider: 'glm', model: 'glm-5.2' }

const FILES = {
  markdown: async () => '# Notes\n\nThe plan for the week.\n',
  pdf: async () => {
    const pdf = await PDFDocument.create()
    const font = await pdf.embedFont(StandardFonts.Helvetica)
    pdf.addPage([400, 300]).drawText('Quarterly revenue', { x: 30, y: 230, size: 14, font })
    return pdf.save()
  },
}

async function start(app: keyof typeof FILES, model: typeof SEES) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ai-paste-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-ai-paste-user-'))
  const source = join(dir, app === 'pdf' ? 'report.pdf' : 'notes.md')
  await writeFile(source, await FILES[app]())
  await writeFile(
    join(userDataDir, 'ai-settings.json'),
    JSON.stringify({
      provider: model.provider,
      providers: { [model.provider]: { apiKey: 'sk-e2e-test', model: model.model } },
    }),
  )
  const name = `ai-pasted-picture-${app}`
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: name,
    openFile: source,
    userDataDir,
  })
  // no request leaves the app: each is recorded and answered here, "hold" keeping one waiting
  await launched.app.evaluate(({ ipcMain }) => {
    const g = globalThis as unknown as {
      __sent: unknown[]
      __mode: 'answer' | 'hold' | 'refuse'
      __release?: () => void
    }
    g.__sent = []
    g.__mode = 'answer'
    ipcMain.removeHandler('ai:stream')
    ipcMain.handle(
      'ai:stream',
      (
        event,
        request: {
          requestId: string
          messages: { role: string; text?: string; images?: { mime: string }[] }[]
        },
      ) => {
        g.__sent.push(
          request.messages.map((message) => ({
            role: message.role,
            text: message.text ?? '',
            images: (message.images ?? []).map((image) => image.mime),
          })),
        )
        const send = (chunk: object) =>
          event.sender.send('ai:stream-chunk', { requestId: request.requestId, ...chunk })
        const answer = () => {
          send({ type: 'delta', text: 'Seen.' })
          send({ type: 'done', stopReason: 'end_turn' })
        }
        if (g.__mode === 'refuse')
          setTimeout(
            () => send({ type: 'error', error: 'This model does not support image input.' }),
            10,
          )
        else if (g.__mode === 'hold') g.__release = answer
        else setTimeout(answer, 10)
      },
    )
  })
  const mode = (next: 'answer' | 'hold' | 'refuse') =>
    launched.app.evaluate((_electron, value) => {
      ;(globalThis as unknown as { __mode: string }).__mode = value
    }, next)
  const release = () =>
    launched.app.evaluate(() => (globalThis as unknown as { __release?: () => void }).__release?.())
  const sent = () =>
    launched.app.evaluate(() => (globalThis as unknown as { __sent: Sent[][] }).__sent)
  const page = await waitForPageWithUrl(launched.app, `://${app}/`)
  const composer = page.locator('.ai-input-box textarea')
  await expect(composer).toBeVisible({ timeout: 30_000 })
  const finish = async () => {
    await closeAndSaveVideo(launched, name)
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
  return { name, page, composer, mode, release, sent, finish }
}

/** the event a paste fires, with a drawn picture for its file: the machine's clipboard is left alone */
async function paste(page: Page, width: number, height: number): Promise<void> {
  await page.locator('.ai-input-box textarea').evaluate(
    async (field, [w, h]) => {
      const canvas = document.createElement('canvas')
      canvas.width = w
      canvas.height = h
      const context = canvas.getContext('2d')!
      context.fillStyle = '#fde68a'
      context.fillRect(0, 0, w, h)
      context.fillStyle = '#1e3a8a'
      context.fillRect(w / 4, h / 4, w / 2, h / 2)
      const blob = await new Promise<Blob>((done) => canvas.toBlob((b) => done(b!)))
      const clipboardData = new DataTransfer()
      clipboardData.items.add(new File([blob], 'image.png', { type: 'image/png' }))
      field.dispatchEvent(
        new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }),
      )
    },
    [width, height] as const,
  )
}

for (const app of ['markdown', 'pdf'] as const) {
  test(`${app}: a pasted picture goes with its message, queued or not`, async () => {
    test.setTimeout(180_000)
    const { name, page, composer, mode, release, sent, finish } = await start(app, SEES)
    const thumbs = page.locator('.ai-composer .ai-picture')
    const ask = async (text: string) => {
      await composer.fill(text)
      await composer.press('Enter')
    }
    try {
      await paste(page, 300, 200)
      await paste(page, 3000, 1000)
      await expect(thumbs).toHaveCount(2)
      await page.screenshot({ path: screenshotPath(`${name}-composer`) })
      await thumbs.first().getByRole('button').click()
      await expect(thumbs).toHaveCount(1)

      await mode('hold')
      await ask('What is this?')
      await expect.poll(async () => (await sent()).length).toBe(1)
      await expect(thumbs).toHaveCount(0)
      await expect(page.locator('.ai-msg-user .ai-pictures-sent img')).toHaveCount(1)
      // the large one is drawn smaller, as JPEG
      expect((await sent())[0]!.at(-1)!.images).toEqual(['image/jpeg'])

      // while the reply runs, the next message waits with its own picture
      await paste(page, 300, 200)
      await expect(thumbs).toHaveCount(1)
      await ask('And this?')
      await expect(thumbs).toHaveCount(0)
      await mode('answer')
      await release()
      await expect.poll(async () => (await sent()).length).toBe(2)
      const users = (await sent())[1]!.filter((message) => message.role === 'user')
      expect(users.map((message) => message.images)).toEqual([['image/jpeg'], ['image/png']])
      await expect(page.locator('.ai-msg-user .ai-pictures-sent')).toHaveCount(2)
      await page.screenshot({ path: screenshotPath(`${name}-sent`) })

      // refused, the message keeps its picture for a retry
      await mode('refuse')
      await paste(page, 300, 200)
      await expect(thumbs).toHaveCount(1)
      await ask('One more')
      await expect(page.locator('.ai-msg-error')).toContainText('cannot read images')
      await mode('answer')
      await page.locator('.ai-msg-undelivered button').click()
      await expect.poll(async () => (await sent()).length).toBe(4)
      expect((await sent())[3]!.at(-1)!.images).toEqual(['image/png'])
    } finally {
      await finish()
    }
  })

  test(`${app}: a model that reads text alone is not sent the picture, and it is said`, async () => {
    test.setTimeout(180_000)
    const { name, page, composer, sent, finish } = await start(app, TEXT_ONLY)
    try {
      await paste(page, 300, 200)
      await expect(page.locator('.ai-pictures-notice')).toContainText('cannot read images')
      await page.screenshot({ path: screenshotPath(`${name}-text-only`) })
      await composer.fill('What is this?')
      await composer.press('Enter')
      await expect(page.locator('.ai-msg-error')).toContainText('cannot read images')
      await expect(page.locator('.ai-msg-undelivered')).toBeVisible()
      expect(await sent()).toHaveLength(0)
      // without a picture it answers as ever
      await composer.fill('Hello')
      await composer.press('Enter')
      await expect(page.locator('.ai-msg-assistant').last()).toContainText('Seen.')
      expect(await sent()).toHaveLength(1)
    } finally {
      await finish()
    }
  })
}
