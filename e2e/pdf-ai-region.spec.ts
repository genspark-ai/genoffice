/**
 * "Select region for AI" and "Selection only" in the PDF app
 * (genspark-ai/genoffice#3161): a dragged rectangle becomes the AI scope with
 * the text inside it; a region with no text (a scanned area, a drawing) gets a
 * picture of itself to send to a vision model.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo } from './helpers'

const VIDEO_DIR = 'pdf-ai-region'

/** page 1: two lines of text; page 2: shapes only, no text (stands in for a scan) */
async function fixture(): Promise<Uint8Array> {
  const pdf = await PDFDocument.create()
  const font = await pdf.embedFont(StandardFonts.Helvetica)
  const text = pdf.addPage([400, 300])
  text.drawText('Quarterly revenue grew twelve percent', { x: 30, y: 230, size: 14, font })
  text.drawText('Costs stayed flat across regions', { x: 30, y: 60, size: 14, font })
  const drawing = pdf.addPage([400, 300])
  drawing.drawRectangle({ x: 40, y: 60, width: 320, height: 180, color: rgb(0.2, 0.4, 0.8) })
  drawing.drawCircle({ x: 200, y: 150, size: 60, color: rgb(0.95, 0.8, 0.2) })
  return pdf.save()
}

/** drag a rectangle on the nth page, in that page's own 400 × 300 pt coordinates from its top-left */
async function dragRegion(
  editor: Page,
  pageIndex: number,
  [x1, y1, x2, y2]: [number, number, number, number],
): Promise<void> {
  const layer = editor.locator('.pdf-ai-region-layer').nth(pageIndex)
  await layer.scrollIntoViewIfNeeded()
  const box = await layer.boundingBox()
  if (!box) throw new Error('Missing AI region layer')
  const at = (x: number, y: number) => [
    box.x + (box.width * x) / 400,
    box.y + (box.height * y) / 300,
  ]
  const [sx, sy] = at(x1, y1)
  const [ex, ey] = at(x2, y2)
  await editor.mouse.move(sx!, sy!)
  await editor.mouse.down()
  await editor.mouse.move((sx! + ex!) / 2, (sy! + ey!) / 2)
  await editor.mouse.move(ex!, ey!)
  await editor.mouse.up()
}

test('a dragged region becomes the AI scope, as text or as a picture', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ai-region-'))
  const source = join(dir, 'report.pdf')
  await writeFile(source, await fixture())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: source,
  })
  try {
    const editor = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(editor.locator('.pdf-page').first()).toBeVisible({ timeout: 30_000 })
    const regionButton = editor.getByRole('button', { name: 'Select region for AI', exact: true })
    const chip = editor.locator('.ai-scope-label')

    // the tool sits on the View tab beside the Hand Tool
    await editor.locator('.ribbon-tab', { hasText: /^View$/ }).click()

    // a region over the first line: its text is the scope
    await regionButton.click()
    await expect(regionButton).toHaveAttribute('aria-pressed', 'true')
    await dragRegion(editor, 0, [20, 40, 380, 90])
    await expect(chip).toHaveText('Region on page 1')
    // the mode ends with the drag
    await expect(regionButton).toHaveAttribute('aria-pressed', 'false')
    await expect(editor.locator('.pdf-ai-region-mark')).toHaveCount(1)
    await chip.click()
    await expect(editor.locator('.ai-scope-preview')).toContainText(
      'Quarterly revenue grew twelve percent',
    )
    await expect(editor.locator('.ai-scope-preview')).not.toContainText('Costs stayed flat')

    // the Selection only pill sits beside the chip, off by default
    const pill = editor.locator('.ai-scope-only-btn')
    await expect(pill).toHaveAttribute('aria-pressed', 'false')
    await pill.click()
    await expect(pill).toHaveAttribute('aria-pressed', 'true')
    await editor.screenshot({ path: test.info().outputPath('text-region.png') })

    // a region with no text: it goes as a picture
    await regionButton.click()
    await dragRegion(editor, 1, [30, 40, 370, 260])
    await expect(chip).toHaveText('Region on page 2 (picture)', { timeout: 15_000 })
    await expect(editor.locator('.ai-scope-preview')).toHaveCount(0)
    await editor.screenshot({ path: test.info().outputPath('picture-region.png') })

    // the × clears the region from the page and the composer
    await editor.locator('.ai-scope-clear').click()
    await expect(chip).toHaveCount(0)
    await expect(editor.locator('.pdf-ai-region-mark')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
  }
})

interface RecordedRequest {
  messages: Array<{ role: string; text: string; images: number }>
  tools: string[]
}

test('a Selection only request on a picture region sends only that region, with its picture', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ai-region-send-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-ai-region-user-'))
  const source = join(dir, 'report.pdf')
  await writeFile(source, await fixture())
  // a vision model with a key, so the region's picture rides along; no request leaves the app (stubbed below)
  await writeFile(
    join(userDataDir, 'ai-settings.json'),
    JSON.stringify({
      provider: 'openai',
      providers: { openai: { apiKey: 'sk-e2e-test', model: 'gpt-6.1-terra' } },
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: source,
    userDataDir,
  })
  try {
    // every model request is recorded and answered "ok" by the main process
    await launched.app.evaluate(({ ipcMain }) => {
      const g = globalThis as unknown as { __aiRequests: unknown[] }
      g.__aiRequests = []
      ipcMain.removeHandler('ai:stream')
      ipcMain.handle(
        'ai:stream',
        (
          event,
          request: {
            requestId: string
            messages: Array<{ role: string; text?: string; images?: unknown[] }>
            tools: Array<{ name: string }>
          },
        ) => {
          g.__aiRequests.push({
            messages: request.messages.map((m) => ({
              role: m.role,
              text: m.text ?? '',
              images: m.images?.length ?? 0,
            })),
            tools: request.tools.map((t) => t.name),
          })
          const send = (chunk: Record<string, unknown>) =>
            event.sender.send('ai:stream-chunk', { requestId: request.requestId, ...chunk })
          setTimeout(() => {
            send({ type: 'delta', text: 'ok' })
            send({ type: 'done' })
          }, 10)
        },
      )
    })
    const requests = () =>
      launched.app.evaluate(
        () => (globalThis as unknown as { __aiRequests: RecordedRequest[] }).__aiRequests,
      )

    const editor = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(editor.locator('.pdf-page').first()).toBeVisible({ timeout: 30_000 })
    const composer = editor.locator('.ai-input-box textarea')
    const ask = async (text: string, count: number) => {
      await composer.fill(text)
      await composer.press('Enter')
      await expect.poll(async () => (await requests()).length, { timeout: 20_000 }).toBe(count)
      await expect(editor.locator('.ai-msg-assistant').last()).toContainText('ok')
    }

    // an ordinary question first: the conversation the scoped request must leave out
    await ask('What is this report about?', 1)
    expect((await requests())[0]!.messages[0]!.text).toContain('"report.pdf", 2 pages')

    await editor.locator('.ribbon-tab', { hasText: /^View$/ }).click()
    await editor.getByRole('button', { name: 'Select region for AI', exact: true }).click()
    await dragRegion(editor, 1, [30, 40, 370, 260])
    await expect(editor.locator('.ai-scope-label')).toHaveText('Region on page 2 (picture)', {
      timeout: 15_000,
    })
    await editor.locator('.ai-scope-only-btn').click()
    await ask('Describe what this shows.', 2)

    const scoped = (await requests())[1]!
    // only this request: no earlier question, no answer to it
    expect(scoped.messages).toHaveLength(1)
    const [message] = scoped.messages
    expect(message!.text).toContain('Describe what this shows.')
    expect(message!.text).toContain('Selection-only request')
    expect(message!.text).toContain('marked a region on page 2')
    expect(message!.text).toContain('a picture of it is attached')
    expect(message!.text).not.toContain('What is this report about?')
    expect(message!.images).toBe(1)
    expect(scoped.tools).not.toContain('apply_ops')
    expect(scoped.tools).toContain('read_pages')

    // the sent bubble names the region
    await expect(editor.locator('.ai-msg-user').last()).toContainText('Region on page 2 (picture)')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
})
