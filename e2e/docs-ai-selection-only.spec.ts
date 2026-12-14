/**
 * "Selection only" in the Docs AI panel (genspark-ai/genoffice#3161), in the
 * real app with a stubbed model: the request carries only the selection (no
 * outline, no earlier turns), an edit outside the selection is refused, and
 * the edit inside it lands while every other paragraph stays as it was.
 */
import { test, expect } from '@playwright/test'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-ai-selection-only'

const LINES = [
  'Jane Doe',
  'Summary',
  'Engineer with ten years of experience building web apps.',
  'Experience',
  'Lead engineer at Example Corp since 2019.',
]

interface RecordedRequest {
  messages: Array<{ role: string; text: string }>
  tools: string[]
}

test('a Selection only request sends and changes only the selected paragraph', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-docs-scope-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-docs-scope-user-'))
  const docPath = join(dir, 'cv.docx')
  await writeFile(docPath, await docxWith(LINES.map(para).join('')))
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
    openFile: docPath,
    userDataDir,
  })
  try {
    // The stubbed model: an ordinary question gets "ok". The scoped request
    // first tries to rewrite a paragraph outside the selection (block 4), then
    // the selected one (block 2), then answers.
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
            messages: Array<{ role: string; text?: string }>
            tools: Array<{ name: string }>
          },
        ) => {
          g.__aiRequests.push({
            messages: request.messages.map((m) => ({ role: m.role, text: m.text ?? '' })),
            tools: request.tools.map((t) => t.name),
          })
          const n = g.__aiRequests.length
          const send = (chunk: Record<string, unknown>) =>
            event.sender.send('ai:stream-chunk', { requestId: request.requestId, ...chunk })
          const replace = (index: number, html: string) =>
            send({
              type: 'tool-call',
              toolCall: {
                id: `call-${n}`,
                name: 'replace_blocks',
                input: { startBlockIndex: index, endBlockIndex: index, html },
              },
            })
          setTimeout(() => {
            if (n === 2) replace(4, '<p>Changed outside the selection.</p>')
            else if (n === 3)
              replace(2, '<p>Senior engineer leading web platforms for a decade.</p>')
            else send({ type: 'delta', text: 'ok' })
            send({ type: 'done' })
          }, 10)
        },
      )
    })
    const requests = () =>
      launched.app.evaluate(
        () => (globalThis as unknown as { __aiRequests: RecordedRequest[] }).__aiRequests,
      )

    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const paragraphs = page.locator('.doc-page p')
    await expect(paragraphs.filter({ hasText: 'Lead engineer' })).toBeVisible({ timeout: 30_000 })
    const composer = page.locator('.ai-input-box textarea')

    // an ordinary question first
    await composer.fill('What is this document?')
    await composer.press('Enter')
    await expect.poll(async () => (await requests()).length, { timeout: 20_000 }).toBe(1)
    expect((await requests())[0]!.messages[0]!.text).toContain('Document block list')
    await expect(page.locator('.ai-msg-assistant').last()).toContainText('ok')

    // select the summary paragraph and limit the request to it
    await paragraphs.filter({ hasText: 'Engineer with ten years' }).click({ clickCount: 3 })
    const pill = page.locator('.ai-scope-only-btn')
    await expect(pill).toHaveAttribute('aria-pressed', 'false')
    await pill.click()
    await expect(pill).toHaveAttribute('aria-pressed', 'true')
    await composer.fill('Rewrite this in a more senior tone.')
    await composer.press('Enter')
    await expect.poll(async () => (await requests()).length, { timeout: 20_000 }).toBe(4)

    const [first, second] = (await requests()).slice(1)
    // the request: only this message, only the selection
    expect(first!.messages).toHaveLength(1)
    const sent = first!.messages[0]!.text
    expect(sent).toContain('Selection-only request')
    expect(sent).toContain('Engineer with ten years of experience')
    expect(sent).not.toContain('Document block list')
    expect(sent).not.toContain('What is this document?')
    expect(sent).not.toContain('Example Corp')
    expect(first!.tools).not.toContain('set_header_footer')
    // the edit outside the selection came back refused
    const refusal = second!.messages.at(-1)!
    expect(refusal.role).toBe('tool')
    expect(second!.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'tool'])

    // the selected paragraph changed; every other one is as it was
    await expect(
      paragraphs.filter({ hasText: 'Senior engineer leading web platforms' }),
    ).toHaveCount(1)
    await expect(paragraphs.filter({ hasText: 'Changed outside the selection' })).toHaveCount(0)
    for (const line of [LINES[0]!, LINES[1]!, LINES[3]!, LINES[4]!]) {
      await expect(paragraphs.filter({ hasText: line })).toHaveCount(1)
    }
    await page.screenshot({ path: test.info().outputPath('selection-only.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
})
