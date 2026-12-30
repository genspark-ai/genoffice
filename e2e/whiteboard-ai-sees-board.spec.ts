import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, screenshotPath, waitForPageWithUrl } from './helpers'

interface Sent {
  text: string
  images: { base64: string; mime: string }[]
}

const box = (id: string, x: number, y: number, text: string) => ({
  id,
  type: 'rectangle',
  x,
  y,
  width: 120,
  height: 60,
  color: '#dbeafe',
  text,
})

async function run(model: { provider: string; model: string }, name: string) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-ai-sees-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-ai-sees-user-'))
  const source = join(dir, 'flow.whiteboard')
  await writeFile(
    source,
    JSON.stringify(
      onePage([box('a', 0, 0, 'Order'), box('b', 220, 0, 'Pay'), box('c', 110, 140, 'Ship')]),
    ),
  )
  await writeFile(
    join(userDataDir, 'ai-settings.json'),
    JSON.stringify({
      provider: model.provider,
      providers: { [model.provider]: { apiKey: 'sk-e2e-test', model: model.model } },
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: name,
    openFile: source,
    userDataDir,
  })
  // the stubbed model: refuses a picture while told to, else answers
  await launched.app.evaluate(({ ipcMain }) => {
    const g = globalThis as unknown as { __sent: unknown[]; __refuse: boolean }
    g.__sent = []
    g.__refuse = false
    ipcMain.removeHandler('ai:stream')
    ipcMain.handle(
      'ai:stream',
      (event, request: { requestId: string; messages: { text: string; images?: unknown[] }[] }) => {
        const [message] = request.messages
        g.__sent.push({ text: message.text, images: message.images ?? [] })
        const send = (chunk: object) =>
          event.sender.send('ai:stream-chunk', { requestId: request.requestId, ...chunk })
        if (g.__refuse && message.images?.length) {
          send({ type: 'error', error: 'This model does not support image input.' })
          return
        }
        send({ type: 'delta', text: '{"answer":"Looks tidy.","groups":[]}' })
        send({ type: 'done', stopReason: 'end_turn' })
      },
    )
  })
  const sent = () =>
    launched.app.evaluate(() => (globalThis as unknown as { __sent: Sent[] }).__sent)
  const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
  await expect(board.locator('[data-shape="a"]')).toBeVisible({ timeout: 30_000 })
  const panel = board.locator('.whiteboard-ai')
  if (await panel.isHidden()) await board.getByRole('button', { name: 'Genspark' }).click()
  const composer = panel.locator('textarea')
  const ask = async (text: string, replies: number) => {
    await composer.fill(text)
    await composer.press('Enter')
    await expect(panel.getByText('Looks tidy.')).toHaveCount(replies, { timeout: 20_000 })
  }
  return { launched, board, panel, ask, sent }
}

test('a model that takes images is sent a picture of the objects with the request', async () => {
  test.setTimeout(180_000)
  const name = 'whiteboard-ai-sees-board'
  const { launched, board, ask, sent } = await run(
    { provider: 'openai', model: 'gpt-6.1-terra' },
    name,
  )
  try {
    await ask('Is this laid out well?', 1)
    const [whole] = await sent()
    expect(JSON.parse(whole.text).board.objects).toHaveLength(3)
    expect(whole.images).toHaveLength(1)
    expect(whole.images[0].mime).toBe('image/png')
    const png = Buffer.from(whole.images[0].base64, 'base64')
    expect(png.subarray(1, 4).toString()).toBe('PNG')
    // the three boxes and the margin round them
    expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([404, 264])

    // of a selection, the picture is of the selection
    await board.locator('[data-shape="c"] rect').first().click()
    await ask('And this one?', 2)
    const part = (await sent())[1]
    expect(JSON.parse(part.text).board.objects).toHaveLength(1)
    const one = Buffer.from(part.images[0].base64, 'base64')
    expect([one.readUInt32BE(16), one.readUInt32BE(20)]).toEqual([320, 200])

    // refused by the endpoint, the request goes again with the list alone
    await launched.app.evaluate(() => {
      ;(globalThis as unknown as { __refuse: boolean }).__refuse = true
    })
    await ask('Once more', 3)
    const again = (await sent()).slice(2)
    expect(again.map((request) => request.images.length)).toEqual([1, 0])
    expect(again[1].text).toBe(again[0].text)
  } finally {
    await closeAndSaveVideo(launched, name)
  }
})

test('a model that reads text alone is sent no picture', async () => {
  test.setTimeout(180_000)
  const name = 'whiteboard-ai-sees-board-text-only'
  const { launched, ask, sent } = await run({ provider: 'glm', model: 'glm-5.2' }, name)
  try {
    await ask('Is this laid out well?', 1)
    const [request] = await sent()
    expect(JSON.parse(request.text).board.objects).toHaveLength(3)
    expect(request.images).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, name)
  }
})

test('a picture pasted into the message box is sent, and goes along with a follow-up', async () => {
  test.setTimeout(180_000)
  const name = 'whiteboard-ai-pasted-picture'
  const { launched, board, panel, ask, sent } = await run(
    { provider: 'openai', model: 'gpt-6.1-terra' },
    name,
  )
  // the clipboard of the machine is left alone: the same event, with the files a paste carries
  const paste = (width: number, height: number, file: string) =>
    panel.locator('textarea').evaluate(
      async (field, [w, h, fileName]) => {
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
        clipboardData.items.add(new File([blob], fileName, { type: 'image/png' }))
        field.dispatchEvent(
          new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }),
        )
      },
      [width, height, file] as const,
    )
  const thumbs = panel.locator('.ai-composer .ai-picture')
  try {
    // the add menu is where a picture is picked from a file, and a skill attached
    const add = panel.getByRole('button', { name: 'Add', exact: true })
    await add.click()
    await expect(board.getByRole('menuitem', { name: 'Add file' })).toBeVisible()
    await expect(board.getByRole('menuitem', { name: 'Skills' })).toBeVisible()
    await board.screenshot({ path: screenshotPath(`${name}-add-menu`) })
    await add.click()
    await paste(300, 200, 'sketch.png')
    await paste(3000, 1000, 'photo.png')
    await expect(thumbs).toHaveCount(2)
    // it stays off the board, where a paste puts a picture
    await expect(board.locator('[data-shape]')).toHaveCount(3)
    await board.screenshot({ path: screenshotPath(`${name}-composer`) })
    await ask('Redraw this sketch', 1)
    await expect(thumbs).toHaveCount(0)
    await expect(panel.locator('.ai-msg-user .ai-pictures-sent img')).toHaveCount(2)
    await board.screenshot({ path: screenshotPath(`${name}-sent`) })
    const [first] = await sent()
    expect(JSON.parse(first.text).attached).toBe(2)
    // after the picture of the board
    expect(first.images.map((image) => image.mime)).toEqual([
      'image/png',
      'image/png',
      'image/jpeg',
    ])
    const png = Buffer.from(first.images[1].base64, 'base64')
    expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([300, 200])

    await ask('Make it wider', 2)
    const follow = (await sent())[1]
    expect(JSON.parse(follow.text).attachedEarlier).toBe(2)
    expect(follow.images).toHaveLength(3)

    // refused by the endpoint, it is said, not answered as if the picture had been seen
    await launched.app.evaluate(() => {
      ;(globalThis as unknown as { __refuse: boolean }).__refuse = true
    })
    await paste(300, 200, 'sketch.png')
    await expect(thumbs).toHaveCount(1)
    await panel.locator('textarea').fill('And this one?')
    await panel.locator('textarea').press('Enter')
    await expect(panel.getByRole('alert')).toContainText('cannot read images')
    expect(await sent()).toHaveLength(3)
  } finally {
    await closeAndSaveVideo(launched, name)
  }
})
