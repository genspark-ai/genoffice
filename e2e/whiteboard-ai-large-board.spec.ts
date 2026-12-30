import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('on a page with more objects than a request holds, the assistant is sent those on screen', async () => {
  test.setTimeout(180_000)
  const name = 'whiteboard-ai-large-board'
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-ai-large-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-ai-large-user-'))
  const source = join(dir, 'large.board')
  const boxes = Array.from({ length: 260 }, (_, at) => ({
    id: `b${at}`,
    type: 'rectangle' as const,
    x: at * 200,
    y: 0,
    width: 120,
    height: 60,
    color: '#dbeafe',
    text: `Step ${at}`,
  }))
  await writeFile(source, JSON.stringify(onePage(boxes, 'large')))
  await writeFile(
    join(userDataDir, 'ai-settings.json'),
    JSON.stringify({
      provider: 'glm',
      providers: { glm: { apiKey: 'sk-e2e-test', model: 'glm-5.2' } },
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: name,
    openFile: source,
    userDataDir,
  })
  try {
    await launched.app.evaluate(({ ipcMain }) => {
      const g = globalThis as unknown as { __sent: string[] }
      g.__sent = []
      ipcMain.removeHandler('ai:stream')
      ipcMain.handle(
        'ai:stream',
        (event, request: { requestId: string; messages: { text: string }[] }) => {
          g.__sent.push(request.messages[0].text)
          const send = (chunk: object) =>
            event.sender.send('ai:stream-chunk', { requestId: request.requestId, ...chunk })
          send({ type: 'delta', text: '{"answer":"Read.","groups":[]}' })
          send({ type: 'done', stopReason: 'end_turn' })
        },
      )
    })
    const sent = async () => {
      const all = await launched.app.evaluate(
        () => (globalThis as unknown as { __sent: string[] }).__sent,
      )
      return JSON.parse(all.at(-1)!).board as {
        view: { x: number; width: number }
        objects: { text: string }[]
        omitted?: number
      }
    }
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    await expect(board.locator('[data-shape="b0"]')).toBeAttached({ timeout: 30_000 })
    const panel = board.locator('.whiteboard-ai')
    if (await panel.isHidden()) await board.getByRole('button', { name: 'Genspark' }).click()
    const composer = panel.locator('textarea')
    const ask = async (text: string, replies: number) => {
      await composer.fill(text)
      await composer.press('Enter')
      await expect(panel.getByText('Read.')).toHaveCount(replies, { timeout: 20_000 })
    }

    // the page opens on its middle: the list holds what is on screen and the nearest to it,
    // in the order of the page, and says how many it left out
    await ask('What is on screen?', 1)
    const { view, objects, omitted } = await sent()
    expect(objects).toHaveLength(200)
    expect(omitted).toBe(60)
    const listed = objects.map((object) => object.text)
    const onScreen = boxes.filter(
      (box) => box.x + box.width >= view.x && box.x <= view.x + view.width,
    )
    expect(onScreen.length).toBeGreaterThan(0)
    for (const box of onScreen) expect(listed).toContain(box.text)
    expect(listed).not.toContain('Step 0')
    expect(listed).not.toContain('Step 259')
    const steps = listed.map((text) => Number(text.slice(5)))
    expect(steps).toEqual([...steps].sort((a, b) => a - b))
  } finally {
    await closeAndSaveVideo(launched, name)
  }
})
