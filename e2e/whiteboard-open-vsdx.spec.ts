import { test, expect } from '@playwright/test'
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { WhiteboardApi } from '../apps/whiteboard/src/shared/api'
import type { Board } from '../apps/whiteboard/src/shared/board'
import { box, buildVsdx, connect, geometry, shape } from '../packages/vsdx-reader/tests/fixture'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

function drawing(): Promise<Uint8Array> {
  return buildVsdx({
    masters: [
      { id: 1, nameU: 'Decision', shapes: [box(5, 1, 0.5, 2, 1)] },
      { id: 2, nameU: 'Start/End', shapes: [box(5, 1, 0.5, 2, 1)] },
      { id: 3, nameU: 'Dynamic connector', shapes: [shape({ id: 5, cells: { ObjType: 2 } })] },
    ],
    pages: [
      {
        name: 'Flow',
        shapes: [
          box(1, 2, 9, 2, 1, { attrs: { Master: 2 }, text: 'Start' }),
          box(2, 6, 7, 2, 1, { attrs: { Master: 1 }, text: 'Approved?' }),
          box(3, 6, 4, 2, 1, { text: 'Ship', cells: { Angle: Math.PI / 6 } }),
          shape({
            id: 4,
            attrs: { Master: 3 },
            cells: {
              PinX: 4.5,
              PinY: 8.25,
              Width: 3,
              Height: -1.5,
              LocPinX: 1.5,
              LocPinY: -0.75,
              BeginX: 3,
              BeginY: 9,
              EndX: 6,
              EndY: 7.5,
              EndArrow: 4,
            },
            body: geometry([
              ['MoveTo', { X: 0, Y: 0 }],
              ['LineTo', { X: 3, Y: 0 }],
              ['LineTo', { X: 3, Y: -1.5 }],
            ]),
            text: 'next',
          }),
        ],
        connects: [connect(4, 'BeginX', 1), connect(4, 'EndX', 2)],
      },
    ],
  })
}

test('a Visio drawing opens as an unsaved whiteboard of editable objects', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-vsdx-'))
  const source = join(dir, 'approval.vsdx')
  const bytes = await drawing()
  await writeFile(source, bytes)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-open-vsdx',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    // with a file opened at launch the first window is not always the shell
    const shell = await waitForPageWithUrl(launched.app, 'shell/out')
    await expect(board.locator('[data-shape]')).toHaveCount(4)
    await expect(board.locator('[data-shape]', { hasText: 'Start' })).toBeVisible()
    await expect(board.locator('[data-shape]', { hasText: 'Approved?' })).toBeVisible()
    await expect(board.locator('[data-shape]', { hasText: 'next' })).toBeVisible()

    const tab = shell.locator('.tab-bar .tab-item', { hasText: 'approval' })
    await expect(tab.locator('.tab-title')).toHaveText('approval')
    await expect(board.locator('.board-header')).toContainText('Not saved yet')
    await expect(board.locator('.board-header')).not.toContainText('Unsaved changes')
    // the turned box stands at its angle, so nothing was simplified
    await expect(board.locator('.error-banner.notice')).toHaveCount(0)
    await expect(board.locator('[data-shape]', { hasText: 'Ship' })).toHaveAttribute(
      'transform',
      /rotate\(330 /,
    )

    const saved = join(dir, 'out', 'approval.board')
    await mkdir(join(dir, 'out'))
    await launched.app.evaluate(({ dialog }, filePath) => {
      const seen: { path?: string } = {}
      dialog.showSaveDialog = (async (...args: unknown[]) => {
        seen.path = (args[args.length - 1] as { defaultPath?: string }).defaultPath
        return { canceled: false, filePath }
      }) as typeof dialog.showSaveDialog
      ;(globalThis as unknown as { visioSaveDialog: typeof seen }).visioSaveDialog = seen
    }, saved)
    await board.evaluate(() =>
      (window as unknown as { whiteboard: WhiteboardApi }).whiteboard.save(),
    )
    const defaultPath = await launched.app.evaluate(
      () => (globalThis as unknown as { visioSaveDialog: { path?: string } }).visioSaveDialog.path,
    )
    expect(defaultPath).toBe(join(dir, 'approval.board'))
    const written = JSON.parse(await readFile(saved, 'utf8')) as Board
    const byText = (text: string) =>
      written.pages[0].shapes.find((item) => 'text' in item && item.text === text)
    const arrow = written.pages[0].shapes.find((item) => item.type === 'arrow')
    expect(arrow).toMatchObject({
      from: byText('Start')?.id,
      to: byText('Approved?')?.id,
      route: 'elbow',
      label: 'next',
    })
    expect(byText('Start')).toMatchObject({ type: 'rectangle', shape: 'terminator' })
    expect(byText('Approved?')).toMatchObject({ type: 'diamond' })
    expect(Buffer.from(await readFile(source)).equals(Buffer.from(bytes))).toBe(true)
    await expect(tab.locator('.tab-title')).toHaveText('approval.board')
    await expect(board.locator('.board-header')).toContainText('Saved locally')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-open-vsdx')
  }
})

test('a legacy binary Visio file says what to do instead of opening blank', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-vsd-'))
  const source = join(dir, 'legacy.vsdx')
  await writeFile(
    source,
    Buffer.concat([
      Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]),
      Buffer.alloc(1024),
    ]),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-open-vsd',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    await expect(board.locator('.load-error')).toContainText('Could not open whiteboard')
    await expect(board.locator('.load-error')).toContainText('save it as .vsdx')
    await expect(board.locator('.load-error')).not.toContainText('remote method')
    await expect(board.locator('[data-shape]')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-open-vsd')
  }
})

test('a Visio drawing dropped on the window opens, and a dropped .vsd says what to do', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-drop-'))
  const source = join(dir, 'dropped.vsdx')
  await writeFile(source, await drawing())
  const legacy = join(dir, 'old.vsd')
  await writeFile(legacy, Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'whiteboard-drop-vsdx' })
  try {
    const shell = await waitForPageWithUrl(launched.app, 'shell/out')
    await expect(shell.locator('.tab-bar')).toBeVisible()
    await launched.app.evaluate(({ dialog }) => {
      const shown: string[] = []
      dialog.showMessageBox = (async (...args: unknown[]) => {
        shown.push((args[args.length - 1] as { message: string }).message)
        return { response: 0, checkboxChecked: false }
      }) as typeof dialog.showMessageBox
      ;(globalThis as unknown as { visioWarnings: string[] }).visioWarnings = shown
    })
    // a file drag through Chromium's input pipeline, so the preload resolves the paths itself
    const session = await shell.context().newCDPSession(shell)
    const drop = async (files: string[]) => {
      for (const type of ['dragEnter', 'dragOver', 'drop'] as const) {
        await session.send('Input.dispatchDragEvent', {
          type,
          x: 400,
          y: 400,
          data: { items: [], files, dragOperationsMask: 1 },
        })
      }
    }
    await drop([source])
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    await expect(board.locator('[data-shape]')).toHaveCount(4)
    await expect(
      shell.locator('.tab-bar .tab-item', { hasText: 'dropped' }).locator('.tab-title'),
    ).toHaveText('dropped')

    const tabs = await shell.locator('.tab-bar .tab-item').count()
    await drop([legacy])
    await expect
      .poll(() =>
        launched.app.evaluate(
          () => (globalThis as unknown as { visioWarnings: string[] }).visioWarnings,
        ),
      )
      .toEqual([expect.stringContaining('save it as .vsdx')])
    await expect(shell.locator('.tab-bar .tab-item')).toHaveCount(tabs)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-drop-vsdx')
  }
})
