import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const box = (id: string, type: string, text: string, width = 160) => ({
  id,
  type,
  x: 100,
  y: 100,
  width,
  height: 100,
  color: '#bfdbfe',
  text,
})

async function closeAi(board: Page) {
  const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
  if (await ai.count()) await ai.click()
}

// the bytes of the next file the board offers to download
async function downloaded(board: Page, start: () => Promise<void>): Promise<Buffer> {
  await board.evaluate(() => {
    const held = window as unknown as { __saved?: Promise<number[]> }
    held.__saved = new Promise((resolve) => {
      const click = HTMLAnchorElement.prototype.click
      const made = URL.createObjectURL
      let file: Blob | undefined
      URL.createObjectURL = (source: Blob | MediaSource) => {
        if (source instanceof Blob) file = source
        return made.call(URL, source)
      }
      HTMLAnchorElement.prototype.click = function (this: HTMLAnchorElement) {
        if (!this.download || !file) return click.call(this)
        HTMLAnchorElement.prototype.click = click
        URL.createObjectURL = made
        void file.arrayBuffer().then((bytes) => resolve([...new Uint8Array(bytes)]))
      }
    })
  })
  await start()
  const bytes = await board.evaluate(
    () => (window as unknown as { __saved: Promise<number[]> }).__saved,
  )
  return Buffer.from(bytes)
}

const sheets = (pdf: Buffer) => {
  const text = pdf.toString('latin1')
  expect(text.startsWith('%PDF')).toBe(true)
  return [...text.matchAll(/\/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]/g)].map((box) => [
    Math.round(Number(box[1])),
    Math.round(Number(box[2])),
  ])
}

test('a PDF of a board has a sheet for each page, and a presentation turns its pages', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-export-'))
  const source = join(dir, 'export.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'export',
      pages: [
        { id: 'p1', shapes: [box('a', 'rectangle', 'First')] },
        { id: 'p2', shapes: [] },
        { id: 'p3', shapes: [box('b', 'ellipse', 'Third', 900), box('c', 'rectangle', 'More')] },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages-export',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    await expect(tabs).toHaveCount(3)
    await closeAi(board)

    // every page with something on it, each sheet the size of its own picture
    const all = await downloaded(board, async () => {
      await board.locator('button[aria-label="Export board"]').click()
      await board.getByRole('button', { name: 'Export PDF' }).click()
    })
    const sizes = sheets(all)
    expect(sizes).toHaveLength(2)
    expect(sizes[1]![0]).toBeGreaterThan(sizes[0]![0]!)
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')

    // the selection alone is one sheet
    await shapes.first().click()
    const one = await downloaded(board, async () => {
      await board.locator('button[aria-label="Export board"]').click()
      await board.locator('.setting-row input[type="checkbox"]').check()
      await board.getByRole('button', { name: 'Export PDF' }).click()
    })
    expect(sheets(one)).toHaveLength(1)

    // the view the page has before presenting, zoomed away from the fit
    const zoom = board.locator('.board-status .zoom-label:not(.page-label)')
    await board.getByRole('button', { name: 'Zoom in' }).click()
    const before = await zoom.textContent()
    await board.getByRole('button', { name: 'Presentation' }).click()
    const bar = board.locator('.presentation-bar')
    await expect(bar.locator('.presentation-page')).toHaveText('1 / 3')
    await expect(bar.getByRole('button', { name: 'Previous page' })).toBeDisabled()
    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ArrowRight')
    await expect(bar.locator('.presentation-page')).toHaveText('2 / 3')
    await expect(shapes).toHaveCount(0)
    await bar.getByRole('button', { name: 'Next page' }).click()
    await expect(bar.locator('.presentation-page')).toHaveText('3 / 3')
    // with the focus left on the button, Shift+Space still goes back
    await board.keyboard.press('ArrowLeft')
    await bar.getByRole('button', { name: 'Next page' }).focus()
    await board.keyboard.press('Shift+Space')
    await expect(bar.locator('.presentation-page')).toHaveText('1 / 3')
    await bar.getByRole('button', { name: 'Next page' }).click()
    await bar.getByRole('button', { name: 'Next page' }).click()
    await expect(bar.locator('.presentation-page')).toHaveText('3 / 3')
    await expect(shapes).toHaveCount(2)
    await expect(bar.getByRole('button', { name: 'Next page' })).toBeDisabled()
    await board.keyboard.press('ArrowLeft')
    await expect(bar.locator('.presentation-page')).toHaveText('2 / 3')
    // a chord is not a page turn, and Shift+Space goes back
    await board.keyboard.press('Alt+ArrowRight')
    await board.keyboard.press('Control+ArrowLeft')
    await expect(bar.locator('.presentation-page')).toHaveText('2 / 3')
    await board.keyboard.press('Shift+Space')
    await expect(bar.locator('.presentation-page')).toHaveText('1 / 3')
    await board.keyboard.press('Space')
    await expect(bar.locator('.presentation-page')).toHaveText('2 / 3')

    await bar.getByRole('button', { name: 'Exit presentation' }).click()
    await expect(bar).toHaveCount(0)
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    // presenting changed no view: the first page is as it was left
    await tabs.nth(0).click()
    await expect(zoom).toHaveText(before!)

    // with nothing left on any page, the PDF is still a sheet
    for (const at of [2, 0]) {
      await tabs.nth(at).click()
      await board.locator('svg.board-surface, .workspace svg').first().focus()
      await board.keyboard.press('ControlOrMeta+a')
      await board.keyboard.press('Delete')
      await expect(shapes).toHaveCount(0)
    }
    const blank = await downloaded(board, async () => {
      await board.locator('button[aria-label="Export board"]').click()
      await board.getByRole('button', { name: 'Export PDF' }).click()
    })
    expect(sheets(blank)).toHaveLength(1)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages-export')
  }
})
