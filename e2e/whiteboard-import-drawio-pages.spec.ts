import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const sheet = (name: string, texts: string[]) =>
  `<diagram name="${name}"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${texts
    .map(
      (text, index) =>
        `<mxCell id="${name}${index}" value="${text}" vertex="1" parent="1"><mxGeometry x="${index * 200}" y="0" width="120" height="60" as="geometry"/></mxCell>`,
    )
    .join('')}</root></mxGraphModel></diagram>`

test('a draw.io file with several pages comes in as pages of the board', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-drawio-pages-'))
  const empty = join(dir, 'empty.board')
  const drawio = join(dir, 'pages.drawio')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(
    drawio,
    `<mxfile>${sheet('Overview', ['Start', 'End'])}${sheet('Detail', ['Step'])}</mxfile>`,
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-import-drawio-pages',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('.page-tab')
    const canvas = board.locator('svg.canvas')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const pick = async () => {
      await board.getByRole('button', { name: 'More', exact: true }).click()
      const chooser = board.waitForEvent('filechooser')
      await board.getByRole('button', { name: /^Import diagram/ }).click()
      await (await chooser).setFiles(drawio)
    }

    // onto an empty page: the first page fills it and takes its name, the second follows
    await pick()
    await expect(tabs).toHaveText(['Overview', 'Detail'])
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(2)
    await expect(canvas.getByText('Start', { exact: true })).toBeVisible()
    await tabs.nth(1).click()
    await expect(shapes).toHaveCount(1)
    await expect(canvas.getByText('Step', { exact: true })).toBeVisible()

    // onto a page with objects: every page of the file is a page after it, the first one shown
    await pick()
    await expect(tabs).toHaveText(['Overview', 'Detail', 'Overview', 'Detail'])
    await expect(tabs.nth(2)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(2)
    await tabs.nth(1).click()
    await expect(shapes).toHaveCount(1)

    // one step back takes a whole import away, pages and all
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs).toHaveText(['Overview', 'Detail'])
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs).toHaveCount(1)
    await expect(shapes).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-import-drawio-pages')
  }
})
