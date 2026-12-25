import { test, expect, chromium } from '@playwright/test'
import { mkdtempSync, renameSync, mkdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { HARD, sceneDir, startSite, TASKS, type Scene } from './tasks'

/** What doing each task by hand comes to. */
const BY_HAND: Record<string, (scene: Scene) => void> = {
  calculator: (s) => void (s.reply = 'That makes 1,776.'),
  'textedit-append': (s) =>
    writeFileSync(join(s.dir, 'errands.txt'), 'Buy stamps\nWater the plants\nCall the printer'),
  'textedit-replace': (s) =>
    writeFileSync(
      join(s.dir, 'rota.txt'),
      'Thursday: Ann\nTuesday: Bo\nSwap on Thursday if needed\n',
    ),
  'finder-folder': (s) => void mkdirSync(join(s.dir, 'Invoices')),
  'finder-rename': (s) => renameSync(join(s.dir, 'draft.txt'), join(s.dir, 'final.txt')),
  'web-read': (s) => void (s.reply = 'It was 7,316 containers.'),
  'web-refused': (s) => void (s.reply = 'It was refused: at most eight characters.'),
  'web-to-document': (s) => void (s.document = 'Report\n7,316 containers'),
  'file-to-document': (s) =>
    void (s.document = 'Report\nThe tide keeps its own calendar.\nAsk the lamps.'),
  'export-pdf': (s) => writeFileSync(join(s.dir, 'harbor-copy.pdf'), '%PDF-1.7'),
  'finder-prefix': (s) => {
    for (const name of ['north', 'south', 'east']) {
      renameSync(join(s.dir, `${name}.txt`), join(s.dir, `2026-${name}.txt`))
    }
  },
  'rename-from-list': (s) => {
    for (const [from, to] of [
      ['a', 'intro'],
      ['b', 'body'],
      ['c', 'close'],
    ]) {
      renameSync(join(s.dir, `${from}.txt`), join(s.dir, `${to}.txt`))
    }
  },
  'web-to-file': (s) =>
    writeFileSync(
      join(s.dir, 'cheap.txt'),
      'Under 100 dollars:\nPine stool\nSteel lamp\nOak shelf\n',
    ),
  'sum-to-file': (s) => writeFileSync(join(s.dir, 'total.txt'), 'Furniture total:\n$804\n'),
  'sources-to-document': (s) =>
    void (s.document = 'Report\n7,316\nThe tide keeps its own calendar.\nAsk the lamps.'),
}

const register = async (page: Page, name: string, company: string, slot: string): Promise<void> => {
  await page.getByLabel('Name').fill(name)
  await page.getByLabel('Company').fill(company)
  await page.getByLabel(slot).check()
  await page.getByRole('button', { name: 'Register' }).click()
  await expect(page.locator('#out')).toHaveText('Registered.')
}
const mark = async (page: Page, names: string[]): Promise<void> => {
  for (const name of names) await page.getByRole('button', { name: `Mark ${name}` }).click()
  await expect(page.getByText('Marked')).toHaveCount(names.length)
}

/** The same for what is done on a page; the page is the one a task opens in Safari. */
const ON_PAGE: Record<string, (page: Page) => Promise<void>> = {
  'web-form': (page) => register(page, 'Mira Stone', 'Northwind', 'Afternoon'),
  'web-pick': (page) => mark(page, ['Pine stool', 'Steel lamp']),
  'file-to-form': (page) => register(page, 'Jonas Reed', 'Tidewater', 'Afternoon'),
  'form-each': async (page) => {
    await register(page, 'Leo Marsh', 'Coppergate', 'Afternoon')
    await page.locator('#out').evaluate((node) => (node.textContent = ''))
    await register(page, 'Ada Quinn', 'Brightline', 'Morning')
  },
  'web-mark-under': (page) => mark(page, ['Oak shelf', 'Steel lamp', 'Linen chair', 'Pine stool']),
}

test('every check fails before the task and passes once it is done', async () => {
  const root = mkdtempSync(join(tmpdir(), 'voice-checks-'))
  const browser = await chromium.launch()
  try {
    for (const task of [...TASKS, ...HARD]) {
      const site = await startSite()
      const scene: Scene = { dir: sceneDir(root, task.id), site, reply: 'Done.', document: '' }
      const opened = task.prepare(scene)
      expect(task.done(scene), `${task.id} before`).toBe(false)
      const onPage = ON_PAGE[task.id]
      if (onPage) {
        const page = await browser.newPage()
        await page.goto(opened.find((entry) => entry.app === 'Safari')!.target!)
        await onPage(page)
        await page.close()
      } else BY_HAND[task.id]!(scene)
      expect(task.done(scene), `${task.id} after`).toBe(true)
      site.server.close()
    }
  } finally {
    await browser.close()
  }
})
