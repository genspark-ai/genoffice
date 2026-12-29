import { test, expect, type Locator, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'

/**
 * A split button lights only the half under the pointer, each half with its own
 * rounded corners, and nothing moves. With its menu open the arrow keeps the
 * pressed colour. A half that cannot run never greys the other: the button stays
 * whole and leads to its menu.
 */

const CLEAR = 'rgba(0, 0, 0, 0)'

interface Split {
  /** the painted halves */
  main: string
  arrow: string
}

const look = (half: Locator) =>
  half.evaluate((el) => {
    const s = getComputedStyle(el)
    const r = el.getBoundingClientRect()
    return { bg: s.backgroundColor, radius: s.borderRadius, box: [r.x, r.y, r.width, r.height] }
  })

async function expectHalves(page: Page, split: Split): Promise<void> {
  const main = page.locator(split.main).first()
  await expect(page.locator(split.arrow).first()).toBeAttached()
  const arrow = await reveal(page.locator(split.arrow))
  const both = async () => ({ main: await look(main), arrow: await look(arrow) })
  const bg = (half: Locator) => expect.poll(async () => (await look(half)).bg)

  await page.mouse.move(2, 500)
  await bg(main).toBe(CLEAR)
  await bg(arrow).toBe(CLEAR)
  const rest = await both()

  await main.hover()
  await bg(main).not.toBe(CLEAR)
  await bg(arrow).toBe(CLEAR)
  const onMain = await both()

  await arrow.hover()
  await bg(arrow).not.toBe(CLEAR)
  await bg(main).toBe(CLEAR)
  await page.waitForTimeout(250)
  const onArrow = await both()

  for (const state of [onMain, onArrow]) {
    expect(state.main.box).toEqual(rest.main.box)
    expect(state.arrow.box).toEqual(rest.arrow.box)
    expect(state.main.radius).toBe('5px')
    expect(state.arrow.radius).toBe('5px')
  }

  await arrow.click()
  await page.mouse.move(2, 500)
  await bg(main).toBe(CLEAR)
  await bg(arrow).not.toBe(onArrow.arrow.bg)
  await bg(arrow).not.toBe(CLEAR)
  await main.hover()
  await bg(main).not.toBe(CLEAR)
  await arrow.click()
}

const caretSplit = (box: string): Split => ({
  main: `${box} .rb-big .rb-big-icon`,
  arrow: `${box} > .rb-big-split-caret`,
})

const EDITORS: { id: string; card: string; splits: Split[] }[] = [
  {
    id: 'docs',
    card: 'AI Docs',
    splits: [
      caretSplit('.rb-big-split:has([data-testid="ribbon-paste-menu"])'),
      {
        main: '.rb-split-wrap > .rb-icon[aria-label*="nderline"]',
        arrow: '.rb-split-wrap:has(> .rb-icon[aria-label*="nderline"]) > .rb-caret',
      },
    ],
  },
  {
    id: 'sheets',
    card: 'AI Sheets',
    splits: [
      {
        main: '.split-large:not(.ai-split) .split-large-main',
        arrow: '.split-large:not(.ai-split) .split-large-caret',
      },
      { main: '.split-tool .color-tool', arrow: '.split-tool .color-tool-caret' },
    ],
  },
  {
    id: 'slides',
    card: 'AI Slides',
    splits: [
      {
        main: '.rb-split:has([data-tip*="ayout"]) .rb-split-main',
        arrow: '.rb-split .rb-caret-hit[data-tip*="ayout"]',
      },
    ],
  },
  { id: 'html', card: 'AI HTML', splits: [caretSplit('.rb-big-split:not(.rb-ai-split)')] },
]

for (const { id, card, splits } of EDITORS) {
  test(`${id}: only the half under the pointer lights up`, async () => {
    const launched = await launchShell({ onboardingSeen: true, videoDir: `split-halves-${id}` })
    try {
      await launched.page.locator('.quick-card', { hasText: card }).click()
      const page = await waitForPageWithUrl(launched.app, `://${id}/`)
      for (const split of splits) await expectHalves(page, split)
    } finally {
      await closeAndSaveVideo(launched, `split-halves-${id}`)
    }
  })
}

for (const id of ['pdf', 'markdown'] as const) {
  test(`${id}: only the half under the pointer lights up`, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-split-halves-'))
    const openFile = join(dir, id === 'pdf' ? 'blank.pdf' : 'note.md')
    if (id === 'pdf') {
      const blank = await PDFDocument.create()
      blank.addPage([612, 792])
      await writeFile(openFile, await blank.save({ useObjectStreams: false }))
    } else {
      await writeFile(openFile, '# Note\n\ntext\n')
    }
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `split-halves-${id}`,
      openFile,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, `://${id}/`)
      await expectHalves(page, caretSplit(id === 'pdf' ? '.rb-highlight-split' : '.rb-ai-split'))
    } finally {
      await closeAndSaveVideo(launched, `split-halves-${id}`)
    }
  })
}

test('docs: in a header the list arrows open their gallery with the picks greyed', async () => {
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'split-halves-header' })
  try {
    await launched.page.locator('.quick-card', { hasText: 'AI Docs' }).click()
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const sheet = page.locator('.doc-page').first()
    await sheet.dblclick({ position: { x: 300, y: 45 } })
    await page.keyboard.type('Header')
    await page.locator('.ribbon-tab', { hasText: /^Home$/ }).click()

    for (const name of ['Bullets', 'Numbering']) {
      const arrow = await reveal(page.locator(`.rb-split-wrap > .rb-caret[aria-label="${name}"]`))
      const main = arrow.locator('xpath=preceding-sibling::*[contains(@class,"rb-icon")]')
      await expect(arrow).toBeEnabled()
      await expect(arrow).toHaveCSS('opacity', '1')
      await arrow.click()
      const picks = page.locator('.list-gallery button')
      await expect(picks.first()).toBeVisible()
      await expect(page.locator('.list-gallery button:not(:disabled)')).toHaveCount(0)
      await arrow.click()
      await expect(picks).toHaveCount(0)
      // the main half still makes the list, in the header
      await main.click()
      await expect(main).toHaveClass(/active/)
      await main.click()
      await expect(main).not.toHaveClass(/active/)
    }
  } finally {
    await closeAndSaveVideo(launched, 'split-halves-header')
  }
})

test('slides: with no animation to play, Preview opens its menu', async () => {
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'split-halves-preview' })
  try {
    await launched.page.locator('.quick-card', { hasText: 'AI Slides' }).click()
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await page.locator('.ribbon-tab', { hasText: /^Animations$/ }).click()
    const preview = await reveal(page.locator('.rb-big.rb-split', { hasText: 'Preview' }))
    const auto = page.getByText('AutoPreview', { exact: true })
    await expect(preview).toBeEnabled()
    await expect(preview).toHaveAttribute('aria-expanded', 'false')

    await preview.locator('.rb-split-main').click()
    await expect(auto).toBeVisible()
    await expect(preview).toHaveAttribute('aria-expanded', 'true')
    await preview.locator('.rb-split-main').click()
    await expect(auto).toHaveCount(0)

    await preview.focus()
    await page.keyboard.press('Enter')
    await expect(auto).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched, 'split-halves-preview')
  }
})
