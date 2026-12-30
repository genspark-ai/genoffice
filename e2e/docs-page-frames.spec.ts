import { expect, test } from '@playwright/test'
import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { docxWith } from './docs-objects-fixture'
import { PNG } from 'pngjs'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const frame = (text: string, x = 1800, y = 3000) =>
  `<w:p><w:pPr><w:framePr w:w="2400" w:x="${x}" w:y="${y}"/>` +
  '<w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="360"/>' +
  `</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`

const picture = (top: number, height = 1) =>
  `<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="position:absolute;` +
  `margin-left:90pt;margin-top:${top}pt;z-index:-1;width:120pt;height:${height}pt;` +
  'mso-position-horizontal:absolute;mso-position-horizontal-relative:page;' +
  'mso-position-vertical:absolute;mso-position-vertical-relative:page">' +
  '<v:imagedata r:id="rIdImg"/></v:shape></w:pict>'

test('page frames stay editable and follow their VML grid across a manual page break', async () => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'docs-page-frames-')))
  const userDataDir = join(dir, 'profile')
  mkdirSync(userDataDir)
  const openFile = join(dir, 'grid.docx')
  const grid = `<w:p><w:r>${picture(150)}${picture(190)}<w:br w:type="page"/></w:r></w:p>`
  const section =
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr>'
  writeFileSync(
    openFile,
    await docxWith(
      '<w:p/>' +
        frame('Alpha') +
        frame('Beta') +
        frame('Right', 4800) +
        grid +
        '<w:p/>' +
        frame('Next') +
        section,
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-page-frames',
    openFile,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const live = page.locator('.ProseMirror.doc-page')
    await expect(live.locator('.doc-para-frame')).toHaveCount(4)
    await expect
      .poll(() =>
        live.evaluate((root) => {
          const origin = root.getBoundingClientRect()
          const scale = origin.width / 816
          return Array.from(root.querySelectorAll('.doc-para-frame, .doc-img-wrap'))
            .map((e) => {
              const r = e.getBoundingClientRect()
              return [
                Math.round((r.left - origin.left) / scale),
                Math.round((r.top - origin.top) / scale),
              ]
            })
            .slice(0, 5)
        }),
      )
      .toEqual([
        [120, 200],
        [120, 224],
        [320, 200],
        [120, 200],
        [120, 253],
      ])
    const first = live.locator('.doc-para-frame').first()
    await first.click()
    await page.keyboard.type('x')
    await expect(first).toContainText('x')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(first).toHaveText('Alpha')
    await page.keyboard.press('Shift+Enter')
    const second = live.locator('.doc-para-frame').nth(1)
    await expect
      .poll(() =>
        second.evaluate((el) => {
          const root = el.closest('.ProseMirror')!.getBoundingClientRect()
          return Math.round(((el.getBoundingClientRect().top - root.top) * 816) / root.width)
        }),
      )
      .toBe(248)
    await page.keyboard.press('ControlOrMeta+z')
    await expect(first).toHaveText('Alpha')
    await page.evaluate(() =>
      (window as unknown as { __openPagePreview(): void }).__openPagePreview(),
    )
    const pages = page.locator('.pv-page')
    await expect(pages).toHaveCount(2)
    await expect(pages.first().locator('.doc-para-frame:visible')).toHaveCount(3)
    await expect(pages.first().locator('.doc-img-wrap:visible')).toHaveCount(2)
    await expect(pages.last().locator('.doc-img-wrap:visible')).toHaveCount(0)
    await expect(pages.last().locator('.doc-para-frame:visible')).toHaveText('Next')
    await expect
      .poll(() =>
        pages.last().evaluate((p) => {
          const paper = p.getBoundingClientRect()
          const next = p
            .querySelector('[data-pin-page="1"].doc-para-frame')!
            .getBoundingClientRect()
          return Math.round(((next.top - paper.top) * 816) / paper.width)
        }),
      )
      .toBe(200)
  } finally {
    await closeAndSaveVideo(launched, 'docs-page-frames')
    rmSync(dir, { recursive: true, force: true })
  }
})

test('page-anchored VML pictures sit at their offsets under the frame text (genoffice#3495)', async () => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'docs-page-frames-under-')))
  const userDataDir = join(dir, 'profile')
  mkdirSync(userDataDir)
  const openFile = join(dir, 'under.docx')
  const section =
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr>'
  writeFileSync(
    openFile,
    await docxWith(
      '<w:p/>' +
        frame('Alpha') +
        frame('Beta', 1800, 3800) +
        `<w:p><w:r>${picture(150, 30)}${picture(190, 30)}</w:r></w:p>` +
        section,
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-page-frames-under',
    openFile,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const live = page.locator('.ProseMirror.doc-page')
    await expect(live.locator('.doc-para-frame')).toHaveCount(2)
    const boxes = (selector: string) =>
      live.evaluate((root, sel) => {
        const origin = root.getBoundingClientRect()
        const scale = origin.width / 816
        return Array.from(root.querySelectorAll(sel)).map((e) => {
          const r = e.getBoundingClientRect()
          return [r.left - origin.left, r.top - origin.top, r.width, r.height].map((v) =>
            Math.round(v / scale),
          )
        })
      }, selector)
    await expect
      .poll(() => boxes('.doc-img-wrap'))
      .toEqual([
        [120, 200, 160, 40],
        [120, 253, 160, 40],
      ])
    await expect
      .poll(async () => (await boxes('.doc-para-frame')).map(([x, y]) => [x, y]))
      .toEqual([
        [120, 200],
        [120, 253],
      ])
    for (const text of ['Alpha', 'Beta']) {
      const shot = PNG.sync.read(
        await live.locator('.doc-para-frame', { hasText: text }).screenshot(),
      )
      let ink = 0
      let tint = 0
      for (let i = 0; i < shot.data.length; i += 4) {
        const [r, g, b] = [shot.data[i], shot.data[i + 1], shot.data[i + 2]]
        if (r < 60 && g < 60 && b < 60) ink++
        else if (b > 200 && r < 180 && g < 180) tint++
      }
      // text under the half-transparent picture would be tinted, never this dark
      expect(ink, text).toBeGreaterThan(20)
      expect(tint, text).toBeGreaterThan(shot.data.length / 16)
    }
  } finally {
    await closeAndSaveVideo(launched, 'docs-page-frames-under')
    rmSync(dir, { recursive: true, force: true })
  }
})
