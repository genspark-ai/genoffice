import { test, expect, type ElectronApplication } from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { addChart, createBlankPptx, openPptx, savePptx } from '../packages/pptx-engine/src/index'
import { launchShell, waitForPageWithUrl } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * A chart that is a member of a group takes the chart commands where it is: the
 * Chart Design tab opens for it, a layout picked there lands in its chart part in
 * one undo step, and the group around it keeps its bytes.
 */

const pick = { timeout: 20_000 }
const SLIDE = 'ppt/slides/slide1.xml'
const BOX = { x: 3000000, y: 1500000, cx: 4000000, cy: 3000000 }
const FRAME = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/
const GROUP = /<p:grpSp>[\s\S]*<\/p:grpSp>/
const NOTE =
  '<p:sp><p:nvSpPr><p:cNvPr id="51" name="Note"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="1000000" cy="500000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'

const clickMenu = (app: ElectronApplication, path: string[]): Promise<string> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((candidate) => candidate.label === label)
      if (!item) return `missing ${label}`
      items = item.submenu?.items ?? []
    }
    if (!item!.enabled) return 'disabled'
    item!.click()
    return 'clicked'
  }, path)

test('a chart inside a group opens Chart Design, and a layout picked there changes its part and nothing else of the group', async () => {
  test.setTimeout(240_000)
  const made = await openPptx(await createBlankPptx())
  addChart(made, 0, {
    kind: 'bar',
    categories: ['A', 'B'],
    series: [{ name: 'East', values: [1, 2] }],
    offset: BOX,
  })
  const [width, height] = [made.deck.size.cx, made.deck.size.cy]
  const zip = await JSZip.loadAsync(await savePptx(made))
  const source = await zip.file(SLIDE)!.async('string')
  const wrapped = source.replace(
    FRAME,
    (frame) =>
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="50" name="Group 50"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="6500000" cy="4000000"/>' +
      `<a:chOff x="500000" y="500000"/><a:chExt cx="6500000" cy="4000000"/></a:xfrm></p:grpSpPr>${NOTE}${frame}</p:grpSp>`,
  )
  expect(wrapped).not.toBe(source)
  zip.file(SLIDE, wrapped)

  const dir = await mkdtemp(join(tmpdir(), 'genoffice-group-chart-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, await zip.generateAsync({ type: 'uint8array' }))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-group-member-chart',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const groups = () =>
      page.evaluate(
        async () =>
          ((await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []).filter(
            (n) => n.type === 'group',
          ).length,
      )
    await expect.poll(groups, pick).toBe(1)

    const saved = async () => {
      expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
      const file = await JSZip.loadAsync(await readFile(pptx))
      const part = Object.keys(file.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!
      return {
        group: GROUP.exec(await file.file(SLIDE)!.async('string'))![0],
        chart: await file.file(part)!.async('string'),
      }
    }
    const before = await saved()

    const at = await page.evaluate(
      async ([x, y, w, h]) => {
        const slide = (await window.slidesApi.getRenderSlides())?.[0]
        const b = document.querySelector('.stage-wrap .konvajs-content')!.getBoundingClientRect()
        // the stage carries the same bleed ring on every side of the slide
        const k = b.width / (slide!.widthPx + 320)
        return [
          b.x + 160 * k + (x! / w!) * slide!.widthPx * k,
          b.y + 160 * k + (y! / h!) * slide!.heightPx * k,
        ] as [number, number]
      },
      [BOX.x + BOX.cx / 2, BOX.y + 100000, width, height],
    )
    // the first click takes the group, the next one the chart in it
    await page.mouse.click(...at)
    await page.waitForTimeout(700)
    await page.mouse.click(...at)
    const tab = page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })
    await expect(tab).toBeVisible(pick)
    if (!(await tab.getAttribute('class'))?.split(' ').includes('active')) await tab.click()
    await page.locator('.ribbon-body button:visible', { hasText: /^Quick Layout$/ }).click()
    await page
      .locator('.rb-drop.rb-menu button', { hasText: /^✓?Layout 5$/ })
      .first()
      .click()

    await expect.poll(async () => (await saved()).chart, pick).toContain('<c:dTable>')
    expect((await saved()).group).toBe(before.group)
    // the chart is still the selected member, so its tab stays
    await expect(tab).toBeVisible()
    expect(await groups()).toBe(1)

    expect(await clickMenu(launched.app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(async () => (await saved()).chart, pick).toBe(before.chart)
    expect((await saved()).group).toBe(before.group)
  } finally {
    // an unsaved deck asks before closing, and nobody answers
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})
