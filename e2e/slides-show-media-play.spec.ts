import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import {
  addElement,
  addMedia,
  createBlankPptx,
  elementSpid,
  groupElements,
  openPptx,
  savePptx,
  setSlideAnimations,
  type GroupElement,
} from '@genoffice/pptx-engine'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * A deck whose video starts "In Click Sequence" (PowerPoint's default for an inserted
 * video, written as a mediacall playFrom step): the show must show the video paused on
 * entry and the first click must start it — the media call is an animation step, not
 * an entrance effect that hides the shape and eats the click.
 */
async function clickSequenceVideoDeck(grouped = false): Promise<string> {
  const opened = await openPptx(await createBlankPptx())
  const EMU = 914400
  const r = addMedia(opened, 0, {
    kind: 'video',
    bytes: new Uint8Array(await readFile(resolve(__dirname, 'assets/click-sequence-video.mp4'))),
    ext: 'mp4',
    offset: { x: 2 * EMU, y: 1.2 * EMU, cx: 6 * EMU, cy: 3.375 * EMU },
    name: 'Clip',
  })
  if (!r) throw new Error('addMedia failed')
  let slide = opened.deck.slides[0]!
  let spid = elementSpid(slide.elements.find((e) => e.id === r.elementId)!)!
  if (grouped) {
    const card = addElement(slide, {
      kind: 'rect',
      offset: { x: 0.5 * EMU, y: 1.2 * EMU, cx: EMU, cy: EMU },
    })
    const made = groupElements(opened, 0, [r.elementId, card.id])
    if (!made) throw new Error('groupElements failed')
    slide = made.slide
    const group = slide.elements.find((e) => e.id === made.groupId) as GroupElement
    // a member's id is the one the parse kept: its bytes are inside its group's
    spid = Number(group.children.find((c) => c.type === 'picture')!.nvId)
  }
  setSlideAnimations(slide, [
    {
      spid,
      effect: 'mediaPlay',
      trigger: 'onClick',
      durationMs: 0,
      delayMs: 0,
      mediaKind: 'video',
    },
  ])
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-media-show-'))
  const file = join(dir, grouped ? 'click-video-in-group.pptx' : 'click-video.pptx')
  await writeFile(file, await savePptx(opened))
  return file
}

test('click-sequence video plays on the first click of the show', async () => {
  const deck = await clickSequenceVideoDeck()
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-show-media-play',
    openFile: deck,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
    const anims = await page.evaluate(() =>
      (
        window as unknown as { slidesApi: { getAnimations(i: number): Promise<unknown[]> } }
      ).slidesApi.getAnimations(0),
    )
    expect(anims).toMatchObject([{ effect: 'mediaPlay', trigger: 'onClick' }])

    await page.locator('.stage-wrap').click({ position: { x: 5, y: 5 } })
    await page.keyboard.press('F5')
    const video = page.locator('.slideshow video')
    await expect(video).toBeVisible({ timeout: 20_000 })
    expect(await video.evaluate((v: HTMLVideoElement) => v.paused)).toBe(true)

    // First click = the media call step: the video starts and the page does not turn
    await page.locator('.slideshow').click({ position: { x: 8, y: 8 } })
    await expect
      .poll(() => video.evaluate((v: HTMLVideoElement) => !v.paused && v.currentTime > 0), {
        timeout: 10_000,
      })
      .toBe(true)
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 1')
    await page.keyboard.press('Escape')
  } finally {
    await closeAndSaveVideo(launched, 'slides-show-media-play')
  }
})

test('a click-sequence video inside a group plays in the show and a click on it leaves it playing', async () => {
  const deck = await clickSequenceVideoDeck(true)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-show-media-play-in-group',
    openFile: deck,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
    const anims = await page.evaluate(() =>
      (
        window as unknown as { slidesApi: { getAnimations(i: number): Promise<unknown[]> } }
      ).slidesApi.getAnimations(0),
    )
    expect(anims).toMatchObject([{ effect: 'mediaPlay', trigger: 'onClick' }])
    expect(anims[0]).toHaveProperty('groupId')

    await page.locator('.stage-wrap').click({ position: { x: 5, y: 5 } })
    await page.keyboard.press('F5')
    const video = page.locator('.slideshow video')
    await expect(video).toBeVisible({ timeout: 20_000 })
    const paused = () => video.evaluate((v: HTMLVideoElement) => v.paused)
    expect(await paused()).toBe(true)
    // the member stands where it was placed on the 13.333in slide: 2in in, 6in wide
    const [left, width] = await video.evaluate((v: HTMLVideoElement) => {
      const slide = v.offsetParent!.getBoundingClientRect()
      const at = v.getBoundingClientRect()
      return [(at.left - slide.left) / slide.width, at.width / slide.width]
    })
    expect(left).toBeCloseTo(0.15, 2)
    expect(width).toBeCloseTo(0.45, 2)

    await page.locator('.slideshow').click({ position: { x: 8, y: 8 } })
    await expect
      .poll(() => video.evaluate((v: HTMLVideoElement) => !v.paused && v.currentTime > 0), {
        timeout: 10_000,
      })
      .toBe(true)

    // a click on the video is its own: it never pauses a grouped video, and the page does not turn
    await video.click()
    await page.waitForTimeout(300)
    expect(await video.evaluate((v: HTMLVideoElement) => v.paused && !v.ended)).toBe(false)
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 1')
    await page.keyboard.press('Escape')
  } finally {
    await closeAndSaveVideo(launched, 'slides-show-media-play-in-group')
  }
})
