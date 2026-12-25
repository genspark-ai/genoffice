import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations, revealInGroup } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Transitions > Sound: a WAV picked through Other Sound… is kept in the deck
 * as PowerPoint keeps it, stays when the transition's kind changes, and plays
 * in the show when the slide comes up.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

const slideXml = (boxes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      `<Relationship Id="rId2" Type="${OFFICE_DOC}/slide" Target="slides/slide2.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    slideXml(box(4, 'Title', 457200) + box(5, 'Button', 3657600) + box(6, 'Answer', 6858000)),
  )
  zip.file('ppt/slides/slide2.xml', slideXml(box(4, 'Next', 457200)))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
): Promise<{ app: ElectronApplication; page: Page }> {
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page }
}

/** clicks an item of the application menu, wherever it is nested under `top` */
const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<string> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === label) return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = find(menu?.submenu?.items ?? [])
      if (!item) return 'missing'
      if (!item.enabled) return 'disabled'
      item.click()
      return 'clicked'
    },
    [top, label] as const,
  )

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page
    .locator('.ribbon-body button:not(.rb-group-fold)')
    .filter({ hasText: label })
    .first()
  const folded = page
    .locator(`.ribbon-body [data-ribbon-group="${group}"] button.rb-group-fold`)
    .first()
  await revealInGroup(control.first(), folded.first())
  return control
}

// six seconds of silence (8 kHz, 8-bit, mono): long enough to still be playing at the end of the show
const SAMPLES = 48_000
const u32 = (n: number): Buffer => {
  const bytes = Buffer.alloc(4)
  bytes.writeUInt32LE(n)
  return bytes
}
const WAV = Buffer.concat([
  Buffer.from('RIFF'),
  u32(36 + SAMPLES),
  Buffer.from('WAVEfmt '),
  u32(16),
  Buffer.from([1, 0, 1, 0]),
  u32(8000),
  u32(8000),
  Buffer.from([1, 0, 8, 0]),
  Buffer.from('data'),
  u32(SAMPLES),
  Buffer.alloc(SAMPLES, 0x80),
])

test('a transition sound is kept in the deck through a change of transition, and plays in the show', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-trans-sound-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const pick = { timeout: 15_000 }

  const { app, page } = await launch(dir, pptx)
  try {
    await page
      .locator('.ribbon-tab')
      .filter({ hasText: /^Transitions$/ })
      .click(pick)
    const sound = page.locator('.rb-trans-timing .gs-dd-btn')
    await expect(sound).toHaveText('[No Sound]')
    await sound.click(pick)
    await expect(page.locator('.gs-dd-pop .gs-dd-item')).toHaveText([
      '[No Sound]',
      '[Stop Previous Sound]',
      'Other Sound…',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-transition-sound-menu.png' })
    await page.keyboard.press('Escape')

    // Other Sound… opens the system file dialog; the file it would return is given here
    expect(
      await page.evaluate(
        (wavBase64) =>
          window.slidesApi.setTransitionSound({
            slideIndex: 0,
            sound: { name: 'applause.wav', wavBase64 },
          }),
        WAV.toString('base64'),
      ),
    ).toBe(true)
    // the tab re-reads the slide after an edit made through it
    await (await ribbonControl(page, 'transGallery', /^Push$/)).click(pick)
    // a built-in sound the deck carries goes by PowerPoint's name
    await expect(sound).toHaveText('Applause')
    await sound.click(pick)
    await expect(page.locator('.gs-dd-pop .gs-dd-item')).toHaveText([
      'Applause',
      '[No Sound]',
      '[Stop Previous Sound]',
      'Other Sound…',
      'Loop Until Next Sound',
    ])
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Loop Until Next Sound' }).click(pick)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getTransitionInfo(0)).sound))
      .toEqual({ kind: 'file', name: 'applause.wav', loop: true })
    await sound.click(pick)
    // the tick is a drawn check beside the name, not a character in it
    const loop = page.locator('.gs-dd-pop .gs-dd-item').last()
    await expect(loop).toHaveText('Loop Until Next Sound')
    await expect(loop.locator('.rb-menu-check')).toHaveCount(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-transition-sound-loop.png' })
    await page.keyboard.press('Escape')

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const embed =
      /<p:push\b[^>]*\/><p:sndAc><p:stSnd loop="1"><p:snd r:embed="(rId\d+)" name="applause\.wav"\/><\/p:stSnd><\/p:sndAc>/.exec(
        xml,
      )
    expect(embed).not.toBeNull()
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    const part = new RegExp(
      `Id="${embed![1]}" Type="[^"]*/relationships/audio" Target="\\.\\./media/(audio\\d+\\.wav)"`,
    ).exec(rels)
    expect(part).not.toBeNull()
    expect(Buffer.from(await zip.file(`ppt/media/${part![1]}`)!.async('uint8array'))).toEqual(WAV)
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      '<Default Extension="wav" ContentType="audio/x-wav"/>',
    )

    await page.evaluate(() => {
      const played: string[] = []
      const scope = window as unknown as { __played: string[]; __sound?: HTMLMediaElement }
      scope.__played = played
      const play = HTMLMediaElement.prototype.play
      HTMLMediaElement.prototype.play = function (this: HTMLMediaElement) {
        played.push(this.src.slice(0, 22))
        scope.__sound = this
        return play.call(this)
      }
    })
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 2', { timeout: 15_000 })
    await expect
      .poll(() => page.evaluate(() => (window as unknown as { __played: string[] }).__played))
      .toEqual(['data:audio/wav;base64,'])
    const soundPaused = () =>
      page.evaluate(() => (window as unknown as { __sound?: HTMLMediaElement }).__sound?.paused)
    await expect.poll(soundPaused).toBe(false)
    // it runs on over the next slide, and stops with the show's last slide
    await page.keyboard.press('ArrowRight')
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('2 / 2')
    expect(await soundPaused()).toBe(false)
    await page.keyboard.press('ArrowRight')
    await expect(page.locator('.slideshow .ss-end')).toBeVisible()
    await expect.poll(soundPaused).toBe(true)
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)

    // the show was left on its last slide, which is now the one being edited
    await expect(page.locator('.thumb').nth(1)).toHaveClass(/active/)
    await sound.click(pick)
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: '[Stop Previous Sound]' }).click(pick)
    await expect(sound).toHaveText('[Stop Previous Sound]')
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getTransitionInfo(1)).sound))
      .toEqual({ kind: 'stop' })
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
