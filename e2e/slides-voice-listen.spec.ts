import { test, expect, _electron as electron } from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import { holdEvaluations } from './helpers'

/**
 * A narration voice can be heard before it is chosen: a row's listen button plays the clip the
 * app carries without picking the voice or closing the list, and the button beside the control
 * plays the chosen voice and stops it when pressed again.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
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
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr/><p:grpSpPr/></p:spTree></p:cSld></p:sld>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

test('a voice is heard from the voice list without choosing it', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-voice-listen-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: {
      ...env,
      GENOFFICE_USER_DATA: join(dir, 'user-data'),
      GENOFFICE_LANG: 'en',
      AI_SEARCH_DISABLE_GSK: '1',
    },
  })
  try {
    holdEvaluations(app)
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    // every clip the page loads, as the audio element reports it
    await page.evaluate(() => {
      const loaded: Array<{ src: string; seconds: number }> = []
      ;(window as unknown as { __clips: typeof loaded }).__clips = loaded
      const play = HTMLMediaElement.prototype.play
      HTMLMediaElement.prototype.play = function (this: HTMLMediaElement) {
        this.addEventListener('loadedmetadata', () =>
          loaded.push({ src: this.src, seconds: this.duration }),
        )
        return play.call(this)
      }
    })

    await page.locator('.ribbon-tab', { hasText: /^Video$/ }).click()
    await page.locator('.rb-video-summary').click()
    const picker = page.locator('.rb-video-settings .gs-dd').first()
    const chosen = picker.locator('.gs-dd-btn')
    await expect(chosen).toHaveAttribute('data-value', '')

    // beside the closed control, by the keyboard too: the voice that is chosen
    const listen = page.locator('.rb-video-settings .narr-voice-picker > .narr-voice-listen')
    await listen.focus()
    await page.keyboard.press('Enter')
    await expect(listen).toHaveAttribute('aria-pressed', 'true')
    await expect(picker.locator('.gs-dd-pop')).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(() => (window as unknown as { __clips: unknown[] }).__clips))
      .toEqual([{ src: expect.stringMatching(/default[^/]*\.ogg$/), seconds: expect.any(Number) }])
    const [clip] = await page.evaluate(
      () => (window as unknown as { __clips: Array<{ seconds: number }> }).__clips,
    )
    expect(clip!.seconds).toBeGreaterThan(1)
    await listen.click()
    await expect(listen).toHaveAttribute('aria-pressed', 'false')

    // from the list: hearing a voice neither picks it nor closes the list
    await chosen.click()
    const row = picker.locator('.gs-dd-item[data-value=""]')
    await row.locator('.narr-voice-listen').click()
    await expect(row.locator('.narr-voice-listen')).toHaveClass(/\bon\b/)
    await expect(picker.locator('.gs-dd-pop')).toBeVisible()
    await expect(chosen).toHaveAttribute('data-value', '')
  } finally {
    await app.close()
    await rm(dir, { recursive: true, force: true })
  }
})
