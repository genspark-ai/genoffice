import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import {
  addOleObject,
  blankOlePackage,
  createBlankPptx,
  openPptx,
  savePptx,
  solidPng,
} from '../packages/pptx-engine/src/index'
import { launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * An embedded document that is a member of a group inside a group, as another
 * application groups one: a double-click on it opens its file as it does for an
 * object on the slide, and what its app saves comes back into the member — its
 * file and its picture, in one undo step, with the shape beside it left as it was.
 */

const pick = { timeout: 20_000 }
const SLIDE = 'ppt/slides/slide1.xml'
const PART = 'ppt/embeddings/Microsoft_Word_Document.docx'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const BOX = { x: 3000000, y: 1500000, cx: 2000000, cy: 1000000 }
const FRAME = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/
const NOTE =
  '<p:sp><p:nvSpPr><p:cNvPr id="51" name="Note"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="1000000" cy="500000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>kept</a:t></a:r></a:p></p:txBody></p:sp>'

const group = (id: number, [x, y, cx, cy]: number[], members: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>` +
  `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></p:grpSpPr>${members}</p:grpSp>`

/** a document of `lines` short paragraphs */
async function docx(lines: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await blankOlePackage('docx'))
  const paragraphs = Array.from(
    { length: lines },
    (_, i) => `<w:p><w:r><w:t>Embedded line ${i + 1}</w:t></w:r></w:p>`,
  ).join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${paragraphs}` +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
  )
  return zip.generateAsync({ type: 'uint8array' })
}

/** The deck: the document shown as content, in a group of its own inside a group that also holds a shape. */
async function buildDeck(file: Uint8Array): Promise<{ bytes: Uint8Array; size: [number, number] }> {
  const opened = await openPptx(await createBlankPptx())
  addOleObject(opened, 0, {
    bytes: file,
    ext: 'docx',
    icon: solidPng(8, 4, [120, 140, 160]),
    offset: BOX,
    content: { cx: BOX.cx, cy: BOX.cy },
  })
  const { cx, cy } = opened.deck.size
  const zip = await JSZip.loadAsync(await savePptx(opened))
  const xml = await zip.file(SLIDE)!.async('string')
  const inner = [BOX.x, BOX.y, BOX.cx, BOX.cy]
  const wrapped = xml.replace(FRAME, (frame) =>
    group(50, [500000, 500000, 4500000, 2000000], NOTE + group(52, inner, frame)),
  )
  expect(wrapped).not.toBe(xml)
  zip.file(SLIDE, wrapped)
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), size: [cx, cy] }
}

interface Opened {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
  size: [number, number]
}

async function openDeck(file: Uint8Array): Promise<Opened> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-group-object-'))
  const pptx = join(dir, 'deck.pptx')
  const deck = await buildDeck(file)
  await writeFile(pptx, deck.bytes)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-group-member-object',
    openFile: pptx,
  })
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  // the deck is open once its group is drawn
  await expect
    .poll(
      () =>
        page.evaluate(
          async () =>
            ((await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []).filter(
              (n) => n.type === 'group',
            ).length,
        ),
      pick,
    )
    .toBe(1)
  await launched.app.evaluate(({ shell }) => {
    const scope = globalThis as { __opened?: string[] }
    scope.__opened = []
    shell.openPath = async (path: string) => {
      scope.__opened!.push(path)
      return ''
    }
  })
  return { launched, app: launched.app, page, dir, pptx, size: deck.size }
}

async function finish({ launched, dir }: Opened): Promise<void> {
  // an unsaved deck asks before closing, and nobody answers
  launched.app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
  await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
}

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

/** a point of the slide, given in EMU, in window coordinates */
async function slidePoint(o: Opened, x: number, y: number): Promise<[number, number]> {
  const r = await o.page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + (x / o.size[0]) * r.w, r.y + (y / o.size[1]) * r.h]
}

interface Saved {
  xml: string
  frame: string
  image: string
  file: Uint8Array
  media: string[]
}

async function saved(o: Opened): Promise<Saved> {
  expect((await o.page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(o.pptx))
  const xml = await zip.file(SLIDE)!.async('string')
  const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
  const frame = FRAME.exec(xml)![0]
  const rId = /<a:blip r:embed="([^"]+)"/.exec(frame)![1]!
  return {
    xml,
    frame,
    image: new RegExp(`Id="${rId}"[^>]* Target="([^"]+)"`).exec(rels)![1]!,
    file: await zip.file(PART)!.async('uint8array'),
    media: Object.keys(zip.files).filter((n) => /^ppt\/media\/.+/.test(n)),
  }
}

const frameSize = (frame: string): [number, number] => {
  const ext = /<p:xfrm>.*?<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(frame)!
  return [Number(ext[1]), Number(ext[2])]
}

test('a double-click opens an embedded document two groups deep, and its saved file and picture come back into the member', async () => {
  test.setTimeout(240_000)
  const original = await docx(2)
  const o = await openDeck(original)
  try {
    const before = await saved(o)
    expect(Buffer.from(before.file).equals(Buffer.from(original))).toBe(true)

    // the first click takes the outer group, the next one the object itself, through its group
    const at = await slidePoint(o, BOX.x + BOX.cx / 2, BOX.y + BOX.cy / 2)
    await o.page.mouse.click(...at)
    await o.page.waitForTimeout(700)
    await o.page.mouse.click(...at)
    await o.page.waitForTimeout(700)
    await o.page.mouse.dblclick(...at)
    const opened = () => o.app.evaluate(() => (globalThis as { __opened?: string[] }).__opened!)
    await expect.poll(opened, pick).toHaveLength(1)
    const copy = (await opened())[0]!
    expect(copy.endsWith('Document.docx')).toBe(true)
    expect(Buffer.from(await readFile(copy)).equals(Buffer.from(original))).toBe(true)

    // its app saves a longer document
    const edited = await docx(12)
    await writeFile(copy, edited)
    await expect
      .poll(async () => (await saved(o)).image, { timeout: 90_000 })
      .not.toBe(before.image)
    const after = await saved(o)
    expect(Buffer.from(after.file).equals(Buffer.from(edited))).toBe(true)
    expect(after.media).toHaveLength(1)
    // still the member of both groups, beside the shape whose bytes are the ones it had
    expect(after.xml).toContain(NOTE)
    expect(after.xml).toMatch(
      /<p:cNvPr id="50" [\s\S]*<p:cNvPr id="52" [\s\S]*<p:graphicFrame>[\s\S]*<\/p:graphicFrame><\/p:grpSp><\/p:grpSp>/,
    )
    // the frame keeps the scale it was shown at (1:1 here), where it stood
    const tag = /<p:oleObj [^>]*>/.exec(after.frame)![0]
    const [cx, cy] = frameSize(after.frame)
    expect(tag).toContain(`imgW="${cx}" imgH="${cy}"`)
    expect([cx, cy]).not.toEqual([BOX.cx, BOX.cy])
    expect(after.frame).toContain(`<p:xfrm><a:off x="${BOX.x}" y="${BOX.y}"/>`)

    // one undo takes the picture and the file back together
    expect(await clickMenu(o.app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(async () => (await saved(o)).image, pick).toBe(before.image)
    const undone = await saved(o)
    expect(Buffer.from(undone.file).equals(Buffer.from(original))).toBe(true)
    expect(undone.frame).toBe(before.frame)
    expect(undone.xml).toContain(NOTE)
  } finally {
    await finish(o)
  }
})
