import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { blankOlePackage, createBlankPptx } from '../packages/pptx-engine/src/index'
import { readPackageObject } from '../packages/compound-file/src/index'
import { launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Insert > Object…: with Display as icon off the object shows its content (a
 * picture of the file's first page, drawn by the file's own editor here) and
 * is redrawn when its file comes back edited; with it on the object is an
 * icon. Any other file goes in as a Package object, except programs, and what
 * its app saves goes back into the object.
 */

const pick = { timeout: 20_000 }
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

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

async function xlsx(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await blankOlePackage('xlsx'))
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const row = (r: number, cells: string[]) =>
    `<row r="${r}">${cells
      .map((text, i) => `<c r="${'ABC'[i]}${r}" t="inlineStr"><is><t>${text}</t></is></c>`)
      .join('')}</row>`
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${main}"><sheetData>` +
      row(1, ['Region', 'Q1', 'Q2']) +
      row(2, ['North', '120', '135']) +
      '</sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'uint8array' })
}

interface Opened {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(name: string): Promise<Opened> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-object-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, await createBlankPptx())
  const launched = await launchShell({ onboardingSeen: true, videoDir: name, openFile: pptx })
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  await launched.app.evaluate(({ dialog, shell }) => {
    const scope = globalThis as { __pick?: string; __opened?: string[]; __asked?: string[] }
    scope.__opened = []
    scope.__asked = []
    dialog.showOpenDialog = (async () =>
      scope.__pick
        ? { canceled: false, filePaths: [scope.__pick] }
        : { canceled: true, filePaths: [] }) as typeof dialog.showOpenDialog
    dialog.showMessageBox = (async (...args: unknown[]) => {
      scope.__asked!.push((args.at(-1) as { message: string }).message)
      return { response: 0, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
    shell.openPath = async (path: string) => {
      scope.__opened!.push(path)
      return ''
    }
  })
  return { launched, app: launched.app, page, dir, pptx }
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

/** Insert > Object… > From File… with `file` as what the user picks */
async function insertFromFile(o: Opened, file: string, asIcon: boolean): Promise<void> {
  await o.app.evaluate((_electron, file) => {
    ;(globalThis as { __pick?: string }).__pick = file
  }, file)
  expect(await clickMenu(o.app, ['Insert', 'Object…'])).toBe('clicked')
  const dialog = o.page.getByRole('dialog', { name: 'Insert Object' })
  await expect(dialog).toBeVisible(pick)
  const box = dialog.getByRole('checkbox', { name: 'Display as icon' })
  // as PowerPoint opens it: content, not an icon
  await expect(box).not.toBeChecked()
  if (asIcon) await box.check()
  await dialog.getByRole('button', { name: 'From File…' }).click()
  await expect(dialog).toHaveCount(0)
}

interface Frame {
  tag: string
  cx: number
  cy: number
  image: string
}

/** the OLE objects of the saved first slide, in order */
async function savedObjects(o: Opened): Promise<Frame[]> {
  expect((await o.page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(o.pptx))
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
  return xml
    .split('<p:graphicFrame>')
    .slice(1)
    .filter((frame) => frame.includes('<p:oleObj'))
    .map((frame) => {
      const ext = /<p:xfrm>.*?<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(frame)!
      const rId = /<a:blip r:embed="([^"]+)"/.exec(frame)![1]!
      return {
        tag: /<p:oleObj [^>]*>/.exec(frame)![0],
        cx: Number(ext[1]),
        cy: Number(ext[2]),
        image: new RegExp(`Id="${rId}"[^>]* Target="([^"]+)"`).exec(rels)![1]!,
      }
    })
}

const oleCount = (page: Page): Promise<number> =>
  page.evaluate(
    async () =>
      ((await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []).filter(
        (n) => (n as { ole?: boolean }).ole,
      ).length,
  )

test('Insert > Object shows a document as its content, redraws it when the file comes back, and keeps the icon when asked', async () => {
  test.setTimeout(240_000)
  const o = await openDeck('slides-object-content')
  try {
    const file = join(o.dir, 'report.docx')
    await writeFile(file, await docx(2))
    await insertFromFile(o, file, false)
    await expect.poll(() => oleCount(o.page), { timeout: 90_000 }).toBe(1)
    const [shown] = await savedObjects(o)
    expect(shown!.tag).not.toContain('showAsIcon')
    expect(shown!.tag).toContain('progId="Word.Document.12"')
    // the frame is the picture at its own size: two short lines, far wider than tall
    expect(shown!.tag).toContain(`imgW="${shown!.cx}" imgH="${shown!.cy}"`)
    expect(shown!.cx).toBeGreaterThan(shown!.cy * 1.5)

    // opened in its app, which saves a longer document: the picture follows at the same scale
    const node = await o.page.evaluate(
      async () => (await window.slidesApi.getRenderSlides())![0]!.nodes[0]!.sourceId,
    )
    const labels = { ask: '', warn: '', open: '', cancel: '', missing: '', blocked: '' }
    expect(
      await o.page.evaluate(([id, l]) => window.slidesApi.openObject(0, id, l), [
        node,
        labels,
      ] as const),
    ).toBe(true)
    const opened = () => o.app.evaluate(() => (globalThis as { __opened?: string[] }).__opened!)
    await expect.poll(opened, pick).toHaveLength(1)
    await writeFile((await opened())[0]!, await docx(12))
    await expect
      .poll(async () => (await savedObjects(o))[0]!.cy, { timeout: 90_000 })
      .toBeGreaterThan(shown!.cy * 2)
    const redrawn = (await savedObjects(o))[0]!
    expect(redrawn.image).not.toBe(shown!.image)
    expect(redrawn.tag).not.toContain('showAsIcon')
    expect(redrawn.tag).toContain(`imgH="${redrawn.cy}"`)
    const zip = await JSZip.loadAsync(await readFile(o.pptx))
    expect(Object.keys(zip.files).filter((n) => /^ppt\/media\/.+/.test(n))).toHaveLength(1)

    // one undo takes the picture and the file back together
    expect(await clickMenu(o.app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(async () => (await savedObjects(o))[0]!.cy, pick).toBe(shown!.cy)

    // Display as icon: the same file as an icon
    await insertFromFile(o, file, true)
    await expect.poll(() => oleCount(o.page), pick).toBe(2)
    const icon = (await savedObjects(o))[1]!
    expect(icon.tag).toContain('showAsIcon="1"')

    // the copies drawn from never show up as documents of the user
    const recent = await readFile(join(o.launched.userDataDir, 'recent.json'), 'utf8').catch(
      () => '',
    )
    expect(recent).not.toContain('object-preview')
    expect(await o.app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().length)).toBe(
      1,
    )
  } finally {
    await finish(o)
  }
})

test('Insert > Object shows a worksheet and a presentation as content', async () => {
  test.setTimeout(240_000)
  const o = await openDeck('slides-object-content-kinds')
  try {
    const sheet = join(o.dir, 'numbers.xlsx')
    await writeFile(sheet, await xlsx())
    await insertFromFile(o, sheet, false)
    await expect.poll(() => oleCount(o.page), { timeout: 90_000 }).toBe(1)
    const deck = join(o.dir, 'inner.pptx')
    await writeFile(deck, await createBlankPptx())
    await insertFromFile(o, deck, false)
    await expect.poll(() => oleCount(o.page), { timeout: 90_000 }).toBe(2)

    const [cells, slide] = await savedObjects(o)
    expect(cells!.tag).not.toContain('showAsIcon')
    expect(cells!.tag).toContain('progId="Excel.Sheet.12"')
    expect(cells!.cx).toBeGreaterThan(cells!.cy)
    // a slide keeps its shape and comes in at half its size
    expect(slide!.tag).not.toContain('showAsIcon')
    expect(slide!.tag).toContain('progId="PowerPoint.Show.12"')
    const [imgW, imgH] = [/imgW="(\d+)"/, /imgH="(\d+)"/].map((re) =>
      Number(re.exec(slide!.tag)![1]),
    )
    expect(slide!.cx / slide!.cy).toBeCloseTo(imgW! / imgH!, 2)
    expect(slide!.cx).toBeCloseTo(imgW! / 2, -2)
  } finally {
    await finish(o)
  }
})

test('Insert > Object embeds any other file as a Package object that opens after a yes, and turns a script away', async () => {
  test.setTimeout(180_000)
  const o = await openDeck('slides-object-package')
  try {
    const script = join(o.dir, 'run.sh')
    await writeFile(script, 'echo hi\n')
    await insertFromFile(o, script, false)
    await expect(o.page.getByText('Programs and scripts cannot be embedded')).toBeVisible(pick)
    expect(await oleCount(o.page)).toBe(0)

    const notes = join(o.dir, 'notes.txt')
    await writeFile(notes, 'plain notes in a package')
    await insertFromFile(o, notes, false)
    await expect.poll(() => oleCount(o.page), pick).toBe(1)
    const [object] = await savedObjects(o)
    expect(object!.tag).toContain('showAsIcon="1"')
    expect(object!.tag).toContain('progId="Package"')
    const zip = await JSZip.loadAsync(await readFile(o.pptx))
    expect(zip.file('ppt/embeddings/oleObject.bin')).not.toBeNull()

    const node = await o.page.evaluate(
      async () => (await window.slidesApi.getRenderSlides())![0]!.nodes[0]!.sourceId,
    )
    const labels = {
      ask: 'Open {name}?',
      warn: '',
      open: 'Open',
      cancel: 'Cancel',
      missing: '',
      blocked: '',
    }
    expect(
      await o.page.evaluate(([id, l]) => window.slidesApi.openObject(0, id, l), [
        node,
        labels,
      ] as const),
    ).toBe(true)
    expect(await o.app.evaluate(() => (globalThis as { __asked?: string[] }).__asked)).toEqual([
      'Open notes.txt?',
    ])
    const opened = await o.app.evaluate(() => (globalThis as { __opened?: string[] }).__opened!)
    expect(opened).toHaveLength(1)
    expect(opened[0]!.endsWith('notes.txt')).toBe(true)
    expect(await readFile(opened[0]!, 'utf8')).toBe('plain notes in a package')

    // saved in its app: the file goes back into the object, whose icon stays
    const packed = async () => {
      const [frame] = await savedObjects(o)
      const saved = await JSZip.loadAsync(await readFile(o.pptx))
      const bin = await saved.file('ppt/embeddings/oleObject.bin')!.async('uint8array')
      const file = readPackageObject(bin, 1 << 20)
      return {
        name: file?.fileName,
        text: Buffer.from(file?.data ?? []).toString('utf8'),
        tag: frame!.tag,
        image: frame!.image,
      }
    }
    const edited = 'notes after an edit, longer than they were'
    await writeFile(opened[0]!, edited)
    await expect.poll(async () => (await packed()).text, { timeout: 30_000 }).toBe(edited)
    expect(await packed()).toEqual({
      name: 'notes.txt',
      text: edited,
      tag: object!.tag,
      image: object!.image,
    })
    expect(await oleCount(o.page)).toBe(1)
    // one undo takes the edit out and leaves the object
    expect(await clickMenu(o.app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(async () => (await packed()).text, pick).toBe('plain notes in a package')
    expect(await oleCount(o.page)).toBe(1)
  } finally {
    await finish(o)
  }
})
