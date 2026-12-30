/**
 * Shape Fill > Gradient and Shape Outline > Dashes, picked from the ribbon with
 * the mouse: the submenu is on screen, the shape shows what was picked, and the
 * file still holds it after reopening. One of the shapes is inside a group.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'
import {
  docxWith,
  groupParagraph,
  groupShape,
  para,
  saveFromMenu,
  shapeParagraph,
} from './docs-objects-fixture'

const FILL = 'Fill the selected shape with a color'
const OUTLINE = 'Pick the outline color of the selected shape'

const documentXml = async (file: string): Promise<string> => {
  const zip = await JSZip.loadAsync(readFileSync(file))
  return (await zip.file('word/document.xml')?.async('string')) ?? ''
}

interface Style {
  gradient: boolean
  dash: string | null
}

/** gradient and dash of every shape the editor holds, in document order */
const styles = (page: Page): Promise<Style[]> =>
  page.evaluate(() => {
    type Node = { attrs: { textboxes?: Record<string, unknown>[] | null } }
    const { editor } = (
      window as unknown as {
        __aidocs: { editor: { state: { doc: { descendants(f: (n: Node) => void): void } } } }
      }
    ).__aidocs
    const out: Style[] = []
    editor.state.doc.descendants((node) => {
      for (const box of node.attrs.textboxes ?? [])
        out.push({
          gradient: !!box.fillGradient,
          dash: (box.borderDashStyle as string | undefined) ?? null,
        })
    })
    return out
  })

async function pick(page: Page, tip: string, flyout: string, choice: string) {
  const button = page.locator(`[data-ribbon-body] button[data-tip="${tip}"]`)
  await (await reveal(button)).click()
  await page.locator(`[data-flyout="${flyout}"]`).hover()
  const item = page.locator(`[data-flyout="${flyout}"] ${choice}`)
  await expect(item).toBeInViewport({ ratio: 1 })
  await item.click()
  await expect(page.locator(`[data-flyout="${flyout}"]`)).toHaveCount(0)
}

test('gradient and dashes picked for a shape and for one shape of a group are shown, saved and reopened', async () => {
  test.setTimeout(150_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-shape-style-')))
  const docPath = join(dir, 'shapes.docx')
  const outlined = (xml: string) =>
    xml.replaceAll(
      '</a:solidFill></wps:spPr>',
      '</a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>',
    )
  writeFileSync(
    docPath,
    await docxWith(
      para('One') +
        outlined(shapeParagraph(3, 300, 20, 120, 80)) +
        Array.from({ length: 6 }, (_, i) => para(`Line ${i}`)).join('') +
        outlined(
          groupParagraph(
            10,
            [200, 20, 260, 80],
            groupShape(11, [0, 0, 120, 80], '111111') + groupShape(12, [140, 0, 120, 80], '222222'),
          ),
        ) +
        Array.from({ length: 6 }, (_, i) => para(`More ${i}`)).join(''),
    ),
  )
  const plain: Style = { gradient: false, dash: null }
  const want: Style[] = [
    { gradient: true, dash: 'dash' },
    plain,
    { gradient: true, dash: 'lgDash' },
  ]
  let launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-shape-style-menus',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(3, { timeout: 30_000 })
    const tab = page.locator('.ribbon-tab.active')

    await boxes.nth(0).click({ position: { x: 3, y: 3 } })
    await expect(tab).toHaveText('Shape Format')
    await pick(page, FILL, 'gradient', '[data-gradient="light-1"]')
    await expect.poll(async () => (await styles(page))[0].gradient).toBe(true)
    await pick(page, OUTLINE, 'dashes', '[data-dash="dash"]')
    await expect.poll(async () => (await styles(page))[0]).toEqual(want[0])

    // a click takes the pressed shape of the group
    await page.locator('.doc-page > p', { hasText: 'More 5' }).click()
    await expect(tab).not.toHaveText('Shape Format')
    await boxes.nth(2).click()
    // a click on the shape that is selected already keeps it selected for the ribbon
    await page.waitForTimeout(600)
    await boxes.nth(2).click()
    await expect(tab).toHaveText('Shape Format')
    await pick(page, FILL, 'gradient', '[data-gradient="light-2"]')
    await pick(page, OUTLINE, 'dashes', '[data-dash="lgDash"]')
    await expect.poll(() => styles(page)).toEqual(want)

    await saveFromMenu(app)
    await expect
      .poll(async () => ((await documentXml(docPath)).match(/<a:gradFill/g) ?? []).length, {
        timeout: 30_000,
      })
      .toBe(2)
    const xml = await documentXml(docPath)
    expect(xml).toContain('<a:srgbClr val="111111"/>')
    expect(xml).not.toContain('<a:srgbClr val="222222"/>')
  } finally {
    await closeAndSaveVideo(launched, 'docs-shape-style-menus')
  }

  launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-shape-style-menus',
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(3, { timeout: 30_000 })
    expect(await styles(page)).toEqual(want)
  } finally {
    await closeAndSaveVideo(launched, 'docs-shape-style-menus')
    rmSync(dir, { recursive: true, force: true })
  }
})
