/** The Format Text Effects pane as a test drives it: its sections, fields, lists and galleries. */
import { expect, type Locator, type Page } from '@playwright/test'

export type TextPaneSection = 'presets' | 'fill' | 'outline' | 'shadow' | 'reflection' | 'glow'

const EFFECTS: readonly TextPaneSection[] = ['shadow', 'reflection', 'glow']

export const textPane = (page: Page): Locator => page.locator('.text-format-pane')

/** a section of the pane, its tab shown and the section unfolded */
export async function paneSection(page: Page, id: TextPaneSection): Promise<Locator> {
  const pane = textPane(page)
  await expect(pane).toBeVisible()
  const tab = pane.locator(`[data-tab="${EFFECTS.includes(id) ? 'effects' : 'fill'}"]`)
  if ((await tab.getAttribute('aria-selected')) !== 'true') await tab.click()
  const section = pane.locator(`[data-section="${id}"]`)
  const head = section.locator('.pfp-section-head')
  if ((await head.getAttribute('aria-expanded')) !== 'true') await head.click()
  await expect(section.locator('.pfp-section-body')).toBeVisible()
  return section
}

/** the box a number is typed in, by the name of its row */
export const paneField = (section: Locator, name: string): Locator =>
  section.getByRole('textbox', { name, exact: true })

/** types a number; the field takes it as it is left */
export async function setPaneField(section: Locator, name: string, value: string): Promise<void> {
  const field = paneField(section, name)
  await field.fill(value)
  await field.press('Tab')
}

export const paneColor = (section: Locator): Locator => section.locator('.pfp-color .gs-dd-btn')

/** picks a colour of the palette; `rgb` as in "68, 114, 196" */
export async function pickSwatch(section: Locator, rgb: string): Promise<void> {
  await paneColor(section).click()
  const palette = section.page().locator('.docs-color-pop')
  await palette.locator(`.gcp-swatch[style*="rgb(${rgb})"]`).first().click()
  await expect(palette).toHaveCount(0)
}

/** picks a colour of one's own; the field starts on #4472C4 for automatic text, which is no change */
export async function pickPaneColor(section: Locator, hex: string): Promise<void> {
  await paneColor(section).click()
  const palette = section.page().locator('.docs-color-pop')
  await palette.locator('input[type="color"]').fill(hex)
  await section.page().keyboard.press('Escape')
  await expect(palette).toHaveCount(0)
}

/** opens the gallery of that name; its tiles are radio buttons */
export async function openGallery(section: Locator, name: string): Promise<Locator> {
  await section.getByRole('button', { name, exact: true }).click()
  const tiles = section.getByRole('radiogroup', { name, exact: true }).getByRole('radio')
  await expect(tiles.first()).toBeVisible()
  return tiles
}

export async function closeGallery(section: Locator): Promise<void> {
  await section.page().keyboard.press('Escape')
  await expect(section.locator('.pfp-tile-pop')).toHaveCount(0)
}

/** the tile that is on in a gallery */
export async function pickedTile(section: Locator, name: string): Promise<string | null> {
  const tiles = await openGallery(section, name)
  const on = await tiles.evaluateAll((all) =>
    all.filter((el) => el.ariaChecked === 'true').map((el) => el.getAttribute('aria-label')),
  )
  await closeGallery(section)
  expect(on.length).toBeLessThanOrEqual(1)
  return on[0] ?? null
}

export async function pickTile(section: Locator, name: string, tile: string): Promise<void> {
  const tiles = await openGallery(section, name)
  await tiles.and(section.getByRole('radio', { name: tile, exact: true })).click()
  await expect(section.locator('.pfp-tile-pop')).toHaveCount(0)
}
