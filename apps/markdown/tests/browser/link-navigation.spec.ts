import { expect, test } from '@playwright/test'
import { openSource } from './helpers'

for (const modifier of ['ctrlKey', 'metaKey'] as const) {
  test(`follows a Markdown hyperlink with ${modifier}`, async ({ page, context }) => {
    const target = 'https://example.test/linked-page'
    await context.route(target, (route) => route.fulfill({ body: 'Linked page' }))
    await openSource(page, false, false, `[Read more](${target})\n`)
    const link = page.locator('.doc-editor').getByRole('link', { name: 'Read more' })

    await link.click()
    await expect(link).toBeVisible()
    expect(context.pages()).toHaveLength(1)

    // Dispatch the click with the modifier bit so the host platform's mouse
    // shortcuts don't turn Ctrl+click into a context-menu event.
    const [popup] = await Promise.all([
      context.waitForEvent('page', { timeout: 3500 }),
      link.dispatchEvent('click', { [modifier]: true }),
    ])
    await expect(popup).toHaveURL(target)
    await expect(link).toBeVisible()
  })
}
