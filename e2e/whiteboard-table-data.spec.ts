import { test, expect, type Locator, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const cells = (rows: string[][]) => rows.map((row) => row.join('\t')).join('\n')

const FLOW = [
  ['ID', 'Step', 'Next', 'Condition', 'Owner'],
  ['1', 'Receive order', '2', '', 'Sales'],
  ['2', 'In stock?', '3,4', 'yes,no', 'Warehouse'],
  ['3', 'Ship', '5', '', 'Warehouse'],
  ['4', 'Back-order', '5', '', 'Sales'],
  ['5', 'Close', '', '', 'Sales'],
]
const EDITED = [
  ...FLOW.slice(0, 3),
  ['3', 'Ship', '6', '', 'Warehouse'],
  FLOW[4],
  ['5', 'Close order', '', '', 'Sales'],
  ['6', 'Deliver', '5', '', 'Warehouse'],
]

// the bytes of the next file the board offers to download
async function downloaded(board: Page, start: () => Promise<void>): Promise<Buffer> {
  await board.evaluate(() => {
    const held = window as unknown as { __saved?: Promise<number[]> }
    held.__saved = new Promise((resolve) => {
      const click = HTMLAnchorElement.prototype.click
      const made = URL.createObjectURL
      let file: Blob | undefined
      URL.createObjectURL = (source: Blob | MediaSource) => {
        if (source instanceof Blob) file = source
        return made.call(URL, source)
      }
      HTMLAnchorElement.prototype.click = function (this: HTMLAnchorElement) {
        if (!this.download || !file) return click.call(this)
        HTMLAnchorElement.prototype.click = click
        URL.createObjectURL = made
        void file.arrayBuffer().then((bytes) => resolve([...new Uint8Array(bytes)]))
      }
    })
  })
  await start()
  const bytes = await board.evaluate(
    () => (window as unknown as { __saved: Promise<number[]> }).__saved,
  )
  return Buffer.from(bytes)
}

const boxOf = async (item: Locator) => {
  const box = await item.boundingBox()
  if (!box) throw new Error('not on the board')
  return box
}
const middle = async (item: Locator) => {
  const box = await boxOf(item)
  return box.x + box.width / 2
}

test('cells copied from a spreadsheet become a diagram that a later copy updates in place', async () => {
  test.setTimeout(150_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-table-'))
  const empty = join(dir, 'empty.whiteboard')
  const org = join(dir, 'team.csv')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(
    org,
    'Name,Title,Reports to\nAda,CEO,\nBen,CTO,Ada\n"Cy, Jr.",CFO,Ada\nDi,Engineer,Ben\n',
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-table-data',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const canvas = board.locator('svg.canvas')
    const drawn = (text: string) => canvas.getByText(text, { exact: true })
    const dialog = board.getByRole('dialog', { name: 'Diagram from table' })
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const paste = (text: string) =>
      board.evaluate((words) => {
        const data = new DataTransfer()
        data.setData('text/plain', words)
        window.dispatchEvent(
          new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }),
        )
      }, text)

    // the assistant may open after the check above and take the keys: give them to the board
    await canvas.click({ position: { x: 300, y: 300 } })
    // cells that say what comes next ask how to draw them, and are drawn in their lanes
    await paste(cells(FLOW))
    await expect(dialog).toBeVisible()
    await expect(dialog.getByText('5 items, 5 lines')).toBeVisible()
    await dialog.getByRole('button', { name: 'Insert', exact: true }).click()
    await expect(dialog).toHaveCount(0)
    for (const text of ['Receive order', 'In stock?', 'Ship', 'Back-order', 'Close', 'yes', 'no'])
      await expect(drawn(text)).toBeVisible()
    for (const lane of ['Sales', 'Warehouse']) await expect(drawn(lane)).toBeVisible()
    const first = await shapes.count()
    const stayed = await boxOf(drawn('Receive order'))

    // the table again, edited: the diagram is brought up to it where it lies
    await paste(cells(EDITED))
    await expect(dialog).toContainText('2 changed, 1 added, 0 removed')
    await dialog.getByRole('button', { name: 'Update diagram' }).click()
    await expect(dialog).toHaveCount(0)
    await expect(drawn('Deliver')).toBeVisible()
    await expect(drawn('Close order')).toBeVisible()
    await expect(drawn('Close')).toHaveCount(0)
    // one object more and one line more, the line from Ship moved
    await expect(shapes).toHaveCount(first + 2)
    expect(await boxOf(drawn('Receive order'))).toEqual(stayed)
    // the new step stands in the lane of its owner
    expect(
      Math.abs((await middle(drawn('Deliver'))) - (await middle(drawn('Warehouse')))),
    ).toBeLessThan(4)
    expect(
      Math.abs((await middle(drawn('Deliver'))) - (await middle(drawn('Sales')))),
    ).toBeGreaterThan(60)

    // the same table once more has nothing to change; its cells can still go in as words
    await paste(cells(EDITED))
    await expect(dialog).toContainText('already matches the table')
    await expect(dialog.getByRole('button', { name: 'Update diagram' })).toBeDisabled()
    await dialog.getByRole('button', { name: 'Paste as text' }).click()
    await expect(dialog).toHaveCount(0)
    await expect(shapes).toHaveCount(first + 3)
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(first + 2)

    // cells that are not a diagram are pasted as their words, without a question
    await paste('Item\tPrice\nTea\t4\nCake\t6')
    await expect(shapes).toHaveCount(first + 3)
    await expect(dialog).toHaveCount(0)
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(first + 2)

    // the diagram as a table, on the clipboard and as a file a spreadsheet opens
    await launched.app.evaluate(({ clipboard }) => clipboard.clear())
    await board.locator('button[aria-label="Export board"]').click()
    await board.getByRole('button', { name: 'Copy diagram as table' }).click()
    await expect
      .poll(() => launched.app.evaluate(({ clipboard }) => clipboard.readText()))
      .toContain('Deliver')
    const copied = await launched.app.evaluate(({ clipboard }) => clipboard.readText())
    expect(copied.split(/\r?\n/)[0]).toBe('ID\tText\tNext\tLine label\tShape\tLane')
    expect(copied).toContain('Warehouse')
    const csv = (
      await downloaded(board, async () => {
        await board.locator('button[aria-label="Export board"]').click()
        await board.getByRole('button', { name: 'Table of the diagram (CSV)' }).click()
      })
    ).toString('utf8')
    expect(csv.charCodeAt(0)).toBe(0xfeff)
    expect(csv).toContain('Close order')

    // that table, pasted back with a step renamed, finds the objects it lists
    await paste(copied.replace('Deliver', 'Deliver to door'))
    await expect(dialog).toContainText('1 changed, 0 added, 0 removed')
    await dialog.getByRole('button', { name: 'Update diagram' }).click()
    await expect(drawn('Deliver to door')).toBeVisible()
    await expect(shapes).toHaveCount(first + 2)

    // a CSV file of another table is drawn beside it as a tree
    await board.getByRole('button', { name: 'More', exact: true }).click()
    const chooser = board.waitForEvent('filechooser')
    await board.getByRole('button', { name: /^Import table data/ }).click()
    await (await chooser).setFiles(org)
    await expect(dialog).toBeVisible()
    await expect(dialog.getByText('4 items, 3 lines')).toBeVisible()
    await dialog.getByRole('button', { name: 'Insert', exact: true }).click()
    await expect(shapes).toHaveCount(first + 2 + 7)
    for (const text of ['Ada', 'Cy, Jr.'])
      await expect(canvas.getByText(text).first()).toBeVisible()
    // one step back takes the whole drawing away
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(first + 2)

    // Escape leaves the board as it was
    await paste(cells(FLOW))
    await expect(dialog).toBeVisible()
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    await expect(dialog).toHaveCount(0)
    await expect(shapes).toHaveCount(first + 2)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-table-data')
  }
})
