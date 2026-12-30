import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

// a PNG of bands of colour, so it shows in a picture of the board
function png(width: number, height: number): Buffer {
  const chunk = (type: string, data: Buffer) => {
    const head = Buffer.alloc(8)
    head.writeUInt32BE(data.length)
    head.write(type, 4, 'latin1')
    const crc = Buffer.alloc(4)
    let c = ~0
    for (const byte of Buffer.concat([head.subarray(4), data])) {
      c ^= byte
      for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1))
    }
    crc.writeUInt32BE(~c >>> 0)
    return Buffer.concat([head, data, crc])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr.set([8, 2, 0, 0, 0], 8)
  const rows = Buffer.alloc((width * 3 + 1) * height)
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++)
      rows.set(
        [x < width / 3 ? 230 : 40, x < (2 * width) / 3 ? 120 : 200, y < height / 2 ? 60 : 220],
        y * (width * 3 + 1) + 1 + x * 3,
      )
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

test('a topic of a mind map takes a picture over its words, and gives it up again', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-topic-picture-'))
  const file = join(dir, 'map.whiteboard')
  await writeFile(file, JSON.stringify(onePage([], 'map')))
  await writeFile(join(dir, 'small.png'), png(120, 80))
  await writeFile(join(dir, 'large.png'), png(1600, 400))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-topic-picture',
    openFile: file,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    await ai.waitFor({ timeout: 5000 }).catch(() => {})
    if (await ai.count()) await ai.click()
    await expect(ai).toHaveCount(0)
    await board.locator('button[aria-label="Templates"]').click()
    await board
      .locator('.popup-templates')
      .getByRole('button', { name: 'Mind map', exact: true })
      .click()
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const fit = () => board.getByRole('button', { name: 'Fit board to screen' }).click()
    const shot = async (name: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${name}.png` })
    }
    const panel = board.locator('.popup-markers')
    const open = async (text: string) => {
      await topic(text).click()
      await board.getByRole('button', { name: 'Markers and labels', exact: true }).click()
    }
    const choose = async (name: string) => {
      const [chooser] = await Promise.all([
        board.waitForEvent('filechooser'),
        panel.locator('[data-topic-picture-choose]').click(),
      ])
      await chooser.setFiles(join(dir, name))
    }
    const picture = (text: string) => topic(text).locator('[data-topic-picture]')
    const size = async (text: string) => {
      const box = (await picture(text).boundingBox())!
      const whole = (await topic(text).boundingBox())!
      return { ratio: box.width / box.height, share: box.width / whole.width }
    }
    await fit()
    await shot('picture-0-before')
    const before = (await topic('Topic 1').boundingBox())!

    await open('Topic 1')
    await expect(panel.locator('[data-topic-picture-remove]')).toHaveCount(0)
    await choose('small.png')
    await expect(picture('Topic 1')).toHaveCount(1)
    await expect(panel.locator('[data-topic-picture-remove]')).toHaveCount(1)
    expect((await size('Topic 1')).ratio).toBeCloseTo(1.5, 1)
    const grown = (await topic('Topic 1').boundingBox())!
    await shot('picture-panel')
    expect(grown.height).toBeGreaterThan(before.height * 1.5)
    await board.keyboard.press('Escape')

    // a large one is shown no larger than a topic takes, and the topic is as wide as it
    await open('Topic 2')
    await choose('large.png')
    await expect(picture('Topic 2')).toHaveCount(1)
    const large = await size('Topic 2')
    expect(large.ratio).toBeCloseTo(4, 1)
    expect(large.share).toBeGreaterThan(0.8)
    await board.keyboard.press('Escape')
    await fit()
    await board.mouse.click(40, 700)
    await shot('picture-1-after')

    // the words are typed under it
    await topic('Topic 1').dblclick()
    await board.keyboard.press('ControlOrMeta+a')
    await board.keyboard.type('Logo of the launch')
    await board.keyboard.press('ControlOrMeta+Enter')
    const named = topic('Logo of the launch')
    const words = (await named.locator('text').first().boundingBox())!
    const drawn = (await picture('Logo of the launch').boundingBox())!
    expect(words.y).toBeGreaterThanOrEqual(drawn.y + drawn.height - 1)

    // saved with the board
    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => {
        const saved = JSON.parse(await readFile(file, 'utf8'))
        const shapes = saved.pages[0].shapes as { text?: string; picture?: { width: number } }[]
        return shapes.filter((shape) => shape.picture).map((shape) => shape.picture!.width)
      })
      .toEqual([120, 320])

    await open('Logo of the launch')
    await panel.locator('[data-topic-picture-remove]').click()
    await expect(picture('Logo of the launch')).toHaveCount(0)
    await board.keyboard.press('Escape')
    const back = (await topic('Logo of the launch').boundingBox())!
    expect(back.height).toBeLessThan(grown.height)
    await board.keyboard.press('ControlOrMeta+z')
    await expect(picture('Logo of the launch')).toHaveCount(1)
    await shot('picture-2-edited')
  } finally {
    await closeAndSaveVideo(launched)
  }
})
