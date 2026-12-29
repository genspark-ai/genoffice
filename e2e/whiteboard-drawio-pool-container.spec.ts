import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const DRAWING = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="p" value="Order handling" style="swimlane;html=1;childLayout=stackLayout;startSize=24;horizontal=0;horizontalStack=0;fillColor=#dae8fc" vertex="1" parent="1"><mxGeometry x="40" y="60" width="620" height="280" as="geometry"/></mxCell>
<mxCell id="l1" value="Sales" style="swimlane;html=1;startSize=24;horizontal=0" vertex="1" parent="p"><mxGeometry x="24" width="596" height="140" as="geometry"/></mxCell>
<mxCell id="s" value="Quote" style="rounded=1;whiteSpace=wrap;fillColor=#d5e8d4;strokeColor=#82b366" vertex="1" parent="l1"><mxGeometry x="70" y="45" width="110" height="50" as="geometry"/></mxCell>
<mxCell id="s2" value="Confirm" style="rounded=1;whiteSpace=wrap;fillColor=#d5e8d4;strokeColor=#82b366" vertex="1" parent="l1"><mxGeometry x="280" y="45" width="110" height="50" as="geometry"/></mxCell>
<mxCell id="l2" value="Warehouse" style="swimlane;html=1;startSize=24;horizontal=0" vertex="1" parent="p"><mxGeometry x="24" y="140" width="596" height="140" as="geometry"/></mxCell>
<mxCell id="k" value="Pick" style="whiteSpace=wrap;fillColor=#fff2cc;strokeColor=#d6b656" vertex="1" parent="l2"><mxGeometry x="280" y="45" width="110" height="50" as="geometry"/></mxCell>
<mxCell id="k2" value="Ship" style="whiteSpace=wrap;fillColor=#fff2cc;strokeColor=#d6b656" vertex="1" parent="l2"><mxGeometry x="450" y="45" width="110" height="50" as="geometry"/></mxCell>
<mxCell id="e1" edge="1" parent="p" source="s" target="s2"><mxGeometry relative="1" as="geometry"/></mxCell>
<mxCell id="e2" edge="1" parent="p" source="s2" target="k"><mxGeometry relative="1" as="geometry"/></mxCell>
<mxCell id="e3" edge="1" parent="p" source="k" target="k2"><mxGeometry relative="1" as="geometry"/></mxCell>
<mxCell id="c" value="Cloud zone" style="rounded=1;whiteSpace=wrap;verticalAlign=top;fillColor=#f5f5f5;strokeColor=#666666;dashed=1" vertex="1" parent="1"><mxGeometry x="40" y="400" width="360" height="180" as="geometry"/></mxCell>
<mxCell id="c1" value="API" style="whiteSpace=wrap;fillColor=#e1d5e7;strokeColor=#9673a6" vertex="1" parent="c"><mxGeometry x="30" y="70" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="c2" value="Database" style="shape=cylinder3;whiteSpace=wrap;fillColor=#e1d5e7;strokeColor=#9673a6" vertex="1" parent="c"><mxGeometry x="220" y="60" width="90" height="90" as="geometry"/></mxCell>
<mxCell id="e4" edge="1" parent="c" source="c1" target="c2"><mxGeometry relative="1" as="geometry"/></mxCell>
</root></mxGraphModel>`

test('a draw.io pool comes in as lanes, and a box of boxes carries them when it is dragged', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-drawio-pool-'))
  const empty = join(dir, 'empty.whiteboard')
  const drawing = join(dir, 'pool.drawio')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(drawing, DRAWING)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-drawio-pool',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    await board.getByRole('button', { name: 'More', exact: true }).click()
    const chooser = board.waitForEvent('filechooser')
    await board.getByRole('button', { name: /^Import diagram/ }).click()
    await (await chooser).setFiles(drawing)
    const shape = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    await expect(shape('Order handling')).toBeVisible()
    // the pool's title over two lanes, each as wide as the pool
    const title = (await shape('Order handling').boundingBox())!
    const sales = (await shape('Sales').boundingBox())!
    const stock = (await shape('Warehouse').boundingBox())!
    expect(Math.abs(sales.width - title.width)).toBeLessThan(2)
    expect(Math.abs(sales.y - (title.y + title.height))).toBeLessThan(2)
    expect(Math.abs(stock.y - (sales.y + sales.height))).toBeLessThan(2)

    const zone = (await shape('Cloud zone').boundingBox())!
    const api = (await shape('API').boundingBox())!
    await board.mouse.click(zone.x + zone.width + 200, zone.y + zone.height / 2)
    await board.mouse.move(zone.x + 30, zone.y + 40)
    await board.mouse.down()
    await board.mouse.move(zone.x + 130, zone.y + 60, { steps: 5 })
    await board.mouse.move(zone.x + 230, zone.y + 40, { steps: 5 })
    await board.mouse.up()
    // the box moved, and what lies in it moved as far
    await expect
      .poll(async () => (await shape('Cloud zone').boundingBox())!.x - zone.x)
      .toBeGreaterThan(150)
    const by = (await shape('Cloud zone').boundingBox())!.x - zone.x
    expect(Math.abs((await shape('API').boundingBox())!.x - api.x - by)).toBeLessThan(2)
    await board.locator('button[aria-label^="Undo"]').click()
    await expect
      .poll(async () => Math.abs((await shape('API').boundingBox())!.x - api.x))
      .toBeLessThan(2)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-drawio-pool')
  }
})
