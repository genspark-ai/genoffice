import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('Mermaid, draw.io and Excalidraw files are imported as objects to edit', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-import-'))
  const mermaid = join(dir, 'flow.mmd')
  const drawio = join(dir, 'page.drawio')
  const scene = join(dir, 'scene.excalidraw')
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(mermaid, 'flowchart TD\n  A([Start]) --> B{Ready?}\n  B -->|Yes| C[Ship it]\n')
  await writeFile(
    drawio,
    `<mxfile><diagram name="P"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="a" value="Draw box" style="rounded=1;" vertex="1" parent="1"><mxGeometry x="0" y="0" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="b" value="Oval" style="ellipse;" vertex="1" parent="1"><mxGeometry x="240" y="0" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="e" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>
</root></mxGraphModel></diagram></mxfile>`,
  )
  await writeFile(
    scene,
    JSON.stringify({
      type: 'excalidraw',
      elements: [
        {
          id: 'r',
          type: 'rectangle',
          x: 0,
          y: 0,
          width: 160,
          height: 80,
          backgroundColor: '#a5d8ff',
          opacity: 40,
        },
        {
          id: 't',
          type: 'text',
          x: 0,
          y: 0,
          width: 10,
          height: 10,
          text: 'Sketch',
          fontFamily: 3,
          containerId: 'r',
        },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-import-diagram',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const pick = async (path: string) => {
      await board.getByRole('button', { name: 'More', exact: true }).click()
      const chooser = board.waitForEvent('filechooser')
      await board.getByRole('button', { name: /^Import diagram/ }).click()
      await (await chooser).setFiles(path)
    }

    await pick(mermaid)
    await expect(shapes).toHaveCount(5)
    for (const text of ['Start', 'Ready?', 'Ship it', 'Yes'])
      await expect(board.locator('svg.canvas').getByText(text, { exact: true })).toBeVisible()
    // what came in is selected, ready to move
    await expect(board.locator('.selection-box')).toHaveCount(3)

    await pick(drawio)
    await expect(shapes).toHaveCount(8)
    await expect(board.locator('svg.canvas').getByText('Oval', { exact: true })).toBeVisible()

    await pick(scene)
    await expect(shapes).toHaveCount(9)
    await expect(board.locator('svg.canvas').getByText('Sketch')).toBeVisible()
    // the sketch keeps the family its words are set in and how much of its fill shows
    const sketch = board.locator('[data-shape]').filter({ hasText: 'Sketch' })
    await expect(sketch.locator('text')).toHaveAttribute('font-family', /^"Cascadia Code"/)
    await expect(sketch.locator('rect').first()).toHaveAttribute('fill-opacity', '0.4')

    // one step back takes a whole import away
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(8)

    // Mermaid pasted as text is drawn, other text stays text
    const paste = (text: string) =>
      board.evaluate((words) => {
        const data = new DataTransfer()
        data.setData('text/plain', words)
        window.dispatchEvent(
          new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }),
        )
      }, text)
    await paste('flowchart LR\n  P[Pasted] --> Q[Drawn]')
    await expect(shapes).toHaveCount(11)
    await expect(board.locator('svg.canvas').getByText('Pasted', { exact: true })).toBeVisible()
    await paste('just some words')
    await expect(shapes).toHaveCount(12)
    await board.keyboard.press('ControlOrMeta+z')
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(8)

    // a pasted class diagram is classes with their rows, joined by UML line ends
    await paste(
      'classDiagram\n  class Animal {\n    +String name\n    +speak() void\n  }\n  Animal <|-- Dog',
    )
    await expect(shapes).toHaveCount(11)
    const animal = board.locator('[data-shape]').filter({ hasText: 'Animal' })
    await expect(animal.locator('text')).toHaveText(['Animal', '+String name', '+speak() void'])
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(8)

    await writeFile(join(dir, 'bad.drawio'), '<svg/>')
    await pick(join(dir, 'bad.drawio'))
    await expect(board.getByRole('alert')).toContainText('could not be read')
    await expect(shapes).toHaveCount(8)
    // the keys are the board's again after a file that could not be read
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(5)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-import-diagram')
  }
})
