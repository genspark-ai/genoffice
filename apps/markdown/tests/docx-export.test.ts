import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { buildExtensions } from '../src/renderer/editor/extensions'
import { exportDocxBytes, mapDocToSaveBlocks } from '../src/renderer/export/docxExport'

// Undestroyed views leave DOMObserver flush timers that fire after jsdom teardown
// ("document is not defined" unhandled error) — destroy every editor we create.
const editors: Editor[] = []
afterEach(() => {
  for (const e of editors.splice(0)) e.destroy()
})

function createEditor(md: string): Editor {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: {
        onOpen: () => {},
        onUpdate: () => {},
        onKeyDown: () => false,
        onClose: () => {},
      },
      slashItems: () => [],
    }),
    content: '',
  })
  editor.commands.setContent(md, { contentType: 'markdown' })
  editors.push(editor)
  return editor
}

const noImages = () => Promise.resolve(null)
const PNG = {
  base64:
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  mime: 'image/png' as const,
  widthPx: 20,
  heightPx: 10,
}
const onePicture = () => Promise.resolve(PNG)

/** md → .docx bytes → parseDocx: the exported file must be a valid Word document */
async function exportAndParse(md: string) {
  const editor = createEditor(md)
  const bytes = await exportDocxBytes(editor.getJSON(), noImages)
  expect(bytes.length).toBeGreaterThan(1000)
  return parseDocx(bytes)
}

describe('docx export', () => {
  it('headings, paragraphs and inline marks survive into the docx', async () => {
    const parsed = await exportAndParse('# Title\n\nSome **bold** and *italic* and `code` text.')
    const heading = parsed.blocks.find((b) => b.type === 'heading')
    expect(heading?.level).toBe(1)
    expect(heading?.runs?.map((r) => r.text).join('')).toBe('Title')
    const para = parsed.blocks.find((b) => b.type === 'paragraph')
    const runs = para?.runs ?? []
    expect(runs.find((r) => r.bold)?.text).toBe('bold')
    expect(runs.find((r) => r.italic)?.text).toBe('italic')
    expect(runs.map((r) => r.text).join('')).toContain('code')
  })

  it('bullet and ordered lists become native Word list items', async () => {
    const parsed = await exportAndParse('- one\n- two\n\n1. first\n2. second')
    const items = parsed.blocks.filter((b) => b.type === 'listItem')
    expect(items.length).toBe(4)
    expect(items.filter((b) => b.list?.kind === 'bullet').length).toBe(2)
    expect(items.filter((b) => b.list?.kind === 'ordered').length).toBe(2)
  })

  it('nested list levels carry ilvl', async () => {
    const parsed = await exportAndParse('- top\n  - nested')
    const items = parsed.blocks.filter((b) => b.type === 'listItem')
    expect(items[0]?.list?.ilvl).toBe(0)
    expect(items[1]?.list?.ilvl).toBe(1)
  })

  it('tables become native Word tables with a bold header row', async () => {
    const parsed = await exportAndParse('| Name | Value |\n| --- | --- |\n| a | 1 |')
    const table = parsed.blocks.find((b) => b.type === 'table')
    expect(table?.table?.rows.length).toBe(2)
    expect(table?.table?.rows[0]?.[0]?.paras.join('')).toBe('Name')
    expect(table?.table?.rows[1]?.[1]?.paras.join('')).toBe('1')
  })

  it('table columns keep their alignment', async () => {
    const parsed = await exportAndParse(
      '| Item | Unit | Qty | Price |\n| --- | :--- | :---: | ---: |\n| Pen | box | 2 | $3.50 |',
    )
    const rows = parsed.blocks.find((b) => b.type === 'table')?.table?.rows
    const aligns = rows?.map((row) => row.map((cell) => cell.richParas?.[0]?.align))
    const columns = [undefined, 'left', 'center', 'right']
    expect(aligns).toEqual([columns, columns])
  })

  it('block math becomes a native OMML equation', async () => {
    const editor = createEditor('$$\n\\frac{a}{b}\n$$')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const xml = mapping.blocks.find((b) => b.kind === 'xml')
    expect(xml && 'xml' in xml && xml.xml).toContain('<m:oMath>')
  })

  it('block math outside the OMML subset keeps its LaTeX source visible', async () => {
    const editor = createEditor('$$\n\\notacommand{x}\n$$')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const texts = mapping.blocks.map((b) =>
      b.kind === 'generated' ? (b.block.runs ?? []).map((r) => r.text).join('') : '',
    )
    expect(texts.join('\n')).toContain('$$\\notacommand{x}$$')
  })

  it('inline math becomes a native equation inside its line', async () => {
    const parsed = await exportAndParse('value $x_{1}$ end\n\n| a |\n| --- |\n| $y^2$ |')
    const runs = parsed.blocks.find((b) => b.type === 'paragraph')?.runs ?? []
    expect(runs.map((r) => (r.math ? 'math' : r.text))).toEqual(['value ', 'math', ' end'])
    expect(runs[1]?.math?.omml).toContain('<m:sSub>')
    const cell = parsed.blocks.find((b) => b.type === 'table')?.table?.rows[1]?.[0]
    expect(cell?.richParas?.[0]?.runs.some((r) => r.math?.omml.includes('<m:sSup>'))).toBe(true)
  })

  it('inline math outside the OMML subset keeps its LaTeX source visible', async () => {
    const editor = createEditor('value $\\notacommand{x}$ end')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const texts = mapping.blocks.map((b) =>
      b.kind === 'generated' ? (b.block.runs ?? []).map((r) => r.text).join('') : '',
    )
    expect(texts.join('\n')).toContain('$\\notacommand{x}$')
  })

  it('task lists render checkbox glyphs', async () => {
    const parsed = await exportAndParse('- [x] done\n- [ ] open')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.startsWith('☑'))).toBe(true)
    expect(texts.some((t) => t.startsWith('☐'))).toBe(true)
  })

  it('code blocks keep their text in a shaded monospace paragraph', async () => {
    const parsed = await exportAndParse('```js\nconst a = 1\nconst b = 2\n```')
    const code = parsed.blocks.find((b) =>
      (b.runs ?? []).some((r) => r.text.includes('const a = 1')),
    )
    expect(code).toBeDefined()
    expect(code?.runs?.[0]?.font).toBe('Consolas')
    expect(code?.runs?.[0]?.text).toContain('const b = 2')
  })

  it('mermaid blocks export as the rendered image when a renderer is given', async () => {
    const editor = createEditor('```mermaid\nflowchart LR\n    A --> B\n```')
    const png = { base64: 'iVBORw0KGgo=', mime: 'image/png' as const, widthPx: 200, heightPx: 100 }
    const sources: string[] = []
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages, async (src) => {
      sources.push(src)
      return png
    })
    expect(sources).toEqual(['flowchart LR\n    A --> B'])
    expect(mapping.blocks[0]).toEqual({ kind: 'image', image: png })
  })

  it('wavedrom blocks export through the renderer tagged with their language', async () => {
    const editor = createEditor('```wavedrom\n{ signal: [{ name: "clk", wave: "p.." }] }\n```')
    const png = { base64: 'iVBORw0KGgo=', mime: 'image/png' as const, widthPx: 200, heightPx: 100 }
    const seen: string[] = []
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages, async (_src, language) => {
      seen.push(language)
      return png
    })
    expect(seen).toEqual(['wavedrom'])
    expect(mapping.blocks[0]).toEqual({ kind: 'image', image: png })
  })

  it('mermaid blocks fall back to their source when rendering fails or is absent', async () => {
    const md = '```mermaid\nflowchart LR\n    A --> B\n```'
    const failing = await mapDocToSaveBlocks(createEditor(md).getJSON(), noImages, () =>
      Promise.reject(new Error('no canvas')),
    )
    const none = await mapDocToSaveBlocks(createEditor(md).getJSON(), noImages)
    for (const mapping of [failing, none]) {
      const block = mapping.blocks[0]!
      expect(block.kind).toBe('generated')
      if (block.kind === 'generated') {
        expect(block.block.runs?.[0]?.text).toBe('flowchart LR\n    A --> B')
        expect(block.block.runs?.[0]?.font).toBe('Consolas')
      }
    }
  })

  it('links survive as hyperlink runs', async () => {
    const parsed = await exportAndParse('Visit [Genspark](https://genspark.ai) now.')
    const para = parsed.blocks.find((b) => b.type === 'paragraph')
    const link = para?.runs?.find((r) => r.link)
    expect(link?.text).toBe('Genspark')
    expect(link?.link?.href).toBe('https://genspark.ai')
  })

  it('unresolvable images fall back to alt text', async () => {
    const parsed = await exportAndParse('![architecture diagram](assets/missing.png)')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.includes('architecture diagram'))).toBe(true)
  })

  it('a picture between text stays in its line', async () => {
    const editor = createEditor('# Title ![badge](b.svg) tail\n\nBefore ![pic](p.png) after.')
    const parsed = await parseDocx(await exportDocxBytes(editor.getJSON(), onePicture))
    const shape = parsed.blocks
      .slice(0, 2)
      .map((b) => `${b.type}:${(b.runs ?? []).map((r) => (r.image ? '<pic>' : r.text)).join('')}`)
    expect(shape).toEqual(['heading:Title <pic> tail', 'paragraph:Before <pic> after.'])
  })

  it('a picture in a list item or a table cell is embedded, not written as its alt text', async () => {
    const md = '- ![icon](i.png)\n- item ![icon](i.png) tail\n\n| a |\n| --- |\n| ![cell](c.png) |'
    const doc = createEditor(md).getJSON()
    const lone = (await mapDocToSaveBlocks(doc, onePicture)).blocks[0]
    expect(lone?.kind === 'generated' && lone.block.type).toBe('listItem')
    expect(lone?.kind === 'generated' && lone.block.runs[0]?.image?.xml).toContain('<w:drawing>')
    const parsed = await parseDocx(await exportDocxBytes(doc, onePicture))
    // the picture alone in its item is a character of that item
    expect(parsed.blocks[0]?.type).toBe('listItem')
    expect(parsed.blocks[0]?.runs?.[0]?.image?.dataUrl).toMatch(/^data:image\/png/)
    const item = parsed.blocks[1]
    expect(item?.type).toBe('listItem')
    expect(item?.runs?.map((r) => (r.image ? '<pic>' : r.text)).join('')).toBe('item <pic> tail')
    const cell = parsed.blocks.find((b) => b.type === 'table')?.table?.rows[1]?.[0]
    const picture = cell?.richParas?.[0]?.runs.find((r) => r.image)?.image
    expect(picture?.dataUrl).toMatch(/^data:image\/png/)
    expect(picture?.xml).toContain('descr="cell"')
  })

  it('a picture repeated in the document is loaded once', async () => {
    const loaded: string[] = []
    const md = '![a](p.png)\n\n- ![b](p.png)\n\n![c](q.png)'
    await mapDocToSaveBlocks(createEditor(md).getJSON(), (src) => {
      loaded.push(src)
      return onePicture()
    })
    expect(loaded).toEqual(['p.png', 'q.png'])
  })

  it('the loader is told the widest size a picture is authored at', async () => {
    const asked: Array<[string, number | undefined]> = []
    const md =
      '<img src="a.svg" width="100">\n\n<img src="a.svg" width="600">\n\n![plain](b.svg)\n\n' +
      '<img src="c.svg" width="5000">\n\n<img src="d.svg" height="40">'
    await mapDocToSaveBlocks(createEditor(md).getJSON(), (src, displayWidthPx) => {
      asked.push([src, displayWidthPx])
      return onePicture()
    })
    expect(asked).toEqual([
      ['a.svg', 600],
      ['b.svg', undefined],
      ['c.svg', 620],
      ['d.svg', 620],
    ])
  })

  it('a picture takes its authored size and never overflows its column', async () => {
    const md =
      '<img src="p.png" width="100">\n\n<img src="p.png" width="100" height="80">\n\n' +
      '<img src="p.png" width="5000">\n\n| a | b | c | d |\n| --- | --- | --- | --- |\n| ![w](p.png) | | | |'
    const wide = () => Promise.resolve({ ...PNG, widthPx: 400, heightPx: 200 })
    const parsed = await parseDocx(await exportDocxBytes(createEditor(md).getJSON(), wide))
    const cell = parsed.blocks[3]?.table?.rows[1]?.[0]?.richParas?.[0]?.runs[0]?.image
    const sizes = [
      ...parsed.blocks
        .slice(0, 3)
        .map((b) => b.runs?.[0]?.image)
        .map((picture) => `${picture?.widthPx}x${picture?.heightPx}`),
      `${cell?.widthPx}x${cell?.heightPx}`,
    ]
    expect(sizes).toEqual(['100x50', '100x80', '620x310', '139x70'])
  })

  it('a linked picture keeps its link', async () => {
    const editor = createEditor('[![badge](b.png)](https://example.com/)')
    const parsed = await parseDocx(await exportDocxBytes(editor.getJSON(), onePicture))
    expect(parsed.blocks[0]?.runs?.[0]?.image?.hyperlink?.href).toBe('https://example.com/')
  })

  it('empty paragraphs still export as blank paragraphs', async () => {
    const editor = createEditor('a\n\n\n\nb')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(mapping.blocks.length).toBe(editor.state.doc.childCount)
  })

  it('keeps pictures in their list item and table cell when exporting to Word', async () => {
    const editor = createEditor(
      '1. See ![plot](p.png) below\n\n| Icon |\n| --- |\n| ![key](k.png) |',
    )
    const png = { base64: 'iVBORw0KGgo=', mime: 'image/png' as const, widthPx: 20, heightPx: 10 }
    const bytes = await exportDocxBytes(editor.getJSON(), async () => png)
    const { blocks } = await parseDocx(bytes)
    const item = blocks.find((b) => b.type === 'listItem')
    expect(item?.runs?.map((r) => (r.image ? 'picture' : r.text))).toEqual([
      'See ',
      'picture',
      ' below',
    ])
    const cell = blocks.find((b) => b.type === 'table')?.table?.rows[1]?.[0]
    expect(cell?.richParas?.[0]?.runs[0]?.image?.dataUrl).toContain(png.base64)
  })

  it('unavailable images inside list items keep their alt text', async () => {
    const parsed = await exportAndParse('- item ![icon](i.png) tail')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts).toContain('item [icon] tail')
  })

  it('separate ordered lists restart numbering', async () => {
    const editor = createEditor('1. a\n\ntext between\n\n1. b')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(mapping.options.numbering?.restartNums?.length).toBe(2)
    const numIds = mapping.options.numbering!.restartNums!.map((r) => r.numId)
    expect(new Set(numIds).size).toBe(2)
  })

  it.each([
    ['1. a\n\n```\ncode\n```\n\n2. b\n\n```\ncode\n```\n\n3. c', [1, 2, 3]],
    ['5. five\n6. six', [5]],
  ])('an ordered list keeps its first number', async (md, starts) => {
    const mapping = await mapDocToSaveBlocks(createEditor(md).getJSON(), noImages)
    expect(mapping.options.numbering!.restartNums!.map((r) => r.startOverrides?.[0])).toEqual(
      starts,
    )
  })

  it('a nested ordered list keeps its first number on its own level', async () => {
    const editor = createEditor('1. a\n   3. b')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(mapping.options.numbering!.restartNums!.map((r) => r.startOverrides)).toEqual([
      { 0: 1, 1: 1, 2: 1, 3: 1, 4: 1 },
      { 0: 1, 1: 3, 2: 1, 3: 1, 4: 1 },
    ])
  })
})

describe('right-to-left text in docx export', () => {
  /** the blocks the document wrote, without the section properties */
  const written = async (md: string) =>
    (await exportAndParse(md)).blocks.filter((b) => b.runs?.some((r) => r.text))
  const runsOf = (block?: { runs?: Array<{ text: string; rtl?: boolean }> }) =>
    (block?.runs ?? []).map((r) => [r.text, r.rtl === true])

  it('each paragraph takes the direction of its first letter', async () => {
    const blocks = await written(
      '# التقرير\n\n2026 مرحبا\n\nHello مرحبا\n\n- البند\n- item\n\n- [x] مهمة\n\n```\nمرحبا\n```',
    )
    expect(blocks.map((b) => b.format?.bidi === true)).toEqual([
      true, // heading
      true, // the digits before the first letter do not decide
      false,
      true, // list item
      false,
      true, // task item
      false, // code stays left-to-right
    ])
  })

  it('left-to-right phrases stay out of the right-to-left runs, across marks too', async () => {
    const parsed = await exportAndParse('عن **GenOffice** 2.0, وهو `npm` جاهز.')
    expect(runsOf(parsed.blocks[0])).toEqual([
      ['عن ', true],
      ['GenOffice', false],
      [' 2.0', false],
      [', وهو ', true],
      ['npm', false],
      [' جاهز.', true],
    ])
  })

  it.each([
    ['برنامج GenOffice (beta) جاهز.', ['GenOffice (beta)']],
    ['عن GenOffice **(beta [2])**.', ['GenOffice ', '(beta [2])']],
    ['عن GenOffice (beta نسخة) هنا', ['GenOffice', 'beta']],
    ['برنامج (beta) جاهز', ['beta']],
    ['نسخة (beta) GenOffice جاهزة', ['beta', 'GenOffice']],
    ['عن GenOffice) هنا', ['GenOffice']],
  ])('brackets stay together in %s', async (md, phrases) => {
    const parsed = await exportAndParse(md)
    const ltr = runsOf(parsed.blocks[0]).filter(([, rtl]) => !rtl)
    expect(ltr.map(([text]) => text)).toEqual(phrases)
  })

  it('an item or a footnote takes the direction of its text, and a number that of its list', async () => {
    const blocks = await written('- البند\n- 2026\n\n1. item\n2. 2026\n\nنص[^1]\n\n[^1]: حاشية')
    expect(blocks.map((b) => b.format?.bidi === true)).toEqual([
      ...[true, true],
      ...[false, false],
      ...[true, true],
    ])
  })

  it('a left-to-right document is mapped as before', async () => {
    const editor = createEditor('# Title\n\nHello مرحبا.\n\n- item\n\n> quote')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(JSON.stringify(mapping.blocks)).not.toMatch(/bidi|rtl/)
  })

  it('the bar of a right-to-left quote is on the right', async () => {
    const blocks = await written('> اقتباس\n\n> quote')
    expect(blocks.map((b) => b.format?.borders)).toEqual(['r', 'l'])
  })

  it('a right-to-left table runs from the right and keeps its column alignment', async () => {
    const parsed = await exportAndParse(
      '| الاسم | القيمة |\n| :--- | ---: |\n| أحمد | 10 |\n\n| Name | الاسم |\n| --- | --- |\n| a | b |',
    )
    const [rtl, ltr] = parsed.blocks.filter((b) => b.type === 'table').map((b) => b.table)
    expect(rtl?.bidiVisual).toBe(true)
    // the number has no letters and follows its table
    expect(rtl?.rows[1]?.map((c) => c.richParas?.[0]?.bidi === true)).toEqual([true, true])
    expect(rtl?.rows[0]?.map((c) => c.richParas?.[0]?.align)).toEqual(['left', 'right'])
    expect(ltr?.bidiVisual).toBeUndefined()
  })
})

describe('legacy HTML content degrades to plain runs in docx export', () => {
  it('legacy styled HTML keeps its text without the styling', async () => {
    const parsed = await exportAndParse(
      '<p style="text-align: center"><span style="color: #e11d48">red</span> mid</p>\n\n' +
        'plain <span style="background-color: #ffff00">lit</span> end',
    )
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.includes('red') && t.includes('mid'))).toBe(true)
    expect(texts.some((t) => t.includes('lit'))).toBe(true)
    const runs = parsed.blocks.flatMap((b) => b.runs ?? [])
    expect(runs.every((r) => !r.color && !r.highlight)).toBe(true)
    expect(parsed.blocks.every((b) => b.format?.align !== 'center')).toBe(true)
  })
})
