import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/parse'
import { buildDocx } from './helpers/build-docx'

const V_NS =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
const ABS = 'position:absolute;left:0pt;'
const PAGE_H = 'mso-position-horizontal-relative:page;'

const pict = (inner: string) => `<w:r><w:pict>${inner}</w:pict></w:r>`
const text = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`
const txbx = (t: string) =>
  `<v:textbox inset="0mm,0mm,0mm,0mm"><w:txbxContent><w:p>${text(t)}</w:p></w:txbxContent></v:textbox>`
const textBox = (style: string, t: string) =>
  `<v:shape ${V_NS} type="#_x0000_t202" style="${style}" filled="f" stroked="f">${txbx(t)}</v:shape>`

async function firstBlock(bodyXml: string) {
  const doc = await parseDocx(await buildDocx({ bodyXml }))
  return doc.blocks[0]!
}

describe('text and shapes of a VML anchor paragraph (genoffice#3319)', () => {
  it('draws a filled rect that carries a bare v:imagedata', async () => {
    const block = await firstBlock(
      `<w:p>${pict(
        `<v:rect ${V_NS} style="${ABS}margin-left:88pt;margin-top:54pt;height:0.45pt;width:418pt;${PAGE_H}" ` +
          'fillcolor="#000000" filled="t" stroked="f"><v:fill on="t"/><v:stroke on="f"/><v:imagedata o:title=""/></v:rect>',
      )}</w:p>`,
    )
    expect(block.label).toBe('Text box')
    const rule = block.textboxes?.find((b) => b.fillImageDataUrl)
    expect(rule?.widthPx).toBeGreaterThan(550)
    expect(decodeURIComponent(rule!.fillImageDataUrl!)).toContain('#000000')
  })

  it('still leaves a shape whose v:imagedata names a picture to the picture path', async () => {
    const doc = await parseDocx(
      await buildDocx({
        withImage: true,
        bodyXml: `<w:p>${pict(
          `<v:rect ${V_NS} style="${ABS}margin-left:10pt;margin-top:5pt;height:20pt;width:40pt" fillcolor="#000000">` +
            '<v:imagedata r:id="rId10" o:title=""/></v:rect>',
        )}</w:p>`,
      }),
    )
    const drawn = (doc.blocks[0]!.textboxes ?? []).filter((b) =>
      b.fillImageDataUrl?.startsWith('data:image/svg'),
    )
    expect(drawn).toEqual([])
  })

  it('marks the children of a page-relative group as placed across the page', async () => {
    const block = await firstBlock(
      `<w:p>${pict(
        `<v:group ${V_NS} style="${ABS}margin-left:300pt;margin-top:12pt;width:100pt;height:50pt;${PAGE_H}" coordsize="1000,500">` +
          `<v:shape type="#_x0000_t202" style="position:absolute;left:0;top:0;width:1000;height:500" filled="f" stroked="f">${txbx('in group')}</v:shape>` +
          '</v:group>',
      )}</w:p>`,
    )
    const box = block.textboxes?.find((b) => b.paras?.length)
    expect(box?.floating).toBe(true)
    expect(box?.pageRelX).toBe(true)
  })

  it('leaves a paragraph-relative group to move with its column', async () => {
    const block = await firstBlock(
      `<w:p>${pict(
        `<v:group ${V_NS} style="${ABS}margin-left:30pt;margin-top:12pt;width:100pt;height:50pt" coordsize="1000,500">` +
          `<v:shape type="#_x0000_t202" style="position:absolute;left:0;top:0;width:1000;height:500" filled="f" stroked="f">${txbx('in group')}</v:shape>` +
          '</v:group>',
      )}</w:p>`,
    )
    expect(block.textboxes?.find((b) => b.paras?.length)?.pageRelX).toBeUndefined()
  })

  it('keeps untabbed text beside floating boxes as the paragraph line', async () => {
    const block = await firstBlock(
      '<w:p><w:pPr><w:spacing w:line="163" w:lineRule="auto"/><w:ind w:left="540" w:right="38"/><w:jc w:val="right"/></w:pPr>' +
        pict(
          textBox(`${ABS}margin-left:200pt;margin-top:2pt;width:30pt;height:12pt;${PAGE_H}`, '5'),
        ) +
        `${text('x = 3')}</w:p>`,
    )
    expect(block.strayRuns?.map((r) => r.text).join('')).toBe('x = 3')
    expect(block.strayIndent).toMatchObject({ leftTwips: 540, rightTwips: 38 })
    expect(block.strayAlign).toBe('right')
    expect(block.textboxes?.every((b) => b.floating)).toBe(true)
  })

  it('keeps text beside an in-flow box as a box line', async () => {
    const block = await firstBlock(
      `<w:p>${pict(textBox('width:60pt;height:20pt', 'inline box'))}${text('beside')}</w:p>`,
    )
    expect(block.strayRuns).toBeUndefined()
  })

  it('reads a text box frame from its v:stroke child', async () => {
    const block = await firstBlock(
      `<w:p>${pict(
        `<v:shape ${V_NS} type="#_x0000_t202" style="${ABS}margin-left:10pt;margin-top:2pt;width:55pt;height:17pt" filled="f" stroked="t">` +
          `<v:stroke weight="0.74pt" color="#FF0000"/>${txbx('k=k+1')}</v:shape>`,
      )}</w:p>`,
    )
    expect(block.textboxes?.[0]).toMatchObject({ borderColor: 'FF0000', borderWidthPx: 0.99 })
  })
})
