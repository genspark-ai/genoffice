import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/parse'
import { vmlLineSvg, vmlPathSvg, vmlPathToNormD } from '../src/parse-vml'
import { buildDocx, TINY_PNG_BASE64 } from './helpers/build-docx'

const V_NS =
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
  'xmlns:w10="urn:schemas-microsoft-com:office:word"'

// A4-ish page with a 84pt (1680 twips) left margin
const SECT =
  '<w:sectPr><w:pgSz w:w="11910" w:h="16840"/>' +
  '<w:pgMar w:top="1100" w:right="1480" w:bottom="280" w:left="1680" w:header="902" w:footer="0" w:gutter="0"/></w:sectPr>'

const svgOf = (dataUrl: string | undefined): string =>
  decodeURIComponent((dataUrl ?? '').replace('data:image/svg+xml,', ''))

const group = (style: string, coords: string, inner: string): string =>
  `<w:pict><v:group ${V_NS} style="${style}" ${coords}>${inner}</v:group></w:pict>`

describe('VML path coordinates', () => {
  it('counts a path from the shape coordinate origin', () => {
    expect(vmlPathToNormD('m100,50l200,50,200,150e', 100, 100, 100, 50)).toBe('M 0 0 L 1 0 L 1 1')
    expect(vmlPathToNormD('m100,50l200,50', 100, 100)).toBe('M 1 0.5 L 2 0.5')
  })

  it('draws a path over its own extent, past the shape box when the path leaves it', () => {
    const svg = vmlPathSvg(
      { path: 'm0,-50l100,100e', coordsize: '100,100', filled: 'f' },
      { weight: '0.75pt', color: '#000000' },
      {},
      200,
      100,
    )
    expect(svg).not.toBeNull()
    // the stroke is 1px: the image starts 1.5px outside the path extent
    expect(svg!.xPx).toBe(-1.5)
    expect(svg!.yPx).toBe(-51.5)
    expect(svg!.widthPx).toBe(203)
    expect(svg!.heightPx).toBe(153)
    expect(svgOf(svg!.dataUrl)).toContain('d="M 0 -50 L 200 100"')
    expect(svgOf(svg!.dataUrl)).toContain('fill="none" stroke="#000000" stroke-width="1"')
  })

  it('draws nothing for an unstroked white or unfilled path', () => {
    const a = { path: 'm0,0l10,10e', coordsize: '10,10', stroked: 'f' }
    expect(vmlPathSvg(a, {}, {}, 10, 10)).toBeNull()
    expect(vmlPathSvg({ ...a, filled: 'f' }, {}, {}, 10, 10)).toBeNull()
    expect(vmlPathSvg({ ...a, fillcolor: '#000000' }, {}, {}, 10, 10)).not.toBeNull()
  })

  it('turns and mirrors a path about its shape box', () => {
    const d = (style: string) =>
      svgOf(
        vmlPathSvg(
          { path: 'm0,0l100,0e', coordsize: '100,100', filled: 'f', style },
          {},
          {},
          100,
          100,
        )?.dataUrl,
      )
    expect(d('rotation:90')).toContain('d="M 100 0 L 100 100"')
    expect(d('flip:x y')).toContain('d="M 100 100 L 0 100"')
  })

  it('strokes a line with the weight and color of its v:stroke child', () => {
    const svg = vmlLineSvg({}, { weight: '1.5pt', color: 'red' }, 10, 20, 110, 20)
    expect(svgOf(svg!.dataUrl)).toContain('stroke="#FF0000" stroke-width="2"')
    expect(svg!.xPx).toBe(8)
    expect(svg!.widthPx).toBe(104)
    expect(vmlLineSvg({ stroked: 'f' }, {}, 0, 0, 10, 0)).toBeNull()
    // a quarter turn about the middle stands the line up
    expect(svgOf(vmlLineSvg({ style: 'rotation:90' }, {}, 0, 50, 100, 50)!.dataUrl)).toContain(
      'x1="50" y1="0" x2="50" y2="100"',
    )
  })
})

describe('VML groups of freeform shapes', () => {
  // 100pt x 50pt group over 2000 x 1000 units starting at (4000, 100): 1 unit = 1/15 px
  const PAGE_GROUP =
    'position:absolute;margin-left:300pt;margin-top:15pt;width:100pt;height:50pt;' +
    'mso-position-horizontal-relative:page'
  const COORDS = 'coordorigin="4000,100" coordsize="2000,1000"'
  const pathShape =
    '<v:shape style="position:absolute;left:4000;top:100;width:1500;height:750" filled="f" stroked="t" ' +
    'coordorigin="4000,100" coordsize="1500,750" path="m4000,100l5500,850e">' +
    '<v:stroke weight="0.75pt" color="#000000"/></v:shape>'

  it('places a path shape from the page edge when its group is page-relative', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${group(PAGE_GROUP, COORDS, pathShape)}</w:r></w:p>`,
        sectPrXml: SECT,
      }),
    )
    const box = doc.blocks[0]?.textboxes?.[0]
    expect(box?.floating).toBe(true)
    expect(svgOf(box?.fillImageDataUrl)).toContain('d="M 0 0 L 100 50"')
    // 300pt from the page = 216pt from the column: 288px, less the 1.5px stroke margin
    expect(box?.offsetXEmu).toBe(Math.round((288 - 1.5) * 9525))
    expect(box?.offsetYEmu).toBe(Math.round((20 - 1.5) * 9525))
    expect(box?.widthPx).toBe(103)
    expect(box?.heightPx).toBe(53)
  })

  it('aligns a group by keyword on the page, unless its width is a percent of the page', async () => {
    const tb =
      '<v:shape type="#_x0000_t202" style="position:absolute;left:4000;top:100;width:300;height:300">' +
      '<v:textbox><w:txbxContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>'
    const centered =
      'position:absolute;margin-left:0;margin-top:0;width:100pt;height:50pt;' +
      'mso-position-horizontal:center;mso-position-horizontal-relative:page'
    const xOf = async (style: string) =>
      (
        await parseDocx(
          await buildDocx({
            bodyXml: `<w:p><w:r>${group(style, COORDS, tb)}</w:r></w:p>`,
            sectPrXml: SECT,
          }),
        )
      ).blocks[0]?.textboxes?.[0]?.offsetXEmu
    // (11910 twips - 100pt) / 2 from the page edge, less the 84pt margin
    expect(await xOf(centered)).toBe(Math.round((11910 * 635 - 133 * 9525) / 2 - 1680 * 635))
    // a page-wide group has no declared width to centre: it starts at the page edge
    expect(await xOf(`${centered};mso-width-percent:1000`)).toBe(-1680 * 635)
  })

  it('draws a v:line of the group between its style corners or its from / to points', async () => {
    const lines =
      '<v:line style="position:absolute;left:4300;top:400;width:0;height:300" stroked="t"/>' +
      '<v:line from="4000,100" to="6000,100" stroked="t"/>'
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${group(PAGE_GROUP, COORDS, lines)}</w:r></w:p>`,
        sectPrXml: SECT,
      }),
    )
    const boxes = doc.blocks[0]?.textboxes ?? []
    expect(boxes).toHaveLength(2)
    // the group extent is whole px (133 x 67), so a unit is a little under 1/15 px
    expect(svgOf(boxes[0]?.fillImageDataUrl)).toContain(
      'x1="307.95" y1="40.1" x2="307.95" y2="60.2"',
    )
    expect(svgOf(boxes[1]?.fillImageDataUrl)).toContain('x1="288" y1="20" x2="421" y2="20"')
  })

  it('keeps a text box of the group at the insets its v:textbox declares', async () => {
    const tb =
      '<v:shape type="#_x0000_t202" style="position:absolute;left:4000;top:100;width:300;height:300" filled="f" stroked="f">' +
      '<v:textbox inset="0mm,1pt,0mm,0mm"><w:txbxContent><w:p><w:r><w:t>5</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>'
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${group(PAGE_GROUP, COORDS, tb)}</w:r></w:p>`,
        sectPrXml: SECT,
      }),
    )
    const box = doc.blocks[0]?.textboxes?.[0]
    expect(box?.paras[0]?.runs[0]?.text).toBe('5')
    expect([box?.insetLeftPx, box?.insetTopPx, box?.insetRightPx, box?.insetBottomPx]).toEqual([
      0, 1.33, 0, 0,
    ])
  })

  it('floats the picture and text box of a floating group next to the paragraph text', async () => {
    const pic =
      '<v:shape type="#_x0000_t75" style="position:absolute;left:4000;top:100;width:300;height:300">' +
      '<v:imagedata r:id="rIdPic"/></v:shape>' +
      '<v:shape type="#_x0000_t202" style="position:absolute;left:4000;top:100;width:300;height:300" filled="f" stroked="f">' +
      '<v:textbox inset="0mm,0mm,0mm,0mm"><w:txbxContent><w:p><w:r><w:t>5</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>'
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:r>${group(PAGE_GROUP, COORDS, pic)}</w:r>` +
          '<w:r><w:t>A. 2 +</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>B. 4 +</w:t></w:r></w:p>',
        sectPrXml: SECT,
        extraRels:
          '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic.png"/>',
        binaryParts: [
          {
            path: 'word/media/pic.png',
            base64: TINY_PNG_BASE64,
            extension: 'png',
            contentType: 'image/png',
          },
        ],
      }),
    )
    const block = doc.blocks[0]
    expect(block?.type).toBe('passthrough')
    const boxes = block?.textboxes ?? []
    expect(boxes).toHaveLength(2)
    expect(boxes[0]?.fillImageDataUrl).toContain('data:image/png')
    expect(boxes[1]?.paras[0]?.runs[0]?.text).toBe('5')
    expect(boxes[0]?.offsetXEmu).toBe(288 * 9525)
    // the tabbed text keeps the paragraph's tab grid instead of a box line
    expect(block?.strayRuns?.map((r) => r.text).join('')).toBe('A. 2 +\tB. 4 +')
  })

  it('floats a picture that follows a nested group inside its floating group', async () => {
    const inner =
      '<v:group style="position:absolute;left:4000;top:100;width:300;height:300" coordsize="300,300">' +
      '<v:line style="position:absolute;left:0;top:0;width:300;height:0" stroked="t"/></v:group>' +
      '<v:shape type="#_x0000_t75" style="position:absolute;left:4400;top:100;width:300;height:300">' +
      '<v:imagedata r:id="rIdPic"/></v:shape>' +
      '<v:shape type="#_x0000_t202" style="position:absolute;left:4400;top:100;width:300;height:300" filled="f" stroked="f">' +
      '<v:textbox><w:txbxContent><w:p><w:r><w:t>5</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>'
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${group(PAGE_GROUP, COORDS, inner)}</w:r><w:r><w:t>A. 2 +</w:t></w:r></w:p>`,
        sectPrXml: SECT,
        extraRels:
          '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic.png"/>',
        binaryParts: [
          {
            path: 'word/media/pic.png',
            base64: TINY_PNG_BASE64,
            extension: 'png',
            contentType: 'image/png',
          },
        ],
      }),
    )
    const block = doc.blocks[0]
    expect(block?.type).toBe('passthrough')
    expect(block?.textboxes?.some((b) => b.fillImageDataUrl?.includes('data:image/png'))).toBe(true)
  })

  it('starts an inline canvas at its paragraph indent', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:ind w:left="3000"/></w:pPr><w:r>' +
          group(
            'width:100pt;height:50pt',
            'coordsize="2000,1000"',
            '<v:line style="position:absolute;left:0;top:0;width:2000;height:0" stroked="t"/>',
          ) +
          '</w:r></w:p>',
      }),
    )
    const boxes = doc.blocks[0]?.textboxes ?? []
    // the canvas spacer, then the line 200px (3000 twips) in
    expect(boxes[0]?.widthPx).toBe(133)
    expect(svgOf(boxes[1]?.fillImageDataUrl)).toContain('x1="200" y1="0" x2="333" y2="0"')
  })
})

describe('floating VML shapes outside a group', () => {
  const freeform = (extra = ''): string =>
    `<w:pict><v:shape ${V_NS} style="position:absolute;margin-left:208pt;margin-top:3pt;width:75pt;height:60pt;` +
    'mso-position-horizontal-relative:page" filled="f" stroked="t" coordorigin="4160,76" coordsize="1500,1200" ' +
    'path="m4160,76l4160,1276m4160,1276l5660,676m5660,676l4160,76e">' +
    `<v:stroke weight="0.75pt" color="#000000"/><v:imagedata o:title=""/>${extra}</v:shape></w:pict>`

  it('draws a stroked path whose color sits on the v:stroke child', async () => {
    const doc = await parseDocx(
      await buildDocx({ bodyXml: `<w:p><w:r>${freeform()}</w:r></w:p>`, sectPrXml: SECT }),
    )
    const block = doc.blocks[0]
    expect(block?.label).toBe('Text box')
    const box = block?.textboxes?.[0]
    expect(svgOf(box?.fillImageDataUrl)).toContain(
      'd="M 0 0 L 0 80 M 0 80 L 100 40 M 100 40 L 0 0"',
    )
    // 208pt from the page = 124pt from the column
    expect(box?.offsetXEmu).toBe(Math.round(124 * 12700 - 1.5 * 9525))
    expect(box?.bandBottomPx).toBeUndefined()
  })

  it('reserves the flow under a path wrapped top and bottom', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${freeform('<w10:wrap type="topAndBottom"/>')}</w:r></w:p>`,
        sectPrXml: SECT,
      }),
    )
    const box = doc.blocks[0]?.textboxes?.[0]
    // top 4px less the stroke margin, 80px tall plus the margin on both sides
    expect(box?.bandTopPx).toBe(3)
    expect(box?.bandBottomPx).toBe(86)
  })

  it('draws a line placed by its style box over the tabbed text of its paragraph', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="2640"/></w:tabs></w:pPr><w:r><w:pict>' +
          `<v:line ${V_NS} style="position:absolute;margin-left:339pt;margin-top:9pt;height:0pt;width:6pt;` +
          'mso-position-horizontal-relative:page" stroked="t"><v:stroke weight="0.5pt" color="#000000"/></v:line>' +
          '</w:pict></w:r><w:r><w:t>A. 0</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>B. 1</w:t></w:r></w:p>',
        sectPrXml: SECT,
      }),
    )
    const block = doc.blocks[0]
    expect(block?.label).toBe('Text box')
    expect(block?.textboxes).toHaveLength(1)
    expect(svgOf(block?.textboxes?.[0]?.fillImageDataUrl)).toContain('x1="0" y1="0" x2="8" y2="0"')
    expect(block?.strayRuns?.map((r) => r.text).join('')).toBe('A. 0\tB. 1')
    expect(block?.anchorLine?.format?.tabStops).toEqual([{ pos: 2640, val: 'left' }])
  })

  it('runs a stroked path past its box even when the color sits on the shape', async () => {
    const pict =
      `<w:pict><v:shape ${V_NS} style="position:absolute;margin-left:10pt;margin-top:30pt;width:75pt;height:75pt" ` +
      'filled="f" strokecolor="#ff0000" strokeweight="1.5pt" coordorigin="100,100" coordsize="100,100" ' +
      'path="m100,50l200,200e"/></w:pict>'
    const doc = await parseDocx(await buildDocx({ bodyXml: `<w:p><w:r>${pict}</w:r></w:p>` }))
    const box = doc.blocks[0]?.textboxes?.[0]
    expect(svgOf(box?.fillImageDataUrl)).toContain('d="M 0 -50 L 100 100"')
    expect(svgOf(box?.fillImageDataUrl)).toContain('stroke="#ff0000" stroke-width="2"')
    // 40px down, less the half box the path starts above it and the stroke margin
    expect(box?.offsetYEmu).toBe(Math.round((40 - 50 - 2) * 9525))
  })

  it('keeps the shape image for an offset path with a gradient or no coordinate size', async () => {
    const shape = (attrs: string, child: string) =>
      `<w:p><w:r><w:pict><v:shape ${V_NS} style="position:absolute;margin-left:10pt;margin-top:30pt;width:75pt;height:75pt" ` +
      `coordorigin="100,100" ${attrs} path="m100,100l200,100,200,200xe">${child}</v:shape></w:pict></w:r></w:p>`
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          shape(
            'coordsize="100,100" stroked="f" fillcolor="#ff0000"',
            '<v:fill type="gradient" color2="#0000ff"/>',
          ) + shape('strokecolor="#ff0000"', ''),
      }),
    )
    expect(svgOf(doc.blocks[0]?.textboxes?.[0]?.fillImageDataUrl)).toContain('linearGradient')
    expect(svgOf(doc.blocks[1]?.textboxes?.[0]?.fillImageDataUrl)).toContain('<path')
  })

  it('still runs an offset path past its box when its gradient is unpainted; a bare v:imagedata does not stop the gradient image', async () => {
    const shape = (attrs: string, child: string) =>
      `<w:p><w:r><w:pict><v:shape ${V_NS} style="position:absolute;margin-left:10pt;margin-top:30pt;width:75pt;height:75pt" ` +
      `coordorigin="100,100" coordsize="100,100" strokecolor="#ff0000" ${attrs} path="m100,50l200,200e">${child}</v:shape></w:pict></w:r></w:p>`
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          shape('filled="f"', '<v:fill type="gradient" color2="#0000ff"/>') +
          shape(
            'fillcolor="#00ff00"',
            '<v:fill type="gradient" color2="#0000ff"/><v:imagedata o:title=""/>',
          ),
      }),
    )
    expect(svgOf(doc.blocks[0]?.textboxes?.[0]?.fillImageDataUrl)).toContain('M 0 -50 L 100 100')
    expect(svgOf(doc.blocks[1]?.textboxes?.[0]?.fillImageDataUrl)).toContain('linearGradient')
  })

  it('draws a line that shares its paragraph with a text box, mirrored by its flip', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:r><w:pict><v:shape ${V_NS} type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:0;width:60pt;height:30pt">` +
          '<v:textbox><w:txbxContent><w:p><w:r><w:t>label</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>' +
          `<w:r><w:pict><v:line ${V_NS} style="position:absolute;margin-left:0;margin-top:0;width:75pt;height:30pt;flip:y" stroked="t"/></w:pict></w:r></w:p>`,
      }),
    )
    const boxes = doc.blocks[0]?.textboxes ?? []
    expect(boxes).toHaveLength(2)
    expect(svgOf(boxes[1]?.fillImageDataUrl)).toContain('x1="0" y1="40" x2="100" y2="0"')
  })

  it('leaves a horizontal rule with from / to points on the rule path', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:r><w:pict><v:line ${V_NS} style="position:absolute" from="0,6pt" to="300pt,6pt" ` +
          'strokecolor="#333333" strokeweight="1pt"/></w:pict></w:r></w:p>',
      }),
    )
    expect(doc.blocks[0]?.label).toBe('Drawing object')
    expect(doc.blocks[0]?.ruleWidthPx).toBe(400)
  })
})
