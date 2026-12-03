import { describe, expect, it } from 'vitest'
import { animFrameAt, animSchemeColors, parProgram } from '../src/anim-behaviors'

// effect nodes as PowerPoint for Mac writes them, target elements left out
const T = '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>'
const A = (...names: string[]) =>
  `<p:attrNameLst>${names.map((n) => `<p:attrName>${n}</p:attrName>`).join('')}</p:attrNameLst>`
const ctn = (dur: number, attrs = '', delay?: number) =>
  delay == null
    ? `<p:cTn dur="${dur}"${attrs}/>`
    : `<p:cTn dur="${dur}"${attrs}><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>`
const HOLD = ' fill="hold"'
const VISIBLE = `<p:set><p:cBhvr>${ctn(1, HOLD, 0)}${T}${A('style.visibility')}</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`
const HIDE_AT_END = `<p:set><p:cBhvr>${ctn(1, HOLD, 999)}${T}${A('style.visibility')}</p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>`
const par = (head: string, body: string) =>
  `<p:par><p:cTn ${head} fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`
const anim = (attrs: string, timing: string, name: string, more = '') =>
  `<p:anim ${attrs} calcmode="lin" valueType="num"><p:cBhvr${more}>${timing}${T}${A(name)}</p:cBhvr></p:anim>`

const box = { x: 0.5, y: 0.5, w: 0.2, h: 0.1 }
const play = (xml: string) => {
  const program = parProgram(xml)
  expect(program).not.toBeNull()
  return { program: program!, at: (ms: number) => animFrameAt(program!, ms, box) }
}

describe('effects PowerPoint writes with from/to/by moves, set positions and stepped values', () => {
  it('Flip turns the target over and back while it drops in and spins once', () => {
    const { program, at } = play(
      par(
        'presetID="56" presetClass="entr" presetSubtype="0"',
        VISIBLE +
          anim('by="(-#ppt_w*2)"', ctn(500, ' autoRev="1"' + HOLD, 0), 'ppt_w', ' rctx="PPT"') +
          anim('by="(#ppt_w*0.50)"', ctn(500, ' decel="50000" autoRev="1"' + HOLD, 0), 'ppt_x') +
          anim('from="(-#ppt_h/2)" to="(#ppt_y)"', ctn(1000, HOLD, 0), 'ppt_y') +
          `<p:animRot by="21600000"><p:cBhvr>${ctn(1000, HOLD, 0)}${T}${A('r')}</p:cBhvr></p:animRot>`,
      ),
    )
    expect(program.durMs).toBe(1000)
    expect(at(0).dy).toBeCloseTo(-0.05 - 0.5)
    expect(at(250).scaleX).toBeCloseTo(0)
    expect(at(500).scaleX).toBeCloseTo(-1)
    expect(at(500).dx).toBeCloseTo(0.1)
    const end = at(1000)
    expect([end.dx, end.dy, end.scaleX, end.rotationDeg].map((v) => +v.toFixed(6))).toEqual([
      0, 0, 1, 360,
    ])
  })

  it('Zip holds the target at the middle of the slide, then brings it home', () => {
    const { at } = play(
      par(
        'presetID="51" presetClass="entr" presetSubtype="0"',
        VISIBLE +
          `<p:set><p:cBhvr>${ctn(770, HOLD)}${T}${A('ppt_x')}</p:cBhvr><p:to><p:strVal val="(0.5)"/></p:to></p:set>` +
          anim('from="(0.5)" to="(#ppt_x)"', ctn(1230, ' accel="100000"' + HOLD, 770), 'ppt_x') +
          `<p:set><p:cBhvr>${ctn(770, HOLD)}${T}${A('ppt_y')}</p:cBhvr><p:to><p:strVal val="(#ppt_y+0.4)"/></p:to></p:set>` +
          anim(
            'from="(#ppt_y+0.4)" to="(#ppt_y)"',
            ctn(1230, ' accel="100000"' + HOLD, 770),
            'ppt_y',
          ),
      ),
    )
    const wide = { ...box, x: 0.2 }
    const program = parProgram(
      par(
        'presetID="51" presetClass="entr" presetSubtype="0"',
        `<p:set><p:cBhvr>${ctn(770, HOLD)}${T}${A('ppt_x')}</p:cBhvr><p:to><p:strVal val="(0.5)"/></p:to></p:set>` +
          anim('from="(0.5)" to="(#ppt_x)"', ctn(1230, HOLD, 770), 'ppt_x'),
      ),
    )!
    expect(animFrameAt(program, 300, wide).dx).toBeCloseTo(0.3)
    expect(animFrameAt(program, 2000, wide).dx).toBeCloseTo(0)
    expect(at(300).dy).toBeCloseTo(0.4)
    expect(at(2000).dy).toBeCloseTo(0)
  })

  it('Light Speed runs in from the left edge, leans over to the right and stands up again', () => {
    const { at } = play(
      par(
        'presetID="34" presetClass="entr" presetSubtype="0"',
        VISIBLE +
          anim('from="(-#ppt_w/2)" to="(#ppt_x)"', ctn(600, HOLD, 0), 'ppt_x') +
          anim('from="0" to="-1.0"', ctn(200, ' decel="50000" autoRev="1"' + HOLD, 600), 'xshear') +
          anim(
            'by="(#ppt_h/3+#ppt_w*0.1)"',
            ctn(200, ' decel="100000" autoRev="1"' + HOLD, 600),
            'ppt_x',
            ' additive="sum"',
          ),
      ),
    )
    expect(at(0).dx).toBeCloseTo(-0.1 - 0.5)
    expect(at(600).dx).toBeCloseTo(0)
    expect(at(800).dx).toBeCloseTo(0.1 / 3 + 0.02)
    expect(at(1000).dx).toBeCloseTo(0)
    expect(at(300).shearX).toBe(0)
    expect(at(600).shearX).toBeCloseTo(0)
    // xshear is a tangent: at -1 the top edge is a whole height to the right of the bottom one
    expect(at(800).shearX).toBeCloseTo(-1)
    expect(at(700).shearX).toBeLessThan(-0.5)
    expect(at(1000).shearX).toBeCloseTo(0)
  })

  it('a slant that is set holds, and one that lets go is dropped', () => {
    const set = (fill: string) =>
      play(
        par(
          'presetID="1" presetClass="emph" presetSubtype="0"',
          `<p:set><p:cBhvr>${ctn(100, fill, 0)}${T}${A('xshear')}</p:cBhvr><p:to><p:strVal val="0.5"/></p:to></p:set>`,
        ),
      ).at
    expect(set(HOLD)(50).shearX).toBeCloseTo(0.5)
    expect(set(HOLD)(400).shearX).toBeCloseTo(0.5)
    expect(set(' fill="remove"')(400).shearX).toBe(0)
  })

  it('Swish starts turned and Shimmer comes back to rest', () => {
    const swish = play(
      par(
        'presetID="38" presetClass="entr" presetSubtype="0" accel="50000"',
        VISIBLE +
          `<p:set><p:cBhvr>${ctn(455, HOLD, 0)}${T}${A('style.rotation')}</p:cBhvr><p:to><p:strVal val="-45.0"/></p:to></p:set>`,
      ),
    )
    expect(swish.at(100).rotationDeg).toBe(-45)
    const shimmer = play(
      par(
        'presetID="36" presetClass="emph" presetSubtype="0"',
        `<p:animScale><p:cBhvr>${ctn(250, ' autoRev="1"' + HOLD, 0)}${T}</p:cBhvr><p:to x="80000" y="100000"/></p:animScale>` +
          anim('by="(#ppt_w*0.10)"', ctn(250, ' autoRev="1"' + HOLD, 0), 'ppt_x') +
          `<p:animRot by="-480000"><p:cBhvr>${ctn(250, ' autoRev="1"' + HOLD, 0)}${T}${A('r')}</p:cBhvr></p:animRot>`,
      ),
    )
    const mid = shimmer.at(250)
    expect([mid.scaleX, mid.dx, mid.rotationDeg].map((v) => +v.toFixed(6))).toEqual([0.8, 0.02, -8])
    const end = shimmer.at(500)
    expect([end.scaleX, end.dx, end.rotationDeg].map((v) => +v.toFixed(6))).toEqual([1, 0, 0])
  })

  it('Flash Once is hidden, shown, then gone', () => {
    const { at } = play(
      par(
        'presetID="11" presetClass="exit" presetSubtype="0"',
        `<p:anim calcmode="discrete" valueType="str"><p:cBhvr>${ctn(1000)}${T}${A('style.visibility')}</p:cBhvr>` +
          '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="hidden"/></p:val></p:tav>' +
          '<p:tav tm="50000"><p:val><p:strVal val="visible"/></p:val></p:tav></p:tavLst></p:anim>' +
          HIDE_AT_END,
      ),
    )
    expect(at(100).visible).toBe(false)
    expect(at(600).visible).toBe(true)
    expect(at(1000).visible).toBe(false)
  })

  it('Color Reveal flashes two theme colours and lets go of them', () => {
    const clr = (name: string) =>
      `<p:anim calcmode="discrete" valueType="clr"><p:cBhvr>${ctn(80)}${T}${A(name)}</p:cBhvr><p:tavLst>` +
      '<p:tav tm="0"><p:val><p:clrVal><a:schemeClr val="accent2"/></p:clrVal></p:val></p:tav>' +
      '<p:tav tm="50000"><p:val><p:clrVal><a:schemeClr val="hlink"/></p:clrVal></p:val></p:tav></p:tavLst></p:anim>'
    const { program, at } = play(
      par(
        'presetID="27" presetClass="entr" presetSubtype="0"',
        VISIBLE +
          clr('style.color') +
          clr('fillcolor') +
          `<p:set><p:cBhvr>${ctn(80)}${T}${A('fill.type')}</p:cBhvr><p:to><p:strVal val="solid"/></p:to></p:set>`,
      ),
    )
    expect(at(10).colors.fill).toEqual({ to: { color: { scheme: 'accent2' }, t: 1 } })
    expect(at(50).colors.text).toEqual({ to: { color: { scheme: 'hlink' }, t: 1 } })
    expect(at(100).colors).toEqual({})
    expect(animSchemeColors(program, { accent2: 'ED7D31', hlink: '0563C1' })).toEqual({
      accent2: 'ED7D31',
      hlink: '0563C1',
    })
  })

  it('Random Effect, whose effect PowerPoint picks when it plays, just appears', () => {
    const { at } = play(
      par(
        'presetID="24" presetClass="entr" presetSubtype="0"',
        VISIBLE +
          `<p:anim to="" calcmode="lin" valueType="num"><p:cBhvr>${ctn(1, HOLD)}${T}<p:attrNameLst><p:attrName/></p:attrNameLst></p:cBhvr></p:anim>`,
      ),
    )
    expect(at(1).visible).toBe(true)
  })

  const style = (name: string, val: string, timing: string) =>
    `<p:set><p:cBhvr override="childStyle">${timing}${T}${A(name)}</p:cBhvr><p:to><p:strVal val="${val}"/></p:to></p:set>`
  const forever = '<p:cTn dur="indefinite"/>'

  it('Bold Reveal, Change Font Style and Change Font set the text\u2019s font for good', () => {
    const reveal = play(
      par(
        'presetID="15" presetClass="emph" presetSubtype="0"',
        style('style.fontWeight', 'bold', forever),
      ),
    )
    expect(reveal.program.durMs).toBe(0)
    expect(reveal.at(0).text).toEqual({ bold: true })
    const restyled = play(
      par(
        'presetID="5" presetClass="emph" presetSubtype="1"',
        style('style.fontStyle', 'normal', forever) +
          style('style.fontWeight', 'bold', forever) +
          style('style.textDecorationUnderline', 'false', forever),
      ),
    )
    expect(restyled.at(0).text).toEqual({ italic: false, bold: true, underline: false })
    const font = play(
      par(
        'presetID="2" presetClass="emph" presetSubtype="0"',
        style('style.fontFamily', 'Times New Roman', forever),
      ),
    )
    expect(font.at(0).text).toEqual({ font: 'Times New Roman' })
  })

  it('Bold Flash is bold for a tenth of its length and ends as it began', () => {
    const { at } = play(
      par(
        'presetID="10" presetClass="emph" presetSubtype="0"',
        `<p:anim calcmode="discrete" valueType="str"><p:cBhvr override="childStyle">${ctn(2000, HOLD)}${T}${A('style.fontWeight')}</p:cBhvr><p:tavLst>` +
          ['0:normal', '50000:bold', '60000:normal', '100000:normal']
            .map((s) => s.split(':'))
            .map(([tm, v]) => `<p:tav tm="${tm}"><p:val><p:strVal val="${v}"/></p:val></p:tav>`)
            .join('') +
          '</p:tavLst></p:anim>',
      ),
    )
    expect(at(500).text).toEqual({ bold: false })
    expect(at(1100).text).toEqual({ bold: true })
    expect(at(1300).text).toEqual({ bold: false })
    expect(at(2000).text).toEqual({ bold: false })
  })

  it('Grow With Color grows the text to one and a half times its size as it takes the colour', () => {
    const { at } = play(
      par(
        'presetID="28" presetClass="emph" presetSubtype="0"',
        `<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle">${ctn(500, HOLD)}${T}${A('style.color')}</p:cBhvr><p:to><a:schemeClr val="accent2"/></p:to></p:animClr>` +
          `<p:anim to="1.5" calcmode="lin" valueType="num"><p:cBhvr override="childStyle">${ctn(500, HOLD)}${T}${A('style.fontSize')}</p:cBhvr></p:anim>`,
      ),
    )
    expect(at(0).text).toEqual({ size: 1 })
    expect(at(250).text?.size).toBeCloseTo(1.25)
    expect(at(500).text?.size).toBeCloseTo(1.5)
    expect(at(500).colors.text).toEqual({ to: { color: { scheme: 'accent2' }, t: 1 } })
  })

  it('Brush on Underline and Style Emphasis hold what they set', () => {
    const underline = play(
      par(
        'presetID="18" presetClass="emph" presetSubtype="0"',
        style('style.textDecorationUnderline', 'true', ctn(500, HOLD)),
      ),
    )
    expect(underline.at(500).text).toEqual({ underline: true })
    const emphasis = play(
      par(
        'presetID="31" presetClass="emph" presetSubtype="0"',
        `<p:set><p:cBhvr override="childStyle">${ctn(500, HOLD)}${T}${A('style.color')}</p:cBhvr><p:to><p:clrVal><a:schemeClr val="accent2"/></p:clrVal></p:to></p:set>` +
          style('style.fontStyle', 'italic', ctn(500, HOLD)) +
          style('style.fontWeight', 'bold', ctn(500, HOLD)) +
          style('style.textDecorationUnderline', 'true', ctn(500, HOLD)),
      ),
    )
    const end = emphasis.at(500)
    expect(end.text).toEqual({ italic: true, bold: true, underline: true })
    expect(end.colors.text).toEqual({ to: { color: { scheme: 'accent2' }, t: 1 } })
  })

  it('still refuses what it does not know: an attribute with no meaning here', () => {
    expect(
      parProgram(
        par(
          'presetID="99" presetClass="emph" presetSubtype="0"',
          style('style.unheardOf', 'x', ctn(500, HOLD)),
        ),
      ),
    ).toBeNull()
  })
})
