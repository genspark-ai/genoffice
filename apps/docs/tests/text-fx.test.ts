/** Text Effects: an outline, a shadow, a reflection and a glow go on the selected text, show, and reach the save as the text's own. */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { parseDocx, saveDocx, type ThemeColors } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { clearMultiSelect, selectRanges } from '../src/renderer/editor/multi-select'
import {
  REFLECTION_PRESETS,
  SHADOW_PRESETS,
  TEXT_FX_PRESETS,
  applyTextFx,
  applyTextFxPreset,
  changeTextFx,
  glowOf,
  FOCUS_DIRECTIONS,
  GRADIENT_PRESETS,
  LINEAR_DIRECTIONS,
  brightened,
  gradientDirectionOf,
  gradientDirectionsOf,
  gradientPresetOf,
  gradientTypeOf,
  sameTextFx,
  shadowPresetOf,
  textFillOf,
  textFillShownOf,
  textFxDecls,
  textFxOf,
  textFxShown,
  withAddedStop,
  withGradientAngle,
  withGradientDirection,
  withGradientType,
  withStop,
  withoutStop,
  type TextFx,
  glowPresetsOf,
  reflectionPresetOf,
} from '../src/renderer/editor/text-fx'

/** a two-stop linear gradient from a light tint of a colour to the colour */
const linearOf = (color: string, angleDeg: number) => ({
  kind: 'gradient' as const,
  stops: [
    { pos: 0, color: brightened(color, 60) },
    { pos: 1, color },
  ],
  angleDeg,
})

const NONE = { outline: null, shadow: null, glow: null, reflection: null }
const FX = {
  outline: { color: 'FF0000', widthPt: 1.5 },
  shadow: SHADOW_PRESETS[0].shadow,
  glow: glowOf('4472C4', 8),
  reflection: null,
}

describe('text effects', () => {
  let editor: Editor
  beforeEach(() => {
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'plain fancy text' }] }],
      },
    })
  })
  afterEach(() => editor.destroy())

  const savedRuns = () => {
    const first = pmDocToSavePlan(editor.getJSON() as PmNode, []).saveBlocks[0]
    return first.kind === 'generated' ? (first.block.runs ?? []) : []
  }

  it('puts the effects on the selection only, and reads them back from it', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    expect(textFxOf(editor)).toEqual(NONE)
    applyTextFx(editor, FX)
    expect(sameTextFx(textFxOf(editor), FX)).toBe(true)
    const runs = savedRuns()
    expect(runs.map((r) => r.text)).toEqual(['plain ', 'fancy', ' text'])
    expect(runs[1]).toMatchObject({
      textOutline: FX.outline,
      textShadow: FX.shadow,
      glow: FX.glow,
      fxOwn: FX,
    })
    expect(runs[0].fxOwn).toBeUndefined()
  })

  it('draws the shadow and the glow as one text-shadow, the outline as a stroke', () => {
    expect(textFxDecls(NONE)).toEqual([])
    const decls = textFxDecls(FX)
    expect(decls[0]).toBe('-webkit-text-stroke:1.5pt #FF0000')
    // the shadow thrown down and to the right, then the two layers of the halo
    expect(decls[1]).toBe(
      'text-shadow:2.12pt 2.12pt 4pt rgba(0,0,0,0.4),' +
        '0 0 4pt rgba(68,114,196,0.4),0 0 8pt rgba(68,114,196,0.4)',
    )
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, FX)
    const span = editor.view.dom.querySelector('span[style*="text-shadow"]') as HTMLElement
    expect(span.textContent).toBe('fancy')
    expect(span.style.textShadow).toContain('rgba(0,0,0,0.4)')
  })

  it('clears an effect as the text’s own, so the save takes it off', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, FX)
    applyTextFx(editor, { ...FX, glow: null })
    const run = savedRuns()[1]
    expect(run.glow).toBeUndefined()
    expect(run.fxOwn).toEqual({
      outline: FX.outline,
      shadow: FX.shadow,
      glow: null,
      reflection: null,
    })
  })

  it('mirrors the text under itself, fading out where the reflection ends', () => {
    const half = REFLECTION_PRESETS[1].reflection
    expect(textFxDecls({ ...NONE, reflection: half })).toEqual([
      '-webkit-box-reflect:below 0pt linear-gradient(transparent 42%,rgba(0,0,0,0.6))',
    ])
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, { ...NONE, reflection: half })
    expect(textFxOf(editor).reflection).toEqual(half)
    const run = savedRuns()[1]
    expect(run.textReflection).toEqual(half)
    expect(run.fxOwn?.reflection).toEqual(half)
    applyTextFx(editor, NONE)
    expect(savedRuns()[1].textReflection).toBeUndefined()
    expect(savedRuns()[1].fxOwn?.reflection).toBeNull()
  })

  it('applies a preset as its text colour with its effects, and nothing else of the run', () => {
    const preset = TEXT_FX_PRESETS.find((item) => item.id === 'white-outline-glow')!
    editor.commands.setTextSelection({ from: 7, to: 12 })
    editor.commands.setMark('docTextStyle', { sizeHalfPoints: 40 })
    applyTextFx(editor, preset.fx, preset.color)
    const run = savedRuns()[1]
    expect(run).toMatchObject({
      text: 'fancy',
      color: 'FFFFFF',
      sizeHalfPoints: 40,
      textOutline: preset.fx.outline,
      glow: preset.fx.glow,
    })
    // the colour is a text fill, as Word saves a preset
    expect(run.fxOwn?.fill).toBe('FFFFFF')
    expect(savedRuns()[0].color).toBeUndefined()
    expect(savedRuns()[0].fxOwn).toBeUndefined()
    // every preset is told from the others by what it looks like
    const looks = TEXT_FX_PRESETS.map((item) => `${item.color} ${textFxDecls(item.fx).join(';')}`)
    expect(new Set(looks).size).toBe(TEXT_FX_PRESETS.length)
  })

  it('shows the effects of a file and does not claim them as edits', async () => {
    const body =
      '<w:p><w:r><w:rPr><w14:shadow w14:blurRad="38100" w14:dist="25400" w14:dir="5400000">' +
      '<w14:srgbClr w14:val="112233"/></w14:shadow></w:rPr><w:t>shaded</w:t></w:r></w:p>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: body }))
    const doc = blocksToPmDoc(parsed.blocks) as PmNode
    const mark = doc.content?.[0]?.content?.[0]?.marks?.find((m) => m.type === 'docTextStyle')
    expect(JSON.parse(String(mark?.attrs?.textShadow))).toMatchObject({
      color: '112233',
      dirDeg: 90,
    })
    expect(mark?.attrs?.fxOwn ?? null).toBeNull()
  })

  it('shows the reflection of a file and saves the run with it untouched', async () => {
    const body =
      '<w:p><w:r><w:rPr><w14:reflection w14:blurRad="6350" w14:stA="52000" w14:stPos="0" ' +
      'w14:endA="300" w14:endPos="35000" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" ' +
      'w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/></w:rPr>' +
      '<w:t>mirrored</w:t></w:r></w:p>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: body }))
    const doc = blocksToPmDoc(parsed.blocks) as PmNode
    const mark = doc.content?.[0]?.content?.[0]?.marks?.find((m) => m.type === 'docTextStyle')
    expect(JSON.parse(String(mark?.attrs?.textReflection))).toEqual({
      startAlpha: 0.52,
      endPos: 0.35,
      blurPt: 0.5,
      distPt: 0,
    })
    expect(mark?.attrs?.fxOwn ?? null).toBeNull()
    // unchanged, the paragraph is saved from the file's own bytes
    expect(pmDocToSavePlan(doc, parsed.blocks).saveBlocks[0].kind).toBe('original')
  })

  it('applies a look by its id, and keeps its fill through a later change of the effects', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    expect(textFillOf(editor)).toBeNull()
    expect(applyTextFxPreset(editor, 'orange-outline')).toBe(true)
    expect(textFillOf(editor)).toBe('ED7D31')
    expect(savedRuns()[1]).toMatchObject({
      color: 'ED7D31',
      textOutline: { color: 'ED7D31', widthPt: 0.75 },
      fxOwn: { fill: 'ED7D31' },
    })
    applyTextFx(editor, { ...NONE, glow: glowOf('4472C4', 5) })
    expect(savedRuns()[1]).toMatchObject({
      color: 'ED7D31',
      fxOwn: { fill: 'ED7D31', outline: null },
    })
    expect(applyTextFxPreset(editor, 'no-such-look')).toBe(false)
    expect(applyTextFxPreset(editor, undefined)).toBe(false)
  })

  it('leaves text without a fill without one when only effects are set', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, FX)
    expect(savedRuns()[1].fxOwn).not.toHaveProperty('fill')
  })

  it('puts a gradient over the colour, draws it clipped to the glyphs, and saves it as the text’s own', () => {
    const gradient = linearOf('4472C4', 90)
    expect(gradient).toEqual({
      kind: 'gradient',
      stops: [
        { pos: 0, color: 'B4C7E7' },
        { pos: 1, color: '4472C4' },
      ],
      angleDeg: 90,
    })
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, NONE, '4472C4', gradient)
    expect(textFillShownOf(editor)).toEqual(gradient)
    const span = editor.view.dom.querySelector('span[style*="background-clip"]') as HTMLElement
    expect(span.textContent).toBe('fancy')
    expect(span.style.backgroundImage).toMatch(/^linear-gradient\(180deg, rgb\(180, 199, 231\) 0%/)
    expect(span.getAttribute('style')).toMatch(/-webkit-text-fill-color: ?transparent/)
    const run = savedRuns()[1]
    expect(run.color).toBe('4472C4')
    expect(run.textFill).toEqual(gradient)
    expect(run.fxOwn).toMatchObject({ fill: '4472C4', textFill: gradient })
  })

  it('gives a gradient up for a colour picked over it, on the page and in the save', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, NONE, '4472C4', linearOf('4472C4', 0))
    editor.chain().setMark('docTextStyle', { color: 'C00000' }).run()
    expect(textFillShownOf(editor)).toBeNull()
    expect(editor.view.dom.querySelector('span[style*="background-clip"]')).toBeNull()
    const run = savedRuns()[1]
    expect(run.textFill).toBeUndefined()
    expect(run.fxOwn).toMatchObject({ fill: 'C00000', textFill: null })
  })

  it('makes a solid fill see-through over its colour, and takes that off again', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    const seeThrough = { kind: 'solid' as const, color: '4472C4', alpha: 0.6 }
    applyTextFx(editor, NONE, '4472C4', seeThrough)
    expect(textFillShownOf(editor)).toEqual(seeThrough)
    const span = editor.view.dom.querySelector('span[style*="text-fill-color"]') as HTMLElement
    expect(span.textContent).toBe('fancy')
    expect(span.getAttribute('style')).toMatch(/rgba\(68, ?114, ?196, ?0\.6\)/)
    const run = savedRuns()[1]
    expect(run.color).toBe('4472C4')
    expect(run.fxOwn).toMatchObject({ fill: '4472C4', textFill: seeThrough })

    applyTextFx(editor, NONE, undefined, null)
    expect(textFillShownOf(editor)).toBeNull()
    expect(savedRuns()[1].fxOwn).toMatchObject({ fill: '4472C4', textFill: null })
  })

  it('takes a gradient off and keeps it through a change of another effect', () => {
    const gradient = linearOf('4472C4', 45)
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, NONE, '4472C4', gradient)
    applyTextFx(editor, { ...NONE, glow: glowOf('4472C4', 5) })
    expect(savedRuns()[1].fxOwn).toMatchObject({ textFill: gradient })
    expect(textFillShownOf(editor)).toEqual(gradient)
    applyTextFx(editor, NONE, undefined, null)
    expect(textFillShownOf(editor)).toBeNull()
    expect(savedRuns()[1].fxOwn).toMatchObject({ fill: '4472C4', textFill: null })
  })

  it('takes the fill off, shows the glyphs empty, saves w14:noFill, and fills them again', async () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    changeTextFx(editor, { color: '4472C4', outline: FX.outline })
    changeTextFx(editor, { fill: { kind: 'none' } })
    expect(textFxShown(editor)).toMatchObject({ fill: { kind: 'none' }, outline: FX.outline })
    expect(editor.view.dom.innerHTML).toContain('-webkit-text-fill-color: transparent')
    const parsed = await parseDocx(await buildDocx({ bodyXml: '<w:p/>' }))
    const bytes = await saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, []).saveBlocks)
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    expect(xml).toContain('<w14:textFill><w14:noFill/></w14:textFill>')
    changeTextFx(editor, { fill: null })
    expect(textFxShown(editor)).toMatchObject({ color: '4472C4', fill: null, outline: FX.outline })
  })

  it('saves custom stops as the text’s own fill and draws them', () => {
    const two = {
      ...linearOf('0000FF', 0),
      stops: [
        { pos: 0, color: 'FF0000' },
        { pos: 1, color: '0000FF' },
      ],
    }
    const custom = withStop(withAddedStop(two).fill, 1, { pos: 0.3, transparency: 25 }).fill
    editor.commands.setTextSelection({ from: 7, to: 12 })
    applyTextFx(editor, NONE, 'FF0000', withGradientAngle(custom, 30))
    expect(savedRuns()[1].fxOwn).toMatchObject({
      textFill: { kind: 'gradient', angleDeg: 30, stops: custom.stops },
    })
    const span = editor.view.dom.querySelector('span[style*="gradient"]') as HTMLElement
    expect(span.style.backgroundImage).toBe(
      'linear-gradient(120deg, rgb(255, 0, 0) 0%, rgba(128, 0, 128, 0.75) 30%, rgb(0, 0, 255) 100%)',
    )
    // a change of the stops alone, the way the dialog hands it over
    const fewer = withoutStop(custom, 1)
    applyTextFx(editor, NONE, undefined, fewer)
    expect(savedRuns()[1].fxOwn).toMatchObject({ fill: 'FF0000', textFill: fewer })
  })
})

describe('gradient stops of the dialog', () => {
  const two = {
    ...linearOf('0000FF', 0),
    stops: [
      { pos: 0, color: 'FF0000' },
      { pos: 1, color: '0000FF' },
    ],
  }

  it('adds a stop halfway across the widest gap, in the colour between its neighbours', () => {
    const added = withAddedStop(two)
    expect(added.index).toBe(1)
    expect(added.fill.stops).toEqual([
      { pos: 0, color: 'FF0000' },
      { pos: 0.5, color: '800080' },
      { pos: 1, color: '0000FF' },
    ])
    const moved = withStop(added.fill, 1, { pos: 0.2 }).fill
    expect(withAddedStop(moved).fill.stops.map((s) => s.pos)).toEqual([0, 0.2, 0.6, 1])
  })

  it('stops adding at ten and removing at two', () => {
    let fill = two
    for (let i = 0; i < 12; i++) fill = withAddedStop(fill).fill
    expect(fill.stops).toHaveLength(10)
    expect(withoutStop(two, 0)).toBe(two)
    expect(withoutStop(withAddedStop(two).fill, 1)).toEqual(two)
  })

  it('keeps the stops in the order of their places and says where the changed one went', () => {
    const three = withAddedStop(two).fill
    const moved = withStop(three, 0, { pos: 0.75, color: '00ff00', transparency: 40 })
    expect(moved.index).toBe(1)
    expect(moved.fill.stops).toEqual([
      { pos: 0.5, color: '800080' },
      { pos: 0.75, color: '00FF00', alpha: 0.6 },
      { pos: 1, color: '0000FF' },
    ])
    expect(withStop(moved.fill, 1, { transparency: 0 }).fill.stops[1]).toEqual({
      pos: 0.75,
      color: '00FF00',
    })
  })

  it('turns a linear gradient and leaves one from the centre alone', () => {
    expect(withGradientAngle(two, 405).angleDeg).toBe(45)
    expect(withGradientAngle(two, -90).angleDeg).toBe(270)
    const centre = withGradientType(two, 'radial')
    expect(withGradientAngle(centre, 30)).toBe(centre)
  })

  it('changes the type and keeps where a radial or a rectangular gradient starts', () => {
    expect(gradientTypeOf(two)).toBe('linear')
    const radial = withGradientType({ ...two, scaled: true }, 'radial')
    expect(radial).toEqual({ ...two, path: 'circle' })
    const cornered = withGradientDirection(radial, 'fromTopLeft')
    expect(cornered.fillToRect).toEqual({ l: 0, t: 0, r: 100000, b: 100000 })
    const rectangular = withGradientType(cornered, 'rectangular')
    expect(rectangular).toMatchObject({ path: 'rect', fillToRect: cornered.fillToRect })
    expect(gradientTypeOf(rectangular)).toBe('rectangular')
    const path = withGradientType(rectangular, 'path')
    expect(path).toEqual({ ...two, path: 'shape' })
    expect(withGradientType(path, 'linear')).toEqual(two)
    expect(withGradientType(two, 'linear')).toBe(two)
  })

  it('offers eight directions for a linear gradient, five starts for a radial one, none for a path', () => {
    expect(gradientDirectionsOf(two)).toEqual(LINEAR_DIRECTIONS.map((item) => item.id))
    expect(LINEAR_DIRECTIONS.map((item) => item.angleDeg)).toEqual([
      45, 90, 135, 0, 180, 315, 270, 225,
    ])
    expect(gradientDirectionOf(two)).toBe('right')
    expect(withGradientDirection(two, 'upLeft').angleDeg).toBe(225)
    expect(gradientDirectionOf(withGradientAngle(two, 30))).toBeNull()
    const radial = withGradientType(two, 'radial')
    expect(gradientDirectionsOf(radial)).toEqual(FOCUS_DIRECTIONS.map((item) => item.id))
    expect(gradientDirectionOf(radial)).toBe('fromCenter')
    // a direction of another type is not taken
    expect(withGradientDirection(radial, 'down')).toBe(radial)
    expect(withGradientDirection(two, 'fromCenter')).toBe(two)
    const cornered = withGradientDirection(radial, 'fromBottomRight')
    expect(cornered.fillToRect).toEqual({ l: 100000, t: 100000, r: 0, b: 0 })
    expect(gradientDirectionOf(cornered)).toBe('fromBottomRight')
    expect(withGradientDirection(cornered, 'fromCenter')).toEqual(radial)
    const path = withGradientType(two, 'path')
    expect(gradientDirectionsOf(path)).toEqual([])
    expect(gradientDirectionOf(path)).toBeNull()
  })

  it('makes a stop brighter or darker over the colour it had, and a colour picked starts over', () => {
    expect(brightened('4472C4', 95)).toBe('F6F8FC')
    expect(brightened('4472C4', -40)).toBe('294476')
    expect(brightened('4472C4', 100)).toBe('FFFFFF')
    const lit = withStop(two, 1, { brightness: 50 }).fill
    expect(lit.stops[1]).toEqual({ pos: 1, color: '8080FF', base: '0000FF', brightness: 50 })
    // the base stays through a second change, and through a change of something else
    const darker = withStop(lit, 1, { brightness: -50 }).fill
    expect(darker.stops[1]).toEqual({ pos: 1, color: '000080', base: '0000FF', brightness: -50 })
    expect(withStop(darker, 1, { transparency: 20 }).fill.stops[1]).toEqual({
      pos: 1,
      color: '000080',
      alpha: 0.8,
      base: '0000FF',
      brightness: -50,
    })
    expect(withStop(darker, 1, { brightness: 0 }).fill.stops[1]).toEqual({
      pos: 1,
      color: '0000FF',
    })
    expect(withStop(darker, 1, { color: '00ff00' }).fill.stops[1]).toEqual({
      pos: 1,
      color: '00FF00',
    })
  })

  it('builds the preset gradients from an accent colour: five rows, the first Word’s default fill', () => {
    expect(GRADIENT_PRESETS).toHaveLength(5)
    const light = gradientPresetOf('light', '4472c4')
    expect(light.angleDeg).toBe(90)
    expect(light.stops.map((stop) => [stop.pos, stop.brightness])).toEqual([
      [0, 95],
      [0.74, 55],
      [0.83, 55],
      [1, 70],
    ])
    expect(light.stops.every((stop) => stop.base === '4472C4')).toBe(true)
    expect(gradientTypeOf(light)).toBe('linear')
    for (const kind of ['topSpotlight', 'bottomSpotlight', 'radial'] as const) {
      const made = gradientPresetOf(kind, '4472C4')
      expect(gradientTypeOf(made)).toBe('radial')
      expect(made.fillToRect).toBeDefined()
    }
    // a stop at the accent itself carries no brightness
    expect(gradientPresetOf('radial', '4472C4').stops.at(-1)).toEqual({ pos: 1, color: '4472C4' })
  })
})

describe('one change at a time, as the format pane makes them', () => {
  let editor: Editor
  beforeEach(() => {
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'plain fancy text' }] }],
      },
    })
    editor.commands.setTextSelection({ from: 7, to: 12 })
    changeTextFx(editor, { glow: FX.glow, color: 'C00000' })
    editor.commands.setTextSelection({ from: 1, to: 17 })
  })
  afterEach(() => editor.destroy())

  it('says what the selected text agrees on, and leaves open what differs', () => {
    expect(textFxShown(editor)).toEqual({
      outline: null,
      shadow: null,
      reflection: null,
      glow: undefined,
      color: undefined,
      fill: null,
      parts: { shadow: {}, reflection: {}, glow: {} },
    })
  })

  const shadows = () => {
    const first = pmDocToSavePlan(editor.getJSON() as PmNode, []).saveBlocks[0]
    return first.kind === 'generated' ? (first.block.runs ?? []).map((run) => run.textShadow) : []
  }

  it('starts a shadow as the first preset when one value of it is set; Undo takes it off', () => {
    changeTextFx(editor, { parts: { shadow: { blurPt: 10 } } })
    expect(shadows()).toEqual(Array(3).fill({ ...FX.shadow, blurPt: 10 }))
    expect(shadowPresetOf(textFxShown(editor).shadow!)).toBeUndefined()
    editor.commands.undo()
    expect(textFxShown(editor).shadow).toBeNull()
  })

  it('sets one value on shadows that differ, and shows the values they share', () => {
    editor.commands.setTextSelection({ from: 7, to: 12 })
    changeTextFx(editor, { shadow: SHADOW_PRESETS[1].shadow })
    editor.commands.setTextSelection({ from: 1, to: 17 })
    // one piece has a shadow, the others have none: nothing to show
    expect(textFxShown(editor).parts.shadow).toEqual({})
    changeTextFx(editor, { parts: { shadow: { distPt: 8, alpha: 1 } } })
    expect(shadows().map((shadow) => [shadow?.dirDeg, shadow?.distPt, shadow?.alpha])).toEqual([
      [45, 8, undefined],
      [90, 8, undefined],
      [45, 8, undefined],
    ])
    expect(textFxShown(editor).shadow).toBeUndefined()
    expect(textFxShown(editor).parts.shadow).toEqual({
      color: '000000',
      alpha: 1,
      blurPt: 4,
      distPt: 8,
    })
  })

  it('starts a reflection and a glow the same way, the glow in the colour of the theme', () => {
    const theme = { accent1: 'C00000' } as unknown as ThemeColors
    changeTextFx(editor, { parts: { reflection: { endPos: 0.3 } } })
    changeTextFx(editor, { parts: { glow: { radiusPt: 9 } }, theme })
    const { reflection, parts } = textFxShown(editor)
    expect(reflection).toEqual({ ...REFLECTION_PRESETS[0]!.reflection, endPos: 0.3 })
    // the glow there was keeps its colour, the others start in the first accent colour's
    expect(parts.glow).toEqual({ radiusPt: 9, alpha: FX.glow.alpha })
    editor.commands.setTextSelection({ from: 1, to: 3 })
    expect(textFxShown(editor).glow).toEqual({ color: 'C00000', radiusPt: 9, alpha: FX.glow.alpha })
    editor.commands.undo()
    editor.commands.setTextSelection({ from: 1, to: 3 })
    expect(textFxShown(editor).glow).toBeNull()
    expect(textFxShown(editor).reflection).not.toBeNull()
  })

  it('knows each shadow preset by its numbers, in whatever colour', () => {
    for (const { id, shadow } of SHADOW_PRESETS) {
      expect(shadowPresetOf(shadow)).toBe(id)
      expect(shadowPresetOf({ ...shadow, color: 'C00000' })).toBe(id)
      expect(shadowPresetOf({ ...shadow, blurPt: 7 })).toBeUndefined()
    }
  })

  it('leaves each piece of the text what the change does not name; Undo takes one back', () => {
    changeTextFx(editor, { shadow: FX.shadow })
    changeTextFx(editor, { outline: FX.outline })
    const runs = () => {
      const first = pmDocToSavePlan(editor.getJSON() as PmNode, []).saveBlocks[0]
      return first.kind === 'generated' ? (first.block.runs ?? []) : []
    }
    expect(
      runs().map((run) => [run.text, !!run.glow, !!run.textShadow, !!run.textOutline]),
    ).toEqual([
      ['plain ', false, true, true],
      ['fancy', true, true, true],
      [' text', false, true, true],
    ])
    // what was not touched stays the style's to say
    expect(runs()[0]!.fxOwn).toEqual({ shadow: FX.shadow, outline: FX.outline })
    editor.commands.undo()
    expect(textFxShown(editor)).toMatchObject({ shadow: FX.shadow, outline: null })
  })

  it('at a caret is for the text typed next', () => {
    editor.commands.setTextSelection(3)
    changeTextFx(editor, { glow: FX.glow })
    expect(textFxShown(editor).glow).toEqual(FX.glow)
    editor.view.dispatch(editor.state.tr.insertText('X'))
    editor.commands.setTextSelection({ from: 3, to: 4 })
    expect(textFxShown(editor).glow).toEqual(FX.glow)
    editor.commands.setTextSelection({ from: 1, to: 3 })
    expect(textFxShown(editor).glow).toBeNull()
  })
})

describe('the shadow presets in a file', () => {
  it('come back from a save as the presets they were, and as Word writes them', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    for (const { id, shadow } of SHADOW_PRESETS) {
      const bytes = await saveDocx(parsed, [
        {
          kind: 'generated',
          block: { type: 'paragraph', runs: [{ text: 'x', fxOwn: { shadow } }] },
        },
      ] as never)
      const back = (await parseDocx(bytes)).blocks[0].runs![0].textShadow!
      expect(back, id).toEqual(shadow)
      expect(shadowPresetOf(back)).toBe(id)
      const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
      // 60% transparent
      expect(xml).toContain('<w14:alpha w14:val="60000"/>')
      if (id === 'br')
        expect(xml).toContain(
          '<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" ' +
            'w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">',
        )
      if (id === 'center')
        expect(xml).toContain(
          'w14:sx="102000" w14:sy="102000" w14:kx="0" w14:ky="0" w14:algn="ctr"',
        )
    }
  })
})

describe('the reflection and glow presets', () => {
  const first = async (rPr: string) =>
    (
      await parseDocx(
        await buildDocx({ bodyXml: `<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>x</w:t></w:r></w:p>` }),
      )
    ).blocks[0].runs![0]
  const word = (attrs: string) =>
    `<w14:reflection w14:blurRad="6350" ${attrs} w14:dir="5400000" w14:fadeDir="5400000" ` +
    'w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>'

  it('are the ones Word 15 saved', async () => {
    const tight = word(
      'w14:stA="55000" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="0"',
    )
    const half = word(
      'w14:stA="60000" w14:stPos="0" w14:endA="900" w14:endPos="60000" w14:dist="60007"',
    )
    expect(reflectionPresetOf((await first(tight)).textReflection!)).toBe('tight-0')
    expect(reflectionPresetOf((await first(half)).textReflection!)).toBe('half-8')
    const { glow } = await first(
      '<w14:glow w14:rad="228600"><w14:schemeClr w14:val="accent6"><w14:alpha w14:val="60000"/>' +
        '<w14:satMod w14:val="175000"/></w14:schemeClr></w14:glow>',
    )
    expect(glowPresetsOf(null).find((item) => item.id === '18-6')?.glow).toEqual(glow)
  })

  it('come back from a save as the presets they were', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    const saved = async (fxOwn: object) => {
      const block = { type: 'paragraph', runs: [{ text: 'x', fxOwn }] }
      const bytes = await saveDocx(parsed, [{ kind: 'generated', block }] as never)
      return (await parseDocx(bytes)).blocks[0].runs![0]
    }
    for (const { id, reflection } of REFLECTION_PRESETS)
      expect(reflectionPresetOf((await saved({ reflection })).textReflection!)).toBe(id)
    for (const { glow } of glowPresetsOf(null)) expect((await saved({ glow })).glow).toEqual(glow)
  })
})

describe('a see-through outline', () => {
  it('is drawn see-through, and comes back from a save as it was', async () => {
    const outline = { color: 'C00000', widthPt: 1.5, alpha: 0.7 }
    expect(textFxDecls({ ...NONE, outline })).toEqual([
      '-webkit-text-stroke:1.5pt rgba(192,0,0,0.7)',
    ])
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    const block = { type: 'paragraph', runs: [{ text: 'x', fxOwn: { outline } }] }
    const bytes = await saveDocx(parsed, [{ kind: 'generated', block }] as never)
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    // 30% transparent
    expect(xml).toContain('<w14:srgbClr w14:val="C00000"><w14:alpha w14:val="30000"/>')
    expect((await parseDocx(bytes)).blocks[0].runs![0].textOutline).toEqual(outline)
  })
})

describe('the transparency of effects in a file from Word', () => {
  // as Word 15 saves them: its 18 pt glow in the sixth accent is 60% transparent
  const GLOW =
    '<w14:glow w14:rad="228600"><w14:schemeClr w14:val="accent6"><w14:alpha w14:val="60000"/>' +
    '<w14:satMod w14:val="175000"/></w14:schemeClr></w14:glow>'
  const SHADOW =
    '<w14:shadow w14:blurRad="190500" w14:dist="190500" w14:dir="3000000" w14:sx="100000" w14:sy="100000" ' +
    'w14:kx="0" w14:ky="0" w14:algn="ctr"><w14:srgbClr w14:val="FF0000"><w14:alpha w14:val="10000"/>' +
    '</w14:srgbClr></w14:shadow>'
  const OUTLINE =
    '<w14:textOutline w14:w="25400" w14:cap="rnd" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>' +
    '<w14:schemeClr w14:val="accent2"><w14:alpha w14:val="40000"/><w14:lumMod w14:val="75000"/>' +
    '</w14:schemeClr></w14:solidFill><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>'
  const BODY =
    `<w:p><w:r><w:rPr>${GLOW}${SHADOW}${OUTLINE}</w:rPr><w:t>effects</w:t></w:r>` +
    '<w:r><w:t xml:space="preserve"> and plain</w:t></w:r></w:p>'

  async function after(edit: (editor: Editor) => void): Promise<{ xml: string; shown: TextFx }> {
    const parsed = await parseDocx(await buildDocx({ bodyXml: BODY }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    editor.commands.setTextSelection({ from: 1, to: 8 })
    const shown = textFxOf(editor)
    edit(editor)
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    editor.destroy()
    const zip = await JSZip.loadAsync(await saveDocx(parsed, plan.saveBlocks))
    return { xml: await zip.file('word/document.xml')!.async('string'), shown }
  }

  it('shows as Word does, and keeps its numbers in a save', async () => {
    const { xml, shown } = await after(() => {})
    expect([shown.glow?.alpha, shown.shadow?.alpha, shown.outline?.alpha]).toEqual([0.4, 0.9, 0.6])
    expect(xml).toContain(`${GLOW}${SHADOW}${OUTLINE}`)
  })

  it('keeps its numbers when text beside it, or in it, is typed or made bold', async () => {
    const beside = await after((editor) => editor.commands.insertContentAt(12, 'more '))
    expect(beside.xml).toContain(`${GLOW}${SHADOW}${OUTLINE}`)
    const inside = await after((editor) => editor.commands.insertContentAt(4, 'x'))
    expect(inside.xml).toContain(`${GLOW}${SHADOW}${OUTLINE}`)
    const bold = await after((editor) => editor.commands.toggleMark('bold'))
    expect(bold.xml).toContain(`${GLOW}${SHADOW}${OUTLINE}`)
  })

  it('keeps the glow and the outline as they were when only the shadow is changed', async () => {
    const { xml } = await after((editor) =>
      changeTextFx(editor, { parts: { shadow: { distPt: 6 } } }),
    )
    expect(xml).toContain(GLOW)
    expect(xml).toContain(OUTLINE)
    expect(xml).toMatch(
      /w14:dist="76200"[^>]*><w14:srgbClr w14:val="FF0000"><w14:alpha w14:val="10000"\/>/,
    )
  })
})

describe('a text fill from a file', () => {
  const FILL =
    '<w14:textFill><w14:solidFill><w14:srgbClr w14:val="C00000"/></w14:solidFill></w14:textFill>'
  const body = (rPr: string) =>
    '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>' +
    `<w:r><w:rPr>${rPr}</w:rPr><w:t>filled</w:t></w:r>` +
    '<w:r><w:t xml:space="preserve"> word</w:t></w:r></w:p>'

  async function edited(rPr: string, edit: (editor: Editor) => void): Promise<string> {
    const parsed = await parseDocx(await buildDocx({ bodyXml: body(rPr) }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    editor.commands.setTextSelection({ from: 3, to: 9 })
    expect(textFillOf(editor)).toBe('C00000')
    edit(editor)
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    editor.destroy()
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    return (await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')) ?? ''
  }

  it('is the colour the text shows, and stays as written when an effect is added', async () => {
    const xml = await edited(FILL, (editor) =>
      applyTextFx(editor, { ...NONE, glow: glowOf('4472C4', 5) }),
    )
    expect(xml).toContain(`</w14:glow>${FILL}</w:rPr>`)
    expect(xml).not.toContain('<w:color')
  })

  it('takes the colour the text is given afterwards', async () => {
    const xml = await edited(`<w:color w:val="C00000"/>${FILL}`, (editor) =>
      editor.commands.setMark('docTextStyle', { color: '0070C0' }),
    )
    expect(xml).toContain(
      '<w:color w:val="0070C0"/><w14:textFill><w14:solidFill><w14:srgbClr w14:val="0070C0"/>',
    )
    expect(xml).not.toContain('C00000')
  })
})

describe('text effects on several selections', () => {
  let editor: Editor
  afterEach(() => editor.destroy())
  const shadowOf = (from: number, to: number) => {
    editor.commands.setTextSelection({ from, to })
    return textFxShown(editor).shadow
  }

  it('changes one value on each and leaves the others it has', () => {
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'one two three' }] }],
      },
    })
    const [first, second] = [SHADOW_PRESETS[0].shadow, SHADOW_PRESETS[1].shadow]
    editor.commands.setTextSelection({ from: 1, to: 4 })
    changeTextFx(editor, { shadow: first })
    editor.commands.setTextSelection({ from: 5, to: 8 })
    changeTextFx(editor, { shadow: { ...second, color: 'FF0000' } })

    selectRanges(editor.view, [
      { from: 5, to: 8 },
      { from: 1, to: 4 },
    ])
    // the pane tells that they differ, and what they share
    const shown = textFxShown(editor)
    expect(shown.shadow).toBeUndefined()
    expect(shown.parts.shadow.color).toBeUndefined()
    expect(shown.parts.shadow.blurPt).toBe(first.blurPt)

    changeTextFx(editor, { parts: { shadow: { alpha: 0.2 } } })
    expect(textFxShown(editor).parts.shadow.alpha).toBe(0.2)
    // what the live one has already still goes on the other
    changeTextFx(editor, { parts: { shadow: { color: 'FF0000' } } })
    expect(textFxShown(editor).parts.shadow.color).toBe('FF0000')
    // a key leaves a caret beside the range that is still added: the change goes there
    editor.commands.setTextSelection(11)
    changeTextFx(editor, { glow: glowOf('4472C4', 8) })
    expect(textFxShown(editor).glow).toEqual(glowOf('4472C4', 8))
    clearMultiSelect(editor.view)
    expect(shadowOf(1, 4)).toEqual({ ...first, color: 'FF0000', alpha: 0.2 })
    expect(shadowOf(5, 8)).toEqual({ ...second, color: 'FF0000', alpha: 0.2 })
    expect(shadowOf(9, 14)).toBeNull()
    expect(textFxShown(editor).glow).toBeNull()
    expect(shadowOf(1, 4)).not.toBeNull()
    expect(textFxShown(editor).glow).toEqual(glowOf('4472C4', 8))
  })
})
