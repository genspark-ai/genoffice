/**
 * The narration script of a slide: kept as a slide tag through save and reopen, split into
 * sentences, and turned into entrances timed to the narration.
 */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addElement,
  addNarration,
  addTable,
  elementSpid,
  applyNarrationCues,
  buildSrt,
  createBlankPptx,
  duplicateSlide,
  estimateSpeechMs,
  getNarrationScript,
  getSlideAnimations,
  openPptx,
  pruneNarrationTargets,
  savePptx,
  scriptVoiced,
  sentenceStale,
  setNarrationScript,
  setSlideAnimations,
  splitSentences,
  type NarrationScript,
} from '../src/index'

const schemaGate = xmllintAvailable() || !!process.env.CI

const voiced = (text: string, startMs: number, endMs: number) => ({
  text,
  startMs,
  endMs,
  voiced: text,
})

const SCRIPT: NarrationScript = {
  voice: 'v1',
  sentences: [
    voiced('\u7b2c\u4e00\u53e5 "\u5f15\u53f7" & <\u5c16\u62ec\u53f7>\u3002', 0, 1200),
    { ...voiced('\u7b2c\u4e8c\u53e5\u3002', 1200, 2500), spid: 7, action: 'appear' },
  ],
}

async function blank() {
  return openPptx(await createBlankPptx())
}

function addRect(slide: Parameters<typeof addElement>[0]): number {
  const rect = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 100, cy: 100 } })
  return Number(/<p:cNvPr id="(\d+)"/.exec(rect!.anchor.originalXml)![1])
}

describe('narration script', () => {
  it('survives save and reopen as a slide tag', async () => {
    const opened = await blank()
    expect(getNarrationScript(opened, 0)).toBeNull()
    expect(setNarrationScript(opened, 0, SCRIPT)).toBe(true)
    expect(getNarrationScript(opened, 0)).toEqual(SCRIPT)

    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(slideXml).toMatch(/<\/p:spTree><p:custDataLst><p:tags r:id="rId\d+"\/><\/p:custDataLst>/)
    expect(zip.file('ppt/tags/tag1.xml')).not.toBeNull()
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      'PartName="/ppt/tags/tag1.xml"',
    )
    expect(getNarrationScript(await openPptx(saved), 0)).toEqual(SCRIPT)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
  })

  it('rewrites the tag in place and removes it', async () => {
    const opened = await blank()
    setNarrationScript(opened, 0, SCRIPT)
    setNarrationScript(opened, 0, { sentences: [{ text: 'again' }] })
    expect(getNarrationScript(opened, 0)).toEqual({ sentences: [{ text: 'again' }] })
    const tags = [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/tags/'))
    expect(tags).toEqual(['ppt/tags/tag1.xml'])
    setNarrationScript(opened, 0, null)
    expect(getNarrationScript(opened, 0)).toBeNull()
  })

  it('gives a copied slide a script of its own once one is edited', async () => {
    const opened = await blank()
    setNarrationScript(opened, 0, SCRIPT)
    duplicateSlide(opened, 0)
    expect(getNarrationScript(opened, 1)).toEqual(SCRIPT)
    setNarrationScript(opened, 1, { sentences: [{ text: 'copy' }] })
    expect(getNarrationScript(opened, 0)).toEqual(SCRIPT)
    expect(getNarrationScript(opened, 1)).toEqual({ sentences: [{ text: 'copy' }] })
    const back = await openPptx(await savePptx(opened))
    expect(getNarrationScript(back, 0)).toEqual(SCRIPT)
    expect(getNarrationScript(back, 1)).toEqual({ sentences: [{ text: 'copy' }] })
  })

  it('splits text into sentences that keep their punctuation', () => {
    expect(
      splitSentences(
        '\u5927\u5bb6\u597d\u3002\u4eca\u5929\u8bb2\u4e09\u70b9\uff01\u7b2c\u4e00\u70b9\u662f\u4ec0\u4e48\uff1f\u597d',
      ),
    ).toEqual([
      '\u5927\u5bb6\u597d\u3002',
      '\u4eca\u5929\u8bb2\u4e09\u70b9\uff01',
      '\u7b2c\u4e00\u70b9\u662f\u4ec0\u4e48\uff1f',
      '\u597d',
    ])
    expect(splitSentences('Revenue grew 3.5 percent. It was "great." Next\nline')).toEqual([
      'Revenue grew 3.5 percent.',
      'It was "great."',
      'Next',
      'line',
    ])
  })

  it('estimates speaking time from the text', () => {
    expect(
      estimateSpeechMs('\u5927\u5bb6\u597d\uff0c\u4eca\u5929\u8bb2\u4e09\u70b9\u3002'),
    ).toBeGreaterThan(1500)
    expect(estimateSpeechMs('\u5927\u5bb6\u597d', 2)).toBe(
      Math.round(estimateSpeechMs('\u5927\u5bb6\u597d') / 2),
    )
  })

  it('knows a sentence edited after it was voiced', () => {
    const s = voiced('\u539f\u53e5\u3002', 0, 900)
    expect(sentenceStale(s)).toBe(false)
    expect(sentenceStale({ ...s, text: '\u6539\u8fc7\u3002' })).toBe(true)
    expect(sentenceStale({ ...s, say: '\u8bfb\u6cd5' })).toBe(true)
    expect(scriptVoiced({ sentences: [s, { text: '\u65b0\u53e5\u3002' }] })).toBe(false)
  })

  it('times entrances to the sentences that make objects appear', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const a = addRect(slide)
    const b = addRect(slide)
    const c = addRect(slide)
    setSlideAnimations(slide, [
      { spid: b, effect: 'flyIn', trigger: 'onClick', durationMs: 700, delayMs: 0 },
      { spid: c, effect: 'pulse', trigger: 'onClick', durationMs: 500, delayMs: 0 },
    ])
    addNarration(opened, 0, { bytes: new Uint8Array(64), ext: 'mp3', durationMs: 5000 })
    const live = opened.deck.slides[0]!
    const script: NarrationScript = {
      sentences: [
        voiced('\u5f00\u573a\u3002', 0, 1000),
        { ...voiced('\u8bb2 a\u3002', 1000, 2400), spid: a, action: 'appear' },
        { ...voiced('\u8bb2 b\u3002', 2400, 4000), spid: b, action: 'appear' },
        { ...voiced('\u6307 c\u3002', 4000, 5000), spid: c, action: 'highlight' },
      ],
    }
    applyNarrationCues(live, script)
    const anims = getSlideAnimations(live)
    expect(anims.map((x) => [x.effect, x.trigger, x.delayMs])).toEqual([
      ['mediaPlay', 'afterPrev', 0],
      ['fade', 'withPrev', 1000],
      ['flyIn', 'withPrev', 1400],
      ['pulse', 'onClick', 0],
    ])
    expect(anims[2]!.durationMs).toBe(700)

    // re-timed, not stacked; an object no longer linked loses its entrance
    const next: NarrationScript = {
      sentences: [
        voiced('\u5f00\u573a\u3002', 0, 500),
        { ...voiced('\u8bb2 b\u3002', 500, 2000), spid: b, action: 'appear' },
      ],
    }
    applyNarrationCues(live, next, script)
    expect(getSlideAnimations(live).map((x) => [x.effect, x.trigger, x.delayMs])).toEqual([
      ['mediaPlay', 'afterPrev', 0],
      ['flyIn', 'withPrev', 500],
      ['pulse', 'onClick', 0],
    ])
  })

  it('leaves the timing alone until every sentence is voiced', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const a = addRect(slide)
    applyNarrationCues(slide, {
      sentences: [{ text: '\u672a\u914d\u97f3\u3002', spid: a, action: 'appear' }],
    })
    expect(getSlideAnimations(slide)).toEqual([])
  })

  it('drops links to objects that are gone', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const a = addRect(slide)
    const pruned = pruneNarrationTargets(slide, {
      sentences: [
        { text: 'a', spid: a, action: 'appear' },
        { text: 'b', spid: 9999, action: 'highlight' },
      ],
    })
    expect(pruned.sentences).toEqual([{ text: 'a', spid: a, action: 'appear' }, { text: 'b' }])
  })

  it('a sentence about several objects stays about the ones that are left', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const a = addRect(slide)
    const b = addRect(slide)
    const pruned = pruneNarrationTargets(slide, {
      sentences: [
        { text: 'x', spid: 9999, action: 'highlight', also: [{ spid: a }, { spid: b }] },
        { text: 'y', spid: a, action: 'appear', also: [{ spid: 9999 }] },
      ],
    })
    expect(pruned.sentences).toEqual([
      { text: 'x', spid: a, action: 'highlight', also: [{ spid: b }] },
      { text: 'y', spid: a, action: 'appear' },
    ])
  })

  it('brings the objects of one sentence in together, each the way that suits it', async () => {
    const opened = await blank()
    const a = addRect(opened.deck.slides[0]!)
    const added = addTable(opened, 0, {
      rows: 2,
      cols: 2,
      offset: { x: 0, y: 0, cx: 4000000, cy: 800000 },
    })!
    const live = added.slide
    const table = elementSpid(live.elements.find((e) => e.id === added.elementId)!)!
    addNarration(opened, 0, { bytes: new Uint8Array(64), ext: 'mp3', durationMs: 3000 })
    const script: NarrationScript = {
      sentences: [
        voiced('one.', 0, 1000),
        { ...voiced('two.', 1000, 3000), spid: table, action: 'appear', also: [{ spid: a }] },
      ],
    }
    const slide = opened.deck.slides[0]!
    applyNarrationCues(slide, script)
    expect(
      getSlideAnimations(slide).map((x) => [x.effect, x.direction, x.trigger, x.delayMs]),
    ).toEqual([
      ['mediaPlay', undefined, 'afterPrev', 0],
      ['wipe', 'top', 'withPrev', 1000],
      ['fade', undefined, 'withPrev', 0],
    ])
    setNarrationScript(opened, 0, script)
    expect(getNarrationScript(opened, 0)!.sentences[1]!.also).toEqual([{ spid: a }])
  })

  it('writes captions across slides', () => {
    const srt = buildSrt([
      { offsetMs: 0, script: SCRIPT },
      { offsetMs: 3000, script: null },
      {
        offsetMs: 6000,
        script: {
          sentences: [
            voiced('\u4e0b\u4e00\u9875\u3002', 500, 1500),
            { text: '\u672a\u914d\u97f3' },
          ],
        },
      },
    ])
    expect(srt).toBe(
      '1\n00:00:00,000 --> 00:00:01,200\n\u7b2c\u4e00\u53e5 "\u5f15\u53f7" & <\u5c16\u62ec\u53f7>\u3002\n\n' +
        '2\n00:00:01,200 --> 00:00:02,500\n\u7b2c\u4e8c\u53e5\u3002\n\n' +
        '3\n00:00:06,500 --> 00:00:07,500\n\u4e0b\u4e00\u9875\u3002\n',
    )
  })
})
