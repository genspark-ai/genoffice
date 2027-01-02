import { describe, expect, it } from 'vitest'
import { patchTextElementXml } from '../src/index'
import type { TextElement } from '../src/types'

interface RunModel {
  text: string
  bold?: boolean
  fontSize?: number
  paraMark?: boolean
  field?: string
  fieldId?: string
}

function model(paragraphs: RunModel[][]): TextElement {
  return {
    type: 'text',
    text: { paragraphs: paragraphs.map((runs) => ({ runs })) },
  } as unknown as TextElement
}

function original(runsPerParagraph: number[], bodyPr = '<a:bodyPr wrap="none"/>'): string {
  const paragraphs = runsPerParagraph
    .map((runCount, pi) => {
      const runs = Array.from(
        { length: runCount },
        (_, ri) => '<a:r><a:rPr lang="en-US"/><a:t>old ' + pi + '.' + ri + '</a:t></a:r>',
      ).join('')
      return '<a:p>' + runs + '</a:p>'
    })
    .join('')
  return '<p:sp><p:txBody>' + bodyPr + paragraphs + '</p:txBody></p:sp>'
}

function paragraphSlices(xml: string): string[] {
  return xml.match(/<a:p>[\s\S]*?<\/a:p>/g) ?? []
}

function runSlices(paragraphXml: string): string[] {
  return paragraphXml.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? []
}

function runCounts(xml: string): number[] {
  return paragraphSlices(xml).map((paragraph) => runSlices(paragraph).length)
}

describe('patchTextElementXml paragraph structure', () => {
  it('writes a 4-paragraph box reshaped to 2 paragraphs x 2 runs as 2 paragraphs', () => {
    const el = model([
      [{ text: 'Label: ', bold: true }, { text: 'one' }],
      [{ text: 'Note: ', bold: true }, { text: 'two' }],
    ])
    const out = patchTextElementXml(el, original([1, 1, 1, 1]))
    const paragraphs = paragraphSlices(out)
    expect(paragraphs).toHaveLength(2)
    expect(paragraphs.map((paragraph) => runSlices(paragraph).length)).toEqual([2, 2])
    expect(out).toContain('<a:bodyPr wrap="none"/>')
    expect(paragraphs[0]).toContain('<a:t>Label: </a:t>')
    expect(paragraphs[0]).toContain('<a:t>one</a:t>')
    expect(paragraphs[1]).toContain('<a:t>Note: </a:t>')
    expect(paragraphs[1]).toContain('<a:t>two</a:t>')
    const firstRuns = runSlices(paragraphs[0]!)
    expect(firstRuns[0]).toContain('b="1"')
    expect(firstRuns[1]).not.toContain('b="1"')
    expect(out).not.toContain('old 0.0')
  })

  it('rebuilds when the paragraph count differs at the same flattened run count', () => {
    const el = model([[{ text: 'a' }], [{ text: 'b' }], [{ text: 'c' }, { text: 'd' }]])
    const out = patchTextElementXml(el, original([1, 1, 1, 1]))
    expect(runCounts(out)).toEqual([1, 1, 2])
    expect(out).toContain('<a:t>c</a:t>')
    expect(out).toContain('<a:t>d</a:t>')
  })

  it('rebuilds when a paragraph keeps the total run count but changes its own', () => {
    const el = model([[{ text: 'a' }, { text: 'b' }], [{ text: 'c' }]])
    const out = patchTextElementXml(el, original([1, 2]))
    expect(runCounts(out)).toEqual([2, 1])
  })

  it('a textMoved flag rebuilds from the traced runs instead of the old position formatting', () => {
    const originalXml =
      '<p:sp><p:txBody><a:p><a:r><a:rPr b="1"/><a:t>old</a:t></a:r></a:p></p:txBody></p:sp>'
    const plain = model([[{ text: 'moved' }]])
    // without the flag the in-place patch keeps the old run's <a:rPr b="1"/>
    expect(patchTextElementXml(plain, originalXml)).toContain('b="1"')
    const moved = model([[{ text: 'moved' }]])
    moved.textMoved = true
    const out = patchTextElementXml(moved, originalXml)
    expect(out).toContain('<a:t>moved</a:t>')
    expect(out).not.toContain('b="1"')
    expect(paragraphSlices(out)).toHaveLength(1)
  })

  it('a same-shape text edit still takes the byte-preserving in-place path', () => {
    const originalXml =
      '<p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp>'
    const out = patchTextElementXml(model([[{ text: 'Bye' }]]), originalXml)
    expect(out).toContain('<a:rPr lang="en-US" sz="1800"/>')
    expect(out).toContain('<a:rPr lang="en-US" sz="1800"/><a:t>Bye</a:t></a:r>')
    expect(paragraphSlices(out)).toHaveLength(1)
  })

  it('drops a field the model no longer has, though the runs left line up with the old plain runs', () => {
    const xml =
      '<p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>Printed </a:t></a:r>' +
      '<a:fld id="{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}" type="datetime1"><a:rPr lang="en-US"/><a:t>1/3/2020</a:t></a:fld>' +
      '</a:p></p:txBody></p:sp>'
    const patched = patchTextElementXml(model([[{ text: 'Printed ' }]]), xml)
    expect(patched).not.toContain('<a:fld')
    expect(patched).toContain('<a:t>Printed </a:t>')
  })

  it('keeps the paragraph properties a field carries when its paragraph is written again', () => {
    const id = '{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}'
    const pPr = '<a:pPr algn="r"><a:defRPr sz="1200"/></a:pPr>'
    const xml =
      '<p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>Page </a:t></a:r>' +
      `<a:fld id="${id}" type="slidenum"><a:rPr lang="en-US"/>${pPr}<a:t>7</a:t></a:fld>` +
      '</a:p></p:txBody></p:sp>'
    const runs = [
      { text: 'Slide ' },
      { text: '7', field: 'slidenum', fieldId: id },
      { text: ' of 9' },
    ]
    const patched = patchTextElementXml(model([runs]), xml)
    expect(patched).toMatch(
      new RegExp(`<a:fld id="${id}" type="slidenum"><a:rPr[^>]*/>${pPr}<a:t>7</a:t></a:fld>`),
    )
    expect(patched).toContain('<a:t> of 9</a:t>')
    // a copy of the field is a field of its own: it has no paragraph properties to take
    const copied = patchTextElementXml(model([[...runs, { text: '7', field: 'slidenum' }]]), xml)
    expect(copied.match(/<a:fld\b/g)).toHaveLength(2)
    expect(copied.split(pPr)).toHaveLength(2)
  })

  const sp = (...paragraphs: string[]) =>
    `<p:sp><p:txBody><a:bodyPr/>${paragraphs.join('')}</p:txBody></p:sp>`
  const MARK = '<a:p><a:endParaRPr lang="en-US" sz="600"><a:ln w="9"/></a:endParaRPr></a:p>'
  const markRun = { text: '', fontSize: 6, paraMark: true }

  it('writes a new size into the mark of an empty paragraph', () => {
    const out = patchTextElementXml(model([[{ ...markRun, fontSize: 20 }]]), sp(MARK))
    expect(out).toBe(sp(MARK.replace('sz="600"', 'sz="2000"')))
  })

  it('gives text typed into an empty paragraph the look of its mark', () => {
    const out = patchTextElementXml(model([[{ ...markRun, text: 'Hi' }]]), sp(MARK))
    const run = '<a:r><a:rPr lang="en-US" sz="600"><a:ln w="9"/></a:rPr><a:t>Hi</a:t></a:r>'
    expect(out).toBe(sp(MARK.replace('<a:p>', '<a:p>' + run)))
  })

  const fieldId = '{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}'
  const FIELD = `<a:fld id="${fieldId}" type="slidenum"><a:pPr marL="5"/></a:fld>`
  const field = { text: '', field: 'slidenum', fieldId }

  it('patches a field where it stands', () => {
    const xml = sp(`<a:p>${FIELD}</a:p>`, '<a:p><a:r><a:t>a</a:t></a:r></a:p>')
    const same = patchTextElementXml(model([[field], [{ text: 'b' }]]), xml)
    expect(same).toBe(xml.replace('>a<', '>b<'))
    const el = model([[{ ...field, bold: true }], [{ text: 'a' }]])
    el.text!.paragraphs[0]!.align = 'right'
    expect(patchTextElementXml(el, xml)).toBe(
      xml
        .replace('<a:p>', '<a:p><a:pPr algn="r"/>')
        .replace('"slidenum">', '"slidenum"><a:rPr b="1"/>'),
    )
  })

  it('writes again a field that has nothing in it', () => {
    const empty = `<a:p><a:fld id="${fieldId}" type="slidenum"/></a:p>`
    const out = patchTextElementXml(model([[{ ...field, bold: true }], [markRun]]), sp(empty, MARK))
    expect(out).toContain(`type="slidenum"><a:rPr b="1"/><a:t></a:t></a:fld></a:p>${MARK}`)
  })

  it('writes a field of another kind in place of the old one, and nothing else', () => {
    const date = { text: '1/2/2027', field: 'datetime1', fieldId }
    const out = patchTextElementXml(model([[date], [markRun]]), sp(`<a:p>${FIELD}</a:p>`, MARK))
    expect(out).toContain('type="datetime1"')
    expect(out).not.toContain('slidenum')
    expect(out).toContain(MARK)
  })
})
