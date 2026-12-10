import { describe, expect, it } from 'vitest'
import {
  deckStyleFamilies,
  formatDeckStyle,
  mapDeckStyleFamilies,
  parseDeckStyle,
  resolvePageStyles,
} from '../src/slides/deck-style'

const STYLE = {
  v: 1,
  colors: {
    background: '#0B1220',
    backgrounds: { cover: '#060A14' },
    text: '#E8EEF7',
    muted: '#8A97AD',
    accent1: '#00D1B2',
    surface: '#131C2E',
    border: '#24314A',
  },
  fonts: { title: 'PingFang SC', latin: 'Arial', body: 'PingFang SC' },
  text: {
    title: { sizePt: 36, bold: true, color: 'text', font: 'title' },
    body: { sizePt: 16, color: 'text' },
    caption: { sizePt: 12, color: 'muted', align: 'center' },
    number: { sizePt: 52, bold: true, color: 'accent1', font: 'latin' },
  },
  boxes: {
    card: {
      fill: 'surface',
      stroke: { color: 'border', widthPt: 1 },
      radius: 12,
      padding: 24,
      gap: 10,
    },
  },
  language: 'Calm and exact.',
}

function style() {
  const r = parseDeckStyle(JSON.stringify(STYLE))
  if (!r.ok) throw new Error(r.error)
  return r.style
}

describe('parseDeckStyle', () => {
  it('reads a style object out of the model output and keeps what it can use', () => {
    const r = parseDeckStyle('Here it is:\n```json\n' + JSON.stringify(STYLE) + '\n```')
    if (!r.ok) throw new Error(r.error)
    expect(r.style.colors).toEqual({
      background: '#0B1220',
      text: '#E8EEF7',
      muted: '#8A97AD',
      accent1: '#00D1B2',
      surface: '#131C2E',
      border: '#24314A',
    })
    expect(r.style.backgrounds).toEqual({ cover: '#060A14' })
    expect(r.style.text.caption).toEqual({ sizePt: 12, color: 'muted', align: 'center' })
    expect(r.style.boxes.card).toMatchObject({ fill: 'surface', padding: 24 })
    expect(parseDeckStyle(formatDeckStyle(r.style))).toEqual(r)
  })

  it('refuses prose, and a style without the colors, body font or text styles pages need', () => {
    expect(parseDeckStyle('Colors\n  Background: #0B1220')).toMatchObject({ ok: false })
    const without = (key: string) => {
      const { [key]: _gone, ...rest } = STYLE as Record<string, unknown>
      return parseDeckStyle(JSON.stringify(rest))
    }
    expect(without('colors')).toMatchObject({ error: expect.stringContaining('"colors" needs') })
    expect(without('fonts')).toMatchObject({ error: expect.stringContaining('"fonts" needs') })
    expect(without('text')).toMatchObject({ error: expect.stringContaining('"text" needs') })
    const bad = parseDeckStyle(
      JSON.stringify({
        ...STYLE,
        colors: { ...STYLE.colors, accent1: 'teal', 'Not A Name': '#fff' },
      }),
    )
    if (!bad.ok) throw new Error(bad.error)
    expect(bad.style.colors).not.toHaveProperty('accent1')
    expect(Object.keys(bad.style.colors)).not.toContain('Not A Name')
  })

  it('lists and remaps the families it names', () => {
    const withLiteral = { ...style(), text: { ...style().text, quote: { font: 'Georgia' } } }
    expect(deckStyleFamilies(withLiteral)).toEqual(['PingFang SC', 'Arial', 'Georgia'])
    const mapped = mapDeckStyleFamilies(withLiteral, (f) => (f === 'Arial' ? 'Helvetica' : f))
    expect(mapped.fonts).toEqual({ title: 'PingFang SC', latin: 'Helvetica', body: 'PingFang SC' })
    expect(mapped.text.number!.font).toBe('latin')
    expect(mapped.text.quote!.font).toBe('Georgia')
  })
})

describe('resolvePageStyles', () => {
  it('turns a styled text into the explicit runs the parser takes', () => {
    const { page, warnings } = resolvePageStyles(
      {
        background: 'background',
        elements: [
          {
            type: 'text',
            style: 'title',
            text: 'Exports hit a record',
            x: 80,
            y: 60,
            w: 900,
            h: 60,
          },
          {
            type: 'text',
            style: 'caption',
            text: 'line one\nline two',
            x: 80,
            y: 600,
            w: 400,
            h: 40,
          },
        ],
      },
      style(),
    )
    expect(warnings).toEqual([])
    expect(page).toEqual({
      background: '#0B1220',
      elements: [
        {
          type: 'text',
          x: 80,
          y: 60,
          w: 900,
          h: 60,
          paragraphs: [
            {
              runs: [
                {
                  sizePt: 36,
                  bold: true,
                  color: '#E8EEF7',
                  font: 'PingFang SC',
                  text: 'Exports hit a record',
                },
              ],
            },
          ],
        },
        {
          type: 'text',
          x: 80,
          y: 600,
          w: 400,
          h: 40,
          paragraphs: [
            { align: 'center', runs: [{ sizePt: 12, color: '#8A97AD', text: 'line one' }] },
            { align: 'center', runs: [{ sizePt: 12, color: '#8A97AD', text: 'line two' }] },
          ],
        },
      ],
    })
  })

  it('lets a run take its own style and lets written fields win', () => {
    const { page } = resolvePageStyles(
      {
        elements: [
          {
            type: 'text',
            style: 'body',
            paragraphs: [
              {
                align: 'right',
                runs: [
                  { text: '128.4', style: 'number', sizePt: 80 },
                  { text: ' units', color: 'muted' },
                ],
              },
            ],
          },
        ],
      },
      style(),
    )
    expect((page as { elements: { paragraphs: unknown }[] }).elements[0]!.paragraphs).toEqual([
      {
        align: 'right',
        runs: [
          { sizePt: 80, color: '#00D1B2', bold: true, font: 'Arial', text: '128.4' },
          { sizePt: 16, color: '#8A97AD', text: ' units' },
        ],
      },
    ])
  })

  it("lets fields written beside a style on a text element win, and a page take a kind's background", () => {
    const { page } = resolvePageStyles(
      {
        background: 'cover',
        elements: [
          {
            type: 'text',
            style: 'number',
            sizePt: 60,
            color: 'muted',
            align: 'right',
            text: '35.3%',
            x: 0,
            y: 0,
            w: 300,
            h: 80,
          },
        ],
      },
      style(),
    )
    expect(page).toEqual({
      background: '#060A14',
      elements: [
        {
          type: 'text',
          x: 0,
          y: 0,
          w: 300,
          h: 80,
          paragraphs: [
            {
              align: 'right',
              runs: [{ sizePt: 60, bold: true, color: '#8A97AD', font: 'Arial', text: '35.3%' }],
            },
          ],
        },
      ],
    })
  })

  it('gives containers and shapes their box style, children included, and names what it cannot find', () => {
    const { page, warnings } = resolvePageStyles(
      {
        elements: [
          {
            type: 'row',
            x: 80,
            y: 200,
            w: 1120,
            children: [
              {
                type: 'column',
                style: 'card',
                padding: 32,
                children: [{ type: 'text', style: 'ghost', text: 'x' }],
              },
              {
                type: 'shape',
                shape: 'rect',
                style: 'panel',
                textStyle: 'body',
                text: 'Label',
                h: 40,
              },
            ],
          },
          { type: 'chart', chart: 'bar', color: 'muted', colors: ['accent1', '#3B82F6'] },
        ],
      },
      style(),
    )
    const [row, chart] = (page as { elements: Record<string, any>[] }).elements
    expect(row!.children[0]).toMatchObject({
      type: 'column',
      fill: '#131C2E',
      stroke: { color: '#24314A', widthPt: 1 },
      radius: 12,
      padding: 32,
      gap: 10,
    })
    expect(row!.children[0]).not.toHaveProperty('style')
    expect(row!.children[1].paragraphs).toEqual([
      { runs: [{ sizePt: 16, color: '#E8EEF7', text: 'Label' }] },
    ])
    expect(row!.children[1]).not.toHaveProperty('text')
    expect(chart).toMatchObject({ color: '#8A97AD', colors: ['#00D1B2', '#3B82F6'] })
    expect(warnings).toEqual([
      'element 0.0.0: unknown style "ghost", its text keeps the defaults',
      'element 0.1: unknown style "panel", left out',
    ])
  })

  it('resolves a font table name wherever a font goes: a table, a cell, a plain run', () => {
    const { page } = resolvePageStyles(
      {
        elements: [
          {
            type: 'table',
            font: 'latin',
            rows: [
              [
                { text: '128.4', font: 'title' },
                { paragraphs: [{ runs: [{ text: 'x', font: 'body' }] }] },
              ],
            ],
          },
          {
            type: 'text',
            paragraphs: [
              {
                runs: [
                  { text: 'y', font: 'latin' },
                  { text: 'z', font: 'Georgia' },
                ],
              },
            ],
          },
        ],
      },
      style(),
    )
    const [table, text] = (page as { elements: Record<string, any>[] }).elements
    expect(table!.font).toBe('Arial')
    expect(table!.rows[0][0].font).toBe('PingFang SC')
    expect(table!.rows[0][1].paragraphs[0].runs[0].font).toBe('PingFang SC')
    expect(text!.paragraphs[0].runs.map((r: { font: string }) => r.font)).toEqual([
      'Arial',
      'Georgia',
    ])
  })

  it("puts a style that sets no color in the deck's text color: an element, a table, not a run inside a colored element", () => {
    const parsed = parseDeckStyle(
      JSON.stringify({
        ...STYLE,
        text: { ...STYLE.text, title: { sizePt: 36, bold: true }, cell: { sizePt: 14 } },
      }),
    )
    if (!parsed.ok) throw new Error(parsed.error)
    const { page } = resolvePageStyles(
      {
        elements: [
          { type: 'text', x: 0, y: 0, w: 100, h: 40, style: 'title', text: 'Heading' },
          { type: 'table', x: 0, y: 50, w: 100, h: 40, style: 'cell', rows: [['a']] },
          {
            type: 'text',
            x: 0,
            y: 100,
            w: 100,
            h: 40,
            style: 'number',
            paragraphs: [{ runs: [{ text: '24', style: 'cell' }] }],
          },
        ],
      },
      parsed.style,
    )
    const [title, table, number] = (page as { elements: Record<string, unknown>[] }).elements
    expect((title!.paragraphs as { runs: { color: string }[] }[])[0]!.runs[0]!.color).toBe(
      '#E8EEF7',
    )
    expect(table!.color).toBe('#E8EEF7')
    expect((number!.paragraphs as { runs: { color: string }[] }[])[0]!.runs[0]!.color).toBe(
      '#00D1B2',
    )
  })

  it('gives the runs of a table cell written as paragraphs the style the cell names', () => {
    const { page } = resolvePageStyles(
      {
        elements: [
          {
            type: 'table',
            rows: [
              [
                {
                  style: 'caption',
                  paragraphs: [{ runs: [{ text: 'Head' }, { text: 'red', color: '#FF0000' }] }],
                },
              ],
            ],
          },
        ],
      },
      style(),
    )
    const cell = (page as { elements: Record<string, any>[] }).elements[0]!.rows[0][0]
    expect(cell.paragraphs[0].align).toBe('center')
    expect(cell.paragraphs[0].runs[0]).toMatchObject({ text: 'Head', sizePt: 12 })
    expect(cell.paragraphs[0].runs[0].color).toBeDefined()
    expect(cell.paragraphs[0].runs[1]).toMatchObject({ color: '#FF0000', sizePt: 12 })
  })

  it('lets a table cell name a text style of its own, and lets what the cell writes win', () => {
    const { page, warnings } = resolvePageStyles(
      {
        elements: [
          {
            type: 'table',
            style: 'body',
            rows: [
              [
                { text: 'Year', style: 'number', fill: 'surface' },
                { text: 'Note', style: 'caption', color: '#FFFFFF' },
                { text: 'x', style: 'nope' },
              ],
              ['2026', 'plain', { text: 'y' }],
            ],
          },
          { type: 'table', rows: [[{ text: 'Head', style: 'title' }]] },
        ],
      },
      style(),
    )
    const [table, bare] = (page as { elements: Record<string, any>[] }).elements
    expect(table!.rows[0][0]).toEqual({
      text: 'Year',
      sizePt: 52,
      bold: true,
      color: '#00D1B2',
      font: 'Arial',
      fill: '#131C2E',
    })
    expect(table!.rows[0][1]).toMatchObject({ color: '#FFFFFF', sizePt: 12, align: 'center' })
    expect(table!.rows[0][2]).toEqual({ text: 'x' })
    expect(table!.rows[1]).toEqual(['2026', 'plain', { text: 'y' }])
    expect(bare!.rows[0][0]).toMatchObject({
      text: 'Head',
      sizePt: 36,
      bold: true,
      color: '#E8EEF7',
    })
    expect(warnings.some((w) => w.includes('"nope"'))).toBe(true)
  })

  it('returns a page that names nothing as it was given', () => {
    const page = {
      background: '#FFFFFF',
      elements: [
        { type: 'text', x: 0, y: 0, w: 10, h: 10, paragraphs: [{ runs: [{ text: 'a' }] }] },
      ],
    }
    expect(resolvePageStyles(page, style()).page).toBe(page)
  })
})
