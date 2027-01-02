import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseChartPartXml, parseDocx, patchChartPartXml, saveDocx } from '../src/index'
import { CHART_PART_XML, buildChartDocx } from './helpers/build-docx'

describe('chart part parsing', () => {
  it('reads kind, title, categories and cached series values', () => {
    const display = parseChartPartXml(CHART_PART_XML, 'word/charts/chart1.xml')
    expect(display).toMatchObject({
      partPath: 'word/charts/chart1.xml',
      kind: 'bar',
      title: '销售统计',
      categories: ['一月', '二月', '三月'],
    })
    expect(display?.series).toEqual([
      { name: '华东', values: [120, 88.5, 96] },
      { name: '华南', values: [70, null, 110] },
    ])
  })

  it('surfaces the chart model on the protected block and keeps the part XML', async () => {
    const parsed = await parseDocx(await buildChartDocx())
    const block = parsed.blocks.find((b) => b.label === 'Chart')
    expect(block?.type).toBe('passthrough')
    expect(block?.chartDisplay?.title).toBe('销售统计')
    expect(block?.chartDisplay?.series[0].values).toEqual([120, 88.5, 96])
    expect(parsed.extras.chartParts['word/charts/chart1.xml']).toBe(CHART_PART_XML)
  })

  it('returns null for parts without cached series', () => {
    const empty =
      '<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:scatterChart>' +
      '<c:ser><c:idx val="0"/></c:ser></c:scatterChart></c:plotArea></c:chart></c:chartSpace>'
    expect(parseChartPartXml(empty, 'word/charts/chart2.xml')).toBeNull()
  })
})

describe('patchChartPartXml', () => {
  it('patches title, series name, values and categories; keeps refs and structure', () => {
    const patched = patchChartPartXml(CHART_PART_XML, {
      title: '2026 营收 & 目标',
      categories: [null, '2月', null],
      series: [{ name: '华东大区', values: [null, 99, null] }, null],
    })
    // structure and data references stay byte-identical
    expect(patched).toContain('<c:f>Sheet1!$B$2:$B$4</c:f>')
    expect(patched).toContain('<c:formatCode>General</c:formatCode>')
    expect(patched).toContain('<c:barDir val="col"/>')
    // title collapses into the first run, second run blanked, entities escaped
    expect(patched).toContain('<a:t>2026 营收 &amp; 目标</a:t>')
    expect(patched).toContain('<a:t></a:t>')
    // targeted cache edits only
    expect(patched).toContain('<c:v>华东大区</c:v>')
    expect(patched).toContain('<c:v>华南</c:v>')
    expect(patched).toContain('<c:v>99</c:v>')
    expect(patched).toContain('<c:v>120</c:v>')
    expect(patched).toContain('<c:v>2月</c:v>')
    expect(patched).not.toContain('<c:v>88.5</c:v>')

    const reparsed = parseChartPartXml(patched, 'word/charts/chart1.xml')
    expect(reparsed?.title).toBe('2026 营收 & 目标')
    expect(reparsed?.categories).toEqual(['一月', '2月', '三月'])
    expect(reparsed?.series).toEqual([
      { name: '华东大区', values: [120, 99, 96] },
      { name: '华南', values: [70, null, 110] },
    ])
  })

  describe('a word typed over a number or date label', () => {
    const points = (...values: string[]) =>
      `<c:ptCount val="${values.length}"/>` +
      values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')
    const withLabels = (list: string) =>
      CHART_PART_XML.replaceAll(/<c:cat>.*?<\/c:cat>/g, `<c:cat>${list}</c:cat>`)
    const number = (code: string, ...values: string[]) =>
      `<c:numLit><c:formatCode>${code}</c:formatCode>${points(...values)}</c:numLit>`
    const labels = (xml: string) => parseChartPartXml(xml, 'chart.xml')!.categories

    // Word refuses to open a document whose number cache holds a word
    it('makes the list text in every series and leaves the rest of the part alone', () => {
      const ref = '<c:f>Sheet1!$A$2:$A$4</c:f>'
      const before = `<c:numRef>${ref}<c:numCache><c:formatCode>mmm\\-yy</c:formatCode>${points('45292', '45323', '45352')}</c:numCache></c:numRef>`
      const after = `<c:strRef>${ref}<c:strCache>${points('Start &amp; go', 'Feb-24', 'Mar-24')}</c:strCache></c:strRef>`
      const xml = withLabels(before)
      const saved = patchChartPartXml(xml, { categories: ['Start & go', null, null] })
      expect(saved).toBe(xml.replaceAll(before, after))
      expect(labels(saved)).toEqual(['Start & go', 'Feb-24', 'Mar-24'])
    })

    it.each([
      ['m/d/yyyy', '2/1/2024'],
      ['[$-409]d\\-mmm\\-yy;@', '1-Feb-24'],
      ['yyyy&quot;年&quot;m&quot;月&quot;', '2024年2月'],
      ['mmm', 'Feb'],
      ['dddd d.mm.yy', 'Thursday 1.02.24'],
      ['&quot;As of &quot;mmm\\ yyyy', 'As of Feb 2024'],
      // no date in English: the number stays, it is never a guess
      ['[$-407]mmmm\\ yyyy', '45323'],
      ['[$-411]ggge&quot;年&quot;m&quot;月&quot;d&quot;日&quot;;@', '45323'],
      ['m/d/yyyy h:mm', '45323'],
      ['[h]:mm', '45323'],
      ['General', '45323'],
      ['0.00', '45323'],
      ['&quot;Q&quot;0', '45323'],
    ])('reads a date label as the format %s shows it', (code, shown) => {
      const xml = withLabels(number(code, '45292', '45323'))
      expect(labels(patchChartPartXml(xml, { categories: ['Start', null] }))[1]).toBe(shown)
    })

    it('leaves the days alone that Excel counts before March 1900', () => {
      const xml = withLabels(number('m/d/yyyy', '1', '60', '61'))
      expect(labels(patchChartPartXml(xml, { categories: ['Start', null, null] }))).toEqual([
        'Start',
        '60',
        '3/1/1900',
      ])
    })

    it('types the word into a hidden series too', () => {
      const list = `<c:cat>${number('mmm\\-yy', '45292', '45323')}</c:cat>`
      const hidden = `<c:extLst><c:ext><c15:filteredLineSeries><c15:ser>${list}</c15:ser></c15:filteredLineSeries></c:ext></c:extLst>`
      const xml = withLabels(number('mmm\\-yy', '45292', '45323'))
      const at = xml.lastIndexOf('</c:ser>') + '</c:ser>'.length
      const saved = patchChartPartXml(xml.slice(0, at) + hidden + xml.slice(at), {
        categories: ['Start', null],
      })
      const lists = saved.match(/<c:cat>.*?<\/c:cat>/g)!
      expect(lists.length).toBeGreaterThan(1)
      for (const cat of lists) expect(cat).toBe(lists[0])
      expect(lists[0]).toMatch(/<c:strLit>.*<c:v>Start<.*<c:v>Feb-24</)
    })

    it('counts the dates from 1904 where the chart does', () => {
      const xml = withLabels(number('yyyy', '43830', '43861'))
      const edit = { categories: ['Start', null] }
      const since1904 = xml.replace('<c:chart>', '<c:date1904 val="1"/><c:chart>')
      expect(labels(patchChartPartXml(since1904, edit))[1]).toBe('2024')
      const since1900 = xml.replace('<c:chart>', '<c:date1904 val="0"/><c:chart>')
      expect(labels(patchChartPartXml(since1900, edit))[1]).toBe('2020')
    })

    it('keeps a year typed beside a word as typed', () => {
      const xml = withLabels(number('m/d/yyyy', '45292', '45323', '45352'))
      const saved = patchChartPartXml(xml, { categories: ['Start', '2025', null] })
      expect(labels(saved)).toEqual(['Start', '2025', '3/1/2024'])
    })

    it('leaves a list that gets no word as it is', () => {
      const years = withLabels(number('General', '2020', '2021'))
      expect(patchChartPartXml(years, { categories: [null, '2022'] })).toBe(
        years.replaceAll('2021', '2022'),
      )
      // a series whose own list has no point for the word
      const other = `<c:cat>${number('m/d/yyyy', '1')}</c:cat>`.replace('idx="0"', 'idx="2"')
      const at = CHART_PART_XML.lastIndexOf('<c:cat>')
      const end = CHART_PART_XML.indexOf('</c:cat>', at) + '</c:cat>'.length
      const mixed = CHART_PART_XML.slice(0, at) + other + CHART_PART_XML.slice(end)
      expect(patchChartPartXml(mixed, { categories: ['Start', null, null] })).toContain(other)
    })
  })

  it('ignores edits it cannot anchor (gap points, missing title) and empty patches', () => {
    // idx 1 of series 2 has no cached pt: the edit is skipped, not invented
    const gap = patchChartPartXml(CHART_PART_XML, { series: [null, { values: [null, 42, null] }] })
    expect(gap).toBe(CHART_PART_XML)
    const noTitle = CHART_PART_XML.replace(/<c:title>[\s\S]*?<\/c:title>/, '')
    expect(patchChartPartXml(noTitle, { title: '新标题' })).toBe(noTitle)
    expect(patchChartPartXml(CHART_PART_XML, {})).toBe(CHART_PART_XML)
  })
})

describe('chart save round-trip', () => {
  it('saves a patched chart part via partXml and leaves everything else untouched', async () => {
    const source = await buildChartDocx()
    const parsed = await parseDocx(source)
    const originalPart = parsed.extras.chartParts['word/charts/chart1.xml']
    const patchedPart = patchChartPartXml(originalPart, {
      title: '更新后的标题',
      series: [{ values: [200, null, null] }, null],
    })

    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
      { partXml: { 'word/charts/chart1.xml': patchedPart } },
    )

    const reparsed = await parseDocx(saved)
    const block = reparsed.blocks.find((b) => b.label === 'Chart')
    expect(block?.chartDisplay?.title).toBe('更新后的标题')
    expect(block?.chartDisplay?.series[0].values).toEqual([200, 88.5, 96])
    // the body paragraph is byte-identical; only the chart part changed
    const [oldZip, newZip] = await Promise.all([JSZip.loadAsync(source), JSZip.loadAsync(saved)])
    expect(await newZip.file('word/document.xml')!.async('string')).toBe(
      await oldZip.file('word/document.xml')!.async('string'),
    )
    expect(await newZip.file('word/styles.xml')!.async('string')).toBe(
      await oldZip.file('word/styles.xml')!.async('string'),
    )
  })

  // the chart of one series: its name must not take the place of a written title
  const oneSeries = (title: string) =>
    CHART_PART_XML.replace(/<c:title>[\s\S]*?<\/c:title>/, title).replace(
      /(<\/c:ser>)\s*<c:ser>[\s\S]*<\/c:ser>/,
      '$1',
    )
  const written = (text: string) =>
    `<c:title><c:tx><c:rich><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
  it.each([
    ['the placeholder text itself', written('Chart Title'), 'Chart Title'],
    ['a title of its own', written('2026 \u8425\u6536'), '2026 \u8425\u6536'],
    ['no text: named after the series', '<c:title/><c:autoTitleDeleted val="0"/>', '\u534e\u4e1c'],
    ['deleted', '<c:autoTitleDeleted val="1"/>', undefined],
  ])('keeps the title over open, save and open: %s', async (_, titleXml, shown) => {
    const path = 'word/charts/chart1.xml'
    const zip = await JSZip.loadAsync(await buildChartDocx())
    const part = oneSeries(titleXml)
    zip.file(path, part)
    let bytes = await zip.generateAsync({ type: 'uint8array' })
    for (let round = 0; round < 2; round++) {
      const parsed = await parseDocx(bytes)
      const display = parsed.blocks.find((b) => b.label === 'Chart')?.chartDisplay
      expect(display?.series).toHaveLength(1)
      expect(display?.title).toBe(shown)
      // another value of the chart is edited: the title in the file stays as it was
      const patched = patchChartPartXml(parsed.extras.chartParts[path], {
        series: [{ values: [round + 1, null, null] }],
      })
      const visible = parsed.blocks.filter((b) => !b.hidden)
      bytes = await saveDocx(
        parsed,
        visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
        { partXml: { [path]: patched } },
      )
      const saved = await (await JSZip.loadAsync(bytes)).file(path)!.async('string')
      expect(saved).toContain(titleXml)
    }
  })

  it('stays byte-stable when no chart edit is made', async () => {
    const source = await buildChartDocx()
    const parsed = await parseDocx(source)
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const saved = await saveDocx(
      parsed,
      visible.map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
    )
    expect(saved).toEqual(source)
  })
})
