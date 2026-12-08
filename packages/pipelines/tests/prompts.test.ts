import { describe, expect, it } from 'vitest'
import {
  fontMenuBlock,
  imagePickRequest,
  OUTLINE_PROMPT,
  outlineRequest,
  pageRejectedFollowUp,
  pagePatchFollowUp,
  pageRepairFollowUp,
  pageRepairRequest,
  pageRequest,
  pageSpecPrompt,
  pageTruncatedFollowUp,
  parseImagePick,
  parseImagePickSearch,
  STYLE_SKILL_PROMPT,
  styleRequest,
} from '../src/slides/prompts'

describe('generation requests', () => {
  it('style: topic, preference, questionnaire and the font menu, in that order', () => {
    const r = styleRequest({
      topic: 'Logistics review',
      styleHint: 'dark',
      questionnaire: 'for the board',
      fonts: [
        { family: 'Inter', script: 'latin' },
        { family: 'Noto Sans SC', script: 'sc' },
        { family: 'Georgia', script: 'latin' },
      ],
    })
    expect(r.system).toBe(STYLE_SKILL_PROMPT)
    expect(r.user).toBe(
      'Topic and style preferences: Logistics review\nStyle preference: dark\nUser questionnaire answers: for the board' +
        '\nAvailable fonts (choose every font from this list, written exactly as listed):\n  Latin: Inter, Georgia\n  Simplified CJK: Noto Sans SC' +
        '\nOutput the Style Skill.',
    )
    expect(styleRequest({ topic: 'T' }).user).toBe(
      'Topic and style preferences: T\nOutput the Style Skill.',
    )
    expect(fontMenuBlock([])).toBe('')
  })

  it('style: the guide ends on the page frame, the numbers pages designed apart line up by', () => {
    expect(STYLE_SKILL_PROMPT).toContain('end the paragraph with the page frame in numbers')
    expect(STYLE_SKILL_PROMPT).toContain('Where these sit is yours to decide')
  })

  it('style: the whole material, as the outline gets it, and a canvas that is not 16:9', () => {
    expect(
      styleRequest({ topic: 'T', context: 'x'.repeat(5000), canvas: { w: 794, h: 1123 } }).user,
    ).toBe(
      `Topic and style preferences: T\nReference material/requirements: ${'x'.repeat(5000)}` +
        '\nSlide canvas: 794x1123 px (portrait); set the sizes for this shape.\nOutput the Style Skill.',
    )
    expect(styleRequest({ topic: 'T', canvas: { w: 720, h: 720 } }).user).toContain(
      'Slide canvas: 720x720 px (square);',
    )
    expect(styleRequest({ topic: 'T', canvas: { w: 1280, h: 720 } }).user).toBe(
      'Topic and style preferences: T\nOutput the Style Skill.',
    )
  })

  it('outline: a first batch, and a later one that carries the hook and a canvas that is not 16:9', () => {
    const first = outlineRequest({ topic: 'T', count: 5, context: 'facts', styleSkill: 'STYLE' })
    expect(first.system).toBe(OUTLINE_PROMPT)
    expect(first.user).toBe(
      'Topic: T\nReference material/requirements: facts' +
        '\n[Confirmed design style Style Skill; choose layout accordingly while planning]:\nSTYLE' +
        '\nPlan 5 pages in total.\nOutput the JSON.',
    )
    const generating = outlineRequest({ topic: 'T', count: 5, imageGeneration: true }).user
    expect(generating).toContain(
      '"image_prompts", one entry per picture saying what it shows, at most 2 a page.',
    )
    expect(generating.endsWith('\nPlan 5 pages in total.\nOutput the JSON.')).toBe(true)
    expect(outlineRequest({ topic: 'T', count: 5 }).user).not.toContain('image_prompts')
    const later = outlineRequest({
      topic: 'T',
      count: 4,
      startPage: 13,
      continueFrom: { coreHook: 'HOOK' },
      canvas: { w: 794, h: 1123 },
    })
    expect(later.user).toBe(
      'Topic: T\nSlide canvas: 794x1123 px (portrait); plan layouts and the amount of content per page for this shape.' +
        "\nThis continues the earlier plan starting at page 13, 4 pages in total; stay narratively coherent with what came before. Core Hook: HOOK. Return only these 4 pages' pages (core_hook identical to before)." +
        '\nOutput the JSON.',
    )
    expect(
      outlineRequest({
        topic: 'T',
        count: 2,
        startPage: 3,
        continueFrom: {
          coreHook: 'HOOK',
          pages: [{ title: 'Cover', type: 'cover', brief: 'y'.repeat(200) }, { title: 'Costs' }],
        },
      }).user,
    ).toContain(
      `(core_hook identical to before).\nThe pages planned so far:\n1. [cover] Cover \u2014 ${'y'.repeat(160)}\n2. Costs\nOutput the JSON.`,
    )
    expect(outlineRequest({ topic: 'T', count: 1, canvas: { w: 1280, h: 720 } }).user).toBe(
      'Topic: T\nPlan 1 pages in total.\nOutput the JSON.',
    )
  })

  it('outline: each part of a deck planned over several requests is told where it sits in the whole', () => {
    const tail = (r: Parameters<typeof outlineRequest>[0]) =>
      outlineRequest(r).user.split('\n').at(-2)
    expect(tail({ topic: 'T', count: 12, startPage: 1, total: 30 })).toBe(
      'The deck has 30 pages in total and is planned in parts. Plan pages 1-12 now; pages 13-30 are planned in the next request and continue from these.',
    )
    const hook = { coreHook: 'HOOK' }
    expect(tail({ topic: 'T', count: 12, startPage: 13, total: 30, continueFrom: hook })).toBe(
      "This continues the earlier plan of a 30-page deck: plan pages 13-24 now; pages 25-30 are planned in the next request and continue from these; stay narratively coherent with what came before. Core Hook: HOOK. Return only these 12 pages' pages (core_hook identical to before).",
    )
    expect(tail({ topic: 'T', count: 6, startPage: 25, total: 30, continueFrom: hook })).toContain(
      'of a 30-page deck: plan pages 25-30 now, which end the deck; stay',
    )
    expect(tail({ topic: 'T', count: 12, startPage: 13, total: 30 })).toContain(
      'Plan pages 13-24 now; pages 25-30 are planned in the next request',
    )
    expect(tail({ topic: 'T', count: 8, startPage: 1, total: 8 })).toBe('Plan 8 pages in total.')
  })

  it('page: style, topic, hook, the page, its images, the material cut to its limit, the chrome', () => {
    const r = pageRequest({
      canvasW: 960,
      canvasH: 720,
      style: 'STYLE',
      topic: 'T',
      coreHook: 'HOOK',
      pageIndex: 2,
      totalPages: 5,
      title: 'Costs',
      layout: 'kpi_cards_row',
      brief: 'Three figures',
      images: ['https://a/1.jpg', 'https://a/2.jpg'],
      context: 'x'.repeat(5000),
      skeleton: 'CHROME',
    })
    expect(r.system).toBe(pageSpecPrompt(960, 720))
    expect(r.user).toBe(
      "This is the deck's unified style (this page must follow it strictly to stay consistent across pages):\nSTYLE\n\n" +
        'Deck topic: T\nDeck-wide narrative Core Hook: HOOK\n\nNow design page 2/5.\n' +
        'Title: Costs\nLayout: kpi_cards_row\nContent brief (use real data/facts): Three figures' +
        '\nAvailable image URLs (put them into image elements; do not invent placeholder blocks):\n1. https://a/1.jpg\n2. https://a/2.jpg' +
        `\n\nReference material (all real names/figures/facts come from here; do not invent):\n${'x'.repeat(4000)}` +
        "\n\nCHROME\n\nReturn only this page's spec JSON.",
    )
    const bare = pageRequest({
      canvasW: 1280,
      canvasH: 720,
      style: 'S',
      coreHook: '',
      pageIndex: 1,
      totalPages: 1,
      title: 't',
      layout: 'l',
      brief: 'b',
      images: [],
    })
    const withNeighbors = (extra: object) =>
      pageRequest({
        canvasW: 1280,
        canvasH: 720,
        style: 'S',
        coreHook: 'H',
        pageIndex: 2,
        totalPages: 3,
        title: 't',
        type: 'data',
        layout: 'l',
        brief: 'b',
        images: [],
        ...extra,
      }).user
    expect(
      withNeighbors({
        prev: { title: 'Cover', type: 'cover', brief: 'x'.repeat(400) },
        next: { title: 'Close' },
      }),
    ).toContain(
      'Title: t\nType: data\nLayout: l\nContent brief (use real data/facts): b' +
        `\n\nThe page before: [cover] Cover \u2014 ${'x'.repeat(300)}\nThe page after: Close` +
        '\nContext only: this page leaves to them what they carry, and its notes lead into the page after. Design only this page.' +
        "\n\nReturn only this page's spec JSON.",
    )
    expect(
      withNeighbors({
        images: ['https://a/1.jpg', 'https://a/2.jpg', 'https://a/3.jpg'],
        imageDetails: [
          { url: 'https://a/1.jpg', query: 'harbor at dawn', width: 1600, height: 900 },
          { url: 'https://a/3.jpg', width: 800, height: 1200 },
        ],
        missingImages: ['tuna auction floor'],
      }),
    ).toContain(
      '\n1. https://a/1.jpg (searched for "harbor at dawn"; 1600x900 px, landscape)' +
        '\n2. https://a/2.jpg\n3. https://a/3.jpg (800x1200 px, portrait)' +
        '\nNo picture was found for: "tuna auction floor". The page does without it.\n\n',
    )
    expect(
      withNeighbors({
        images: ['https://a/9.png'],
        imageDetails: [{ url: 'https://a/9.png', query: 'paper boats on ink', generated: true }],
      }),
    ).toContain('\n1. https://a/9.png (generated from "paper boats on ink")\n')
    expect(withNeighbors({ prev: { title: 'Cover' } })).toContain(
      '\n\nThe page before: Cover\nContext only: this page leaves to it what it carries. Design only this page.\n\n',
    )
    expect(bare.user).toBe(
      "This is the deck's unified style (this page must follow it strictly to stay consistent across pages):\nS\n\n" +
        'Deck-wide narrative Core Hook: \n\nNow design page 1/1.\nTitle: t\nLayout: l\nContent brief (use real data/facts): b' +
        "\n\nReturn only this page's spec JSON.",
    )
  })

  it('flat: the page prompt without containers, style names and notes, and the repair request built on it', () => {
    const full = pageSpecPrompt(1280, 720)
    const flat = pageSpecPrompt(1280, 720, 'flat')
    expect(full).toContain('- Row and column (layout containers)')
    expect(full).toContain('- Styles and names')
    expect(full).toContain('"notes" are the speaker notes')
    expect(flat).toContain('\n{"background":"#RRGGBB","elements":[...]}\nElement types:')
    expect(flat).not.toMatch(
      /Row and column|Containers are the reliable way|Styles and names|"notes"|"transition"/,
    )
    expect(flat).toContain('- A text box placed by hand has no inner padding')
    expect(flat).toContain('\n## Layout\n- A text box placed by hand')
    expect(flat).not.toMatch(/\n\n\n|\{\{/)
    // Everything else is the same text
    const drop = (s: string) => s.split('\n').filter((l) => !flat.includes(l))
    expect(
      drop(full).every((l) => /^(- Row| {2}|- Styles|- Containers|\{"background"|"notes")/.test(l)),
    ).toBe(true)

    const base = {
      canvasW: 1280,
      canvasH: 720,
      style: 'S',
      coreHook: 'H',
      pageIndex: 1,
      totalPages: 1,
      title: 't',
      layout: 'l',
      brief: 'b',
      images: [],
    }
    const page = pageRequest({ ...base, variant: 'flat' })
    expect(page.system).toBe(flat)
    const repair = pageRepairRequest({
      ...base,
      variant: 'flat',
      spec: '{"elements":[]}',
      issues: ['Overlap: element 1 and element 2'],
      notes: ['element 1: needs 80px'],
    })
    expect(repair.system).toBe(flat)
    expect(repair.user).toBe(
      page.user +
        '\n\nYour previous spec for this page was built and measured with the real fonts. "element N" is the N-th entry of your "elements" array, counted from 0; Defects found:\n- Overlap: element 1 and element 2' +
        '\n\nMeasured text heights (the builder grew these boxes downwards, which is what pushed them into their neighbors):\n- element 1: needs 80px' +
        '\n\nPrevious spec:\n{"elements":[]}\n\n' +
        'Return the whole corrected spec JSON for this page. Fix every defect by moving or resizing boxes, by reducing a font size within the allowed ranges, or by shortening copy that cannot fit; keep the content, palette and composition, and change nothing the fixes do not need.',
    )
  })

  it('follow-ups: a rejected spec gets its error, a flawed one its defects, heights and itself', () => {
    expect(pageRejectedFollowUp('no JSON object found')).toBe(
      '\n\nYour previous output was rejected: no JSON object found. Output the corrected JSON object only.',
    )
    const repair = pageRepairFollowUp(
      ' {"elements":[]} ',
      ['Overlap: A and B'],
      ['element 1: 96px'],
    )
    expect(repair).toContain('Defects found:\n- Overlap: A and B\n\nMeasured text heights')
    expect(repair).toContain(
      'neighbors):\n- element 1: 96px\n\nPrevious spec:\n{"elements":[]}\n\n',
    )
    expect(pageRepairFollowUp('{}', ['x'], [])).not.toContain('Measured text heights')
    const patch = pagePatchFollowUp(' {"elements":[]} ', ['Overlap: A and B'], ['element 1: 96px'])
    const report = repair.slice(0, repair.indexOf('Return the whole'))
    expect(patch.startsWith(report)).toBe(true)
    expect(patch.slice(report.length)).toMatch(/^Do not write the spec again\. .*"changes"/)
  })

  it('page: what every page of the deck repeats ends where the page itself begins', () => {
    const page = (pageIndex: number, title: string) =>
      pageRequest({
        canvasW: 1280,
        canvasH: 720,
        style: 'STYLE',
        topic: 'T',
        coreHook: 'HOOK',
        pageIndex,
        totalPages: 5,
        title,
        layout: 'l',
        brief: 'b',
        images: [],
      })
    const a = page(1, 'Cover')
    const b = page(2, 'Costs')
    expect(a.sharedChars).toBe(b.sharedChars)
    expect(a.user.slice(0, a.sharedChars)).toBe(b.user.slice(0, b.sharedChars))
    expect(a.user.slice(a.sharedChars)).toMatch(/^Now design page 1\/5\./)
  })
})

describe('the photo of a planned search', () => {
  it('asks with the page, the search and the number of candidates', () => {
    const r = imagePickRequest({
      title: 'Exports',
      brief: 'Cars leaving by sea',
      query: 'car carrier port',
      count: 3,
    })
    expect(r.system).toContain('numbers of the candidates that fit')
    expect(r.user).toBe(
      'Slide: Exports\nWhat the slide says: Cars leaving by sea\nSearched for: "car carrier port"\n3 candidates are attached, numbered from 1 in order.',
    )
  })

  it('reads the answer as candidate indexes, best first', () => {
    expect(parseImagePick('3, 1', 5)).toEqual([2, 0])
    expect(parseImagePick('**2, 2 and 9**\n\n- 4 is a chart', 4)).toEqual([1])
    expect(parseImagePick('none', 5)).toEqual([])
    expect(parseImagePick('None of them fits.', 5)).toEqual([])
    // a number inside a sentence is not a choice
    expect(parseImagePick('None of the 5 candidates fits.', 5)).toEqual([])
    expect(
      parseImagePick('The 3 candidates are numbered from 1; none shows the bridge.', 3),
    ).toBeNull()
    expect(parseImagePick('7', 5)).toBeNull()
    expect(parseImagePick('I cannot see the pictures', 5)).toBeNull()
  })

  it('reads the search to make instead from an answer that found nothing', () => {
    expect(parseImagePick('none: Tofukuji temple bridge', 4)).toEqual([])
    expect(parseImagePickSearch('none: Tofukuji temple bridge')).toBe('Tofukuji temple bridge')
    expect(parseImagePickSearch('**None** - "red wall, bamboo"')).toBe('red wall, bamboo')
    expect(parseImagePickSearch('none')).toBeNull()
    expect(parseImagePickSearch('3, 1')).toBeNull()
  })
})

describe('an answer that stopped at the output limit', () => {
  it('is asked for again as unfinished, not as rejected', () => {
    const text = pageTruncatedFollowUp()
    expect(text).toContain('reached the output limit before the spec was complete')
    expect(text).not.toContain('rejected')
    expect(pageRejectedFollowUp('invalid JSON')).toContain('was rejected: invalid JSON')
  })
})
