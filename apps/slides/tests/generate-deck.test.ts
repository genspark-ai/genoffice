/**
 * generate_deck self-driving pipeline verification:
 * the AI calls generate_deck once with the whole plan; the tool's internal code loops page by page,
 * calling the LLM to design each page and landing it. Page count is guaranteed by the for loop -> cures
 * "planned N pages but only 1 remains" for good.
 */
import { describe, it, expect } from 'vitest'
import {
  createSlidesSkill,
  MAX_APPROX_PAGES,
  type DeckAccess,
} from '../src/renderer/ai/slides-skill'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { AgentToolCall } from '../src/shared/ipc'

function makeAccess(opts?: {
  failPages?: number[]
  failAttempts?: Record<number, number>
  localImageFails?: Record<number, string[]>
  landFailOnce?: number[]
  searchImagesFail?: boolean
  searchImagesMulti?: number
  /** What a look at the candidates of a query answers: indexes, best first */
  pickImages?: (query: string, title: string) => number[] | { searchAgain: string } | null
  planImageQueries?: string[]
  planImagePrompts?: string[]
  /** What generating answers for a description: a URL, or null when nothing came back */
  generatePicture?: (prompt: string) => string | null
  pictureGenerationOff?: boolean
  styleTemplates?: Record<string, { topic: string; styleSkill: string; createdAt: string }>
}) {
  const failPages = new Set(opts?.failPages ?? [])
  const failAttempts = { ...(opts?.failAttempts ?? {}) } // pageIndex -> how many more times to fail
  const landFailOnce = new Set(opts?.landFailOnce ?? []) // these pages fail their first "landing" once (simulated conversion failure)
  let pages = 0
  const genPageCalls: number[] = [] // records each generatePageLocal call's pageIndex
  const stylesSeen: string[] = [] // records the style each page received (verifies styleSkill reached single pages)
  const landOrder: string[] = [] // records the landing order
  const imageSearchCalls: string[] = [] // records the queries searchImages was called with
  const imagesSeen: string[][] = [] // records the images each generatePageLocal call received
  const picturePrompts: string[] = []
  const planAsked: boolean[] = []
  const pageArgsSeen: Array<{ imageDetails?: unknown; missingImages?: unknown }> = []
  const sidecarSaves: Array<{ topic: string; styleSkill: string; createdAt: string }> = []
  const savedTemplates: Record<
    string,
    { name: string; topic: string; styleSkill: string; createdAt: string }
  > = {
    ...(opts?.styleTemplates
      ? Object.fromEntries(
          Object.entries(opts.styleTemplates).map(([k, v]) => [k, { name: k, ...v }]),
        )
      : {}),
  }
  const access: DeckAccess = {
    getSlides: () => [] as RenderSlide[],
    getCurrent: () => 0,
    getSelectedIds: () => [],
    applySlide: () => {},
    applyDeck: () => {},
    fitWidthPx: 1280,
    landGeneratedPages: async (
      markers,
      mode = 'replace',
      _deckName?: string,
      insertAt?: number,
    ) => {
      const failNo = [...landFailOnce].find((n) => markers[0]?.includes(`PAGE${n}:`))
      if (failNo !== undefined) {
        landFailOnce.delete(failNo)
        return { ok: false, error: 'mock land fail' }
      }
      if (mode === 'insert_at') {
        pages += 1
        landOrder.push(`insert@${insertAt}:` + markers[0])
        return { ok: true, pages, insertedIndex: insertAt }
      }
      if (mode === 'append') {
        const from = pages
        pages += markers.length
        landOrder.push('append:' + markers[0])
        return { ok: true, pages, appendedFrom: from }
      }
      pages = markers.length
      landOrder.push('replace:' + markers[0])
      return { ok: true, pages }
    },
    generatePageLocal: async (args) => {
      genPageCalls.push(args.pageIndex)
      stylesSeen.push(args.style)
      imagesSeen.push([...args.images])
      pageArgsSeen.push({ imageDetails: args.imageDetails, missingImages: args.missingImages })
      if (failPages.has(args.pageIndex)) return { ok: false, error: 'mock fail' }
      if (failAttempts[args.pageIndex] && failAttempts[args.pageIndex] > 0) {
        failAttempts[args.pageIndex] -= 1
        return { ok: false, error: 'transient' }
      }
      // Identifiable marker (with page order); the mock landing treats it like the real genpptx: marker
      const fails = opts?.localImageFails?.[args.pageIndex]
      return {
        ok: true,
        marker: `genpptx:PAGE${args.pageIndex}:${args.title}`,
        ...(fails?.length ? { imageFailures: [...fails] } : {}),
      }
    },
    generateStyleSkill: async (a) => {
      return { ok: true, styleSkill: 'STYLE_SKILL_FOR:' + a.topic }
    },
    planDeckOutline: async (a) => {
      // In-tool planning: emit pages per count, titles carry the page order, core_hook given in the first batch (style no longer produced here)
      const pagesOut = Array.from({ length: a.count }, (_, i) => ({
        title: `Planned page ${a.startPage + i}`,
        brief: `b${a.startPage + i}`,
        layout: 'data',
        image_queries: opts?.planImageQueries ? [...opts.planImageQueries] : [],
        ...(opts?.planImagePrompts ? { image_prompts: [...opts.planImagePrompts] } : {}),
      }))
      planAsked.push(a.imageGeneration === true)
      return { ok: true, outline: { core_hook: 'CH:' + a.topic, pages: pagesOut } }
    },
    searchImages: async (query: string, maxResults: number) => {
      imageSearchCalls.push(query)
      if (opts?.searchImagesFail) return []
      if (opts?.searchImagesMulti) {
        const n = Math.min(opts.searchImagesMulti, maxResults)
        return Array.from(
          { length: n },
          (_, i) => `https://mock.img/${encodeURIComponent(query)}-${i + 1}.jpg`,
        )
      }
      return [`https://mock.img/${encodeURIComponent(query)}.jpg`]
    },
    ...(opts?.generatePicture
      ? {
          generatePicture: {
            available: () => !opts.pictureGenerationOff,
            make: async (prompt: string, aspectRatio: string) => {
              picturePrompts.push(`${aspectRatio}|${prompt}`)
              return opts.generatePicture!(prompt)
            },
          },
        }
      : {}),
    ...(opts?.pickImages
      ? {
          pickImages: async (a: { query: string; title: string }) => {
            const r = opts.pickImages!(a.query, a.title)
            return Array.isArray(r) ? { suited: r } : r && { suited: [], ...r }
          },
        }
      : {}),
    saveSidecar: async (data) => {
      sidecarSaves.push(data)
    },
    saveStyleTemplate: async (name, data) => {
      savedTemplates[name] = { name, ...data }
      return { ok: true }
    },
    listStyleTemplates: async () =>
      Object.values(savedTemplates).map(({ name, topic, createdAt }) => ({
        name,
        topic,
        createdAt,
      })),
    loadStyleTemplate: async (name) => {
      const t = savedTemplates[name]
      if (!t) return { ok: false, error: `Template "${name}" not found` }
      return { ok: true, styleSkill: t.styleSkill, topic: t.topic }
    },
  }
  return {
    access,
    genPageCalls,
    stylesSeen,
    landOrder,
    imageSearchCalls,
    imagesSeen,
    picturePrompts,
    planAsked,
    pageArgsSeen,
    sidecarSaves,
    savedTemplates,
    getPages: () => pages,
  }
}

/** A deck with a page on it: pages added to one are appended, where an empty deck is begun anew */
const openDeck = [
  {
    nodes: [
      {
        type: 'text',
        sourceId: 't1',
        box: { x: 0, y: 0, w: 100, h: 40, rotationDeg: 0 },
        fill: { kind: 'none' },
        text: { lines: [{ runs: [{ text: 'Quarterly review' }] }] },
      },
    ],
  },
] as unknown as RenderSlide[]

const deckCall = (n: number, insertMode?: 'replace' | 'append'): AgentToolCall => ({
  id: 'c-deck',
  name: 'generate_deck',
  input: {
    core_hook: 'Doubled in a decade',
    style: 'Deep navy + gold',
    ...(insertMode ? { insert_mode: insertMode } : {}),
    pages: Array.from({ length: n }, (_, i) => ({
      title: `Page ${i + 1} Title`,
      brief: `brief${i + 1}`,
      layout: 'data',
      image_queries: i === 0 ? ['https://example.com/a.jpg'] : [],
    })),
  },
})

describe('generate_deck self-driven page-by-page generation', () => {
  it('plans 5 pages → tool loop calls the LLM 5 times to write pages → lands 5 pages → progress complete', async () => {
    const { access, genPageCalls, getPages } = makeAccess()
    const skill = createSlidesSkill(access)

    const res = (await skill.executeTool(deckCall(5))) as { output: string; summary: string }

    // The tool internally calls generatePageLocal once per each of the 5 pages (the AI never touches per-page work)
    expect(genPageCalls.sort((a, b) => a - b)).toEqual([1, 2, 3, 4, 5])
    // All 5 pages landed
    expect(getPages()).toBe(5)
    expect(res.summary).toContain('5/5')
    expect(res.output).toContain('Self-driven generation produced 5/5 pages')
    // What to do with a page afterwards: a script for a small change, the page redone for a large one
    expect(res.output).toContain('goes through execute_slide_script')
    expect(res.output).toContain('is redone in place with regenerate_slide')
    expect(res.output).not.toContain('checked and corrected automatically')
    access.layoutCheckFollows = () => true
    const checked = (await skill.executeTool(deckCall(2))) as { output: string }
    expect(checked.output).toContain("Each page's layout is checked and corrected automatically")

    // Each round's context shows everything generated; no more nagging
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('all generated')
    expect(ctx).not.toContain('still missing')
  })

  it('landing order strictly follows page order (first page replace, rest append, no mutual overwrites)', async () => {
    const { access, landOrder } = makeAccess()
    const skill = createSlidesSkill(access)
    await skill.executeTool(deckCall(3))
    // First page replace, next two append, and content is in PAGE1/2/3 order
    expect(landOrder[0]).toBe('replace:genpptx:PAGE1:Page 1 Title')
    expect(landOrder[1]).toContain('append:')
    expect(landOrder[1]).toContain('PAGE2')
    expect(landOrder[2]).toContain('PAGE3')
  })

  it('every page is told what the outline plans before and after it', async () => {
    const { access } = makeAccess()
    const seen: Array<{ type?: string; prev?: unknown; next?: unknown }> = []
    const generate = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      seen[args.pageIndex - 1] = { type: args.type, prev: args.prev, next: args.next }
      return generate(args)
    }
    const call = deckCall(3)
    ;(call.input.pages as Array<Record<string, unknown>>)[0]!.type = 'cover'
    await createSlidesSkill(access).executeTool(call)
    expect(seen[0]).toEqual({
      type: 'cover',
      prev: undefined,
      next: { title: 'Page 2 Title', brief: 'brief2' },
    })
    expect(seen[1]).toEqual({
      type: undefined,
      prev: { title: 'Page 1 Title', type: 'cover', brief: 'brief1' },
      next: { title: 'Page 3 Title', brief: 'brief3' },
    })
    expect(seen[2]!.next).toBeUndefined()
  })

  it('the first page of a new deck is drafted over the first slide, the rest after the last', async () => {
    const { access } = makeAccess()
    const seen: Array<number | undefined> = []
    const generate = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      seen[args.pageIndex - 1] = args.draftAt
      return generate(args)
    }
    await createSlidesSkill(access).executeTool(deckCall(3))
    expect(seen).toEqual([0, undefined, undefined])

    const appended: Array<number | undefined> = []
    access.generatePageLocal = async (args) => {
      appended[args.pageIndex - 1] = args.draftAt
      return generate(args)
    }
    const call = deckCall(2)
    call.input.insert_mode = 'append'
    access.getSlides = () => openDeck
    await createSlidesSkill(access).executeTool(call)
    expect(appended).toEqual([undefined, undefined])
  })

  it('LLM fails on one page → other pages land + tool result names the failed page to prompt a fix', async () => {
    const { access, getPages } = makeAccess({ failPages: [3] })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(5))) as { output: string }

    // Page 3 failed; the other 4 pages landed
    expect(getPages()).toBe(4)
    expect(res.output).toContain('page 3 (mock fail) could not be generated')
    expect(res.output).toContain('append')
    // Progress reflects 4/5 and still reports the shortfall
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('4 generated')
  })

  it('a style that cannot be generated stops the deck, with no built-in look in its place', async () => {
    const { access, genPageCalls } = makeAccess()
    access.generateStyleSkill = async () => ({ ok: false, error: 'overloaded' })
    const events: string[] = []
    access.onProgress = (e) => events.push(`${e.stage}:${'status' in e ? e.status : ''}`)
    const res = (await createSlidesSkill(access).executeTool({
      id: 'c-nostyle',
      name: 'generate_deck',
      input: { topic: 'Annual Report', approx_pages: 3 },
    })) as { output: string; isError?: boolean }
    expect(res.isError).toBe(true)
    expect(res.output).toContain('The deck style could not be generated: overloaded')
    expect(events).toEqual(['style:running', 'style:error'])
    expect(genPageCalls).toEqual([])
  })

  it('stopping while the style is generated is a stop, not a failed style', async () => {
    const { access } = makeAccess()
    const stop = new AbortController()
    access.generateStyleSkill = async () => {
      stop.abort()
      return { ok: false, error: 'stopped' }
    }
    const events: string[] = []
    access.onProgress = (e) => events.push(`${e.stage}:${'status' in e ? e.status : ''}`)
    const res = (await createSlidesSkill(access).executeTool(
      { id: 'c-stop', name: 'generate_deck', input: { topic: 'Annual Report', approx_pages: 3 } },
      stop.signal,
    )) as { output: string; isError?: boolean }
    expect(events).toEqual(['style:running'])
    expect(res.isError).toBeFalsy()
    expect(res.output).toContain('The user stopped generation')
  })

  it('a new deck is always given a designed style, with the stated one as its preference', async () => {
    const { access, stylesSeen } = makeAccess()
    const hints: Array<string | undefined> = []
    access.generateStyleSkill = async (a) => {
      hints.push(a.styleHint)
      return { ok: true, styleSkill: 'DESIGNED' }
    }
    await createSlidesSkill(access).executeTool(deckCall(2))
    expect(hints).toEqual(['Deep navy + gold'])
    expect(stylesSeen).toEqual(['DESIGNED', 'DESIGNED'])

    const added = makeAccess()
    let calls = 0
    added.access.generateStyleSkill = async () => {
      calls++
      return { ok: true, styleSkill: 'DESIGNED' }
    }
    added.access.getSlides = () => openDeck
    await createSlidesSkill(added.access).executeTool(deckCall(2, 'append'))
    expect(calls).toBe(0)
    expect(added.stylesSeen).toEqual(['Deep navy + gold', 'Deep navy + gold'])
  })

  it('a stated style stands in for one that could not be generated', async () => {
    const { access, stylesSeen, getPages } = makeAccess()
    access.generateStyleSkill = async () => ({ ok: false, error: 'overloaded' })
    await createSlidesSkill(access).executeTool({
      id: 'c-hint',
      name: 'generate_deck',
      input: { topic: 'Annual Report', approx_pages: 2, style: 'Deep navy + gold' },
    })
    expect(getPages()).toBe(2)
    expect(stylesSeen).toEqual(['Deep navy + gold', 'Deep navy + gold'])
  })

  it('neither pages nor topic → errors out without executing', async () => {
    const { access } = makeAccess()
    const skill = createSlidesSkill(access)
    const bad = (await skill.executeTool({ id: 'x', name: 'generate_deck', input: {} })) as {
      isError?: boolean
    }
    expect(bad.isError).toBe(true)
  })
})

describe('generate_deck slide size', () => {
  const run = async (input: Record<string, unknown>, deckSize?: { cx: number; cy: number }) => {
    const { access } = makeAccess()
    const seen: Array<{ canvasW: number; canvasH: number; slideSize?: unknown }> = []
    const inner = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      seen.push({ canvasW: args.canvasW, canvasH: args.canvasH, slideSize: args.slideSize })
      return inner(args)
    }
    if (deckSize) access.getDeckSize = async () => deckSize
    if (input.insert_mode === 'append') access.getSlides = () => openDeck
    const call = deckCall(1)
    await createSlidesSkill(access).executeTool({ ...call, input: { ...call.input, ...input } })
    return seen[0]
  }

  it('is 16:9 on a 1280x720 canvas by default', async () => {
    expect(await run({})).toEqual({
      canvasW: 1280,
      canvasH: 720,
      slideSize: { cx: 12192000, cy: 6858000 },
    })
  })

  it('takes the requested size for a new deck, with the canvas at 96 dpi', async () => {
    expect(await run({ slide_size: 'A4-portrait' })).toEqual({
      canvasW: 794,
      canvasH: 1123,
      slideSize: { cx: 7560000, cy: 10692000 },
    })
  })

  it("keeps the open deck's size when none is asked for, and always when appending", async () => {
    const fourByThree = { cx: 9144000, cy: 6858000 }
    expect(await run({}, fourByThree)).toMatchObject({ canvasW: 960, canvasH: 720 })
    expect(await run({ insert_mode: 'append', slide_size: '9:16' }, fourByThree)).toMatchObject({
      canvasW: 960,
      canvasH: 720,
      slideSize: fourByThree,
    })
  })
})

describe('generate_deck style template on another slide size', () => {
  const run = async (slideSize?: string, canvas = { w: 1280, h: 720 }) => {
    const { access } = makeAccess()
    let skeleton: string | undefined
    const inner = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      skeleton = args.skeleton
      return inner(args)
    }
    access.loadStyleTemplate = async () => ({
      ok: true,
      styleSkill: 'Deep navy + gold',
      topic: 'Brand',
      layout: {
        canvas,
        cover: { title: { x: 80, y: 560, w: 900, h: 80, sizePt: 40 } },
        content: { title: { x: 80, y: 60, w: 900, h: 60, sizePt: 28 } },
      },
    })
    const call = deckCall(1)
    await createSlidesSkill(access).executeTool({
      ...call,
      input: {
        ...call.input,
        style_template: 'brand',
        ...(slideSize ? { slide_size: slideSize } : {}),
      },
    })
    return skeleton
  }

  it('pins the template chrome on the canvas it was taken from', async () => {
    expect(await run()).toContain('560')
  })

  it('leaves the chrome out on a canvas of another shape, where its boxes would not fit', async () => {
    expect(await run('A4-portrait')).toBeUndefined()
  })

  it('scales the chrome of a template saved from a deck of the same shape', async () => {
    const a4 = await run('A4', { w: 1280, h: 905 })
    expect(a4).toContain('x=70 y=491 w=790 h=70, font 35pt')
  })
})

describe('generate_deck page generation retries', () => {
  it('a page whose generation failed is asked for once: its requests are spent in the page loop', async () => {
    const { access, genPageCalls, getPages } = makeAccess({
      failAttempts: { 2: 1 },
    })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(3))) as { output: string }
    expect(getPages()).toBe(2)
    expect(genPageCalls.filter((p) => p === 2)).toHaveLength(1)
    expect(res.output).toContain('2/3')
    expect(res.output).toMatch(/page 2 \(.*\) could not be generated/)
  })

  it("local image download failures surface in the tool output with the page's number", async () => {
    const { access, getPages } = makeAccess({
      localImageFails: { 2: ['https://img.example/broken.jpg'] },
    })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(3))) as { output: string }
    expect(getPages()).toBe(3)
    expect(res.output).toContain('Missing images')
    expect(res.output).toContain('page 2')
    expect(res.output).toContain('https://img.example/broken.jpg')
  })

  it('no page generation pipeline available → fails fast', async () => {
    const { access } = makeAccess()
    delete (access as { generatePageLocal?: unknown }).generatePageLocal
    const skill = createSlidesSkill(access)
    const r = (await skill.executeTool(deckCall(2))) as { isError?: boolean }
    expect(r.isError).toBe(true)
  })
})

describe('generate_deck batched planning (topic mode)', () => {
  const topicCall = (topic: string, approx: number): AgentToolCall => ({
    id: 'c-topic',
    name: 'generate_deck',
    input: { topic, approx_pages: approx, context: 'real source material' },
  })

  it('topic+approx_pages only → plans the outline internally → generates every page one by one', async () => {
    const { access, genPageCalls, getPages } = makeAccess()
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(topicCall('Jinan Travel Guide', 5))) as { output: string }
    // Internal planning produced 5 pages -> generated page by page
    expect(genPageCalls.sort((a, b) => a - b)).toEqual([1, 2, 3, 4, 5])
    expect(getPages()).toBe(5)
    expect(res.output).toContain('5/5')
  })

  it('pages the outline planned are designed from their brief; pages passed in also get the material', async () => {
    const run = async (call: AgentToolCall) => {
      const { access } = makeAccess()
      const contexts: Array<string | undefined> = []
      const generate = access.generatePageLocal!
      access.generatePageLocal = async (args) => {
        contexts.push(args.context)
        return generate(args)
      }
      await createSlidesSkill(access).executeTool(call)
      return contexts
    }
    expect(await run(topicCall('Annual Report', 2))).toEqual([undefined, undefined])
    const direct = deckCall(2)
    direct.input.context = 'real source material'
    expect(await run(direct)).toEqual(['real source material', 'real source material'])
  })

  it('over 12 pages → recursive batched planning (no single huge JSON) → all pages generated', async () => {
    const { access, getPages } = makeAccess()
    const skill = createSlidesSkill(access)
    const plan = access.planDeckOutline!
    const earlier: Array<number | undefined> = []
    const parts: string[] = []
    access.planDeckOutline = async (a) => {
      earlier.push(a.continueFrom?.pages?.length)
      parts.push(`${a.startPage}+${a.count} of ${a.total}`)
      return plan(a)
    }
    const styled: Array<{ context?: string; canvas?: unknown }> = []
    const style = access.generateStyleSkill!
    access.generateStyleSkill = async (a) => {
      styled.push({ context: a.context, canvas: a.canvas })
      return style(a)
    }
    // 20 pages -> PLAN_BATCH=12 -> should plan in 2 batches (12+8)
    const res = (await skill.executeTool(topicCall('Annual Report', 20))) as { output: string }
    // The second batch is shown the twelve pages already planned
    expect(earlier).toEqual([undefined, 12])
    expect(parts).toEqual(['1+12 of 20', '13+8 of 20'])
    expect(styled).toEqual([{ context: 'real source material', canvas: { w: 1280, h: 720 } }])
    expect(getPages()).toBe(20)
    expect(res.output).toContain('20/20')
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('all generated')
  })

  it('clamps an absurd approx_pages to MAX_APPROX_PAGES planner work (genoffice#1100)', async () => {
    const { access, getPages } = makeAccess()
    let planCalls = 0
    const plan = access.planDeckOutline!
    access.planDeckOutline = async (a) => {
      planCalls++
      return plan(a)
    }
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('Everything', 100000))
    expect(getPages()).toBe(MAX_APPROX_PAGES)
    expect(planCalls).toBeLessThanOrEqual(Math.ceil(MAX_APPROX_PAGES / 12))
    const schema = skill.tools.find((t) => t.name === 'generate_deck')!.inputSchema as {
      properties: { approx_pages: { maximum?: number } }
    }
    expect(schema.properties.approx_pages.maximum).toBe(MAX_APPROX_PAGES)
  })

  it('style generated independently → the same styleSkill is passed to every page (consistent across pages)', async () => {
    const { access, stylesSeen } = makeAccess()
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('Jinan Travel Guide', 4))
    // The style each page received is the independently generated styleSkill, and all are identical
    expect(stylesSeen.length).toBe(4)
    expect(stylesSeen.every((s) => s === 'STYLE_SKILL_FOR:Jinan Travel Guide')).toBe(true)
  })
})

describe('generate_deck lands pages while generating + retries', () => {
  const deckCall = (n: number): AgentToolCall => ({
    id: 'c',
    name: 'generate_deck',
    input: {
      core_hook: 'h',
      style: 's',
      pages: Array.from({ length: n }, (_, i) => ({
        title: `T${i + 1}`,
        brief: 'b',
        layout: 'data',
        image_queries: [],
      })),
    },
  })

  it('a page that cannot be generated → other pages still land in page order, no blocking', async () => {
    const { access, getPages, landOrder } = makeAccess({ failPages: [2] })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(4))) as { output: string }
    // Page 2 hangs; 1/3/4 land (later pages not blocked by page 2)
    expect(getPages()).toBe(3)
    expect(res.output).toContain('page 2 (mock fail) could not be generated')
    // Landed content doesn't contain PAGE2
    expect(landOrder.some((l) => l.includes('T1'))).toBe(true)
    expect(landOrder.some((l) => l.includes('T3'))).toBe(true)
    expect(landOrder.some((l) => l.includes('T2'))).toBe(false)
    // The progress checklist names pages precisely: page 2 is missing (not misattributed to the last page)
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('page 2 "T2"')
  })

  it('a page that cannot be generated is not asked for again after the others', async () => {
    const { access, getPages, genPageCalls } = makeAccess({ failPages: [2] })
    const skill = createSlidesSkill(access)
    await skill.executeTool(deckCall(3))
    expect(getPages()).toBe(2)
    expect(genPageCalls.filter((n) => n === 2).length).toBe(1)
  })

  it('all pages fail to land initially (zero landed) → retry round still inserts: first page via insertMode, rest via insert_at', async () => {
    const { access, getPages, landOrder } = makeAccess({ landFailOnce: [1, 2] })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(2))) as { output: string }
    expect(getPages()).toBe(2)
    expect(res.output).toContain('2/2')
    expect(landOrder.some((l) => l.startsWith('replace:') && l.includes('PAGE1'))).toBe(true)
    expect(landOrder.some((l) => l.startsWith('insert@1:') && l.includes('PAGE2'))).toBe(true)
  })

  it('pages that failed to land → after retry inserted back at their original position via insert_at', async () => {
    // Page 2's HTML generates fine but the first landing (conversion) fails once
    const { access, getPages, landOrder } = makeAccess({ landFailOnce: [2] })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(deckCall(3))) as { output: string }
    // All three pages end up present; page 2 is inserted back at index=1 via insert_at (after page 1)
    expect(getPages()).toBe(3)
    expect(landOrder.some((l) => l.startsWith('insert@1:') && l.includes('PAGE2'))).toBe(true)
    expect(res.output).toContain('3/3')
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('all generated')
  })
})

describe('generate_deck in-tool image search', () => {
  it('image_queries are keywords → tool searches images → real URLs passed to generatePageLocal', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess()
    const skill = createSlidesSkill(access)
    const call: AgentToolCall = {
      id: 'c-img',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [
          {
            title: 'Cover',
            brief: 'b',
            layout: 'cover',
            image_queries: ['summer palace kunming lake'],
          },
          { title: 'Body', brief: 'b', layout: 'content', image_queries: [] },
        ],
      },
    }
    await skill.executeTool(call)
    // searchImages should be called once (a keyword only, not a URL)
    expect(imageSearchCalls).toEqual(['summer palace kunming lake'])
    // the call stays as it was written: the URLs found are not written into it
    expect((call.input.pages as Array<{ image_queries: string[] }>)[0]!.image_queries).toEqual([
      'summer palace kunming lake',
    ])
    // Page 1 (pageIndex=1) should receive the real searched URL
    expect(imagesSeen[0]).toEqual(['https://mock.img/summer%20palace%20kunming%20lake.jpg'])
    // Page 2 has no image slot
    expect(imagesSeen[1]).toEqual([])
  })

  it('image_queries already http(s) URLs → used directly without re-searching', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess()
    const skill = createSlidesSkill(access)
    const existingUrl = 'https://example.com/preloaded.jpg'
    const call: AgentToolCall = {
      id: 'c-url',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [{ title: 'P1', brief: 'b', layout: 'content', image_queries: [existingUrl] }],
      },
    }
    await skill.executeTool(call)
    // Already a URL; searchImages should not be called
    expect(imageSearchCalls).toEqual([])
    // generatePageLocal should receive the original URL
    expect(imagesSeen[0]).toEqual([existingUrl])
  })

  it('same keyword across pages → searched once per deck, each page gets a different candidate image (deduped across pages)', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess({ searchImagesMulti: 5 })
    const skill = createSlidesSkill(access)
    const call: AgentToolCall = {
      id: 'c-dedup',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [
          { title: 'P1', brief: 'b', layout: 'content', image_queries: ['beijing hutong'] },
          { title: 'P2', brief: 'b', layout: 'content', image_queries: ['Beijing  Hutong'] }, // case/whitespace differences count as the same keyword
          { title: 'P3', brief: 'b', layout: 'content', image_queries: ['beijing hutong'] },
        ],
      },
    }
    await skill.executeTool(call)
    // Three pages sharing one keyword trigger only one search
    expect(imageSearchCalls).toEqual(['beijing hutong'])
    // Each of the three pages gets one image, all distinct
    const firstImages = imagesSeen.map((a) => a[0]).filter(Boolean)
    expect(firstImages.length).toBe(3)
    expect(new Set(firstImages).size).toBe(3)
  })

  it('not enough candidate images to go around → falls back to reusing the first one (an image beats no image)', async () => {
    const { access, imagesSeen } = makeAccess({ searchImagesMulti: 1 })
    const skill = createSlidesSkill(access)
    const call: AgentToolCall = {
      id: 'c-fallback',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [
          { title: 'P1', brief: 'b', layout: 'content', image_queries: ['great wall'] },
          { title: 'P2', brief: 'b', layout: 'content', image_queries: ['great wall'] },
        ],
      },
    }
    await skill.executeTool(call)
    // Only 1 candidate; both pages get an image (reuse fallback)
    expect(imagesSeen.every((a) => a.length === 1)).toBe(true)
  })

  it('a page gets the search result a look at them preferred, not the first one', async () => {
    const { access, imagesSeen } = makeAccess({
      searchImagesMulti: 5,
      pickImages: () => [3, 1],
    })
    const skill = createSlidesSkill(access)
    await skill.executeTool({
      id: 'c-pick',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [
          { title: 'P1', brief: 'b', layout: 'content', image_queries: ['car carrier port'] },
          { title: 'P2', brief: 'b', layout: 'content', image_queries: ['car carrier port'] },
          { title: 'P3', brief: 'b', layout: 'content', image_queries: ['car carrier port'] },
        ],
      },
    })
    const url = (n: number) => `https://mock.img/${encodeURIComponent('car carrier port')}-${n}.jpg`
    // the preferred one, then the next that suits; with both used, the preferred one again
    expect(imagesSeen.map((a) => a[0])).toEqual([url(4), url(2), url(4)])
  })

  it('a page whose search returned nothing that suits it keeps the first result', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess({
      searchImagesMulti: 5,
      pickImages: (query) => (query === 'cold chain chart' ? { searchAgain: 'cold chain' } : []),
    })
    const skill = createSlidesSkill(access)
    await skill.executeTool({
      id: 'c-pick-none',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [
          { title: 'P1', brief: 'b', layout: 'content', image_queries: ['cold chain chart'] },
        ],
      },
    })
    expect(imageSearchCalls).toEqual(['cold chain chart', 'cold chain'])
    // the second search was wrong too: its first result, and no third search
    expect(imagesSeen[0]).toEqual([`https://mock.img/${encodeURIComponent('cold chain')}-1.jpg`])
  })

  it('a search whose results are all wrong is made again in the words the look gave', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess({
      searchImagesMulti: 8,
      pickImages: (query) => (query === 'maple bridge' ? { searchAgain: 'temple bridge' } : [7]),
    })
    const skill = createSlidesSkill(access)
    await skill.executeTool({
      id: 'c-pick-again',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [{ title: 'P1', brief: 'b', layout: 'content', image_queries: ['maple bridge'] }],
      },
    })
    expect(imageSearchCalls).toEqual(['maple bridge', 'temple bridge'])
    // the repeat search returns more to choose from than the first
    expect(imagesSeen[0]).toEqual([`https://mock.img/${encodeURIComponent('temple bridge')}-8.jpg`])
  })

  it('topic mode: planned keywords → internal image search end to end → every page prompt receives real URLs', async () => {
    const { access, imageSearchCalls, imagesSeen } = makeAccess({
      searchImagesMulti: 5,
      planImageQueries: ['city skyline night'],
    })
    const skill = createSlidesSkill(access)
    const call: AgentToolCall = {
      id: 'c-topic-img',
      name: 'generate_deck',
      input: { topic: 'City Nightscape', approx_pages: 3, context: 'real source material' },
    }
    await skill.executeTool(call)
    // Three pages planned with the same keyword -> searched only once
    expect(imageSearchCalls).toEqual(['city skyline night'])
    // Every page receives a real URL, all distinct
    const firstImages = imagesSeen.map((a) => a[0]).filter(Boolean)
    expect(firstImages.length).toBe(3)
    expect(new Set(firstImages).size).toBe(3)
    expect(firstImages.every((u) => u!.startsWith('https://mock.img/'))).toBe(true)
  })

  it('pictures the outline asks to have generated are made, two a page at most, and reach the page after the searched ones', async () => {
    const { access, imagesSeen, picturePrompts, planAsked, pageArgsSeen } = makeAccess({
      planImageQueries: ['harbor'],
      planImagePrompts: ['paper boats on ink', 'no such thing', 'a third one'],
      generatePicture: (prompt) =>
        prompt === 'no such thing' ? null : `https://made.img/${encodeURIComponent(prompt)}.png`,
    })
    await createSlidesSkill(access).executeTool({
      id: 'c-gen-pic',
      name: 'generate_deck',
      input: { topic: 'Harbors', approx_pages: 1, context: 'real source material' },
    })
    expect(planAsked).toEqual([true])
    expect(picturePrompts.sort()).toEqual(['16:9|no such thing', '16:9|paper boats on ink'])
    expect(imagesSeen[0]).toEqual([
      'https://mock.img/harbor.jpg',
      `https://made.img/${encodeURIComponent('paper boats on ink')}.png`,
    ])
    expect(pageArgsSeen[0]!.imageDetails).toContainEqual({
      url: `https://made.img/${encodeURIComponent('paper boats on ink')}.png`,
      query: 'paper boats on ink',
      generated: true,
    })
    expect(pageArgsSeen[0]!.missingImages).toEqual(['no such thing'])
  })

  it('where pictures cannot be generated the outline is not offered them and none is made', async () => {
    const { access, imagesSeen, picturePrompts, planAsked } = makeAccess({
      planImagePrompts: ['paper boats on ink'],
      generatePicture: () => 'https://made.img/x.png',
      pictureGenerationOff: true,
    })
    await createSlidesSkill(access).executeTool({
      id: 'c-gen-off',
      name: 'generate_deck',
      input: { topic: 'Harbors', approx_pages: 1, context: 'real source material' },
    })
    expect(planAsked).toEqual([false])
    expect(picturePrompts).toEqual([])
    expect(imagesSeen[0]).toEqual([])
  })

  it('a page is told what each picture was searched for, its size, and the searches that found nothing', async () => {
    const { access } = makeAccess()
    access.searchImages = async (query) =>
      query === 'empty' ? [] : [{ url: `https://mock.img/${query}.jpg`, width: 1600, height: 900 }]
    const seen: Array<{ imageDetails?: unknown; missingImages?: unknown }> = []
    const generate = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      seen.push({ imageDetails: args.imageDetails, missingImages: args.missingImages })
      return generate(args)
    }
    await createSlidesSkill(access).executeTool({
      id: 'c-img',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [{ title: 'P1', brief: 'b', layout: 'content', image_queries: ['harbor', 'empty'] }],
      },
    })
    expect(seen[0]).toEqual({
      imageDetails: [
        { url: 'https://mock.img/harbor.jpg', query: 'harbor', width: 1600, height: 900 },
      ],
      missingImages: ['empty'],
    })
  })

  it('image search fails → fail-open, that image slot stays empty, generation completes normally', async () => {
    const { access, getPages } = makeAccess({ searchImagesFail: true })
    const skill = createSlidesSkill(access)
    const call: AgentToolCall = {
      id: 'c-fail',
      name: 'generate_deck',
      input: {
        core_hook: 'h',
        style: 's',
        pages: [{ title: 'P1', brief: 'b', layout: 'content', image_queries: ['beijing hutong'] }],
      },
    }
    const res = (await skill.executeTool(call)) as { output: string; isError?: boolean }
    // Image-search failure doesn't affect the main chain: pages still land
    expect(res.isError).toBeFalsy()
    expect(getPages()).toBe(1)
  })

  it('a later outline batch that fails is reported: the pages planned are not the deck asked for', async () => {
    const { access, genPageCalls } = makeAccess()
    const plan = access.planDeckOutline!
    access.planDeckOutline = async (a) =>
      a.startPage > 1 ? { ok: false, error: 'Empty output' } : plan(a)
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool({
      id: 'c-plan-short',
      name: 'generate_deck',
      input: { topic: 'Test Topic', approx_pages: 20 },
    })) as { output: string; isError?: boolean }
    expect(genPageCalls).toHaveLength(12)
    expect(res.output).toContain('Only 12 of the 20 pages asked for were planned')
    expect(res.output).toContain('Empty output')
    expect(res.output).toContain('8 more were asked for and never planned')
    expect(res.output).not.toContain('✅ Complete')
    // pages added afterwards count against it, and only all of them settle it
    access.getSlides = () => openDeck
    const some = (await skill.executeTool(deckCall(3, 'append'))) as { output: string }
    expect(some.output).toContain('5 more were asked for and never planned')
    // planning the rest that stops early again leaves what is still missing, counted once
    access.planDeckOutline = async (a) =>
      a.startPage > 1
        ? { ok: false, error: 'Empty output' }
        : plan({ ...a, count: Math.min(a.count, 2) })
    const again = (await skill.executeTool({
      id: 'c-plan-rest',
      name: 'generate_deck',
      input: { topic: 'Test Topic', approx_pages: 5, insert_mode: 'append' },
    })) as { output: string }
    expect(again.output).toContain('3 more were asked for and never planned')
    const rest = (await skill.executeTool(deckCall(3, 'append'))) as { output: string }
    expect(rest.output).toContain('✅ Complete: 3 pages planned')
  })

  it('pages passed for a deck with nothing on it are a new deck: a designed style, and their pictures made', async () => {
    const { access, stylesSeen, landOrder, picturePrompts, imagesSeen } = makeAccess({
      generatePicture: (prompt) => `https://made.img/${encodeURIComponent(prompt)}.png`,
    })
    access.getSlides = () => [{ nodes: [] } as unknown as RenderSlide]
    const styleAsked: Array<{ topic: string; styleHint?: string; context?: string }> = []
    access.generateStyleSkill = async (a) => {
      styleAsked.push({ topic: a.topic, styleHint: a.styleHint, context: a.context })
      return { ok: true, styleSkill: 'DESIGNED' }
    }
    const call = deckCall(2, 'append')
    delete call.input.core_hook
    ;(call.input.pages as Array<Record<string, unknown>>)[1]!.image_prompts = ['a quiet harbour']
    const res = (await createSlidesSkill(access).executeTool(call)) as { isError?: boolean }
    expect(res.isError).toBeFalsy()
    expect(styleAsked).toEqual([
      {
        topic: 'Page 1 Title',
        styleHint: 'Deep navy + gold',
        context: 'The pages of this deck:\n1. Page 1 Title: brief1\n2. Page 2 Title: brief2',
      },
    ])
    expect(stylesSeen).toEqual(['DESIGNED', 'DESIGNED'])
    expect(landOrder[0]).toMatch(/^replace:/)
    expect(picturePrompts).toHaveLength(1)
    expect(imagesSeen[1]).toEqual(['https://made.img/a%20quiet%20harbour.png'])
  })

  it('outline planning fails → plan progress marked error (no longer stuck at running)', async () => {
    const { access } = makeAccess()
    const events: Array<{ stage: string; status?: string }> = []
    access.planDeckOutline = async () => ({
      ok: false,
      error: "outline JSON parse failed: Expected ','",
    })
    access.onProgress = (e) => {
      events.push({ stage: e.stage, status: 'status' in e ? e.status : undefined })
    }
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool({
      id: 'c-plan-fail',
      name: 'generate_deck',
      input: { topic: 'Test Topic', approx_pages: 10 },
    })) as { output: string; isError?: boolean }
    expect(res.isError).toBeTruthy()
    expect(res.output).toContain('Planning failed')
    const planEvents = events.filter((e) => e.stage === 'plan')
    expect(planEvents.some((e) => e.status === 'running')).toBe(true)
    expect(planEvents.some((e) => e.status === 'error')).toBe(true)
    expect(planEvents.at(-1)?.status).toBe('error')
  })
})

describe('generate_deck Style Skill template persistence', () => {
  const topicCall = (topic: string, opts?: { style_template?: string }): AgentToolCall => ({
    id: 'c-tpl',
    name: 'generate_deck',
    input: {
      topic,
      approx_pages: 2,
      ...(opts?.style_template ? { style_template: opts.style_template } : {}),
    },
  })

  it('saveSidecar is called after generate_deck completes, with styleSkill and topic', async () => {
    const { access, sidecarSaves } = makeAccess()
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('Beijing Travel'))
    expect(sidecarSaves.length).toBe(1)
    expect(sidecarSaves[0]!.styleSkill).toBe('STYLE_SKILL_FOR:Beijing Travel')
    expect(sidecarSaves[0]!.topic).toBe('Beijing Travel')
    expect(sidecarSaves[0]!.createdAt).toBeTruthy()
  })

  it('saveSidecar is not called when all pages fail to generate', async () => {
    const { access, sidecarSaves } = makeAccess({ failPages: [1, 2] })
    const doneEvents: Array<{ total: number; outcome?: string }> = []
    access.onProgress = (e) => {
      if (e.stage === 'done') doneEvents.push({ total: e.total, outcome: e.outcome })
    }
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(topicCall('Shanghai Travel'))) as { isError?: boolean }
    expect(res.isError).toBe(true)
    // landedPages=0 -> no sidecar written
    expect(sidecarSaves.length).toBe(0)
    // the terminal progress event says failed; the card must not read it as "done, 0 slides"
    expect(doneEvents).toEqual([{ total: 0, outcome: 'failed' }])
  })

  it('state.lastStyleSkill is recorded after generate_deck and usable by save_style_template', async () => {
    const { access, savedTemplates } = makeAccess()
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('Chengdu Cuisine'))
    // Then call save_style_template
    const saveCall: AgentToolCall = {
      id: 'c-save',
      name: 'save_style_template',
      input: { name: 'Chengdu Style' },
    }
    const res = (await skill.executeTool(saveCall)) as { output: string; isError?: boolean }
    expect(res.isError).toBeFalsy()
    expect(res.output).toContain('Chengdu Style')
    expect(savedTemplates['Chengdu Style']?.styleSkill).toBe('STYLE_SKILL_FOR:Chengdu Cuisine')
  })

  it('a slide regenerated later is designed with the hook and topic of the deck it belongs to', async () => {
    const { access } = makeAccess()
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('Chengdu Cuisine'))
    access.getSlides = () => [{ nodes: [] } as unknown as RenderSlide]
    access.regenerateSlide = async () => ({ ok: true })
    let seen: { coreHook?: string; topic?: string; style?: string } = {}
    access.generatePageLocal = async (args) => {
      seen = { coreHook: args.coreHook, topic: args.topic, style: args.style }
      return { ok: true, marker: 'genpptx:REDO' }
    }
    await skill.executeTool({
      id: 'c-redo',
      name: 'regenerate_slide',
      input: { slideIndex: 0, title: 'Hot pot', brief: 'What goes in the pot', layout: 'x' },
    })
    expect(seen).toEqual({
      coreHook: 'CH:Chengdu Cuisine',
      topic: 'Chengdu Cuisine',
      style: 'STYLE_SKILL_FOR:Chengdu Cuisine',
    })
  })

  it('pages appended to a reopened deck, and a slide regenerated in it, take the style the deck kept', async () => {
    const { access, stylesSeen, sidecarSaves } = makeAccess()
    access.loadSidecar = async () => ({
      styleSkill: 'KEPT STYLE',
      topic: 'Chengdu Cuisine',
      coreHook: 'Eat the city',
    })
    let style = 0
    access.generateStyleSkill = async () => {
      style++
      return { ok: true, styleSkill: 'NEW' }
    }
    const hooks: string[] = []
    const topics: Array<string | undefined> = []
    const generate = access.generatePageLocal!
    access.generatePageLocal = async (args) => {
      hooks.push(args.coreHook)
      topics.push(args.topic)
      return generate(args)
    }
    const skill = createSlidesSkill(access)
    const call = deckCall(2, 'append')
    delete call.input.core_hook
    await skill.executeTool(call)
    expect(stylesSeen).toEqual(['KEPT STYLE', 'KEPT STYLE'])
    expect(hooks).toEqual(['Eat the city', 'Eat the city'])
    expect(topics).toEqual(['Chengdu Cuisine', 'Chengdu Cuisine'])
    expect(style).toBe(0)
    expect(sidecarSaves).toEqual([])

    access.getSlides = () => [{ nodes: [] } as unknown as RenderSlide]
    access.regenerateSlide = async () => ({ ok: true })
    await skill.executeTool({
      id: 'c-redo',
      name: 'regenerate_slide',
      input: { slideIndex: 0, title: 'Hot pot', brief: 'What goes in the pot', layout: 'x' },
    })
    expect(stylesSeen[2]).toBe('KEPT STYLE')
    expect(hooks[2]).toBe('Eat the city')
  })

  it('pages added to a deck with no style on record ask for a description of its pages', async () => {
    const run = async (slide: unknown) => {
      const { access, genPageCalls } = makeAccess()
      access.getSlides = () => [slide as RenderSlide]
      const call = deckCall(2, 'append')
      delete call.input.style
      const res = (await createSlidesSkill(access).executeTool(call)) as {
        output: string
        isError?: boolean
      }
      return { res, genPageCalls }
    }
    const titled = {
      nodes: [
        {
          type: 'text',
          sourceId: 't1',
          box: { x: 0, y: 0, w: 100, h: 40, rotationDeg: 0 },
          fill: { kind: 'none' },
          text: { lines: [{ runs: [{ text: 'Quarterly review' }] }] },
        },
      ],
    }
    const withPages = await run(titled)
    expect(withPages.res.isError).toBe(true)
    expect(withPages.res.output).toContain('This deck has no saved style')
    expect(withPages.genPageCalls).toEqual([])
    // The blank slide of a new file is no deck to match
    const blank = await run({ nodes: [] })
    expect(blank.res.isError).toBeFalsy()
    expect(blank.genPageCalls).toHaveLength(2)
  })

  it('save_style_template without a prior generate_deck → errors', async () => {
    const { access } = makeAccess()
    const skill = createSlidesSkill(access)
    const saveCall: AgentToolCall = {
      id: 'c-save2',
      name: 'save_style_template',
      input: { name: 'invalid' },
    }
    const res = (await skill.executeTool(saveCall)) as { isError?: boolean }
    expect(res.isError).toBe(true)
  })

  it('list_style_templates lists saved templates', async () => {
    const { access } = makeAccess({
      styleTemplates: {
        'Minimal Blue White': {
          topic: 'Tech',
          styleSkill: 'SK1',
          createdAt: '2024-01-01T00:00:00Z',
        },
      },
    })
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool({
      id: 'c-list',
      name: 'list_style_templates',
      input: {},
    })) as { output: string }
    expect(res.output).toContain('Minimal Blue White')
    expect(res.output).toContain('Tech')
  })

  it('generate_deck with style_template → skips generateStyleSkill and uses the template styleSkill directly', async () => {
    const { access, stylesSeen } = makeAccess({
      styleTemplates: {
        'Minimal Blue White': {
          topic: 'Tech',
          styleSkill: 'TEMPLATE_SKILL',
          createdAt: '2024-01-01T00:00:00Z',
        },
      },
    })
    const skill = createSlidesSkill(access)
    await skill.executeTool(topicCall('AI Product', { style_template: 'Minimal Blue White' }))
    // The style each page receives should be the template's styleSkill (not generateStyleSkill output)
    expect(stylesSeen.every((s) => s === 'TEMPLATE_SKILL')).toBe(true)
  })

  it('style_template not found → fail-open, degrades to normal generation (no error)', async () => {
    const { access, stylesSeen, getPages } = makeAccess()
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(
      topicCall('Urban Planning', { style_template: 'nonexistent-template' }),
    )) as { isError?: boolean; output: string }
    // Fail-open when missing: degrade to normal generation without isError
    expect(res.isError).toBeFalsy()
    expect(getPages()).toBe(2)
    // After degrading, uses the style produced by generateStyleSkill
    expect(stylesSeen.every((s) => s === 'STYLE_SKILL_FOR:Urban Planning')).toBe(true)
  })
})

describe('generate_deck attachment gate', () => {
  const topicCall: AgentToolCall = {
    id: 'c-gate',
    name: 'generate_deck',
    input: { topic: 'Weekly Sales Report', approx_pages: 3, context: 'real source material' },
  }

  it('unread text attachments present → generate_deck refuses and names them', async () => {
    const { access, getPages } = makeAccess()
    access.unreadTextAttachments = () => ['weekly-report-jordan-jul20-24.docx']
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(topicCall)) as { isError?: boolean; output: string }
    expect(res.isError).toBe(true)
    expect(res.output).toContain('weekly-report-jordan-jul20-24.docx')
    expect(res.output).toContain('read_attachment')
    // Nothing was generated or landed
    expect(getPages()).toBe(0)
  })

  it('all text attachments read (or none attached) → generate_deck proceeds', async () => {
    const { access, getPages } = makeAccess()
    access.unreadTextAttachments = () => []
    const skill = createSlidesSkill(access)
    const res = (await skill.executeTool(topicCall)) as { isError?: boolean }
    expect(res.isError).toBeFalsy()
    expect(getPages()).toBe(3)
  })

  it('a finished page hands its place to the next one, and the first page goes out alone until it is answered', async () => {
    const { access, landOrder } = makeAccess()
    const inner = access.generatePageLocal!
    const started: number[] = []
    const release = new Map<number, () => void>()
    const tick = () => new Promise((done) => setTimeout(done, 0))
    let answerFirst = (): void => undefined
    access.generatePageLocal = async (args) => {
      started.push(args.pageIndex)
      if (args.pageIndex === 1) answerFirst = args.onResponseStarted!
      await new Promise<void>((done) => release.set(args.pageIndex, done))
      return inner(args)
    }
    const run = createSlidesSkill(access).executeTool(deckCall(4))
    while (started.length === 0) await tick()
    await tick()
    expect(started).toEqual([1])
    answerFirst()
    while (started.length < 2) await tick()
    expect(started).toEqual([1, 2])
    // page 1 is still being written: page 2's place goes to page 3
    release.get(2)!()
    while (started.length < 3) await tick()
    expect(started).toEqual([1, 2, 3])
    expect(landOrder).toEqual([])
    release.get(1)!()
    while (started.length < 4) await tick()
    release.get(3)!()
    release.get(4)!()
    await run
    expect(landOrder.map((l) => l.match(/PAGE\d/)![0])).toEqual([
      'PAGE1',
      'PAGE2',
      'PAGE3',
      'PAGE4',
    ])
  })

  it('the next page is asked for while a finished one is still being put into the deck', async () => {
    const { access, genPageCalls, getPages } = makeAccess()
    const land = access.landGeneratedPages!
    let landed = (): void => undefined
    const landing = new Promise<void>((done) => (landed = done))
    access.landGeneratedPages = async (...args) => {
      await landing
      return land(...args)
    }
    const run = createSlidesSkill(access).executeTool(deckCall(4))
    for (let i = 0; i < 20; i++) await new Promise((done) => setTimeout(done, 0))
    expect([...genPageCalls].sort((a, b) => a - b)).toEqual([1, 2, 3, 4])
    expect(getPages()).toBe(0)
    landed()
    await run
    expect(getPages()).toBe(4)
  })
})
