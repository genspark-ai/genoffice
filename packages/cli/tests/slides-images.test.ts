import {
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { PNG } from 'pngjs'
import { slidesCommand } from '../src/commands/slides'
import { sheetHeading } from '../src/formats/deck-images'
import { tempDir } from './helpers'

const searches = vi.hoisted(() => ({
  made: [] as string[],
  hits: {} as Record<string, string[]>,
  down: [] as string[],
}))
const pictures = vi.hoisted(() => ({
  configured: false,
  asked: [] as { prompt: string; aspectRatio?: string }[],
  failing: [] as string[],
  held: undefined as Promise<void> | undefined,
  webp: false,
  broken: false,
  mislabeled: false,
}))

vi.mock('@genoffice/ai-provider', async (original) => ({
  ...(await original<typeof import('@genoffice/ai-provider')>()),
  imageGenerationAvailable: () => pictures.configured,
}))
vi.mock('../src/commands/image', () => ({
  loadGeneratedImage: async () => {
    if (pictures.broken) return { bytes: new Uint8Array([0x89, 0x50, 0x4e, 0x47]), ext: 'png' }
    if (pictures.webp)
      return {
        bytes: new TextEncoder().encode('RIFF....WEBP'),
        ext: pictures.mislabeled ? 'png' : 'webp',
      }
    const png = new PNG({ width: 160, height: 90 })
    return { bytes: new Uint8Array(PNG.sync.write(png)), ext: 'png' }
  },
}))
vi.mock('@genoffice/ai-search', () => ({
  hasGskAuth: () => false,
  readAiSettingsFile: () => ({}),
  localMediaRoots: () => [],
  generateImageTool: async (_settings: string, input: { prompt: string; aspectRatio?: string }) => {
    pictures.asked.push(input)
    await pictures.held
    return pictures.failing.some((words) => input.prompt.startsWith(words))
      ? { error: 'the provider refused' }
      : { url: 'https://x.test/made.png' }
  },
  imageSearchTool: async (_settings: string, query: string) => {
    searches.made.push(query)
    if (searches.down.includes(query))
      return { method: 'error', error: 'provider is down', images: [] }
    return {
      method: 'test',
      images: (searches.hits[query] ?? []).map((imageUrl) => ({ title: '', imageUrl })),
    }
  },
}))
vi.mock('../src/cloud', () => ({ prepareCloud: async () => {}, aiSettingsPath: () => '' }))
// a picture on the web, by the last path segment: `missing` does not download, `page` is not a picture
vi.mock('../src/formats/image-source', () => ({
  readImageSource: async (url: string) => {
    const name = url.split('/').pop()!
    if (name === 'missing') return null
    if (name === 'page') return { bytes: new TextEncoder().encode('<html>'), ext: 'html' }
    const png = new PNG({ width: 40, height: 30 })
    png.data.fill(name.charCodeAt(0))
    return { bytes: new Uint8Array(PNG.sync.write(png)), ext: 'png' }
  },
}))
// no GenOffice app under test: the sheets are the part that needs it
vi.mock('../src/formats/render', async (original) => ({
  ...(await original<typeof import('../src/formats/render')>()),
  renderToPngs: async () => {
    throw new Error('GenOffice is not installed')
  },
}))

const dirs: string[] = []
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
  searches.made = []
  searches.down = []
  pictures.configured = false
  pictures.asked = []
  pictures.failing = []
  pictures.held = undefined
  vi.useRealTimers()
  pictures.webp = false
  pictures.broken = false
  pictures.mislabeled = false
})

const page = (title: string, image_queries: string[]) => ({
  title,
  type: 'content',
  layout: 'two_column',
  brief: `${title}: the 2024 figures of the brief in two columns, with the source under each one.`,
  image_queries,
})

interface Detail {
  pages: {
    page: number
    queries: {
      query: string
      suggested: string | null
      error?: string
      generated?: true
      picked?: string[]
      searchedAgain?: string
      candidates: { n: number; url: string; file: string }[]
    }[]
  }[]
  notes: string[]
}

describe('slides images', () => {
  it('writes on a sheet the page number a pick is given for it', () => {
    expect(sheetHeading(0, 'Cover', { query: 'port', suggested: null, candidates: [] })).toBe(
      'page 0, Cover: "port"',
    )
  })

  const run = (dir: string, flags: Record<string, string | true> = {}) =>
    slidesCommand.run(
      { positionals: ['images', 'outline.json'], flags },
      { cwd: dir, env: {}, log: () => {}, warn: () => {} },
    )

  it('takes what a look answered: the fitting candidates, one search made again, the first result at the end', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [page('Cover', ['port']), page('Cranes', ['port']), page('Ships', ['ship', 'dock'])],
      }),
    )
    searches.hits = {
      port: ['https://x.test/a', 'https://x.test/b', 'https://x.test/c'],
      ship: ['https://x.test/d', 'https://x.test/e'],
      dock: ['https://x.test/f'],
      'Rotterdam harbour': ['https://x.test/d', 'https://x.test/g', 'https://x.test/h'],
    }
    const of = async (flags: Record<string, string | true> = {}) =>
      ((await run(dir, flags)).detail as unknown as Detail).pages
    const letter = (file: string | null) =>
      String.fromCharCode(PNG.sync.read(readFileSync(file!)).data[0]!)
    expect((await of()).map((p) => letter(p.queries[0]!.suggested))).toEqual(['a', 'b', 'd'])

    // the cover's look: the third fits best, then the first; the second page keeps its own
    const cover = await of({ page: '0', pick: '3, 1' })
    expect(cover[0]!.queries[0]!.picked!.map(letter)).toEqual(['c', 'a'])
    expect(letter(cover[0]!.queries[0]!.suggested)).toBe('c')
    expect((await of()).map((p) => letter(p.queries[0]!.suggested))).toEqual(['c', 'b', 'd'])

    // a page with two searches says which one the answer is for
    await expect(run(dir, { page: '2', pick: '1' })).rejects.toThrow('plans 2 searches')
    await expect(run(dir, { pick: '1' })).rejects.toThrow('add --page')
    await expect(run(dir, { page: '0', pick: 'the second one' })).rejects.toThrow(
      'names no candidate',
    )

    // every result wrong: the search asked for is made once, without what was already shown
    searches.made = []
    const asked = await run(dir, { page: '2', query: 'ship', pick: 'none: Rotterdam harbour' })
    const ships = (asked.detail as unknown as Detail).pages
    expect(searches.made).toEqual(['Rotterdam harbour'])
    expect(asked.summary).toContain('1 search(es) made')
    expect(ships[0]!.queries[0]!.searchedAgain).toBe('Rotterdam harbour')
    expect(ships[0]!.queries[0]!.candidates.map((c) => [c.n, letter(c.file)])).toEqual([
      [1, 'g'],
      [2, 'h'],
    ])
    // wrong again: no third search, the first result stands
    const stands = await of({ page: '2', query: 'ship', pick: 'none: harbour' })
    expect(searches.made).toEqual(['Rotterdam harbour'])
    expect(stands[0]!.queries[0]!.picked!.map(letter)).toEqual(['g'])
    expect(letter(stands[0]!.queries[0]!.suggested)).toBe('g')
  })

  it('keeps a look to what its sheet draws and to the one search it may ask for', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({ core_hook: 'Ports move the world', pages: [page('Cover', ['port'])] }),
    )
    const urls = (names: string) => [...names].map((name) => `https://x.test/${name}`)
    searches.hits = { port: urls('abc'), harbour: urls('a'), quay: urls('defghijk') }
    const letter = (file: string | null) =>
      String.fromCharCode(PNG.sync.read(readFileSync(file!)).data[0]!)
    const ask = async (pick: string) => {
      const out = await run(dir, { page: '0', pick })
      return (out.detail as unknown as Detail).pages[0]!.queries[0]!
    }
    await run(dir)

    // the provider is down: nothing is chosen for the page, and the search may be asked for again
    searches.down = ['quay']
    const failed = await ask('none: quay')
    expect(failed.error).toContain('provider is down')
    expect(failed.picked).toBeUndefined()
    expect(failed.candidates.map((c) => letter(c.file))).toEqual(['a', 'b', 'c'])
    searches.down = []

    // a search that brings nothing new was still the one search: the first result stands
    searches.made = []
    expect((await ask('none: harbour')).picked!.map(letter)).toEqual(['a'])
    expect((await ask('none: quay')).picked!.map(letter)).toEqual(['a'])
    expect(searches.made).toEqual(['harbour'])
  })

  it('shows of a search made again as many as the sheet draws, numbered as drawn', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({ core_hook: 'Ports move the world', pages: [page('Cover', ['port'])] }),
    )
    searches.hits = {
      port: ['https://x.test/a'],
      quay: [...'defghijk'].map((name) => `https://x.test/${name}`),
    }
    const letter = (file: string | null) =>
      String.fromCharCode(PNG.sync.read(readFileSync(file!)).data[0]!)
    const ask = async (pick: string) => {
      const out = await run(dir, { page: '0', pick })
      return (out.detail as unknown as Detail).pages[0]!.queries[0]!
    }
    const first = (await run(dir)).detail as unknown as Detail
    const again = await ask('none: quay')
    expect(again.candidates.map((c) => [c.n, letter(c.file)])).toEqual(
      [...'defghi'].map((name, i) => [i + 1, name]),
    )
    // a picture gone from the folder: the numbers are the ones the new sheet draws
    rmSync(again.candidates[0]!.file)
    const picked = await ask('2')
    expect(picked.candidates.map((c) => [c.n, letter(c.file)])).toEqual(
      [...'efghi'].map((name, i) => [i + 1, name]),
    )
    expect(picked.picked!.map(letter)).toEqual(['f'])
    // the first search's picture is gone too: what the page is shown still refuses a pick at once
    rmSync(first.pages[0]!.queries[0]!.candidates[0]!.file)
    const made = [...searches.made]
    await expect(run(dir, { page: '0', pick: '6' })).rejects.toThrow('names no candidate')
    expect(searches.made).toEqual(made)
  })

  it('searches a query once, drops what cannot be placed and gives each page its own picture', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [
          page('Cover', ['Container Port']),
          page('Cranes', ['container  port', 'https://example.com/own.png']),
          page('Ships', ['cargo ship']),
        ],
      }),
    )
    searches.hits = {
      'Container Port': ['https://x.test/missing', 'https://x.test/a', 'https://x.test/b'],
      'cargo ship': ['https://x.test/page'],
    }
    const first = await run(dir)
    // two pages share one of the two searches made, and the third photo found nothing
    expect(first.summary).toContain(
      '3 photo(s) planned on 3 page(s), 2 with candidates, 2 search(es) made',
    )
    const detail = first.detail as unknown as Detail
    expect(searches.made.sort()).toEqual(['Container Port', 'cargo ship'])
    const [cover, cranes, ships] = detail.pages
    expect(cover!.queries[0]!.candidates.map((c) => [c.n, c.url])).toEqual([
      [1, 'https://x.test/a'],
      [2, 'https://x.test/b'],
    ])
    expect(cover!.queries[0]!.suggested).toMatch(/02\.png$/)
    // the same search on a later page is given the next picture, and a URL is not searched
    expect(cranes!.queries).toHaveLength(1)
    expect(cranes!.queries[0]!.suggested).toMatch(/03\.png$/)
    expect(existsSync(cranes!.queries[0]!.suggested!)).toBe(true)
    expect(ships!.queries[0]).toMatchObject({ suggested: null, candidates: [] })
    expect(detail.notes[0]).toContain('no contact sheets')

    // asked again for one page: a search that found pictures is not made twice and the page keeps what it was given
    const again = (await run(dir, { page: '1' })).detail as unknown as Detail
    expect(searches.made).toHaveLength(2)

    // a search that brought nothing usable is made again, into a folder no other search has
    searches.hits['cargo ship'] = ['https://x.test/c']
    const retried = (await run(dir, { page: '2' })).detail as unknown as Detail
    expect(searches.made).toHaveLength(3)
    expect(retried.pages[0]!.queries[0]!.candidates[0]!.file).toMatch(/q02[\\/]01\.png$/)
    expect(existsSync(cover!.queries[0]!.suggested!)).toBe(true)
    expect(again.pages.map((p) => p.page)).toEqual([1])
    expect(again.pages[0]!.queries[0]!.suggested).toBe(cranes!.queries[0]!.suggested)
    const state = JSON.parse(readFileSync(join(dir, 'assets', 'images.json'), 'utf-8'))
    expect(Object.keys(state.queries)).toEqual(['container port', 'cargo ship'])
  })

  it('names a search that failed apart from one that found nothing', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [page('Cover', ['harbor']), page('Ships', ['tanker'])],
      }),
    )
    searches.hits = { harbor: ['https://x.test/a'] }
    searches.down = ['tanker']
    const detail = (await run(dir)).detail as unknown as Detail
    expect(detail.pages[1]!.queries[0]!.error).toBe('provider is down')
    expect(detail.notes[0]).toContain('the search for "tanker" failed (provider is down)')

    searches.down = ['harbor', 'tanker']
    rmSync(join(dir, 'assets'), { recursive: true })
    await expect(run(dir)).rejects.toThrow('provider is down')
  })

  it('makes the pictures the outline plans where image generation is configured, and only there', async () => {
    const parent = tempDir()
    dirs.push(parent)
    const dir = join(parent, 'deck')
    mkdirSync(dir)
    // another deck's style a folder above is not this deck's
    writeFileSync(join(parent, 'style.json'), JSON.stringify({ language: 'Loud neon posters.' }))
    // prose around the object and a stray quote, as the deck style itself is read
    writeFileSync(
      join(dir, 'style.json'),
      `Here is the style:
{"colors": {"background": "#FFFFFF", "text": "#112233", "accent1": "#C0392B"},
 "fonts": {"body": "Arial"}, "text": {"title": {"sizePt": 36}},
 "language": "Quiet editorial pages with "one" red accent."}`,
    )
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [
          {
            ...page('Cover', []),
            image_prompts: ['an abstract wave of containers', 'a map of sea lanes'],
          },
          page('Ships', []),
        ],
      }),
    )
    const off = await run(dir)
    expect(pictures.asked).toEqual([])
    expect((off.detail as unknown as Detail).pages).toEqual([])
    expect((off.detail as unknown as Detail).notes[0]).toContain(
      'image generation is not configured: 2 picture(s)',
    )

    pictures.configured = true
    pictures.failing = ['a map of sea lanes']
    const on = await run(dir)
    expect(on.summary).toContain('1 of 2 generated picture(s) made')
    // each picture is asked for in the deck's palette and look
    expect(pictures.asked[0]).toMatchObject({ aspectRatio: '16:9' })
    expect(pictures.asked[0]!.prompt).toContain('accent1 #C0392B')
    expect(pictures.asked[0]!.prompt).toContain('Quiet editorial pages')
    expect(pictures.asked[0]!.prompt).not.toContain('neon')
    const [wave, map] = (on.detail as unknown as Detail).pages[0]!.queries
    expect(wave).toMatchObject({ generated: true, query: 'an abstract wave of containers' })
    expect(wave!.suggested).toMatch(/generated[\\/]p01-[0-9a-f]{8}\.png$/)
    expect(existsSync(wave!.suggested!)).toBe(true)
    expect(map).toMatchObject({ generated: true, suggested: null, error: 'the provider refused' })
    expect((on.detail as unknown as Detail).notes[0]).toContain(
      '"a map of sea lanes" was not generated',
    )

    // a picture that was made is not made again; the one that failed is asked for once more
    pictures.failing = []
    const again = await run(dir)
    expect(pictures.asked.map((a) => a.prompt.split('\n')[0])).toEqual([
      'an abstract wave of containers',
      'a map of sea lanes',
      'a map of sea lanes',
    ])
    expect(again.summary).toContain('2 of 2 generated picture(s) made')

    // pictures are kept by their description: a reordered list asks for nothing and overwrites nothing
    const outline = JSON.parse(readFileSync(join(dir, 'outline.json'), 'utf-8'))
    outline.pages[0].image_prompts.reverse()
    writeFileSync(join(dir, 'outline.json'), JSON.stringify(outline))
    const reordered = (await run(dir)).detail as unknown as Detail
    expect(pictures.asked).toHaveLength(3)
    expect(reordered.pages[0]!.queries[1]!.suggested).toBe(wave!.suggested)

    // pictures made earlier are still the page's where generating is no longer configured
    pictures.configured = false
    const later = await run(dir)
    expect(later.summary).toContain('2 of 2 generated picture(s) made')
    expect((later.detail as unknown as Detail).pages[0]!.queries).toHaveLength(2)
    expect((later.detail as unknown as Detail).notes.join()).not.toContain('not configured')
  })

  it('makes a description written twice into two pictures, and keeps one a page cannot place', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [{ ...page('Cover', []), image_prompts: ['a wave', 'a wave'] }],
      }),
    )
    pictures.configured = true
    const twice = (await run(dir)).detail as unknown as Detail
    const [first, second] = twice.pages[0]!.queries
    expect(pictures.asked).toHaveLength(2)
    expect(first!.suggested).not.toBe(second!.suggested)
    expect(existsSync(first!.suggested!) && existsSync(second!.suggested!)).toBe(true)

    // a format a page cannot place is kept on disk, said, and not paid for again
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [{ ...page('Cover', []), image_prompts: ['a chart of tides'] }],
      }),
    )
    pictures.webp = true
    // the declared type is not trusted: a WebP called PNG is kept as the WebP it is
    pictures.mislabeled = true
    const unplaceable = await run(dir)
    const entry = (unplaceable.detail as unknown as Detail).pages[0]!.queries[0]!
    expect(entry).toMatchObject({ suggested: null, candidates: [] })
    expect(entry.error).toContain('.webp, which a page cannot place')
    expect(unplaceable.summary).toContain('0 of 1 generated picture(s) made')
    await run(dir)
    expect(pictures.asked).toHaveLength(3)

    // converted beside the original, it is the page's picture without asking again
    const converted = join(
      dir,
      'assets',
      'generated',
      readdirSync(join(dir, 'assets', 'generated')).find((f) => f.endsWith('.webp'))!,
    ).replace(/webp$/, 'png')
    writeFileSync(converted, PNG.sync.write(new PNG({ width: 160, height: 90 })))
    const placed = (await run(dir)).detail as unknown as Detail
    expect(placed.pages[0]!.queries[0]).toMatchObject({ suggested: converted })
    expect(placed.pages[0]!.queries[0]!.error).toBeUndefined()
    expect(pictures.asked).toHaveLength(3)
  })

  it('asks again for a picture that came back broken', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [{ ...page('Cover', []), image_prompts: ['a wave'] }],
      }),
    )
    pictures.configured = true
    pictures.broken = true
    const first = await run(dir)
    expect((first.detail as unknown as Detail).pages[0]!.queries[0]!.error).toContain(
      'cannot be read',
    )
    pictures.broken = false
    const second = (await run(dir)).detail as unknown as Detail
    expect(pictures.asked).toHaveLength(2)
    expect(second.pages[0]!.queries[0]!.suggested).toMatch(/\.png$/)

    // one that broke on disk since is asked for again, and the saved searches are not forgotten
    writeFileSync(second.pages[0]!.queries[0]!.suggested!, new Uint8Array([0x89, 0x50, 0x4e, 0x47]))
    const third = (await run(dir)).detail as unknown as Detail
    expect(pictures.asked).toHaveLength(3)
    expect(third.pages[0]!.queries[0]!.error).toBeUndefined()
  })

  it('keeps what every one of several calls made at once on a deck did', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [page('Cover', ['port']), page('Cranes', ['crane']), page('Ships', ['ship'])],
      }),
    )
    const urls = (names: string) => [...names].map((name) => `https://x.test/${name}`)
    searches.hits = { port: urls('ab'), crane: urls('cd'), ship: urls('ef') }
    const letter = (file: string | null) =>
      String.fromCharCode(PNG.sync.read(readFileSync(file!)).data[0]!)

    // two pages searched for the first time at once: each search keeps a folder of its own
    await Promise.all([run(dir, { page: '0' }), run(dir, { page: '1' })])
    expect(readdirSync(join(dir, 'assets')).filter((name) => /^q\d+$/.test(name))).toHaveLength(2)
    expect(searches.made.sort()).toEqual(['crane', 'port'])
    searches.made = []
    const all = ((await run(dir)).detail as unknown as Detail).pages
    expect(searches.made).toEqual(['ship'])
    expect(all.map((p) => p.queries[0]!.candidates.map((c) => letter(c.file)))).toEqual([
      ['a', 'b'],
      ['c', 'd'],
      ['e', 'f'],
    ])

    // three looks answered at once: none is lost to the one that wrote last
    await Promise.all(['0', '1', '2'].map((at) => run(dir, { page: at, pick: '2' })))
    const after = ((await run(dir)).detail as unknown as Detail).pages
    expect(after.map((p) => p.queries[0]!.picked?.map(letter))).toEqual([['b'], ['d'], ['f']])

    // a call that fails does not hold up the ones after it
    await expect(run(dir, { page: '0', pick: '5' })).rejects.toThrow('names no candidate')
    expect((await run(dir, { page: '0', pick: '1' })).summary).toContain('1 photo(s) planned')
  })

  it('refuses a pick that cannot be taken before anything is searched or generated', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({
        core_hook: 'Ports move the world',
        pages: [
          { ...page('Cover', ['port']), image_prompts: ['A paper-cut harbour at dawn'] },
          page('Ships', ['ship', 'dock']),
          page('Close', []),
        ],
      }),
    )
    pictures.configured = true
    searches.hits = { port: ['https://x.test/a', 'https://x.test/b'] }
    const untouched = () => {
      expect(searches.made).toEqual([])
      expect(pictures.asked).toEqual([])
      expect(existsSync(join(dir, 'assets', 'images.json'))).toBe(false)
    }
    await expect(run(dir, { page: '0', pick: 'the second one' })).rejects.toThrow(
      'names no candidate',
    )
    await expect(run(dir, { page: '0', pick: '9' })).rejects.toThrow('names no candidate')
    await expect(run(dir, { page: '0', query: 'harbour', pick: '1' })).rejects.toThrow(
      'plans no search for "harbour"',
    )
    await expect(run(dir, { page: '1', pick: '1' })).rejects.toThrow('plans 2 searches')
    await expect(run(dir, { page: '2', pick: '1' })).rejects.toThrow('plans no photo search')
    untouched()

    // only the search itself shows that 3 is one too many: what it brought is kept
    await expect(run(dir, { page: '0', pick: '3' })).rejects.toThrow('names no candidate')
    expect(searches.made).toEqual(['port'])
    expect(pictures.asked).toHaveLength(1)
    const kept = (await run(dir, { page: '0' })).detail as unknown as Detail
    expect(searches.made).toEqual(['port'])
    expect(pictures.asked).toHaveLength(1)
    expect(kept.pages[0]!.queries.map((q) => q.candidates.length)).toEqual([2, 1])

    // with the candidates saved, the same pick is refused before anything else
    await expect(run(dir, { page: '0', pick: '3' })).rejects.toThrow('names no candidate')
    expect(pictures.asked).toHaveLength(1)
  })

  it('waits for a slow picture where the process ends with the call, and saves it late where it stays', async () => {
    const outline = JSON.stringify({
      core_hook: 'Ports move the world',
      pages: [{ ...page('Cover', []), image_prompts: ['A paper-cut harbour at dawn'] }],
    })
    pictures.configured = true
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
    const slow = async (keepsRunning: boolean) => {
      const dir = tempDir()
      dirs.push(dir)
      writeFileSync(join(dir, 'outline.json'), outline)
      let arrive = () => {}
      pictures.held = new Promise<void>((done) => (arrive = done))
      const call = () =>
        slidesCommand.run(
          { positionals: ['images', 'outline.json'], flags: {} },
          { cwd: dir, env: {}, log: () => {}, warn: () => {}, keepsRunning },
        )
      let settled = false
      const first = call().finally(() => (settled = true))
      await vi.advanceTimersByTimeAsync(200_000)
      return { call, first, arrive, settled: () => settled }
    }

    const cli = await slow(false)
    expect(cli.settled()).toBe(false)
    cli.arrive()
    expect((await cli.first).summary).toContain('1 of 1 generated picture(s) made')

    const server = await slow(true)
    const gaveUp = (await server.first).detail as unknown as Detail
    expect(gaveUp.notes.join(' ')).toContain('is saved when it arrives')
    server.arrive()
    await vi.advanceTimersByTimeAsync(0)
    expect((await server.call()).summary).toContain('1 of 1 generated picture(s) made')
    expect(pictures.asked).toHaveLength(2)
  })

  it('writes nothing through a link that leaves the allowed roots', async () => {
    const dir = tempDir()
    const outside = tempDir()
    dirs.push(dir, outside)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({ core_hook: 'Ports move the world', pages: [page('Cover', ['port'])] }),
    )
    searches.hits = { port: ['https://x.test/a'] }
    const confined = () =>
      slidesCommand.run(
        { positionals: ['images', 'outline.json'], flags: {} },
        { cwd: dir, env: { GENOFFICE_ALLOWED_ROOTS: dir }, log: () => {}, warn: () => {} },
      )
    mkdirSync(join(dir, 'assets'))
    mkdirSync(join(outside, 'sheets'))
    symlinkSync(join(outside, 'sheets'), join(dir, 'assets', 'sheets'))
    const found = (await confined()).detail as unknown as Detail
    expect(found.notes.join(' ')).toContain('outside GENOFFICE_ALLOWED_ROOTS')
    expect(readdirSync(join(outside, 'sheets'))).toEqual([])

    rmSync(join(dir, 'assets'), { recursive: true })
    mkdirSync(join(dir, 'assets'))
    writeFileSync(join(outside, 'images.json'), '{}')
    symlinkSync(join(outside, 'images.json'), join(dir, 'assets', 'images.json'))
    searches.made = []
    await expect(confined()).rejects.toThrow('outside GENOFFICE_ALLOWED_ROOTS')
    expect(searches.made).toEqual([])
    expect(readFileSync(join(outside, 'images.json'), 'utf-8')).toBe('{}')
  })

  it('refuses a page the outline does not have', async () => {
    const dir = tempDir()
    dirs.push(dir)
    writeFileSync(
      join(dir, 'outline.json'),
      JSON.stringify({ core_hook: 'One page', pages: [page('Only', [])] }),
    )
    await expect(run(dir, { page: '4' })).rejects.toThrow('the outline has 1 pages')
  })
})
