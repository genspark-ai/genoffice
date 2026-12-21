import {
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { extname, join } from 'node:path'
import { createHash, randomUUID } from 'node:crypto'
import {
  generatedPicturePrompts,
  parseImagePick,
  parseImagePickSearch,
  type DeckOutline,
} from '@genoffice/pipelines/slides'
import { assertAllowed, type PathContext } from '../fs'
import { imageSize } from './image-size'
import { readImageSource } from './image-source'
import { renderToPngs } from './render'
import { buildDeckFromSpec } from './slide-spec'

export interface ImageHit {
  imageUrl: string
  sourceUrl?: string
  title?: string
}

/** One search result that downloaded and that a page can place */
export interface ImageCandidate {
  /** Its number on the contact sheet, from 1 */
  n: number
  file: string
  url: string
  sourceUrl?: string
  width: number
  height: number
}

export interface PageQuery {
  query: string
  /** The first candidate no earlier page was given; null when the search brought nothing usable */
  suggested: string | null
  candidates: ImageCandidate[]
  /** The picture was generated from `query`, the outline's description of it; it is the page's own */
  generated?: true
  /** The search or the generation itself failed: not the same as a search that found nothing usable */
  error?: string
  sheet?: string
  /** The candidates a look said fit the page, closest first; `suggested` is taken from them */
  picked?: string[]
  /** A look found every result wrong: `candidates` are what this search brought in their place */
  searchedAgain?: string
}

/** The answer of whoever looked at one page's candidates, in the words the app's own look answers in */
export interface ImagePick {
  page: number
  /** Which of the page's searches; may be left out when the page has one */
  query?: string
  /** "3, 1" (the candidates that fit, closest first) or "none: <plainer words to search for>" */
  reply: string
}

export class PickError extends Error {}

export interface DeckImages {
  /** Candidates by normalized query: a query is searched once for the deck */
  queries: Record<string, ImageCandidate[]>
  /** By outline index, the file suggested for each of the page's queries */
  suggested: Record<number, Record<string, string>>
  /** By outline index, the picture in the folder for each of the page's descriptions; a record, not read back */
  generated: Record<number, Record<string, GeneratedPicture>>
  /** By outline index and query, the files a look chose, closest first */
  picks: Record<number, Record<string, string[]>>
  /** By outline index and query, the search made once more after a look found every result wrong */
  again: Record<number, Record<string, { query: string; candidates: ImageCandidate[] }>>
}

/** `error`: the picture is on disk in a format a page cannot place, and is not asked for again */
type GeneratedPicture = ImageCandidate & { error?: string }

const PLACEABLE = ['png', 'jpg', 'jpeg', 'gif']

function pictureKind(b: Uint8Array): 'png' | 'jpg' | 'gif' | 'webp' | undefined {
  const starts = (text: string, at = 0) => [...text].every((c, i) => b[at + i] === c.charCodeAt(0))
  if (starts('\x89PNG')) return 'png'
  if (b[0] === 0xff && b[1] === 0xd8) return 'jpg'
  if (starts('GIF8')) return 'gif'
  if (starts('RIFF') && starts('WEBP', 8)) return 'webp'
  return undefined
}

/**
 * The picture kept under `stem`, read from the folder and not from a recorded path: one converted
 * since is the page's, and one that is broken is as good as not there.
 */
function pictureOnDisk(
  assets: string,
  stem: string,
  env: NodeJS.ProcessEnv,
): GeneratedPicture | undefined {
  const dir = join(assets, 'generated')
  let names: string[]
  try {
    names = readdirSync(dir).filter((name) => name.startsWith(`${stem}.`))
  } catch {
    return undefined
  }
  let unplaceable: string | undefined
  for (const name of names.sort()) {
    const file = join(dir, name)
    let bytes: Uint8Array
    try {
      bytes = readFileSync(assertAllowed(file, env, 'read'))
    } catch {
      continue
    }
    const size = imageSize(bytes)
    if (size) return { n: 1, file, url: '', width: size.width, height: size.height }
    const kind = pictureKind(bytes)
    if (!kind || kind === 'webp') unplaceable ??= file
  }
  if (!unplaceable) return undefined
  return {
    n: 1,
    file: unplaceable,
    url: '',
    width: 0,
    height: 0,
    error: `the provider returned ${extname(unplaceable)}, which a page cannot place: convert ${unplaceable} to PNG or JPEG beside it, or delete it to ask again`,
  }
}

/** Pictures being generated in this process, by the file they are saved as */
const makingNow = new Map<string, Promise<GeneratedPicture>>()

async function makePicture(
  assets: string,
  stem: string,
  prompt: string,
  generate: (prompt: string) => Promise<{ bytes: Uint8Array; ext: string }>,
  env: NodeJS.ProcessEnv,
): Promise<GeneratedPicture> {
  const made = await generate(prompt)
  if (!/^[a-z0-9]{2,5}$/.test(made.ext)) throw new Error('the provider returned no picture')
  // the bytes say what the picture is; the type the provider declared can be missing or wrong
  const kind = pictureKind(made.bytes)
  // a broken picture in a format pages take is not kept: the next run asks again
  if (kind && kind !== 'webp' && !imageSize(made.bytes))
    throw new Error('the provider returned a picture that cannot be read')
  const ext = kind ?? (PLACEABLE.includes(made.ext) ? 'bin' : made.ext)
  const dir = join(assets, 'generated')
  mkdirSync(dir, { recursive: true })
  writeFileSync(assertAllowed(join(dir, `${stem}.${ext}`), env, 'write'), made.bytes)
  const kept = pictureOnDisk(assets, stem, env)
  if (!kept) throw new Error('the picture could not be saved')
  return kept
}

const DOWNLOADS_AT_ONCE = 6
/** As in the app: the one search made again brings more results than the first */
const SEARCH_AGAIN_MAX = 8
const PICTURES_MADE_AT_ONCE = 3
const PICTURE_WAIT_MS = 180_000
const SHEET_COLS = 3
const MAX_ON_SHEET = 6

const isUrl = (s: string) => /^https?:\/\//i.test(s)
export const normQuery = (s: string) => s.trim().toLowerCase().replace(/\s+/g, ' ')

function stateFile(assets: string): string {
  return join(assets, 'images.json')
}

function pickedSearch(outline: DeckOutline, pick: ImagePick): string {
  const keys = [
    ...new Set(
      (outline.pages[pick.page]?.image_queries ?? [])
        .filter((q) => q.trim() && !isUrl(q))
        .map(normQuery),
    ),
  ]
  const key =
    pick.query === undefined
      ? keys.length === 1
        ? keys[0]
        : undefined
      : keys.find((k) => k === normQuery(pick.query!))
  if (key) return key
  throw new PickError(
    keys.length === 0
      ? `page ${pick.page} plans no photo search`
      : pick.query === undefined
        ? `page ${pick.page} plans ${keys.length} searches: name the one the pick answers`
        : `page ${pick.page} plans no search for "${pick.query}"`,
  )
}

function namesNoCandidate(reply: string): PickError {
  return new PickError(
    `the pick "${reply}" names no candidate: the numbers that fit, closest first ("3, 1"), or "none: <plainer words to search for>"`,
  )
}

const turns = new Map<string, Promise<void>>()

/** Calls on one assets folder in this process run one after another: each reads and rewrites the folder's whole state. */
export function oneAtATime<T>(assets: string, run: () => Promise<T>): Promise<T> {
  const turn = (turns.get(assets) ?? Promise.resolve()).then(run)
  const done = turn.then(
    () => {},
    () => {},
  )
  turns.set(assets, done)
  void done.then(() => {
    if (turns.get(assets) === done) turns.delete(assets)
  })
  return turn
}

export function readDeckImages(assets: string, env: NodeJS.ProcessEnv): DeckImages {
  const file = assertAllowed(stateFile(assets), env, 'read')
  try {
    const raw = JSON.parse(readFileSync(file, 'utf-8')) as Partial<DeckImages>
    // a picture removed from the folder is no candidate, and a search left with none is made again
    const queries = Object.entries(raw.queries ?? {}).flatMap(([key, list]) => {
      const there = list.filter((c) => existsSync(c.file))
      return there.length ? [[key, there] as const] : []
    })
    return {
      queries: Object.fromEntries(queries),
      suggested: raw.suggested ?? {},
      generated: {},
      picks: raw.picks ?? {},
      again: raw.again ?? {},
    }
  } catch {
    return { queries: {}, suggested: {}, generated: {}, picks: {}, again: {} }
  }
}

async function eachLimited<T>(items: T[], limit: number, run: (item: T) => Promise<void>) {
  let next = 0
  const worker = async () => {
    while (next < items.length) await run(items[next++]!)
  }
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, worker))
}

/**
 * The photos of a deck's outline, found the way the app finds them before it
 * designs a page: each query is searched once for the deck, a result that does
 * not download or cannot be placed is not a candidate, and a page is suggested
 * the first candidate no earlier page was given. Which candidate shows what
 * the page is about is for whoever looks at the contact sheets.
 */
export async function resolveDeckImages(
  outline: DeckOutline,
  assets: string,
  ctx: PathContext,
  opts: {
    search: (query: string, max: number) => Promise<ImageHit[]>
    max: number
    /** Only this outline page's queries are searched and returned */
    only?: number
    /** Makes one picture from a description; absent where image generation is not configured */
    generate?: (prompt: string) => Promise<{ bytes: Uint8Array; ext: string }>
    /** What a look at one page's candidates answered */
    pick?: ImagePick
    /** The process outlives the call: a picture not ready in time is saved when it arrives */
    keepsRunning?: boolean
  },
): Promise<{
  pages: { page: number; title: string; queries: PageQuery[] }[]
  searched: number
  /** Pictures the outline plans to generate on the pages asked for, and how many exist now */
  planned: number
  made: number
}> {
  // refused before a search or a picture is paid for
  const pickKey = opts.pick ? pickedSearch(outline, opts.pick) : undefined
  if (opts.pick && !parseImagePick(opts.pick.reply, MAX_ON_SHEET))
    throw namesNoCandidate(opts.pick.reply)
  const state = readDeckImages(assets, ctx.env)
  const prompts = outline.pages.flatMap((p, page) =>
    opts.only === undefined || opts.only === page
      ? generatedPicturePrompts(p).map((prompt, slot, all) => {
          // a description is kept by its words and not its slot, so pictures survive a reordered
          // list; one written twice on a page is two pictures
          const nth = all.slice(0, slot).filter((other) => other === prompt).length
          const hash = createHash('sha1').update(prompt).digest('hex').slice(0, 8)
          return {
            page,
            prompt,
            key: JSON.stringify([prompt, nth]),
            stem: `p${String(page + 1).padStart(2, '0')}-${hash}${nth ? `-${nth + 1}` : ''}`,
          }
        })
      : [],
  )
  // what is in the folder is what was made, also a picture that arrived after an earlier call gave up
  for (const { page, key, stem } of prompts) {
    const picture = pictureOnDisk(assets, stem, ctx.env)
    if (picture) (state.generated[page] ??= {})[key] = picture
  }
  const wanted = outline.pages.flatMap((p, page) =>
    opts.only === undefined || opts.only === page
      ? p.image_queries.filter((q) => q.trim() && !isUrl(q)).map((query) => ({ page, query }))
      : [],
  )
  // searched in the words the outline wrote, the first time a query appears
  const written = new Map<string, string>()
  for (const w of wanted)
    if (!written.has(normQuery(w.query))) written.set(normQuery(w.query), w.query.trim())
  const toSearch = [...written.keys()].filter((key) => !state.queries[key])
  const numbered = (list: ImageCandidate[]) => list.map((c, n) => ({ ...c, n: n + 1 }))
  // what a page is shown: the results of its search, or of the one made again for it, as many
  // as a sheet draws and numbered as it draws them
  const againFor = (page: number, key: string) => {
    const again = state.again[page]?.[key]
    const there = again?.candidates.filter((c) => existsSync(c.file)) ?? []
    return there.length ? { query: again!.query, candidates: there } : undefined
  }
  const shownTo = (page: number, key: string): ImageCandidate[] =>
    numbered((againFor(page, key)?.candidates ?? state.queries[key] ?? []).slice(0, MAX_ON_SHEET))
  const unfit = (): PickError | undefined => {
    const shown = shownTo(opts.pick!.page, pickKey!)
    if (shown.length === 0) return new PickError(`"${pickKey}" has no candidates to pick from`)
    return parseImagePick(opts.pick!.reply, shown.length)
      ? undefined
      : namesNoCandidate(opts.pick!.reply)
  }
  if (pickKey && (!toSearch.includes(pickKey) || againFor(opts.pick!.page, pickKey))) {
    const refused = unfit()
    if (refused) throw refused
  }
  mkdirSync(assets, { recursive: true })
  // a folder of its own for every search made, also one made again after others were saved
  const foldersUsed = Math.max(
    0,
    ...readdirSync(assets).map((name) => Number(/^q(\d+)$/.exec(name)?.[1] ?? 0)),
  )
  const failed = new Map<string, string>()
  // the pictures are made while the searches run, a few at a time
  const notMade = new Map<string, string>()
  const generate = opts.generate
  const making = generate
    ? eachLimited(
        prompts.filter((p) => !state.generated[p.page]?.[p.key]),
        PICTURES_MADE_AT_ONCE,
        async ({ page, prompt, key, stem }) => {
          const target = join(assets, 'generated', stem)
          // the provider call cannot be cancelled: one still running from an earlier call in
          // this process is joined, not started a second time
          let picture = makingNow.get(target)
          if (!picture) {
            picture = makePicture(assets, stem, prompt, generate, ctx.env).finally(() =>
              makingNow.delete(target),
            )
            makingNow.set(target, picture)
          }
          let giveUp: ReturnType<typeof setTimeout> | undefined
          // a process that exits with the call cannot save a late picture: it waits for it
          const late = opts.keepsRunning
            ? new Promise<null>((done) => {
                giveUp = setTimeout(() => done(null), PICTURE_WAIT_MS)
              })
            : undefined
          try {
            const made = await (late ? Promise.race([picture, late]) : picture)
            if (made) (state.generated[page] ??= {})[key] = made
            else {
              notMade.set(
                `${page}:${key}`,
                `not ready after ${PICTURE_WAIT_MS / 1000} s; it is still being made and is saved when it arrives`,
              )
              void picture.catch(() => {})
            }
          } catch (err) {
            notMade.set(`${page}:${key}`, err instanceof Error ? err.message : String(err))
          } finally {
            clearTimeout(giveUp)
          }
        },
      )
    : Promise.resolve()
  let folder = foldersUsed
  const searchInto = async (query: string, max: number, key?: string) => {
    const dir = join(assets, `q${String(++folder).padStart(2, '0')}`)
    const hits = (
      await opts.search(query, max).catch((err: unknown) => {
        if (key) failed.set(key, err instanceof Error ? err.message : String(err))
        return []
      })
    ).filter((h) => isUrl(h.imageUrl))
    const kept: (ImageCandidate | null)[] = hits.map(() => null)
    await eachLimited(
      hits.map((hit, at) => ({ hit, at })),
      DOWNLOADS_AT_ONCE,
      async ({ hit, at }) => {
        const source = await readImageSource(hit.imageUrl, ctx).catch(() => null)
        const size = source ? imageSize(source.bytes) : null
        if (!source || !size || !/^[a-z0-9]{2,5}$/.test(source.ext)) return
        mkdirSync(dir, { recursive: true })
        const file = join(dir, `${String(at + 1).padStart(2, '0')}.${source.ext}`)
        writeFileSync(assertAllowed(file, ctx.env, 'write'), source.bytes)
        kept[at] = {
          n: 0,
          file,
          url: hit.imageUrl,
          ...(hit.sourceUrl ? { sourceUrl: hit.sourceUrl } : {}),
          width: size.width,
          height: size.height,
        }
      },
    )
    return kept.filter((c): c is ImageCandidate => c !== null)
  }
  await Promise.all(
    toSearch.map(async (key) => {
      const candidates = numbered(await searchInto(written.get(key)!, opts.max, key))
      if (candidates.length) state.queries[key] = candidates
    }),
  )
  let searchedAgain = 0
  // a pick only the search just made can refuse is refused once what was gathered is saved
  const refused = pickKey ? unfit() : undefined
  if (opts.pick && pickKey && !refused) {
    const { page, reply } = opts.pick
    const key = pickKey
    const shown = shownTo(page, key)
    const fit = parseImagePick(reply, shown.length)!
    const picks = (state.picks[page] ??= {})
    if (fit.length) picks[key] = fit.map((i) => shown[i]!.file)
    else {
      const words = parseImagePickSearch(reply)
      // the search a look asks for is made once; after it, and without words, the first result stands
      const searchAgain = !!words && !state.again[page]?.[key]
      if (searchAgain) searchedAgain = 1
      const fresh = searchAgain
        ? (await searchInto(words!, SEARCH_AGAIN_MAX, key))
            .filter((c) => !shown.some((s) => s.url === c.url))
            .slice(0, MAX_ON_SHEET)
        : []
      // a search that failed was not made: it is reported, and may be asked for again
      if (!failed.has(key)) {
        if (searchAgain) (state.again[page] ??= {})[key] = { query: words!, candidates: fresh }
        if (fresh.length) delete picks[key]
        else picks[key] = [shown[0]!.file]
      }
    }
  }

  await making

  // Suggestions are made in page order over every page that has candidates, so
  // a page asked for alone still keeps clear of what the others were given
  const used = new Set<string>()
  const suggested: DeckImages['suggested'] = {}
  outline.pages.forEach((p, page) => {
    for (const query of p.image_queries) {
      const shown = isUrl(query) ? [] : shownTo(page, normQuery(query))
      // a look narrows the candidates to the ones that fit, in its order
      const fit = state.picks[page]?.[normQuery(query)]?.flatMap(
        (file) => shown.find((c) => c.file === file) ?? [],
      )
      const candidates = fit?.length ? fit : shown
      if (!candidates.length) continue
      const before = fit?.length ? undefined : state.suggested[page]?.[normQuery(query)]
      const pick =
        candidates.find((c) => c.file === before && !used.has(c.url)) ??
        candidates.find((c) => !used.has(c.url)) ??
        candidates[0]!
      used.add(pick.url)
      ;(suggested[page] ??= {})[normQuery(query)] = pick.file
    }
  })
  state.suggested = suggested
  writeFileSync(assertAllowed(stateFile(assets), ctx.env, 'write'), JSON.stringify(state, null, 2))
  if (refused) throw refused

  const pages = new Map<number, PageQuery[]>()
  for (const { page, query } of wanted) {
    const key = normQuery(query)
    const list = pages.get(page) ?? []
    if (list.some((q) => normQuery(q.query) === key)) continue
    const shown = shownTo(page, key)
    const fit = state.picks[page]?.[key]?.filter((file) => shown.some((c) => c.file === file))
    const again = againFor(page, key)?.query
    list.push({
      query,
      suggested: suggested[page]?.[key] ?? null,
      candidates: shown,
      ...(fit?.length ? { picked: fit } : {}),
      ...(again ? { searchedAgain: again } : {}),
      ...(failed.has(key) ? { error: failed.get(key)! } : {}),
    })
    pages.set(page, list)
  }
  // a picture made earlier is the page's also where generating is no longer configured
  for (const { page, prompt, key } of prompts) {
    const picture = state.generated[page]?.[key]
    if (!picture && !generate) continue
    const placed = picture && !picture.error ? picture : undefined
    const error = picture?.error ?? notMade.get(`${page}:${key}`)
    const list = pages.get(page) ?? []
    list.push({
      query: prompt,
      generated: true,
      suggested: placed?.file ?? null,
      candidates: placed ? [placed] : [],
      ...(error ? { error } : {}),
    })
    pages.set(page, list)
  }
  return {
    pages: [...pages]
      .sort(([a], [b]) => a - b)
      .map(([page, queries]) => ({ page, title: outline.pages[page]!.title, queries })),
    searched: toSearch.length + searchedAgain,
    planned: prompts.length,
    made: prompts.filter((p) => {
      const picture = state.generated[p.page]?.[p.key]
      return picture && !picture.error
    }).length,
  }
}

export function sheetHeading(page: number, title: string, q: PageQuery): string {
  const words = q.query.length > 110 ? `${q.query.slice(0, 110)}…` : q.query
  const again = q.searchedAgain ? `, searched again as "${q.searchedAgain}"` : ''
  // the sheet of page 0 is p01-q1.png, as its page file is 01.json: the number a pick is given stands on it
  return `page ${page}, ${title}: ${q.generated ? 'generated from ' : ''}"${words}"${again}`
}

/** One slide per query: its candidates side by side at their own aspect, each under its number. */
function sheetSpec(queries: { page: number; title: string; q: PageQuery }[]): string {
  const pages = queries.map(({ page, title, q }) => {
    // a picture alone (a generated one) is shown as large as the sheet allows
    const alone = q.candidates.length === 1
    const cellW = alone ? 1232 : 400
    const cellH = alone ? 580 : 270
    return {
      elements: [
        {
          type: 'text',
          x: 24,
          y: 12,
          w: 1232,
          h: 36,
          paragraphs: [
            { runs: [{ text: sheetHeading(page, title, q), sizePt: 16, color: '#222222' }] },
          ],
        },
        ...q.candidates.slice(0, MAX_ON_SHEET).flatMap((c, i) => {
          const x = 24 + (i % SHEET_COLS) * (cellW + 16)
          const y = 60 + Math.floor(i / SHEET_COLS) * (cellH + 56)
          const scale = Math.min(cellW / c.width, cellH / c.height)
          const w = Math.max(1, Math.round(c.width * scale))
          const h = Math.max(1, Math.round(c.height * scale))
          return [
            { type: 'image', url: c.file, x: x + Math.round((cellW - w) / 2), y, w, h },
            {
              type: 'text',
              x,
              y: y + cellH + 4,
              w: cellW,
              h: 32,
              paragraphs: [
                {
                  align: 'center',
                  runs: [
                    {
                      text: `${c.n}  (${c.width}x${c.height})`,
                      sizePt: 16,
                      bold: true,
                      color: '#222222',
                    },
                  ],
                },
              ],
            },
          ]
        }),
      ],
    }
  })
  return JSON.stringify({ pages })
}

/**
 * Writes one contact sheet per query with candidates (`p03-q1.png`) through
 * the same build and render a deck goes through, and names it on the query.
 * Needs the GenOffice app; without it the candidates are still on disk.
 */
export async function writeContactSheets(
  pages: { page: number; title: string; queries: PageQuery[] }[],
  assets: string,
  ctx: PathContext,
  log: (message: string) => void,
): Promise<void> {
  const shown = pages.flatMap((p) =>
    p.queries.flatMap((q, i) =>
      q.candidates.length
        ? [
            {
              page: p.page,
              title: p.title,
              q,
              name: `p${String(p.page + 1).padStart(2, '0')}-q${i + 1}.png`,
            },
          ]
        : [],
    ),
  )
  if (shown.length === 0) return
  const dir = join(assets, 'sheets')
  // beside the sheets: the same volume and the same allowed root as the deck
  const work = join(dir, `.work-${randomUUID()}`)
  mkdirSync(assertAllowed(work, ctx.env, 'write'), { recursive: true })
  try {
    const built = await buildDeckFromSpec(sheetSpec(shown), 'contact sheets', ctx)
    const pptx = join(work, 'sheets.pptx')
    writeFileSync(pptx, built.bytes)
    const files = await renderToPngs(pptx, ctx, { outDir: work, scale: 1, log })
    for (const f of files) {
      const entry = shown[f.page]
      if (!entry || !existsSync(f.path)) continue
      const out = join(dir, entry.name)
      renameSync(f.path, assertAllowed(out, ctx.env, 'write'))
      entry.q.sheet = out
    }
  } finally {
    rmSync(work, { recursive: true, force: true })
  }
}
