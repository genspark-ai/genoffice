/**
 * Performance budgets: large documents must open, and the editors must start,
 * within fixed times, and the page must never freeze for longer than a set
 * limit. Two quadratic slowdowns (a 600-page PDF took 5½ minutes to open) went
 * unnoticed because no test timed anything; these do.
 *
 * Each scenario measures, from the page's navigation start:
 * - readyMs: the document's last line is in the editor (or the editor is up)
 * - quietMs: the page has done all its work: no long task (a freeze over
 *   50 ms) for QUIET_MS after the last one
 * - maxFreezeMs: the longest single long task, how long the page stopped
 *   answering the user at worst
 *
 * Budgets hold with room for a slower CI runner (about 2.5x the time on a
 * developer machine); PERF_BUDGET_SCALE scales them all. A change that makes
 * a scenario faster tightens its budget in the same commit, so the gain stays.
 * The suite runs serially: parallel launches would time each other. Results go to
 * e2e/artifacts/perf-results.json either way. Needs `npm run build`.
 */
import { expect, test, type Browser, type Page } from '@playwright/test'
import { mkdirSync, mkdtempSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ARTIFACTS_DIR, closeAndSaveVideo, launchShell, type LaunchedApp } from './helpers'
import {
  END_MARKER,
  formulaXlsx,
  longDocx,
  longPptx,
  longTextPdf,
  photoPdf,
  type Jpeg,
} from './perf-fixtures'

const SCALE = Number(process.env.PERF_BUDGET_SCALE ?? 1)
/**
 * no long task for this long after the last one: the page has settled (Docs
 * spaces its background pagination passes up to 15 s apart on long documents)
 */
const QUIET_MS = 16_000
const RESULTS = join(ARTIFACTS_DIR, 'perf-results.json')

interface Budget {
  readyMs: number
  quietMs: number
  maxFreezeMs: number
}

interface Measured {
  readyMs: number
  quietMs: number
  maxFreezeMs: number
  longTasks: number
}

/** records every long task from the first script on (Chromium's longtask entries) */
const PROBE = `(() => {
  const perf = (window.__perf = { longTasks: [] })
  try {
    new PerformanceObserver((list) => {
      for (const e of list.getEntries()) perf.longTasks.push([e.startTime, e.duration])
    }).observe({ type: 'longtask', buffered: true })
  } catch {}
})()`

type ReadyCheck = () => boolean

/** the document's last line is in the Docs editor */
const docsEndInEditor = new Function(
  `const pm = document.querySelector('.ProseMirror')
   if (!pm) return false
   const tail = Array.from(pm.children).slice(-8)
   return tail.some((el) => (el.textContent || '').includes(${JSON.stringify(END_MARKER)}))`,
) as ReadyCheck

const selectorReady = (selector: string) =>
  new Function(`return !!document.querySelector(${JSON.stringify(selector)})`) as ReadyCheck

/** waits for `ready`, then for the page to settle; times are from navigation start */
async function measure(page: Page, ready: ReadyCheck, timeoutMs: number): Promise<Measured> {
  const deadline = Date.now() + timeoutMs
  let readyMs: number | null = null
  for (;;) {
    const s = await page.evaluate(
      ([check]) => {
        const perf = (window as unknown as { __perf?: { longTasks: [number, number][] } }).__perf
        const tasks = perf?.longTasks ?? []
        let lastEnd = 0
        let maxFreeze = 0
        for (const [start, duration] of tasks) {
          lastEnd = Math.max(lastEnd, start + duration)
          maxFreeze = Math.max(maxFreeze, duration)
        }
        return {
          now: performance.now(),
          ready: (() => {
            // a check that throws (the document not in yet) is not ready
            try {
              return (new Function(`return (${check})()`) as () => boolean)()
            } catch {
              return false
            }
          })(),
          lastEnd,
          maxFreeze,
          count: tasks.length,
        }
      },
      [ready.toString()],
    )
    if (s.ready && readyMs === null) readyMs = s.now
    if (readyMs !== null && s.now - s.lastEnd >= QUIET_MS) {
      return {
        readyMs: Math.round(readyMs),
        quietMs: Math.round(Math.max(readyMs, s.lastEnd)),
        maxFreezeMs: Math.round(s.maxFreeze),
        longTasks: s.count,
      }
    }
    if (Date.now() > deadline) {
      throw new Error(
        readyMs === null
          ? `not ready after ${timeoutMs} ms`
          : `still busy ${timeoutMs} ms in (ready at ${Math.round(readyMs)} ms)`,
      )
    }
    await page.waitForTimeout(250)
  }
}

function record(name: string, measured: Measured & { extra?: Record<string, number> }): void {
  mkdirSync(ARTIFACTS_DIR, { recursive: true })
  let all: Record<string, unknown> = {}
  try {
    all = JSON.parse(readFileSync(RESULTS, 'utf8')) as Record<string, unknown>
  } catch {
    /* first result of the run */
  }
  all[name] = measured
  writeFileSync(RESULTS, JSON.stringify(all, null, 2) + '\n')
  console.log(`perf ${name}: ${JSON.stringify(measured)}`)
}

function expectWithin(measured: Measured, budget: Budget): void {
  expect.soft(measured.readyMs, 'readyMs').toBeLessThanOrEqual(budget.readyMs * SCALE)
  expect.soft(measured.quietMs, 'quietMs').toBeLessThanOrEqual(budget.quietMs * SCALE)
  expect.soft(measured.maxFreezeMs, 'maxFreezeMs').toBeLessThanOrEqual(budget.maxFreezeMs * SCALE)
}

function fixtureFile(name: string, bytes: Buffer): string {
  const path = join(mkdtempSync(join(tmpdir(), 'genoffice-perf-')), name)
  writeFileSync(path, bytes)
  return path
}

/** noisy photos as real JPEGs, encoded by the browser's own encoder */
async function makePhotos(
  browser: Browser,
  count: number,
  size: { width: number; height: number } = { width: 1600, height: 1100 },
): Promise<Jpeg[]> {
  const page = await browser.newPage()
  try {
    const encoded = await page.evaluate(
      async ([n, size]) => {
        const out: { b64: string; width: number; height: number }[] = []
        let seed = 1
        const random = () => {
          seed = (seed * 1664525 + 1013904223) >>> 0
          return seed / 2 ** 32
        }
        for (let i = 0; i < n; i++) {
          const { width, height } = size
          const canvas = document.createElement('canvas')
          canvas.width = width
          canvas.height = height
          const ctx = canvas.getContext('2d')!
          // blotches over grain: compresses like a photo, not like a flat fill
          for (let k = 0; k < 400; k++) {
            ctx.fillStyle = `rgb(${random() * 255},${random() * 255},${random() * 255})`
            ctx.beginPath()
            ctx.arc(random() * width, random() * height, 20 + random() * 160, 0, Math.PI * 2)
            ctx.fill()
          }
          const img = ctx.getImageData(0, 0, width, height)
          for (let p = 0; p < img.data.length; p += 4) {
            const g = (random() - 0.5) * 60
            img.data[p] += g
            img.data[p + 1] += g
            img.data[p + 2] += g
          }
          ctx.putImageData(img, 0, 0)
          const url = canvas.toDataURL('image/jpeg', 0.9)
          out.push({ b64: url.slice(url.indexOf(',') + 1), width, height })
        }
        return out
      },
      [count, size] as const,
    )
    return encoded.map((e) => ({
      bytes: new Uint8Array(Buffer.from(e.b64, 'base64')),
      width: e.width,
      height: e.height,
    }))
  } finally {
    await page.close()
  }
}

/**
 * Types on the document's first line at a steady pace and measures how long
 * the page froze while typing and until it settled: each pause asks for a
 * pagination pass, which on a long document must not cost the whole document.
 */
async function measureTyping(page: Page, text: string): Promise<Measured> {
  const from = await page.evaluate(
    () => (window as unknown as { __perf: { longTasks: unknown[] } }).__perf.longTasks.length,
  )
  const start = await page.evaluate(() => performance.now())
  await page.locator('.ProseMirror p').first().click()
  await page.keyboard.press('Control+Home')
  for (const ch of text) {
    await page.keyboard.type(ch)
    await page.waitForTimeout(120)
  }
  const done = await measure(page, () => true, 120_000)
  const maxFreezeMs = await page.evaluate(
    (from) =>
      (window as unknown as { __perf: { longTasks: [number, number][] } }).__perf.longTasks
        .slice(from)
        .reduce((max, [, duration]) => Math.max(max, duration), 0),
    from,
  )
  return {
    readyMs: Math.round(done.readyMs - start),
    quietMs: Math.round(done.quietMs - start),
    maxFreezeMs: Math.round(maxFreezeMs),
    longTasks: done.longTasks,
  }
}

/**
 * Saves with Ctrl+S and times it until the file on disk changes: saveMs from
 * the key press, and the longest freeze in between (the page stops answering
 * while a save serializes on the main thread).
 */
async function measureSave(
  page: Page,
  file: string,
  timeoutMs: number,
): Promise<{ saveMs: number; maxFreezeMs: number; bytes: number }> {
  const before = statSync(file).mtimeMs
  const from = await page.evaluate(
    () => (window as unknown as { __perf: { longTasks: unknown[] } }).__perf.longTasks.length,
  )
  const start = Date.now()
  await page.keyboard.press('ControlOrMeta+s')
  for (;;) {
    const stat = statSync(file)
    // the host writes the whole file at once: a changed time is a finished save
    if (stat.mtimeMs !== before && stat.size > 0) {
      const saveMs = Date.now() - start
      // let a long task that ended with the write be reported
      await page.waitForTimeout(500)
      const maxFreezeMs = await page.evaluate(
        (from) =>
          (window as unknown as { __perf: { longTasks: [number, number][] } }).__perf.longTasks
            .slice(from)
            .reduce((max, [, duration]) => Math.max(max, duration), 0),
        from,
      )
      return { saveMs, maxFreezeMs: Math.round(maxFreezeMs), bytes: stat.size }
    }
    if (Date.now() - start > timeoutMs) throw new Error(`not saved after ${timeoutMs} ms`)
    await page.waitForTimeout(100)
  }
}

function recordSave(
  name: string,
  saved: { saveMs: number; maxFreezeMs: number; bytes: number },
): void {
  record(name, {
    readyMs: saved.saveMs,
    quietMs: saved.saveMs,
    maxFreezeMs: saved.maxFreezeMs,
    longTasks: 0,
    extra: { bytes: saved.bytes },
  })
}

async function openAndMeasure(
  file: string,
  ready: ReadyCheck,
  timeoutMs: number,
): Promise<{ launched: LaunchedApp; measured: Measured }> {
  const launched = await launchShell({ openFile: file, initScript: PROBE })
  const measured = await measure(launched.page, ready, timeoutMs)
  return { launched, measured }
}

test.describe.configure({ mode: 'serial' })

test('a 600-page text PDF opens in Word', async () => {
  test.setTimeout(600_000)
  const file = fixtureFile('long-text.pdf', longTextPdf(600))
  const { launched, measured } = await openAndMeasure(file, docsEndInEditor, 540_000)
  try {
    record('pdf-600-pages', measured)
    // measured 21 s / 42 s / 2.1 s (was 60 s / 111 s / 10 s before the streaming,
    // extraction and parallel-conversion work)
    expectWithin(measured, { readyMs: 45_000, quietMs: 90_000, maxFreezeMs: 4_000 })
    const typing = await measureTyping(launched.page, 'typed on page one ')
    record('pdf-600-pages-typing', typing)
    expect.soft(typing.maxFreezeMs, 'typing maxFreezeMs').toBeLessThanOrEqual(1_500 * SCALE)
  } finally {
    await closeAndSaveVideo(launched)
  }
})

test('a 15 MB PDF of photos opens in Word', async ({ browser }) => {
  test.setTimeout(300_000)
  const photos = await makePhotos(browser, 12)
  const pdf = photoPdf(photos, 6)
  const file = fixtureFile('photos.pdf', pdf)
  const { launched, measured } = await openAndMeasure(file, docsEndInEditor, 240_000)
  try {
    record('pdf-photos', { ...measured, extra: { pdfMB: Math.round(pdf.length / 1e5) / 10 } })
    // measured 4.9 s / 4.9 s / 0.8 s
    expectWithin(measured, { readyMs: 12_000, quietMs: 15_000, maxFreezeMs: 2_000 })
  } finally {
    await closeAndSaveVideo(launched)
  }
})

test('a 600-page Word document opens', async () => {
  test.setTimeout(600_000)
  const file = fixtureFile('long.docx', await longDocx(4200))
  const { launched, measured } = await openAndMeasure(file, docsEndInEditor, 540_000)
  try {
    record('docx-600-pages', measured)
    // measured 4.1 s / 5.8 s / 0.5 s
    expectWithin(measured, { readyMs: 10_000, quietMs: 15_000, maxFreezeMs: 1_500 })
    const typing = await measureTyping(launched.page, 'typed on page one ')
    record('docx-600-pages-typing', typing)
    expect.soft(typing.maxFreezeMs, 'typing maxFreezeMs').toBeLessThanOrEqual(1_000 * SCALE)
    const saved = await measureSave(launched.page, file, 120_000)
    recordSave('docx-600-pages-save', saved)
    // measured 0.6 s, longest freeze 0.12 s
    expect.soft(saved.saveMs, 'save saveMs').toBeLessThanOrEqual(3_000 * SCALE)
    expect.soft(saved.maxFreezeMs, 'save maxFreezeMs').toBeLessThanOrEqual(1_000 * SCALE)
  } finally {
    await closeAndSaveVideo(launched)
  }
})

test('a 150-slide photo deck opens and saves in PowerPoint', async ({ browser }) => {
  test.setTimeout(600_000)
  const slides = 150
  const base = readFileSync(
    join(__dirname, '../packages/pptx-engine/tests/fixtures/01_standard_business.pptx'),
  )
  // about 45 MB: the e2e host hands the page a document in one protocol
  // message, which gives out somewhere past 100 MB
  const photos = await makePhotos(browser, 30, { width: 960, height: 660 })
  const file = fixtureFile('photos.pptx', await longPptx(base, slides, photos))
  // every slide is listed, the first one drawn
  const ready = new Function(
    `return document.querySelectorAll('.thumb-num').length === ${slides} &&
       !!document.querySelector('.konvajs-content canvas')`,
  ) as ReadyCheck
  const { launched, measured } = await openAndMeasure(file, ready, 300_000)
  try {
    record('pptx-150-photos', { ...measured, extra: { bytes: statSync(file).size } })
    // measured 2.8 s / 3.1 s / 1.2 s
    expectWithin(measured, { readyMs: 10_000, quietMs: 15_000, maxFreezeMs: 3_000 })
    // an edit to save: a new slide after the first
    await launched.page.locator('.thumb').first().click()
    await launched.page.keyboard.press('ControlOrMeta+m')
    await launched.page.waitForFunction(
      (n) => document.querySelectorAll('.thumb-num').length === n,
      slides + 1,
      { timeout: 30_000 },
    )
    const saved = await measureSave(launched.page, file, 180_000)
    recordSave('pptx-150-photos-save', saved)
    // measured 2.6 s, longest freeze 0.15 s
    expect.soft(saved.saveMs, 'save saveMs').toBeLessThanOrEqual(10_000 * SCALE)
    expect.soft(saved.maxFreezeMs, 'save maxFreezeMs').toBeLessThanOrEqual(1_500 * SCALE)
  } finally {
    await closeAndSaveVideo(launched)
  }
})

/** the last running average of formulaXlsx(rows), with A1 set to `a1` */
const lastAverage = (rows: number, a1 = 1) => ((rows * (rows + 1)) / 2 + 5 * rows + (a1 - 1)) / rows

/** a check that the workbook's last G holds `value` (the Univer facade the debug hooks expose) */
const lastGIs = (rows: number, value: number) =>
  new Function(
    `const api = window.__genofficeDebug && window.__genofficeDebug.univerAPI
     const sheet = api && api.getActiveWorkbook() && api.getActiveWorkbook().getActiveSheet()
     const cell = sheet && sheet.getRange('G${rows}').getCellData()
     // a computed value can arrive as its displayed text ("3505.501")
     return !!cell && Math.abs(Number(cell.v) - ${value}) < 1e-3`,
  ) as ReadyCheck

// Plain arithmetic (=E2+1) recalculates on open: Sheets recomputes those
// formulas rather than trust their cached values. Function formulas keep their
// cached values, as in Excel, so that workbook's engine has nothing to do
// until the edit.
for (const variant of [
  // measured 4.7 s and 3.1 s (SUM folds its range without building it)
  { name: 'formulas', title: 'formulas', functions: false, editMs: 20_000 },
  { name: 'functions', title: 'function formulas', functions: true, editMs: 10_000 },
]) {
  test(`a workbook of 42,000 ${variant.title} opens and recalculates in Excel`, async () => {
    test.setTimeout(300_000)
    // 49,000 stored cells: just under the size Excel loads whole and calculates
    // in the page (FORMULA_MODE_MAX_CELLS); bigger books stream their cells
    const rows = 7_000
    const file = fixtureFile(
      `${variant.name}.xlsx`,
      await formulaXlsx(rows, { functions: variant.functions }),
    )
    const launched = await launchShell({
      openFile: file,
      initScript: PROBE,
      env: { GENOFFICE_DEBUG_HOOKS: '1' },
    })
    try {
      const { page } = launched
      // open: the workbook's values are in
      const opened = await measure(page, lastGIs(rows, lastAverage(rows)), 240_000)
      record(`xlsx-${variant.name}-open`, opened)
      // formulas calculate in a worker: the page settles while they run
      expectWithin(opened, { readyMs: 15_000, quietMs: 20_000, maxFreezeMs: 2_000 })

      // an edit at the top recalculates every running average (the last one moves by 1)
      const { from, at } = await page.evaluate(() => {
        const w = window as unknown as {
          __perf: { longTasks: unknown[] }
          __genofficeDebug: {
            univerAPI: {
              getActiveWorkbook(): {
                getActiveSheet(): { getRange(a1: string): { setValue(v: number): void } }
              }
            }
          }
        }
        const from = w.__perf.longTasks.length
        const at = performance.now()
        w.__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
          .getRange('A1')
          .setValue(7001)
        return { from, at }
      })
      const edited = await measure(page, lastGIs(rows, lastAverage(rows, 7001)), 120_000)
      const maxFreezeMs = await page.evaluate(
        (from) =>
          (window as unknown as { __perf: { longTasks: [number, number][] } }).__perf.longTasks
            .slice(from)
            .reduce((max, [, duration]) => Math.max(max, duration), 0),
        from,
      )
      const recalc = {
        readyMs: Math.round(edited.readyMs - at),
        quietMs: Math.round(edited.quietMs - at),
        maxFreezeMs: Math.round(maxFreezeMs),
        longTasks: edited.longTasks,
      }
      record(`xlsx-${variant.name}-edit`, recalc)
      // with plain arithmetic, the worker may still be on its first calculation here
      expect.soft(recalc.readyMs, 'edit readyMs').toBeLessThanOrEqual(variant.editMs * SCALE)
      expect.soft(recalc.maxFreezeMs, 'edit maxFreezeMs').toBeLessThanOrEqual(1_000 * SCALE)

      const saved = await measureSave(page, file, 120_000)
      recordSave(`xlsx-${variant.name}-save`, saved)
      // measured 0.9 s, longest freeze 0.4 s
      expect.soft(saved.saveMs, 'save saveMs').toBeLessThanOrEqual(5_000 * SCALE)
      expect.soft(saved.maxFreezeMs, 'save maxFreezeMs').toBeLessThanOrEqual(2_000 * SCALE)
    } finally {
      await closeAndSaveVideo(launched)
    }
  })
}

for (const [app, selector, budget] of [
  ['docs', '.ProseMirror', 8_000],
  ['sheets', 'canvas', 12_000],
  ['slides', 'canvas', 10_000],
] as const) {
  test(`the ${app} editor starts`, async () => {
    const launched = await launchShell({ app, initScript: PROBE })
    try {
      const measured = await measure(launched.page, selectorReady(selector), 60_000)
      record(`start-${app}`, measured)
      expect.soft(measured.readyMs, 'readyMs').toBeLessThanOrEqual(budget * SCALE)
    } finally {
      await closeAndSaveVideo(launched)
    }
  })
}
