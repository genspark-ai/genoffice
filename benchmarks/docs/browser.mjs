/* global window */
import { createServer } from 'node:http'
import { mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { extname, join, resolve, sep } from 'node:path'
import { chromium } from '@playwright/test'
import { executeWorkload, workloads } from './workloads.mjs'

export const viewport = { width: 1500, height: 1000 }
export const timeoutMs = 90_000
export const settledJumpTimeoutMs = 15_000
export const quietMs = 1800
export const pdfTimeoutMs = 420_000

async function bounded(operation, ms, message) {
  let timer
  try {
    return await Promise.race([
      operation,
      new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error(message)), ms)
      }),
    ])
  } finally {
    clearTimeout(timer)
  }
}

const mime = {
  '.js': 'text/javascript',
  '.mjs': 'text/javascript',
  '.css': 'text/css',
  '.wasm': 'application/wasm',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.json': 'application/json',
}
const html = `<!doctype html><html lang="en"><head><meta charset="utf-8">
<link rel="stylesheet" href="./sdk/editor.css"></head>
<body><div id="root"></div><script type="module" src="./probe.mjs"></script></body></html>`

export async function startBrowser({ baseline, candidate, fixture, manifest, inputs }) {
  const builds = { baseline, candidate }
  const savedOutputs = new Map()
  const probe = await readFile(new URL('./browser-probe.mjs', import.meta.url))
  const actions = await readFile(new URL('./workloads-in-page.mjs', import.meta.url))
  const config = JSON.stringify({ manifest, inputs, quietMs })
  const server = createServer(async (req, res) => {
    try {
      const [, label, ...path] = new URL(req.url, 'http://localhost').pathname.split('/')
      if (!Object.hasOwn(builds, label)) return res.writeHead(404).end()
      const target = path.join('/')
      if (target === '') return res.writeHead(200, { 'content-type': 'text/html' }).end(html)
      if (target === 'probe.mjs')
        return res.writeHead(200, { 'content-type': mime['.mjs'] }).end(probe)
      if (target === 'workloads-in-page.mjs')
        return res.writeHead(200, { 'content-type': mime['.mjs'] }).end(actions)
      if (target === 'config.json')
        return res.writeHead(200, { 'content-type': mime['.json'] }).end(config)
      if (target === 'fixture-v1.docx')
        return res.writeHead(200, { 'content-type': 'application/octet-stream' }).end(fixture)
      if (path.length === 2 && path[0] === 'saved') {
        const saved = savedOutputs.get(path[1])
        if (!saved || saved.label !== label) return res.writeHead(404).end()
        return res.writeHead(200, { 'content-type': 'application/octet-stream' }).end(saved.bytes)
      }
      if (path[0] !== 'sdk') return res.writeHead(404).end()
      const root = builds[label].root
      const asset = resolve(root, decodeURIComponent(path.slice(1).join('/')))
      if (!asset.startsWith(root + sep)) return res.writeHead(404).end()
      const bytes = await readFile(asset)
      res
        .writeHead(200, { 'content-type': mime[extname(asset)] ?? 'application/octet-stream' })
        .end(bytes)
    } catch {
      res.writeHead(404).end()
    }
  })

  await new Promise((ok, fail) => {
    server.once('error', fail)
    server.listen(0, '127.0.0.1', ok)
  })
  const origin = 'http://127.0.0.1:' + server.address().port
  let browser
  try {
    browser = await chromium.launch({ headless: true })
  } catch (error) {
    server.close()
    throw error
  }
  const warm = new Map()
  let browserClosing
  const abort = () =>
    (browserClosing ??= bounded(browser.close(), 8_000, 'Browser shutdown timed out'))
  const closeContext = (context) =>
    bounded(context.close(), 8_000, 'Editor context shutdown timed out')

  let serial = 0
  const wait = (page, phase, timeout) =>
    page.waitForFunction(
      (name) => {
        const probe = window.docsPerf
        return probe?.error || probe?.[name]
      },
      phase,
      { timeout },
    )

  async function createSession(label) {
    const context = await browser.newContext({
      viewport,
      deviceScaleFactor: 1,
      locale: 'en-US',
      colorScheme: 'light',
    })
    try {
      await context.route('**/*', (route) =>
        route
          .request()
          .url()
          .startsWith(origin + '/')
          ? route.continue()
          : route.abort(),
      )
      const page = await context.newPage()
      const errors = []
      page.on('pageerror', (error) => errors.push(String(error)))
      await page.goto(`${origin}/${label}/`, { waitUntil: 'domcontentloaded', timeout: timeoutMs })
      return { context, page, errors }
    } catch (error) {
      await closeContext(context)
      throw error
    }
  }

  async function sample(scenario, label, item) {
    let session, outputHost, savedKey, cleanSession, timedOut
    const isWarm = scenario === 'open.reopen'
    try {
      session = isWarm ? warm.get(label) : undefined
      if (!session) {
        session = await createSession(label)
        if (isWarm) warm.set(label, session)
      }
      const { page, errors } = session
      const errorsAtStart = errors.length
      const get = () => page.evaluate(() => window.docsPerf.read())
      const check = async (phase, timeout = timeoutMs) => {
        try {
          await wait(page, phase, timeout)
        } catch (error) {
          throw new Error(`Waiting for ${phase}: ${error.message}`, { cause: error })
        }
        const state = await get()
        if (state.error) throw new Error(state.error)
        return state
      }
      const id = `fixture-v1-${++serial}`
      await check('ready')
      if (isWarm && !session.warmed) {
        await page.evaluate((id) => window.docsPerf.open(id), id + '-warmup')
        await check('opened')
        session.warmed = true
      }
      if (isWarm) await page.evaluate(() => window.docsPerf.reset())
      const early = scenario === 'edit.during-layout'
      await page.evaluate(([id, early]) => window.docsPerf.open(id, { early }), [id, early])
      const opened = early ? null : await check('opened')
      const extra = {}
      if (scenario in workloads) {
        const producesOutput = scenario === 'persist.save-reopen' || scenario === 'output.pdf'
        if (producesOutput) {
          const { attachOutputHost } = await import('./output-host.mjs')
          outputHost = await attachOutputHost(
            page,
            await mkdtemp(join(tmpdir(), 'docs-perf-output-')),
          )
        }
        const action = executeWorkload({ scenario, page, item, inputs, check })
        let deadline
        let result
        try {
          result = await Promise.race([
            action,
            new Promise((_, fail) => {
              deadline = setTimeout(
                () => {
                  // Cancel an active browser-side action instead of letting it overlap the next trial.
                  timedOut = true
                  fail(new Error(`Timed out in ${scenario}`))
                },
                scenario === 'output.pdf' ? pdfTimeoutMs : 2 * timeoutMs,
              )
            }),
          ])
        } finally {
          clearTimeout(deadline)
        }
        if (scenario === 'persist.save-reopen') {
          const { docxOutput } = await import('./output-host.mjs')
          if (!outputHost.info.docx) throw new Error('Host did not write any DOCX bytes')
          const verified = await docxOutput(
            outputHost.info.docx,
            manifest,
            result.evidence.save.before,
            inputs.probeText,
          )
          savedKey = 'saved-' + id
          savedOutputs.set(savedKey, { label, bytes: outputHost.info.docx })
          cleanSession = await createSession(label)
          const rePage = cleanSession.page
          await wait(rePage, 'ready', timeoutMs)
          await rePage.evaluate(
            async ([id, expectedBody]) => {
              await window.docsPerf.loadSaved(id)
              window.docsPerf.open(id, { expectedBody, verifiedOnly: true })
            },
            [savedKey, verified.bodySha256],
          )
          await wait(rePage, 'opened', timeoutMs)
          const reopened = await rePage.evaluate(() => window.docsPerf.read())
          if (
            reopened.error ||
            !reopened.documentToken ||
            reopened.documentToken === result.evidence.save.token ||
            reopened.bodySha256 !== verified.bodySha256 ||
            cleanSession.errors.length
          )
            throw new Error(
              reopened.error ?? 'Clean session did not reopen the verified serialized revision',
            )
          result.measurements.verifiedSavedRevision = reopened.metrics.verifiedSavedRevision
          Object.assign(result.evidence.save, {
            ...verified,
            reopenedToken: reopened.documentToken,
          })
        }
        if (errors.length !== errorsAtStart) throw new Error(errors.at(-1))
        return {
          status: 'valid',
          metrics: result.measurements,
          evidence: { open: opened, ...result.evidence },
        }
      }
      if (scenario === 'navigate.far.settled') {
        await page.evaluate(() => window.docsPerf.jump(false))
        Object.assign(extra, await check('jumped', settledJumpTimeoutMs))
      } else if (scenario === 'navigate.far.after-edit') {
        await page.evaluate(() => window.docsPerf.armEditAndJump())
        await page.keyboard.press(inputs.probeText)
        Object.assign(extra, await check('jumped'))
      }
      if (errors.length !== errorsAtStart || (errorsAtStart && !isWarm))
        throw new Error(errors.at(-1))
      return {
        status: 'valid',
        metrics: scenario.startsWith('open.') ? opened.metrics : extra.jumpMetrics,
        evidence: {
          open: opened,
          ...(scenario.startsWith('navigate.') ? { interaction: extra } : {}),
        },
      }
    } catch (error) {
      const evidence =
        session && !timedOut && !browserClosing
          ? await bounded(
              session.page.evaluate(() => window.docsPerf?.read()),
              2000,
              'Browser did not answer the post-failure probe',
            ).catch(() => null)
          : null
      if (session && isWarm) session.warmed = false
      return {
        status: evidence?.noEarlyWindow ? 'unavailable' : 'failed',
        error: outputHost?.info.lastError
          ? error.message + ' | host: ' + outputHost.info.lastError
          : error.message,
        metrics: scenario.startsWith('open.')
          ? evidence?.metrics
          : scenario in workloads
            ? evidence?.workloads?.measurements
            : evidence?.jumpMetrics,
        evidence,
        pageErrors: session?.errors,
        output: outputHost && {
          printAttempts: outputHost.info.printAttempts,
          fragmentPages: outputHost.info.printPages.length,
          writtenBytes: outputHost.info.pdf?.length,
        },
      }
    } finally {
      if (savedKey) savedOutputs.delete(savedKey)
      try {
        if (cleanSession) await closeContext(cleanSession.context)
        if (session && (!isWarm || !session.warmed)) {
          if (isWarm) warm.delete(label)
          await closeContext(session.context)
        }
      } finally {
        await outputHost?.cleanup()
      }
    }
  }

  return {
    version: browser.version(),
    sample,
    abort,
    async close() {
      try {
        await abort()
      } finally {
        const closed = new Promise((ok) => server.close(ok))
        server.closeAllConnections()
        await closed
      }
    },
  }
}
