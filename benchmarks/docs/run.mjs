import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { appendFile, mkdir, readFile, readdir, realpath, writeFile } from 'node:fs/promises'
import { cpus, release, totalmem } from 'node:os'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { summarize } from './results.mjs'
import { workloads } from './workloads.mjs'

const here = dirname(fileURLToPath(import.meta.url))
const repo = resolve(here, '../..')
const protocol = JSON.parse(await readFile(join(here, 'protocol-v1.json'), 'utf8'))
const scaleFile = join(here, 'resize-scale-v1.json')
const scaleProtocol = JSON.parse(await readFile(scaleFile, 'utf8'))
const openMetrics = ['openApi', 'firstVisible', 'semanticBody', 'layoutSettled']
const available = new Map([
  ['open.fresh', [{ key: '', metrics: openMetrics }]],
  ['open.reopen', [{ key: '', metrics: openMetrics }]],
  ['navigate.far.settled', [{ key: '', metrics: ['lastPageVisible'] }]],
  [
    'navigate.far.after-edit',
    [{ key: '', metrics: ['lastPageVisible', 'settledEditedDestination'] }],
  ],
  ...Object.entries(workloads),
])
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex')

const usage = `Docs performance v1 (production Browser SDK reference)
  node benchmarks/docs/run.mjs --list
  node benchmarks/docs/run.mjs --baseline <SDK directory> [--candidate <SDK directory>]
    [--scenario <id>]... [--case <id:key>]... [--samples <n>] [--out <new directory>]
    [--resize-scale <base|long|late|single-section|rows>]
An omitted candidate compares the baseline with itself (A/A).
Repeat --scenario to select scenarios. --case narrows to listed subcases.
By default run every scenario and subcase, three attempts per build.
--samples overrides pairs per scenario for diagnostic runs only.`

async function describeBuild(path) {
  const root = await realpath(path)
  const files = []
  async function visit(directory) {
    for (const entry of await readdir(directory, { withFileTypes: true })) {
      const name = join(directory, entry.name)
      if (entry.isDirectory()) await visit(name)
      else if (entry.isFile()) files.push(relative(root, name).split('\\').join('/'))
      else throw new Error(`SDK directory must contain only regular files and directories: ${name}`)
    }
  }
  await visit(root)
  for (const needed of ['editor.js', 'editor.css'])
    assert.ok(files.includes(needed), `Missing ${needed} in ${root}`)
  const entries = []
  for (const file of files.sort()) entries.push([file, sha256(await readFile(join(root, file)))])
  let containingCheckoutHead = null
  try {
    containingCheckoutHead = execFileSync('git', ['-C', root, 'rev-parse', 'HEAD'], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim()
  } catch {
    // A separately distributed SDK need not live in a Git checkout.
  }
  return {
    root,
    sha256: sha256(JSON.stringify(entries)),
    files: entries.length,
    containingCheckoutHead,
  }
}

function parse() {
  const { values } = parseArgs({
    options: {
      list: { type: 'boolean' },
      help: { type: 'boolean' },
      baseline: { type: 'string' },
      candidate: { type: 'string' },
      scenario: { type: 'string', multiple: true },
      case: { type: 'string', multiple: true },
      samples: { type: 'string' },
      'resize-scale': { type: 'string' },
      out: { type: 'string' },
    },
  })
  if (values.list || values.help) return values
  const scale = values['resize-scale']
  if (scale !== undefined) {
    assert.ok(Object.hasOwn(scaleProtocol.fixtures, scale), 'Unknown resize scale fixture')
    assert.ok(
      !values.scenario && !values.case && !values.samples,
      'Resize scaling has a fixed case and sample count',
    )
    values.case = [scaleProtocol.scenario]
  }
  const selection = [
    ...new Set(
      values.scenario ?? values.case?.map((name) => name.split(':')[0]) ?? available.keys(),
    ),
  ]
  const overrides = values.samples === undefined ? null : Number(values.samples)
  assert.ok(
    overrides === null || (Number.isSafeInteger(overrides) && overrides > 0),
    '--samples must be a positive integer',
  )
  const protocolPairs =
    scale === undefined ? protocol.execution.pairsPerCase : scaleProtocol.pairsPerCase
  assert.ok(Number.isSafeInteger(protocolPairs) && protocolPairs > 0, 'Invalid protocol pair count')
  values.matrix = selection.flatMap((id) => {
    const spec = protocol.scenarios.find((s) => s.id === id)
    if (!spec) throw new Error(`Unknown scenario: ${id}`)
    if (!available.has(id)) throw new Error(`Scenario not implemented: ${id}`)
    return available.get(id).map((item) => ({
      id,
      item,
      case: item.key || undefined,
      pairs: overrides ?? protocolPairs,
      protocolPairs,
      metrics: scale === undefined ? item.metrics : scaleProtocol.metrics,
    }))
  })
  if (values.case) {
    const key = (s) => s.id + (s.case ? ':' + s.case : '')
    const valid = new Set(values.matrix.map(key))
    for (const name of values.case)
      if (!valid.has(name)) throw new Error(`Unknown or unselected case: ${name}`)
    values.matrix = values.matrix.filter((s) => values.case.includes(key(s)))
  }
  if (!values.baseline) throw new Error('--baseline is required (use --help)')
  values.diagnostic = overrides !== null
  return values
}

async function run() {
  const options = parse()
  if (options.help) return console.log(usage)
  if (options.list) {
    const caseCount = [...available.values()].reduce((n, items) => n + items.length, 0)
    const pairs = protocol.execution.pairsPerCase
    console.log(
      `${caseCount} executable cases × ${pairs} attempts per build × 2 builds = ${caseCount * pairs * 2} attempts`,
    )
    for (const { id } of protocol.scenarios) {
      const items = available.get(id)
      console.log(`${id}\t${items ? 'available' : 'not implemented'}`)
      for (const item of items ?? []) if (item.key) console.log(`  ${id}:${item.key}`)
    }
    return
  }
  const manifest = JSON.parse(await readFile(join(here, protocol.fixtureManifest), 'utf8'))
  assert.equal(manifest.file, 'fixture-v1.docx')
  const scale = options['resize-scale']
  const fixture =
    scale === undefined
      ? await readFile(join(here, manifest.file))
      : execFileSync('python3', ['-I', join(here, 'generate_resize_scale.py'), scale], {
          maxBuffer: 12 * 1024 * 1024,
        })
  if (scale !== undefined) Object.assign(manifest, scaleProtocol.fixtures[scale])
  assert.equal(sha256(fixture), manifest.sha256, 'Fixture SHA-256 differs from manifest')
  const inputs = manifest.tailIdentityAnchor
    ? {
        ...protocol.inputs,
        farJump: {
          ...protocol.inputs.farJump,
          tailIdentityAnchor: manifest.tailIdentityAnchor,
        },
      }
    : protocol.inputs
  const baseline = await describeBuild(options.baseline)
  const candidate = options.candidate ? await describeBuild(options.candidate) : baseline
  const mode = baseline.sha256 === candidate.sha256 ? 'A/A' : 'A/B'
  const started = new Date().toISOString()
  const runnerFiles = [
    'run.mjs',
    'browser.mjs',
    'browser-probe.mjs',
    'results.mjs',
    'workloads.mjs',
    'workloads-in-page.mjs',
    ...(scale === undefined ? [] : ['resize-scale-v1.json', 'generate_resize_scale.py']),
    'output-host.mjs',
  ]
  const runnerSha256 = Object.fromEntries(
    await Promise.all(
      runnerFiles.map(async (file) => [file, sha256(await readFile(join(here, file)))]),
    ),
  )
  const out = resolve(
    options.out ?? join(repo, 'test-results', 'docs-perf', started.replace(/[:.]/g, '-')),
  )
  assert.ok(
    out !== here && !out.startsWith(here + '/') && !out.startsWith(here + '\\'),
    'Keep evidence outside the fixture directory',
  )
  await mkdir(dirname(out), { recursive: true })
  await mkdir(out)
  const { startBrowser, timeoutMs, settledJumpTimeoutMs, viewport, quietMs, pdfTimeoutMs } =
    await import('./browser.mjs')
  const driver = await startBrowser({
    baseline,
    candidate,
    fixture,
    manifest,
    inputs,
  })
  const metadata = {
    protocolVersion: protocol.protocolVersion,
    protocolSha256: sha256(await readFile(join(here, 'protocol-v1.json'))),
    fixtureSha256: manifest.sha256,
    ...(scale !== undefined && {
      resizeScale: { case: scale, protocolSha256: sha256(await readFile(scaleFile)) },
    }),
    mode,
    started,
    diagnostic: options.diagnostic,
    matrix: options.matrix,
    runnerSha256,
    build: { baseline, candidate },
    reference: {
      profile: 'production-browser-sdk',
      browser: driver.version,
      viewport,
      quietMs,
      timeoutMs,
      settledJumpTimeoutMs,
      pdfTimeoutMs,
    },
    environment: {
      node: process.version,
      platform: process.platform,
      release: release(),
      arch: process.arch,
      cpu: cpus()[0]?.model,
      memory: totalmem(),
    },
    unimplemented: protocol.scenarios.map((s) => s.id).filter((id) => !available.has(id)),
  }
  const samples = []
  const raw = join(out, 'samples.jsonl')
  let interruption
  const stop = (signal) => {
    interruption ??= signal
    void driver.abort().catch(() => {})
  }
  process.on('SIGINT', stop)
  process.on('SIGTERM', stop)
  try {
    await writeFile(join(out, 'metadata.json'), JSON.stringify(metadata, null, 2) + '\n')
    await writeFile(raw, '', { flag: 'wx' })
    console.log(`${mode} ${options.diagnostic ? 'diagnostic' : 'protocol sample sizes'} | ${out}`)
    runMatrix: for (const scenario of options.matrix) {
      for (let pair = 1; pair <= scenario.pairs; pair++) {
        const labels = pair % 2 ? ['baseline', 'candidate'] : ['candidate', 'baseline']
        for (const [order, label] of labels.entries()) {
          if (interruption) break runMatrix
          const measurement = await driver.sample(scenario.id, label, scenario.item)
          const sample = {
            scenario: scenario.id,
            case: scenario.case,
            pair,
            order: order + 1,
            label,
            ...measurement,
          }
          if (sample.status === 'valid') {
            const missing = scenario.metrics.filter((key) => {
              const value = sample.metrics?.[key]
              return !Number.isFinite(value) || value < 0
            })
            if (missing.length) {
              sample.status = 'failed'
              sample.error = `Missing or invalid metrics: ${missing.join(', ')}`
            }
          }
          samples.push(sample)
          await appendFile(raw, JSON.stringify(sample) + '\n')
          console.log(
            `${scenario.id}${scenario.case ? ':' + scenario.case : ''} ${pair}/${scenario.pairs} ${label} ${sample.status}${sample.error ? ` | ${sample.error}` : ''}`,
          )
        }
      }
    }
  } finally {
    try {
      const summary = { ...summarize(metadata, samples), ...(interruption ? { interruption } : {}) }
      await writeFile(join(out, 'summary.json'), JSON.stringify(summary, null, 2) + '\n')
    } finally {
      process.removeListener('SIGINT', stop)
      process.removeListener('SIGTERM', stop)
      await driver.close()
    }
  }
  if (interruption) process.exitCode = interruption === 'SIGINT' ? 130 : 143
  else if (samples.some((sample) => sample.status !== 'valid')) process.exitCode = 1
}

run().catch((error) => {
  console.error(error.message)
  process.exitCode = 1
})
