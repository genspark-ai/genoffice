import test from 'node:test'
import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { summarize } from './results.mjs'

const cli = fileURLToPath(new URL('./run.mjs', import.meta.url))
const run = (...args) => spawnSync(process.execPath, [cli, ...args], { encoding: 'utf8' })

test('list shows the protocol scenario IDs and explicitly marks coverage', () => {
  const result = run('--list')
  assert.equal(result.status, 0, result.stderr)
  assert.match(result.stdout, /16 executable cases × 3 attempts per build × 2 builds = 96 attempts/)
  assert.match(result.stdout, /open\.fresh\s+available/)
  assert.match(result.stdout, /navigate\.far\.after-edit\s+available/)
  assert.match(result.stdout, /output\.pdf\s+(available|not implemented)/)
})

test('unknown scenarios are rejected before loading a production build', () => {
  const result = run('--baseline', '/nonexistent/sdk', '--scenario', 'open.wrong')
  assert.notEqual(result.status, 0)
  assert.match(result.stderr, /Unknown scenario: open\.wrong/)
})

test('an invalid subcase fails visibly instead of silently widening the measurement', () => {
  const result = run('--baseline', '/nonexistent/sdk', '--case', 'table.cross-page:wrong')
  assert.notEqual(result.status, 0)
  assert.match(result.stderr, /Unknown or unselected case: table\.cross-page:wrong/)
})

test('the resize scaling comparison rejects a custom sample count', () => {
  const result = run('--baseline', '/nonexistent/sdk', '--resize-scale', 'long', '--samples', '2')
  assert.notEqual(result.status, 0)
  assert.match(result.stderr, /Resize scaling has a fixed case and sample count/)
})

test('A/A summary retains failed and missing attempts without pairing failed timings', () => {
  const id = 'open.fresh'
  const summary = summarize(
    { mode: 'A/A', diagnostic: true, matrix: [{ id, pairs: 3, protocolPairs: 3 }] },
    [
      { scenario: id, pair: 1, label: 'baseline', status: 'valid', metrics: { firstVisible: 100 } },
      { scenario: id, pair: 1, label: 'candidate', status: 'valid', metrics: { firstVisible: 90 } },
      { scenario: id, pair: 2, label: 'baseline', status: 'failed', metrics: { firstVisible: 1 } },
      {
        scenario: id,
        pair: 2,
        label: 'candidate',
        status: 'valid',
        metrics: { firstVisible: 120 },
      },
    ],
  ).scenarios[0]
  assert.deepEqual(summary.baseline, {
    valid: 1,
    failed: 1,
    missing: 1,
    metricsMs: { firstVisible: { n: 1, min: 100, p50: 100, max: 100 } },
  })
  assert.deepEqual(summary.pairedCandidateMinusBaseline.firstVisible, {
    signedMs: { n: 1, min: -10, p50: -10, max: -10 },
    absoluteMs: { n: 1, min: 10, p50: 10, max: 10 },
  })
})

test('the summary lists a planned endpoint even if neither build measured it', () => {
  const id = 'navigate.far.after-edit'
  const meta = {
    mode: 'A/B',
    diagnostic: true,
    matrix: [{ id, pairs: 1, protocolPairs: 3, metrics: ['settledEditedDestination'] }],
  }
  const [row] = summarize(meta, []).scenarios
  assert.equal(row.baseline.missing, 1)
  assert.deepEqual(row.baseline.metricsMs.settledEditedDestination, {
    n: 0,
    min: null,
    p50: null,
    max: null,
  })
})

test('the executable coverage includes every protocol case, including media output', () => {
  const result = run('--list')
  assert.equal(result.status, 0, result.stderr)
  for (const id of [
    'edit.during-layout',
    'edit.body',
    'scroll.continuous',
    'table.cross-page',
    'navigate.authored-break',
    'persist.save-reopen',
    'output.pdf',
  ])
    assert.ok(result.stdout.includes(id + '\tavailable'), id)
})

test('reports an unavailable interaction window separately from failed and missing trials', () => {
  const id = 'edit.during-layout'
  const meta = { mode: 'A/A', matrix: [{ id, pairs: 2, protocolPairs: 3, metrics: ['type'] }] }
  const rows = [{ scenario: id, pair: 1, label: 'baseline', status: 'unavailable' }]
  const { baseline } = summarize(meta, rows).scenarios[0]
  assert.equal(baseline.valid, 0)
  assert.equal(baseline.failed, 0)
  assert.equal(baseline.unavailable, 1)
  assert.equal(baseline.missing, 1)
})

test('does not pool different anchors for paired summaries', () => {
  const id = 'edit.body'
  const meta = {
    mode: 'A/A',
    matrix: ['middle', 'tail'].map((key) => ({
      id,
      case: key,
      pairs: 1,
      protocolPairs: 3,
      metrics: ['type'],
    })),
  }
  const rows = ['baseline', 'candidate'].flatMap((label) =>
    ['middle', 'tail'].map((key) => ({
      scenario: id,
      case: key,
      pair: 1,
      label,
      status: 'valid',
      metrics: { type: key === 'middle' ? 12 : 120 },
    })),
  )
  const [middle, tail] = summarize(meta, rows).scenarios
  assert.equal(middle.baseline.metricsMs.type.p50, 12)
  assert.equal(tail.baseline.metricsMs.type.p50, 120)
})
