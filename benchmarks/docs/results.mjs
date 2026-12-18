const bySize = (a, b) => a - b
const round = (n) => Math.round(n * 100) / 100

function stats(values) {
  const sorted = values.toSorted(bySize)
  const percentile = (p) => (sorted.length ? round(sorted[Math.ceil(p * sorted.length) - 1]) : null)
  const n = sorted.length
  return {
    n,
    min: n ? round(sorted[0]) : null,
    p50: n ? round((sorted[Math.floor((n - 1) / 2)] + sorted[Math.ceil((n - 1) / 2)]) / 2) : null,
    max: percentile(1),
  }
}

export function summarize(metadata, samples) {
  const scenarios = metadata.matrix.map(({ id, case: caseName, pairs, protocolPairs, metrics }) => {
    const rows = samples.filter((sample) => sample.scenario === id && sample.case === caseName)
    const labels = {}
    const names =
      metrics ?? [...new Set(rows.flatMap((sample) => Object.keys(sample.metrics ?? {})))].sort()
    for (const label of ['baseline', 'candidate']) {
      const attempts = rows.filter((sample) => sample.label === label)
      const valid = attempts.filter((sample) => sample.status === 'valid')
      const unavailable = attempts.filter((sample) => sample.status === 'unavailable').length
      labels[label] = {
        valid: valid.length,
        failed: attempts.length - valid.length - unavailable,
        ...(unavailable ? { unavailable } : {}),
        missing: pairs - attempts.length,
        metricsMs: Object.fromEntries(
          names.map((name) => [
            name,
            stats(valid.map((s) => s.metrics?.[name]).filter(Number.isFinite)),
          ]),
        ),
      }
    }
    const deltas = Object.fromEntries(
      names.map((name) => {
        const paired = new Map()
        for (const sample of rows) {
          if (sample.status !== 'valid' || !Number.isFinite(sample.metrics?.[name])) continue
          const pair = paired.get(sample.pair) ?? {}
          pair[sample.label] = sample.metrics[name]
          paired.set(sample.pair, pair)
        }
        const deltas = [...paired.values()]
          .filter((p) => p.baseline !== undefined && p.candidate !== undefined)
          .map((p) => p.candidate - p.baseline)
        return [
          name,
          {
            signedMs: stats(deltas),
            ...(metadata.mode === 'A/A' ? { absoluteMs: stats(deltas.map(Math.abs)) } : {}),
          },
        ]
      }),
    )
    return {
      id,
      ...(caseName ? { case: caseName } : {}),
      pairs,
      protocolPairs,
      ...labels,
      pairedCandidateMinusBaseline: deltas,
    }
  })
  return {
    mode: metadata.mode,
    diagnostic: metadata.diagnostic,
    interpretation:
      metadata.mode === 'A/A'
        ? 'Paired absolute differences describe observed baseline noise, not an acceptance threshold.'
        : 'Differences are descriptive. Use a matching A/A control and a predeclared acceptance threshold before drawing conclusions.',
    scenarios,
  }
}
