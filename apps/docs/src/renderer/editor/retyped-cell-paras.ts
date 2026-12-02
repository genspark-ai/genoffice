import type { Run, TableCell, TableParagraph } from '@genoffice/docx-engine'

const textOf = (runs: readonly Run[]) => runs.map((run) => run.text).join('')

function sharedEnds(before: readonly string[] | string, after: readonly string[] | string) {
  const limit = Math.min(before.length, after.length)
  let head = 0
  while (head < limit && before[head] === after[head]) head++
  let tail = 0
  while (tail < limit - head && before[before.length - 1 - tail] === after[after.length - 1 - tail])
    tail++
  return { head, tail }
}

function retypedRuns(runs: readonly Run[], text: string): Run[] {
  const before = textOf(runs)
  if (before === text) return [...runs]
  const { head, tail } = sharedEnds(before, text)
  const typed = text.slice(head, text.length - tail)
  const cutEnd = before.length - tail
  // typed text joins the run the caret came from, as Word extends the run before it
  let target = -1
  let offset = 0
  runs.forEach((run, i) => {
    if (run.text !== '' && (offset < head || target === -1)) target = i
    offset += run.text.length
  })
  if (target === -1) return typed === '' ? [...runs] : [...runs, { text: typed }]
  const out: Run[] = []
  offset = 0
  runs.forEach((run, i) => {
    const start = offset
    offset += run.text.length
    if (run.text === '') {
      out.push(run)
      return
    }
    const kept =
      run.text.slice(0, Math.max(0, head - start)) +
      (i === target ? typed : '') +
      run.text.slice(Math.max(0, cutEnd - start))
    if (kept !== '') out.push({ ...run, text: kept })
  })
  return out
}

/** a paragraph the edit added: the format of the one it was split from, as one run */
function paragraphLike(source: TableParagraph, text: string): TableParagraph {
  const face = source.runs.find((run) => run.text !== '')
  return { ...source, runs: text === '' ? [] : [{ ...face, text }] }
}

/**
 * The rich paragraphs of a cell after its text was retyped as `paras`, each
 * run keeping its format. Undefined when the cell has none, or shows text its
 * runs do not hold (the typed text cannot be placed among them).
 */
export function retypedCellParas(
  cell: Pick<TableCell, 'paras' | 'richParas'>,
  paras: readonly string[],
): TableParagraph[] | undefined {
  const rich = cell.richParas
  if (!rich?.length || rich.length !== cell.paras.length) return undefined
  if (rich.some((p, i) => textOf(p.runs) !== cell.paras[i])) return undefined
  const { head, tail } = sharedEnds(cell.paras, paras)
  const oldMiddle = rich.slice(head, rich.length - tail)
  const fallback = oldMiddle[oldMiddle.length - 1] ?? rich[head - 1] ?? rich[head]
  const middle = paras.slice(head, paras.length - tail).map((text, i) => {
    const source = oldMiddle[i]
    return source
      ? { ...source, runs: retypedRuns(source.runs, text) }
      : paragraphLike(fallback!, text)
  })
  return [...rich.slice(0, head), ...middle, ...rich.slice(rich.length - tail)]
}
