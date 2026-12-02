/**
 * insertEquation: an equation typed as LaTeX, as a paragraph of an existing
 * text body or in a text box of its own.
 */
import { latexToOmml } from '@genoffice/docx-engine/math'
import { addElement, type Paragraph, type TextElement } from '@genoffice/pptx-engine'
import { equationRun } from '../equation-run'
import {
  GuidedError,
  register,
  resolveElement,
  resolveSlide,
  type Op,
  type OpRecord,
} from './registry'

function requireLatex(op: Op): string {
  if (typeof op.latex !== 'string' || !op.latex.trim()) {
    throw new GuidedError(
      `op "${op.op}" needs "latex": the formula, e.g. "E = mc^2" or "\\\\frac{a}{b}".`,
    )
  }
  try {
    latexToOmml(op.latex)
  } catch (e) {
    throw new GuidedError(
      `op "${op.op}": "latex" uses syntax the converter does not cover (${(e as Error).message}). Supported: \\\\frac, \\\\sqrt, ^, _, \\\\sum/\\\\int with limits, \\\\left( \\\\right), matrices, Greek letters, \\\\text{}.`,
    )
  }
  return op.latex
}

function requirePosition(op: Op): 'start' | 'end' {
  if (op.position === undefined || op.position === 'end') return 'end'
  if (op.position === 'start') return 'start'
  throw new GuidedError(`op "${op.op}": "position" must be "start" or "end" (default end).`)
}

function optionalBox(op: Op): { x: number; y: number; cx: number; cy: number } | undefined {
  if (op.box === undefined) return undefined
  const b = op.box as Record<string, unknown> | null
  const n = (k: string) =>
    typeof b?.[k] === 'number' && Number.isFinite(b[k]) ? (b[k] as number) : null
  const x = n('x')
  const y = n('y')
  const cx = n('cx') ?? n('w')
  const cy = n('cy') ?? n('h')
  if (x == null || y == null || cx == null || cy == null || cx <= 0 || cy <= 0) {
    throw new GuidedError(
      `op "${op.op}": "box" must be an EMU rect {x, y, cx, cy} for the new text box.`,
    )
  }
  return { x, y, cx, cy }
}

register({
  name: 'insertEquation',
  validate(op, ctx) {
    requireLatex(op)
    requirePosition(op)
    const box = optionalBox(op)
    if (box) {
      resolveSlide(ctx, op)
      if (op.target?.el !== undefined) {
        throw new GuidedError(
          `op "${op.op}": give either target.el (existing text) or "box" (new text box), not both.`,
        )
      }
      return
    }
    if (op.target?.el === undefined) {
      throw new GuidedError(
        `op "${op.op}" needs target.el (a text or shape element) or "box": {x, y, cx, cy} to create a text box for the formula.`,
      )
    }
    resolveElement(ctx, op, { types: ['text', 'shape'] })
  },
  apply(op, ctx): OpRecord {
    const run = equationRun(requireLatex(op))
    const position = requirePosition(op)
    const box = optionalBox(op)
    const paragraph: Paragraph = { runs: [run], align: 'center' }
    if (box) {
      const { slide } = resolveSlide(ctx, op)
      // the text box PowerPoint makes for a new equation: no wrap, no insets, sized by its content
      const el = addElement(slide, {
        kind: 'textbox',
        offset: box,
        paragraphs: [{ runs: [run] }],
        bodyPr: { wrap: 'none', insetsEmu: { l: 0, t: 0, r: 0, b: 0 }, autoFit: 'resize' },
        noFill: true,
      })
      return { op, created: [el.id], after: { text: run.text } }
    }
    const { el } = resolveElement(ctx, op, { types: ['text', 'shape'] })
    const te = el as TextElement
    if (!te.text) te.text = { paragraphs: [] }
    const paragraphs = te.text.paragraphs
    const onlyMark =
      paragraphs.length === 1 && paragraphs[0]!.runs.every((r) => !r.text && !r.field && !r.rawXml)
    if (onlyMark) paragraphs.splice(0, 1, paragraph)
    else if (position === 'start') paragraphs.unshift(paragraph)
    else paragraphs.push(paragraph)
    te.dirty = true
    return { op, after: { text: run.text, paragraphs: paragraphs.length } }
  },
})
