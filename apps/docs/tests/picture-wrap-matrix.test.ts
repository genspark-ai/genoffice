/** every anchor the reader tells apart x every wrap, saved and opened again (genoffice#3193) */
import { parseDocx, saveDocx, type ImageWrap, type Run } from '@genoffice/docx-engine'
import { beforeAll, describe, expect, it } from 'vitest'
import {
  anchorShapes,
  asBlock,
  asRun,
  INLINE_DRAWING,
  WRAP_CHOICES,
} from '../../../packages/docx-engine/tests/helpers/anchor-shapes'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'

const shapes = anchorShapes()
const drawings = [INLINE_DRAWING, ...shapes.map((s) => s.drawing)]
const names = ['in line', ...shapes.map((s) => s.name)]

type Parsed = Awaited<ReturnType<typeof parseDocx>>

function wrapsOf(doc: Parsed, kind: 'block' | 'run'): Array<ImageWrap | null> {
  if (kind === 'block')
    return doc.blocks.filter((b) => b.type === 'image').map((b) => b.imageWrap ?? null)
  const runs = doc.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
  return runs.filter((run: Run) => run.image).map((run: Run) => run.image!.wrap ?? null)
}

/** what the Wrap Text command does to each picture node: the wrap attr alone */
function rewrapped(node: PmNode, wrap: ImageWrap): PmNode {
  const attrs = node.attrs ?? {}
  if (node.type === 'docInlineImage') return { ...node, attrs: { ...attrs, wrap } }
  if (node.type === 'docProtected' && attrs.blockType === 'image')
    return { ...node, attrs: { ...attrs, imageWrap: wrap } }
  return node.content
    ? { ...node, content: node.content.map((child) => rewrapped(child, wrap)) }
    : node
}

describe.each([
  ['picture blocks', 'block', asBlock],
  ['pictures in a run of text', 'run', asRun],
] as const)('the wrap chosen is the wrap a saved file opens with: %s', (_title, kind, host) => {
  let source: Parsed
  beforeAll(async () => {
    source = await parseDocx(
      await buildDocx({ bodyXml: drawings.map(host).join(''), withImage: true }),
    )
    expect(wrapsOf(source, kind).length).toBe(drawings.length)
  })

  it.each(WRAP_CHOICES)(`%s on each of ${drawings.length} pictures`, async (wrap) => {
    const doc = rewrapped(blocksToPmDoc(source.blocks) as PmNode, wrap)
    const plan = pmDocToSavePlan(doc, source.blocks)
    const read = wrapsOf(await parseDocx(await saveDocx(source, plan.saveBlocks)), kind)
    expect(read.length).toBe(drawings.length)
    expect(names.filter((_, i) => read[i] !== wrap)).toEqual([])
  })
})
