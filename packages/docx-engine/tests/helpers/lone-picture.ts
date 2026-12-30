import type { Block, Run } from '../../src/index'

/** the picture of a paragraph that holds one in-line picture and no text */
export function lonePictureOf(block: Block | undefined): NonNullable<Run['image']> | undefined {
  if (block?.type !== 'paragraph') return undefined
  const runs = block.runs ?? []
  const pictures = runs.filter((run) => run.image)
  if (pictures.length !== 1 || runs.some((run) => !run.image && run.text.trim() !== '')) {
    return undefined
  }
  return pictures[0].image
}
