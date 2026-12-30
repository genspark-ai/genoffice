import type { Block } from '@genoffice/docx-engine'

export interface ReadPicture {
  dataUrl: string
  widthPx?: number
  heightPx?: number
}

/** every picture the document reads back with: one in a line of text and one standing as a block */
export function picturesOf(blocks: Block[]): ReadPicture[] {
  const out: ReadPicture[] = []
  for (const block of blocks) {
    if (block.type === 'image')
      out.push({
        dataUrl: block.imageDataUrl ?? '',
        widthPx: block.imageWidthPx,
        heightPx: block.imageHeightPx,
      })
    for (const run of block.runs ?? []) if (run.image) out.push(run.image)
  }
  return out
}
