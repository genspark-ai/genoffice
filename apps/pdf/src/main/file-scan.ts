import { open } from 'node:fs/promises'

/** Scans a file block by block; each block is prefixed with the previous one's
    last `overlap` bytes so a pattern is never cut in two */
export async function scanFile(
  path: string,
  overlap: number,
  hit: (block: Buffer, atEnd: boolean) => boolean,
): Promise<boolean> {
  const handle = await open(path, 'r')
  try {
    const block = Buffer.alloc(1024 * 1024 + overlap)
    let kept = 0
    let position = 0
    for (;;) {
      const { bytesRead } = await handle.read(block, kept, block.length - kept, position)
      const filled = kept + bytesRead
      if (hit(block.subarray(0, filled), bytesRead === 0)) return true
      if (bytesRead === 0) return false
      position += bytesRead
      kept = Math.min(overlap, filled)
      block.copyWithin(0, filled - kept, filled)
    }
  } finally {
    await handle.close()
  }
}
