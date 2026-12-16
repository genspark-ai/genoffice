/**
 * `decompressionStream` as browsers run it, for the reference gate under
 * Node: Node's DecompressionStream ignores bytes after the end of the
 * compressed data, where Chromium and Firefox refuse them ("Junk found after
 * end of compressed data."). zlib underneath either way.
 */
import { inflateRawSync } from 'node:zlib'

export { streamBytes } from '../src/byte-stream'

export function decompressionStream(
  format: 'deflate-raw',
): TransformStream<Uint8Array, Uint8Array> {
  if (format !== 'deflate-raw') throw new Error(`unexpected format ${format}`)
  const chunks: Uint8Array[] = []
  return new TransformStream({
    transform(chunk) {
      chunks.push(chunk)
    },
    flush(controller) {
      const input = Buffer.concat(chunks)
      const { buffer, engine } = inflateRawSync(input, { info: true }) as unknown as {
        buffer: Buffer
        engine: { bytesWritten: number }
      }
      if (engine.bytesWritten !== input.length) {
        throw new TypeError('Junk found after end of compressed data.')
      }
      controller.enqueue(new Uint8Array(buffer))
    },
  })
}
