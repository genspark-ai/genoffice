/**
 * Metered-inflation zip bomb gate, shared by the docx engine, the pptx engine
 * and the attachment parsers (file-parse).
 *
 * A part may declare any uncompressed size it likes, so a gate that reads the
 * central directory's declared sizes is advisory at best: 600 MB of payload
 * declaring 300 bytes passes it, and the first genuine inflate then pays for
 * the whole payload in one allocation (measured in #759: 794 MB and 3.12 GB of
 * RSS from sub-megabyte inputs; a later re-measurement agreed).
 *
 * `assertZipInflatesWithinLimits` inflates each part through a stream that is
 * cancelled one byte past what the part claims: an honest part completes at its
 * own size and a liar is caught at `declared + 1` bytes, so the cost of the
 * attack tracks the claim rather than the payload the claim hides. Stored parts
 * (every image in a real docx/pptx) are verified by length without inflating at
 * all, and summing verified lengths makes the total cap honest.
 *
 * The central-directory reader and the metered inflate run in the wasm core
 * (packages/core-wasm/rust/src/zip.rs): the same checks in the same order,
 * worded the same, with the inflate several times faster than the browser's
 * `DecompressionStream` and the memory it used released with the instance.
 *
 * Deliberately free of Node builtins and of jszip: every caller reaches either
 * a renderer bundle (where `node:*` imports fail Vite's externalized stubs) or
 * an engine that owns its own zip reader. Run `tsc --noEmit` in this package
 * with only the DOM lib to keep that honest.
 */

import { inflateRawCap, zipCheck, zipInflate } from '../../core-wasm/src/zip'

export { decompressionStream, streamBytes } from './byte-stream'

/** What the gates enforce; `DEFAULT_ZIP_LIMITS` is the default policy. */
export interface ZipLimits {
  maxParts: number
  maxPartBytes: number
  maxTotalBytes: number
}

/** Part-count / per-part / total caps shared by the docx and pptx engines. */
export const DEFAULT_ZIP_LIMITS = {
  maxParts: 10000,
  maxPartBytes: 512 * 1024 * 1024,
  maxTotalBytes: 1.5 * 1024 * 1024 * 1024,
} as const

/** What the declared-size pass needs to know about one part. */
export interface DeclaredPart {
  name: string
  usize: number
}

/**
 * The part-count / per-part / total declared-size gate.
 *
 * Split out of the JSZip-backed `assertZipWithinLimits` in the engines so a
 * raw entry reader can apply the same limits before it copies anything.
 * Advisory only — it costs nothing when the archive tells the truth and
 * nothing at all when it lies; `assertZipInflatesWithinLimits` is the gate
 * that holds against a forged declaration.
 */
export function assertDeclaredSizesWithinLimits(
  parts: readonly DeclaredPart[],
  limits: ZipLimits = DEFAULT_ZIP_LIMITS,
): void {
  if (parts.length > limits.maxParts) {
    throw new Error(`zip rejected: ${parts.length} parts exceeds the ${limits.maxParts} limit`)
  }
  let total = 0
  for (const part of parts) {
    if (part.usize > limits.maxPartBytes) {
      throw new Error(
        `zip rejected: part ${part.name} declares ${part.usize} uncompressed bytes ` +
          `(limit ${limits.maxPartBytes})`,
      )
    }
    if (part.usize > 0) total += part.usize
  }
  if (total > limits.maxTotalBytes) {
    throw new Error(
      `zip rejected: total uncompressed size ${total} exceeds the ` +
        `${limits.maxTotalBytes} limit`,
    )
  }
}

/**
 * The gate that actually holds against a forged central directory.
 *
 * Inflating one byte past what a part *claims* closes the advisory gap: an
 * honest part completes at its declared length and a liar is caught at
 * `declared + 1` bytes. An oversized *declaration* is still rejected before
 * anything is inflated, which is what keeps honest bombs at ~0 ms.
 */
export async function assertZipInflatesWithinLimits(
  bytes: Uint8Array,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS,
): Promise<void> {
  zipCheck(bytes, limits)
}

/**
 * Every part of the archive, inflated under the same limits as
 * `assertZipInflatesWithinLimits`, keyed by its path (directories left out; a
 * repeated path keeps its last part, as JSZip does). One metered pass
 * replaces the gate followed by a second, script-run inflate of the whole
 * package: on a large deck that second pass was most of the time spent
 * opening it.
 */
export async function inflateZipWithinLimits(
  bytes: Uint8Array,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS,
): Promise<Map<string, Uint8Array>> {
  return zipInflate(bytes, limits)
}

/**
 * Inflates one deflate-raw stream while refusing to materialise more than
 * `maxBytes` of output: the stream is cancelled at the first chunk past the
 * cap and null comes back, so a forged size header costs at most `maxBytes`
 * of memory no matter how far the payload really inflates. Corrupt input and
 * unsupported streams also return null — on-demand serving callers map that
 * to a 404 rather than an exception.
 *
 * Companion to `assertZipInflatesWithinLimits` for paths that inflate one
 * already-located part on demand (the docs lazy-media server reads media
 * straight out of the source archive, outside any bulk open): the gate above
 * proves an archive honest in bulk, this one holds for a single part whose
 * declared sizes were never gate-checked.
 */
export async function inflateRawWithinCap(
  raw: Uint8Array,
  maxBytes: number,
): Promise<Uint8Array | null> {
  // `seen > maxBytes` is false when the cap is NaN, which used to let the whole
  // stream through; treat any invalid cap as a failed gate.
  if (!Number.isFinite(maxBytes) || maxBytes < 0) return null
  return inflateRawCap(raw, maxBytes)
}
