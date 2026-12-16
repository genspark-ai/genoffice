import { openOle2Container, type Ole2Limits } from '@genoffice/compound-file'

import type { PptStreams } from '../../core-wasm/src/ppt'
import { LegacyPptError } from './errors'

/** Caps mirror the other legacy importers: fail fast, never walk gigabytes. */
const PPT_LIMITS: Ole2Limits = {
  maxBytes: 256 * 1024 * 1024,
  maxStreamBytes: 128 * 1024 * 1024,
}

/**
 * Open a legacy .ppt container. The OLE2/CFB parsing itself is the shared
 * opener in @genoffice/compound-file (one copy across the legacy importers,
 * with the 8-byte signature and 512-byte header checks); this layer checks
 * that the presentation stream exists. Whether the deck is password-protected
 * (CurrentUserAtom headerToken 0xF3D1C4DF) the wasm core checks before it
 * walks the presentation stream.
 */
export function openPptContainer(bytes: Uint8Array): PptStreams {
  const opened = openOle2Container(bytes, PPT_LIMITS)
  if (!opened.ok) throw new LegacyPptError(opened.code, opened.detail)
  const container = opened.container
  const document = container.stream('PowerPoint Document')
  if (!document) {
    throw new LegacyPptError(
      'missing_stream',
      'the OLE2 container has no PowerPoint Document stream',
    )
  }
  return {
    document,
    currentUser: container.stream('Current User') ?? null,
    pictures: container.stream('Pictures') ?? null,
  }
}
