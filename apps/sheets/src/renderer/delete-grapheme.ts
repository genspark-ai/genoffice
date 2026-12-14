/**
 * Backspace / Delete in a cell or the formula bar remove one character, also
 * in connected scripts (genspark-ai/genoffice#3166).
 *
 * Univer lays a run of connected Arabic letters out as one shaped glyph and
 * its delete commands remove a whole glyph (`glyph.count` characters), so one
 * Backspace erased the entire word just typed. Here a collapsed delete next to
 * a glyph wider than one grapheme cluster removes just the cluster at the
 * caret, through Univer's own delete-text command; every other delete (a
 * selection, a paragraph mark, a picture, an ordinary one-character glyph)
 * runs unchanged.
 */
import {
  DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  ICommandService,
  IUniverInstanceService,
} from '@univerjs/core'
import { DocSelectionManagerService, DocSkeletonManagerService } from '@univerjs/docs'
import { DeleteCommand, DeleteLeftCommand, DeleteRightCommand } from '@univerjs/docs-ui'
import { IRenderManagerService } from '@univerjs/engine-render'

import type { UniverRuntime } from './univer-state'

const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' })

/** length of the grapheme cluster that ends at `offset` in `text` (0 at the start) */
export function graphemeBefore(text: string, offset: number): number {
  let last = 0
  for (const { index, segment } of segmenter.segment(text.slice(0, offset))) {
    if (index + segment.length === offset) last = segment.length
  }
  return last
}

/** length of the grapheme cluster that starts at `offset` in `text` (0 at the end) */
export function graphemeAfter(text: string, offset: number): number {
  for (const { segment } of segmenter.segment(text.slice(offset))) return segment.length
  return 0
}

/**
 * How many characters a collapsed delete at `offset` should remove instead of
 * Univer's `glyphCount`, or null to let Univer's command run: only a plain-text
 * glyph wider than one cluster is narrowed.
 */
export function narrowedDeleteLength(
  text: string,
  offset: number,
  direction: 'left' | 'right',
  skeletonGlyph: unknown,
): number | null {
  const glyph = skeletonGlyph as
    { count?: unknown; content?: unknown; streamType?: unknown } | null | undefined
  if (!glyph || typeof glyph.count !== 'number' || glyph.count <= 1) return null
  // paragraph marks, section breaks, pictures and other stream tokens keep Univer's handling
  if (glyph.streamType !== undefined && glyph.streamType !== '') return null
  if (glyph.content === '\r' || glyph.content === '\n' || glyph.content === '\b') return null
  const length = direction === 'left' ? graphemeBefore(text, offset) : graphemeAfter(text, offset)
  return length > 0 && length < glyph.count ? length : null
}

const EDITOR_UNITS = new Set([DOCS_NORMAL_EDITOR_UNIT_ID_KEY, DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY])

export function installGraphemeDelete(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeCommandExecute, (event) => {
    const left = event.id === DeleteLeftCommand.id
    if (!left && event.id !== DeleteRightCommand.id) return
    const doc = injector.get(IUniverInstanceService).getCurrentUniverDocInstance()
    const unitId = doc?.getUnitId()
    if (!doc || !unitId || !EDITOR_UNITS.has(unitId)) return
    const range = injector.get(DocSelectionManagerService).getActiveTextRange()
    if (
      !range?.collapsed ||
      (injector.get(DocSelectionManagerService).getRectRanges()?.length ?? 0) > 0
    )
      return
    const { startOffset, segmentId, segmentPage } = range
    const text = doc.getSelfOrHeaderFooterModel(segmentId).getBody()?.dataStream ?? ''
    const skeleton = injector
      .get(IRenderManagerService)
      .getRenderById(unitId)
      ?.with(DocSkeletonManagerService)
      .getSkeleton()
    const glyph = skeleton?.findNodeByCharIndex(
      left ? startOffset - 1 : startOffset,
      segmentId,
      segmentPage,
    )
    const length = narrowedDeleteLength(text, startOffset, left ? 'left' : 'right', glyph)
    if (length === null) return
    event.cancel = true
    void injector.get(ICommandService).executeCommand(DeleteCommand.id, {
      unitId,
      // delete-text removes [offset - len, offset) leftwards and [offset, offset + len) rightwards
      range,
      segmentId,
      direction: left ? 0 : 1,
      len: length,
    })
  })
}
