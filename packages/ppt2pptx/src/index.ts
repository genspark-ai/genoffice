import { type PptCoreFailure, pptConvert, pptParse } from '../../core-wasm/src/ppt'
import { openPptContainer } from './container'
import { LEGACY_PPT_ERROR_CODES, LegacyPptError } from './errors'
import { PictureStore, type PptPresentation, reviveModel } from './model'

export { LegacyPptError, LEGACY_PPT_ERROR_CODES, type LegacyPptErrorCode } from './errors'
export type {
  PptPresentation,
  PptSlide,
  PptSlideText,
  PptAnyShape,
  PptShape,
  PptPicture,
  PptFill,
} from './model'

export interface PptConversionResult {
  /** the .pptx bytes, ready to write atomically like any other deck */
  bytes: Uint8Array
  slideCount: number
  /** what stage 1 did not carry over, so callers (and later stages) can say so */
  warnings: string[]
}

/** the writer's field ids count up across conversions, as they always did */
let fieldCounter = 0

/**
 * How the package's UTF-8 carries a lone surrogate: JSZip wrote parts through
 * Buffer where one existed when it loaded (U+FFFD) and its own encoder
 * otherwise (the surrogate's three bytes).
 */
const KEEP_LONE_SURROGATES = typeof (globalThis as { Buffer?: unknown }).Buffer === 'undefined'

function thrown(failure: PptCoreFailure): Error {
  if (failure.stackOverflow) return new RangeError('Maximum call stack size exceeded')
  return new LegacyPptError(LEGACY_PPT_ERROR_CODES[failure.code] ?? 'corrupt', failure.detail)
}

/**
 * The presentation model of a deck's streams: every slide's shapes in
 * z-order, its text sequences and background, and the picture store.
 */
export function parsePptPresentation(
  document: Uint8Array,
  currentUser: Uint8Array | null,
  pictureStream: Uint8Array | null = null,
): PptPresentation {
  const answer = pptParse({ document, currentUser, pictures: pictureStream })
  if (!answer.ok) throw thrown(answer)
  const model = reviveModel(answer.json) as Omit<PptPresentation, 'pictures'>
  return { ...model, pictures: new PictureStore(pictureStream, answer.pictureOffsets) }
}

/**
 * Legacy .ppt → .pptx. Every slide's drawing lands as real shapes at their
 * Escher anchors — autoshapes with fill and line, freeforms, pictures from the
 * Pictures stream, text with its StyleTextProp runs over the master's text
 * styles — plus the slide background and the master's decorations. Notes,
 * animations, hyperlinks, shadows and OLE objects beyond their preview are
 * not carried.
 */
export async function convertPptToPptx(bytes: Uint8Array): Promise<PptConversionResult> {
  const streams = openPptContainer(bytes)
  const now = new Date()
  // the zip entries' DOS time and date, in UTC as JSZip wrote them
  const dosTime =
    (((now.getUTCHours() << 6) | now.getUTCMinutes()) << 5) | (now.getUTCSeconds() / 2)
  const dosDate =
    ((((now.getUTCFullYear() - 1980) << 4) | (now.getUTCMonth() + 1)) << 5) | now.getUTCDate()
  const answer = pptConvert(streams, {
    fieldCounter,
    dosTime,
    dosDate,
    keepLoneSurrogates: KEEP_LONE_SURROGATES,
    date: `${now.getMonth() + 1}/${now.getDate()}/${now.getFullYear()}`,
  })
  if (!answer.ok) throw thrown(answer)
  fieldCounter = answer.fieldCounter
  return { bytes: answer.zip, slideCount: answer.slideCount, warnings: answer.warnings }
}
