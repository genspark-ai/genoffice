import './core-ops'
import './text-ops'
import './element-ops'
import './insert-ops'
import './smartart-ops'
import './smartart-picture-ops'
import './table-ops'
import './slide-ops'
import './arrange-ops'
import './animation-ops'
import './equation-ops'
import './merge-ops'
import './connector-ops'
import './action-ops'
import './properties-ops'
import './narration-ops'
export {
  patchAppContentsXml,
  readDeckContents,
  readDeckProperties,
  type DeckContents,
  type DeckProperties,
} from './properties-ops'
export { listSlideAnimations, type AnimationEntry } from './animation-ops'
export {
  narrationRefs,
  narrationScriptOp,
  readNarrationScript,
  slideNarrationScript,
  unvoiceNarrationScript,
  NARRATION_TAIL_MS,
  type NarrationScriptRef,
  type NarrationSentenceRef,
} from './narration-ops'
export { equationLatex, equationRun } from '../equation-run'
export { runTxn, type TxnRequest, type TxnResult, type OpFailure } from './executor'
export { normalizeLengthUnits, parseLength } from './units'
export {
  elementDurableId,
  GuidedError,
  opNames,
  register,
  resolveGroupChildId,
  slideDurableId,
  type Op,
  type OpRecord,
  type OpTarget,
} from './registry'
