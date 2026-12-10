/**
 * disposeUnit leaves the FOCUSING_* context bits of a dead editing session
 * standing (genoffice#3025 family): the cell-editor overlay and the fx-bar/drawing
 * focus are session-scoped in spirit but global in Univer's context service,
 * and a stale `true` disables the whole column-header menu group (Univer's
 * getCurrentRangeDisable$ ORs them) and keeps shortcut-gated keys alive —
 * the same staleness the focus comment below has been fighting. The rebuild
 * paths reset them alongside the focus they already restore.
 */
import {
  FOCUSING_FX_BAR_EDITOR,
  FOCUSING_COMMON_DRAWINGS,
  FOCUSING_UNIVER_EDITOR,
  FOCUSING_EDITOR_BUT_HIDDEN,
  IContextService,
} from '@univerjs/core'
import type { UniverRuntime } from './univer-state'

const SESSION_SCOPED_KEYS = [
  FOCUSING_FX_BAR_EDITOR,
  FOCUSING_COMMON_DRAWINGS,
  FOCUSING_UNIVER_EDITOR,
  FOCUSING_EDITOR_BUT_HIDDEN,
]

export function resetStaleEditorContext(runtime: UniverRuntime): void {
  const context = runtime.univer.__getInjector().get(IContextService)
  for (const key of SESSION_SCOPED_KEYS) {
    if (context.getContextValue(key)) context.setContextValue(key, false)
  }
}
