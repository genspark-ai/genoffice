/**
 * disposeUnit leaves the FOCUSING_* context bits of a dead editing session
 * standing (genoffice#3025 family): the cell-editor overlay and the fx-bar/drawing
 * focus are session-scoped in spirit but global in Univer's context service,
 * and a stale `true` disables the whole column-header menu group (Univer's
 * getCurrentRangeDisable$ ORs them) and keeps shortcut-gated keys alive —
 * the same staleness the focus comment below has been fighting. The rebuild
 * paths reset them alongside the focus they already restore.
 *
 * FOCUSING_UNIVER_EDITOR is not one of them: it says where the DOM focus is,
 * and Univer only writes it on a focusin. A rebuild under a focused grid (a
 * save from the keyboard) brings no focusin, so lowering it there left every
 * key gated on it — the arrows — dead until the focus moved away and back.
 */
import {
  FOCUSING_FX_BAR_EDITOR,
  FOCUSING_COMMON_DRAWINGS,
  FOCUSING_UNIVER_EDITOR,
  FOCUSING_EDITOR_BUT_HIDDEN,
  IContextService,
  IPermissionService,
} from '@univerjs/core'
import { WorkbookEditablePermission } from '@univerjs/sheets'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import type { UniverRuntime } from './univer-state'

const SESSION_SCOPED_KEYS = [
  FOCUSING_FX_BAR_EDITOR,
  FOCUSING_COMMON_DRAWINGS,
  FOCUSING_EDITOR_BUT_HIDDEN,
]

/** As Univer's layout service reads it on a focusin. */
export function isUniverEditorFocused(root: Pick<Document, 'activeElement'>): boolean {
  return (root.activeElement as HTMLElement | null)?.dataset?.uComp === 'editor'
}

export function resetStaleEditorContext(
  runtime: UniverRuntime,
  root: Pick<Document, 'activeElement'> = globalThis.document ?? { activeElement: null },
): void {
  const context = runtime.univer.__getInjector().get(IContextService)
  for (const key of SESSION_SCOPED_KEYS) {
    if (context.getContextValue(key)) context.setContextValue(key, false)
  }
  const editorFocused = isUniverEditorFocused(root)
  if (context.getContextValue(FOCUSING_UNIVER_EDITOR) !== editorFocused) {
    context.setContextValue(FOCUSING_UNIVER_EDITOR, editorFocused)
  }
}

/// A formula-bar click on a read-only workbook raises the bit with no edit
/// session to lower it; it must not outlive the read-only state (genoffice#3025).
export function installReadOnlyFormulaBarFocusRelease(runtime: UniverRuntime): {
  dispose(): void
} {
  const injector = runtime.univer.__getInjector()
  const context = injector.get(IContextService)
  const subscription = injector
    .get(IPermissionService)
    .permissionPointUpdate$.subscribe((point) => {
      if (point.value !== true || !context.getContextValue(FOCUSING_FX_BAR_EDITOR)) return
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook || point.id !== new WorkbookEditablePermission(workbook.getId()).id) return
      if (injector.get(IEditorBridgeService).isVisible().visible) return
      context.setContextValue(FOCUSING_FX_BAR_EDITOR, false)
    })
  return { dispose: () => subscription.unsubscribe() }
}
