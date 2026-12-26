import type { IFunctionInfo } from '@univerjs/engine-formula'
import { useEffect, useMemo, useState } from 'react'

import { loadHistory, pushHistory } from './find-replace-session'
import {
  DEFAULT_RECENT_FUNCTIONS,
  findFunctionCallAtCaret,
  finishedFormula,
  RECENT_FUNCTIONS_KEY,
} from './function-arguments'
import type { FunctionArgumentsHost, FunctionTarget } from './function-arguments-runtime'
import { useInputError } from './error-slot'
import { FunctionArgumentsDialog } from './FunctionArgumentsDialog'
import type { FunctionSpec } from './function-catalog'
import { InsertFunctionDialog, useFunctionCatalog } from './InsertFunctionDialog'

/// Excel's two-step Insert Function: the catalog, then Function Arguments.
/// Opened over a formula whose caret sits inside a call (the fx button on
/// `=SUM(A1:A3)`), the first step is skipped and that call is edited.

export function InsertFunctionFlow({
  functions,
  target,
  initialCategory,
  host,
  onClose,
}: {
  readonly functions: readonly IFunctionInfo[]
  readonly target: FunctionTarget
  readonly initialCategory: string
  readonly host: FunctionArgumentsHost
  readonly onClose: () => void
}): React.JSX.Element {
  const catalog = useFunctionCatalog(functions)
  const span = useMemo(
    () => (target.formula === '' ? null : findFunctionCallAtCaret(target.formula, target.caret)),
    [target],
  )
  const [recent, setRecent] = useState(() => {
    const stored = loadHistory(globalThis.localStorage, RECENT_FUNCTIONS_KEY)
    return stored.length > 0 ? stored : [...DEFAULT_RECENT_FUNCTIONS]
  })
  const [picked, setPicked] = useState<FunctionSpec | null>(() =>
    span ? (catalog.find((spec) => spec.name === span.name) ?? null) : null,
  )
  /// the arguments as typed so far, for the target cell's live preview; null
  /// until the dialog reports its starting arguments, so an existing call is
  /// not drawn with its arguments stripped in between
  const [liveArgs, setLiveArgs] = useState<readonly string[] | null>(null)
  const [error, setError] = useInputError<string>([picked?.name, liveArgs])

  // The target cell shows the formula being built (genoffice#3172): `=` (or the formula
  // being edited) while the catalog is open, then the call as it is filled in.
  // Drawn only; OK writes it, Cancel and closing drop it.
  const previewFormula =
    picked && liveArgs
      ? finishedFormula(target, span, picked.name, liveArgs)
      : target.formula || '='
  useEffect(() => {
    host.preview(target, previewFormula)
  }, [host, target, previewFormula])
  useEffect(() => () => host.preview(target, null), [host, target])

  const close = (): void => {
    host.cancel(target)
    onClose()
  }

  if (!picked) {
    return (
      <InsertFunctionDialog
        targetLabel={target.label}
        catalog={catalog}
        recent={recent}
        initialCategory={initialCategory}
        onPick={setPicked}
        onClose={close}
      />
    )
  }
  const initialArgs = span?.name === picked.name ? span.args : []
  return (
    <FunctionArgumentsDialog
      spec={picked}
      target={target}
      initialArgs={initialArgs}
      host={host}
      error={error}
      onCancel={close}
      onArgsChange={setLiveArgs}
      onOk={(args) => {
        const failure = host.write(target, finishedFormula(target, span, picked.name, args))
        setError(failure)
        // the write cleared the preview; the dialog stays open, so draw it again
        if (failure !== null) return host.preview(target, previewFormula)
        setRecent(pushHistory(globalThis.localStorage, RECENT_FUNCTIONS_KEY, picked.name))
        onClose()
      }}
    />
  )
}
