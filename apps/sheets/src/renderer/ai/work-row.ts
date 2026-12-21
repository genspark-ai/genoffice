interface WorkEntry {
  readonly text: string
  readonly tools: readonly { readonly running?: boolean }[]
}

/** the last reply is still working: no answer yet, or a step running after the model said something first */
export function workRowRunning(busy: boolean, isLast: boolean, entry: WorkEntry): boolean {
  return busy && isLast && (!entry.text || entry.tools.some((step) => step.running))
}
