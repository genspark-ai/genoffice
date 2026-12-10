/**
 * Runs writes to the live editor's node DOM with ProseMirror's observer off.
 * An attribute it sees change on a node reads as an edit: the node's range is
 * parsed back from the DOM and replaces that part of the document.
 */
type EditorRoot = Element & {
  editor?: { view?: { domObserver?: { stop(): void; start(): void } } }
}

export function unobserved<T>(inside: Element | null | undefined, write: () => T): T {
  let root: EditorRoot | null = inside ?? null
  while (root && !root.editor) root = root.parentElement
  const obs = root?.editor?.view?.domObserver
  obs?.stop()
  try {
    return write()
  } finally {
    obs?.start()
  }
}
