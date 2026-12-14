import { Editor, type EditorEvents, type Extensions } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import { EditorState, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { SourceCompositionExtension } from './source-composition'
import { mountedDocumentPresentation } from './document-presentation'

/** Tiptap's command and event APIs on a full state with a separate, bounded view. */
export class AuthoredEditor extends Editor {
  dispatchAuthored?: (transaction: Transaction) => void
  acceptAuthored?: (event: EditorEvents['transaction']) => void
  private disposed = false
  private beforeAcceptance = false

  constructor(extensions: Extensions) {
    super({ extensions: [...extensions, SourceCompositionExtension], element: null })
  }

  override get isDestroyed(): boolean {
    return this.disposed
  }

  override get isEditable(): boolean {
    // A page view can stop accepting pointer input while its layout is stale.
    // Document commands still edit the authoritative state under its permissions.
    if (this.disposed) return false
    return this.nativeMounted ? super.isEditable : this.options.editable
  }

  override destroy(): void {
    this.disposed = true
    this.dispatchAuthored = undefined
    this.acceptAuthored = undefined
    super.destroy()
  }

  override get view(): EditorView {
    const view = super.view
    if (!this.dispatchAuthored && !this.disposed) return view
    return new Proxy(view, {
      get: (target, key, receiver) => {
        if (key === 'isDestroyed') return this.disposed
        if (key === 'dispatch' && this.dispatchAuthored) return this.dispatchAuthored
        if (key === 'updateState' && this.disposed) return () => {}
        if (key !== 'state' && key !== 'updateState') {
          const body = mountedDocumentPresentation(this)
          if (body && key === 'dom') return body.dom
          if (body && Reflect.has(body.editorView, key)) return Reflect.get(body.editorView, key)
          // An opened document can have valid source state before its first
          // paper exists. A DOM lookup has no result during that interval.
          if (!this.nativeMounted && (key === 'nodeDOM' || key === 'posAtCoords')) return () => null
        }
        return Reflect.get(target, key, receiver)
      },
    })
  }

  nativeMounted = false

  /** Mount the same authoritative state, including history and stored marks.
   * Tiptap installs a new plugin configuration on mount; do that on an empty
   * body before attaching the actual state and constructing its native DOM. */
  mountNative(host: HTMLElement): void {
    if (this.nativeMounted) return
    const state = this.state
    const dispatch = this.dispatchAuthored
    const accept = this.acceptAuthored
    this.dispatchAuthored = undefined
    this.acceptAuthored = undefined
    try {
      super.view.updateState(EditorState.create({ schema: this.schema }))
      this.mount(host)
      super.view.updateState(state)
      this.nativeMounted = true
    } catch (error) {
      this.unmount()
      super.view.updateState(state)
      this.dispatchAuthored = dispatch
      this.acceptAuthored = accept
      throw error
    }
  }

  applyAuthored(transaction: Transaction): void {
    if (this.beforeAcceptance) throw new Error('Cannot dispatch from beforeTransaction')
    super.view.dispatch(transaction)
  }

  override emit<K extends keyof EditorEvents>(
    event: K,
    ...args: EditorEvents[K] extends any[] ? EditorEvents[K] : [EditorEvents[K]]
  ): this {
    if (event === 'transaction') this.acceptAuthored?.(args[0] as EditorEvents['transaction'])
    if (event !== 'beforeTransaction') return super.emit(event, ...args)
    this.beforeAcceptance = true
    try {
      return super.emit(event, ...args)
    } finally {
      this.beforeAcceptance = false
    }
  }
}

/** The same accepted transaction chain drives history, layout invalidation and save. */
export class AuthoredDocument {
  private revision = 0
  private accepting?: { transactions: Transaction[]; advanced: boolean }

  constructor(
    readonly editor: AuthoredEditor,
    doc: Node,
    private readonly publish: (transactions: readonly Transaction[]) => void,
  ) {
    // The native editor unregisters clearDocument on mount. Keep decoration
    // state here so each measurement window can project this revision's plugins.
    const plugins = editor.extensionManager.plugins.filter(
      (p) => !String(Reflect.get(p, 'key')).startsWith('clearDocument$'),
    )
    editor.view.updateState(EditorState.create({ doc, plugins }))
    editor.dispatchAuthored = (transaction) => this.dispatch(transaction)
    editor.acceptAuthored = ({ transaction, appendedTransactions }) => {
      const batch = this.accepting
      if (!batch) return
      const accepted = [transaction, ...appendedTransactions]
      batch.transactions.push(...accepted)
      if (!batch.advanced && accepted.some((tr) => tr.steps.length > 0)) {
        batch.advanced = true
        this.revision++
      }
    }
  }

  read() {
    return { state: this.editor.state, revision: this.revision }
  }

  dispatch(transaction: Transaction): readonly Transaction[] {
    if (this.editor.isDestroyed) return []
    const parent = this.accepting
    const batch = parent ?? { transactions: [], advanced: false }
    const start = batch.transactions.length
    this.accepting = batch
    try {
      this.editor.applyAuthored(transaction)
    } finally {
      this.accepting = parent
      if (!parent && batch.transactions.length) this.publish(batch.transactions)
    }
    return batch.transactions.slice(start)
  }

  destroy() {
    this.editor.destroy()
  }
}
