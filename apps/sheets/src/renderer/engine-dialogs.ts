import type { IConfirmService } from '@univerjs/core'
import { createElement, isValidElement } from 'react'

import { EngineSortChoice, EXTEND_SORT } from './EngineSortChoice'

/// The one card the spreadsheet engine draws all of its boxes on, see dialogs-engine.css.
const CARD = '[role="dialog"].univer-max-w-lg'
const BACKDROP = '.univer-fixed.univer-inset-0'

/// Makes the engine's boxes behave like ours: a press outside does not close them, and a box
/// opens with its primary button focused. One with a text field keeps the focus in the field.
/// Everything else (Escape, Tab staying inside) is the engine's own.
export function installEngineDialogs(target: Window = window): () => void {
  const keepOpen = (event: Event): void => {
    if (!(event.target instanceof Element) || !event.target.matches(BACKDROP)) return
    event.stopPropagation()
    // the press would also take the focus out of the box
    if (event.type === 'mousedown') event.preventDefault()
  }
  // sent by the engine's focus trap to the card, before it picks the first control itself
  const focusPrimary = (event: Event): void => {
    const card = event.target
    if (!(card instanceof HTMLElement) || !card.matches(CARD)) return
    if (card.querySelector('[data-u-comp="input"]')) return
    const primary = card.querySelector<HTMLElement>('[data-u-comp="button"].univer-bg-primary-600')
    if (!primary) return
    event.preventDefault()
    primary.focus()
  }
  const listeners: readonly [string, (event: Event) => void][] = [
    ['pointerdown', keepOpen],
    ['mousedown', keepOpen],
    ['focusScope.autoFocusOnMount', focusPrimary],
  ]
  for (const [type, listener] of listeners) target.addEventListener(type, listener, true)
  return () => {
    for (const [type, listener] of listeners) target.removeEventListener(type, listener, true)
  }
}

/// The engine's boxes that only tell something, by their ids.
const NOTICES: ReadonlySet<string> = new Set([
  'sheetNameEmptyAlert',
  'sheetNameSpecCharAlert',
  'sheetNameRepeatAlert',
  'sort-range-check-error',
  'sheet.confirm.hide-row',
  'sheet.confirm.hide-col',
  'sheet.confirm.remove-row',
  'sheet.confirm.remove-col',
])
/// Two boxes share these ids: "not while filtered" names no Cancel, "splits a merged cell" does.
const FILTER_NOTICE = /^sheet\.command\.(insert|delete)-range-move-\w+-confirm$/

interface BoxOptions {
  readonly id: string
  readonly cancelText?: string
  readonly closable?: boolean
  readonly children?: { readonly title?: unknown }
  readonly onClose?: () => void
  readonly onConfirm?: () => void
}

const isNotice = ({ id, cancelText }: BoxOptions): boolean =>
  NOTICES.has(id) || (cancelText === undefined && FILTER_NOTICE.test(id))

/// The engine's question before its own Custom Sort: the selection alone, or with the data around.
const SORT_QUESTION = 'extend-sort-range-dialog'
const SORT_WORDS = 'sheets-sort-ui.dialog.sort-reminder'

/// Where the words of the engine's boxes come from, in the language it runs in.
interface EngineWords {
  t(key: string): string
}

/// Opens the sort question on "extend", as Excel's Sort Warning and ours do; the engine opens it
/// on "keep", which sorts a column away from its rows on a plain OK. The engine keeps the answer
/// through the `onChange` of the box's content: that is told "extend" before the box shows, and
/// handed to our choice, which stands in for the content. A box of another make is left alone.
function extendSortFirst(options: BoxOptions, words: EngineWords): BoxOptions {
  const content = options.children?.title
  if (options.id !== SORT_QUESTION || !isValidElement<{ onChange?: unknown }>(content)) {
    return options
  }
  const { onChange } = content.props
  if (typeof onChange !== 'function') return options
  const answer = onChange as (answer: string) => void
  answer(EXTEND_SORT)
  return {
    ...options,
    children: {
      ...options.children,
      title: createElement(EngineSortChoice, {
        text: words.t(`${SORT_WORDS}-desc`),
        extend: words.t(`${SORT_WORDS}-ext`),
        keep: words.t(`${SORT_WORDS}-no`),
        onChange: answer,
      }),
    },
  }
}

/// What the engine's boxes get as they open. Those that only tell something get OK alone, and
/// Escape then answers like OK: the filter box takes any other answer as "go on" and would open
/// once more for every hidden row. The sort question opens on "extend".
export function installEngineConfirms(service: IConfirmService, words: EngineWords): void {
  // The injector hands out a proxy that keeps the first `open` it is asked for, so the engine's
  // own one is taken from the class when a box opens, never read from the proxy here.
  service.open = function (this: IConfirmService, params) {
    const options = params as BoxOptions
    const { open } = Object.getPrototypeOf(this) as IConfirmService
    return open.call(
      this,
      isNotice(options)
        ? { ...options, closable: false, onClose: options.onConfirm }
        : extendSortFirst(options, words),
    )
  }
}
