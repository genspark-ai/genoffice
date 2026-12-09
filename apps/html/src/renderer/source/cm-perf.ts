import {
  Compartment,
  RangeSetBuilder,
  StateEffect,
  StateField,
  type Extension,
  type Text,
} from '@codemirror/state'
import { Decoration, EditorView, WidgetType, type DecorationSet } from '@codemirror/view'
import {
  HighlightStyle,
  bracketMatching,
  foldGutter,
  indentOnInput,
  syntaxHighlighting,
} from '@codemirror/language'
import { highlightSelectionMatches } from '@codemirror/search'
import { html } from '@codemirror/lang-html'
import { t } from '../i18n/locale'

export const CM_LARGE_DOC_BYTES = 300_000

const BASE64_MARKER = ';base64,'
const MIN_BASE64_PAYLOAD_LEN = 256
const MIN_BASE64_LINE_LEN = MIN_BASE64_PAYLOAD_LEN + BASE64_MARKER.length

export const refreshBase64Decorations = StateEffect.define<null>()

function isBase64Code(code: number): boolean {
  return (
    (code >= 65 && code <= 90) ||
    (code >= 97 && code <= 122) ||
    (code >= 48 && code <= 57) ||
    code === 43 ||
    code === 47 ||
    code === 61
  )
}

function formatByteSize(charCount: number): string {
  const approxBytes = Math.round((charCount * 3) / 4)
  if (approxBytes >= 1024 * 1024) return `${(approxBytes / (1024 * 1024)).toFixed(1)} MB`
  return `${Math.max(1, Math.round(approxBytes / 1024))} KB`
}

class Base64Widget extends WidgetType {
  constructor(
    readonly len: number,
    readonly badgeText: string,
    readonly tooltipText: string,
  ) {
    super()
  }

  eq(other: Base64Widget): boolean {
    return (
      other.len === this.len &&
      other.badgeText === this.badgeText &&
      other.tooltipText === this.tooltipText
    )
  }

  toDOM(): HTMLElement {
    const span = document.createElement('span')
    span.className = 'cm-base64-badge'
    span.title = this.tooltipText
    span.textContent = this.badgeText
    return span
  }

  ignoreEvent(): boolean {
    return false
  }
}

function buildBase64Decorations(doc: Text): DecorationSet {
  const builder = new RangeSetBuilder<Decoration>()
  let offset = 0
  const iter = doc.iterLines()
  while (!iter.next().done) {
    const line = iter.value
    if (line.length >= MIN_BASE64_LINE_LEN) {
      let searchAt = 0
      while (searchAt < line.length) {
        const idx = line.indexOf(BASE64_MARKER, searchAt)
        if (idx === -1) break
        const start = idx + BASE64_MARKER.length
        let end = start
        while (end < line.length && isBase64Code(line.charCodeAt(end))) {
          end++
        }
        const len = end - start
        if (len >= MIN_BASE64_PAYLOAD_LEN) {
          const size = formatByteSize(len)
          builder.add(
            offset + start,
            offset + end,
            Decoration.replace({
              widget: new Base64Widget(
                len,
                t('base64Badge', { size }),
                t('base64Tooltip', { size }),
              ),
              inclusive: false,
            }),
          )
        }
        searchAt = Math.max(start + 1, end)
      }
    }
    offset += line.length + 1
  }
  return builder.finish()
}

export const base64Decorations = StateField.define<DecorationSet>({
  create: (state) => buildBase64Decorations(state.doc),
  update(deco, tr) {
    if (tr.effects.some((e) => e.is(refreshBase64Decorations))) {
      return buildBase64Decorations(tr.newDoc)
    }
    if (!tr.docChanged) return deco
    let needsRescan = false
    tr.changes.iterChangedRanges((fromA, toA, fromB, toB) => {
      if (needsRescan) return
      if (deco.size > 0) {
        const oldStart = tr.startState.doc.lineAt(fromA).from
        const oldEnd = tr.startState.doc.lineAt(toA).to
        deco.between(oldStart, oldEnd, () => {
          needsRescan = true
          return false
        })
        if (needsRescan) return
      }
      const startLine = tr.newDoc.lineAt(fromB).number
      const endLine = tr.newDoc.lineAt(toB).number
      for (let ln = startLine; ln <= endLine; ln++) {
        const line = tr.newDoc.line(ln)
        if (line.length >= MIN_BASE64_LINE_LEN || line.text.includes(BASE64_MARKER)) {
          needsRescan = true
          break
        }
      }
    })
    if (needsRescan) return buildBase64Decorations(tr.newDoc)
    return deco.map(tr.changes)
  },
  provide: (f) => EditorView.decorations.from(f),
})

export function base64FoldExtension(): Extension {
  return [
    base64Decorations,
    EditorView.atomicRanges.of((view) => view.state.field(base64Decorations)),
  ]
}

export interface ModeCompartments {
  visible: Compartment
  fullMode: Compartment
  highlight: HighlightStyle
  currentVisible: boolean
  currentLarge: boolean
}

export function createModeCompartments(
  highlight: HighlightStyle,
  initialVisible: boolean,
  initialLarge: boolean,
): ModeCompartments {
  return {
    visible: new Compartment(),
    fullMode: new Compartment(),
    highlight,
    currentVisible: initialVisible,
    currentLarge: initialLarge,
  }
}

export function visibleExtensionFor(visible: boolean): Extension {
  return visible ? [EditorView.lineWrapping, base64FoldExtension()] : []
}

export function fullModeExtensionFor(
  highlight: HighlightStyle,
  visible: boolean,
  large: boolean,
): Extension {
  if (!visible || large) return []
  return [
    html(),
    syntaxHighlighting(highlight),
    foldGutter(),
    bracketMatching(),
    highlightSelectionMatches(),
    indentOnInput(),
  ]
}

export function reconfigureEditorMode(
  view: EditorView,
  compartments: ModeCompartments,
  next: { visible: boolean; large: boolean },
): void {
  const effects = []
  const prevFull = compartments.currentVisible && !compartments.currentLarge
  const nextFull = next.visible && !next.large
  if (next.visible !== compartments.currentVisible) {
    effects.push(compartments.visible.reconfigure(visibleExtensionFor(next.visible)))
  }
  if (nextFull !== prevFull) {
    effects.push(
      compartments.fullMode.reconfigure(
        fullModeExtensionFor(compartments.highlight, next.visible, next.large),
      ),
    )
  }
  compartments.currentVisible = next.visible
  compartments.currentLarge = next.large
  if (effects.length > 0) view.dispatch({ effects })
}
