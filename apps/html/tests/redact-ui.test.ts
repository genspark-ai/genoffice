import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { SourceEditor, type SourceEditorHandle } from '../src/renderer/source/SourceEditor'
import { RedactDialog } from '../src/renderer/components/RedactDialog'
import { REDACT_LABELS } from '@genoffice/ui'
import { createHtmlSkillCore, type HtmlDocAccess } from '../src/renderer/ai/tools'
import { createDocumentSkill } from '../src/renderer/ai/html-skill'
import { labelsInSource } from '../src/renderer/ai/redact'
import { compileOps } from '../src/renderer/document/ops'
import { buildParseMap } from '../src/renderer/document/parse-map'
import { applyPatches } from '../src/renderer/document/patch'
import { redactMarkPlan } from '../src/renderer/document/redact-edit'
import { t } from '../src/renderer/i18n/locale'

/**
 * The reader-facing surface: a right-click menu in the source pane, and the dialog
 * that asks what a withheld span stands for.
 *
 * Both are the half of the feature a reader touches, and both have one job that
 * cannot be faked by "the component rendered" — the menu must hand over the exact
 * range and the exact text that were selected, and the dialog must hand back the
 * label the reader typed. A menu wired to a stale selection, or a dialog that
 * confirms the default instead of the edit, passes a render check and fails here.
 */

beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
const cleanups: Array<() => void> = []
afterEach(() => {
  cleanups.splice(0).forEach((cleanup) => cleanup())
  vi.unstubAllGlobals()
})

function mount(element: React.ReactElement): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root: Root = createRoot(container)
  act(() => root.render(element))
  cleanups.push(() => {
    act(() => root.unmount())
    container.remove()
  })
  return container
}

/** type into a controlled input the way a person does: the value setter, then the event */
function type(input: HTMLInputElement, value: string) {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set
  setter?.call(input, value)
  act(() => {
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

const SECRET = '13800138000'
const HTML = `<p>Call ${SECRET} now</p>`
const FROM = HTML.indexOf(SECRET)
const TO = FROM + SECRET.length

/** the source pane with a real CodeMirror behind it, and the handle that reads it */
function mountEditor(onRedact: (range: { from: number; to: number; text: string }) => void) {
  const ref = { current: null as SourceEditorHandle | null }
  const container = mount(
    createElement(SourceEditor, {
      ref,
      className: 'source-editor',
      initialText: HTML,
      onChange: () => {},
      onCursor: () => {},
      onRedact,
    }),
  )
  return { container, ref, editor: container.querySelector('.source-editor') as HTMLElement }
}

/** right-click the editor; returns the event so a test can see whether we suppressed it */
function rightClick(editor: HTMLElement) {
  const event = new MouseEvent('contextmenu', {
    bubbles: true,
    cancelable: true,
    clientX: 12,
    clientY: 20,
  })
  act(() => {
    editor.dispatchEvent(event)
  })
  return event
}

const item = (container: HTMLElement) => container.querySelector('.source-ctx-item')

describe('the source pane context menu', () => {
  it('offers the command over a selection and hands over that exact range and text', () => {
    const onRedact = vi.fn()
    const { container, ref, editor } = mountEditor(onRedact)
    act(() => ref.current?.revealRange(FROM, TO, false))
    const event = rightClick(editor)

    // the browser's own menu must not also open over ours
    expect(event.defaultPrevented).toBe(true)
    const button = item(container) as HTMLButtonElement | null
    expect(button).not.toBeNull()
    expect(button?.textContent).toBe(t('redactMenuLabel'))
    act(() => button?.click())
    expect(onRedact).toHaveBeenCalledWith({ from: FROM, to: TO, text: SECRET })
    // and the menu is gone, so the next right-click starts from a clean state
    expect(item(container)).toBeNull()
  })

  it('says nothing on a bare caret, and leaves the native menu alone', () => {
    const onRedact = vi.fn()
    const { container, editor } = mountEditor(onRedact)
    // the editor is really there: a component that failed to mount would also
    // have no item, and this assertion is what tells the two apart
    expect(container.querySelector('.cm-editor')).not.toBeNull()
    expect(ref0SelectionIsEmpty(container)).toBe(true)

    const event = rightClick(editor)
    expect(item(container)).toBeNull()
    expect(event.defaultPrevented).toBe(false)
    expect(onRedact).not.toHaveBeenCalled()
  })

  it('closes on Escape without claiming the selection', () => {
    const onRedact = vi.fn()
    const { container, ref, editor } = mountEditor(onRedact)
    act(() => ref.current?.revealRange(FROM, TO, false))
    rightClick(editor)
    expect(item(container)).not.toBeNull()

    act(() => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(item(container)).toBeNull()
    expect(onRedact).not.toHaveBeenCalled()
  })
})

/** the freshly mounted editor has an empty selection — the state the caret case needs */
function ref0SelectionIsEmpty(container: HTMLElement): boolean {
  return container.querySelectorAll('.cm-selectionBackground').length === 0
}

describe('the redact dialog', () => {
  function open(usedLabels: string[] = []) {
    const onSubmit = vi.fn()
    const onCancel = vi.fn()
    const container = mount(
      createElement(RedactDialog, { selection: SECRET, usedLabels, onSubmit, onCancel }),
    )
    const input = container.querySelector('input') as HTMLInputElement
    return {
      container,
      input,
      onSubmit,
      onCancel,
      preview: () => container.querySelector('.redact-dialog-preview')?.textContent,
      confirm: () => container.querySelector('.modal-actions .btn-primary') as HTMLButtonElement,
      cancel: () => container.querySelector('.modal-actions button') as HTMLButtonElement,
    }
  }

  it('shows the selection, and offers a name that has none of it', () => {
    const d = open(['client phone'])
    const name = `${REDACT_LABELS.zh.defaultName} 1`
    expect(d.input.value).toBe(name)
    expect(d.container.querySelector('.redact-dialog-selection')?.textContent).toBe(SECRET)
    expect(d.preview()).toBe(`{{${name}}}`)
  })

  it('previews the edit, not the default, and confirms the sanitized label on Enter', () => {
    const d = open()
    // a label the sanitizer has to work on, so confirming the raw field value
    // instead of the sanitized one cannot pass unnoticed
    type(d.input, '  <> client   phone  ')
    expect(d.preview()).toBe('{{client phone}}')
    act(() => {
      d.input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(d.onSubmit).toHaveBeenCalledWith('client phone')
  })

  it('cancels on Escape and submits nothing', () => {
    const d = open()
    type(d.input, 'client phone')
    act(() => {
      d.input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(d.onCancel).toHaveBeenCalledTimes(1)
    expect(d.onSubmit).not.toHaveBeenCalled()
  })

  it('stays open on a press outside it', () => {
    const d = open()
    act(() => (d.container.querySelector('.modal-backdrop') as HTMLElement).click())
    expect(d.onCancel).not.toHaveBeenCalled()
  })

  it('refuses a label that sanitizes to nothing, and accepts one that does', () => {
    const d = open()
    // the assertion has to tell the two states apart, so both are checked
    expect(d.confirm().disabled).toBe(false)
    type(d.input, '<>')
    expect(d.confirm().disabled).toBe(true)
    type(d.input, '<>phone')
    expect(d.confirm().disabled).toBe(false)
    expect(d.preview()).toBe('{{phone}}')
  })

  it('keeps a bare button click equivalent to Enter', () => {
    const d = open()
    type(d.input, 'client phone')
    act(() => d.confirm().click())
    expect(d.onSubmit).toHaveBeenCalledWith('client phone')
  })

  it('cancels from the cancel button without submitting', () => {
    const d = open()
    act(() => d.cancel().click())
    expect(d.onCancel).toHaveBeenCalledTimes(1)
    expect(d.onSubmit).not.toHaveBeenCalled()
  })
})

describe('hiding under the default name', () => {
  const NAME = REDACT_LABELS.zh.defaultName
  const mapOf = (html: string) => buildParseMap(html, 1, null)

  /** open the dialog over the words, press Hide as it stands, return the new source */
  function hideAsOffered(html: string, words: string): string {
    const from = html.indexOf(words)
    let out = ''
    const container = mount(
      createElement(RedactDialog, {
        selection: words,
        usedLabels: labelsInSource(html, mapOf(html)),
        onSubmit: (label) => {
          const plan = redactMarkPlan(html, mapOf(html), from, from + words.length, label)!
          const { patches } = compileOps(html, mapOf(html), plan.ops)
          out = applyPatches(html, [...patches, ...plan.patches])
        },
        onCancel: () => {},
      }),
    )
    act(() => container.querySelector<HTMLButtonElement>('.btn-primary')!.click())
    return out
  }

  function sentToModel(html: string): string {
    const access = {
      getText: () => html,
      getVersion: () => 1,
      getMap: () => mapOf(html),
      getLastManualVersion: () => 0,
      getFilePath: () => '/tmp/page.html',
      getSelectedSid: () => null,
    } as unknown as HtmlDocAccess
    return createHtmlSkillCore(access).buildContext() + createDocumentSkill(access).systemPrompt
  }

  it('sends the model the names only, a new one for each place, in text and in script', () => {
    // the source is the file, so this is also what a save and a reopen give
    const once = hideAsOffered(`${HTML}<script>const k = "sk-1234"</script>`, SECRET)
    const twice = hideAsOffered(once, 'sk-1234')
    expect(labelsInSource(twice, mapOf(twice))).toEqual([`${NAME} 1`, `${NAME} 2`])
    const sent = sentToModel(twice)
    expect(sent).not.toContain(SECRET)
    expect(sent).not.toContain('sk-1234')
    expect(sent).toContain(`{{${NAME} 1}}`)
    expect(sent).toContain(`{{${NAME} 2}}`)
  })

  it('counts a mark that lies inside another one', () => {
    const html = `<div data-gx-redact="a"><p data-gx-redact="${NAME} 3">x</p></div><p>Call me</p>`
    expect(hideAsOffered(html, 'Call')).toContain(`"${NAME} 4"`)
  })
})
