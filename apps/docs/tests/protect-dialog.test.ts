// Protect Document dialog (Review > Protect): the dialog turns form state into
// a diff (ProtectDialogResult) — untouched sections must stay undefined, and
// removing a password-protected restriction must verify the password first.
import { describe, expect, it, onTestFinished, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { hashProtectionPassword, verifyProtectionPassword } from '@genoffice/docx-engine'
import { ProtectDialog, type ProtectDialogResult } from '../src/renderer/components/ProtectDialog'

type Props = Parameters<typeof ProtectDialog>[0]

const DEFAULTS: Omit<Props, 'onApply' | 'onCancel'> = {
  encrypted: false,
  writeProtection: null,
  protection: null,
  removePersonalInfo: false,
}

async function mount(partial: Partial<Props>) {
  const host = document.createElement('div')
  document.body.appendChild(host)
  const onApply = vi.fn<(result: ProtectDialogResult) => void>()
  const onCancel = vi.fn()
  let root: Root
  await act(async () => {
    root = createRoot(host)
    root.render(createElement(ProtectDialog, { ...DEFAULTS, onApply, onCancel, ...partial }))
  })
  const passwordInputs = () => [
    ...host.querySelectorAll<HTMLInputElement>('input[type="password"]'),
  ]
  const setValue = async (input: HTMLInputElement, value: string) => {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    await act(async () => {
      setter.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  }
  const click = async (el: Element) => {
    await act(async () => {
      ;(el as HTMLElement).click()
    })
  }
  // submit hashes/verifies passwords asynchronously (iterated SHA-512); keep
  // flushing until the expected outcome shows up instead of guessing a delay
  const submit = async (done: () => boolean) => {
    await click(host.querySelector('.btn-primary')!)
    let finished = false
    onTestFinished(() => {
      finished = true
    })
    while (!done() && !finished) {
      await act(async () => {
        await new Promise((r) => setTimeout(r, 10))
      })
    }
    expect(done()).toBe(true)
  }
  const applied = () => onApply.mock.calls.length > 0
  const errorShown = () => host.querySelector('[role="alert"]') !== null
  const ok = () => host.querySelector<HTMLButtonElement>('.btn-primary')!
  const pressEnter = async (input: HTMLInputElement) => {
    await act(async () => {
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
  }
  /** the marked fields; each must have its own message, and no message may be left over */
  const wrong = () => {
    const marked = [...host.querySelectorAll<HTMLInputElement>('input.invalid')]
    const alerts = marked.map((input) =>
      host.querySelector(`#${input.getAttribute('aria-describedby')} > [role="alert"]`),
    )
    expect(alerts).toEqual([...host.querySelectorAll('[role="alert"]')])
    return marked
  }
  const cleanup = async () => {
    await act(async () => root.unmount())
    host.remove()
  }
  return {
    host,
    onApply,
    onCancel,
    passwordInputs,
    setValue,
    click,
    submit,
    applied,
    errorShown,
    ok,
    pressEnter,
    wrong,
    cleanup,
  }
}

describe('ProtectDialog', () => {
  it('submitting untouched state yields an all-undefined diff (even when passwords exist)', async () => {
    const wp = await hashProtectionPassword('modify-pw', 1000)
    const d = await mount({ encrypted: true, writeProtection: wp })
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({})
    await d.cleanup()
  })

  it('clearing the open-password field of an encrypted document requests removal', async () => {
    const d = await mount({ encrypted: true })
    const [open, openConfirm] = d.passwordInputs()
    await d.setValue(open, '')
    await d.setValue(openConfirm, '')
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({ openPassword: null })
    await d.cleanup()
  })

  it('mismatched confirmation blocks the submit', async () => {
    const d = await mount({})
    const [open, openConfirm] = d.passwordInputs()
    await d.setValue(open, 'abc')
    await d.setValue(openConfirm, 'abd')
    expect(d.ok().disabled).toBe(true)
    await d.pressEnter(openConfirm)
    expect(d.onApply).not.toHaveBeenCalled()
    await d.cleanup()
  })

  it('marks only the confirmation of the pair that differs, with the message under it', async () => {
    const d = await mount({})
    const [open, open2, modify, modify2] = d.passwordInputs()
    expect(d.wrong()).toEqual([])
    await d.setValue(open, 'abc')
    await d.setValue(open2, 'abd')
    expect(d.wrong()).toEqual([open2])
    await d.setValue(modify, 'abc')
    await d.setValue(modify2, 'abd')
    expect(d.wrong()).toEqual([open2, modify2])
    await d.setValue(open2, 'abc')
    expect(d.wrong()).toEqual([modify2])
    expect(d.ok().disabled).toBe(true)
    await d.setValue(modify2, 'abc')
    expect(d.wrong()).toEqual([])
    expect(d.ok().disabled).toBe(false)
    await d.cleanup()
  })

  it('a confirmation still being typed is not wrong until the field is left or Enter is pressed', async () => {
    const d = await mount({})
    const [open, open2, modify] = d.passwordInputs()
    await act(async () => open.focus())
    await d.setValue(open, 'abc')
    expect(d.wrong()).toEqual([])
    expect(d.ok().disabled).toBe(true)
    await act(async () => open2.focus())
    await d.setValue(open2, 'ab')
    expect(d.wrong()).toEqual([])
    await d.pressEnter(open2)
    expect(d.wrong()).toEqual([open2])
    await d.setValue(open2, 'a')
    expect(d.wrong()).toEqual([])
    await act(async () => modify.focus())
    expect(d.wrong()).toEqual([open2])
    await d.cleanup()
  })

  it('pressing the disabled OK shows what is wrong', async () => {
    const d = await mount({})
    const [open, open2] = d.passwordInputs()
    await act(async () => open.focus())
    await d.setValue(open, 'abc')
    expect(d.wrong()).toEqual([])
    await act(async () => {
      d.ok().dispatchEvent(new Event('pointerdown', { bubbles: true }))
    })
    expect(d.wrong()).toEqual([open2])
    await d.cleanup()
  })

  it('replacing an existing password marks its confirmation once the pair is left', async () => {
    const d = await mount({ encrypted: true })
    const [open, open2, modify] = d.passwordInputs()
    await act(async () => open.focus())
    await d.setValue(open, 'new')
    expect(d.wrong()).toEqual([])
    await act(async () => modify.focus())
    expect(d.wrong()).toEqual([open2])
    await d.cleanup()
  })

  it('keeps the room of every message while nothing is wrong', async () => {
    const d = await mount({})
    const slots = [...d.host.querySelectorAll('.protect-error')]
    expect(slots.map((s) => s.id)).toEqual(['protect-open-error', 'protect-modify-error'])
    for (const slot of slots) {
      expect(slot.querySelector('[aria-hidden="true"]')!.textContent).toBeTruthy()
      expect(slot.previousElementSibling!.querySelector('input')).toBeTruthy()
    }
    await d.cleanup()
  })

  it('setting a modify password produces verifiable writeProtection credentials', async () => {
    const d = await mount({})
    const [, , modify, modifyConfirm] = d.passwordInputs()
    await d.setValue(modify, 'to-modify')
    await d.setValue(modifyConfirm, 'to-modify')
    await d.submit(d.applied)
    const result = d.onApply.mock.calls[0][0]
    expect(result.openPassword).toBeUndefined()
    expect(result.writeProtection?.hash).toBeTruthy()
    expect(await verifyProtectionPassword('to-modify', result.writeProtection!)).toBe(true)
    await d.cleanup()
  })

  it('enabling a comments restriction without password enforces mode only', async () => {
    const d = await mount({})
    const [enable] = d.host.querySelectorAll('input[type="checkbox"]')
    await d.click(enable)
    const radios = d.host.querySelectorAll('input[type="radio"]')
    await d.click(radios[1]) // trackedChanges, comments, readOnly, forms
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({
      protection: { edit: 'comments', enforced: true },
    })
    await d.cleanup()
  })

  it('Sections… follows the Forms mode and reports the sections that changed', async () => {
    const d = await mount({ sectionsProtected: [true, true, false] })
    const sectionsButton = () => d.host.querySelector<HTMLButtonElement>('.protect-sections')!
    expect(sectionsButton().disabled).toBe(true)
    const [enable] = d.host.querySelectorAll('input[type="checkbox"]')
    await d.click(enable)
    expect(sectionsButton().disabled).toBe(true)
    await d.click(d.host.querySelectorAll('input[type="radio"]')[3])
    expect(sectionsButton().disabled).toBe(false)
    await d.click(sectionsButton())
    const boxes = () => [
      ...d.host.querySelectorAll<HTMLInputElement>('.protect-sections-dialog input'),
    ]
    expect(boxes().map((b) => b.checked)).toEqual([true, true, false])
    // Cancel keeps the list as it was
    await d.click(boxes()[0])
    await d.click(d.host.querySelector('.protect-sections-dialog .modal-actions button')!)
    await d.click(sectionsButton())
    expect(boxes().map((b) => b.checked)).toEqual([true, true, false])
    await d.click(boxes()[1])
    await d.click(d.host.querySelector('.protect-sections-dialog .btn-primary')!)
    expect(d.host.querySelector('.protect-sections-dialog')).toBeNull()
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({
      protection: { edit: 'forms', enforced: true },
      sectionsProtected: [true, false, false],
    })
    await d.cleanup()
  })

  it('a forms protection that starts reports its sections even when the list was left alone', async () => {
    const d = await mount({ sectionsProtected: [true, true] })
    const [enable] = d.host.querySelectorAll('input[type="checkbox"]')
    await d.click(enable)
    await d.click(d.host.querySelectorAll('input[type="radio"]')[3])
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({
      protection: { edit: 'forms', enforced: true },
      sectionsProtected: [true, true],
    })
    await d.cleanup()
  })

  it('changing the sections of a password-protected forms restriction takes the password', async () => {
    const creds = await hashProtectionPassword('lock-pw', 1000)
    const protection = { edit: 'forms', enforced: true, ...creds }
    const d = await mount({ protection, sectionsProtected: [true, true] })
    await d.click(d.host.querySelector('.protect-sections')!)
    await d.click(d.host.querySelector('.protect-sections-dialog input')!)
    await d.click(d.host.querySelector('.protect-sections-dialog .btn-primary')!)
    await d.submit(d.errorShown)
    expect(d.onApply).not.toHaveBeenCalled()
    const unlock = d.passwordInputs().at(-1)!
    await d.setValue(unlock, 'lock-pw')
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({
      protection,
      sectionsProtected: [false, true],
    })
    await d.cleanup()
  })

  it('removing a password-protected restriction requires the correct password', async () => {
    const creds = await hashProtectionPassword('lock-pw', 1000)
    const d = await mount({ protection: { edit: 'readOnly', enforced: true, ...creds } })
    const [enable] = d.host.querySelectorAll('input[type="checkbox"]')
    await d.click(enable) // uncheck → unlock-password field appears
    const unlock = d.passwordInputs().at(-1)!
    await d.setValue(unlock, 'wrong')
    await d.submit(d.errorShown)
    expect(d.wrong()).toEqual([unlock])
    expect(d.onApply).not.toHaveBeenCalled()

    await d.setValue(d.passwordInputs().at(-1)!, 'lock-pw')
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({ protection: null })
    await d.cleanup()
  })

  it('changing only the mode of an unlocked restriction keeps the existing hash', async () => {
    const creds = await hashProtectionPassword('lock-pw', 1000)
    const d = await mount({ protection: { edit: 'readOnly', enforced: true, ...creds } })
    const radios = d.host.querySelectorAll('input[type="radio"]')
    await d.click(radios[0]) // switch readOnly → trackedChanges
    await d.setValue(d.passwordInputs().at(-1)!, 'lock-pw')
    await d.submit(d.applied)
    const result = d.onApply.mock.calls[0][0]
    expect(result.protection).toMatchObject({ edit: 'trackedChanges', enforced: true })
    expect(result.protection?.hash).toBe(creds.hash)
    await d.cleanup()
  })

  it('toggling privacy reports only the privacy change', async () => {
    const d = await mount({})
    const checkboxes = d.host.querySelectorAll('input[type="checkbox"]')
    await d.click(checkboxes[checkboxes.length - 1])
    await d.submit(d.applied)
    expect(d.onApply).toHaveBeenCalledWith({ removePersonalInfo: true })
    await d.cleanup()
  })
})
