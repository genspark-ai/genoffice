import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { ImageHostDialog } from '../src/renderer/components/ImageHostDialog'
import { t } from '../src/renderer/i18n/locale'
import { strings } from '../src/renderer/i18n/strings'
import type { ImageHostConfig, ImageHostKeyStorage, ImageHostSaveResult } from '../src/shared/ipc'

let root: Root
let host: HTMLElement
const setImageHost = vi.fn()
const onClose = vi.fn()

const SAVED: ImageHostSaveResult = { ok: true, usable: true, storage: 'encrypted' }

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  setImageHost.mockReset().mockResolvedValue(SAVED)
  onClose.mockReset()
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

async function open(saved: ImageHostConfig | null, storage: ImageHostKeyStorage = 'encrypted') {
  const state = { config: saved, usable: storage !== 'unreadable', storage }
  Object.assign(window, { markdownApi: { getImageHost: async () => state, setImageHost } })
  await act(async () => root.render(createElement(ImageHostDialog, { onClose, onSaved() {} })))
  return [...host.querySelectorAll('input')]
}

const type = (input: HTMLInputElement, value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
const focus = (el: HTMLElement) => act(() => el.focus())
const enter = (input: HTMLInputElement) =>
  act(async () => {
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
  })
const save = () => host.querySelector<HTMLButtonElement>('.btn-primary')!
const message = () => host.querySelector('[role="alert"]')?.textContent ?? ''
/** the field a message stands under, and that names it as its description */
const toldField = () => {
  const alert = host.querySelector('[role="alert"]')
  const input = alert?.previousElementSibling?.querySelector('input')
  return input?.getAttribute('aria-describedby') === alert?.id ? input : null
}
const wrong = () =>
  [...host.querySelectorAll('input')].filter((i) => i.getAttribute('aria-invalid') === 'true')

const S3: ImageHostConfig = {
  kind: 's3',
  endpoint: 'https://host.example',
  bucket: 'pics',
  accessKeyId: 'AK',
  secretAccessKey: 'SK',
}

it('saves only once every required field is filled', async () => {
  const [token, , repo] = await open({ kind: 'github', owner: 'me' })
  type(token!, 'secret')
  await enter(token!)
  expect(setImageHost).not.toHaveBeenCalled()
  type(repo!, 'pics')
  await enter(token!)
  expect(setImageHost).toHaveBeenCalledWith(
    expect.objectContaining({ kind: 'github', token: 'secret', owner: 'me', repo: 'pics' }),
  )
  expect(onClose).toHaveBeenCalledTimes(1)
})

it('tells what is wrong with the endpoint once the field is left', async () => {
  const [endpoint, region] = await open(S3)
  focus(endpoint!)
  type(endpoint!, 'http://host.example')
  expect(message()).toBe('')
  focus(region!)
  expect(message()).toBe(t('imageHostNeedsHttps', { field: t('imageHostEndpoint') }))
  expect(wrong()).toEqual([endpoint])
  expect(toldField()).toBe(endpoint)
  type(endpoint!, 'https://host.example')
  expect(message()).toBe('')
  expect(wrong()).toEqual([])
})

it('tells what is missing on a press on Save, a field never visited included', async () => {
  const inputs = await open({ ...S3, secretAccessKey: '' })
  const secret = inputs.find((input) => input.type === 'password')!
  expect(save().disabled).toBe(false)
  await act(async () => save().click())
  expect(setImageHost).not.toHaveBeenCalled()
  expect(message()).toBe(t('imageHostRequired', { field: t('imageHostSecretKey') }))
  expect(toldField()).toBe(secret)
  expect(document.activeElement).toBe(secret)
  type(inputs[0]!, 'https://')
  await act(async () => save().click())
  expect(message()).toBe(t('addressInvalid'))
})

it('keeps the fields of each service apart', async () => {
  await open({ kind: 'github', token: 'gh-token', owner: 'me', repo: 'pics' })
  const pick = async (service: string) => {
    act(() => host.querySelector<HTMLButtonElement>('.gs-dd-btn')!.click())
    act(() =>
      host.querySelector<HTMLButtonElement>(`.gs-dd-item[data-value="${service}"]`)!.click(),
    )
    return [...host.querySelectorAll('input')]
  }
  const [smms] = await pick('smms')
  expect(smms!.value).toBe('')
  await act(async () => save().click())
  expect(setImageHost).not.toHaveBeenCalled()
  type(smms!, 'sm-token')
  expect((await pick('github')).map((input) => input.value).slice(0, 3)).toEqual([
    'gh-token',
    'me',
    'pics',
  ])
  expect((await pick('smms'))[0]!.value).toBe('sm-token')
  await act(async () => save().click())
  expect(setImageHost).toHaveBeenCalledWith({ kind: 'smms', token: 'sm-token' })
})

it('names an empty required field once it is left', async () => {
  const [endpoint, region, bucket] = await open(S3)
  focus(bucket!)
  type(bucket!, ' ')
  focus(region!)
  expect(message()).toBe(t('imageHostRequired', { field: t('imageHostBucket') }))
  expect(wrong()).toEqual([bucket])
  expect(toldField()).toBe(bucket)
  expect(endpoint!.hasAttribute('aria-invalid')).toBe(false)
})

it('puts the focus on the first wrong field when Enter cannot save', async () => {
  const [endpoint, region, bucket] = await open({ ...S3, endpoint: 'http://x', bucket: '' })
  focus(region!)
  await enter(region!)
  expect(document.activeElement).toBe(endpoint)
  expect(wrong()).toEqual([endpoint, bucket])
  expect(message()).toBe(t('imageHostNeedsHttps', { field: t('imageHostEndpoint') }))
  expect(toldField()).toBe(endpoint)
  // the other wrong field is told once it is in hand, and there is one message at a time
  focus(bucket!)
  expect(message()).toBe(t('imageHostRequired', { field: t('imageHostBucket') }))
  expect(toldField()).toBe(bucket)
  expect(host.querySelectorAll('[role="alert"]')).toHaveLength(1)
  expect(setImageHost).not.toHaveBeenCalled()
})

it('says so when the settings could not be written, and stays open', async () => {
  setImageHost.mockRejectedValue(new Error('EACCES'))
  const [endpoint] = await open(S3)
  await enter(endpoint!)
  expect(message()).toBe(t('saveFailed'))
  expect(wrong()).toEqual([])
  expect(onClose).not.toHaveBeenCalled()
  setImageHost.mockResolvedValue(SAVED)
  await enter(endpoint!)
  expect(onClose).toHaveBeenCalledTimes(1)
})

const SERVICES: { saved: ImageHostConfig; secret: string; rows: number }[] = [
  { saved: S3, secret: 'imageHostSecretKey', rows: 8 },
  { saved: { kind: 'smms', token: 'example-key' }, secret: 'imageHostToken', rows: 2 },
  {
    saved: { kind: 'github', token: 'example-key', owner: 'me', repo: 'pics' },
    secret: 'imageHostToken',
    rows: 7,
  },
]

for (const { saved, secret, rows } of SERVICES) {
  it(`${saved.kind}: masks its secret and nothing else`, async () => {
    const inputs = await open(saved)
    const masked = inputs.filter((input) => input.type === 'password')
    expect(masked.map((input) => input.labels![0]!.textContent)).toEqual([
      t(secret as 'imageHostToken'),
    ])
    expect(masked[0]!.autocomplete).toBe('new-password')
    expect(inputs.filter((input) => input.type === 'text')).toHaveLength(inputs.length - 1)
  })

  it(`${saved.kind}: tells about an empty secret like any field, and saves it on Enter`, async () => {
    const inputs = await open(saved)
    const input = inputs.find((i) => i.type === 'password')!
    focus(input)
    type(input, '')
    focus(save())
    act(() => input.blur())
    await enter(input)
    expect(toldField()).toBe(input)
    expect(wrong()).toEqual([input])
    expect(document.activeElement).toBe(input)
    type(input, ' example-key-2 ')
    await enter(input)
    expect(setImageHost).toHaveBeenCalledWith(
      expect.objectContaining({
        [saved.kind === 's3' ? 'secretAccessKey' : 'token']: 'example-key-2',
      }),
    )
    expect(host.textContent).not.toContain('example-key')
  })

  it(`${saved.kind}: has as many rows as it has fields, and one line for a message`, async () => {
    const inputs = await open(saved)
    const lines = () => host.querySelectorAll('.fld-error').length
    expect(host.querySelectorAll('.dlg-field')).toHaveLength(rows)
    expect(lines()).toBe(1)
    expect(host.querySelector('[role="alert"]')).toBeNull()
    type(inputs[0]!, '')
    await enter(inputs[0]!)
    expect(message()).not.toBe('')
    expect(lines()).toBe(1)
    type(inputs[0]!, 'https://host.example')
    expect(lines()).toBe(1)
    setImageHost.mockResolvedValue({ ok: false, reason: 'invalid' })
    await enter(inputs[0]!)
    expect(message()).toBe(t('saveFailed'))
    expect(lines()).toBe(1)
  })
}

// ---- what the dialog says about the stored key ----

const notice = () => host.querySelector<HTMLElement>('.image-host-notice')
const dialog = () => host.querySelector<HTMLElement>('[role="dialog"]')!
const GITHUB: ImageHostConfig = { kind: 'github', token: 'example-key', owner: 'me', repo: 'pics' }

it('says nothing about a key that is stored encrypted, or about no host at all', async () => {
  await open(GITHUB)
  expect(notice()).toBeNull()
  expect(dialog().hasAttribute('aria-describedby')).toBe(false)
  act(() => root.unmount())
  root = createRoot(host)
  await open(null, 'none')
  expect(notice()).toBeNull()
})

it('says that a key from an earlier version is stored unencrypted, and still shows it filled in', async () => {
  const inputs = await open(GITHUB, 'unencrypted')
  expect(notice()!.textContent).toBe(t('imageHostKeyUnencrypted'))
  // a standing notice, read with the dialog: not an error of a field
  expect(notice()!.getAttribute('role')).toBe('status')
  expect(dialog().getAttribute('aria-describedby')).toBe(notice()!.id)
  expect(notice()!.classList.contains('dlg-note')).toBe(true)
  expect(host.querySelector('[role="alert"]')).toBeNull()
  expect(inputs.find((input) => input.type === 'password')!.value).toBe('example-key')
  expect(host.textContent).not.toContain('example-key')
})

it('says that a saved key could not be read, and asks for it again', async () => {
  const inputs = await open({ ...GITHUB, token: '' }, 'unreadable')
  expect(notice()!.textContent).toBe(t('imageHostKeyUnreadable'))
  expect(notice()!.getAttribute('role')).toBe('status')
  // the fields that are no secret are still there; only the key is to be typed
  const secret = inputs.find((input) => input.type === 'password')!
  expect(secret.value).toBe('')
  expect(inputs.filter((input) => input.type === 'text').map((input) => input.value)).toEqual([
    'me',
    'pics',
    '',
    '',
    '',
  ])
  await act(async () => save().click())
  expect(setImageHost).not.toHaveBeenCalled()
  expect(message()).toBe(t('imageHostRequired', { field: t('imageHostToken') }))
  expect(document.activeElement).toBe(secret)
  type(secret, 'example-key-2')
  await enter(secret)
  expect(setImageHost).toHaveBeenCalledWith(expect.objectContaining({ token: 'example-key-2' }))
  expect(onClose).toHaveBeenCalledTimes(1)
})

it('says why a key was not saved where the system cannot encrypt it, and stays open', async () => {
  setImageHost.mockResolvedValue({ ok: false, reason: 'encryption-unavailable' })
  // nothing saved yet: a first key, typed into the empty form
  const [endpoint, , bucket, accessKeyId, secret] = await open(null, 'none')
  expect(notice()).toBeNull()
  type(endpoint!, 'https://host.example')
  type(bucket!, 'pics')
  type(accessKeyId!, 'AK')
  type(secret!, 'example-key')
  await enter(secret!)
  expect(setImageHost).toHaveBeenCalledWith(
    expect.objectContaining({ kind: 's3', secretAccessKey: 'example-key' }),
  )
  expect(notice()!.textContent).toBe(t('imageHostKeyNotSaved'))
  expect(notice()!.getAttribute('role')).toBe('alert')
  expect(onClose).not.toHaveBeenCalled()
  expect(host.textContent).not.toContain('example-key')
})

it('tells a refused save once, as an alert, in place of a standing notice', async () => {
  setImageHost.mockResolvedValue({ ok: false, reason: 'encryption-unavailable' })
  const [token] = await open(GITHUB, 'unencrypted')
  type(token!, 'example-key-2')
  await enter(token!)
  expect(setImageHost).toHaveBeenCalledTimes(1)
  expect(onClose).not.toHaveBeenCalled()
  expect(notice()!.textContent).toBe(t('imageHostKeyNotSaved'))
  expect(notice()!.getAttribute('role')).toBe('alert')
  expect(dialog().getAttribute('aria-describedby')).toBe(notice()!.id)
  // one message at a time, and not the plain "Save failed"
  expect(host.querySelectorAll('[role="alert"]')).toHaveLength(1)
  expect(host.textContent).not.toContain(t('saveFailed'))
  expect(host.querySelectorAll('.fld-error')).toHaveLength(1)
  expect(wrong()).toEqual([])
  // what was typed is still in the form, to copy elsewhere or to cancel
  expect(token!.value).toBe('example-key-2')

  // the next press on Save tells again: a new element, which is what gets announced
  const told = notice()
  await enter(token!)
  expect(notice()).not.toBe(told)
  expect(notice()!.textContent).toBe(t('imageHostKeyNotSaved'))
  expect(host.querySelectorAll('.image-host-notice')).toHaveLength(1)
  // and it closes once the key could be stored
  setImageHost.mockResolvedValue(SAVED)
  await enter(token!)
  expect(onClose).toHaveBeenCalledTimes(1)
})

it('takes the refusal back when another service is picked or a field is wrong', async () => {
  setImageHost.mockResolvedValue({ ok: false, reason: 'encryption-unavailable' })
  const [token, owner] = await open(GITHUB)
  await enter(token!)
  expect(notice()!.textContent).toBe(t('imageHostKeyNotSaved'))
  // a wrong field is the news now
  type(owner!, '')
  await enter(owner!)
  expect(notice()).toBeNull()
  expect(message()).toBe(t('imageHostRequired', { field: t('imageHostOwner') }))
  type(owner!, 'me')
  await enter(owner!)
  expect(notice()!.textContent).toBe(t('imageHostKeyNotSaved'))
  act(() => host.querySelector<HTMLButtonElement>('.gs-dd-btn')!.click())
  act(() => host.querySelector<HTMLButtonElement>('.gs-dd-item[data-value="smms"]')!.click())
  expect(notice()).toBeNull()
})

it('has the three notices about the key in every language', () => {
  const keys = [
    'imageHostKeyNotSaved',
    'imageHostKeyUnencrypted',
    'imageHostKeyUnreadable',
  ] as const
  for (const [lang, table] of Object.entries(strings)) {
    for (const key of keys) {
      expect(table[key], `${lang}.${key}`).toEqual(expect.any(String))
      expect(table[key].length, `${lang}.${key}`).toBeGreaterThan(10)
      // a translation, not the English text carried over
      if (lang !== 'en') expect(table[key], `${lang}.${key}`).not.toBe(strings.en[key])
    }
  }
  // and no two of them say the same thing
  expect(new Set(keys.map((key) => strings.en[key])).size).toBe(3)
})
