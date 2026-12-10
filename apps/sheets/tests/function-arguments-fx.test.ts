import { Subject } from 'rxjs'
import { expect, it, vi } from 'vitest'

import {
  installFxButtonHook,
  registerFxButtonOpener,
} from '../src/renderer/function-arguments-runtime'
import type { UniverRuntime } from '../src/renderer/univer-state'

it('routes fx to the arguments dialog without notifying the native editor', () => {
  const clicks = new Subject<boolean>()
  const openNativeEditor = vi.fn()
  const openArgumentsDialog = vi.fn()
  clicks.subscribe(openNativeEditor)
  const original = (clicked: boolean) => clicks.next(clicked)
  const manager = { handleFxBtnClick: original, fxBtnClick$: clicks.asObservable() }
  const runtime = {
    univer: { __getInjector: () => ({ get: () => manager }) },
  } as unknown as UniverRuntime
  const hook = installFxButtonHook(runtime)
  const unregister = registerFxButtonOpener(openArgumentsDialog)
  try {
    manager.handleFxBtnClick(true)
    expect(openArgumentsDialog).toHaveBeenCalledOnce()
    expect(openNativeEditor).not.toHaveBeenCalled()
  } finally {
    unregister()
    hook.dispose()
  }
  expect(manager.handleFxBtnClick).toBe(original)
  manager.handleFxBtnClick(true)
  expect(openNativeEditor).toHaveBeenCalledExactlyOnceWith(true)
})
