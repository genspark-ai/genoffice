import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'

import { ICommandService, LogLevel, Univer } from '@univerjs/core'
import { FormatPainterStatus, IFormatPainterService } from '@univerjs/sheets-ui'
import { IShortcutService } from '@univerjs/ui'
import { BehaviorSubject } from 'rxjs'
import { describe, expect, it } from 'vitest'

import { installFormatPainter } from '../src/renderer/format-painter'
import type { UniverRuntime } from '../src/renderer/univer-state'

/// sheets-ui registers its FormatPainterController (the painter's default hook,
/// which copies the selection's formats) when the workbook starts, but creates
/// it only at lifecycle Steady, about 3 s after the first render. sheets-ui
/// needs a DOM to boot, so a stand-in with the same collect method takes its
/// place in a real injector, registered the same way: added, not created.
interface Hook {
  isDefaultHook?: boolean
}

function boot(registerController: boolean) {
  const univer = new Univer({ logLevel: LogLevel.SILENT })
  const injector = univer.__getInjector()
  const hooks: Hook[] = []
  const painter = {
    status$: new BehaviorSubject(FormatPainterStatus.OFF),
    getStatus: () => FormatPainterStatus.OFF,
    getHooks: () => hooks,
  }
  let created = 0
  class FormatPainterControllerStandIn {
    constructor() {
      created += 1
      hooks.push({ isDefaultHook: true })
    }
    _collectSelectionRangeFormat() {
      return null
    }
  }
  injector.add([IFormatPainterService, { useValue: painter as never }])
  injector.add([
    IShortcutService,
    { useValue: { registerShortcut: () => ({ dispose() {} }) } as never },
  ])
  if (registerController) injector.add([FormatPainterControllerStandIn])
  const runtime = { univer } as unknown as UniverRuntime
  return {
    injector,
    runtime,
    hooks,
    created: () => created,
    Controller: FormatPainterControllerStandIn,
  }
}

describe('installFormatPainter before lifecycle Steady', () => {
  it("creates Univer's painter controller, so a click right after opening copies formats", () => {
    const booted = boot(true)
    expect(booted.created()).toBe(0)
    const installed = installFormatPainter(booted.runtime, () => {})
    expect(booted.created()).toBe(1)
    expect(booted.hooks.some((hook) => hook.isDefaultHook)).toBe(true)
    installed.dispose()
  })

  it('leaves one controller and one hook when Univer reaches Steady later', () => {
    const booted = boot(true)
    const installed = installFormatPainter(booted.runtime, () => {})
    // what sheets-ui's onSteady does: touch the dependency
    booted.injector.get(booted.Controller)
    expect(booted.created()).toBe(1)
    expect(booted.hooks).toHaveLength(1)
    installed.dispose()
  })

  it('still installs when the controller is not registered', () => {
    const booted = boot(false)
    const installed = installFormatPainter(booted.runtime, () => {})
    expect(booted.hooks).toHaveLength(0)
    expect(booted.injector.get(ICommandService)).toBeTruthy()
    installed.dispose()
  })
})

describe("sheets-ui's painter controller", () => {
  it('still has the collect method the early creation looks for', () => {
    // a rename in a Univer upgrade would bring the bug back with the tests above green
    const source = readFileSync(
      createRequire(import.meta.url).resolve('@univerjs/sheets-ui'),
      'utf8',
    )
    const controller = source.slice(source.indexOf('let FormatPainterController = class'))
    expect(controller.length).toBeLessThan(source.length)
    expect(controller.slice(0, 3000)).toContain('_collectSelectionRangeFormat() {')
  })
})
