import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { closeMacroTaskChannel } from '../src/build/univer-macro-task'

class FakePort {
  onmessage: (() => void) | null = null
  closed = false
  other!: FakePort
  postMessage(): void {
    queueMicrotask(() => this.other.onmessage?.())
  }
  close(): void {
    this.closed = true
  }
}

class FakeChannel {
  static made: FakeChannel[] = []
  port1 = new FakePort()
  port2 = new FakePort()
  constructor() {
    this.port1.other = this.port2
    this.port2.other = this.port1
    FakeChannel.made.push(this)
  }
}

type MacroTask = (callback: () => void) => () => void

function patchedMacroTask(): MacroTask {
  const require = createRequire(import.meta.url)
  const core = join(dirname(require.resolve('@univerjs/core')), '..', 'es', 'index.js')
  const patched = closeMacroTaskChannel(readFileSync(core, 'utf8'))
  expect(patched).not.toBeNull()
  const start = patched!.indexOf('function requestImmediateMacroTask(')
  const end = patched!.indexOf('\n}', start) + 2
  return new Function(
    'MessageChannel',
    `${patched!.slice(start, end)}; return requestImmediateMacroTask`,
  )(FakeChannel) as MacroTask
}

const settle = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0))

describe('Univer macro task channel', () => {
  it('closes both ports once the task has run', async () => {
    FakeChannel.made = []
    let ran = 0
    patchedMacroTask()(() => ran++)
    await settle()
    expect(ran).toBe(1)
    const channel = FakeChannel.made[0]!
    expect(channel.port1.closed && channel.port2.closed).toBe(true)
    expect(channel.port1.onmessage).toBeNull()
  })

  it('still drops a cancelled task', async () => {
    FakeChannel.made = []
    let ran = 0
    const cancel = patchedMacroTask()(() => ran++)
    cancel()
    await settle()
    expect(ran).toBe(0)
    expect(FakeChannel.made[0]!.port1.closed).toBe(true)
  })

  it('reports a function it does not recognise', () => {
    expect(closeMacroTaskChannel('function requestImmediateMacroTask(cb) { cb() }')).toBeNull()
  })
})
