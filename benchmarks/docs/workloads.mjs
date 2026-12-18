/* global window */
import { performance } from 'node:perf_hooks'
import { setTimeout as delay } from 'node:timers/promises'

export const workloads = {
  'edit.during-layout': [{ key: '', metrics: ['type', 'editedLayoutSettled'] }],
  'edit.body': ['START', 'MIDDLE', 'TAIL'].map((part) => ({
    key: part.toLowerCase(),
    marker: 'FVP1-EDIT-' + part,
    metrics: ['type', 'split', 'join', 'undo'],
  })),
  'scroll.continuous': [
    { key: 'table', marker: 'FVP1-TABLE-TOP' },
    { key: 'media', marker: 'FVP1-MEDIA' },
  ].map((item) => ({
    ...item,
    metrics: ['wheelFirstScroll', 'wheelMaxFrameGap', 'wheelLongestTask'],
  })),
  'table.cross-page': [
    { key: 'edit', metrics: ['tableEdit'] },
    { key: 'selection', metrics: ['tableSelection'] },
    { key: 'resize', metrics: ['tableResize'] },
  ],
  'persist.save-reopen': [
    { key: '', metrics: ['saveSerial', 'saveCommit', 'verifiedSavedRevision'] },
  ],
  'output.pdf': [{ key: '', metrics: ['pdfValidated'] }],
  'navigate.authored-break': [{ key: '', metrics: ['breakCaret', 'breakSelection'] }],
}

export async function executeWorkload({ scenario, page, item, inputs, check }) {
  const call = (method, ...args) =>
    page.evaluate(([name, values]) => window.docsPerf.workloads[name](...values), [method, args])
  const key = async (input, condition, captured = input) => {
    await call('arm', captured)
    await page.keyboard.press(input)
    return call('keyResult', condition)
  }
  const undo = async () => {
    await call('arm', 'z')
    for (let i = 0; i < 3; i++) {
      await page.keyboard.press('ControlOrMeta+z')
      if (await call('restored')) return
    }
    throw new Error('Undo did not restore the exact fixture and caret')
  }

  if (scenario === 'edit.during-layout') {
    const state = await check('earlyWindow')
    if (state.noEarlyWindow) throw new Error('No observable pending interaction window')
    const point = await call('prepareEarlyClick')
    await page.mouse.click(point.x, point.y)
    await call('earlyCaret')
    await key(inputs.probeText, 'type')
    await call('settleEarly')
    await undo()
  } else if (scenario === 'edit.body') {
    await call('prepare', item.marker)
    await call('markPristine')
    await key(inputs.probeText, 'type')
    await key('Enter', 'split')
    await key('Backspace', 'join')
    await undo()
  } else if (scenario === 'scroll.continuous') {
    const point = await call('prepare', item.marker, 'start')
    await page.mouse.move(point.x, point.y)
    await call('startWheel')
    const input = await page.context().newCDPSession(page)
    const start = performance.now()
    const scheduled = []
    try {
      await Promise.all(
        Array.from({ length: inputs.wheel.eventCount }, async (_, i) => {
          const wait = start + i * inputs.wheel.intervalMs - performance.now()
          if (wait >= 1) await delay(wait)
          scheduled[i] = performance.now() - start
          await input.send('Input.dispatchMouseEvent', {
            type: 'mouseWheel',
            x: point.x,
            y: point.y,
            deltaX: 0,
            deltaY: inputs.wheel.deltaY,
          })
        }),
      )
    } finally {
      await input.detach()
    }
    await call('finishWheel', scheduled)
  } else if (scenario === 'table.cross-page') {
    await call('crossPageSetup')
    if (item.key === 'edit') {
      await call('arm', inputs.probeText)
      await page.keyboard.press(inputs.probeText)
      await call('tableEdit')
    } else if (item.key === 'selection') {
      const adjacent = await call('nextCellPoint')
      await page.mouse.move(adjacent.x, adjacent.y)
      await page.keyboard.down('Shift')
      try {
        await page.mouse.down()
      } finally {
        await page.keyboard.up('Shift')
      }
      try {
        await call('verifyDragStarted')
        const last = await call('revealLastWhileDragging')
        await page.mouse.move(last.x, last.y)
        await call('arm', null, 'mouseup')
      } finally {
        await page.mouse.up()
      }
      await call('tableSelection')
    } else if (item.key === 'resize') {
      const point = await call('resizeSetup')
      await page.mouse.move(point.x, point.y)
      await page.mouse.down()
      try {
        await page.mouse.move(point.x + 32, point.y, { steps: 4 })
        await call('arm', null, 'mouseup')
      } finally {
        await page.mouse.up()
      }
      await call('tableResize')
    }
  } else if (scenario === 'persist.save-reopen' || scenario === 'output.pdf') {
    await call('prepare', 'FVP1-EDIT-MIDDLE')
    await call('markPristine')
    await key(inputs.probeText, 'type')
    await call(scenario === 'persist.save-reopen' ? 'saveRequest' : 'pdfExport')
  } else if (scenario === 'navigate.authored-break') {
    await call('prepare', 'FVP1-BREAK-BEFORE')
    await call('setExpectedBreak')
    await key('ArrowRight', 'breakCaret')
    await key('Shift+ArrowRight', 'breakSelection', 'ArrowRight')
  }
  return call('read')
}
