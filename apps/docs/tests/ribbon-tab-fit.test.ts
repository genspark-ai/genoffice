import { describe, expect, it } from 'vitest'
import { tabLeaveOrder } from '../src/renderer/components/ribbon-tab-fit'

const ROW = [
  'home',
  'insert',
  'draw',
  'design',
  'layout',
  'references',
  'mailings',
  'review',
  'view',
]

describe('tabLeaveOrder', () => {
  it('moves the least used tabs first and never Home or the tab showing', () => {
    expect(tabLeaveOrder(ROW, 'review')).toEqual([
      'mailings',
      'references',
      'draw',
      'design',
      'layout',
      'view',
      'insert',
    ])
  })

  it('moves contextual tabs only after the regular ones, from the right', () => {
    const order = tabLeaveOrder([...ROW, 'tableDesign', 'tableLayout'], 'tableDesign')
    expect(order.slice(-2)).toEqual(['insert', 'tableLayout'])
    expect(order).not.toContain('tableDesign')
    expect(order).not.toContain('home')
  })
})
