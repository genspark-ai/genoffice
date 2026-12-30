import { describe, expect, it } from 'vitest'
import { fontChoices } from '../src/renderer/system-fonts'

describe('The families a font menu offers', () => {
  it('puts the usual ones this machine has first, then the rest it has', () => {
    const choices = fontChoices('en', ['Zapfino', 'Arial', 'Georgia'])
    expect(choices).toEqual(['Arial', 'Georgia', 'Zapfino'])
  })

  it('offers the usual ones where the machine does not say what it has', () => {
    expect(fontChoices('en', [])).toContain('Times New Roman')
  })

  it('leaves out a family the board cannot name', () => {
    expect(fontChoices('en', ['Arial', "Printer's Devil", 'x'.repeat(81)])).toEqual(['Arial'])
  })

  it('lists the family in use even where the machine has none of that name', () => {
    expect(fontChoices('en', ['Arial'], 'Visio Sans')[0]).toBe('Visio Sans')
    expect(fontChoices('en', ['Arial'], 'Arial')).toEqual(['Arial'])
  })
})
