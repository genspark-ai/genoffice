/**
 * PowerPoint's twelve action buttons in the order of its Action Buttons menu:
 * the preset shape, and the jump a new button starts with (null: none).
 */
export const ACTION_BUTTONS = [
  { prst: 'actionButtonBackPrevious', name: 'BackPrevious', jump: 'previousslide' },
  { prst: 'actionButtonForwardNext', name: 'ForwardNext', jump: 'nextslide' },
  { prst: 'actionButtonBeginning', name: 'Beginning', jump: 'firstslide' },
  { prst: 'actionButtonEnd', name: 'End', jump: 'lastslide' },
  { prst: 'actionButtonHome', name: 'Home', jump: 'firstslide' },
  { prst: 'actionButtonInformation', name: 'Information', jump: null },
  { prst: 'actionButtonReturn', name: 'Return', jump: 'lastslideviewed' },
  { prst: 'actionButtonMovie', name: 'Movie', jump: null },
  { prst: 'actionButtonDocument', name: 'Document', jump: null },
  { prst: 'actionButtonSound', name: 'Sound', jump: null },
  { prst: 'actionButtonHelp', name: 'Help', jump: null },
  { prst: 'actionButtonBlank', name: 'Custom', jump: null },
] as const

export type ActionButtonDef = (typeof ACTION_BUTTONS)[number]

export const actionButtonOf = (prst: string): ActionButtonDef | undefined =>
  ACTION_BUTTONS.find((button) => button.prst === prst)
