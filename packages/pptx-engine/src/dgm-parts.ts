/** The five parts of a diagram (SmartArt): relationship types, content types and namespaces. */

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

export const DGM_REL_TYPES = {
  data: `${OFFICE_REL}/diagramData`,
  layout: `${OFFICE_REL}/diagramLayout`,
  quickStyle: `${OFFICE_REL}/diagramQuickStyle`,
  colors: `${OFFICE_REL}/diagramColors`,
  drawing: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
} as const

const DRAWINGML = 'application/vnd.openxmlformats-officedocument.drawingml'

export const DGM_CONTENT_TYPES = {
  data: `${DRAWINGML}.diagramData+xml`,
  layout: `${DRAWINGML}.diagramLayout+xml`,
  quickStyle: `${DRAWINGML}.diagramStyle+xml`,
  colors: `${DRAWINGML}.diagramColors+xml`,
  drawing: 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
} as const

export type DgmPartKind = keyof typeof DGM_REL_TYPES

export const DGM_PART_KINDS = ['data', 'layout', 'quickStyle', 'colors', 'drawing'] as const

export const DGM_NS = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
export const DSP_NS = 'http://schemas.microsoft.com/office/drawing/2008/diagram'
