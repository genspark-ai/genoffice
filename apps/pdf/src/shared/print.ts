/** The print dialog's job options (formerly from the desktop app's print utilities). */

export type PrintDuplex = 'simplex' | 'longEdge' | 'shortEdge'

/** per-job options chosen in the in-app print dialog; deviceName null = system dialog */
export interface PrintJobOptions {
  deviceName?: string | null
  copies?: number
  collate?: boolean
  duplex?: PrintDuplex
  /** the document's own paper in inches (the renderer's measured first page) */
  pageSizeIn?: { readonly width: number; readonly height: number }
  /** driver options picked from the queue's advertised groups */
  driverOptions?: readonly { readonly name: string; readonly value: string }[]
}

export interface PrinterInfo {
  name: string
  displayName: string
}

export interface PrinterOption {
  name: string
  /** the driver's own display name (locale data, not a UI string) */
  translation: string
  values: string[]
  defaultValue?: string
}
