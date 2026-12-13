type Record = [type: number, ...body: number[]]

/** An EMF whose frame is 100 by 100 device units, holding the given records of 32-bit fields. */
export function emf(records: Record[], size = 100): Uint8Array {
  const header = new Array<number>(20).fill(0)
  header.splice(0, 8, 0, 0, size - 1, size - 1, 0, 0, size * 100, size * 100)
  header[8] = 0x464d4520
  header[16] = header[17] = header[18] = header[19] = 1000
  const all: Record[] = [[1, ...header], ...records, [14, 0, 0, 20]]
  const bytes = new Uint8Array(all.reduce((sum, record) => sum + record.length * 4 + 4, 0))
  const view = new DataView(bytes.buffer)
  let at = 0
  for (const [type, ...body] of all) {
    view.setUint32(at, type, true)
    view.setUint32(at + 4, body.length * 4 + 8, true)
    body.forEach((value, index) => view.setInt32(at + 8 + index * 4, value, true))
    at += body.length * 4 + 8
  }
  return bytes
}

export const brush = (handle: number, color: number): Record => [39, handle, 0, color, 0]
export const pen = (handle: number, color: number, width = 1): Record => [
  38,
  handle,
  0,
  width,
  0,
  color,
]
export const select = (handle: number): Record => [37, handle]
export const rectangle = (left: number, top: number, right: number, bottom: number): Record => [
  43,
  left,
  top,
  right,
  bottom,
]
export const NO_PEN = 0x80000008
