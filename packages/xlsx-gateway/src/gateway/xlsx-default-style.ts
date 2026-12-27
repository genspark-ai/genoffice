/// A cell absent from the file shows its row's xf (with customFormat), else
/// its column's. Once written, a <c> without s is xf 0, so the save states it.

function readAttribute(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1]
}

function isTrue(value: string | undefined): boolean {
  return value === '1' || value === 'true'
}

export function rowDefaultStyle(rowOpenTag: string): number | undefined {
  if (!rowOpenTag.includes('customFormat')) return undefined
  if (!isTrue(readAttribute(rowOpenTag, 'customFormat'))) return undefined
  const index = Number(readAttribute(rowOpenTag, 's') ?? '0')
  // xf 0 on a row is read as no row format, so the column's shows in the grid.
  return Number.isInteger(index) && index > 0 ? index : undefined
}

/// 0-based column → the style of the last <col> span that covers it and
/// names one, the span the grid paints too.
export function columnDefaultStyles(worksheetXml: string): (column: number) => number | undefined {
  const spans: { min: number; max: number; style: number }[] = []
  const sheetData = worksheetXml.indexOf('<sheetData')
  const head = sheetData === -1 ? worksheetXml : worksheetXml.slice(0, sheetData)
  for (const match of head.matchAll(/<col\s[^>]*>/g)) {
    const style = Number(readAttribute(match[0], 'style') ?? '0')
    const min = Number(readAttribute(match[0], 'min'))
    const max = Number(readAttribute(match[0], 'max'))
    if (!Number.isInteger(style) || style <= 0) continue
    if (!Number.isInteger(min) || !Number.isInteger(max)) continue
    spans.push({ min: min - 1, max: max - 1, style })
  }
  if (spans.length === 0) return () => undefined
  return (column) => {
    for (let index = spans.length - 1; index >= 0; index -= 1) {
      const span = spans[index]
      if (span && column >= span.min && column <= span.max) return span.style
    }
    return undefined
  }
}

function columnOfAddress(address: string): number {
  let column = 0
  for (const letter of /^[A-Z]+/.exec(address)?.[0] ?? '') {
    column = column * 26 + (letter.charCodeAt(0) - 64)
  }
  return column - 1
}

/// A row may omit r and take the index after the row before it.
function rowOpenTag(worksheetXml: string, rowNumber: number): string | undefined {
  let current = 0
  for (const match of worksheetXml.matchAll(/<row\b[^>]*>/g)) {
    const stated = Number(readAttribute(match[0], 'r'))
    current = Number.isInteger(stated) && stated > 0 ? stated : current + 1
    if (current === rowNumber) return match[0]
    if (current > rowNumber) return undefined
  }
  return undefined
}

export function defaultCellStyle(worksheetXml: string, address: string): number | undefined {
  const rowNumber = /[1-9][0-9]*$/.exec(address)?.[0]
  const rowTag = rowNumber === undefined ? undefined : rowOpenTag(worksheetXml, Number(rowNumber))
  return (
    (rowTag === undefined ? undefined : rowDefaultStyle(rowTag)) ??
    columnDefaultStyles(worksheetXml)(columnOfAddress(address))
  )
}
