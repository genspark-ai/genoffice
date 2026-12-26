export interface PdfSheet {
  svg: string
  width: number
  height: number
}

/** One sheet for each picture, each sheet exactly its picture: no margins, nothing fetched but inline images. */
export function pdfPageHtml(sheets: readonly PdfSheet[]): string {
  const rules = sheets
    .map(
      ({ width, height }, at) =>
        `@page s${at}{size:${width}px ${height}px;margin:0}.s${at}{page:s${at};width:${width}px;height:${height}px}`,
    )
    .join('')
  const body = sheets.map(({ svg }, at) => `<div class="s${at}">${svg}</div>`).join('')
  return `<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'"><style>html,body{margin:0}div{overflow:hidden;break-after:page}div:last-child{break-after:auto}svg{display:block}${rules}</style></head><body>${body}</body></html>`
}
