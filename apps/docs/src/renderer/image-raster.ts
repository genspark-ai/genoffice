import { rasterPdfPages } from './raster-pdf-pages'

const host = (
  window as unknown as {
    imageRaster: {
      read(): Promise<{ data: Uint8Array; pages: number }>
      write(page: number, png: Uint8Array): Promise<void>
    }
  }
).imageRaster

Object.assign(window, {
  async rasterizeBatch() {
    const { data, pages } = await host.read()
    return rasterPdfPages(
      data,
      (count) => {
        if (count !== pages) throw new Error('Unexpected number of printed sheets')
      },
      host.write,
    )
  },
})
