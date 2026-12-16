/// <reference lib="dom" />
/**
 * The JPEG encoder of packages/core-wasm/rust/src/jpeg.rs: pdf2docx encodes
 * photographic rasters (painted page backgrounds, re-rendered photos) with
 * it, where a lossless PNG would be many times larger.
 */
import { CoreInstance, lazyModule } from './runtime'
import { JPEG_WASM } from './jpeg-wasm.generated'

interface JpegExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  jpeg_encode(ptr: number, len: number, width: number, height: number, quality: number): number
}

const jpegModule = lazyModule(JPEG_WASM)
let unavailable = false

/**
 * Opaque RGBA8 pixels as a baseline JPEG file (alpha is ignored), or null
 * when WebAssembly is unavailable or the buffer does not hold the image:
 * the caller then keeps its PNG.
 */
export function encodeJpeg(
  rgba: Uint8Array,
  width: number,
  height: number,
  quality = 85,
): Uint8Array<ArrayBuffer> | null {
  if (unavailable || rgba.length < width * height * 4) return null
  let core: CoreInstance<JpegExports>
  try {
    core = new CoreInstance<JpegExports>(jpegModule())
  } catch {
    unavailable = true
    return null
  }
  try {
    const [ptr, len] = core.put(rgba)
    return core.exports.jpeg_encode(ptr, len, width, height, quality) === 0 ? core.answer() : null
  } catch {
    return null
  }
}
