/// Insert → Screenshot: list what the OS lets us capture, then grab one source
/// at full resolution. Shared by the apps that offer the picker.
import { desktopCapturer, screen, systemPreferences } from 'electron'

export interface ScreenSource {
  id: string
  name: string
  kind: 'screen' | 'window'
  /// Small preview as a data URL; empty when the OS returned none.
  thumbnail: string
}

export interface ScreenSourcesList {
  /// 'denied': the OS blocks capture (macOS Screen Recording permission)
  status: 'ok' | 'denied'
  sources: ScreenSource[]
}

export interface ScreenCapture {
  mediaType: 'image/png'
  base64: string
  width: number
  height: number
}

/// `selfSourceId` is the asking window's own media source id, left out of the list.
export async function listScreenSources(selfSourceId?: string): Promise<ScreenSourcesList> {
  // macOS gates desktopCapturer behind the Screen Recording permission and
  // returns black frames instead of failing; surface a real denied state.
  if (process.platform === 'darwin') {
    const status = systemPreferences.getMediaAccessStatus('screen')
    if (status !== 'granted' && status !== 'not-determined') {
      return { status: 'denied', sources: [] }
    }
  }
  const sources = await desktopCapturer.getSources({
    types: ['screen', 'window'],
    thumbnailSize: { width: 320, height: 200 },
    fetchWindowIcons: false,
  })
  if (
    process.platform === 'darwin' &&
    systemPreferences.getMediaAccessStatus('screen') !== 'granted'
  ) {
    return { status: 'denied', sources: [] }
  }
  return {
    status: 'ok',
    sources: sources
      .filter((source) => source.id !== selfSourceId)
      .map((source) => ({
        id: source.id,
        name: source.name,
        kind: source.id.startsWith('screen') ? 'screen' : 'window',
        thumbnail: source.thumbnail.isEmpty() ? '' : source.thumbnail.toDataURL(),
      })),
  }
}

export async function captureScreenSource(id: string): Promise<ScreenCapture | null> {
  // desktopCapturer only ever returns thumbnails, so a full-res capture is
  // a re-listing with the thumbnail sized to the largest physical display.
  const displays = screen.getAllDisplays()
  const captureSize = {
    width: Math.min(
      4096,
      Math.max(1920, ...displays.map((d) => Math.ceil(d.size.width * d.scaleFactor))),
    ),
    height: Math.min(
      4096,
      Math.max(1080, ...displays.map((d) => Math.ceil(d.size.height * d.scaleFactor))),
    ),
  }
  const sources = await desktopCapturer.getSources({
    types: ['screen', 'window'],
    thumbnailSize: captureSize,
    fetchWindowIcons: false,
  })
  const source = sources.find((candidate) => candidate.id === id)
  if (!source || source.thumbnail.isEmpty()) return null
  let image = source.thumbnail
  let png = image.toPNG()
  if (png.length > 20 * 1024 * 1024) {
    image = image.resize({ width: Math.round(image.getSize().width / 2) })
    png = image.toPNG()
  }
  const { width, height } = image.getSize()
  return { mediaType: 'image/png', base64: png.toString('base64'), width, height }
}
