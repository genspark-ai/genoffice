// Excalidraw loads fonts and locales at runtime; keep them on the app origin so
// the offline build never reaches for a CDN.
const target = window as Window & { EXCALIDRAW_ASSET_PATH?: string }
target.EXCALIDRAW_ASSET_PATH = new URL('./excalidraw-assets/', document.baseURI).toString()

export {}
