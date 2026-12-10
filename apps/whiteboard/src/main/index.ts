import { registerStandaloneAi } from './standalone-ai'
import { app, BrowserWindow } from 'electron'
import { join } from 'node:path'
import {
  configureWhiteboard,
  createWhiteboardView,
  registerWhiteboardIpc,
  requestWhiteboardClose,
} from './whiteboard-main'

void app.whenReady().then(() => {
  configureWhiteboard({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererFile: join(__dirname, '../renderer/index.html'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    language: () => app.getLocale(),
    theme: () => 'system',
    defaultDir: () => app.getPath('documents'),
  })
  registerWhiteboardIpc()
  registerStandaloneAi()
  const win = new BrowserWindow({ width: 1280, height: 850 })
  const view = createWhiteboardView()
  win.contentView.addChildView(view)
  const resize = () => {
    const [width, height] = win.getContentSize()
    view.setBounds({ x: 0, y: 0, width, height })
  }
  resize()
  win.on('resize', resize)
  let closing = false
  let pending = false
  win.on('close', (event) => {
    if (closing) return
    event.preventDefault()
    if (pending) return
    pending = true
    void requestWhiteboardClose(view.webContents, win).then((allowed) => {
      pending = false
      if (allowed && !win.isDestroyed()) {
        closing = true
        win.close()
      }
    })
  })
  win.once('closed', () => {
    if (!view.webContents.isDestroyed()) view.webContents.close()
  })
})
app.on('window-all-closed', () => app.quit())
