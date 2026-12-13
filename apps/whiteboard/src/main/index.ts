import { registerStandaloneAi } from './standalone-ai'
import { app, BrowserWindow } from 'electron'
import { join } from 'node:path'
import { installRendererProtocol, registerRendererScheme } from '@genoffice/electron-utils'
import {
  configureWhiteboard,
  createWhiteboardView,
  registerWhiteboardIpc,
  requestWhiteboardClose,
} from './whiteboard-main'

registerRendererScheme()

void app.whenReady().then(() => {
  installRendererProtocol({ whiteboard: join(__dirname, '../renderer') })
  configureWhiteboard({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    language: () => app.getLocale(),
    theme: () => 'system',
    defaultDir: () => app.getPath('documents'),
    recoveryDir: () => join(app.getPath('userData'), 'whiteboard-autosave'),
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
