import { registerStandaloneAi } from './standalone-ai'
import { app, BrowserWindow } from 'electron'
import { join } from 'node:path'
import { installRendererProtocol, registerRendererScheme } from '@genoffice/electron-utils'
import { configureDraw, createDrawView, registerDrawIpc, requestDrawClose } from './draw-main'

registerRendererScheme()

void app.whenReady().then(() => {
  installRendererProtocol({ draw: join(__dirname, '../renderer') })
  configureDraw({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererFile: join(__dirname, '../renderer/index.html'),
    rendererUrl: process.env.DRAW_RENDERER_URL ?? 'genoffice-app://draw/index.html',
    language: () => app.getLocale(),
    theme: () => 'system',
    defaultDir: () => app.getPath('documents'),
  })
  registerDrawIpc()
  registerStandaloneAi()
  const win = new BrowserWindow({ width: 1360, height: 900 })
  const view = createDrawView()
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
    void requestDrawClose(view.webContents, win).then((allowed) => {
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
