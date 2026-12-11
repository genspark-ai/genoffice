import './excalidraw-assets'
import { applyAiPanelPrefs } from '@genoffice/ui'
import { createRoot } from 'react-dom/client'
import { DRAW_NAME } from '../shared/name'
import type { DrawApi, Theme } from '../shared/api'
import { App } from './App'
import './styles.css'

declare global {
  interface Window {
    draw: DrawApi
  }
}

function applyTheme(theme: Theme) {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.dataset.theme = theme
}

const root = createRoot(document.getElementById('root')!)
const api = window.draw
if (api) {
  void api
    .load()
    .then(async (initial) => {
      if (api.ai) {
        await api.ai.getPanelPrefs().then(applyAiPanelPrefs, () => {})
        api.ai.onPanelPrefsChanged(applyAiPanelPrefs)
      }
      document.documentElement.lang = initial.language
      applyTheme(initial.theme)
      api.onTheme(applyTheme)
      root.render(<App initial={initial} api={api} />)
    })
    .catch((error: unknown) => {
      root.render(
        <main className="load-error" role="alert">
          <h1>Could not open {DRAW_NAME}</h1>
          <p>{String(error)}</p>
        </main>,
      )
    })
}
