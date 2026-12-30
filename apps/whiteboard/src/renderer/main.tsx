import { normalizeLang } from '@genoffice/i18n'
import { applyAiPanelPrefs, installDialogDrag, installScreenTips } from '@genoffice/ui'
import { createRoot } from 'react-dom/client'
import type { DocTheme, Theme, WhiteboardApi } from '../shared/api'
import { App } from './App'
import { pageSheets } from './page-picture'
import { LocaleProvider, applyDocumentLang, translateFor } from './i18n/locale'
import '@genoffice/ui/screentip.css'
import '@genoffice/ui/dropdown.css'
import '@genoffice/ui/dialog-base.css'
import './styles.css'
import '@genoffice/ui/dialog.css'

installScreenTips()
installDialogDrag()

declare global {
  interface Window {
    whiteboard: WhiteboardApi
  }
}

function applyTheme(theme: Theme) {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.dataset.theme = theme
}

function applyDocumentTheme(theme: DocTheme) {
  if (theme === 'light' || theme === 'dark') document.documentElement.dataset.docTheme = theme
  else document.documentElement.removeAttribute('data-doc-theme')
}

const root = createRoot(document.getElementById('root')!)
const api = window.whiteboard
if (api) {
  void api
    .load()
    .then(async (loaded) => {
      if (loaded.headless) {
        try {
          await document.fonts.ready
          api.headlessDrawn({ sheets: pageSheets(loaded.board) })
        } catch (error) {
          api.headlessDrawn({ error: error instanceof Error ? error.message : String(error) })
        }
        return
      }
      let initial = loaded
      if (loaded.metafiles?.length) {
        const { drawMetafiles } = await import('./import/metafile-pictures')
        const drawn = await drawMetafiles(loaded.metafiles).catch(() => [])
        initial = { ...loaded, ...(await api.drawnPictures(drawn).catch(() => ({}))) }
      }
      if (api.ai) {
        await api.ai.getPanelPrefs().then(applyAiPanelPrefs, () => {})
        api.ai.onPanelPrefsChanged(applyAiPanelPrefs)
      }
      applyDocumentLang(initial.language)
      applyTheme(initial.theme)
      api.onTheme(applyTheme)
      // the standalone app has no such setting: its board follows the UI theme
      applyDocumentTheme(await api.getDocumentTheme().catch(() => 'follow' as const))
      api.onDocumentTheme(applyDocumentTheme)
      root.render(
        <LocaleProvider initial={initial.language}>
          <App initial={initial} api={api} />
        </LocaleProvider>,
      )
    })
    .catch((error: unknown) => {
      root.render(
        <main className="load-error" role="alert">
          <h1>{translateFor(normalizeLang(navigator.language))('errLoad')}</h1>
          <p>
            {(error instanceof Error ? error.message : String(error)).replace(
              /^Error invoking remote method '[^']*': (?:Error: )?/,
              '',
            )}
          </p>
        </main>,
      )
    })
}
