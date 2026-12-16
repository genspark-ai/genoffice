// Node globals the shared document model expects, before any of it loads
import '@genoffice/host/buffer-global'
import '@genoffice/host/page-host'
import '@genoffice/host/process-global'
import React from 'react'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@genoffice/i18n'
import { App } from './App'
import { installCanvasKerning } from './canvas-kerning'
import { AudienceWindow } from './components/AudienceWindow'
import { MenuBar } from './menu-bar/MenuBar'
import { LocaleProvider, setModuleLang } from './i18n/locale'
import type { UiTheme } from '../shared/ipc'
import '@genoffice/ui/tokens.css'
import '@genoffice/ui/screentip.css'
import '@genoffice/ui/color-picker.css'
import '@genoffice/ui/dropdown.css'
import '@genoffice/ui/ribbon-collapse.css'
import '@genoffice/ui/markdown.css'
import './styles.css'
import { installScreenTips } from '@genoffice/ui'
import { startSlidesBackend } from '../browser/backend'
import { connectAudience } from '../browser/show-windows'
import { audienceSessionFrom } from '../shared/show-link'
import { connectMeasurementUnit } from './measurement-unit'

installCanvasKerning()

installScreenTips()

// The bundled document fonts (Carlito ↔ Calibri) are registered by the back
// end from the bytes it fetches (src/browser/backend.ts).

// ?audience=<session id>: Presenter View's audience window, opened by the
// presenter's page (src/browser/show-windows.ts); it shows the show only
const audienceSession = audienceSessionFrom(window.location.search)
const mode: 'audience' | null = audienceSession ? 'audience' : null

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

async function bootstrap(): Promise<void> {
  // the document model and window.slidesApi, in this page (src/browser)
  await startSlidesBackend({ audience: mode === 'audience' })
  if (audienceSession) connectAudience(audienceSession)
  let lang: Lang = 'en'
  let theme: UiTheme = 'system'
  try {
    // per-promise catch: standalone runs have no app:get-theme handler, and
    // that rejection must not drop a resolved language
    ;[lang, theme] = await Promise.all([
      window.slidesApi.getLanguage().catch(() => 'en' as const),
      window.slidesApi.getTheme().catch(() => 'system' as const),
    ])
  } catch {
    /* dev renderer without the preload bridge */
  }
  setModuleLang(lang)
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  // the audience show window renders slide content only — it never themes
  if (mode !== 'audience') {
    applyTheme(theme)
    window.slidesApi?.onThemeChanged(applyTheme)
    const api = window.slidesApi
    if (api?.getMeasurementUnit && api.onMeasurementUnitChanged)
      connectMeasurementUnit({
        get: api.getMeasurementUnit,
        onChanged: api.onMeasurementUnitChanged,
      })
  }
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode>
      <LocaleProvider initial={lang}>
        {mode === 'audience' ? (
          <AudienceWindow />
        ) : (
          <div className="slides-frame">
            <MenuBar />
            <App />
          </div>
        )}
      </LocaleProvider>
    </React.StrictMode>,
  )
}

void bootstrap()
