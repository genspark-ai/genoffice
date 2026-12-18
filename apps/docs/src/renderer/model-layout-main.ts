import './editor-styles'
import { setFontMetricsProvider } from './font-resolve'
import type { DocsEditorServices } from './host/docs-host'
import { runModelLayoutPort } from './model-layout-worker'

function acceptPort(event: MessageEvent) {
  if (event.source !== window || event.data !== 'docs:layout-port' || event.ports.length !== 1)
    return
  window.removeEventListener('message', acceptPort)
  const resources = (
    window as Window & { docsLayoutResources?: Pick<DocsEditorServices, 'fontMetrics'> }
  ).docsLayoutResources
  setFontMetricsProvider(resources?.fontMetrics)
  runModelLayoutPort(event.ports[0], () => window.postMessage('docs:layout-disposed', '*'))
}
window.addEventListener('message', acceptPort)
