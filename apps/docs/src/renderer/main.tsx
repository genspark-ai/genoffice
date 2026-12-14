// Modified for ForaOffice from GenOffice v0.12.852.
import './editor-styles'
import { electronDocsServices } from './host/electron'
import { prepareQueuedDocxOpen } from './queued-docx-open'

performance.mark('open-v2:entry:begin')
const params = new URLSearchParams(location.search)
const queuedOpen =
  params.get('mode') === 'tab'
    ? prepareQueuedDocxOpen(
        electronDocsServices(),
        params.get('opening') === 'hold' ? 'hold' : 'live',
      )
    : undefined

void import('./native-bootstrap').then(({ mountNativeDocs }) => mountNativeDocs(queuedOpen))
