// Modified for ForaOffice from GenOffice v0.12.852.
import './editor-styles'
import { electronDocsServices } from './host/electron'
import { prepareQueuedDocxOpen } from './queued-docx-open'

const queuedOpen =
  new URLSearchParams(location.search).get('mode') === 'tab'
    ? prepareQueuedDocxOpen(electronDocsServices())
    : undefined

void import('./native-bootstrap').then(({ mountNativeDocs }) => mountNativeDocs(queuedOpen))
