/**
 * Side-effect import, first in the page: chooses the host before the editor
 * reads it.
 *
 * Word shows a PDF in this editor, framed in its own window, and names its
 * host's kind in the frame's address (`?host=local`). The editor then works
 * through Word's host (see @genoffice/host/frame): a PDF saved here goes where
 * Word's documents go. On its own, the page picks a host like every editor.
 */
import { setHost } from '@genoffice/host'
import { installPageHost } from '@genoffice/host/boot'
import { createFrameHost } from '@genoffice/host/frame'
import { installLinkGuard } from '@genoffice/host/link-guard'
import { embeddingHostKind } from '../shared/embed'

const framedKind = embeddingHostKind()
if (framedKind) setHost(createFrameHost(window.parent, framedKind))
else installPageHost()

// no document link may navigate the editor's frame
installLinkGuard()
