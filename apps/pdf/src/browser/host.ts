/**
 * Side-effect import, first in the editor's own page: chooses the host before
 * the editor reads it. Inside Word (src/embedded.tsx) the editor uses Word's
 * host instead, and this module is not loaded.
 */
import { installPageHost } from '@genoffice/host/boot'
import { installLinkGuard } from '@genoffice/host/link-guard'

installPageHost()

// no document link may navigate the editor's page
installLinkGuard()
