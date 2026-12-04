/** side-effect import: installs the page's host before later imports run (see boot.ts) */
import { installPageHost } from './boot'
import { installLinkGuard } from './link-guard'

installPageHost()

// no document link may navigate the editor's frame (see link-guard.ts)
installLinkGuard()
