/**
 * First import of the page: adapts it to Foundry's custom widget runtime when
 * it runs there (see @genoffice/host/widget-runtime) and guards browser
 * storage everywhere.
 */
import { startWidgetRuntime } from '@genoffice/host/widget-runtime'

startWidgetRuntime('slides')
