import { createI18n, defineStrings } from '@genoffice/i18n'
import { en } from './browser/en'

/** copy of the page's own message boxes (browser/desktop-api.ts) */
const translate = createI18n(defineStrings({ en }))
export const tBrowser = (key: keyof typeof en): string => translate('en', key)
