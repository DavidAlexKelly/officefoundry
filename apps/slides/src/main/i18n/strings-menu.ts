import { createI18n, getUiLang } from '@genoffice/i18n'
import { en } from './menu/en'

/** Labels of the native menu bar */
const tMenuFor = createI18n({
  zh,
  en,
  ja,
  ko,
  fr,
  de,
  es,
  th,
  id,
  ru,
  ar,
  pt,
  it,
  pl,
  cs,
  nl,
  ms,
  he,
  hi,
  'zh-TW': zhTW,
  vi,
  tr,
  hu,
})

export type MenuStringKey = keyof typeof zh

export function isMenuStringKey(key: string): key is MenuStringKey {
  return Object.hasOwn(zh, key)
}

export const tMenu = (key: MenuStringKey): string => tMenuFor(getUiLang(), key)
