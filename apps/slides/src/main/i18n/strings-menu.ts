import { en } from './menu/en'

/** Labels of the File and Edit commands, as the desktop menu bar named them */
export type MenuStringKey = keyof typeof en

export function isMenuStringKey(key: string): key is MenuStringKey {
  return Object.hasOwn(en, key)
}

export const tMenu = (key: MenuStringKey): string => en[key]
