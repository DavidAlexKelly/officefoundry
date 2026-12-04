declare module '*.md?raw' {
  const content: string
  export default content
}

import type { DesktopApi } from '../shared/desktop-api'

declare global {
  interface Window {
    readonly desktopApi: DesktopApi
    /** a spell engine, when the host provides one (the browser build has none) */
    readonly nativeSpell?: {
      readonly isWordMisspelled: (word: string) => boolean
      readonly getWordSuggestions: (word: string) => string[]
    }
  }
}

export {}
