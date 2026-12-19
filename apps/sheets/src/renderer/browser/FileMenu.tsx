import { useEffect, useRef, useState, type ReactNode } from 'react'
import type { DocTheme, MenuAction, UiTheme } from '../../shared/desktop-api'
import { getHost } from '@genoffice/host'
import { tBrowser } from '../i18n/strings-browser'
import { getDocTheme, getUiTheme, sendMenuAction, setDocTheme, setUiTheme } from './desktop-api'

/**
 * The File and View menus in the page. The desktop build put these commands in
 * the application menu; here they send the same menu actions the App already
 * handles, and Ctrl/⌘ O, S, ⇧S and P reach them from the keyboard.
 */

const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform)
const MOD = IS_MAC ? '⌘' : 'Ctrl+'

interface Item {
  label: string
  accel?: string
  checked?: boolean
  run: () => void
}

type Entry = Item | 'sep'

function action(label: string, act: MenuAction, accel?: string): Item {
  return { label, run: () => sendMenuAction(act), ...(accel ? { accel } : {}) }
}

/** the File shortcuts the desktop menu owned; installed once */
export function installFileKeys(): void {
  window.addEventListener(
    'keydown',
    (event) => {
      const mod = IS_MAC ? event.metaKey : event.ctrlKey
      if (!mod || event.altKey) return
      const key = event.key.toLowerCase()
      const act: MenuAction | null =
        key === 'o' && !event.shiftKey
          ? 'open'
          : key === 's'
            ? event.shiftKey
              ? 'save-as'
              : 'save'
            : key === 'p' && !event.shiftKey
              ? 'print'
              : null
      if (!act) return
      event.preventDefault()
      event.stopPropagation()
      sendMenuAction(act)
    },
    true,
  )
}

export function FileMenu(): ReactNode {
  const [open, setOpen] = useState<number | null>(null)
  const [ui, setUi] = useState<UiTheme>(getUiTheme)
  const [doc, setDoc] = useState<DocTheme>(getDocTheme)
  const barRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    if (open === null) return
    const close = (event: Event) => {
      if (barRef.current && event.target instanceof Node && barRef.current.contains(event.target))
        return
      setOpen(null)
    }
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(null)
    }
    window.addEventListener('mousedown', close, true)
    window.addEventListener('keydown', onKey, true)
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('keydown', onKey, true)
    }
  }, [open])

  const pickUi = (next: UiTheme) => {
    setUiTheme(next)
    setUi(next)
  }
  const pickDoc = (next: DocTheme) => {
    setDocTheme(next)
    setDoc(next)
  }

  const menus: { label: string; items: Entry[] }[] = [
    {
      label: tBrowser('menuFile'),
      items: [
        // in Foundry, Open lists Foundry's documents and the computer has an item of its own
        ...(getHost().kind === 'foundry'
          ? [
              action(tBrowser('menuOpenFoundry'), 'open', `${MOD}O`),
              action(tBrowser('menuOpenLocal'), 'open-local'),
            ]
          : [action(tBrowser('menuOpen'), 'open', `${MOD}O`)]),
        'sep',
        action(tBrowser('menuSave'), 'save', `${MOD}S`),
        action(tBrowser('menuSaveAs'), 'save-as', IS_MAC ? '⇧⌘S' : 'Ctrl+Shift+S'),
        'sep',
        action(tBrowser('menuExportCsv'), 'export-csv'),
        action(tBrowser('menuExportPdf'), 'export-pdf'),
        action(tBrowser('menuPrint'), 'print', `${MOD}P`),
      ],
    },
    {
      label: tBrowser('menuView'),
      items: [
        { label: tBrowser('menuThemeLight'), checked: ui === 'light', run: () => pickUi('light') },
        { label: tBrowser('menuThemeDark'), checked: ui === 'dark', run: () => pickUi('dark') },
        {
          label: tBrowser('menuThemeSystem'),
          checked: ui === 'system',
          run: () => pickUi('system'),
        },
        'sep',
        {
          label: tBrowser('menuGridFollowsTheme'),
          checked: doc === 'follow',
          run: () => pickDoc('follow'),
        },
        { label: tBrowser('menuLightGrid'), checked: doc === 'light', run: () => pickDoc('light') },
        { label: tBrowser('menuDarkGrid'), checked: doc === 'dark', run: () => pickDoc('dark') },
      ],
    },
  ]

  return (
    <div className="mb-bar" ref={barRef} role="menubar">
      {menus.map((menu, index) => (
        <div
          key={menu.label}
          className={`mb-top${open === index ? ' is-open' : ''}`}
          role="menuitem"
          aria-haspopup="menu"
          aria-expanded={open === index}
          onMouseDown={(e) => {
            e.preventDefault()
            setOpen(open === index ? null : index)
          }}
          onMouseEnter={() => {
            if (open !== null) setOpen(index)
          }}
        >
          {menu.label}
          {open === index ? (
            <div
              className="mb-menu"
              role="menu"
              onMouseDown={(e) => {
                e.preventDefault()
                e.stopPropagation()
              }}
            >
              {menu.items.map((item, i) =>
                item === 'sep' ? (
                  <div key={`sep-${i}`} className="mb-sep" role="separator" />
                ) : (
                  <div
                    key={item.label}
                    role="menuitem"
                    className="mb-item"
                    onClick={() => {
                      setOpen(null)
                      item.run()
                    }}
                  >
                    <span className="mb-check">{item.checked ? '✓' : ''}</span>
                    <span className="mb-label">{item.label}</span>
                    <span className="mb-accel">{item.accel ?? ''}</span>
                  </div>
                ),
              )}
            </div>
          ) : null}
        </div>
      ))}
    </div>
  )
}
