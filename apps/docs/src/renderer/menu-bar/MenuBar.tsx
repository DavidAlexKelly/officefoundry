import { useEffect, useRef, useState, type ReactNode } from 'react'
import { exposeMenuForTests, type E2eMenuItem } from '@genoffice/host/e2e'
import {
  COMMANDS,
  type CommandDef,
  type CommandId,
  type CommandMenuState,
} from '../../shared/commands'
import type { MenuCommand, UiTheme, DocTheme } from '../../shared/ipc'
import { bindingId, menuAccelerator } from '../../shared/keybindings'
import { DOCS_MENU, type MenuNode, type MenuRole } from '../../shared/menu-layout'
import {
  dispatchMenuCommand,
  getDocTheme,
  getUiTheme,
  onCommandState,
  setDocTheme,
  setUiTheme,
} from '../browser/desktop-api'
import { useKeyOverrides } from '../key-layer'
import { splitsOpen } from '../browser/open-split'
import { MENU_STRINGS, type MenuStringKey } from './menu-strings'

/**
 * The Docs menu bar, drawn in the page: the desktop build had a native menu
 * built from the same layout (shared/menu-layout.ts). Every item runs its
 * command through the same channel the ribbon and the key layer use.
 */

const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform)

function label(key: string, vars?: Record<string, string>): string {
  let text: string = MENU_STRINGS[key as MenuStringKey] ?? key
  if (vars)
    for (const [name, value] of Object.entries(vars)) text = text.replace(`{${name}}`, value)
  return text
}

const MAC_GLYPHS: Record<string, string> = { Cmd: '⌘', Ctrl: '⌃', Alt: '⌥', Shift: '⇧' }

/** an accelerator as the menu shows it: ⇧⌘S on the Mac, Ctrl+Shift+S elsewhere */
function shownChord(accelerator: string): string {
  const parts = accelerator
    .split('+')
    .map((part) =>
      part === 'CmdOrCtrl' || part === 'CommandOrControl' ? (IS_MAC ? 'Cmd' : 'Ctrl') : part,
    )
  const key = parts.pop() ?? ''
  if (IS_MAC) {
    const order = ['Ctrl', 'Alt', 'Shift', 'Cmd']
    return [...order.filter((m) => parts.includes(m)).map((m) => MAC_GLYPHS[m]), key].join('')
  }
  const order = ['Ctrl', 'Alt', 'Shift']
  return [...order.filter((m) => parts.includes(m)), key].join('+')
}

/** the keys the browser itself gives the edit roles (display only) */
const ROLE_CHORDS: Partial<Record<MenuRole, string>> = {
  cut: 'CmdOrCtrl+X',
  copy: 'CmdOrCtrl+C',
  paste: 'CmdOrCtrl+V',
  selectAll: 'CmdOrCtrl+A',
}

function runRole(role: MenuRole): void {
  switch (role) {
    case 'cut':
    case 'copy':
    case 'selectAll':
      document.execCommand(role)
      return
    // a web page may not run the browser's own paste (execCommand('paste') is
    // refused, silently): the menu reads the clipboard the way the
    // right-click Paste does
    case 'paste':
      dispatchMenuCommand('paste-as')
      return
    case 'pasteAndMatchStyle':
      dispatchMenuCommand('paste-as', 'text')
      return
    case 'togglefullscreen':
      if (document.fullscreenElement) void document.exitFullscreen()
      else void document.documentElement.requestFullscreen?.()
      return
  }
}

interface ItemModel {
  key: string
  label: string
  accelerator?: string
  /** the accelerator as Electron's menu carried it (CmdOrCtrl+S), for the end-to-end suite */
  chord?: string
  checked?: boolean
  disabled?: boolean
  submenu?: ItemModel[]
  run?: () => void
  separator?: boolean
}

/** commands with an item of their own in the menu bar, which is where their chord shows */
const OWN_MENU_ITEM: ReadonlySet<string> = (() => {
  const ids = new Set<string>(['tell-me', 'shortcuts'])
  const walk = (nodes: readonly MenuNode[]) => {
    for (const node of nodes) {
      if (typeof node === 'string') ids.add(node)
      else if ('submenu' in node) walk(node.items)
    }
  }
  for (const top of DOCS_MENU) walk(top.items)
  return ids
})()

function modelOf(
  nodes: readonly MenuNode[],
  state: CommandMenuState,
  overrides: Record<string, string[]>,
  extras: Record<string, ItemModel[]>,
): ItemModel[] {
  const items: ItemModel[] = []
  nodes.forEach((node, index) => {
    if (node === '---') {
      items.push({ key: `sep-${index}`, label: '', separator: true })
      return
    }
    if (typeof node === 'string' || 'cmd' in node) {
      const id: CommandId = typeof node === 'string' ? node : node.cmd
      // Open from This Computer… exists only next to Open from Foundry…
      const split = splitsOpen()
      if (id === 'open-local' && !split) return
      const labelKey = typeof node === 'string' ? undefined : node.label
      const payload = typeof node === 'string' ? undefined : node.payload
      const def: CommandDef = COMMANDS[id]
      const ownKey = id === 'open' && split ? 'menuOpenFoundry' : def.menuKey
      let text = label(labelKey ?? ownKey ?? id)
      if (id === 'undo' && state.undoName) text = label('menuUndoNamed', { name: state.undoName })
      const redoText = state.redoName
        ? label('menuRedoNamed', { name: state.redoName })
        : label('menuRedo')
      if (id === 'redo') text = redoText
      if (id === 'repeat' && state.repeat)
        text = state.repeat === 'redo' ? redoText : label('menuRepeat')
      // a command listed a second time under another label leaves the chord to its own item
      const own = labelKey ? undefined : def.accelerator
      const builtIn =
        id === 'paste-match-style'
          ? IS_MAC
            ? 'CmdOrCtrl+Alt+Shift+V'
            : 'CmdOrCtrl+Shift+V'
          : typeof own === 'object'
            ? own[IS_MAC ? 'mac' : 'other']
            : own
      const showsChord = !labelKey || !!payload || !OWN_MENU_ITEM.has(id)
      const accelerator =
        (def.role && id !== 'paste-match-style') || !showsChord
          ? undefined
          : menuAccelerator(overrides, bindingId(id, payload), builtIn)
      // the browser's own edit keys: shown, like every other item's chord
      const roleChord = def.role ? ROLE_CHORDS[def.role as MenuRole] : undefined
      items.push({
        key: `${id}:${payload ?? ''}:${index}`,
        label: text,
        accelerator: accelerator
          ? shownChord(accelerator)
          : roleChord && showsChord
            ? shownChord(roleChord)
            : undefined,
        chord: accelerator || undefined,
        disabled: state.disabled.includes(id),
        checked: def.toggle ? state.checked.includes(id) : undefined,
        run: def.role
          ? () => runRole(def.role as MenuRole)
          : () => dispatchMenuCommand(id as MenuCommand, payload),
      })
      return
    }
    if ('submenu' in node) {
      items.push({
        key: `sub-${node.submenu}`,
        label: label(node.submenu),
        submenu: modelOf(node.items, state, overrides, extras),
      })
      return
    }
    if ('role' in node) {
      items.push({
        key: `role-${node.role}`,
        label: label(node.label),
        run: () => runRole(node.role),
      })
      return
    }
    items.push(...(extras[node.slot] ?? []))
  })
  return items
}

/** the menu as the end-to-end suite reads Electron's application menu */
function forTests(tops: { label: string; items: ItemModel[] }[]): E2eMenuItem[] {
  const items = (list: ItemModel[]): E2eMenuItem[] =>
    list.map((item) =>
      item.separator
        ? { label: '', enabled: true, type: 'separator' }
        : {
            label: item.label,
            enabled: !item.disabled,
            checked: item.checked,
            accelerator: item.chord,
            type: item.submenu ? 'submenu' : item.checked === undefined ? 'normal' : 'checkbox',
            submenu: item.submenu ? items(item.submenu) : undefined,
            click: item.run,
          },
    )
  return tops.map((top) => ({
    label: top.label,
    enabled: true,
    type: 'submenu',
    submenu: items(top.items),
  }))
}

function MenuList({ items, onDone }: { items: ItemModel[]; onDone: () => void }): ReactNode {
  const [openSub, setOpenSub] = useState<string | null>(null)
  return (
    <div
      className="mb-menu"
      role="menu"
      onMouseDown={(e) => {
        e.preventDefault()
        e.stopPropagation()
      }}
    >
      {items.map((item) =>
        item.separator ? (
          <div key={item.key} className="mb-sep" role="separator" />
        ) : (
          <div
            key={item.key}
            role="menuitem"
            aria-disabled={item.disabled || undefined}
            aria-haspopup={item.submenu ? 'menu' : undefined}
            className={`mb-item${item.disabled ? ' is-disabled' : ''}${openSub === item.key ? ' is-open' : ''}`}
            onMouseEnter={() => setOpenSub(item.submenu ? item.key : null)}
            onClick={() => {
              if (item.disabled || item.submenu) return
              onDone()
              item.run?.()
            }}
          >
            <span className="mb-check">{item.checked ? '✓' : ''}</span>
            <span className="mb-label">{item.label}</span>
            <span className="mb-accel">{item.submenu ? '›' : (item.accelerator ?? '')}</span>
            {item.submenu && openSub === item.key ? (
              <MenuList items={item.submenu} onDone={onDone} />
            ) : null}
          </div>
        ),
      )}
    </div>
  )
}

export function MenuBar(): ReactNode {
  const [state, setState] = useState<CommandMenuState>({ checked: [], disabled: [] })
  const [open, setOpen] = useState<number | null>(null)
  const [themes, setThemes] = useState<{ ui: UiTheme; doc: DocTheme }>(() => ({
    ui: getUiTheme(),
    doc: getDocTheme(),
  }))
  const overrides = useKeyOverrides()
  const barRef = useRef<HTMLDivElement>(null)
  const latest = useRef<{ label: string; items: ItemModel[] }[]>([])
  useEffect(() => exposeMenuForTests(() => forTests(latest.current)), [])

  useEffect(() => onCommandState(setState), [])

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
    const onBlur = () => setOpen(null)
    window.addEventListener('mousedown', close, true)
    window.addEventListener('keydown', onKey, true)
    window.addEventListener('blur', onBlur, { once: true })
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('keydown', onKey, true)
      window.removeEventListener('blur', onBlur)
    }
  }, [open])

  const zoomPresets: ItemModel[] = [500, 200, 150, 125, 100, 75, 50, 25, 10].map((pct) => ({
    key: `zoom-${pct}`,
    label: `${pct}%`,
    disabled: state.disabled.includes('zoom-set'),
    run: () => dispatchMenuCommand('zoom-set', String(pct)),
  }))
  const settings: ItemModel[] = [
    { key: 'sep-settings', label: '', separator: true },
    {
      key: 'preferences',
      label: label('menuPreferences'),
      accelerator: shownChord('CmdOrCtrl+,'),
      chord: 'CmdOrCtrl+,',
      run: () => dispatchMenuCommand('preferences'),
    },
  ]
  const pickUi = (ui: UiTheme) => {
    setUiTheme(ui)
    setThemes((t) => ({ ...t, ui }))
  }
  const pickDoc = (doc: DocTheme) => {
    setDocTheme(doc)
    setThemes((t) => ({ ...t, doc }))
  }
  // UI state of the page, not document commands: the browser has no system settings window for these
  const themeMenu: ItemModel = {
    key: 'theme',
    label: label('menuTheme'),
    submenu: [
      ...(['light', 'dark', 'system'] as const).map((ui) => ({
        key: `ui-${ui}`,
        label: label(
          ui === 'light' ? 'menuThemeLight' : ui === 'dark' ? 'menuThemeDark' : 'menuThemeSystem',
        ),
        checked: themes.ui === ui,
        run: () => pickUi(ui),
      })),
      { key: 'sep-doc', label: '', separator: true },
      ...(['follow', 'light', 'dark'] as const).map((doc) => ({
        key: `doc-${doc}`,
        label: label(
          doc === 'follow'
            ? 'menuPageFollowsTheme'
            : doc === 'light'
              ? 'menuLightPage'
              : 'menuDarkPage',
        ),
        checked: themes.doc === doc,
        run: () => pickDoc(doc),
      })),
    ],
  }

  const tops = DOCS_MENU.map((top) => {
    const items = modelOf(top.items, state, overrides, {
      'zoom-presets': zoomPresets,
      'settings-off-mac': settings,
    })
    if (top.label === 'menuView')
      items.push({ key: 'sep-theme', label: '', separator: true }, themeMenu)
    return { label: label(top.label), items }
  })
  // Help, which the desktop added after the shared layout
  tops.push({
    label: label('menuHelp'),
    items: modelOf(['tell-me', 'shortcuts'], state, overrides, {
      'zoom-presets': zoomPresets,
      'settings-off-mac': settings,
    }),
  })

  latest.current = tops

  return (
    <div className="mb-bar" ref={barRef} role="menubar">
      {tops.map((top, index) => (
        <div
          key={top.label}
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
          {top.label}
          {open === index ? <MenuList items={top.items} onDone={() => setOpen(null)} /> : null}
        </div>
      ))}
    </div>
  )
}
