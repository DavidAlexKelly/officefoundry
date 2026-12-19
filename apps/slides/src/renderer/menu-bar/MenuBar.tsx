import { useEffect, useRef, useState, type ReactNode } from 'react'
import { exposeMenuForTests, type E2eMenuItem } from '@genoffice/host/e2e'
import {
  COMMANDS,
  acceleratorFor,
  type CommandDef,
  type CommandId,
  type CommandMenuState,
} from '../../shared/commands'
import { MENU_LAYOUT, type MenuNode, type MenuSlot } from '../../shared/menu-layout'
import { webContents } from '../../browser/electron'
import { onCommandState } from '../../browser/menu-state'
import { isMenuStringKey, tMenu } from '../../main/i18n/strings-menu'
import { splitsOpen } from '../open-split'
import { tm } from '../../main/i18n-main'
import './menu-bar.css'

/**
 * The Slides menu bar, drawn in the page. The desktop build turned the same
 * layout (shared/menu-layout.ts) into the native menu; every item here sends
 * the command the native item sent (`slides:menu`), so the editor handles a
 * menu pick exactly as it did there. Checks and greyed-out items follow the
 * state the editor reports (browser/menu-state.ts).
 */

const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform)

const HOST_LABELS: Record<string, string> = {
  menuSelectAll: 'Select All',
  menuWindow: 'Window',
}

function text(key: string): string {
  if (HOST_LABELS[key]) return HOST_LABELS[key]
  if (isMenuStringKey(key)) return tMenu(key)
  const main = tm(key as Parameters<typeof tm>[0])
  return main && main !== key ? main : key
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
  return [...['Ctrl', 'Alt', 'Shift'].filter((m) => parts.includes(m)), key].join('+')
}

const send = (id: CommandId, payload?: string) =>
  webContents.fromId(1)?.send('slides:menu', id, payload, false)

const isDisabled = (state: CommandMenuState, id: CommandId, payload?: string): boolean =>
  !!state.disabled &&
  (state.disabled.includes(id) ||
    (payload !== undefined && state.disabled.includes(`${id}:${payload}`)))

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

/** a new, empty deck in another tab: the page shows one deck at a time */
function newPresentation(): void {
  const url = new URL(location.href)
  for (const key of ['document', 'objectId', 'draft']) url.searchParams.delete(key)
  window.open(url.href, '_blank', 'noopener')
}

/** the desktop-only entries (recent files, window list, quit, developer tools) have no page equivalent */
function slotItems(slot: MenuSlot): ItemModel[] {
  if (slot === 'new-presentation')
    return [{ key: 'slot-new', label: tMenu('menuNewPresentation'), run: newPresentation }]
  return []
}

function modelOf(nodes: readonly MenuNode[], state: CommandMenuState): ItemModel[] {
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
      const payload = typeof node === 'string' ? undefined : node.payload
      const def: CommandDef = COMMANDS[id]
      const ownKey = id === 'open' && split ? 'menuOpenFoundry' : (def.menuKey ?? id)
      const labelKey = typeof node === 'string' ? ownKey : node.label
      const accelerator = payload === undefined ? acceleratorFor(id, IS_MAC) : undefined
      items.push({
        key: `${id}:${payload ?? ''}:${index}`,
        label: text(labelKey),
        accelerator: accelerator ? shownChord(accelerator) : undefined,
        chord: accelerator || undefined,
        disabled: isDisabled(state, id, payload),
        checked: def.toggle ? state.checked.includes(id) : undefined,
        run: () => send(id, payload),
      })
      return
    }
    if ('submenu' in node) {
      const submenu = modelOf(node.items, state)
      if (submenu.some((item) => !item.separator))
        items.push({
          key: `sub-${node.submenu}`,
          label: text(node.submenu),
          submenu,
          disabled: submenu.every((item) => item.separator || item.disabled),
        })
      return
    }
    if ('role' in node) {
      items.push({
        key: `role-${node.role}`,
        label: text(node.label),
        run: () => document.execCommand(node.role),
      })
      return
    }
    items.push(...slotItems(node.slot))
  })
  // no separator at either end or two in a row once the desktop-only slots are gone
  return items.filter(
    (item, i, all) => !item.separator || (i > 0 && i < all.length - 1 && !all[i - 1].separator),
  )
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
            onMouseEnter={() => setOpenSub(item.submenu && !item.disabled ? item.key : null)}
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
    window.addEventListener('blur', onBlur)
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('keydown', onKey, true)
      window.removeEventListener('blur', onBlur)
    }
  }, [open])

  const tops = MENU_LAYOUT.map((top) => ({
    label: text(top.label),
    items: modelOf(top.items, state),
  })).filter((top) => top.items.length > 0)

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
