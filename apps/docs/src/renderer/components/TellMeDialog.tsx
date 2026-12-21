/**
 * Tell Me: a search box over every command (see tell-me.ts). Arrow keys pick,
 * Enter runs, Esc closes. A command the menu bar shows greyed out is listed
 * greyed out here and does not run.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import type { CommandId } from '../../shared/commands'
import { useI18n } from '../i18n/locale'
import { useKeyOverrides } from '../key-layer'
import {
  bindingCommand,
  effectiveChords,
  formatChord,
  listKeyCommands,
  type MenuCatalogEntry,
} from '../keybindings'
import {
  dedupeCommands,
  noteCommandRun,
  recentCommandIds,
  searchCommands,
  type TellMeItem,
} from '../tell-me'
import { IconSearch } from './icons'
import { useModalKeys } from './modal-keys'

export function TellMeDialog({
  disabled,
  onRun,
  onClose,
}: {
  /** the commands the menu bar shows greyed out */
  disabled: readonly CommandId[]
  /** runs the binding (a command id, or `command:payload`) once the dialog has closed */
  onRun: (bindingId: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const overrides = useKeyOverrides()
  const [catalog, setCatalog] = useState<MenuCatalogEntry[]>([])
  const [query, setQuery] = useState('')
  const [active, setActive] = useState(0)
  const listRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    let live = true
    void window.desktop
      ?.keyCatalog?.()
      .then((entries) => live && setCatalog(entries))
      .catch(() => undefined)
    return () => {
      live = false
    }
  }, [])

  // t changes identity each render: the list is rebuilt only when the catalog arrives
  const commands = useMemo(
    () => dedupeCommands(listKeyCommands(catalog, t)).filter((item) => item.id !== 'tell-me'),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [catalog],
  )
  const recent = recentCommandIds()
    .map((id) => commands.find((item) => item.id === id))
    .filter((item): item is TellMeItem => item !== undefined)
  const typed = query.trim() !== ''
  const rows = typed ? searchCommands(commands, query) : recent

  useEffect(() => setActive(0), [query])
  useEffect(() => {
    listRef.current
      ?.querySelector<HTMLElement>(`[data-index="${active}"]`)
      ?.scrollIntoView({ block: 'nearest' })
  }, [active])

  const isDisabled = (item: TellMeItem) => {
    const cmd = bindingCommand(item.id)?.cmd
    return cmd !== undefined && disabled.includes(cmd)
  }

  const run = (item: TellMeItem | undefined) => {
    if (!item || isDisabled(item)) return
    noteCommandRun(item.id)
    onClose()
    onRun(item.id)
  }

  const onInputKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault()
      if (rows.length === 0) return
      const step = e.key === 'ArrowDown' ? 1 : -1
      setActive((i) => (i + step + rows.length) % rows.length)
    } else if (e.key === 'Enter') {
      e.preventDefault()
      run(rows[active])
    }
  }

  const chordOf = (id: string) =>
    effectiveChords(overrides, id)
      .map((chord) => formatChord(chord))
      .join(' / ')

  return (
    <div
      className="modal-backdrop tm-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal modal-tellme" role="dialog" aria-label={t('appTellMeTitle')}>
        <div className="tm-field">
          <IconSearch size={15} />
          <input
            type="search"
            className="tm-input"
            placeholder={t('appTellMePlaceholder')}
            value={query}
            autoFocus
            role="combobox"
            aria-expanded={rows.length > 0}
            aria-controls="tm-list"
            aria-activedescendant={rows[active] ? `tm-row-${active}` : undefined}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={onInputKey}
          />
        </div>
        <div className="tm-list" id="tm-list" role="listbox" ref={listRef}>
          {!typed && rows.length > 0 && <div className="tm-heading">{t('appTellMeRecent')}</div>}
          {rows.map((item, index) => {
            const off = isDisabled(item)
            const keys = chordOf(item.id)
            return (
              <div
                key={item.id}
                id={`tm-row-${index}`}
                data-index={index}
                role="option"
                aria-selected={index === active}
                aria-disabled={off || undefined}
                className={`tm-row${index === active ? ' is-active' : ''}${off ? ' is-off' : ''}`}
                onMouseMove={() => index !== active && setActive(index)}
                onMouseDown={(e) => e.preventDefault()}
                // command-exempt: runs the picked command through onRun, which is runCommand
                onClick={() => run(item)}
              >
                <span className="tm-label">
                  {item.label}
                  {item.path && item.path !== item.label && (
                    <span className="tm-path">{item.path}</span>
                  )}
                </span>
                {keys && <kbd className="tm-keys">{keys}</kbd>}
              </div>
            )
          })}
          {typed && rows.length === 0 && <p className="tm-empty">{t('appTellMeNone')}</p>}
          {!typed && rows.length === 0 && <p className="tm-empty">{t('appTellMeHint')}</p>}
        </div>
      </div>
    </div>
  )
}
