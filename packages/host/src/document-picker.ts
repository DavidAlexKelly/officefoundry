/**
 * File ▸ Open for documents kept in a host (Foundry objects): a list to choose
 * from, a search box, and "From this computer…" for a local file. Plain DOM,
 * styled with the suite's theme tokens, so every editor can show it without
 * a UI framework. Its keys are handled on the dialog itself, never on the
 * window, so it works the same over Word, its PDF editor, Excel and PowerPoint.
 */

export interface PickerItem {
  id: string
  name: string
  /** a second line, e.g. when it was last changed */
  detail?: string
}

export interface PickerPage {
  items: PickerItem[]
  /** pass back to list() for the next page; null when there is none */
  next: string | null
}

export interface PickerOptions {
  title: string
  /** extensions with the dot, e.g. ['.docx', '.pdf']; items with other names are not shown */
  accept: readonly string[]
  /** one page of documents whose names match `query` ('' for all) */
  list(query: string, pageToken: string | null): Promise<PickerPage>
  /** show "From this computer…" (default true) */
  offerLocal?: boolean
}

export type PickerChoice = { kind: 'object'; id: string; name: string } | { kind: 'local' } | null

/** the dialog's text (the host package carries no i18n catalogue; the UI is English) */
export const PICKER_TEXT = {
  search: 'Search by name',
  loading: 'Loading…',
  empty: 'No documents found.',
  failed: 'The document list could not be loaded: {error}',
  more: 'Show more',
  local: 'From this computer…',
  cancel: 'Cancel',
  open: 'Open',
} as const

const STYLE_ID = 'gx-docpick-style'
const CSS = `
.gx-docpick-backdrop{position:fixed;inset:0;z-index:2147483000;display:flex;align-items:center;justify-content:center;background:var(--color-bg-overlay);font-family:var(--gs-font-sans,system-ui,sans-serif)}
.gx-docpick{display:flex;flex-direction:column;width:min(560px,calc(100vw - 32px));max-height:min(560px,calc(100vh - 32px));background:var(--surface);color:var(--text);border:1px solid var(--border);border-radius:var(--radius-8,8px);box-shadow:var(--shadow-modal-strong)}
.gx-docpick h2{margin:0;padding:16px 20px 8px;font-size:16px;font-weight:600}
.gx-docpick input{margin:0 20px 8px;padding:7px 10px;font:inherit;font-size:13px;color:var(--text);background:var(--surface);border:1px solid var(--border-strong);border-radius:var(--radius-6,6px);outline:none}
.gx-docpick input:focus{border-color:var(--accent,var(--color-border-brand))}
.gx-docpick ul{flex:1;min-height:120px;margin:0;padding:4px 12px;list-style:none;overflow:auto;border-top:1px solid var(--border-subtle);border-bottom:1px solid var(--border-subtle)}
.gx-docpick li{display:flex;flex-direction:column;gap:2px;padding:7px 8px;border-radius:var(--radius-6,6px);cursor:default;font-size:13px}
.gx-docpick li:hover{background:var(--hover)}
.gx-docpick li[aria-selected=true]{background:var(--active-bg)}
.gx-docpick li small{color:var(--text-secondary);font-size:11px}
.gx-docpick .gx-docpick-status{padding:12px 8px;color:var(--text-secondary);font-size:13px}
.gx-docpick footer{display:flex;align-items:center;gap:8px;padding:12px 20px}
.gx-docpick footer .gx-docpick-spacer{flex:1}
.gx-docpick button{font:inherit;font-size:13px;padding:6px 14px;border-radius:var(--radius-6,6px);border:1px solid var(--border-strong);background:var(--surface);color:var(--text);cursor:pointer}
.gx-docpick button:hover:not(:disabled){background:var(--hover)}
.gx-docpick button:disabled{opacity:.5;cursor:default}
.gx-docpick button.gx-docpick-primary{background:var(--color-btn-primary);border-color:var(--color-btn-primary);color:var(--color-btn-primary-text)}
.gx-docpick button.gx-docpick-primary:hover:not(:disabled){background:var(--color-btn-primary-hover)}
.gx-docpick li.gx-docpick-more{align-items:flex-start;cursor:default}
.gx-docpick li.gx-docpick-more:hover{background:none}
`

function installStyle(): void {
  if (document.getElementById(STYLE_ID)) return
  const style = document.createElement('style')
  style.id = STYLE_ID
  style.textContent = CSS
  document.head.appendChild(style)
}

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  props: Partial<HTMLElementTagNameMap[K]> = {},
  ...children: Array<Node | string>
): HTMLElementTagNameMap[K] {
  const node = Object.assign(document.createElement(tag), props)
  node.append(...children)
  return node
}

/** a name with one of the extensions, or with none (the type is then unknown, so it is shown) */
export function matchesAccept(name: string, accept: readonly string[]): boolean {
  if (accept.length === 0 || !/\.[a-z0-9]{1,5}$/i.test(name)) return true
  const lower = name.toLowerCase()
  return accept.some((ext) => lower.endsWith(ext.toLowerCase()))
}

export function showDocumentPicker(options: PickerOptions): Promise<PickerChoice> {
  installStyle()
  return new Promise((resolve) => {
    const previousFocus = document.activeElement as HTMLElement | null
    const search = el('input', { type: 'search', placeholder: PICKER_TEXT.search })
    search.setAttribute('aria-label', PICKER_TEXT.search)
    const list = el('ul', { role: 'listbox' } as Partial<HTMLUListElement>)
    const openButton = el('button', {
      type: 'button',
      className: 'gx-docpick-primary',
      textContent: PICKER_TEXT.open,
      disabled: true,
    })
    const localButton = el('button', { type: 'button', textContent: PICKER_TEXT.local })
    const cancelButton = el('button', { type: 'button', textContent: PICKER_TEXT.cancel })
    const title = el('h2', { id: 'gx-docpick-title', textContent: options.title })
    const dialog = el(
      'div',
      { className: 'gx-docpick', role: 'dialog' } as Partial<HTMLDivElement>,
      title,
      search,
      list,
      el(
        'footer',
        {},
        ...(options.offerLocal === false ? [] : [localButton]),
        el('span', { className: 'gx-docpick-spacer' }),
        cancelButton,
        openButton,
      ),
    )
    dialog.setAttribute('aria-modal', 'true')
    dialog.setAttribute('aria-labelledby', title.id)
    const backdrop = el('div', { className: 'gx-docpick-backdrop' }, dialog)

    let items: PickerItem[] = []
    let selected = -1
    let next: string | null = null
    let query = ''
    let request = 0
    let settled = false

    function finish(choice: PickerChoice): void {
      if (settled) return
      settled = true
      backdrop.remove()
      previousFocus?.focus?.()
      resolve(choice)
    }

    function select(index: number): void {
      selected = index
      list.querySelectorAll<HTMLLIElement>('li[data-index]').forEach((li) => {
        const on = Number(li.dataset.index) === index
        li.setAttribute('aria-selected', String(on))
        if (on) li.scrollIntoView?.({ block: 'nearest' })
      })
      openButton.disabled = selected < 0
    }

    function openSelected(): void {
      const item = items[selected]
      if (item) finish({ kind: 'object', id: item.id, name: item.name })
    }

    function status(text: string): HTMLLIElement {
      return el('li', { className: 'gx-docpick-status', textContent: text })
    }

    function render(state: 'loading' | 'ready' | { error: string }): void {
      list.replaceChildren()
      items.forEach((item, index) => {
        const li = el(
          'li',
          { role: 'option' } as Partial<HTMLLIElement>,
          el('span', { textContent: item.name }),
        )
        if (item.detail) li.append(el('small', { textContent: item.detail }))
        li.dataset.index = String(index)
        li.setAttribute('aria-selected', String(index === selected))
        li.addEventListener('click', () => select(index))
        li.addEventListener('dblclick', () => {
          select(index)
          openSelected()
        })
        list.append(li)
      })
      if (state === 'loading') list.append(status(PICKER_TEXT.loading))
      else if (state !== 'ready')
        list.append(status(PICKER_TEXT.failed.replace('{error}', state.error)))
      else if (items.length === 0) list.append(status(PICKER_TEXT.empty))
      if (state === 'ready' && next) {
        const more = el('button', { type: 'button', textContent: PICKER_TEXT.more })
        more.addEventListener('click', () => void load(false))
        list.append(el('li', { className: 'gx-docpick-more' }, more))
      }
    }

    async function load(fresh: boolean): Promise<void> {
      const mine = ++request
      if (fresh) {
        items = []
        next = null
        select(-1)
      }
      render('loading')
      try {
        // a page can hold only files of other types: keep reading until
        // something to show turns up or the list ends
        let token = fresh ? null : next
        let found: PickerItem[] = []
        for (let pages = 0; pages < 5; pages++) {
          const page = await options.list(query, token)
          if (mine !== request) return
          found = found.concat(
            page.items.filter((item) => matchesAccept(item.name, options.accept)),
          )
          token = page.next
          if (found.length > 0 || !token) break
        }
        items = items.concat(found)
        next = token
        render('ready')
        if (selected < 0 && items.length > 0 && fresh) select(0)
      } catch (error) {
        if (mine !== request) return
        render({ error: error instanceof Error ? error.message : String(error) })
      }
    }

    let searchTimer: number | undefined
    search.addEventListener('input', () => {
      window.clearTimeout(searchTimer)
      searchTimer = window.setTimeout(() => {
        query = search.value.trim()
        void load(true)
      }, 250)
    })
    openButton.addEventListener('click', openSelected)
    localButton.addEventListener('click', () => finish({ kind: 'local' }))
    cancelButton.addEventListener('click', () => finish(null))
    backdrop.addEventListener('mousedown', (event) => {
      if (event.target === backdrop) finish(null)
    })
    dialog.addEventListener('keydown', (event) => {
      // the editor behind the dialog sees none of its keys
      event.stopPropagation()
      if (event.key === 'Escape') {
        event.preventDefault()
        finish(null)
      } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
        event.preventDefault()
        if (items.length === 0) return
        const step = event.key === 'ArrowDown' ? 1 : -1
        select(Math.max(0, Math.min(items.length - 1, selected + step)))
      } else if (event.key === 'Enter' && event.target !== localButton) {
        if (event.target instanceof HTMLButtonElement && event.target !== openButton) return
        event.preventDefault()
        openSelected()
      }
    })
    for (const type of ['keyup', 'keypress'] as const)
      dialog.addEventListener(type, (event) => event.stopPropagation())

    document.body.append(backdrop)
    search.focus()
    void load(true)
  })
}
