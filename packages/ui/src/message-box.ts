/**
 * Electron's dialog.showMessageBox, drawn in the page: a modal with the
 * message, its detail and one button per choice. Resolves with the index of
 * the button pressed (Escape picks cancelId).
 */
import './message-box.css'

export interface MessageBoxOptions {
  type?: 'none' | 'info' | 'error' | 'question' | 'warning'
  title?: string
  message: string
  detail?: string
  buttons?: string[]
  defaultId?: number
  cancelId?: number
  checkboxLabel?: string
  checkboxChecked?: boolean
  noLink?: boolean
}

export interface MessageBoxReturnValue {
  response: number
  checkboxChecked: boolean
}

let chain: Promise<unknown> = Promise.resolve()

/**
 * Under the end-to-end suite (e2e/, which defines window.GENOFFICE_E2E before
 * the page loads) a box is answered by the suite's stand-in for Electron's
 * dialog.showMessageBox, as the desktop build's native boxes were.
 */
function suiteAnswer(options: MessageBoxOptions): Promise<MessageBoxReturnValue> | null {
  const seam = (window as { GENOFFICE_E2E?: { messageBox?: unknown } }).GENOFFICE_E2E
  if (typeof seam?.messageBox !== 'function') return null
  const answer = seam.messageBox as (
    options: MessageBoxOptions,
  ) => Promise<MessageBoxReturnValue | null>
  return answer({ ...options }).then((value) => value ?? openBox(options))
}

export function showMessageBox(options: MessageBoxOptions): Promise<MessageBoxReturnValue> {
  // one box at a time, like a modal system dialog
  const next = chain.then(() => suiteAnswer(options) ?? openBox(options))
  chain = next.catch(() => undefined)
  return next
}

function openBox(options: MessageBoxOptions): Promise<MessageBoxReturnValue> {
  return new Promise((resolve) => {
    const buttons = options.buttons?.length ? options.buttons : ['OK']
    const cancelId = options.cancelId ?? (buttons.length > 1 ? buttons.length - 1 : 0)
    const defaultId = options.defaultId ?? 0
    const previousFocus = document.activeElement as HTMLElement | null

    const backdrop = document.createElement('div')
    backdrop.className = 'mbx-backdrop'
    const box = document.createElement('div')
    box.className = `mbx mbx-${options.type ?? 'none'}`
    box.setAttribute('role', 'alertdialog')
    box.setAttribute('aria-modal', 'true')

    const message = document.createElement('div')
    message.className = 'mbx-message'
    message.id = `mbx-${Date.now()}`
    message.textContent = options.message
    box.setAttribute('aria-labelledby', message.id)
    box.append(message)
    if (options.detail) {
      const detail = document.createElement('div')
      detail.className = 'mbx-detail'
      detail.textContent = options.detail
      box.append(detail)
    }
    let checkbox: HTMLInputElement | null = null
    if (options.checkboxLabel) {
      const label = document.createElement('label')
      label.className = 'mbx-check'
      checkbox = document.createElement('input')
      checkbox.type = 'checkbox'
      checkbox.checked = !!options.checkboxChecked
      label.append(checkbox, document.createTextNode(` ${options.checkboxLabel}`))
      box.append(label)
    }
    const row = document.createElement('div')
    row.className = 'mbx-buttons'
    const finish = (response: number) => {
      document.removeEventListener('keydown', onKey, true)
      backdrop.remove()
      previousFocus?.focus?.()
      resolve({ response, checkboxChecked: checkbox?.checked ?? false })
    }
    const els = buttons.map((text, index) => {
      const button = document.createElement('button')
      button.type = 'button'
      button.className = index === defaultId ? 'mbx-button mbx-default' : 'mbx-button'
      button.textContent = text
      button.addEventListener('click', () => finish(index))
      return button
    })
    row.append(...els)
    box.append(row)
    backdrop.append(box)

    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        event.stopPropagation()
        finish(cancelId)
      } else if (event.key === 'Tab') {
        // keep focus inside the box
        const at = els.indexOf(document.activeElement as HTMLButtonElement)
        const step = event.shiftKey ? -1 : 1
        event.preventDefault()
        els[(at + step + els.length) % els.length]?.focus()
      }
      event.stopPropagation()
    }
    document.addEventListener('keydown', onKey, true)
    document.body.append(backdrop)
    els[defaultId]?.focus()
  })
}

/** a plain <input type=file> picker for files that are not host documents */
export function pickLocalFiles(accept: readonly string[], multiple: boolean): Promise<File[]> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.multiple = multiple
    if (accept.length && !accept.includes('*')) input.accept = accept.map((e) => `.${e}`).join(',')
    input.style.display = 'none'
    let done = false
    const finish = (files: File[]) => {
      if (done) return
      done = true
      input.remove()
      resolve(files)
    }
    input.addEventListener('change', () => finish([...(input.files ?? [])]))
    input.addEventListener('cancel', () => finish([]))
    document.body.append(input)
    input.click()
  })
}

export interface PromptNameOptions {
  message: string
  /** the name the box starts with, selected */
  defaultValue: string
  okLabel?: string
  cancelLabel?: string
  /** the file type the name is for, e.g. `thmx`: what a desktop save dialog would add */
  extension?: string
}

/**
 * A name asked for in the page, where the desktop build asked through a save
 * dialog: resolves with the trimmed name, or null when cancelled. Under the
 * end-to-end suite the suite's stand-in for that save dialog answers it.
 */
export function promptName(options: PromptNameOptions): Promise<string | null> {
  const seam = (window as { GENOFFICE_E2E?: { promptName?: unknown } }).GENOFFICE_E2E
  const answer =
    typeof seam?.promptName === 'function'
      ? (seam.promptName as (options: PromptNameOptions) => Promise<string | null | undefined>)
      : null
  const next = chain.then(async () => {
    const suite = answer ? await answer({ ...options }) : undefined
    return suite === undefined ? openPrompt(options) : suite
  })
  chain = next.catch(() => undefined)
  return next
}

function openPrompt(options: PromptNameOptions): Promise<string | null> {
  return new Promise((resolve) => {
    const previousFocus = document.activeElement as HTMLElement | null
    const backdrop = document.createElement('div')
    backdrop.className = 'mbx-backdrop'
    const box = document.createElement('form')
    box.className = 'mbx mbx-question mbx-prompt'
    box.setAttribute('role', 'dialog')
    box.setAttribute('aria-modal', 'true')
    const message = document.createElement('label')
    message.className = 'mbx-message'
    message.textContent = options.message
    const input = document.createElement('input')
    input.type = 'text'
    input.className = 'mbx-input'
    input.name = 'name'
    input.value = options.defaultValue
    input.setAttribute('aria-label', options.message)
    message.append(input)
    box.append(message)
    const row = document.createElement('div')
    row.className = 'mbx-buttons'
    const ok = document.createElement('button')
    ok.type = 'submit'
    ok.className = 'mbx-button mbx-default'
    ok.textContent = options.okLabel ?? 'Save'
    const cancel = document.createElement('button')
    cancel.type = 'button'
    cancel.className = 'mbx-button'
    cancel.textContent = options.cancelLabel ?? 'Cancel'
    row.append(ok, cancel)
    box.append(row)
    backdrop.append(box)
    const finish = (value: string | null) => {
      document.removeEventListener('keydown', onKey, true)
      backdrop.remove()
      previousFocus?.focus?.()
      resolve(value)
    }
    const sync = () => {
      ok.disabled = !input.value.trim()
    }
    input.addEventListener('input', sync)
    sync()
    box.addEventListener('submit', (event) => {
      event.preventDefault()
      const value = input.value.trim()
      if (value) finish(value)
    })
    cancel.addEventListener('click', () => finish(null))
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        finish(null)
      }
      event.stopPropagation()
    }
    document.addEventListener('keydown', onKey, true)
    document.body.append(backdrop)
    input.focus()
    input.select()
  })
}
