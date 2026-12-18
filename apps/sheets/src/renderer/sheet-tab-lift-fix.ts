/// Univer's sheet tab lifts itself out of the bar while it is dragged, copying
/// its computed look into inline styles, and puts them back on drop. A
/// double-click to rename can start that lift twice, so one copy survives:
/// the renamed tab keeps the active tab's bold accent text and white fill
/// after another sheet is picked. After any tab change, a tab that is not
/// selected and not being dragged loses whatever the lift left behind.

const TAB_SELECTOR = '[data-u-comp="slide-tab-item"]'

/** the inline properties Univer's lift writes (SlideTabItem.enableFixed) */
const LIFT_PROPERTIES = [
  'position',
  'left',
  'top',
  'width',
  'height',
  'background',
  'padding',
  'box-sizing',
  'font-size',
  'font-family',
  'font-weight',
  'color',
  'border-radius',
] as const

const TAB_COMMAND = /set-worksheet-(name|activate|active)|worksheet-order/

/** strip stale lift styles from every unselected tab still in the bar */
export function clearStaleTabLifts(root: ParentNode = document): void {
  for (const tab of root.querySelectorAll<HTMLElement>(TAB_SELECTOR)) {
    // a tab hanging off <body> is mid-drag: its inline styles are live
    if (tab.parentElement === document.body) continue
    if (tab.getAttribute('aria-selected') === 'true') continue
    // React styles a coloured tab inline too, but never sets a font: only a
    // leftover lift does
    if (!tab.style.fontWeight && !tab.style.fontFamily) continue
    for (const property of LIFT_PROPERTIES) tab.style.removeProperty(property)
  }
}

export function installSheetTabLiftFix(api: {
  onCommandExecuted: (listener: (command: { id?: string }) => void) => unknown
}): void {
  api.onCommandExecuted((command) => {
    if (!command?.id || !TAB_COMMAND.test(command.id)) return
    // the tab re-renders after the command; clean up once it has
    requestAnimationFrame(() => clearStaleTabLifts())
  })
}
