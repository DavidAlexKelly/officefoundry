/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { BusyIndicator, currentBusy, startBusy, withBusy, type BusyHandle } from '../src/busy'
import { ProgressBar, createLoadingCard, progressPercent } from '../src/progress-bar'

let host: HTMLDivElement
let root: ReturnType<typeof createRoot>

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

describe('ProgressBar', () => {
  it('fills with the share done and never shows 100 before the end', () => {
    expect(progressPercent(0.426)).toBe(42)
    expect(progressPercent(1)).toBe(99)
    expect(progressPercent(-1)).toBe(0)
    expect(progressPercent(Number.NaN)).toBe(0)
    act(() => root.render(createElement(ProgressBar, { value: 0.5, label: 'Saving' })))
    const bar = host.querySelector('[role="progressbar"]')!
    expect(bar.getAttribute('aria-valuenow')).toBe('50')
    expect(host.querySelector<HTMLElement>('.gx-progress-fill')!.style.width).toBe('50%')
  })

  it('slides when the work has no count', () => {
    act(() => root.render(createElement(ProgressBar, { label: 'Opening' })))
    const bar = host.querySelector('[role="progressbar"]')!
    expect(bar.classList.contains('gx-progress-indeterminate')).toBe(true)
    expect(bar.hasAttribute('aria-valuenow')).toBe(false)
  })

  it('has a DOM twin for pages without React', () => {
    const card = createLoadingCard('Opening PDF…')
    const bar = card.element.querySelector('[role="progressbar"]')!
    expect(card.element.textContent).toContain('Opening PDF…')
    expect(bar.classList.contains('gx-progress-indeterminate')).toBe(true)
    card.update('Converting… 30%', 0.3)
    expect(bar.getAttribute('aria-valuenow')).toBe('30')
    expect(card.element.querySelector<HTMLElement>('.gx-progress-fill')!.style.width).toBe('30%')
  })
})

describe('busy work', () => {
  it('shows the newest task and clears when each ends', async () => {
    const first = startBusy({ label: 'Saving…' })
    const second = startBusy({ label: 'Exporting…' })
    expect(currentBusy()?.label).toBe('Exporting…')
    second.update({ value: 0.5 })
    expect(currentBusy()?.value).toBe(0.5)
    second.done()
    expect(currentBusy()?.label).toBe('Saving…')
    first.done()
    expect(currentBusy()).toBeNull()
    // withBusy takes its bar down even when the work fails
    await expect(
      withBusy({ label: 'Converting…' }, async () => {
        throw new Error('boom')
      }),
    ).rejects.toThrow('boom')
    expect(currentBusy()).toBeNull()
  })

  it('shows a bar only for work that outlasts the delay', () => {
    vi.useFakeTimers()
    act(() => root.render(createElement(BusyIndicator, { delayMs: 200 })))
    let quick!: BusyHandle
    act(() => {
      quick = startBusy({ label: 'Quick' })
    })
    act(() => vi.advanceTimersByTime(100))
    act(() => quick.done())
    act(() => vi.advanceTimersByTime(500))
    expect(host.textContent).toBe('')

    let slow!: BusyHandle
    act(() => {
      slow = startBusy({ label: 'Converting PDF…', value: 0.2, blocking: true })
    })
    act(() => vi.advanceTimersByTime(250))
    expect(host.querySelector('.gx-busy-backdrop')).not.toBeNull()
    expect(host.textContent).toContain('Converting PDF…')
    act(() => slow.done())
    expect(host.textContent).toBe('')

    let background!: BusyHandle
    act(() => {
      background = startBusy({ label: 'Saving…' })
    })
    act(() => vi.advanceTimersByTime(250))
    expect(host.querySelector('.gx-busy-toast')).not.toBeNull()
    act(() => background.done())
  })
})
