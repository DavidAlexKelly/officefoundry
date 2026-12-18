/**
 * Loading feedback shared by the apps: a bar that fills with the work done
 * when there is a count, and slides when there is none. Everything slow the
 * user starts (opening, converting, saving, exporting) shows one.
 */

export interface ProgressBarProps {
  /** share done, 0–1; omitted for work without a count (the bar slides) */
  readonly value?: number | undefined
  /** accessible name */
  readonly label?: string | undefined
  readonly className?: string | undefined
}

/** whole percent done; never 100 before the work has finished */
export function progressPercent(value: number): number {
  if (!Number.isFinite(value)) return 0
  return Math.min(99, Math.max(0, Math.floor(value * 100)))
}

export function ProgressBar({ value, label, className }: ProgressBarProps): React.JSX.Element {
  const determinate = value !== undefined
  const percent = determinate ? progressPercent(value) : undefined
  return (
    <div
      className={`gx-progress${determinate ? '' : ' gx-progress-indeterminate'}${className ? ` ${className}` : ''}`}
      role="progressbar"
      aria-label={label}
      aria-valuemin={0}
      aria-valuemax={100}
      aria-valuenow={percent}
    >
      <div
        className="gx-progress-fill"
        style={determinate ? { width: `${percent}%` } : undefined}
      />
    </div>
  )
}

export interface LoadingCardProps {
  /** the line above the bar ("Opening…", "Converting PDF… 40%") */
  readonly label: string
  /** share done, 0–1; omitted for work without a count */
  readonly value?: number | undefined
  readonly className?: string | undefined
  readonly children?: React.ReactNode
}

/** a line of text over a progress bar, for "Opening…" screens and overlays */
export function LoadingCard({
  label,
  value,
  className,
  children,
}: LoadingCardProps): React.JSX.Element {
  return (
    <div
      className={`gx-loading${className ? ` ${className}` : ''}`}
      role="status"
      aria-live="polite"
    >
      <div className="gx-loading-label">{label}</div>
      <ProgressBar value={value} label={label} />
      {children}
    </div>
  )
}

/** the thin bar along the top of the window while background work runs */
export function TopProgress({
  value,
  label,
}: {
  readonly value?: number | undefined
  readonly label?: string | undefined
}): React.JSX.Element {
  return (
    <div className="gx-top-progress">
      <ProgressBar value={value} label={label} />
    </div>
  )
}

/**
 * The same card for pages that are not React (Word's PDF frame overlay):
 * returns the element and a setter for its label and progress.
 */
export function createLoadingCard(label: string): {
  element: HTMLDivElement
  update(label: string, value?: number): void
} {
  const element = document.createElement('div')
  element.className = 'gx-loading'
  element.setAttribute('role', 'status')
  element.setAttribute('aria-live', 'polite')
  const text = document.createElement('div')
  text.className = 'gx-loading-label'
  const bar = document.createElement('div')
  bar.setAttribute('role', 'progressbar')
  bar.setAttribute('aria-valuemin', '0')
  bar.setAttribute('aria-valuemax', '100')
  const fill = document.createElement('div')
  fill.className = 'gx-progress-fill'
  bar.appendChild(fill)
  element.append(text, bar)
  const update = (next: string, value?: number): void => {
    text.textContent = next
    bar.setAttribute('aria-label', next)
    if (value === undefined) {
      bar.className = 'gx-progress gx-progress-indeterminate'
      bar.removeAttribute('aria-valuenow')
      fill.style.removeProperty('width')
    } else {
      const percent = progressPercent(value)
      bar.className = 'gx-progress'
      bar.setAttribute('aria-valuenow', String(percent))
      fill.style.width = `${percent}%`
    }
  }
  update(label)
  return { element, update }
}
