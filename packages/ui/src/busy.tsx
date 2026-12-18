/**
 * What the app is busy with, for the loading bar: every slow thing the user
 * starts (open, convert, save, export) runs inside withBusy() or between
 * startBusy() and its done(), and <BusyIndicator/> shows the newest one.
 * Blocking work (a conversion whose result replaces what is on screen) dims
 * the window under a card; background work (a save, an export) shows a small
 * card at the bottom. Work that ends quickly never flashes either.
 */
import { useEffect, useState, useSyncExternalStore } from 'react'
import { LoadingCard } from './progress-bar'

export interface BusyTask {
  /** the line over the bar ("Converting PDF…", "Saving…") */
  readonly label: string
  /** share done, 0–1; omitted while the work has no count */
  readonly value?: number | undefined
  /** the work replaces what is on screen: dim the window under the card */
  readonly blocking?: boolean | undefined
}

export interface BusyHandle {
  /** change the label or progress */
  update(patch: Partial<BusyTask>): void
  /** the work ended (finished, failed or cancelled) */
  done(): void
}

let nextId = 1
let tasks: ReadonlyArray<{ id: number; task: BusyTask }> = []
const listeners = new Set<() => void>()

function emit(): void {
  for (const listener of listeners) listener()
}

export function startBusy(task: BusyTask): BusyHandle {
  const id = nextId++
  tasks = [...tasks, { id, task }]
  emit()
  return {
    update(patch) {
      let changed = false
      tasks = tasks.map((entry) => {
        if (entry.id !== id) return entry
        const next = { ...entry.task, ...patch }
        if (
          next.label === entry.task.label &&
          next.value === entry.task.value &&
          next.blocking === entry.task.blocking
        )
          return entry
        changed = true
        return { id, task: next }
      })
      if (changed) emit()
    },
    done() {
      const before = tasks.length
      tasks = tasks.filter((entry) => entry.id !== id)
      if (tasks.length !== before) emit()
    },
  }
}

/** run `work` with a loading bar up; `work` may report progress through the handle */
export async function withBusy<T>(
  task: BusyTask,
  work: (busy: BusyHandle) => Promise<T>,
): Promise<T> {
  const busy = startBusy(task)
  try {
    return await work(busy)
  } finally {
    busy.done()
  }
}

/** the newest running task, or null (useSyncExternalStore snapshot) */
export function currentBusy(): BusyTask | null {
  return tasks.length > 0 ? tasks[tasks.length - 1]!.task : null
}

export function subscribeBusy(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function useBusy(): BusyTask | null {
  return useSyncExternalStore(subscribeBusy, currentBusy, currentBusy)
}

/** work shorter than this shows no bar at all */
export const BUSY_SHOW_DELAY_MS = 250

/** the loading bar for whatever the app is busy with; render once, near the root */
export function BusyIndicator({
  delayMs = BUSY_SHOW_DELAY_MS,
}: {
  readonly delayMs?: number
}): React.JSX.Element | null {
  const task = useBusy()
  const active = task !== null
  const [shown, setShown] = useState(false)
  useEffect(() => {
    if (!active) {
      setShown(false)
      return
    }
    if (delayMs <= 0) {
      setShown(true)
      return
    }
    const timer = setTimeout(() => setShown(true), delayMs)
    return () => clearTimeout(timer)
  }, [active, delayMs])
  if (!task || !shown) return null
  if (task.blocking) {
    return (
      <div className="gx-busy-backdrop">
        <div className="gx-busy-card">
          <LoadingCard label={task.label} value={task.value} />
        </div>
      </div>
    )
  }
  return (
    <div className="gx-busy-toast">
      <LoadingCard label={task.label} value={task.value} />
    </div>
  )
}
