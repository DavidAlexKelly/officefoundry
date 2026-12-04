/**
 * A minimal `process` for code shared with the desktop build that reads
 * process.platform or process.env at run time (the PowerPoint back end). It
 * reports a platform with no OS-specific paths, so desktop-only branches
 * (macOS window tricks, Windows file locations) stay off. Import after
 * buffer-global, before any such code.
 */
const g = globalThis as { process?: unknown }
g.process ??= {
  platform: 'linux',
  env: {},
  versions: {},
  argv: [],
  cwd: () => '/',
  nextTick: (fn: (...args: unknown[]) => void, ...args: unknown[]) =>
    queueMicrotask(() => fn(...args)),
}
