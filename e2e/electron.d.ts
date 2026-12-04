/**
 * The `electron` module as the specs' `app.evaluate` callbacks see it. The
 * suite runs against the browser builds (fake-electron.ts stands in for the
 * module), so the types are as loose as the stand-in.
 */
declare module 'electron' {
  // eslint-disable-next-line @typescript-eslint/no-namespace
  namespace electron {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    type MessageBoxOptions = any
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    type MenuItem = any
  }
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const electron: any
  export = electron
}

declare namespace Electron {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  type MenuItem = any
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  type MessageBoxOptions = any
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  type WebContentsView = any
}
