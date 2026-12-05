/**
 * The `electron` module as the specs' `app.evaluate` callbacks see it. The
 * suite runs against the browser builds (fake-electron.ts stands in for the
 * module), so the types are as loose as the stand-in.
 */
declare module 'electron' {
   
  namespace electron {
     
    type MessageBoxOptions = any
     
    type MenuItem = any
  }
   
  const electron: any
  export = electron
}

declare namespace Electron {
   
  type MenuItem = any
   
  type MessageBoxOptions = any
   
  type WebContentsView = any
}
