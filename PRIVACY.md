# Privacy

The editors collect nothing. There is no analytics, telemetry, crash
reporting, update check, font or asset download, AI service or search
service.

- **Documents** are read from and saved to the host the page runs in: the
  local file system (File ▸ Open and downloads) in a plain browser tab, or the
  Foundry stack that serves the widget (see [docs/foundry.md](docs/foundry.md)).
  They are not sent anywhere else.
- **In the browser** the editors keep preferences in `localStorage` and recovery
  drafts of unsaved documents in IndexedDB, both scoped to the page's origin.
  Clearing site data removes them.
- **Author name.** In Foundry, the signed-in user's name is read from the
  stack to label comments and tracked changes; it is written into documents
  only where the formats record an author.
- **Spelling** underlines in Word come from the browser's built-in spell
  checker. Whether your browser checks words locally or with an online
  service is a browser setting.

The page's Content-Security-Policy blocks requests to any other origin, and
`npm run check:no-network` guards that in CI.
