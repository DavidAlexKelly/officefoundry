/**
 * Serves the three built editors (`apps/<app>/dist`) at `/<app>/` from one
 * local origin, the way a Foundry deployment serves the widget files. One
 * server per test worker; the Foundry API calls never reach it (the launch's
 * browser context answers them, see foundry-mock.ts).
 */
import { createReadStream, existsSync, statSync } from 'node:fs'
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { extname, join, normalize, sep } from 'node:path'

const MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.wasm': 'application/wasm',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.gif': 'image/gif',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.txt': 'text/plain; charset=utf-8',
  '.mp4': 'video/mp4',
  '.mp3': 'audio/mpeg',
  '.wav': 'audio/wav',
  '.bcmap': 'application/octet-stream',
  '.pfb': 'application/octet-stream',
}

const APPS = new Set(['docs', 'sheets', 'slides'])
let serving: Promise<string> | null = null

export function staticServer(root: string): Promise<string> {
  serving ??= new Promise((resolve, reject) => {
    const server = createServer((req, res) => {
      const url = new URL(req.url ?? '/', 'http://local')
      const [, app, ...rest] = decodeURIComponent(url.pathname).split('/')
      if (app === 'home' && rest.join('/') === 'index.html') {
        // the stand-in for the desktop home screen (e2e/home)
        res.writeHead(200, { 'Content-Type': MIME['.html'], 'Cache-Control': 'no-store' })
        createReadStream(join(root, 'e2e', 'home', 'index.html')).pipe(res)
        return
      }
      if (!APPS.has(app)) {
        res.writeHead(404).end()
        return
      }
      const dist = join(root, 'apps', app, 'dist')
      const file = normalize(join(dist, rest.join('/') || 'index.html'))
      if (!file.startsWith(dist + sep) || !existsSync(file) || !statSync(file).isFile()) {
        res.writeHead(404).end()
        return
      }
      res.writeHead(200, {
        'Content-Type': MIME[extname(file).toLowerCase()] ?? 'application/octet-stream',
        'Cache-Control': 'no-store',
        'X-Content-Type-Options': 'nosniff',
      })
      createReadStream(file).pipe(res)
    })
    server.on('error', reject)
    server.listen(0, '127.0.0.1', () => {
      server.unref()
      resolve(`http://127.0.0.1:${(server.address() as AddressInfo).port}`)
    })
  })
  return serving
}
