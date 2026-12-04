/**
 * The Foundry API, answered in the test's browser context: the editors run
 * with the Foundry host (packages/host/src/foundry.ts) exactly as deployed,
 * and every object stands for a file on disk.
 *
 * - GET  …/objects/<type>/<pk>                     the object (its name)
 * - GET  …/objects/<type>/<pk>/attachments/file/content   the file's bytes
 * - POST /api/v2/ontologies/attachments/upload      bytes to save, kept until an action uses them
 * - POST …/actions/save-version/apply              writes the bytes over the object's file
 * - POST …/actions/create-document/apply           a new file: where the Save As dialog says
 * - GET  /api/v2/admin/users/getCurrent            the author name
 */
import type { BrowserContext, Route } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import type { FakeApp } from './fake-electron'

export const HOST_CONFIG = {
  kind: 'foundry',
  ontology: 'e2e-ontology',
  objectType: 'OfficeDocument',
  properties: { file: 'file', name: 'name' },
  saveVersionAction: 'save-version',
  createDocumentAction: 'create-document',
} as const

export async function installFoundryMock(context: BrowserContext, fake: FakeApp): Promise<void> {
  await context.addInitScript((config) => {
    ;(window as { GENOFFICE_HOST?: unknown }).GENOFFICE_HOST = config
  }, HOST_CONFIG)

  const uploads = new Map<string, { name: string; bytes: Buffer }>()
  let seq = 0

  const json = (route: Route, body: unknown, status = 200) =>
    route.fulfill({ status, contentType: 'application/json', body: JSON.stringify(body) })

  await context.route('**/api/v2/**', async (route) => {
    const request = route.request()
    const url = new URL(request.url())
    const path = decodeURIComponent(url.pathname)
    try {
      if (path === '/api/v2/admin/users/getCurrent') {
        const author = String(fake.settings.authorName ?? 'Author')
        const [givenName, ...rest] = author.split(' ')
        return await json(route, { username: author, givenName, familyName: rest.join(' ') })
      }
      if (path === '/api/v2/ontologies/attachments/upload' && request.method() === 'POST') {
        const rid = `ri.attachments.e2e.${++seq}`
        uploads.set(rid, {
          name: url.searchParams.get('filename') ?? 'Document',
          bytes: request.postDataBuffer() ?? Buffer.alloc(0),
        })
        return await json(route, { rid })
      }
      const object = path.match(/\/objects\/[^/]+\/([^/]+)(\/attachments\/[^/]+\/content)?$/)
      if (object && request.method() === 'GET') {
        const doc = fake.documents.get(object[1])
        if (!doc) return await json(route, { errorName: 'ObjectNotFound' }, 404)
        if (object[2])
          return await route.fulfill({
            status: 200,
            contentType: 'application/octet-stream',
            body: await readFile(doc.path),
          })
        return await json(route, { name: doc.name, file: { rid: 'ri.attachments.e2e.0' } })
      }
      const action = path.match(/\/actions\/([^/]+)\/apply$/)
      if (action && request.method() === 'POST') {
        const { parameters } = request.postDataJSON() as {
          parameters: { document?: string; file: string; name: string }
        }
        const upload = uploads.get(parameters.file)
        if (!upload) return await json(route, { errorName: 'AttachmentNotFound' }, 400)
        uploads.delete(parameters.file)
        if (action[1] === HOST_CONFIG.saveVersionAction) {
          const doc = parameters.document ? fake.documents.get(parameters.document) : undefined
          if (!doc) return await json(route, { errorName: 'ObjectNotFound' }, 404)
          await writeFile(doc.path, upload.bytes)
          fake.recordSave(doc.path)
          return await json(route, {})
        }
        if (action[1] === HOST_CONFIG.createDocumentAction) {
          const target = await fake.saveAsTarget(parameters.name)
          if (!target) return await json(route, { errorName: 'Canceled', message: 'canceled' }, 400)
          await writeFile(target, upload.bytes)
          fake.recordSave(target)
          const pk = fake.adoptDocument(target)
          return await json(route, { edits: { addedObjects: [{ primaryKey: pk }] } })
        }
      }
      return await json(route, { errorName: 'NotFound', path }, 404)
    } catch (error) {
      return json(route, { errorName: 'E2eMock', message: String(error) }, 500)
    }
  })
}
