/**
 * An in-memory file system for code shared with the desktop build: the Excel
 * worker's workbooks, snapshots and save scratch files, and the PowerPoint
 * page's open decks. Two faces over one tree:
 *
 * - a `node:fs` / `node:fs/promises` subset, which the save pipeline shared
 *   with the desktop build (xlsx-gateway) writes its patched parts through;
 * - a WASI preview1 file system, through which the xlsx engine (the Rust
 *   sidecar compiled to WebAssembly) reads and writes the same files.
 *
 * Nothing here leaves the page: there is no persistence and no network.
 */
import { Buffer } from 'buffer'

interface FileNode {
  kind: 'file'
  data: Uint8Array
  size: number
  mtime: number
  ino: number
}
interface DirNode {
  kind: 'dir'
  mtime: number
  ino: number
}
type FsNode = FileNode | DirNode

let inoSeq = 1
const nodes = new Map<string, FsNode>([['/', { kind: 'dir', mtime: Date.now(), ino: inoSeq++ }]])

export function normalize(path: string): string {
  const parts: string[] = []
  for (const part of String(path).replace(/\\/g, '/').split('/')) {
    if (!part || part === '.') continue
    if (part === '..') parts.pop()
    else parts.push(part)
  }
  return `/${parts.join('/')}`
}

function parentOf(path: string): string {
  const at = path.lastIndexOf('/')
  return at <= 0 ? '/' : path.slice(0, at)
}

function fsError(code: string, syscall: string, path: string): Error {
  const error = new Error(`${code}: ${syscall} '${path}'`) as Error & {
    code: string
    syscall: string
    path: string
  }
  error.code = code
  error.syscall = syscall
  error.path = path
  return error
}

function fileBytes(node: FileNode): Uint8Array {
  return node.data.subarray(0, node.size)
}

function ensureCapacity(node: FileNode, size: number): void {
  if (node.data.length >= size) return
  const grown = new Uint8Array(Math.max(size, node.data.length * 2, 4096))
  grown.set(node.data.subarray(0, node.size))
  node.data = grown
}

function writeAt(node: FileNode, offset: number, bytes: Uint8Array): void {
  ensureCapacity(node, offset + bytes.length)
  node.data.set(bytes, offset)
  node.size = Math.max(node.size, offset + bytes.length)
  node.mtime = Date.now()
}

function toBytes(data: unknown, encoding?: string): Uint8Array {
  if (typeof data === 'string') return Buffer.from(data, (encoding as BufferEncoding) ?? 'utf8')
  if (data instanceof Uint8Array) return data
  if (data instanceof ArrayBuffer) return new Uint8Array(data)
  if (ArrayBuffer.isView(data)) return new Uint8Array(data.buffer, data.byteOffset, data.byteLength)
  throw new TypeError('unsupported data')
}

function encodingOf(options: unknown): string | undefined {
  return typeof options === 'string'
    ? options
    : (options as { encoding?: string } | undefined)?.encoding
}

// ---- direct access for the worker ----

/**
 * Called after a file's contents are complete at `path`: a whole-file write,
 * a closed descriptor that was written through, or a rename onto it. The
 * PowerPoint page hands its saved decks to the host from here.
 */
type WriteListener = (path: string) => void
const writeListeners = new Set<WriteListener>()
export function onFileWritten(listener: WriteListener): () => void {
  writeListeners.add(listener)
  return () => writeListeners.delete(listener)
}
function written(path: string): void {
  for (const listener of writeListeners) listener(path)
}

/** Called after a file is deleted (unlink, or rm of the file or of a folder holding it). */
const removeListeners = new Set<WriteListener>()
export function onFileRemoved(listener: WriteListener): () => void {
  removeListeners.add(listener)
  return () => removeListeners.delete(listener)
}
function removed(path: string, node: FsNode | undefined): void {
  if (node?.kind === 'file') for (const listener of removeListeners) listener(path)
}

export function putFile(path: string, bytes: Uint8Array): void {
  const p = normalize(path)
  mkdirSync(parentOf(p), { recursive: true })
  nodes.set(p, { kind: 'file', data: bytes, size: bytes.length, mtime: Date.now(), ino: inoSeq++ })
}

export function takeFile(path: string): Uint8Array {
  const node = nodes.get(normalize(path))
  if (!node || node.kind !== 'file') throw fsError('ENOENT', 'open', path)
  return fileBytes(node).slice()
}

// ---- node:fs (sync) ----

export function existsSync(path: string): boolean {
  return nodes.has(normalize(path))
}

export function mkdirSync(path: string, options?: { recursive?: boolean }): string | undefined {
  const p = normalize(path)
  if (nodes.has(p)) {
    if (options?.recursive && nodes.get(p)!.kind === 'dir') return undefined
    throw fsError('EEXIST', 'mkdir', path)
  }
  const parent = parentOf(p)
  if (!nodes.has(parent)) {
    if (!options?.recursive) throw fsError('ENOENT', 'mkdir', path)
    mkdirSync(parent, options)
  }
  nodes.set(p, { kind: 'dir', mtime: Date.now(), ino: inoSeq++ })
  return p
}

export function readFileSync(path: string | number, options?: unknown): Buffer | string {
  const node = typeof path === 'number' ? descriptors.get(path)?.node : nodes.get(normalize(path))
  if (!node) throw fsError('ENOENT', 'open', String(path))
  if (node.kind !== 'file') throw fsError('EISDIR', 'read', String(path))
  const bytes = Buffer.from(fileBytes(node))
  const encoding = encodingOf(options)
  return encoding ? bytes.toString(encoding as BufferEncoding) : bytes
}

export function writeFileSync(path: string | number, data: unknown, options?: unknown): void {
  if (typeof path === 'number') {
    const fd = descriptors.get(path)
    if (!fd || fd.node.kind !== 'file') throw fsError('EBADF', 'write', String(path))
    const bytes = toBytes(data, encodingOf(options))
    writeAt(fd.node, fd.position, bytes)
    fd.position += bytes.length
    fd.dirty = true
    return
  }
  const p = normalize(path)
  if (!nodes.has(parentOf(p))) throw fsError('ENOENT', 'open', path)
  const bytes = toBytes(data, encodingOf(options))
  nodes.set(p, {
    kind: 'file',
    data: bytes.slice(),
    size: bytes.length,
    mtime: Date.now(),
    ino: inoSeq++,
  })
  written(p)
}

export const appendFileSync = (path: string, data: unknown): void => {
  const p = normalize(path)
  const node = nodes.get(p)
  if (!node) return writeFileSync(path, data)
  if (node.kind !== 'file') throw fsError('EISDIR', 'open', path)
  writeAt(node, node.size, toBytes(data))
}

export interface Stats {
  size: number
  mtimeMs: number
  mtime: Date
  isFile(): boolean
  isDirectory(): boolean
}

function statsOf(node: FsNode): Stats {
  return {
    size: node.kind === 'file' ? node.size : 0,
    mtimeMs: node.mtime,
    mtime: new Date(node.mtime),
    isFile: () => node.kind === 'file',
    isDirectory: () => node.kind === 'dir',
  }
}

export function statSync(path: string, options?: { throwIfNoEntry?: boolean }): Stats | undefined {
  const node = nodes.get(normalize(path))
  if (!node) {
    if (options?.throwIfNoEntry === false) return undefined
    throw fsError('ENOENT', 'stat', path)
  }
  return statsOf(node)
}
export const lstatSync = statSync

export function readdirSync(path: string): string[] {
  const p = normalize(path)
  const node = nodes.get(p)
  if (!node) throw fsError('ENOENT', 'scandir', path)
  if (node.kind !== 'dir') throw fsError('ENOTDIR', 'scandir', path)
  return childrenOf(p)
}

function childrenOf(dir: string): string[] {
  const prefix = dir === '/' ? '/' : `${dir}/`
  const out: string[] = []
  for (const key of nodes.keys()) {
    if (key !== dir && key.startsWith(prefix) && !key.slice(prefix.length).includes('/'))
      out.push(key.slice(prefix.length))
  }
  return out.sort()
}

export function unlinkSync(path: string): void {
  const p = normalize(path)
  const node = nodes.get(p)
  if (!node) throw fsError('ENOENT', 'unlink', path)
  if (node.kind === 'dir') throw fsError('EISDIR', 'unlink', path)
  nodes.delete(p)
  removed(p, node)
}

export function rmSync(path: string, options?: { recursive?: boolean; force?: boolean }): void {
  const p = normalize(path)
  const node = nodes.get(p)
  if (!node) {
    if (options?.force) return
    throw fsError('ENOENT', 'rm', path)
  }
  if (node.kind === 'dir') {
    const prefix = `${p}/`
    const inside = [...nodes.keys()].filter((k) => k.startsWith(prefix))
    if (inside.length > 0 && !options?.recursive) throw fsError('ENOTEMPTY', 'rm', path)
    for (const key of inside) {
      removed(key, nodes.get(key))
      nodes.delete(key)
    }
  }
  if (p !== '/') {
    nodes.delete(p)
    removed(p, node)
  }
}

export function rmdirSync(path: string): void {
  rmSync(path, { recursive: false })
}

export function renameSync(from: string, to: string): void {
  const a = normalize(from)
  const b = normalize(to)
  const node = nodes.get(a)
  if (!node) throw fsError('ENOENT', 'rename', from)
  if (!nodes.has(parentOf(b))) throw fsError('ENOENT', 'rename', to)
  if (node.kind === 'dir') {
    const prefix = `${a}/`
    for (const key of [...nodes.keys()]) {
      if (key.startsWith(prefix)) {
        nodes.set(b + key.slice(a.length), nodes.get(key)!)
        nodes.delete(key)
      }
    }
  }
  nodes.delete(a)
  nodes.set(b, node)
  if (node.kind === 'file') written(b)
}

export function copyFileSync(from: string, to: string): void {
  const node = nodes.get(normalize(from))
  if (!node || node.kind !== 'file') throw fsError('ENOENT', 'copyfile', from)
  writeFileSync(to, fileBytes(node))
}

let tempSeq = 0
export function mkdtempSync(prefix: string): string {
  const path = `${prefix}${(++tempSeq).toString(36)}${Math.random().toString(36).slice(2, 8)}`
  mkdirSync(path, { recursive: true })
  return normalize(path)
}

// file descriptors (the node API's numbers; WASI keeps its own table)
interface Descriptor {
  node: FileNode
  path: string
  position: number
  append: boolean
  dirty?: boolean
}
const descriptors = new Map<number, Descriptor>()
let fdSeq = 100

export const constants = {
  O_RDONLY: 0,
  O_WRONLY: 1,
  O_RDWR: 2,
  O_CREAT: 64,
  O_EXCL: 128,
  O_TRUNC: 512,
  O_APPEND: 1024,
  F_OK: 0,
  R_OK: 4,
  W_OK: 2,
  COPYFILE_EXCL: 1,
}

function flagsOf(flags: string | number | undefined): {
  create: boolean
  exclusive: boolean
  truncate: boolean
  append: boolean
  write: boolean
} {
  if (typeof flags === 'number') {
    return {
      create: !!(flags & constants.O_CREAT),
      exclusive: !!(flags & constants.O_EXCL),
      truncate: !!(flags & constants.O_TRUNC),
      append: !!(flags & constants.O_APPEND),
      write: (flags & 3) !== 0,
    }
  }
  const f = flags ?? 'r'
  return {
    create: /[wa]/.test(f),
    exclusive: f.includes('x'),
    truncate: f.startsWith('w'),
    append: f.startsWith('a'),
    write: /[wa+]/.test(f),
  }
}

export function openSync(path: string, flags?: string | number): number {
  const p = normalize(path)
  const f = flagsOf(flags)
  let node = nodes.get(p)
  if (node && f.exclusive && f.create) throw fsError('EEXIST', 'open', path)
  if (!node) {
    if (!f.create) throw fsError('ENOENT', 'open', path)
    if (!nodes.has(parentOf(p))) throw fsError('ENOENT', 'open', path)
    node = { kind: 'file', data: new Uint8Array(0), size: 0, mtime: Date.now(), ino: inoSeq++ }
    nodes.set(p, node)
  }
  if (node.kind !== 'file') throw fsError('EISDIR', 'open', path)
  if (f.truncate) node.size = 0
  const fd = fdSeq++
  descriptors.set(fd, { node, path: p, position: f.append ? node.size : 0, append: f.append })
  return fd
}

export function closeSync(fd: number): void {
  const d = descriptors.get(fd)
  descriptors.delete(fd)
  if (d?.dirty) written(d.path)
}

export function fsyncSync(_fd: number): void {}

export function writeSync(
  fd: number,
  data: unknown,
  offsetOrPosition?: unknown,
  length?: unknown,
  position?: unknown,
): number {
  const d = descriptors.get(fd)
  if (!d) throw fsError('EBADF', 'write', String(fd))
  let bytes: Uint8Array
  let at: number | null
  if (typeof data === 'string') {
    bytes = toBytes(data, typeof length === 'string' ? length : 'utf8')
    at = typeof offsetOrPosition === 'number' ? offsetOrPosition : null
  } else {
    const all = toBytes(data)
    const offset = typeof offsetOrPosition === 'number' ? offsetOrPosition : 0
    const len = typeof length === 'number' ? length : all.length - offset
    bytes = all.subarray(offset, offset + len)
    at = typeof position === 'number' ? position : null
  }
  const target = d.append ? d.node.size : (at ?? d.position)
  writeAt(d.node, target, bytes)
  d.dirty = true
  if (at === null) d.position = target + bytes.length
  return bytes.length
}

export function readSync(
  fd: number,
  buffer: Uint8Array,
  offset = 0,
  length = buffer.length - offset,
  position: number | null = null,
): number {
  const d = descriptors.get(fd)
  if (!d) throw fsError('EBADF', 'read', String(fd))
  const from = position ?? d.position
  const bytes = fileBytes(d.node).subarray(from, from + length)
  buffer.set(bytes, offset)
  if (position === null) d.position = from + bytes.length
  return bytes.length
}

export function fstatSync(fd: number): Stats {
  const d = descriptors.get(fd)
  if (!d) throw fsError('EBADF', 'fstat', String(fd))
  return statsOf(d.node)
}

export function ftruncateSync(fd: number, len = 0): void {
  const d = descriptors.get(fd)
  if (!d) throw fsError('EBADF', 'ftruncate', String(fd))
  ensureCapacity(d.node, len)
  if (len > d.node.size) d.node.data.fill(0, d.node.size, len)
  d.node.size = len
}

/** No change events: nothing outside the page writes to these files. */
export function watch(_path: string, _listener?: unknown) {
  const watcher = {
    on: () => watcher,
    close: () => undefined,
  }
  return watcher
}

// ---- node:fs/promises ----

const later = <T>(fn: () => T): Promise<T> => {
  try {
    return Promise.resolve(fn())
  } catch (error) {
    return Promise.reject(error)
  }
}

class FileHandle {
  constructor(readonly fd: number) {}
  write(data: unknown, offsetOrPosition?: unknown, length?: unknown, position?: unknown) {
    return later(() => ({
      bytesWritten: writeSync(this.fd, data, offsetOrPosition, length, position),
    }))
  }
  read(buffer: Uint8Array, offset?: number, length?: number, position?: number | null) {
    return later(() => ({
      bytesRead: readSync(this.fd, buffer, offset, length, position ?? null),
      buffer,
    }))
  }
  readFile(options?: unknown) {
    return later(() => readFileSync(this.fd, options))
  }
  writeFile(data: unknown, options?: unknown) {
    return later(() => writeFileSync(this.fd, data, options))
  }
  stat() {
    return later(() => fstatSync(this.fd))
  }
  truncate(len?: number) {
    return later(() => ftruncateSync(this.fd, len))
  }
  sync() {
    return Promise.resolve()
  }
  datasync() {
    return Promise.resolve()
  }
  close() {
    return later(() => closeSync(this.fd))
  }
}

export const promises = {
  readFile: (path: string, options?: unknown) => later(() => readFileSync(path, options)),
  writeFile: (path: string, data: unknown, options?: unknown) =>
    later(() => writeFileSync(path, data, options)),
  appendFile: (path: string, data: unknown) => later(() => appendFileSync(path, data)),
  mkdir: (path: string, options?: { recursive?: boolean }) => later(() => mkdirSync(path, options)),
  mkdtemp: (prefix: string) => later(() => mkdtempSync(prefix)),
  copyFile: (from: string, to: string) => later(() => copyFileSync(from, to)),
  rename: (from: string, to: string) => later(() => renameSync(from, to)),
  rm: (path: string, options?: { recursive?: boolean; force?: boolean }) =>
    later(() => rmSync(path, options)),
  rmdir: (path: string) => later(() => rmdirSync(path)),
  unlink: (path: string) => later(() => unlinkSync(path)),
  stat: (path: string) => later(() => statSync(path) as Stats),
  lstat: (path: string) => later(() => statSync(path) as Stats),
  readdir: (path: string) => later(() => readdirSync(path)),
  access: (path: string) =>
    later(() => {
      if (!existsSync(path)) throw fsError('ENOENT', 'access', path)
    }),
  open: (path: string, flags?: string | number) =>
    later(() => new FileHandle(openSync(path, flags))),
  truncate: (path: string, len = 0) =>
    later(() => {
      const fd = openSync(path, 'r+')
      ftruncateSync(fd, len)
      closeSync(fd)
    }),
}

export const {
  readFile,
  writeFile,
  appendFile,
  mkdir,
  mkdtemp,
  copyFile,
  rename,
  rm,
  rmdir,
  unlink,
  stat,
  lstat,
  readdir,
  access,
  open,
  truncate,
} = promises

export default {
  watch,
  existsSync,
  mkdirSync,
  readFileSync,
  writeFileSync,
  appendFileSync,
  statSync,
  lstatSync,
  readdirSync,
  unlinkSync,
  rmSync,
  rmdirSync,
  renameSync,
  copyFileSync,
  mkdtempSync,
  openSync,
  closeSync,
  fsyncSync,
  writeSync,
  readSync,
  fstatSync,
  ftruncateSync,
  constants,
  promises,
}

// ---- WASI preview1 over the same tree ----

const E = {
  SUCCESS: 0,
  ACCES: 2,
  BADF: 8,
  EXIST: 20,
  INVAL: 28,
  IO: 29,
  ISDIR: 31,
  NOENT: 44,
  NOSYS: 52,
  NOTDIR: 54,
  NOTEMPTY: 55,
}
const FILETYPE = { CHAR: 2, DIR: 3, FILE: 4 }

interface WasiFd {
  path: string
  kind: 'dir' | 'file' | 'stdio'
  position: number
  append: boolean
  preopen?: string
}

export class ProcExit extends Error {
  constructor(readonly code: number) {
    super(`exit ${code}`)
  }
}

export function createWasi(env: Record<string, string>, log: (line: string) => void) {
  let memory: WebAssembly.Memory
  const fds = new Map<number, WasiFd>([
    [0, { path: '', kind: 'stdio', position: 0, append: false }],
    [1, { path: '', kind: 'stdio', position: 0, append: false }],
    [2, { path: '', kind: 'stdio', position: 0, append: false }],
    [3, { path: '/', kind: 'dir', position: 0, append: false, preopen: '/' }],
  ])
  let nextFd = 4
  const encoder = new TextEncoder()
  const decoder = new TextDecoder()
  const envLines = Object.entries(env).map(([k, v]) => encoder.encode(`${k}=${v}\0`))
  const stdioText = ['', '', '']

  const view = () => new DataView(memory.buffer)
  const bytesAt = (ptr: number, len: number) => new Uint8Array(memory.buffer, ptr, len)
  const pathAt = (dirfd: number, ptr: number, len: number): string | null => {
    const dir = fds.get(dirfd)
    if (!dir || dir.kind !== 'dir') return null
    const rel = decoder.decode(bytesAt(ptr, len))
    return normalize(rel.startsWith('/') ? rel : `${dir.path}/${rel}`)
  }
  const iovecs = (ptr: number, count: number) => {
    const out: Uint8Array[] = []
    const dv = view()
    for (let i = 0; i < count; i++) {
      out.push(bytesAt(dv.getUint32(ptr + i * 8, true), dv.getUint32(ptr + i * 8 + 4, true)))
    }
    return out
  }
  const fileOf = (fd: WasiFd): FileNode | null => {
    const node = nodes.get(fd.path)
    return node && node.kind === 'file' ? node : null
  }
  const writeFilestat = (ptr: number, node: FsNode) => {
    const dv = view()
    const ns = BigInt(node.mtime) * 1_000_000n
    dv.setBigUint64(ptr, 0n, true)
    dv.setBigUint64(ptr + 8, BigInt(node.ino), true)
    dv.setUint8(ptr + 16, node.kind === 'dir' ? FILETYPE.DIR : FILETYPE.FILE)
    dv.setBigUint64(ptr + 24, 1n, true)
    dv.setBigUint64(ptr + 32, BigInt(node.kind === 'file' ? node.size : 0), true)
    dv.setBigUint64(ptr + 40, ns, true)
    dv.setBigUint64(ptr + 48, ns, true)
    dv.setBigUint64(ptr + 56, ns, true)
  }
  const readInto = (fd: WasiFd, iovs: Uint8Array[], at: number): number => {
    const node = fileOf(fd)
    if (!node) return 0
    let total = 0
    let pos = at
    for (const iov of iovs) {
      const chunk = fileBytes(node).subarray(pos, pos + iov.length)
      iov.set(chunk)
      total += chunk.length
      pos += chunk.length
      if (chunk.length < iov.length) break
    }
    return total
  }
  const writeFrom = (fd: WasiFd, iovs: Uint8Array[], at: number): number => {
    const node = fileOf(fd)
    if (!node) return 0
    let pos = at
    for (const iov of iovs) {
      writeAt(node, pos, iov)
      pos += iov.length
    }
    return pos - at
  }

  const imports = {
    args_sizes_get: (argc: number, size: number) => {
      view().setUint32(argc, 0, true)
      view().setUint32(size, 0, true)
      return E.SUCCESS
    },
    args_get: () => E.SUCCESS,
    environ_sizes_get: (count: number, size: number) => {
      view().setUint32(count, envLines.length, true)
      view().setUint32(
        size,
        envLines.reduce((n, l) => n + l.length, 0),
        true,
      )
      return E.SUCCESS
    },
    environ_get: (environ: number, buf: number) => {
      let at = buf
      envLines.forEach((line, i) => {
        view().setUint32(environ + i * 4, at, true)
        bytesAt(at, line.length).set(line)
        at += line.length
      })
      return E.SUCCESS
    },
    clock_res_get: (_id: number, ptr: number) => {
      view().setBigUint64(ptr, 1000n, true)
      return E.SUCCESS
    },
    clock_time_get: (id: number, _precision: bigint, ptr: number) => {
      const ns =
        id === 0
          ? BigInt(Date.now()) * 1_000_000n
          : BigInt(Math.round(performance.now() * 1_000_000))
      view().setBigUint64(ptr, ns, true)
      return E.SUCCESS
    },
    random_get: (ptr: number, len: number) => {
      for (let i = 0; i < len; i += 65536)
        crypto.getRandomValues(bytesAt(ptr + i, Math.min(65536, len - i)))
      return E.SUCCESS
    },
    sched_yield: () => E.SUCCESS,
    poll_oneoff: () => E.NOSYS,
    proc_exit: (code: number) => {
      throw new ProcExit(code)
    },
    proc_raise: () => E.NOSYS,
    fd_advise: () => E.SUCCESS,
    fd_allocate: () => E.SUCCESS,
    fd_close: (fd: number) => {
      if (!fds.has(fd)) return E.BADF
      if (fd > 3) fds.delete(fd)
      return E.SUCCESS
    },
    fd_datasync: () => E.SUCCESS,
    fd_sync: () => E.SUCCESS,
    fd_fdstat_get: (fd: number, ptr: number) => {
      const f = fds.get(fd)
      if (!f) return E.BADF
      const dv = view()
      dv.setUint8(
        ptr,
        f.kind === 'dir' ? FILETYPE.DIR : f.kind === 'file' ? FILETYPE.FILE : FILETYPE.CHAR,
      )
      dv.setUint16(ptr + 2, f.append ? 1 : 0, true)
      dv.setBigUint64(ptr + 8, 0xffffffffffffffffn, true)
      dv.setBigUint64(ptr + 16, 0xffffffffffffffffn, true)
      return E.SUCCESS
    },
    fd_fdstat_set_flags: () => E.SUCCESS,
    fd_fdstat_set_rights: () => E.SUCCESS,
    fd_filestat_get: (fd: number, ptr: number) => {
      const f = fds.get(fd)
      if (!f) return E.BADF
      if (f.kind === 'stdio') {
        view().setUint8(ptr + 16, FILETYPE.CHAR)
        return E.SUCCESS
      }
      const node = nodes.get(f.path)
      if (!node) return E.NOENT
      writeFilestat(ptr, node)
      return E.SUCCESS
    },
    fd_filestat_set_size: (fd: number, size: bigint) => {
      const f = fds.get(fd)
      const node = f && fileOf(f)
      if (!node) return E.BADF
      const len = Number(size)
      ensureCapacity(node, len)
      if (len > node.size) node.data.fill(0, node.size, len)
      node.size = len
      return E.SUCCESS
    },
    fd_filestat_set_times: () => E.SUCCESS,
    fd_pread: (fd: number, iovs: number, count: number, offset: bigint, nread: number) => {
      const f = fds.get(fd)
      if (!f || f.kind !== 'file') return E.BADF
      view().setUint32(nread, readInto(f, iovecs(iovs, count), Number(offset)), true)
      return E.SUCCESS
    },
    fd_pwrite: (fd: number, iovs: number, count: number, offset: bigint, nwritten: number) => {
      const f = fds.get(fd)
      if (!f || f.kind !== 'file') return E.BADF
      view().setUint32(nwritten, writeFrom(f, iovecs(iovs, count), Number(offset)), true)
      return E.SUCCESS
    },
    fd_read: (fd: number, iovs: number, count: number, nread: number) => {
      const f = fds.get(fd)
      if (!f) return E.BADF
      if (f.kind === 'stdio') {
        view().setUint32(nread, 0, true)
        return E.SUCCESS
      }
      if (f.kind !== 'file') return E.ISDIR
      const n = readInto(f, iovecs(iovs, count), f.position)
      f.position += n
      view().setUint32(nread, n, true)
      return E.SUCCESS
    },
    fd_write: (fd: number, iovs: number, count: number, nwritten: number) => {
      const f = fds.get(fd)
      if (!f) return E.BADF
      const parts = iovecs(iovs, count)
      if (f.kind === 'stdio') {
        let total = 0
        for (const part of parts) {
          total += part.length
          stdioText[fd] = (stdioText[fd] ?? '') + decoder.decode(part)
        }
        const lines = (stdioText[fd] ?? '').split('\n')
        stdioText[fd] = lines.pop() ?? ''
        for (const line of lines) log(line)
        view().setUint32(nwritten, total, true)
        return E.SUCCESS
      }
      if (f.kind !== 'file') return E.ISDIR
      const node = fileOf(f)
      const at = f.append && node ? node.size : f.position
      const n = writeFrom(f, parts, at)
      f.position = at + n
      view().setUint32(nwritten, n, true)
      return E.SUCCESS
    },
    fd_seek: (fd: number, offset: bigint, whence: number, ptr: number) => {
      const f = fds.get(fd)
      if (!f || f.kind !== 'file') return E.BADF
      const node = fileOf(f)
      const base = whence === 0 ? 0 : whence === 1 ? f.position : (node?.size ?? 0)
      const next = base + Number(offset)
      if (next < 0) return E.INVAL
      f.position = next
      view().setBigUint64(ptr, BigInt(next), true)
      return E.SUCCESS
    },
    fd_tell: (fd: number, ptr: number) => {
      const f = fds.get(fd)
      if (!f) return E.BADF
      view().setBigUint64(ptr, BigInt(f.position), true)
      return E.SUCCESS
    },
    fd_prestat_get: (fd: number, ptr: number) => {
      const f = fds.get(fd)
      if (!f?.preopen) return E.BADF
      view().setUint8(ptr, 0)
      view().setUint32(ptr + 4, encoder.encode(f.preopen).length, true)
      return E.SUCCESS
    },
    fd_prestat_dir_name: (fd: number, ptr: number, len: number) => {
      const f = fds.get(fd)
      if (!f?.preopen) return E.BADF
      bytesAt(ptr, len).set(encoder.encode(f.preopen).subarray(0, len))
      return E.SUCCESS
    },
    fd_readdir: (fd: number, buf: number, len: number, cookie: bigint, used: number) => {
      const f = fds.get(fd)
      if (!f || f.kind !== 'dir') return E.BADF
      const names = childrenOf(f.path)
      const dv = view()
      let at = 0
      for (let i = Number(cookie); i < names.length; i++) {
        const name = encoder.encode(names[i])
        const node = nodes.get(normalize(`${f.path}/${names[i]}`))!
        const entry = new Uint8Array(24 + name.length)
        const ev = new DataView(entry.buffer)
        ev.setBigUint64(0, BigInt(i + 1), true)
        ev.setBigUint64(8, BigInt(node.ino), true)
        ev.setUint32(16, name.length, true)
        ev.setUint8(20, node.kind === 'dir' ? FILETYPE.DIR : FILETYPE.FILE)
        entry.set(name, 24)
        const room = len - at
        bytesAt(buf + at, Math.min(room, entry.length)).set(entry.subarray(0, room))
        at += Math.min(room, entry.length)
        if (at >= len) break
      }
      dv.setUint32(used, at, true)
      return E.SUCCESS
    },
    fd_renumber: () => E.NOSYS,
    path_create_directory: (dirfd: number, ptr: number, len: number) => {
      const p = pathAt(dirfd, ptr, len)
      if (!p) return E.BADF
      if (nodes.has(p)) return E.EXIST
      if (!nodes.has(parentOf(p))) return E.NOENT
      nodes.set(p, { kind: 'dir', mtime: Date.now(), ino: inoSeq++ })
      return E.SUCCESS
    },
    path_filestat_get: (dirfd: number, _flags: number, ptr: number, len: number, out: number) => {
      const p = pathAt(dirfd, ptr, len)
      if (!p) return E.BADF
      const node = nodes.get(p)
      if (!node) return E.NOENT
      writeFilestat(out, node)
      return E.SUCCESS
    },
    path_filestat_set_times: () => E.SUCCESS,
    path_link: () => E.NOSYS,
    path_readlink: () => E.INVAL,
    path_symlink: () => E.NOSYS,
    path_open: (
      dirfd: number,
      _dirflags: number,
      ptr: number,
      len: number,
      oflags: number,
      _rightsBase: bigint,
      _rightsInheriting: bigint,
      fdflags: number,
      out: number,
    ) => {
      const p = pathAt(dirfd, ptr, len)
      if (!p) return E.BADF
      let node = nodes.get(p)
      const create = !!(oflags & 1)
      const directory = !!(oflags & 2)
      const exclusive = !!(oflags & 4)
      const truncate = !!(oflags & 8)
      if (node && create && exclusive) return E.EXIST
      if (!node) {
        if (!create) return E.NOENT
        if (!nodes.has(parentOf(p))) return E.NOENT
        node = { kind: 'file', data: new Uint8Array(0), size: 0, mtime: Date.now(), ino: inoSeq++ }
        nodes.set(p, node)
      }
      if (directory && node.kind !== 'dir') return E.NOTDIR
      if (node.kind === 'file' && truncate) {
        node.size = 0
        node.mtime = Date.now()
      }
      const fd = nextFd++
      fds.set(fd, { path: p, kind: node.kind, position: 0, append: !!(fdflags & 1) })
      view().setUint32(out, fd, true)
      return E.SUCCESS
    },
    path_remove_directory: (dirfd: number, ptr: number, len: number) => {
      const p = pathAt(dirfd, ptr, len)
      if (!p) return E.BADF
      const node = nodes.get(p)
      if (!node) return E.NOENT
      if (node.kind !== 'dir') return E.NOTDIR
      if (childrenOf(p).length > 0) return E.NOTEMPTY
      nodes.delete(p)
      return E.SUCCESS
    },
    path_rename: (
      fromFd: number,
      fromPtr: number,
      fromLen: number,
      toFd: number,
      toPtr: number,
      toLen: number,
    ) => {
      const a = pathAt(fromFd, fromPtr, fromLen)
      const b = pathAt(toFd, toPtr, toLen)
      if (!a || !b) return E.BADF
      try {
        renameSync(a, b)
        return E.SUCCESS
      } catch {
        return E.NOENT
      }
    },
    path_unlink_file: (dirfd: number, ptr: number, len: number) => {
      const p = pathAt(dirfd, ptr, len)
      if (!p) return E.BADF
      const node = nodes.get(p)
      if (!node) return E.NOENT
      if (node.kind === 'dir') return E.ISDIR
      nodes.delete(p)
      return E.SUCCESS
    },
    sock_accept: () => E.NOSYS,
    sock_recv: () => E.NOSYS,
    sock_send: () => E.NOSYS,
    sock_shutdown: () => E.NOSYS,
  }

  return {
    imports,
    bind(mem: WebAssembly.Memory) {
      memory = mem
    },
  }
}
