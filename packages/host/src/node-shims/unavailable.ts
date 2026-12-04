/**
 * node:fs, node:fs/promises, node:os and node:stream in the browser. The
 * engines' file-system paths belong to the desktop build and never run in the
 * page; any call that does reach here fails loudly.
 */
function unavailable(name: string) {
  return (..._args: unknown[]): never => {
    throw new Error(`${name} is not available in the browser`)
  }
}

export const open = unavailable('open')
export const openSync = unavailable('openSync')
export const closeSync = unavailable('closeSync')
export const readSync = unavailable('readSync')
export const writeSync = unavailable('writeSync')
export const fsyncSync = unavailable('fsyncSync')
export const readFileSync = unavailable('readFileSync')
export const writeFileSync = unavailable('writeFileSync')
export const readdirSync = unavailable('readdirSync')
export const statSync = unavailable('statSync')
export const mkdirSync = unavailable('mkdirSync')
export const existsSync = (): boolean => false
export const createReadStream = unavailable('createReadStream')
export const createWriteStream = unavailable('createWriteStream')
export const readFile = unavailable('readFile')
export const writeFile = unavailable('writeFile')
export const copyFile = unavailable('copyFile')
export const mkdir = unavailable('mkdir')
export const mkdtemp = unavailable('mkdtemp')
export const rename = unavailable('rename')
export const rm = unavailable('rm')
export const stat = unavailable('stat')
export const unlink = unavailable('unlink')
export const readdir = unavailable('readdir')
export const pipeline = unavailable('pipeline')
export const constants = { O_RDONLY: 0, O_WRONLY: 1, O_CREAT: 64, O_EXCL: 128 }
export const promises = {
  open,
  readFile,
  writeFile,
  copyFile,
  mkdir,
  mkdtemp,
  rename,
  rm,
  stat,
  unlink,
  readdir,
}
export const tmpdir = (): string => '/tmp'
export const homedir = (): string => '/'
export const platform = (): string => 'browser'
export const EOL = '\n'
export class Readable {
  static from(): never {
    throw new Error('streams are not available in the browser')
  }
}

export default {
  open,
  openSync,
  closeSync,
  readFileSync,
  writeFileSync,
  existsSync,
  promises,
  constants,
  tmpdir,
  homedir,
  platform,
  EOL,
  Readable,
}
