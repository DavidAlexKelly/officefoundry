/**
 * .hwp (HWP 5.x / compressed HWP 3) → .docx. The binary format is read by
 * rhwp (MIT, https://github.com/edwardkim/rhwp), which serializes its document
 * model as HWPX; the HWPX filter then builds the .docx, so both formats share
 * one conversion path and one set of fidelity rules. rhwp's per-export loss
 * report is a debugging aid only — the conversion always carries everything
 * rhwp read.
 */

import { convertHwpxToDocx, type HwpxToDocxResult } from './hwpx-docx'
import { HwpConvertError, isHwpBinary } from './package'

type Rhwp = typeof import('@rhwp/core')

let loading: Promise<Rhwp> | null = null

const isNode =
  typeof process !== 'undefined' && typeof (process as { versions?: { node?: string } }).versions?.node === 'string' &&
  typeof window === 'undefined'

/**
 * rhwp's WebAssembly module, compiled once per page. In the browser the
 * bundler serves rhwp_bg.wasm next to the module (wasm-bindgen's default
 * init resolves it from import.meta.url); under Node (tests) it is read from
 * node_modules.
 */
function loadRhwp(): Promise<Rhwp> {
  loading ??= (async () => {
    const mod = await import('@rhwp/core')
    if (isNode) {
      const fsName = 'node:fs/promises'
      const moduleName = 'node:module'
      const { readFile } = (await import(/* @vite-ignore */ fsName)) as typeof import('node:fs/promises')
      const { createRequire } = (await import(/* @vite-ignore */ moduleName)) as typeof import('node:module')
      const wasm = await readFile(createRequire(import.meta.url).resolve('@rhwp/core/rhwp_bg.wasm'))
      mod.initSync({ module: wasm })
    } else {
      await mod.default()
    }
    return mod
  })()
  loading.catch(() => {
    loading = null
  })
  return loading
}

function isZip(bytes: Uint8Array): boolean {
  return bytes[0] === 0x50 && bytes[1] === 0x4b
}

/** HWP 3.x files open with this ASCII signature */
function isHwp3(bytes: Uint8Array): boolean {
  return new TextDecoder('latin1').decode(bytes.subarray(0, 17)) === 'HWP Document File'
}

/** HWP binary → HWPX bytes through rhwp */
export async function hwpToHwpx(hwp: Uint8Array): Promise<Uint8Array> {
  const rhwp = await loadRhwp()
  let document: InstanceType<Rhwp['HwpDocument']> | null = null
  try {
    document = new rhwp.HwpDocument(hwp)
    return document.exportHwpx()
  } catch {
    throw new HwpConvertError('unreadable')
  } finally {
    document?.free()
  }
}

/**
 * Any Hancom word-processor file → .docx, routed by content rather than by
 * extension: a zip is HWPX (some sites serve it as .hwp), an OLE compound file
 * or an HWP 3 signature goes through rhwp first (others serve HWP 5 as .hwpx).
 */
export async function convertHwpToDocx(bytes: Uint8Array): Promise<HwpxToDocxResult> {
  if (isZip(bytes)) return convertHwpxToDocx(bytes)
  if (!isHwpBinary(bytes) && !isHwp3(bytes)) throw new HwpConvertError('unreadable')
  const result = await convertHwpxToDocx(await hwpToHwpx(bytes))
  return { ...result, via: 'rhwp' }
}
