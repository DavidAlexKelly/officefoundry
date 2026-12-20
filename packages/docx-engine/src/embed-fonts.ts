/**
 * Embedding TrueType faces in a saved package (ECMA-376 17.8.3): each face is
 * an obfuscated word/fonts/fontN.odttf part, related from word/fontTable.xml,
 * and named by a w:embedRegular / embedBold / embedItalic / embedBoldItalic
 * slot of its w:font entry. Word, LibreOffice and this suite's editor load an
 * embedded face when the machine lacks the family, so text keeps the widths
 * it was laid out with.
 */
import type JSZip from 'jszip'
import { FONT_TABLE_PART_PATH, FONT_TABLE_RELS_PATH } from './font-table'
import { escapeXmlAttr } from './xml-utils'

export interface EmbedFontFace {
  family: string
  bold: boolean
  italic: boolean
  /** a TrueType (sfnt) font file */
  data: Uint8Array
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const FONT_TABLE_REL_TYPE = `${R_NS}/fontTable`
const FONT_REL_TYPE = `${R_NS}/font`
const SETTINGS_REL_TYPE = `${R_NS}/settings`
const SETTINGS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'
const FONT_TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml'
const OBFUSCATED_FONT_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.obfuscatedFont'
const DOCUMENT_RELS_PATH = 'word/_rels/document.xml.rels'
const CONTENT_TYPES_PATH = '[Content_Types].xml'
const SETTINGS_PATH = 'word/settings.xml'

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const EMPTY_RELS = `${XML_DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`

const slotTag = (face: Pick<EmbedFontFace, 'bold' | 'italic'>): string =>
  face.bold && face.italic
    ? 'w:embedBoldItalic'
    : face.bold
      ? 'w:embedBold'
      : face.italic
        ? 'w:embedItalic'
        : 'w:embedRegular'

/** CT_Font's embed children in schema order */
const SLOT_ORDER = ['w:embedRegular', 'w:embedBold', 'w:embedItalic', 'w:embedBoldItalic']

/**
 * A stable GUID for a face (FNV-1a over its bytes): the same conversion writes
 * the same package. The key only obfuscates; it protects nothing.
 */
export function fontKeyFor(data: Uint8Array, salt: number): string {
  const words = [0x811c9dc5, 0x01000193, 0x6c62272e, 0x9e3779b9].map((w) => (w ^ salt) >>> 0)
  for (let i = 0; i < data.length; i++) {
    const k = i & 3
    words[k] = Math.imul(words[k]! ^ data[i]!, 0x01000193) >>> 0
  }
  const hex = words
    .map((w) => w.toString(16).padStart(8, '0'))
    .join('')
    .toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`
}

/** ECMA-376 17.8.1 obfuscation (an involution: the same XOR undoes it) */
export function obfuscateOdttf(data: Uint8Array, fontKey: string): Uint8Array {
  const hex = fontKey.replace(/[^0-9a-f]/gi, '')
  const key = new Uint8Array(16)
  for (let i = 0; i < 16; i++) key[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16)
  const out = data.slice()
  const n = Math.min(32, out.length)
  for (let i = 0; i < n; i++) out[i] ^= key[15 - (i % 16)]!
  return out
}

const relIdsOf = (xml: string): number[] =>
  [...xml.matchAll(/\bId\s*=\s*["']rId(\d+)["']/g)].map((m) => Number(m[1]))

const nextRelId = (xml: string): number => Math.max(0, ...relIdsOf(xml)) + 1

/** the w:font element of a family, located by its w:name */
function findFontElement(xml: string, family: string): { start: number; end: number } | null {
  const re = /<w:font\b[^>]*?\bw:name\s*=\s*(["'])(.*?)\1[^>]*?(\/>|>)/g
  for (const m of xml.matchAll(re)) {
    if (unescapeAttr(m[2]!) !== family) continue
    const start = m.index
    if (m[3] === '/>') return { start, end: start + m[0].length }
    const close = xml.indexOf('</w:font>', start)
    if (close === -1) return null
    return { start, end: close + '</w:font>'.length }
  }
  return null
}

const unescapeAttr = (s: string): string =>
  s
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')

/**
 * Write `faces` into the package: parts, relationships, font table entries,
 * content type, and w:embedTrueTypeFonts so Word keeps them on its next save.
 * A slot the font table already fills keeps its face.
 */
export async function applyEmbeddedFonts(
  zip: JSZip,
  faces: readonly EmbedFontFace[],
  insertSettingsChild: (xml: string, localName: string, childXml: string) => string,
): Promise<void> {
  if (faces.length === 0) return
  let fontTable = await zip.file(FONT_TABLE_PART_PATH)?.async('string')
  if (fontTable === undefined) {
    fontTable = `${XML_DECL}<w:fonts xmlns:w="${W_NS}" xmlns:r="${R_NS}"></w:fonts>`
    let docRels = (await zip.file(DOCUMENT_RELS_PATH)?.async('string')) ?? EMPTY_RELS
    if (!docRels.includes(FONT_TABLE_REL_TYPE)) {
      const id = nextRelId(docRels)
      docRels = docRels.replace(
        '</Relationships>',
        () =>
          `<Relationship Id="rId${id}" Type="${FONT_TABLE_REL_TYPE}" Target="fontTable.xml"/></Relationships>`,
      )
      zip.file(DOCUMENT_RELS_PATH, docRels)
    }
    await addContentType(zip, (types) =>
      types.includes('PartName="/word/fontTable.xml"')
        ? types
        : types.replace(
            '</Types>',
            `<Override PartName="/word/fontTable.xml" ContentType="${FONT_TABLE_CONTENT_TYPE}"/></Types>`,
          ),
    )
  }
  if (!/<w:fonts\b[^>]*\bxmlns:r=/.test(fontTable)) {
    fontTable = fontTable.replace(/<w:fonts\b/, `<w:fonts xmlns:r="${R_NS}"`)
  }
  let fontRels = (await zip.file(FONT_TABLE_RELS_PATH)?.async('string')) ?? EMPTY_RELS
  let relId = nextRelId(fontRels)
  let partNo = 1
  const taken = (n: number) => zip.file(`word/fonts/font${n}.odttf`) !== null

  let wrote = false
  faces.forEach((face, index) => {
    const tag = slotTag(face)
    const found = findFontElement(fontTable!, face.family)
    if (found && fontTable!.slice(found.start, found.end).includes(`<${tag} `)) return
    while (taken(partNo)) partNo++
    const part = `fonts/font${partNo}.odttf`
    const key = fontKeyFor(face.data, index)
    zip.file(`word/${part}`, obfuscateOdttf(face.data, key))
    const rId = `rId${relId++}`
    fontRels = fontRels.replace(
      '</Relationships>',
      () => `<Relationship Id="${rId}" Type="${FONT_REL_TYPE}" Target="${part}"/></Relationships>`,
    )
    const embed = `<${tag} r:id="${rId}" w:fontKey="${key}"/>`
    if (!found) {
      fontTable = fontTable!.replace(
        '</w:fonts>',
        () =>
          `<w:font w:name="${escapeXmlAttr(face.family)}"><w:charset w:val="00"/>` +
          `<w:family w:val="auto"/><w:pitch w:val="variable"/>${embed}</w:font></w:fonts>`,
      )
    } else {
      fontTable = insertEmbed(fontTable!, found, tag, embed)
    }
    wrote = true
  })
  if (!wrote) return
  zip.file(FONT_TABLE_PART_PATH, fontTable)
  zip.file(FONT_TABLE_RELS_PATH, fontRels)
  await addContentType(zip, (types) =>
    /Extension\s*=\s*["']odttf["']/i.test(types)
      ? types
      : types.replace(
          '</Types>',
          `<Default Extension="odttf" ContentType="${OBFUSCATED_FONT_CONTENT_TYPE}"/></Types>`,
        ),
  )
  // w:embedTrueTypeFonts: Word's next save keeps the faces in the file
  const settings = await zip.file(SETTINGS_PATH)?.async('string')
  if (settings === undefined) {
    zip.file(
      SETTINGS_PATH,
      `${XML_DECL}<w:settings xmlns:w="${W_NS}"><w:embedTrueTypeFonts/></w:settings>`,
    )
    const docRels = (await zip.file(DOCUMENT_RELS_PATH)?.async('string')) ?? EMPTY_RELS
    if (!docRels.includes(SETTINGS_REL_TYPE)) {
      const id = nextRelId(docRels)
      zip.file(
        DOCUMENT_RELS_PATH,
        docRels.replace(
          '</Relationships>',
          () =>
            `<Relationship Id="rId${id}" Type="${SETTINGS_REL_TYPE}" Target="settings.xml"/></Relationships>`,
        ),
      )
    }
    await addContentType(zip, (types) =>
      types.includes('PartName="/word/settings.xml"')
        ? types
        : types.replace(
            '</Types>',
            `<Override PartName="/word/settings.xml" ContentType="${SETTINGS_CONTENT_TYPE}"/></Types>`,
          ),
    )
  } else if (!/<(?:\w+:)?embedTrueTypeFonts\b/.test(settings)) {
    zip.file(
      SETTINGS_PATH,
      insertSettingsChild(settings, 'embedTrueTypeFonts', '<w:embedTrueTypeFonts/>'),
    )
  }
}

/** put `embed` into the w:font at `at`, after the slots that precede it */
function insertEmbed(
  xml: string,
  at: { start: number; end: number },
  tag: string,
  embed: string,
): string {
  let element = xml.slice(at.start, at.end)
  if (element.endsWith('/>')) {
    element = `${element.slice(0, -2)}>${embed}</w:font>`
  } else {
    const rank = SLOT_ORDER.indexOf(tag)
    const later = SLOT_ORDER.slice(rank + 1)
      .map((t) => element.indexOf(`<${t} `))
      .filter((i) => i >= 0)
    const cut = later.length > 0 ? Math.min(...later) : element.length - '</w:font>'.length
    element = element.slice(0, cut) + embed + element.slice(cut)
  }
  return xml.slice(0, at.start) + element + xml.slice(at.end)
}

async function addContentType(zip: JSZip, edit: (xml: string) => string): Promise<void> {
  const xml = await zip.file(CONTENT_TYPES_PATH)?.async('string')
  if (xml === undefined) return
  const next = edit(xml)
  if (next !== xml) zip.file(CONTENT_TYPES_PATH, next)
}
