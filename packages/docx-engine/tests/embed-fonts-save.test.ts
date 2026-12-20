/** saveDocx({ embedFonts }): faces written into the font table, read back as embedded fonts. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildBlankDocx,
  deobfuscateOdttf,
  obfuscateOdttf,
  parseDocx,
  saveDocx,
  type EmbedFontFace,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

function fakeSfnt(seed: number): Uint8Array {
  const b = new Uint8Array(80)
  for (let i = 0; i < b.length; i++) b[i] = (i * 13 + seed) & 0xff
  b.set([0x00, 0x01, 0x00, 0x00], 0)
  return b
}

const face = (family: string, bold: boolean, italic: boolean, seed: number): EmbedFontFace => ({
  family,
  bold,
  italic,
  data: fakeSfnt(seed),
})

async function saveWith(bytes: Uint8Array, faces: EmbedFontFace[]): Promise<Uint8Array> {
  const parsed = await parseDocx(bytes)
  const blocks = parsed.blocks
    .filter((b) => !b.hidden)
    .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! }))
  return saveDocx(parsed, blocks, { embedFonts: faces })
}

describe('saveDocx embedFonts', () => {
  it('round-trips faces through the font table, settings and content types', async () => {
    const faces = [
      face('Roboto', false, false, 1),
      face('Roboto', true, false, 2),
      face('Roboto', true, true, 3),
      face('Roboto Medium', false, false, 4),
    ]
    const saved = await saveWith(await buildBlankDocx(), faces)
    const parsed = await parseDocx(saved)
    const got = (parsed.embeddedFonts ?? []).map((f) => [f.family, f.bold, f.italic, f.data])
    expect(got).toEqual(
      expect.arrayContaining(faces.map((f) => [f.family, f.bold, f.italic, f.data])),
    )
    expect(got).toHaveLength(4)

    const zip = await JSZip.loadAsync(saved)
    const table = await zip.file('word/fontTable.xml')!.async('string')
    // one w:font per family, its slots in schema order
    expect(table.match(/<w:font w:name="Roboto">/g)).toHaveLength(1)
    const roboto = /<w:font w:name="Roboto">.*?<\/w:font>/.exec(table)![0]
    expect(roboto.indexOf('w:embedRegular')).toBeLessThan(roboto.indexOf('w:embedBold '))
    expect(roboto.indexOf('w:embedBold ')).toBeLessThan(roboto.indexOf('w:embedBoldItalic'))
    // the parts are obfuscated on disk
    const part = zip.file(/^word\/fonts\/.*\.odttf$/)[0]!
    expect((await part.async('uint8array')).subarray(0, 4)).not.toEqual(
      new Uint8Array([0, 1, 0, 0]),
    )
    const types = await zip.file('[Content_Types].xml')!.async('string')
    expect(types).toContain('Extension="odttf"')
    expect(types).toContain('PartName="/word/fontTable.xml"')
    expect(types).toContain('PartName="/word/settings.xml"')
    expect(await zip.file('word/settings.xml')!.async('string')).toContain(
      '<w:embedTrueTypeFonts/>',
    )
  })

  it('fills slots of an existing w:font entry and keeps the ones it has', async () => {
    const bytes = await buildDocx({
      bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      extraRels:
        '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>',
      extraParts: [
        {
          path: 'word/fontTable.xml',
          xml:
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
            '<w:font w:name="Roboto"><w:panose1 w:val="02000000000000000000"/></w:font></w:fonts>',
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
        },
      ],
    })
    const saved = await saveWith(bytes, [face('Roboto', false, true, 5)])
    const zip = await JSZip.loadAsync(saved)
    const table = await zip.file('word/fontTable.xml')!.async('string')
    expect(table).toMatch(/<w:font w:name="Roboto"><w:panose1[^>]*\/><w:embedItalic r:id="rId\d+"/)
    expect(table).toContain('xmlns:r=')
  })

  it('obfuscates as an involution of the de-obfuscation', () => {
    const sfnt = fakeSfnt(9)
    const key = '{01234567-89AB-CDEF-0123-456789ABCDEF}'
    const odttf = obfuscateOdttf(sfnt, key)
    expect(odttf).not.toEqual(sfnt)
    expect(deobfuscateOdttf(odttf, key)).toEqual(sfnt)
  })
})
