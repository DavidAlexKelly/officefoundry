/**
 * The browser's w:altChunk HTML converter: markup in, a .docx the parser reads.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { altChunkHtmlToDocx } from '../src/renderer/browser/alt-chunk-html'

async function bodyOf(html: string): Promise<string> {
  const bytes = await altChunkHtmlToDocx(html)
  expect(bytes).not.toBeNull()
  const zip = await JSZip.loadAsync(bytes!)
  const xml = await zip.file('word/document.xml')!.async('string')
  return xml.replace(/^[\s\S]*<w:body>|<\/w:body>[\s\S]*$/g, '')
}

describe('altChunkHtmlToDocx', () => {
  it('writes one paragraph per block and keeps run formatting', async () => {
    const body = await bodyOf(
      '<html><head><title>x</title><style>p{}</style></head><body>' +
        '<p>Plain <b>bold</b> and <i>slanted</i></p><h2>Head</h2><div>Third</div></body></html>',
    )
    expect(body.match(/<w:p>|<w:p /g) ?? []).toHaveLength(3)
    expect(body).toContain('<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bold</w:t>')
    expect(body).toContain('<w:rPr><w:i/></w:rPr><w:t xml:space="preserve">slanted</w:t>')
    expect(body).toContain('<w:pStyle w:val="Heading2"/>')
    // the head and its style sheet are not text
    expect(body).not.toContain('p{}')
    expect(body).not.toContain('>x<')
  })

  it('numbers ordered lists, bullets the others, and keeps line breaks', async () => {
    const body = await bodyOf(
      '<ol start="3"><li>c</li><li>d</li></ol><ul><li>e</li></ul><p>a<br>b</p>',
    )
    expect(body).toContain('>3. </w:t>')
    expect(body).toContain('>4. </w:t>')
    expect(body).toContain('>• </w:t>')
    expect(body).toContain('<w:r><w:br/></w:r>')
  })

  it('makes a table of the rows and cells, header cells bold', async () => {
    const body = await bodyOf(
      '<table><tr><th>H</th><th>I</th></tr><tr><td colspan="2">wide</td></tr></table>',
    )
    expect(body.match(/<w:tr>/g) ?? []).toHaveLength(2)
    expect(body).toContain('<w:gridSpan w:val="2"/>')
    expect(body).toContain('<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">H</w:t>')
  })

  it('escapes text and runs no script', async () => {
    const body = await bodyOf('<p>a &lt; b &amp; "c"</p><script>window.ran = true</script>')
    expect(body).toContain('a &lt; b &amp; &quot;c&quot;')
    expect((window as { ran?: boolean }).ran).toBeUndefined()
    expect(body).not.toContain('window.ran')
  })

  it('gives nothing back for empty markup', async () => {
    expect(await altChunkHtmlToDocx('   ')).toBeNull()
    expect(await altChunkHtmlToDocx('<html><body><script>x</script></body></html>')).toBeNull()
  })
})
