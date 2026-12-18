import { describe, expect, it } from 'vitest'
import { pdfFrameDocument, pdfFrameUrl } from '../src/renderer/browser/pdf-view'

const WORD = 'https://foundry.example/widgets/set/word/'

describe("Word's PDF frame", () => {
  it('is a page next to Word in an ordinary build', () => {
    expect(pdfFrameUrl('local', 'dark', 'https://office.example/app/')).toBe(
      'https://office.example/app/pdf/index.html?host=local&theme=dark',
    )
  })

  it("is a document Word writes in a widget build, loading the PDF widget's editor", () => {
    const html = pdfFrameDocument('../pdf/logic/pdf-loader.js', 'foundry', 'light', WORD)
    const doc = new DOMParser().parseFromString(html, 'text/html')
    const meta = doc.querySelector<HTMLMetaElement>('meta[name="genoffice-embed"]')!
    expect(new URLSearchParams(meta.content).get('host')).toBe('foundry')
    expect(new URLSearchParams(meta.content).get('theme')).toBe('light')
    const scripts = [...doc.querySelectorAll('script')]
    expect(scripts).toHaveLength(1)
    expect(scripts[0]!.type).toBe('module')
    expect(scripts[0]!.getAttribute('src')).toBe(
      'https://foundry.example/widgets/set/pdf/logic/pdf-loader.js',
    )
    expect(doc.getElementById('root')).not.toBeNull()
  })

  it('keeps what it is given inside its attributes', () => {
    const html = pdfFrameDocument('x.js', 'foundry', '"><script>alert(1)</script>', WORD)
    const doc = new DOMParser().parseFromString(html, 'text/html')
    expect(doc.querySelectorAll('script')).toHaveLength(1)
  })
})
