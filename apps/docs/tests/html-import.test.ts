/** Opening a web page in Word: the markup is made inert before the paste path reads it. */
import { describe, expect, it } from 'vitest'
import {
  decodeHtml,
  docxNameForHtml,
  isHtmlPath,
  sanitizeHtmlForImport,
} from '../src/renderer/html-import'
import { docImportKindForPath, isOpenableDocPath } from '../src/shared/open-file'

const PNG = 'data:image/png;base64,iVBORw0KGgo='

describe('opening a web page', () => {
  it('opens .html and .htm, as a .docx of the same name', () => {
    expect(isHtmlPath('Report.HTML')).toBe(true)
    expect(isHtmlPath('page.htm')).toBe(true)
    expect(isHtmlPath('page.html.docx')).toBe(false)
    expect(isOpenableDocPath('page.htm')).toBe(true)
    expect(docImportKindForPath('page.html')).toBeNull()
    expect(docxNameForHtml('Report.html')).toBe('Report.docx')
  })

  it('keeps the content: headings, lists, tables, runs, links and inline pictures', () => {
    const html = sanitizeHtmlForImport(
      `<html><head><title>T</title><style>p{color:red}</style></head><body>
        <h1>Title</h1><p style="color:#c00">Red <b>bold</b> <a href="https://example.com">link</a></p>
        <ul><li>one</li></ul><table><tr><td>cell</td></tr></table><img src="${PNG}" alt="logo">
      </body></html>`,
    )
    expect(html).toContain('<h1>Title</h1>')
    expect(html).toContain('style="color:#c00"')
    expect(html).toContain('<b>bold</b>')
    expect(html).toContain('href="https://example.com"')
    expect(html).toContain('<li>one</li>')
    expect(html).toContain('<td>cell</td>')
    expect(html).toContain(`src="${PNG}"`)
    expect(html).not.toContain('<style')
    expect(html).not.toContain('<title')
  })

  it('drops scripts, frames, forms, handlers and unsafe links', () => {
    const html = sanitizeHtmlForImport(
      `<p onclick="steal()">Text<script>alert(1)</script></p><iframe src="https://x"></iframe>
       <form><input value="x"></form><a href="javascript:alert(1)">bad</a>`,
    )
    expect(html).not.toMatch(/script|iframe|onclick|<form|<input|javascript:/i)
    expect(html).toContain('Text')
    expect(html).toContain('<a>bad</a>')
  })

  it('never lets a picture or background be fetched from the web', () => {
    const html = sanitizeHtmlForImport(
      `<p>a</p><img src="https://example.com/x.png" alt="Chart"><img src="//cdn/y.png">
       <div style="color:red;background:url(https://t/x.png)">b</div>`,
    )
    expect(html).not.toMatch(/https:\/\/example|\/\/cdn|url\(/)
    expect(html).toContain('[Chart]')
    expect(html).toContain('color:red')
  })

  it('passes the size a page shows a picture at, never wider than the text column', () => {
    const meta = (html: string) =>
      JSON.parse(
        new DOMParser()
          .parseFromString(sanitizeHtmlForImport(html), 'text/html')
          .querySelector('img')!
          .getAttribute('data-image-meta')!,
      ) as { imageWidthPx: number; imageHeightPx: number }
    expect(meta(`<img src="${PNG}" width="240" height="160">`)).toEqual({
      imageWidthPx: 240,
      imageHeightPx: 160,
    })
    expect(meta(`<img src="${PNG}" style="width: 1248px; height: 480px">`)).toEqual({
      imageWidthPx: 624,
      imageHeightPx: 240,
    })
  })

  it('leaves nothing for a page with nothing to show', () => {
    expect(sanitizeHtmlForImport('<script>x()</script>')).toBe('')
  })

  it('reads the declared charset', () => {
    const latin1 = new Uint8Array([
      ...new TextEncoder().encode('<meta charset="iso-8859-1"><p>caf'),
      0xe9,
      ...new TextEncoder().encode('</p>'),
    ])
    expect(decodeHtml(latin1)).toContain('café')
    expect(decodeHtml(new TextEncoder().encode('<p>naïve</p>'))).toContain('naïve')
  })
})
