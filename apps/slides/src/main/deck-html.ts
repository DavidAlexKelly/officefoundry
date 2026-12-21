/**
 * Export as HTML: the deck as one self-contained web page that runs in any
 * browser. Each slide is the same vector SVG the PDF export prints (text stays
 * selectable and searchable; a slide the SVG backend cannot build is its PNG),
 * the faces it uses are embedded, and a small script turns the page into a
 * slide show: arrow keys, space, Page Up/Down, Home/End, a click or a swipe
 * move between slides, N shows the speaker notes, and G shows every slide.
 * With scripts off, or printed, the page is every slide one under the other.
 *
 * The page also carries the deck itself (the .pptx, base64, in an inert
 * script element), so opening the page again in PowerPoint gives back the
 * deck exactly as it was, not a rebuild of what the page shows.
 */
import type { ExportPdfLink, ExportPdfPage } from '../shared/ipc'
import { buildPdfLinkOverlays } from './pdf-export'

/** the element type that marks the deck a page carries */
export const DECK_HTML_TYPE = 'application/vnd.genoffice.pptx+base64'
export const DECK_HTML_ID = 'genoffice-deck'

export interface DeckHtmlOptions {
  title: string
  pages: ExportPdfPage[]
  widthPx: number
  heightPx: number
  links?: ExportPdfLink[][]
  /** speaker notes, one per page ('' for none) */
  notes?: string[]
  fontCss?: string
  /** the deck as .pptx bytes, for opening the page again as the deck */
  deck?: Uint8Array
  lang?: string
}

function esc(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

/** CSS inside <style> must not hold `<` (a `</style>` would end the block) */
const safeCss = (css: string | undefined) => (css ? css.replace(/</g, '\\3c ') : '')

function base64Of(bytes: Uint8Array): string {
  let out = ''
  const CHUNK = 0x8000
  for (let i = 0; i < bytes.length; i += CHUNK) {
    out += String.fromCharCode(...bytes.subarray(i, i + CHUNK))
  }
  return btoa(out)
}

function pageMarkup(page: ExportPdfPage): string {
  return 'svg' in page ? page.svg : `<img alt="" src="data:image/png;base64,${page.png}">`
}

/** the slide show: kept small and dependency-free; it only moves between the page's slides */
const SHOW_SCRIPT = `(function(){
var d=document,b=d.body,s=[].slice.call(d.querySelectorAll('.slide')),n=s.length,i=0;
if(!n)return;b.classList.add('show');
var c=d.getElementById('count');
function go(k){i=Math.max(0,Math.min(n-1,k));for(var j=0;j<n;j++)s[j].classList.toggle('on',j===i);
if(c)c.textContent=(i+1)+' / '+n;if(location.hash!=='#pg'+(i+1))history.replaceState(null,'','#pg'+(i+1));}
var m=/^#pg(\\d+)$/.exec(location.hash);go(m?+m[1]-1:0);
d.addEventListener('keydown',function(e){if(e.ctrlKey||e.metaKey||e.altKey)return;var k=e.key;
if(k==='ArrowRight'||k==='ArrowDown'||k==='PageDown'||k===' '||k==='Enter'){go(i+1);}
else if(k==='ArrowLeft'||k==='ArrowUp'||k==='PageUp'||k==='Backspace'){go(i-1);}
else if(k==='Home'){go(0);}else if(k==='End'){go(n-1);}
else if(k==='n'||k==='N'){b.classList.toggle('notes');return;}
else if(k==='g'||k==='G'){b.classList.toggle('grid');return;}
else return;e.preventDefault();});
d.addEventListener('click',function(e){var a=e.target.closest&&e.target.closest('a');
if(a){var h=/^#pg(\\d+)$/.exec(a.getAttribute('href')||'');if(h){e.preventDefault();b.classList.remove('grid');go(+h[1]-1);}return;}
if(e.target.closest&&e.target.closest('.bar,.note'))return;
if(b.classList.contains('grid')){var t=e.target.closest&&e.target.closest('.slide');if(t){b.classList.remove('grid');go(s.indexOf(t));}return;}
go(e.clientX<innerWidth/4?i-1:i+1);});
var x0=null;d.addEventListener('touchstart',function(e){x0=e.touches[0].clientX;},{passive:true});
d.addEventListener('touchend',function(e){if(x0===null)return;var dx=e.changedTouches[0].clientX-x0;x0=null;
if(Math.abs(dx)>40)go(dx<0?i+1:i-1);},{passive:true});
d.getElementById('prev').onclick=function(e){e.stopPropagation();go(i-1);};
d.getElementById('next').onclick=function(e){e.stopPropagation();go(i+1);};
d.getElementById('notes').onclick=function(e){e.stopPropagation();b.classList.toggle('notes');};
d.getElementById('grid').onclick=function(e){e.stopPropagation();b.classList.toggle('grid');};
})();`

export function buildDeckHtml(opts: DeckHtmlOptions): string {
  const ratio = opts.widthPx > 0 && opts.heightPx > 0 ? opts.widthPx / opts.heightPx : 16 / 9
  const r = Math.round(ratio * 10000) / 10000
  const hasNotes = opts.notes?.some((note) => note.trim()) ?? false
  const slides = opts.pages
    .map((page, i) => {
      const note = opts.notes?.[i]?.trim() ?? ''
      const noteHtml = note
        ? `<aside class="note">${esc(note).replace(/\r?\n/g, '<br>')}</aside>`
        : ''
      return (
        `<section class="slide" id="pg${i + 1}" aria-label="Slide ${i + 1}">` +
        `<div class="frame">${pageMarkup(page)}${buildPdfLinkOverlays(opts.links?.[i])}</div>` +
        `${noteHtml}</section>`
      )
    })
    .join('\n')
  const deck = opts.deck
    ? `\n<script type="${DECK_HTML_TYPE}" id="${DECK_HTML_ID}">${base64Of(opts.deck)}</script>`
    : ''
  const lang = opts.lang ? ` lang="${esc(opts.lang)}"` : ''
  return `<!DOCTYPE html>
<html${lang}>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="generator" content="OfficeFoundry PowerPoint">
<title>${esc(opts.title)}</title>
<style>
${safeCss(opts.fontCss)}
html,body{margin:0;background:#1f1f1f;color:#eee;font-family:system-ui,-apple-system,"Segoe UI",sans-serif}
.slide{margin:24px auto;width:min(96vw,1100px)}
.frame{position:relative;aspect-ratio:${r};background:#fff;overflow:hidden;box-shadow:0 2px 12px rgba(0,0,0,.5)}
.frame>svg,.frame>img{display:block;width:100%;height:100%}
.frame a{position:absolute;display:block}
.note{margin:10px 2px 0;font-size:14px;line-height:1.5;color:#ccc;white-space:normal}
.bar{display:none}
body.show{overflow:hidden;height:100vh}
body.show .slide{display:none;margin:0;position:fixed;inset:0 0 48px;width:auto}
body.show .slide.on{display:flex;flex-direction:column;align-items:center;justify-content:center}
body.show .frame{width:min(100vw - 32px,(100vh - 80px) * ${r});max-height:calc(100vh - 80px)}
body.show .note{display:none}
body.show.notes .slide.on .frame{width:min(100vw - 32px,(100vh - 260px) * ${r})}
body.show.notes .slide.on .note{display:block;width:min(100vw - 32px,900px);max-height:170px;overflow:auto}
body.show .bar{display:flex;position:fixed;left:0;right:0;bottom:0;height:48px;align-items:center;justify-content:center;gap:8px}
.bar button{font:inherit;font-size:13px;color:#eee;background:#333;border:1px solid #555;border-radius:6px;padding:5px 12px;cursor:pointer}
.bar button:hover{background:#444}
#count{min-width:72px;text-align:center;font-size:13px;color:#bbb}
body.show.grid{overflow:auto;height:auto}
body.show.grid .slide{display:inline-block;position:static;width:calc(25vw - 28px);margin:12px;vertical-align:top;cursor:pointer}
body.show.grid .frame{width:100%;max-height:none}
@media print{
html,body{background:#fff}
body.show .slide,.slide{display:block!important;position:static;width:100%;margin:0;page-break-after:always;break-after:page}
body.show .frame,.frame{width:100%;box-shadow:none}
.note,.bar{display:none!important}
}
</style>
</head>
<body>
<main>
${slides}
</main>
<nav class="bar" aria-label="Slide show">
<button id="prev" type="button" aria-label="Previous slide">&#8592;</button>
<span id="count" aria-live="polite"></span>
<button id="next" type="button" aria-label="Next slide">&#8594;</button>
<button id="grid" type="button" title="All slides (G)">All slides</button>${hasNotes ? '\n<button id="notes" type="button" title="Speaker notes (N)">Notes</button>' : '\n<span id="notes" hidden></span>'}
</nav>
<script>${SHOW_SCRIPT}</script>${deck}
</body>
</html>
`
}

/** the deck a page exported from here carries, or null for any other page */
export function deckFromHtml(html: string): Uint8Array | null {
  const at = html.indexOf(`id="${DECK_HTML_ID}"`)
  if (at < 0) return null
  const open = html.lastIndexOf('<script', at)
  if (open < 0 || !html.slice(open, at).includes(DECK_HTML_TYPE)) return null
  const start = html.indexOf('>', at) + 1
  const end = html.indexOf('</script>', start)
  if (start <= 0 || end < 0) return null
  const text = html.slice(start, end).replace(/\s+/g, '')
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(text) || text.length === 0) return null
  try {
    const raw = atob(text)
    const bytes = new Uint8Array(raw.length)
    for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i)
    // a .pptx is a zip: anything else is not a deck
    return bytes[0] === 0x50 && bytes[1] === 0x4b ? bytes : null
  } catch {
    return null
  }
}
