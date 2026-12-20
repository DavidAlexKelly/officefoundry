import { DARK_PAGE_FILTER_ID, darkPageFilterMatrices } from '../editor/dark-page'

const [INVERT, COMPRESS] = darkPageFilterMatrices()

/**
 * The dark page's colour remap (editor/dark-page.ts) as an SVG filter, for
 * document content that is painted rather than declared (a backdrop panel's
 * picture fill): `.page-dark .doc-textbox-panel` in styles.css applies it.
 * Screen only, like every dark-page twin; the document is never touched.
 */
export function DarkPageFilter() {
  return (
    <svg aria-hidden width="0" height="0" style={{ position: 'absolute' }} focusable="false">
      <filter id={DARK_PAGE_FILTER_ID} colorInterpolationFilters="sRGB">
        <feColorMatrix type="matrix" values={INVERT} />
        <feColorMatrix type="matrix" values={COMPRESS} />
      </filter>
    </svg>
  )
}
