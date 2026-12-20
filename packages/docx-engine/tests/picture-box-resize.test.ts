/**
 * A picture anchored among shapes (a converted PDF page's panels) resized on
 * its own: the saved drawing carries the new size in wp:extent and in the
 * picture's own frame, so Word and LibreOffice draw it at that size.
 */
import { describe, expect, it } from 'vitest'
import { patchTextboxSizes } from '../src/generate'

const picture = (id: number, cx: number, cy: number) =>
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
  '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'

describe('patchTextboxSizes on a picture sharing its paragraph', () => {
  it('writes the new size into wp:extent and the picture frame of that drawing only', () => {
    const xml = `<w:p>${picture(1, 952500, 190500)}${picture(2, 3105150, 238125)}</w:p>`
    const out = patchTextboxSizes(xml, [null, { wPx: 226, hPx: 45, drawingIndex: 1 }])
    const [first, second] = out.split('</w:drawing>')
    expect(first).toContain('<wp:extent cx="952500" cy="190500"/>')
    expect(first).toContain('<a:ext cx="952500" cy="190500"/>')
    expect(second).toContain('<wp:extent cx="2152650" cy="428625"/>')
    expect(second).toContain('<a:ext cx="2152650" cy="428625"/>')
  })
})
