# Writing HTML for Word and PowerPoint

Give this page to an AI (or a person) writing a document or deck as one HTML
file. Open the file in Word or PowerPoint: what follows maps onto the app's
own objects, so the result can still be edited. Write one self-contained
file. Scripts never run and nothing is fetched, so put pictures inline as
`data:` URLs and the style in a `<style>` element.

## Word

Write an ordinary page: `h1`–`h6`, `p`, `ul`/`ol`, `table`, `img`, `strong`,
`em`, `a`. These conventions add what a web page has no words for:

| Write                                                           | You get in Word                                                                                |
| --------------------------------------------------------------- | ---------------------------------------------------------------------------------------------- |
| `@page { size: A4 landscape; margin: 2cm 2.5cm }`               | Paper size, orientation and margins (`A3`–`A5`, `B5`, `letter`, `legal`, `ledger`, or lengths) |
| `<header data-doc-header>Acme — Report</header>`                | The page header (one line per block or `<br>`)                                                 |
| `<footer data-doc-footer>Page {PAGE} of {NUMPAGES}</footer>`    | The page footer, with page numbers                                                             |
| `<nav data-toc></nav>`                                          | A table of contents built from the headings                                                    |
| `break-before: page` (inline or in the style sheet)             | A page break before that paragraph; `break-after: page` after it                               |
| `<div data-page-break></div>` or `<hr class="page-break">`      | A page break between two blocks                                                                |
| `data-style="Quote"` on a paragraph, or on a block of them      | That Word style (`Title`, `Subtitle`, `Quote`, `Intense Quote`, `Heading 1`…)                  |
| `text-align`, `margin-left`, `text-indent`, `margin-top/bottom` | Alignment, left and first-line indent, space before and after                                  |
| `background-color` on a paragraph                               | Paragraph shading                                                                              |
| colour, size, weight, family, underline of text                 | The runs' own formatting                                                                       |

A page colour on `<body>` becomes the document's page colour. A block drawn
for its looks (a gradient panel, a chart in `svg`) comes in as a picture with
its caption kept as text. Footnotes and comments have no convention yet: write
them as text.

## PowerPoint

Make each slide a `<section data-slide>`. PowerPoint lays each one out at
**1280 × 720 px** (the deck's shape, 16:9) with your style sheet, and rebuilds
what is in it where it is:

| In the section                                                                                                             | You get in PowerPoint                                                                                      |
| -------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------- |
| Text (headings, paragraphs, spans)                                                                                         | Text boxes; bold, italic, underline, colour, size, font, alignment, line spacing and `text-transform` kept |
| `ul` / `ol` of plain items                                                                                                 | One bulleted text box (`disc`, `circle`, `square`, numbers, or an `li::before { content: "→" }` bullet)    |
| A box with a solid colour (translucent too) or a simple gradient                                                           | A rectangle, rounded rectangle (`border-radius`) or ellipse (`50%`) with that fill                         |
| A border the same on every side                                                                                            | The shape's outline; a border on some sides only (an accent bar) becomes a thin rectangle                  |
| Text alone inside such a box (a card, a pill, a button)                                                                    | The shape's own text, padded where the page puts it                                                        |
| The section's own colour or two-stop gradient                                                                              | The slide background                                                                                       |
| `<aside class="notes">` or `[data-notes]`                                                                                  | Speaker notes (one line per `p` or `li`)                                                                   |
| `img`, `svg`, `canvas`; anything with `filter`, rotation or scaling, `clip-path`, `mask`, blend modes or gradient text     | A picture of it, in place, cut at the slide's edge                                                         |
| Other paint: background pictures, radial gradients with a position, several layered gradients, `::before`/`::after` shapes | A picture of the box's paint under its text, which stays text                                              |

A simple gradient is one `linear-gradient` (any angle or `to …` side) or a
`radial-gradient` with no position, with stops in `%` or none.

Tips for a good result:

- Size and place with CSS (`padding`, flex, grid, `position: absolute`): what
  matters is where things end up, not how they got there.
- Keep text as text: put words in elements, not in pictures or `::before`
  content (other than a list bullet).
- Pick fonts the viewer has, or name a common one first; generic families map
  to the deck's font (`monospace` to Consolas, `serif` to Georgia).
- Keep everything inside the 1280 × 720 frame; what overflows the slide is cut.
- Tables are rebuilt cell by cell as shapes and text, so they keep their look
  but are not PowerPoint tables.

A page without `data-slide` sections still opens: each top heading starts a
slide, its lists and paragraphs become the body, and blocks drawn for their
looks become pictures.

## Example

```html
<!DOCTYPE html>
<html>
  <head>
    <title>Q3 Review</title>
    <style>
      body {
        margin: 0;
        font-family: Calibri, sans-serif;
        color: #f4f4f8;
      }
      section[data-slide] {
        padding: 64px 80px;
        background: linear-gradient(135deg, #0b1020, #1d2b64);
      }
      h1 {
        font-size: 64px;
        margin: 0 0 16px;
      }
      .cards {
        display: flex;
        gap: 24px;
        margin-top: 40px;
      }
      .card {
        flex: 1;
        background: #ffffff14;
        border: 1px solid #ffffff30;
        border-radius: 16px;
        padding: 24px;
      }
      .card b {
        display: block;
        font-size: 44px;
      }
    </style>
  </head>
  <body>
    <section data-slide>
      <h1>Key numbers</h1>
      <div class="cards">
        <div class="card"><b>$4.2M</b>Revenue, up 18%</div>
        <div class="card"><b>31%</b>Operating margin</div>
      </div>
      <aside class="notes"><p>Open with the margin story.</p></aside>
    </section>
  </body>
</html>
```
