# The AI bridge: AIP Logic functions that edit documents

Word, Excel and PowerPoint can hand a request in the user's words, and the
open document's state, to an AIP Logic function, and carry out what it sends
back as their own edit operations. The function never touches the file: it
returns a list of ops, the editor checks every one without changing anything,
the user sees the plan, and Apply makes it one undo step.

```
user request ─┐
              ├─▶ AIP Logic function ──▶ {"type":"edit", "summary", "ops":[…]}
editor state ─┘                                 │
                                    checked by the editor (dry run)
                                    refused ops go back once, with the reasons
                                                │
                                  the user applies or discards (one undo step)
```

The code: `packages/host/src/ai.ts` (protocol, turn loop, Foundry transport in
`foundry.ts`), `packages/host/src/ai-widget.ts` (the Workshop path),
`packages/ui/src/ai-assistant.tsx` (the panel), and one adapter per editor:
`apps/docs/src/renderer/ai-editor.ts`, `apps/sheets/src/renderer/ai-editor.ts`,
`apps/slides/src/renderer/ai-editor.ts`.

## 1. The function

Make one AIP Logic function for all three editors (or one per editor: the
`app` input says which is calling). Its inputs, all strings:

| Input      | What it holds                                                                                                                                                                                                                                                                                                                                               |
| ---------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `app`      | `word`, `excel` or `powerpoint`                                                                                                                                                                                                                                                                                                                             |
| `request`  | the user's request, in their words                                                                                                                                                                                                                                                                                                                          |
| `context`  | the open document's state: Word's block list (every block with its index), page setup, headers and footers, unresolved comments, notes, tracked changes, shapes and text boxes, the colours it uses and the selection; Excel's sheets with ids, a sample of each, the colours in use and the selection; PowerPoint's slides as JSON with the colours in use |
| `guide`    | the editor's op reference: every op it accepts, with its fields, and the addressing rules                                                                                                                                                                                                                                                                   |
| `history`  | earlier turns of the conversation, a JSON array of `{role, text}` (`[]` for none)                                                                                                                                                                                                                                                                           |
| `feedback` | empty, or why the previous reply could not be used (for refused ops, it quotes them)                                                                                                                                                                                                                                                                        |

Its output: a string holding one JSON object (a struct with the same fields
works too, `ops` then being a JSON string), one of

```json
{ "type": "edit", "summary": "Made the headings blue", "ops": [ … ] }
{ "type": "clarify", "question": "The table on page 2 or page 4?" }
{ "type": "answer", "text": "The deck has 12 slides; 3 have no title." }
{ "type": "read", "items": [{ "blocks": [12, 18] }, "comments"] }
```

A markdown fence around the JSON is tolerated, and so is a bare array (read
as `edit` ops).

A `read` reply asks for more of the document than the context holds (Word
abridges long blocks and leaves some parts out). The editor answers it and
calls the function again at once, with the answer added to `context` under
`Read 1 (…)`; up to 4 reads a turn, which do not count as the corrective
retry. Word reads `{"blocks":[start,end]}` (the full HTML of those blocks, up
to 60 at a time), `"comments"`, `"notes"`, `"headers"`, `"revisions"` and
`"styles"`. Excel and PowerPoint send their whole state and answer a read
with "nothing more to read". A function called from Workshop cannot read: the
reply is refused there.

### A system prompt to start from

```
You edit the user's open {app} document by replying with JSON only.

The document's state is in CONTEXT. The operations you may use, their fields
and how to address things are in GUIDE; use nothing that is not there.

Reply with exactly one JSON object:
- {"type":"edit","summary":"<one sentence for the user>","ops":[...]} to change the document;
- {"type":"clarify","question":"..."} only when the request could mean clearly different
  things and guessing wrong would be costly; ask one short question. Never ask for what
  CONTEXT already shows (a colour, a shape, a block): look it up and act;
- {"type":"answer","text":"..."} when the user asks about the document rather than for a change;
- {"type":"read","items":[...]} when you need more of the document than CONTEXT shows
  (GUIDE says what can be read); the answer comes back in CONTEXT.

Rules:
- Address things only by the ids and indexes in CONTEXT. Never invent ids.
- When the request is clear, act on it in this reply and say in the summary what changed.
- Change only what was asked; give only the fields the user asked to change.
- "this", "it", "here", "these" mean the selection in CONTEXT when there is one.
- Prefer few ops that cover many items (a range, a target matching several blocks)
  over one op per item.
- If FEEDBACK is not empty, your last reply was refused: fix exactly what it says and
  send the whole corrected reply again.

HISTORY: {history}
GUIDE: {guide}
CONTEXT: {context}
FEEDBACK: {feedback}
REQUEST: {request}
```

The guide is sent on every call by default, so the function always has the op
list that matches the deployed editors. It is a few thousand tokens (Word's is
the longest); a function that keeps its own copy can be called with the guide
left out (`runAiTurn(…, { sendGuide: false })`).

### How the editors read ops

- **Word**: the doc-ops of `apps/docs/src/renderer/doc-ops/ops.ts`, addressed
  by block index, text containment or the selection, plus two content ops for
  new or rewritten text: `insertHtml {after, html}` and
  `replaceBlocks {startIndex, endIndex, html}` (restricted HTML: headings,
  paragraphs, lists, tables, code, quotes, `<formula>` LaTeX). Changed blocks
  carry the yellow AI mark until the user clears it. Shapes, text boxes,
  pictures and colours, clean-up, and what lives outside the blocks (page
  setup, styles, headers and footers, comments, tracked changes, notes) have
  ops of their own, below.
- **Excel**: the workbook DSL of `packages/xlsx-gateway/src/domain/workbook-dsl.ts`
  (56 ops: `set_range`, `set_formula`, `format_range`, `sort_range`,
  `add_chart`, `add_pivot`, …), every op naming its sheet by id. The guide is
  written from the DSL's schema, so it cannot fall behind it. Structural ops
  (rows, columns, sheets) and cell edits go in separate replies. The bridge op
  `recolor {from, to, in?: ["fill","text"], sheetId?, range?, tolerance?}`
  (`apps/sheets/src/renderer/ai-recolor.ts`) swaps a colour or a family in
  cell fills and font colours; it becomes `format_range` ops before the check.
- **PowerPoint**: the ops of `@genoffice/pptx-ops` (text, element, insert,
  table, slide and deck groups), addressed by the durable slide (`s_<n>`) and
  element (`e_…`) ids of the context, plus `insertSlidesFromHtml {after, html}`
  which turns a page of `<section data-slide>` (see [ai-html.md](ai-html.md))
  into native, editable slides — the efficient way to make new designed slides.
  The deck op `recolor {from, to, in?: ["fill","line","text"], slides?, tolerance?}`
  swaps a colour or a family across the deck: shape fills, outlines and only
  the matching text runs, group children and table cells included.

In all three, `from` is a colour, a list of them or a family (red, orange,
yellow, green, teal, blue, purple, pink, brown, gray, black, white); the
context lists the colours in use with their families
(`packages/host/src/ai-colors.ts`).

### Shapes, text boxes and colours in Word

Text boxes, panels and other drawings are protected blocks, out of the block
ops' reach. The context lists them under **Shapes and text boxes**, each with an
id `s<block>.<n>` (the nth drawing anchored in that block), its kind, fill,
outline, wrap, size, position and text, and lists **Colours in use**: every
colour of the body with its family (green, purple, …) and where it is used
(text runs, shadings, table cells, shape fills, outlines and text). Their ops:

| Op              | What it does                                                                                                                                      |
| --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------- |
| `recolor`       | swaps a colour, a list of colours or a whole family for another everywhere at once; `in` narrows it to some places, `tolerance` takes near shades |
| `setShapeStyle` | fill, outline colour and width, rotation, flips, text direction                                                                                   |
| `setShapeWrap`  | in line, square left or right, top and bottom, in front of the text or behind it                                                                  |
| `setShapeSize`  | width and height in points                                                                                                                        |
| `setShapeText`  | colour, bold, italic, underline, size, font and alignment of a box's text, and find/replace in it                                                 |
| `moveShape`     | moves shapes by so many points on the page                                                                                                        |
| `alignShape`    | lines shapes up with the page, the margins or each other (left, center, right, top, middle, bottom, distribute)                                   |
| `arrangeShape`  | brings shapes to the front or back, or one step forward or backward                                                                               |

`shape` is an id, a list of ids, or `"all"`. "Recolour the green boxes purple
and put them behind the text" is one reply:

```json
{
  "type": "edit",
  "summary": "The green boxes are purple now, behind the text",
  "ops": [
    { "op": "recolor", "from": "green", "to": "#7F00FF", "in": ["shapeFill", "shapeOutline"] },
    { "op": "setShapeWrap", "shape": "all", "wrap": "behind" }
  ]
}
```

These ops make the same changes as the Shape Format tab, so they save into the
file the same way.

New drawings and the ops that take them away or put them together
(`doc-ops/object-insert-ops.ts`):

| Op               | What it does                                                                                                                       |
| ---------------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| `insertShape`    | a rectangle, ellipse, arrow, star, callout or line … after a block; then `setShapeStyle` / `setShapeText` on its id                |
| `insertTextBox`  | a text box with its text, size, position, fill, border and font                                                                    |
| `insertPicture`  | a PNG, JPEG or GIF `data:` URL, or an SVG the function writes (a diagram, an icon), in line or floating                            |
| `deleteShape`    | deletes shapes whose paragraph holds nothing else                                                                                  |
| `duplicateShape` | a copy of a shape (kind, size, colours, text), offset a little                                                                     |
| `groupShapes`    | groups shapes, or `ungroupShapes` takes a group apart                                                                              |
| `fitShapeToText` | moves and resizes a shape to sit around a run of blocks, with some padding: the way to line a panel up with the text it belongs to |

Shapes inside headers, footers and table cells are not in the list and these
ops cannot reach them.

### Clean-up in Word

`tidy` removes empty paragraphs, joins lines a PDF or web conversion broke
mid-sentence (a hyphen at the break goes) and collapses doubled spaces;
`makeConsistent {like, blocks?, include?}` gives paragraphs the font, size,
colour, alignment, spacing and indents of a model block
(`doc-ops/tidy-ops.ts`).

### Beyond the blocks in Word

These go through the app's own state, as the ribbon and panes do
(`doc-ops/app-ops.ts`):

| Op                                                                             | What it does                                                                                |
| ------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------- |
| `setPageSetup`, `insertSectionBreak`                                           | paper, orientation, margins, columns, different first page, page numbering; section breaks  |
| `defineStyle`                                                                  | changes a style everywhere it is used (or makes one): "make every heading purple" is one op |
| `setHeaderFooter`                                                              | header or footer text with `{PAGE}` / `{NUMPAGES}`; the first-page and even-page variants   |
| `setWatermark`                                                                 | a text watermark, or none                                                                   |
| `addComment`, `replyComment`, `editComment`, `resolveComment`, `deleteComment` | comments, written by "Ask AI"                                                               |
| `acceptChanges`, `rejectChanges`, `setTrackChanges`                            | tracked changes by id, author, type or range; Track Changes on or off                       |
| `insertNote`, `editNote`, `deleteNote`                                         | footnotes and endnotes                                                                      |

While Track Changes is on, what Apply changes is recorded as tracked changes
by "Ask AI", for the user to accept or reject.

## 2. Calling it from the editor

Set `aiFunction` (the function's API name) and, optionally,
`aiFunctionVersion` in the page configuration (`docs/foundry.md`, step 2) or
as the widget's Setup variables of the same names. The editors then show
**Ask AI** on the Home tab: a panel where the user types a request, sees the
function's answer or question, and applies or discards proposed changes.
Follow-up turns carry the conversation as `history`.

The call is `POST /api/v2/ontologies/{ontology}/queries/{aiFunction}/execute`
on the stack's own origin, with the same token as every other call; nothing
else leaves the page.

If the document changes between the proposal and Apply, the ops are checked
again against the new state, and refused if they no longer fit.

## 3. Calling it from Workshop

A function run outside the editor (a Workshop button, an action, another
widget) uses these widget variables:

| Variable           | Direction | Meaning                                                                                                                                       |
| ------------------ | --------- | --------------------------------------------------------------------------------------------------------------------------------------------- |
| `aiContextRequest` | in        | a number; changing it publishes the document's state in `aiContext` and fires `aiContextReady`                                                |
| `aiContext`        | out       | the `context` input for the function                                                                                                          |
| `aiRequest`        | in        | the function's output (the JSON above); the ops are checked and shown in the panel for the user, or applied at once when `aiAutoApply` is set |
| `aiAutoApply`      | in        | boolean; apply checked ops without asking                                                                                                     |
| `aiResult`         | out       | `{"status":"applied"\|"discarded"\|"refused"\|"answered","plan":[…],"errors":[…],"summary"?,"question"?,"text"?}`; fires `aiFinished`         |

The `guide` for a Workshop-run function is the same text the editor sends;
copy it once from a call made through the panel, or keep it in the
function.

## 4. Trying it without Foundry

Define `window.__GENOFFICE_AI__ = (input) => reply` in the page (devtools
will do): with no Foundry function configured, the panel sends each turn
there. The e2e tests use it to drive all three editors.
