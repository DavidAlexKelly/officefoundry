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

| Input      | What it holds                                                                                                                                                                                                                         |
| ---------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `app`      | `word`, `excel` or `powerpoint`                                                                                                                                                                                                       |
| `request`  | the user's request, in their words                                                                                                                                                                                                    |
| `context`  | the open document's state: Word's block list (every block with its index), its shapes and text boxes, the colours it uses and the selection; Excel's sheets with ids, a sample of each and the selection; PowerPoint's slides as JSON |
| `guide`    | the editor's op reference: every op it accepts, with its fields, and the addressing rules                                                                                                                                             |
| `history`  | earlier turns of the conversation, a JSON array of `{role, text}` (`[]` for none)                                                                                                                                                     |
| `feedback` | empty, or why the previous reply could not be used (for refused ops, it quotes them)                                                                                                                                                  |

Its output: a string holding one JSON object (a struct with the same fields
works too, `ops` then being a JSON string), one of

```json
{ "type": "edit", "summary": "Made the headings blue", "ops": [ … ] }
{ "type": "clarify", "question": "The table on page 2 or page 4?" }
{ "type": "answer", "text": "The deck has 12 slides; 3 have no title." }
```

A markdown fence around the JSON is tolerated, and so is a bare array (read
as `edit` ops).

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
- {"type":"answer","text":"..."} when the user asks about the document rather than for a change.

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
  carry the yellow AI mark until the user clears it. Shapes, text boxes and
  colours have ops of their own (`apps/docs/src/renderer/doc-ops/object-ops.ts`,
  below).
- **Excel**: the workbook DSL of `packages/xlsx-gateway/src/domain/workbook-dsl.ts`
  (56 ops: `set_range`, `set_formula`, `format_range`, `sort_range`,
  `add_chart`, `add_pivot`, …), every op naming its sheet by id. The guide is
  written from the DSL's schema, so it cannot fall behind it. Structural ops
  (rows, columns, sheets) and cell edits go in separate replies.
- **PowerPoint**: the ops of `@genoffice/pptx-ops` (text, element, insert,
  table, slide and deck groups), addressed by the durable slide (`s_<n>`) and
  element (`e_…`) ids of the context, plus `insertSlidesFromHtml {after, html}`
  which turns a page of `<section data-slide>` (see [ai-html.md](ai-html.md))
  into native, editable slides — the efficient way to make new designed slides.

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
