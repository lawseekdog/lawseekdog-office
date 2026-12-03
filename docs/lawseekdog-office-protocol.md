# Office protocol (lawseekdog layer)

This fork adds an `office:*` message family to the embed API so a host page can
let an AI assistant read and edit the open document live, the way a desktop
office suite with an assistant does. Code: `lib/lawseekdog/`.

The host keeps authority over files, identity and the agent; the engine only
edits the document in the browser. Hosts talk to the engine through
`postMessage` only and never reach into the editor frame.

## Messages

Every request carries an `id`. The engine answers each request with exactly one
`office:result` message carrying the same `id`, with a payload of either
`{ ok: true, ... }` or `{ ok: false, code, message }`.

| Request                  | Payload                                               | Answer                                                   |
| ------------------------ | ----------------------------------------------------- | -------------------------------------------------------- |
| `office:configure`       | `{ assistant?: { id, name }, review?: boolean }`      | `{ assistant, review }`                                  |
| `office:tools`           | `{ category?: 'doc' \| 'sheet' \| 'slide' }`          | `{ open, tools: [{ name, category, summary, effect }] }` |
| `office:schema`          | `{ name }`                                            | `{ schema: { name, description, params, effect } }`      |
| `office:call`            | `{ name, args, review? }`                             | `{ result, edit? }`                                      |
| `office:ai-edits`        | `{}`                                                  | `{ edits }`                                              |
| `office:ai-edits-accept` | `{ edit? }` (omit for all)                            | `{ edits }`                                              |
| `office:ai-edits-undo`   | `{ edit? }` (omit for all, newest first)              | `{ edits }`                                              |
| `office:ai-edits-show`   | `{ edit? }` (omit for the newest with open revisions) | `{ edit, shown: true }` -- `NO_SUCH_EDIT`, `NOT_TRACKED` |
| `office:selection`       | `{}`                                                  | `{ selection }`                                          |
| `office:losses`          | `{}`                                                  | `{ losses }`                                             |
| `office:highlight`       | `{ text }`                                            | `{ count }` -- `NOT_FOUND` when absent                   |
| `office:highlight-clear` | `{}`                                                  | `{}`                                                     |
| `office:theme`           | `{ theme: 'light' \| 'dark' }`                        | `{ theme }` -- the embedding page's appearance           |

Pushed events (no `id`):

| Event                     | Payload                                                                                                                      |
| ------------------------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `office:selection`        | `{ selection: { category, text, location, at } }` — after the lawyer's selection settles (300 ms)                            |
| `office:ai-edits-changed` | `{ edits }` — after every assistant write, accept or undo                                                                    |
| `office:ask-assistant`    | `{ text, instruction? }` — AI 编辑: the passage, and (when the lawyer sent one) what to do with it                           |
| `office:save-requested`   | `{}` — Cmd/Ctrl+S in the embedded editor (guard 19): the host saves where it keeps the file; the engine does not download it |

`document:saved` gains `losses` (see below).

The embedding page also passes its appearance at boot as `?theme=light|dark` on
the editor URL (applied before first paint, over this origin's stored `ran-theme`
and the OS). Either way the editor interface follows (`theme-dark` / classic
light) at once; the document page itself stays light unless the lawyer turns on
the editor's own "dark document".

### Error codes

`UNKNOWN_TOOL`, `NO_DOCUMENT`, `WRONG_DOCUMENT_TYPE`, `BAD_ARGUMENT`,
`ENGINE_NOT_READY`, `NOT_FOUND`, `INDEX_OUT_OF_RANGE`, `NO_SELECTION`,
`NOT_A_TABLE`, `NOT_A_PARAGRAPH`, `NO_SUCH_STYLE`, `NO_SUCH_SHEET`,
`BAD_RANGE`, `NO_SUCH_SLIDE`, `NO_SUCH_SHAPE`, `CHART_FAILED`,
`PIVOT_FAILED`, `RULE_FAILED`, `NO_SUCH_EDIT`, `ALREADY_ACCEPTED`,
`NOT_TRACKED`, `CHANGED_SINCE`, `BUILDER_FAILED` (engine exception, message
kept), `ENGINE_ERROR`.

`office:highlight` marks a passage for the lawyer to see (a passage a citation
card quotes) with the editor's own search highlight: every occurrence is
highlighted and the view goes to the first, placed in the upper third (in a
Word document). Unlike a selection it is part of how the pages are drawn, so it
survives relayouts and clicks, and it works in a readonly document; it stays
until `office:highlight-clear` or the next highlight.

Two traps the request handles itself, so a host may send it as soon as the
document is reported open:

- It waits for the editor to finish opening (`onDocumentReady`): the readonly
  lock and fitting the page to the pane happen there and put the view back to
  the top; a highlight made before them is scrolled away.
- Where to go is read from the search's own result, not from the selection the
  search makes -- a selection made as the document turns readonly is at times
  put back to the document's start. A match on a page not laid out yet is
  waited for (up to 5 s).

The editor's search alone does not scroll to a match on the page in view or
just below the view's lower edge; the request does. A tool that reads text
(for example `doc_read_markdown`) selects ranges as it reads and then restores
the selection, so a host that reads the text should do so before highlighting
rather than alongside it.

## Tools

`office:tools` is the catalogue; `office:schema` gives one tool's parameters
(JSON Schema). Read before you call: an agent should list, then fetch the schema
of the one tool it needs. Categories:

- `doc_*` (Word): info, outline, read by element index, Markdown, find, goto,
  selection, comments, tables, replace text, insert paragraphs / table / image /
  page break / table of contents, set paragraph, delete elements, cell writes,
  text style, comments, header and footer with page numbers, replace selection,
  track changes.
- `sheet_*` (spreadsheet): info, read range (values / formulas), find, write
  values and formulas, clear, format, sizes, merge, sort, filter, conditional
  formatting, chart, pivot table, sheets, freeze panes.
- `slide_*` (presentation): info with titles, read a slide's shapes, add slide
  with layout, set text, text box / shape, table, chart, image, delete shape,
  delete / duplicate / move slide, background, speaker notes, and a layout
  check (`slide_check_layout`: shapes off the slide, text taller than its box,
  text shapes covering each other, read from the laid-out slides rather than a
  picture of them). An assistant runs it after editing slides and fixes what it
  reports.

Word elements are addressed by body index (`doc_get_outline`, `doc_read`), text
by search string plus occurrence. Spreadsheet ranges use A1 notation. Slides are
numbered from 1.

### Rewrites are word-level revisions

`doc_replace_text` and the `text` of `doc_set_paragraph` do not delete the whole
old text and insert the whole new text. They diff the old against the new text
(Myers over `Intl.Segmenter` word segments, locale `zh`, so Chinese and Latin
both split into words; changes separated by a single character are merged) and
apply only the differing stretches: a deletion of the old words and, right after
it, an insertion of the new ones, all inside one eval, so the call is still one
history point and one assistant edit. Unchanged text is not touched and keeps its
runs and formatting; an inserted stretch takes the formatting of the character
before it (the one after it at the very start). The old text is the text the
reader sees (existing tracked deletions are not compared again). Parameters and
results are unchanged (`doc_replace_text` returns `{ replaced, indices }`).

- `Intl.Segmenter` exists in every browser the engine supports (Chromium 87+,
  Safari 14.1+, Firefox 125+) and in the editor frame, so it is used
  unconditionally; if it were absent the edit fails with `UNSUPPORTED` rather
  than falling back to characters.
- Word-level revisions are the rule for plain text paragraphs. A hit is instead
  replaced as one range, exactly as before word-level diffs (a tracked whole-range
  `SetText`, or `Delete` plus `AddText`; for `doc_set_paragraph` the whole text
  range), when any of these holds: the match spans several paragraphs; the
  paragraph holds content the offset mapping does not represent (a run whose text
  and content differ in length, or runs that do not add up to the paragraph's
  text); the characters the mapping assigns to the hit differ from the hit's own
  text (`hit.GetText()`) or the editor's range at the mapped offsets reads
  something else; or a deleted stretch would span a drawing or field. This is a
  defined rule, not an error: the call succeeds and the whole range shows as one
  deletion plus one insertion. The checks run before anything is edited.
- Segmentation follows the dictionary, so a changed number can pull a neighbour
  along: `十二个月` to `二十四个月` is `<del>十二个</del><ins>二十四个</ins>月`.

### Reads show tracked changes

`doc_read` and `doc_read_markdown` (paragraphs and table cells) mark revisions
in the text, built per run from the run's review type (`ParaRun.GetReviewType()`:
0 none, 1 tracked deletion, 2 tracked insertion): deleted text as `<del>…</del>`,
inserted text as `<ins>…</ins>`, authors omitted; text outside the tags is the
document as it stands. Without revisions the text is unchanged. The text is built
from the runs alone (also those inside hyperlinks, content controls and fields);
elements without text (drawings, bookmarks, field characters) add nothing, and a
read never fails on what a paragraph holds. `doc_find`,
`doc_replace_text`'s `find` and `doc_get_selection` still work on the plain
text, with no tags: the engine's search matches the document text with deleted
and inserted text run together (so `十二个月` still finds `<del>十二个月</del>`'s
text), and a `doc_find` context shows the same plain text. Do not put `<del>` or
`<ins>` in a search string.

## The assistant's edits

Every `write` tool runs as the assistant configured with `office:configure`:

- **Word**: track changes is turned on for the call and the revision author is
  the assistant, so its changes are revisions owned by `assistant.id`. The
  revisions of one call form an edit that can be accepted or undone as a batch;
  the lawyer's own revisions are never touched.
- **Spreadsheets / presentations** have no track changes in the engine. An edit
  is undone through the editor history, only while nothing was changed after it
  (`CHANGED_SINCE` otherwise).

A Word edit in `edits` also lists its open revisions in document order as `diff: [{ kind, text }]` (`inserted`, `deleted`,
`paragraph_inserted`, `paragraph_deleted`, `formatting`; the revision's own text, at most 400 characters), so an assistant
checks what it changed against the original without reading the paragraphs again (the way an editing agent reviews its diff).

Edit status: `pending` (revisions open), `accepted`, `undone`, `reviewed` (the
lawyer closed its revisions in the editor), `applied` (no tracked revisions,
e.g. formatting or sheet edits).

`office:ai-edits-show` (Word only) brings the lawyer to the assistant's change
the editor's own way: it makes the edit's first open revision (document order)
the current review change and the selection, so the editor scrolls to it and
opens its native review balloon with Accept / Reject, as the review panel's
"next change" does. It changes no content and adds no history point. An edit
without open revisions (spreadsheet or presentation edit, untracked write,
already accepted or undone) answers `NOT_TRACKED`.

## Content missing after a save

`document:saved` carries `losses: [{ kind, before, after }]`: kinds whose count
in the saved bytes is lower than in the file that was opened — `chartex`
(Office 2016 chart types the engine cannot write back), `content_control`,
`drawing`, `macro`, `embedded_object`. The engine may have dropped them, or the
lawyer deleted them; hosts show the list and ask before storing the saved bytes
over the original. Comments and revisions are not compared (they go away in
normal reviewing).

An earlier design exported the untouched document once after open to separate
engine losses from the lawyer's deletions; under load that second export raced
the host's save and timed out, so the comparison now uses the save itself.

## Engine quirks handled here

- Builder bodies run inside the editor through `AscCommon.safePluginEval`; they
  must be self-contained (`test/unit/lawseekdog-tools.test.ts` checks).
- Replacing every paragraph of a header/footer leaves the engine's saved
  header/footer layout stale and a later table of contents throws; the tool
  empties the first paragraph instead and recalculates from the start.
- `ApiRange` offsets (`GetRange`, `GetStartPos`, `GetEndPos`) count every content
  element of every run plus one extra position between two runs, so after a
  revision splits a paragraph into runs an offset is no longer a character index.
  Checked in the editor: bookmarks (Word's `_GoBack`), hyperlink and content
  control wrappers take no position (their runs do), empty runs around a bookmark
  count as runs, a drawing or field character is a run with content but no text
  (it takes its positions and no characters), and `GetStartPos` of a range counts
  from the start of the whole document, not of its paragraph. The word-level
  rewrite maps characters to offsets per run (`paragraphModel` in
  `tools/doc.ts`) and takes a hit's place from its `StartPos`/`EndPos` (run and
  position in it).
- A table of contents is inserted untracked (it is a field).
- `FreezePanes.FreezeAt` with a string argument hits a vendor bug; ranges are
  passed as objects.
- A selection range has no `SetText`; replacing the selection uses the editor's
  own input, which is tracked like typing.
