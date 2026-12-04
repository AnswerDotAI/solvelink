r"""Script Microsoft Word via AppleScript (`solvelink.mac.word`, `aword`): docs, text, styles, revisions, comments, cross-references, tables, lists, and legal drafting.

notation: /why. Shorthand: `p = paragraph i of doc`, `r = text object of p`, `lf = list format of r`; `<a|b>` = enum suffix options; separate AppleScript statements with newlines.

### Run and vocab

- run: `word(scr)` or `await aword(scr)` wraps `tell application "Microsoft Word" ... end tell` and returns stdout; join lists with `AppleScript's text item delimiters`
- discover: `sd('word')` (suites), `sd('word', 'Table Suite')`, `sd('word', 'document', 'revis|style')` (regex-filtered class), `sdfind('word', pat, kind='command')` (`command`, `class`, `property`, `parameter`, `enumerator`)
- names: spaces and `Word`-prefixed classes (`Word comment`, `Word style`, `Word list`); query `sdfind('word', ...)` instead of guessing VBA names

### Gotchas

- trailing `\r`: `r` includes `\r`; setting `content` without `& return` merges `p` into `paragraph (i + 1)`
- `words`: lives on `r`, not `p` (`count of words of p` is `0`); each `word` includes trailing space (`"clause "`), and punctuation (`.`) plus `\r` count as words
- collections: `count of revisions of doc` throws `-1708`; materialize first via `get every revision of doc` (same for `Word comment`, `field`, `footnote`, `endnote`)
- `open` / `save as`: `open` returns nothing (`set d to open ...` leaves `d` undefined); `save as` invalidates old `doc` refs — rebind `set doc to active document` or `document "name.docx"`
- `length of s`: returns `missing value` inside Word `tell`; use `count of characters of s`
- RGB colors: 16-bit `{0..65535, ...}`, not `0..255`
- table cells: `content of text object of cell` ends with `\r\x07`; strip last 2 chars when reading

### Documents

- new / open: `set doc to make new document`; `open file name "/abs/path.docx"` (`read only true` optional) then `set doc to active document`
- save / PDF / close: `save doc`; `save as doc file name "/abs/out.docx" file format format document default`; PDF: `file format format PDF` /sandbox may prompt outside granted dirs; `close doc saving no` (or `saving yes`)

### Text, paragraphs, words, and ranges

- body / append para: `set content of text object of doc to "P1" & return & "P2"`; `insert text (return & "New") at end of text object of doc`
- insert para before `p`: `set ins to collapse range r direction collapse start`, `insert paragraph at ins`, `set content of text object of paragraph i of doc to "Text" & return`
- replace / delete para: `set content of r to "New" & return` (use `execute find` inside `r` when bookmarks or xrefs anchor there); `delete r`
- words: `insert text "extra " at beginning of word k of r`; `set content of word k of r to "new "` /keep trailing space; `delete word k of r`
- char range: `create range doc start s end e` (0-based from `start of content` / `end of content`; `end - 1` stops before `\r`); `collapse range r direction collapse <start|end>`

### Formatting

- font (`font object of r`): `bold`, `italic`, `underline` (`underline <single|double|none>`), `strike through`, `all caps`, `small caps`, `superscript`, `subscript`, `name` (`"Georgia"`), `font size` (pt), `color` (`{r16, g16, b16}`), `color index` (`WdColorIndex`)
- highlight (`[TBC]`): `set highlight color index of r to yellow` (`no highlight` clears)
- paragraph (`p` or `paragraph format of r`): `alignment` (`align paragraph <left|center|right|justify>`), `space before`, `space after`, `line spacing` (pt), `paragraph left indent`, `right indent`, `first line indent` (negative = hanging), `keep with next`, `keep together`, `page break before`, `widow control`

### Styles

- list: `name local of every Word style of doc whose in use is true` (`and style type is style type paragraph` for para styles; omit `whose in use is true` for all)
- read / apply: `name local of (style of p)`; `set style of p to style heading1` (`WdBuiltinStyle`), `"Heading 2"`, or `Word style "Quote" of doc`
- custom: `set s to make new Word style at doc with properties {name local:"Legal Clause", style type:style type paragraph}`, then edit `font object of s` and `paragraph format of s`

### Track changes (review mode) and redlines

- enable / show: `set track revisions of doc to true`, `set show revisions of doc to true` (author: `user name` and `user initials` of `application`)
- inspect: `set revs to get every revision of doc` (`revision type`: `revision <insert|delete|property|...>`, `author`, `date value`, `content of text object`)
- accept / reject: `accept (item i of revs)` or `reject (item i of revs)` (re-fetch or iterate backwards); bulk: `accept all revisions doc`, `reject all revisions doc`
- compare: `compare doc path "/abs/other.docx" author name "Reviewer"` (opens redline in new doc)

### Comments and replies

- create: `make new Word comment at r with properties {comment text:"..."}` /omitting `comment text` crashes Word; `at doc with properties {text object:r}` silently anchors to char 1
- read / edit / delete: `set cs to get every Word comment of doc` (`comment index`, `author`, `initials`, `date value`, `content of comment text`, `content of scope`); `set content of comment text of c to "..."`; `delete c` or `delete all comments doc`
- replies / resolve: `Word comment` has no `replies`, `parent`, or `resolved` API. Workarounds: append in-place (`insert text (return & "[Reply - Name]: ...") at end of comment text of c`) or add a sibling comment (`make new Word comment at (scope of c) with properties {comment text:"Re: ..."}`); true OOXML threads/resolve need `word/commentsExtended.xml` or VBA (`Comment.Replies.Add`)

### Cross-references, bookmarks, fields, and TOC

- targets: `get cross reference items doc reference type reference type <heading|numbered item|bookmark|footnote|endnote>`
- bookmark: `make new bookmark at doc with properties {name:"cl_indemnity", text object:r}` (letters/digits/underscores, starts with letter)
- insert xref: `insert cross reference at ins reference type reference type heading reference kind reference content text reference item "2" insert as hyperlink true` (`reference item`: 1-based index string for headings/numbered items/notes, or bookmark name for `reference type bookmark`; clause numbers use `reference type numbered item` with `reference number <full|relative|no> context` or `reference page number`)
- refresh / preserve: `repeat with f in (get every field of doc)` then `update field f`; overwriting `content of r` destroys bookmarks and `_Ref` anchors (`Error! Reference source not found.`) — edit referenced headings/clauses via `execute find`
- TOC: `make new table of contents at doc with properties {text object:r, use heading styles:true, upper heading level:1, lower heading level:3}` (`update`, `update page numbers`)

### Tables

- create / cells: `set tbl to make new table at doc with properties {text object:r, number of rows:3, number of columns:3}`; `set c to get cell from table tbl row i column j`; `set content of text object of c to "val"`
- modify: `make new row at end of tbl`, `make new column at end of tbl`, `delete row i of tbl`, `delete column j of tbl`, `merge cell c1 with c2`, `split cell c1 number of rows 1 number of columns 2`
- layout: `set heading format of row 1 of tbl to true` (repeat header across pages), `set allow break across pages of row i of tbl to false`, `set background pattern color of shading of row 1 of tbl to {58000, 58000, 58000}`, `set line style of (get border tbl which border border <top|bottom|left|right|horizontal|vertical>) to line style single`

### Lists

- quick / levels: `apply <bullet|number|outline number> default lf` (toggles off if applied; `remove numbers` strips); `list indent lf`, `list outdent lf`, `set list level number of lf to 2`; rendered label: `list string of lf` (`"1.1"`)
- legal outline (`1.`, `1.1`, `(a)`): fetch from `set og to get list gallery outline number gallery` /`make new list template at doc` lacks levels (gallery 2=`%1.`/`%1.%2.`, 4=`Article %1.`/`Section %1.%2`, 5=`%1`/`%1.%2`, 6=`%1.`/`%2.`), set `list level 1..9` (`number format`, `number style` in `WdListNumberStyle`, `reset on higher`, `linked style`), apply via `apply list format template lf list template lt continue previous list false apply to list apply to whole list` /persists in session; `reset list gallery og index k` restores

### Find/replace, notes, sections, and headers/footers

- find / replace: `execute find (find object of r) find text "old" replace with "new" replace replace all match case true match whole word true` (doc, sub-range, and tables; `match wildcards true`; format via `font object`/`style` on `find object` or `replacement` + `find format true`)
- footnotes / endnotes: `set fn to make new footnote at doc with properties {text object:ins}` then `set content of text object of fn to "..."` (same for `endnote`)
- breaks / headers / footers: `insert break at ins break type <page break|section break next page|section break continuous>`; `set hdr to get header (section i of doc) index header footer <primary|first page|even pages>` (`get footer` for footers; `set different first page header footer of page setup of s to true`; unlink schedules: `set link to previous of hdr to false`); `Page X of Y`: `create new field text range (collapse range (text object of ftr) direction collapse end) field type field page preserve formatting true` and `field num pages`
"""
