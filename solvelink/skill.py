"""Drive Chrome (`JsCDP`), duplex `/api/wsx` relay channels (`Channel`), and macOS AppleScript + `.sdef` dictionaries (`osa`, `word`, `xl`, `ppt`, `sd`, `sdfind`) from a Solveit kernel.

### Setup & sandbox

- `from solvelink import *` exports `JsCDP`, `Channel`, `link_yolo`, `fastcdp` helpers, and `solvelink.mac`
- safepyrun: importing grants no sandbox permissions; call `link_yolo()` when host permits browser and macOS control

### Browser (`JsCDP`) & channels (`Channel`)

- `JsCDP`: `ExtCDP` over `/api/wsx?chan=cdp` to `solveit-chrome`; MUST read `doc(fastcdp.skill)` for accessibility-tree, wait, and capture rules
- `Channel`: duplex JSON relay on `{JUPYGATE_URL}/api/wsx?chan={chan}` (`send`, `request`, `events`; `token=` for bearer-gated gateways)

### macOS AppleScript (`solvelink.mac`)

- requires `solvebridge` on `/api/wsx?chan=mac`; sync `osa`/`word`/`xl`/`ppt` (async `a*`) wait for `ping`/`hello`, return stdout, raise `TimeoutError` if disconnected and `RuntimeError` if denied or nonzero exit
- Microsoft Word: MUST read `doc(solvelink.wordskill)` before scripting Word; prefer sync `word_read`/`word_add`/`word_fmt`/`word_replace`/`word_comment` for single edits, and composable builders `as_str`/`word_scope`/`word_font`/`word_span` to batch multiple edits into one `word(...)` call

### AppleScript vocabularies (`sd`, `sdfind`, `sdef`)

- bundled `.sdef.gz` dicts (`sdefs()` or `sd()`) answer offline without `solvebridge` (18 apps including Word, Excel, PowerPoint, Finder, System Events, StandardAdditions, Safari, Notes, Mail); aliases: `word`, `xl`, `ppt`, `se`, `osax`, `chrome`
- navigate: `sd(app)` lists suites; `sd(app, suite[, pat])` lists terms; `sd(app, name[, pat])` shows a command, class, record-type, or enum (`_` and spaces interchangeable); pass regex `pat` on large classes like Word `document`
- search: `sdfind(app, pat, kind=None)` searches names and descriptions (`doc(sdfind)` for `kind` values)
- unbundled Mac apps: `sd`/`sdfind` fetch once via `solvebridge` (`cmd: "sdef"`, no approval prompt) and cache per session; `live=True` or `sdef(app)`/`asdef(app)` forces a live fetch
- external `.sdef`: pass a `.sdef`/`.sdef.gz` `Path` or raw XML `str`/`bytes` directly as `app`
"""

from .core import JsCDP, Channel, link_yolo
from .mac import osa, aosa, word, xl, ppt, sdefs, sd, sdfind, sdef, asdef, as_str, word_scope, word_font, word_span, word_read, word_add, word_fmt, word_replace, word_comment

__all__ = ['JsCDP', 'Channel', 'link_yolo', 'osa', 'aosa', 'word', 'xl', 'ppt', 'sdefs', 'sd', 'sdfind', 'sdef', 'asdef', 'as_str', 'word_scope', 'word_font', 'word_span', 'word_read', 'word_add', 'word_fmt', 'word_replace', 'word_comment']
