"""Run macOS AppleScript through `solvebridge` and search AppleScript `.sdef` vocabularies.

`osa`/`word`/`xl`/`ppt` (and async `a*` forms) connect to `/api/wsx?chan=mac`, wait up to `wait_connect` seconds for `solvebridge` to answer a `ping` probe or emit `hello`, and return standard output. Calls raise `TimeoutError` if `solvebridge` is not connected and `RuntimeError` if a request is denied or exits nonzero.

`sdefs`, `sd`, and `sdfind` search bundled macOS `.sdef.gz` dictionaries offline via `macscript.asvocab` and fall back to session-cached `sdef()` lookups over `solvebridge` for unbundled Mac apps.

`word_read`, `word_add`, `word_fmt`, `word_replace`, and `word_comment` handle common Word edits safely, built on the composable AppleScript builders `as_str`, `word_scope`, `word_font`, and `word_span`.

```python
sd('word', 'document', 'margin')
sdfind('word', 'bookmark')
osa('tell application "Finder" to get name of front window')
word("activate\nmake new document")
```
"""
# - order: 2
# - title: macOS AppleScript and vocabularies

__all__ = ['aosa', 'osa', 'aword', 'word', 'axl', 'xl', 'appt', 'ppt', 'asdef', 'sdef', 'sdefs', 'sd', 'sdfind', 'as_str', 'word_scope', 'word_font', 'word_span', 'word_read', 'word_add', 'word_fmt', 'word_replace', 'word_comment']

import asyncio,concurrent.futures,re
from contextlib import suppress
from pathlib import Path
from textwrap import indent
from fastcore.meta import delegates
from macscript.asvocab import app_name, sd as _sd, sdfind as _sdfind, sdef_path, sdefs
from solvelink.core import Channel


async def _wait_hello(ch):
    while True:
        if (await ch.events.get()).get('event') == 'hello': return


async def _wait_bridge(ch, wait_connect=25, ping_interval=1.5):
    "Wait until a solvebridge peer answers `ping` or announces `hello` on `ch`"
    loop = asyncio.get_running_loop()
    deadline = loop.time() + wait_connect
    hello = asyncio.create_task(_wait_hello(ch))
    try:
        while (rem := deadline - loop.time()) > 0:
            ping = asyncio.create_task(ch.request(timeout=min(ping_interval, rem), cmd='ping'))
            done, _ = await asyncio.wait((hello, ping), return_when=asyncio.FIRST_COMPLETED)
            if hello in done:
                ping.cancel()
                with suppress(asyncio.CancelledError, TimeoutError): await ping
                return
            try:
                if (await ping).get('ok'): return
                await asyncio.sleep(min(ping_interval, max(0, deadline - loop.time())))
            except TimeoutError: pass
        raise TimeoutError(f"solvebridge is not connected on {ch.url}")
    finally:
        if not hello.done():
            hello.cancel()
            with suppress(asyncio.CancelledError): await hello


def _run_sync(coro):
    try: asyncio.get_running_loop()
    except RuntimeError: return asyncio.run(coro)
    with concurrent.futures.ThreadPoolExecutor(max_workers=1) as ex: return ex.submit(asyncio.run, coro).result()


def _tell(app, scr): return f'tell application "{app}"\n{scr}\nend tell'


async def _mac_cmd(cmd, *, chan='mac', url=None, token=None, timeout=60, wait_connect=25, ping_interval=1.5, **payload):
    ch = await Channel.connect(chan, url=url, token=token)
    try:
        await _wait_bridge(ch, wait_connect=wait_connect, ping_interval=ping_interval)
        res = await ch.request(timeout=timeout, cmd=cmd, **payload)
    finally: await ch.close()
    if (err := res.get('error')): raise RuntimeError(f"{cmd}: {err}")
    if (rc := res.get('returncode', 0)):
        msg = (res.get('stderr') or res.get('stdout') or '').strip()
        raise RuntimeError(f"{cmd} exited with status {rc}" + (f": {msg}" if msg else ''))
    return res.get('stdout', '')


async def aosa(
    script:str, # AppleScript source to run on the connected Mac
    chan:str='mac', # Relay channel name `solvebridge` connects to
    url:str=None, # Full relay URL (defaults to `/api/wsx` on `JUPYGATE_URL`)
    token:str=None, # Optional bearer token for token-gated gateways
    timeout:float=60, # Seconds to wait for approval and execution
    wait_connect:float=25, # Seconds to wait for `solvebridge` to answer `ping` or `hello`
    ping_interval:float=1.5, # Seconds between `ping` probes while waiting for `solvebridge`
) -> str: # Standard output from `osascript`
    "Run AppleScript `script` on the user's Mac through `solvebridge` and return stdout."
    return await _mac_cmd('osascript', script=script, chan=chan, url=url, token=token, timeout=timeout, wait_connect=wait_connect, ping_interval=ping_interval)


@delegates(aosa)
def osa(
    script:str, # AppleScript source to run on the connected Mac
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `script` synchronously on the user's Mac through `solvebridge` and return stdout."
    return _run_sync(aosa(script, **kwargs))


"""## Microsoft Office helpers

Wrap `scr` in a `tell application "Microsoft ..."` block before delegating to `aosa` or `osa`.
"""


@delegates(aosa)
async def aword(
    scr:str, # AppleScript body run inside `tell application "Microsoft Word"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` in Microsoft Word through `solvebridge`."
    return await aosa(_tell("Microsoft Word", scr), **kwargs)


@delegates(osa)
def word(
    scr:str, # AppleScript body run inside `tell application "Microsoft Word"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` synchronously in Microsoft Word through `solvebridge`."
    return osa(_tell("Microsoft Word", scr), **kwargs)


@delegates(aosa)
async def axl(
    scr:str, # AppleScript body run inside `tell application "Microsoft Excel"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` in Microsoft Excel through `solvebridge`."
    return await aosa(_tell("Microsoft Excel", scr), **kwargs)


@delegates(osa)
def xl(
    scr:str, # AppleScript body run inside `tell application "Microsoft Excel"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` synchronously in Microsoft Excel through `solvebridge`."
    return osa(_tell("Microsoft Excel", scr), **kwargs)


@delegates(aosa)
async def appt(
    scr:str, # AppleScript body run inside `tell application "Microsoft PowerPoint"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` in Microsoft PowerPoint through `solvebridge`."
    return await aosa(_tell("Microsoft PowerPoint", scr), **kwargs)


@delegates(osa)
def ppt(
    scr:str, # AppleScript body run inside `tell application "Microsoft PowerPoint"`
    **kwargs
) -> str: # Standard output from `osascript`
    "Run AppleScript `scr` synchronously in Microsoft PowerPoint through `solvebridge`."
    return osa(_tell("Microsoft PowerPoint", scr), **kwargs)


"""## AppleScript dictionaries (`.sdef`)

Search bundled dictionaries offline via `macscript.asvocab`, or fetch XInclude-expanded `.sdef` XML for any app installed on the connected Mac through `solvebridge` (cached per session).
"""

_LIVE_SDEFS = {}


@delegates(aosa)
async def asdef(app:str, **kwargs) -> str: # XInclude-expanded `.sdef` XML
    "Fetch XInclude-expanded `.sdef` XML for `app` (name, alias like `word`/`xl`/`ppt`/`se`/`osax`/`chrome`, or `.app`/`.osax` path) through `solvebridge` without prompting."
    return await _mac_cmd('sdef', app=app_name(app), **kwargs)


@delegates(asdef)
def sdef(app:str, **kwargs) -> str: # XInclude-expanded `.sdef` XML
    "Fetch XInclude-expanded `.sdef` XML for `app` (name, alias, or `.app`/`.osax` path) synchronously through `solvebridge`."
    return _run_sync(asdef(app, **kwargs))


def _sdef_src(app, live=False, **kwargs):
    if not live:
        if isinstance(app, (Path, bytes)) or (isinstance(app, str) and app.lstrip().startswith('<')): return app
        with suppress(KeyError): return sdef_path(app)
    k = (app_name(app).lower(), kwargs.get('chan', 'mac'), kwargs.get('url'))
    if live or k not in _LIVE_SDEFS: _LIVE_SDEFS[k] = sdef(app, **kwargs)
    return _LIVE_SDEFS[k]


@delegates(sdef)
def sd(
    app:str | Path | bytes | None=None, # Bundled app name/alias, `.sdef`/`.sdef.gz` path, raw XML, Mac app name, or `None` to list bundled apps
    name:str | None=None, # Command, class, record-type, enumeration, or suite name (`_` and spaces interchangeable), or `None` to list suites
    pat:str | None=None, # Optional case-insensitive regex filtering member lines or suite items
    live:bool=False, # Fetch fresh `.sdef` XML from the connected Mac through `solvebridge` instead of using bundled or cached dictionaries?
    **kwargs
) -> str: # Formatted `.sdef` documentation
    "Inspect an AppleScript `.sdef` dictionary: bundled apps answer offline; other apps fetch once and cache via `solvebridge`."
    return _sd() if app is None else _sd(_sdef_src(app, live=live, **kwargs), name, pat)


@delegates(sdef)
def sdfind(
    app:str | Path | bytes, # Bundled app name/alias, `.sdef`/`.sdef.gz` path, raw XML, or Mac app name
    pat:str='', # Case-insensitive regex matched against names and descriptions
    kind:str | None=None, # Optional kind filter (`'command'`, `'class'`, `'record-type'`, `'enumeration'`, `'property'`, `'parameter'`, `'enumerator'`, `'element'`)
    maxlen:int=80, # Truncate descriptions past this many characters
    live:bool=False, # Fetch fresh `.sdef` XML from the connected Mac through `solvebridge` instead of using bundled or cached dictionaries?
    **kwargs
) -> list[tuple[str, str, str]]: # Aligned `(kind, name, description)` matches
    "Search `app`'s `.sdef` names and descriptions by regex (offline for bundled apps, session-cached `solvebridge` fallback for others)."
    return _sdfind(_sdef_src(app, live=live, **kwargs), pat, kind=kind, maxlen=maxlen)


"""## Word AppleScript builders and helpers

Composable AppleScript builders (`as_str`, `word_scope`, `word_font`, `word_span`) and high-level Word helpers (`word_read`, `word_add`, `word_fmt`, `word_replace`, `word_comment`).
"""

_FONT_KEYS = ('bold', 'italic', 'underline', 'highlight', 'color', 'font', 'size')
_FIND_KEYS = ('doc', 'para', 'case', 'whole_word')
_SPAN_KEYS = (*_FIND_KEYS, 'all')


def _as_bool(v:bool) -> str: return 'true' if v else 'false'


def _as_enum(v:str, pfx:str='') -> str:
    s = ' '.join(v.strip().lower().split())
    if not s or not re.fullmatch(r'[a-z0-9 ]+', s): raise ValueError(f'invalid AppleScript enum: {v!r}')
    return s if not pfx or s.startswith(pfx) else f'{pfx}{s}'


def _rgb8(c) -> tuple[int, int, int]:
    if isinstance(c, str):
        h = c.strip().lstrip('#')
        if len(h) == 3: h = ''.join(x * 2 for x in h)
        if len(h) != 6 or not re.fullmatch(r'[0-9a-fA-F]{6}', h): raise ValueError(f'invalid hex color: {c!r}')
        return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))
    if isinstance(c, (tuple, list)) and len(c) == 3 and all(isinstance(x, int) and 0 <= x <= 255 for x in c): return tuple(c)
    raise ValueError(f'invalid color: {c!r}')


def _pidx(n:int, cnt:str='(count of paragraphs of d)') -> str:
    if n == 0: raise ValueError('paragraph index is 1-based (or negative from end)')
    return str(n) if n > 0 else f'({cnt} + 1 + ({n}))'


def _doc_expr(doc:str | None) -> str: return 'active document' if doc is None else f'document {as_str(doc)}'


def _pop(kw:dict, keys) -> dict: return {k: kw.pop(k) for k in keys if k in kw}


def as_str(
    s:str, # Python string to encode as an AppleScript expression
) -> str: # AppleScript string literal (newlines joined with `& return &`)
    "Encode `s` as an AppleScript string expression with quotes, backslashes, and newlines escaped."
    return ' & return & '.join('"' + p.replace('\\', '\\\\').replace('"', '\\"') + '"' for p in s.replace('\r\n', '\n').replace('\r', '\n').split('\n'))


def word_scope(
    doc:str | None=None, # Document name, or `None` for `active document`
    para:int | None=None, # 1-based paragraph index (negative from end), or `None` for whole document
) -> str: # AppleScript lines binding `d` (document) and `r` (text range)
    "Return AppleScript binding `d` to the target document and `r` to the target text range."
    r = 'text object of d' if para is None else f'text object of (paragraph {_pidx(para)} of d)'
    return rf'''set d to {_doc_expr(doc)}
set r to {r}'''


def word_font(
    target:str='m', # AppleScript variable holding the target `text range`
    *,
    bold:bool | None=None, # Set bold?
    italic:bool | None=None, # Set italic?
    underline:bool | str | None=None, # `True` (`single`), `False` (`none`), or `WdUnderline` name (e.g. `'double'`)
    highlight:bool | str | None=None, # `True` (`yellow`), `False`/`'none'` (clear), or `WdColorIndex` name
    color:str | tuple[int, int, int] | None=None, # `'#rrggbb'`, 8-bit `(r, g, b)` tuple, or `WdColorIndex` name
    font:str | None=None, # Font family name (e.g. `'Georgia'`)
    size:int | float | None=None, # Font size in points
) -> str: # AppleScript statements applying the requested formatting to `target`
    "Return AppleScript statements applying font and highlight properties to `target`."
    fs = []
    if bold is not None: fs.append(f'set bold of _f to {_as_bool(bold)}')
    if italic is not None: fs.append(f'set italic of _f to {_as_bool(italic)}')
    if underline is not None:
        u = 'underline single' if underline is True else 'underline none' if underline is False else _as_enum(underline, 'underline ')
        fs.append(f'set underline of _f to {u}')
    if font is not None: fs.append(f'set name of _f to {as_str(font)}')
    if size is not None: fs.append(f'set font size of _f to {size}')
    if color is not None:
        if isinstance(color, str) and not color.strip().startswith('#'): fs.append(f'set color index of _f to {_as_enum(color)}')
        else: fs.append(f'set color of _f to {{{", ".join(str(x * 257) for x in _rgb8(color))}}}')
    stmts = [f'set _f to font object of {target}', *fs] if fs else []
    if highlight is not None:
        h = 'yellow' if highlight is True else 'no highlight' if highlight in (False, 'none', 'no highlight') else _as_enum(highlight)
        stmts.append(f'set highlight color index of {target} to {h}')
    if not stmts: raise ValueError('specify at least one formatting option')
    return '\n'.join(stmts)


@delegates(word_scope)
def word_span(
    anchor:str, # Substring or phrase to locate within the scoped range
    body:str, # AppleScript statements executed per match with `m` bound to the matched `text range` (plus `d` and `r`)
    *,
    all:bool=False, # Apply to every match in scope (`True`) or only the first (`False`)?
    case:bool=False, # Match case?
    whole_word:bool=False, # Match whole words only?
    **kwargs
) -> str: # Composable AppleScript block ending with bare `_n` (match count)
    "Return a Track-Changes-safe, bounds-guarded AppleScript block running `body` on matches of `anchor`."
    if not anchor: raise ValueError('anchor text must not be empty')
    return rf'''{word_scope(**kwargs)}
select r
set _lo to start of content of r
set _lim to end of content of r
set _n to 0
repeat
    set _fo to find object of selection
    clear formatting _fo
    if not (execute find _fo find text {as_str(anchor)} match case {_as_bool(case)} match whole word {_as_bool(whole_word)} wrap find find stop) then exit repeat
    set _s to selection start of selection
    set _e to selection end of selection
    if _s < _lo or _e > _lim then exit repeat
    set m to text object of selection
{indent(body.strip(), '    ')}
    set _n to _n + 1
    if not {_as_bool(all)} or _e >= _lim then exit repeat
    select (create range d start _e end _lim)
end repeat
_n'''


def _run_span(scr:str, label:str, **kwargs) -> int:
    n = int(word(scr, **kwargs).strip() or 0)
    if not n: raise LookupError(f'text not found in Word: {label!r}')
    return n


@delegates(word)
@delegates(word_scope, keep=True, but=['para'])
def word_read(
    paras:int | tuple[int, int] | slice | None=None, # Paragraph index, inclusive `(start, end)` pair, `slice`, or `None` for all paragraphs
    **kwargs
) -> str: # Header (`doc (N paras, track=..., revs=..., comments=...)`) followed by numbered `[style]: text` lines
    "Return a compact numbered paragraph snapshot of the target Word document."
    doc = kwargs.pop('doc', None)
    if paras is None: lo, hi = '1', '_cnt'
    elif isinstance(paras, int): lo = hi = _pidx(paras, '_cnt')
    elif isinstance(paras, (slice, tuple, list)) and (isinstance(paras, slice) or len(paras) == 2):
        a, b = (paras.start, paras.stop) if isinstance(paras, slice) else paras
        lo, hi = (_pidx(a, '_cnt') if a is not None else '1'), (_pidx(b, '_cnt') if b is not None else '_cnt')
    else: raise ValueError(f'paras must be int, (start, end), slice, or None: {paras!r}')
    scr = rf'''set d to {_doc_expr(doc)}
set _cnt to count of paragraphs of d
set _out to {{(name of d) & tab & _cnt & tab & (track revisions of d as text) & tab & (count of (get every revision of d)) & tab & (count of (get every Word comment of d))}}
set _lo to {lo}
set _hi to {hi}
if _lo < 1 then set _lo to 1
if _hi > _cnt then set _hi to _cnt
repeat with _i from _lo to _hi
    set _p to paragraph _i of d
    set end of _out to (_i as text) & tab & (name local of (style of _p)) & tab & (content of text object of _p)
end repeat
set AppleScript's text item delimiters to (character id 30)
_out as text'''
    parts = word(scr, **kwargs).rstrip('\r\n').split('\x1e')
    name, cnt, trk, revs, cmts = parts[0].split('\t')
    rows = [f'{i} [{s}]: {t.rstrip(chr(13) + chr(7))}' for i, s, t in (r.split('\t', 2) for r in parts[1:])]
    return '\n'.join([f'{name} ({cnt} paras, track={trk}, revs={revs}, comments={cmts})', *rows])


@delegates(word)
@delegates(word_scope, keep=True, but=['para'])
def word_add(
    text:str, # Paragraph text to add (newlines create multiple paragraphs)
    *,
    style:str | None=None, # Optional Word style name applied to added paragraph(s) (e.g. `'Heading 1'`, `'Normal'`)
    after:int | None=None, # Insert after this 1-based paragraph (`0` inserts before paragraph 1; negative counts from end; `None` appends)
    new:bool=False, # Create a new document instead of editing an existing one?
    **kwargs
) -> str: # Summary (`doc | pN [style]`) of the inserted paragraph(s)
    "Add paragraph(s) to a new or open Word document, preserving `next paragraph style` on append."
    doc = kwargs.pop('doc', None)
    if new and (after is not None or doc is not None): raise ValueError('new=True cannot be combined with doc or after')
    t, n_lines = as_str(text), len(text.replace('\r\n', '\n').replace('\r', '\n').split('\n'))
    head = 'set d to make new document' if new else f'set d to {_doc_expr(doc)}'
    if new:
        body = rf'''set content of text object of d to {t}
set _idx to 1'''
    elif after is None:
        body = rf'''if (count of paragraphs of d) is 1 and (content of text object of paragraph 1 of d) is return then
    set content of text object of d to {t}
    set _idx to 1
else
    set _idx to (count of paragraphs of d) + 1
    insert paragraph at end of text object of d
    insert text {t} at end of text object of d
end if'''
    elif after == 0:
        body = rf'''set _idx to 1
insert paragraph at (collapse range (text object of paragraph 1 of d) direction collapse start)
insert text {t} at beginning of text object of paragraph 1 of d'''
    else:
        body = rf'''set _c to count of paragraphs of d
set _b to {_pidx(after, '_c')}
set _idx to _b + 1
if _b is _c then
    insert paragraph at end of text object of d
    insert text {t} at end of text object of d
else
    insert paragraph at (collapse range (text object of paragraph _b of d) direction collapse end)
    insert text {t} at beginning of text object of paragraph _idx of d
end if'''
    sty = '' if style is None else '\n' + rf'''repeat with _j from _idx to (_idx + {n_lines - 1})
    set style of paragraph _j of d to {as_str(style)}
end repeat'''
    rng = 'p" & _idx' if n_lines == 1 else f'p" & _idx & "-p" & (_idx + {n_lines - 1})'
    return word(f'{head}\n{body}{sty}\n(name of d) & " | {rng} & " [" & (name local of (style of paragraph _idx of d)) & "]"', **kwargs).strip()


@delegates(word)
@delegates(word_span, keep=True, but=['anchor', 'body'])
@delegates(word_font, keep=True, but=['target'])
def word_fmt(
    text:str, # Substring or phrase to format
    **kwargs
) -> int: # Number of matched spans formatted (raises `LookupError` if none matched)
    "Format occurrences of `text` in Word (Track-Changes-safe); raises `LookupError` if no match is found."
    fk, sk = _pop(kwargs, _FONT_KEYS), _pop(kwargs, _SPAN_KEYS)
    return _run_span(word_span(text, word_font('m', **fk), **sk), text, **kwargs)


@delegates(word)
@delegates(word_span, keep=True, but=['anchor', 'body', 'all'])
def word_replace(
    old:str, # Text to find
    new:str, # Replacement text
    *,
    all:bool=True, # Replace all occurrences (`True`) or only the first (`False`)?
    **kwargs
) -> bool: # `True` if at least one occurrence was replaced
    "Find and replace `old` with `new` via `execute find` (preserves bookmarks and cross-references)."
    if not old: raise ValueError('old text must not be empty')
    sk = _pop(kwargs, _FIND_KEYS)
    scr = rf'''{word_scope(sk.get('doc'), sk.get('para'))}
set _fo to find object of r
clear formatting _fo
clear formatting (replacement of _fo)
execute find _fo find text {as_str(old)} replace with {as_str(new)} match case {_as_bool(sk.get('case', False))} match whole word {_as_bool(sk.get('whole_word', False))} replace {'replace all' if all else 'replace one'}'''
    return word(scr, **kwargs).strip().lower() == 'true'


@delegates(word)
@delegates(word_span, keep=True, but=['anchor', 'body', 'all'])
def word_comment(
    anchor:str, # Substring or phrase in the document to attach the comment to
    comment:str, # Comment body text (must be non-empty; empty comments crash Word)
    **kwargs
) -> int: # Number of comments added (`1`; raises `LookupError` if `anchor` is not found)
    "Attach a Word comment to the first match of `anchor` safely; raises `LookupError` if not found."
    if not comment: raise ValueError('comment text must not be empty')
    sk = _pop(kwargs, _FIND_KEYS)
    return _run_span(word_span(anchor, f'make new Word comment at m with properties {{comment text:{as_str(comment)}}}', all=False, **sk), anchor, **kwargs)
