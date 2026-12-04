"""Run macOS AppleScript through `solvebridge` and search AppleScript `.sdef` vocabularies.

`osa`/`word`/`xl`/`ppt` (and async `a*` forms) connect to `/api/wsx?chan=mac`, wait up to `wait_connect` seconds for `solvebridge` to answer a `ping` probe or emit `hello`, and return standard output. Calls raise `TimeoutError` if `solvebridge` is not connected and `RuntimeError` if a request is denied or exits nonzero.

`sdefs`, `sd`, and `sdfind` search bundled macOS `.sdef.gz` dictionaries offline via `macscript.asvocab` and fall back to session-cached `sdef()` lookups over `solvebridge` for unbundled Mac apps.

```python
sd('word', 'document', 'margin')
sdfind('word', 'bookmark')
osa('tell application "Finder" to get name of front window')
word("activate\nmake new document")
```
"""
# - order: 2
# - title: macOS AppleScript and vocabularies

__all__ = ['aosa', 'osa', 'aword', 'word', 'axl', 'xl', 'appt', 'ppt', 'asdef', 'sdef', 'sdefs', 'sd', 'sdfind']

import asyncio,concurrent.futures
from contextlib import suppress
from pathlib import Path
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
