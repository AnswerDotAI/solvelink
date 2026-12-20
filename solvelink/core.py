"""Chrome DevTools Protocol relay and duplex WebSocket channels for Solveit kernels.

`JsCDP` connects over Rustygate's `/api/wsx?chan=cdp` relay channel to the `solveit-chrome` browser extension so every `fastcdp` helper (`new_page`, `ax_tree`, `fill_text`, `click`, `screenshot`, `cdp_search`) works remotely. `Channel` provides the underlying duplex JSON WebSocket client (`JUPYGATE_URL` defaults to `http://127.0.0.1:8787`).

```python
cdp = await JsCDP.connect()
page = await cdp.new_page()
await page.goto("https://example.com")
title = await page.eval("document.title")
await page.close()
await cdp.close()
```
"""
# - order: 1
# - title: Chrome CDP and relay channels

__all__ = ['JsCDP', 'Channel', 'link_yolo']

from fastcore.utils import *
from fastcore.net import norm_uds_url, split_uds_url
from urllib.parse import urlsplit
import asyncio,json,uuid,websockets
from fastcdp.ext import *
import fastcdp.ext


class JsCDP(ExtCDP):
    "CDP client over the `solveit-chrome` extension, relaying frames through Rustygate's `/api/wsx` channel."
    @classmethod
    async def connect(cls,
        chan:str='cdp', # Relay channel name the extension serves
        debug:bool=None, # Print CDP events as they arrive?
        url:str=None,    # Gateway base URL or full WebSocket relay URL (defaults to `JUPYGATE_URL`)
        token:str=None,  # Optional bearer token for token-gated gateways
    ) -> 'JsCDP': # Connected `JsCDP` client
        "Connect to the browser extension relay on `chan`."
        return await super().connect(await Channel.connect(chan, url=url, token=token), debug=debug)


class Channel:
    """Duplex JSON messaging with other peers on a named `/api/wsx` relay channel.

    `send(**msg)` broadcasts a JSON object to peers on the channel, `request(timeout=15, **msg)` attaches a UUID `id` and awaits the matching reply, and unmatched incoming frames queue onto `events`.

    ```python
    ch = await Channel.connect("my-channel")
    reply = await ch.request(cmd="ping")
    await ch.close()
    ```
    """
    def __init__(self,
        chan:str,     # Relay channel name
        url:str=None, # Gateway base URL or full WebSocket relay URL (defaults to `JUPYGATE_URL`)
    ):
        raw = url or os.environ.get('JUPYGATE_URL', 'http://127.0.0.1:8787')
        base = re.sub('^http', 'ws', norm_uds_url(raw, 'ws+unix'), flags=re.I)
        u = urlsplit(base)
        http_base = bool(url) and str(url).lower().startswith('http') and not u.path.rstrip('/').endswith('/wsx')
        if not url or (not u.query and (u.path in ('', '/') or http_base)): base = f"{base.rstrip('/')}/api/wsx?chan={chan}"
        self.url = base
        self._replies,self.events = {},asyncio.Queue()

    @classmethod
    async def connect(cls,
        chan:str,       # Channel name; peers connecting to the same name hear each other
        url:str=None,   # Gateway base URL or full relay URL (defaults to `JUPYGATE_URL`)
        token:str=None, # Optional bearer token for token-gated gateways
    ) -> 'Channel': # Connected `Channel` instance with background reader task running
        "Connect to `chan` and start reading inbound frames."
        self = cls(chan, url=url)
        headers = {'Authorization': f'Bearer {token}'} if token else None
        ws_url, uds = split_uds_url(self.url)
        kw = dict(additional_headers=headers, max_size=None)
        self._ws = await (websockets.unix_connect(uds, ws_url, **kw) if uds else websockets.connect(ws_url, **kw))
        self._reader = asyncio.create_task(self._read_loop())
        return self

    async def _read_loop(self):
        async for frame in self._ws:
            msg = dict2obj(json.loads(frame))
            if (f := self._replies.pop(msg.get('id'), None)):
                if not f.done(): f.set_result(msg)
            else: await self.events.put(msg)

    async def send(self, **msg) -> None:
        "Broadcast JSON payload `msg` to other peers on the channel."
        await self._ws.send(json.dumps(msg))

    async def request(self,
        timeout:float=15, # Seconds to wait for the matching reply before raising `TimeoutError`
        **msg,
    ):
        "Send `msg` with a fresh UUID `id` and await the peer reply carrying that `id`."
        mid = msg['id'] = str(uuid.uuid4())
        f = asyncio.get_running_loop().create_future()
        self._replies[mid] = f
        try:
            await self._ws.send(json.dumps(msg))
            return await asyncio.wait_for(f, timeout)
        finally: self._replies.pop(mid, None)

    async def close(self) -> None:
        "Cancel the background reader task and close the WebSocket connection."
        self._reader.cancel()
        await self._ws.close()

    @property
    def is_open(self) -> bool:
        "Return `True` while the underlying WebSocket connection is open."
        return self._ws.state.name == 'OPEN'


def link_yolo() -> None:
    "Allow `JsCDP`, `fastcdp` helpers, and all `solvelink.mac` functions in `safepyrun` via `pyskills.allow`."
    from pyskills import allow
    import solvelink.mac as _mac
    fastcdp.ext.cdp_yolo()
    allow({JsCDP:...}, *(_mac.__dict__[n] for n in _mac.__all__))
