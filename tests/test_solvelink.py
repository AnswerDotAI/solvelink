import asyncio, threading
from collections import defaultdict
from urllib.parse import parse_qs, urlparse
import pytest, websockets
from solvelink import Channel, as_str, word_font


@pytest.fixture
def relay():
    "Background-thread `/api/wsx?chan=...` broadcast relay matching Rustygate's wire contract"
    chans, auth_seen, ready, stop_ev = defaultdict(set), [], threading.Event(), None
    port_box, loop_box = [], []

    async def _run():
        nonlocal stop_ev
        stop_ev = asyncio.Event()
        loop_box.append(asyncio.get_running_loop())
        async def handler(ws):
            auth_seen.append(ws.request.headers.get('Authorization'))
            chan = (parse_qs(urlparse(ws.request.path).query).get('chan') or [''])[0]
            if not chan: return await ws.close(4000, 'chan required')
            peers = chans[chan]
            peers.add(ws)
            try:
                async for frame in ws:
                    for p in list(peers - {ws}):
                        try: await p.send(frame)
                        except Exception: pass
            finally:
                peers.discard(ws)
                if not peers: chans.pop(chan, None)

        async with websockets.serve(handler, '127.0.0.1', 0, max_size=None) as srv:
            port_box.append(srv.sockets[0].getsockname()[1])
            ready.set()
            await stop_ev.wait()

    t = threading.Thread(target=asyncio.run, args=(_run(),), daemon=True)
    t.start()
    assert ready.wait(5)
    try: yield (lambda chan: f'ws://127.0.0.1:{port_box[0]}/api/wsx?chan={chan}'), auth_seen
    finally:
        loop_box[0].call_soon_threadsafe(stop_ev.set)
        t.join(5)


async def test_channel_relay_and_token(relay):
    ws_url, auth_seen = relay
    ch1 = await Channel.connect('demo', url=ws_url('demo'), token='secret')
    ch2 = await Channel.connect('demo', url=ws_url('demo'))
    try:
        assert ch1.is_open and auth_seen[:2] == ['Bearer secret', None]
        await ch1.send(hello='world')
        assert (await ch2.events.get()).hello == 'world'
        await ch1.send(big='x' * 1_150_000)
        assert len((await ch2.events.get()).big) == 1_150_000

        async def responder():
            msg = await ch2.events.get()
            await ch2.send(id=msg.id, result=msg.x * 2)
        t = asyncio.create_task(responder())
        assert (await ch1.request(x=21)).result == 42
        await t
    finally:
        await ch1.close()
        await ch2.close()
    assert not ch1.is_open


def test_word_escaping_and_colors():
    assert as_str('a "b"\\c\r\nd\re\nf') == '"a \\"b\\"\\\\c" & return & "d" & return & "e" & return & "f"'
    assert '{0, 65535, 0}' in word_font('m', color='#0f0')
    assert '{4626, 13364, 22102}' in word_font('m', color='#123456') and '{257, 514, 65535}' in word_font('m', color=(1, 2, 255))
    for bad in ({'color': '#zzz'}, {'color': (256, 0, 0)}, {'underline': 'bad;drop'}, {'highlight': 'bad"x'}):
        with pytest.raises(ValueError): word_font('m', **bad)
