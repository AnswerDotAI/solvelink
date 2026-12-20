import asyncio
from collections import defaultdict
from urllib.parse import parse_qs, urlparse
import pytest, websockets
from solvelink import Channel, as_str, word_font
from solvelink.mac import _wait_bridge


@pytest.fixture
async def relay():
    "Local WebSocket relay matching Rustygate's wire contract."
    chans, auth_seen = defaultdict(set), []
    async def handler(ws):
        auth_seen.append(ws.request.headers.get('Authorization'))
        chan = parse_qs(urlparse(ws.request.path).query)['chan'][0]
        peers = chans[chan]
        peers.add(ws)
        try:
            async for frame in ws:
                for peer in peers - {ws}: await peer.send(frame)
        finally: peers.remove(ws)

    async with websockets.serve(handler, '127.0.0.1', 0, max_size=None) as srv:
        port = srv.sockets[0].getsockname()[1]
        yield (lambda chan: f'ws://127.0.0.1:{port}/api/wsx?chan={chan}'), auth_seen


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

        for announce in (False, True):
            ready = asyncio.create_task(_wait_bridge(ch1, 5, 5))
            ping = await ch2.events.get()
            if announce: await ch2.send(event='hello')
            else: await ch2.send(id=ping.id, ok=True)
            await ready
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


def test_channel_urls():
    for url, exp in [
        ('http+unix://%2Frun%2Frg.sock', 'ws+unix://%2Frun%2Frg.sock/api/wsx?chan=mac'),
        ('http+unix://%2Frun%2Frg.sock/', 'ws+unix://%2Frun%2Frg.sock/api/wsx?chan=mac'),
        ('ws+unix://%2Frun%2Frg.sock', 'ws+unix://%2Frun%2Frg.sock/api/wsx?chan=mac'),
        ('unix:/run/rg.sock', 'ws+unix://%2Frun%2Frg.sock/api/wsx?chan=mac'),
        ('http://127.0.0.1:8787', 'ws://127.0.0.1:8787/api/wsx?chan=mac'),
        ('https://inst.solve.it.com/rusty', 'wss://inst.solve.it.com/rusty/api/wsx?chan=mac'),
        ('http+unix://%2Frun%2Frg.sock/api/wsx?chan=cdp', 'ws+unix://%2Frun%2Frg.sock/api/wsx?chan=cdp'),
        ('ws://127.0.0.1:8787/custom', 'ws://127.0.0.1:8787/custom'),
    ]: assert Channel('mac', url=url).url == exp
