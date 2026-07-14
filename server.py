"""
Duelo — servidor de sinalizacao (WebSocket) + arquivos estaticos.

- HTTP estatico  : http://<host>:8123  (pasta ./public)
- WebSocket sinal: ws://<host>:8124

O jogo (pareamento + veredito) roda inteiramente por WebSocket.
O WebRTC (video das cameras) e apenas um extra: se falhar, o duelo
continua funcionando normalmente.
"""

import asyncio
import functools
import http.server
import json
import os
import secrets
import socket
import threading

from websockets.asyncio.server import serve

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PUBLIC_DIR = os.path.join(BASE_DIR, "public")
HTTP_PORT = 8123
WS_PORT = 8124

# ----------------------------------------------------------------------------
# Estado em memoria
# ----------------------------------------------------------------------------
clients = {}     # id  -> Client
waiting = []     # ids na fila de pareamento aleatorio
rooms = {}       # codigo -> id do anfitriao aguardando

CODE_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"  # sem caracteres ambiguos


class Client:
    __slots__ = ("id", "ws", "name", "partner", "ready", "state", "room")

    def __init__(self, cid, ws):
        self.id = cid
        self.ws = ws
        self.name = "Anonimo"
        self.partner = None      # id do oponente atual
        self.ready = False       # apertou "pronto" na rodada atual
        self.state = "idle"      # idle | waiting | hosting | matched
        self.room = None         # codigo da sala privada criada


def sanitize_name(raw):
    if not isinstance(raw, str):
        return "Anonimo"
    name = raw.strip()[:18]
    return name if name else "Anonimo"


def gen_code():
    while True:
        code = "".join(secrets.choice(CODE_ALPHABET) for _ in range(4))
        if code not in rooms:
            return code


def remove_from_queue(cid):
    try:
        waiting.remove(cid)
    except ValueError:
        pass


def drop_rooms_of(cid):
    for code, host in list(rooms.items()):
        if host == cid:
            del rooms[code]


async def send(cid, obj):
    c = clients.get(cid)
    if not c:
        return
    try:
        await c.ws.send(json.dumps(obj))
    except Exception:
        pass


# ----------------------------------------------------------------------------
# Logica de pareamento / duelo
# ----------------------------------------------------------------------------
async def pair(a, b, initiator=None):
    ca, cb = clients.get(a), clients.get(b)
    if not ca or not cb:
        return
    ca.partner, cb.partner = b, a
    ca.ready = cb.ready = False
    ca.state = cb.state = "matched"
    if initiator is None:
        initiator = a
    await send(a, {"type": "matched", "partner": cb.name, "initiator": a == initiator})
    await send(b, {"type": "matched", "partner": ca.name, "initiator": b == initiator})


async def find_random(cid):
    c = clients.get(cid)
    if not c:
        return
    remove_from_queue(cid)
    drop_rooms_of(cid)

    partner = None
    while waiting:
        pid = waiting.pop(0)
        cp = clients.get(pid)
        if pid != cid and cp and cp.state == "waiting" and cp.partner is None:
            partner = pid
            break

    if partner:
        await pair(partner, cid, initiator=partner)
    else:
        c.state = "waiting"
        waiting.append(cid)
        await send(cid, {"type": "waiting", "mode": "random"})


async def create_room(cid):
    c = clients.get(cid)
    if not c:
        return
    remove_from_queue(cid)
    drop_rooms_of(cid)
    code = gen_code()
    rooms[code] = cid
    c.state = "hosting"
    c.room = code
    await send(cid, {"type": "room_created", "code": code})


async def join_room(cid, code):
    code = (code or "").strip().upper()
    host = rooms.get(code)
    if not host or host not in clients or clients[host].state != "hosting":
        await send(cid, {"type": "room_error", "message": "Sala nao encontrada ou expirada."})
        return
    if host == cid:
        await send(cid, {"type": "room_error", "message": "Voce nao pode duelar consigo mesmo."})
        return
    del rooms[code]
    clients[host].room = None
    await pair(host, cid, initiator=host)


async def relay_signal(cid, data):
    c = clients.get(cid)
    if c and c.partner:
        await send(c.partner, {"type": "signal", "data": data})


async def run_duel(a, b):
    ca, cb = clients.get(a), clients.get(b)
    if not ca or not cb:
        return
    winner = a if secrets.randbelow(2) == 0 else b
    loser = b if winner == a else a
    hetero_name = clients[winner].name
    gay_name = clients[loser].name
    base = {"type": "result", "heteroName": hetero_name, "gayName": gay_name}
    await send(winner, {**base, "youWon": True})
    await send(loser, {**base, "youWon": False})
    ca.ready = cb.ready = False


async def on_ready(cid):
    c = clients.get(cid)
    if not c or not c.partner:
        return
    c.ready = True
    p = clients.get(c.partner)
    if not p:
        return
    await send(c.partner, {"type": "partner_ready"})
    if p.ready:
        await run_duel(cid, c.partner)


async def unpair(cid, notify=True):
    c = clients.get(cid)
    if not c:
        return
    pid = c.partner
    c.partner = None
    c.ready = False
    c.state = "idle"
    p = clients.get(pid)
    if p:
        p.partner = None
        p.ready = False
        p.state = "idle"
        if notify:
            await send(pid, {"type": "partner_left"})


# ----------------------------------------------------------------------------
# Handler WebSocket
# ----------------------------------------------------------------------------
async def handler(ws):
    cid = secrets.token_hex(6)
    clients[cid] = Client(cid, ws)
    await send(cid, {"type": "welcome", "id": cid})
    try:
        async for raw in ws:
            try:
                msg = json.loads(raw)
            except (ValueError, TypeError):
                continue
            t = msg.get("type")

            if t == "hello":
                clients[cid].name = sanitize_name(msg.get("name"))
            elif t == "find":
                await find_random(cid)
            elif t == "cancel":
                remove_from_queue(cid)
                drop_rooms_of(cid)
                clients[cid].state = "idle"
                await send(cid, {"type": "cancelled"})
            elif t == "create_room":
                await create_room(cid)
            elif t == "join_room":
                await join_room(cid, msg.get("code", ""))
            elif t == "signal":
                await relay_signal(cid, msg.get("data"))
            elif t == "ready":
                await on_ready(cid)
            elif t == "next":
                await unpair(cid)
                await find_random(cid)
            elif t == "leave":
                await unpair(cid)
                clients[cid].state = "idle"
                await send(cid, {"type": "left"})
    except Exception:
        pass
    finally:
        remove_from_queue(cid)
        drop_rooms_of(cid)
        await unpair(cid)
        clients.pop(cid, None)


# ----------------------------------------------------------------------------
# Servidor HTTP estatico (thread separada)
# ----------------------------------------------------------------------------
class QuietHandler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Cache-Control", "no-store, must-revalidate")
        super().end_headers()

    def log_message(self, *args):
        pass


def start_http():
    handler_cls = functools.partial(QuietHandler, directory=PUBLIC_DIR)
    httpd = http.server.ThreadingHTTPServer(("0.0.0.0", HTTP_PORT), handler_cls)
    httpd.serve_forever()


def lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


async def main():
    threading.Thread(target=start_http, daemon=True).start()
    ip = lan_ip()
    print(f"[duelo] HTTP  -> http://localhost:{HTTP_PORT}  (LAN: http://{ip}:{HTTP_PORT})", flush=True)
    print(f"[duelo] WS    -> ws://localhost:{WS_PORT}", flush=True)
    async with serve(handler, "0.0.0.0", WS_PORT, max_size=2 ** 20):
        await asyncio.Future()  # roda para sempre


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
