"""Loopback review. Only serve indexed images and accept explicit actions."""

import io
import json
import os
import secrets
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

from PIL import Image
from prepare import save
from recipe import data, read, require
from render import original


def serve(job, scope=""):
    rev = job / "review"
    require((rev / scope / "images.json").exists(), "先执行 draft 或 build")
    book = {v["key"]: v for v in data(rev / scope / "images.json")}
    dest = rev / "decisions.json"
    dec = data(dest) if dest.exists() else {}
    token = secrets.token_urlsafe(20)

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def send(self, payload, kind="application/json", status=200):
            self.send_response(status)
            self.send_header("Content-Type", kind)
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)

        def do_GET(self):
            try:
                require(self.headers.get("Host") == addr, "地址无效")
                if self.path == "/":
                    return self.send(
                        read(Path(__file__).with_name("review.html"))
                        .replace("ACCESS_TOKEN", token)
                        .encode(),
                        "text/html;charset=utf-8",
                    )
                if self.path == "/list":
                    return self.send(
                        json.dumps(
                            [dict(x, decision=dec.get(k, {})) for k, x in book.items()]
                        ).encode()
                    )
                _, op, key = self.path.split("/")
                x = book[key]
                if op == "page":
                    raw = (job / "original" / (x["page"] + ".png")).read_bytes()
                elif op == "new":
                    raw = (rev / (key + ".png")).read_bytes()
                else:
                    raw = original(job, x["page"], x["pic"])
                    if op == "thumb":
                        with Image.open(io.BytesIO(raw)) as im:
                            im.thumbnail((600, 350))
                            b = io.BytesIO()
                            im.save(b, "PNG")
                            raw = b.getvalue()
                self.send(
                    raw, "image/jpeg" if raw.startswith(b"\xff\xd8") else "image/png"
                )
            except Exception:
                self.send(b"{}", status=404)

        def do_POST(self):
            try:
                require(
                    self.headers.get("Host") == addr
                    and self.headers.get("X-Auth") == token,
                    "请刷新页面",
                )
                _, action, k = self.path.split("/")
                require(
                    k in book
                    and action in ["keep", "pending", "delete", "replace", "reset"],
                    "无效请求",
                )
                if action == "replace":
                    n = int(self.headers.get("Content-Length", 0))
                    require(0 < n <= 20 * 1024 * 1024, "图片上限 20 MB")
                    with Image.open(
                        io.BytesIO(self.rfile.read(n)), formats=["PNG", "JPEG", "WEBP"]
                    ) as im:
                        require(im.width * im.height <= 40000000, "像素过多")
                        im.convert("RGBA").save(rev / (k + ".tmp"), "PNG")
                    os.replace(rev / (k + ".tmp"), rev / (k + ".png"))
                if action == "reset":
                    dec.pop(k, None)
                else:
                    dec[k] = {"action": action}
                save(rev / "decisions.tmp", dec)
                os.replace(rev / "decisions.tmp", dest)
                self.send(b"{}")
            except Exception as e:
                self.send(json.dumps(str(e)).encode(), status=400)

    with HTTPServer(("127.0.0.1", 0), Handler) as server:
        addr = "127.0.0.1:" + str(server.server_port)
        print(
            "请在浏览器打开 http://" + addr + "  按 Ctrl+C 退出，随后重新组装 Word",
            flush=True,
        )
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
