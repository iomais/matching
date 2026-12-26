#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""مشغّل برنامج الحسابات كملف exe واحد.

البرنامج نفسه (hesabat_.py) ما اتغيرش فيه سطر. المشغّل بيعمل أربع حاجات بس:
1) بيشغّل البرنامج جوه نفس الملف على بورت داخلي، والبيانات جنب الـexe.
2) بيفتح المتصفح على بورت خارجي بيعدّي كل حاجة للبرنامج.
3) تاب تاني على نفس العنوان بيترفض برسالة عربية قصيرة (زي برنامج الآبار).
4) دوسة تانية على الأيقونة بتفتح النسخة اللي شغالة بدل ما تفتح سيرفر جديد.

كمان فيه --selftest اللي بيتشغّل في البناء على ويندوز ويتأكد إن كل ده شغال.
"""
import http.client
import json
import os
import socket
import sys
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

FROZEN = bool(getattr(sys, "frozen", False))
APP_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent.parent
DATA_FILE = APP_DIR / "hesabat_data.json"
STATE_FILE = APP_DIR / ".matching_state.json"
LOG_FILE = APP_DIR / "selftest.log"

PUBLIC_PORT = 8765          # العنوان اللي المستخدم بيفتحه
INNER_BASE = 18765          # بورت البرنامج الداخلي (مش بيبان)
TAB_TTL = 8.0               # التاب بيتقفل لو مفيش نبض بالمدة دي

# البرنامج بيقفل نفسه لو مفيش أي تاب بيفتحه. من غير كده العملية بتفضل شغالة
# للأبد وماسكة ملف matching.exe، فماينفعش يتستبدل بنسخة جديدة.
IDLE_EXIT = 300.0           # ٥ دقايق من غير نبض ولا طلب = البرنامج يقفل
WATCH_INTERVAL = 15.0       # كل قد إيه يبص على آخر نشاط

TAB = {"token": "", "beat": 0.0}
LOG = []

SERVERS = []                # السيرفرات اللي اتفتحت (عشان تتقفل عند الخروج)
LAST_SEEN = 0.0             # آخر طلب وصل من أي تاب (نبض أو غيره)
BUSY = 0                    # عدد الطلبات اللي بتتنفذ دلوقتي


def log(msg):
    LOG.append(str(msg))
    try:
        print(msg, flush=True)
    except Exception:
        pass


def refusal_html():
    return ("<!doctype html><html lang=\"ar\" dir=\"rtl\"><meta charset=\"utf-8\">"
            "<title>الحسابات</title>"
            "<body style=\"font-family:Tahoma,Arial,sans-serif;background:#f5f5f2;color:#222;"
            "margin:0;display:flex;align-items:center;justify-content:center;height:100vh\">"
            "<div style=\"text-align:center;max-width:520px;padding:24px\">"
            "<h2 style=\"margin:0 0 10px\">البرنامج مفتوح في تاب تاني</h2>"
            "<p style=\"margin:0;line-height:1.8;color:#555\">ارجع للتاب اللي فتحه البرنامج، "
            "أو دوس على أيقونة البرنامج من جديد.</p></div></body></html>")


def beat_script(token):
    return ("<script>setInterval(function(){fetch('/api/tab/beat?k=" + token +
            "').catch(function(){})},4000);</script>")


def free_port(start):
    for p in range(start, start + 40):
        s = socket.socket()
        try:
            s.bind(("127.0.0.1", p))
            return p
        except OSError:
            continue
        finally:
            s.close()
    return None


def http_get(url, timeout=3):
    with urllib.request.urlopen(url, timeout=timeout) as r:
        return r.status, r.read()


class Proxy(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "Hesabat-Exe/1.0"

    def log_message(self, *a):
        pass

    # ---------- أدوات ----------
    def _send(self, code, body, ctype="text/html; charset=utf-8"):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _inner(self, method):
        n = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(n) if n else None
        hdrs = {}
        ct = self.headers.get("Content-Type")
        if ct:
            hdrs["Content-Type"] = ct
        acc = self.headers.get("Accept")
        if acc:
            hdrs["Accept"] = acc
        conn = http.client.HTTPConnection("127.0.0.1", INNER_PORT, timeout=60)
        conn.request(method, self.path, body=body, headers=hdrs)
        r = conn.getresponse()
        data = r.read()
        ctype = r.getheader("Content-Type") or "application/octet-stream"
        extra = r.getheader("Content-Disposition")
        conn.close()
        self.send_response(r.status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        if extra:
            self.send_header("Content-Disposition", extra)
        self.end_headers()
        self.wfile.write(data)

    # ---------- الطلبات ----------
    def do_GET(self):
        global BUSY, LAST_SEEN
        LAST_SEEN = time.time()
        BUSY += 1
        try:
            self._get()
        finally:
            BUSY -= 1

    def do_POST(self):
        global BUSY, LAST_SEEN
        LAST_SEEN = time.time()
        BUSY += 1
        try:
            self._inner("POST")
        finally:
            BUSY -= 1

    def _get(self):
        u = urlparse(self.path)
        if u.path == "/api/tab/beat":
            k = parse_qs(u.query).get("k", [""])[0]
            if k and k == TAB["token"]:
                TAB["beat"] = time.time()
            return self._send(200, '{"ok":true}', "application/json; charset=utf-8")
        if u.path in ("/", "/index.html"):
            k = parse_qs(u.query).get("k", [""])[0]
            if k and k == TAB["token"]:
                TAB["beat"] = time.time()
                return self._page()
            # تاب تاني (أو عنوان مفتوح بالإيد) وفيه تاب شغال
            return self._send(200, refusal_html())
        if u.path == "/favicon.ico":
            return self._send(204, b"", "image/x-icon")
        return self._inner("GET")

    def _page(self):
        conn = http.client.HTTPConnection("127.0.0.1", INNER_PORT, timeout=60)
        conn.request("GET", "/")
        r = conn.getresponse()
        html = r.read()
        conn.close()
        html = html.replace(b"</body>", beat_script(TAB["token"]).encode("utf-8") + b"</body>")
        self._send(200, html)


INNER_PORT = 0


# ---------- تشغيل البرنامج جوه نفس الملف ----------
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:            # عشان hesabat_.py يبان وقت التطوير
    sys.path.insert(0, str(ROOT))


def start_app():
    global INNER_PORT
    port = free_port(INNER_BASE)
    if port is None:
        raise SystemExit("مفيش بورت فاضي للبرنامج")
    INNER_PORT = port
    sys.argv = ["hesabat_.py", "--no-browser", "--port", str(port), "--data", str(DATA_FILE)]
    import hesabat_                                    # noqa: E402
    threading.Thread(target=hesabat_.main, daemon=True).start()
    for _ in range(120):
        try:
            st, _b = http_get("http://127.0.0.1:%d/api/state" % INNER_PORT, timeout=1)
            if st == 200:
                return
        except Exception:
            time.sleep(0.1)
    raise SystemExit("البرنامج مفتوحش")


def running_instance():
    """بيرجّع (port, token) لو فيه نسخة شغالة، وإلا None."""
    try:
        st = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        port, token = int(st["port"]), str(st["token"])
    except Exception:
        return None
    try:
        http_get("http://127.0.0.1:%d/api/state" % port, timeout=1.5)
    except Exception:
        return None
    return port, token


def save_state(port, token):
    try:
        STATE_FILE.write_text(json.dumps({"port": port, "token": token}), encoding="utf-8")
    except Exception:
        pass


def serve(public_port):
    srv = ThreadingHTTPServer(("127.0.0.1", public_port), Proxy)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    SERVERS.append(srv)
    return srv


# ---------- قفل البرنامج لما مفيش تاب ----------
def should_exit(now, last_seen, idle_seconds=None, busy=0):
    """هل نقفل؟ لأ لو فيه طلب بيتنفذ دلوقتي، وأيوه لو عدت المدة من غير أي نشاط."""
    idle = IDLE_EXIT if idle_seconds is None else idle_seconds
    return busy == 0 and (now - last_seen) >= idle


def stop_servers(servers=None, state_file=None):
    """يقفل السيرفرات ويمسح ملف الحالة. بيرجّع عدد السيرفرات اللي اتقفلت.

    ملف الحالة بيتمسح عشان الدوسة الجاية تبدأ نسخة جديدة على طول، مش تدوّر على بورت ميت.
    """
    n = 0
    for srv in list(SERVERS if servers is None else servers):
        try:
            srv.shutdown()
            n += 1
        except Exception:
            pass
    p = STATE_FILE if state_file is None else state_file
    try:
        p.unlink()
    except Exception:
        pass
    return n


def shutdown_and_exit():
    stop_servers()
    log("EXIT مفيش تاب مفتوح — البرنامج بيقفل")
    try:
        sys.stdout.flush()
    except Exception:
        pass
    os._exit(0)


def watchdog(idle_seconds=None, interval=None):
    idle = IDLE_EXIT if idle_seconds is None else idle_seconds
    every = WATCH_INTERVAL if interval is None else interval
    while True:
        time.sleep(every)
        if should_exit(time.time(), LAST_SEEN, idle, BUSY):
            shutdown_and_exit()


# ---------- الاختبار الذاتي ----------
def selftest():
    ok = True

    def check(name, cond, extra=""):
        nonlocal ok
        if not cond:
            ok = False
        log(("PASS " if cond else "FAIL ") + name + ("  [" + str(extra) + "]" if extra != "" else ""))

    # نبدأ من غير بيانات عشان نتأكد إن التثبيت الجديد بيبدأ فاضي
    for p in (DATA_FILE, STATE_FILE):
        try:
            if p.exists():
                p.unlink()
        except Exception:
            pass
    TAB["token"] = "selftest-token"
    TAB["beat"] = time.time()
    start_app()
    port = free_port(PUBLIC_PORT)
    serve(port)
    save_state(port, TAB["token"])
    base = "http://127.0.0.1:%d" % port
    check("البرنامج اشتغل على بورت داخلي", INNER_PORT > 0, INNER_PORT)

    st, body = http_get(base + "/api/state")
    check("البيانات بدأت فاضية", st == 200 and DATA_FILE.exists() is False, st)
    state = json.loads(body)

    st, page = http_get(base + "/?k=" + TAB["token"])
    page = page.decode("utf-8", "replace")
    check("الصفحة بتفتح بالتوكن", st == 200 and "<html" in page.lower(), st)
    check("النبض متحطوط في الصفحة", "/api/tab/beat" in page)

    st, page2 = http_get(base + "/")
    page2 = page2.decode("utf-8", "replace")
    check("تاب تاني بيترفض برسالة عربية", "البرنامج مفتوح في تاب تاني" in page2)

    # حفظ: البيانات لازم تتكتب جنب البرنامج
    req = urllib.request.Request(base + "/api/save", data=json.dumps(state).encode("utf-8"),
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=10) as r:
        saved = json.loads(r.read())
    check("الحفظ رجع computed", "computed" in saved)
    check("ملف البيانات اتكتب جنب البرنامج", DATA_FILE.exists(), DATA_FILE)
    if FROZEN:
        check("مفيش بيانات جوه الباندل",
              not (Path(sys._MEIPASS) / "hesabat_data.json").exists(), sys._MEIPASS)
    else:
        check("البيانات جنب البرنامج مش جوه مجلد الكود", DATA_FILE.parent == APP_DIR, DATA_FILE.parent)

    st, body2 = http_get(base + "/api/state")
    check("البيانات رجعت زي ما هي", st == 200 and json.loads(body2).get("version") == state.get("version"))

    found = running_instance()
    check("دوسة تانية بتلاقي النسخة الشغالة", bool(found) and found[0] == port, found)

    log("DONE " + ("OK" if ok else "FAILED"))
    try:
        LOG_FILE.write_text("\n".join(LOG) + "\n", encoding="utf-8")
    except Exception:
        pass
    return 0 if ok else 1


def main():
    if "--selftest" in sys.argv:
        try:
            sys.exit(selftest())
        except SystemExit:
            raise
        except Exception as e:                          # noqa
            log("FAIL استثناء: %r" % (e,))
            try:
                LOG_FILE.write_text("\n".join(LOG) + "\n", encoding="utf-8")
            except Exception:
                pass
            sys.exit(1)
    found = running_instance()
    if found:
        port, token = found
        webbrowser.open("http://127.0.0.1:%d/?k=%s" % (port, token))
        return
    import secrets
    TAB["token"] = secrets.token_urlsafe(12)
    TAB["beat"] = time.time()
    start_app()
    port = free_port(PUBLIC_PORT)
    if port is None:
        raise SystemExit("مفيش بورت فاضي")
    serve(port)
    save_state(port, TAB["token"])
    global LAST_SEEN
    LAST_SEEN = time.time()
    threading.Thread(target=watchdog, daemon=True).start()
    webbrowser.open("http://127.0.0.1:%d/?k=%s" % (port, TAB["token"]))
    while True:
        time.sleep(3600)


if __name__ == "__main__":
    main()
