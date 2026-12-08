#!/usr/bin/env python3
"""
bot_panel.py - a click-to-run control panel for excel_human_bot.py.  No extra packages needed.

    python bot_panel.py                 -> opens http://127.0.0.1:8765 in your browser
    (or just double-click start_panel.bat)

From the page you can: set hours / mode / speed, tick "run hidden" and "record video", schedule a start
time, press Start / Stop, watch the live log, and download the recordings. The bot runs in the
background with no window, so your PC (and VS Code) stay free.

Running it on another machine (a spare PC or a cloud Windows VM) and opening the page from your own
computer?  Start it with a password:
    python bot_panel.py --host 0.0.0.0 --password "choose-something-long"
and put it behind a VPN or an SSH/RDP tunnel rather than exposing it to the open internet.
"""
import argparse
import base64
import hmac
import json
import os
import re
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
BOT = Path(os.environ.get("PANEL_BOT", HERE / "excel_human_bot.py"))
LOG = HERE / "bot.log"
REC_DIR = HERE / "recordings"
STOP_FILE = HERE / "stop.flag"
MODES = ("mixed", "single", "per-template")
CFG = {"remote": False, "password": ""}


def bot_python():
    """python.exe (not pythonw.exe) so the bot's output reaches the log file."""
    exe = Path(sys.executable)
    cand = exe.with_name("python.exe")
    return str(cand if cand.exists() else exe)


def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def build_args(cfg):
    hours = clamp(float(cfg.get("hours", 4.75)), 0.02, 24)
    mode = cfg.get("mode", "mixed")
    if mode not in MODES:
        raise ValueError("Unknown mode")
    speed = clamp(float(cfg.get("speed", 1)), 0.5, 3)
    rmin = int(clamp(int(cfg.get("rmin", 70)), 50, 300))
    rmax = int(clamp(int(cfg.get("rmax", 120)), 50, 300))
    if rmin > rmax:
        rmin, rmax = rmax, rmin
    args = ["--hours", f"{hours:g}", "--mode", mode, "--speed", f"{speed:g}",
            "--rows-min", str(rmin), "--rows-max", str(rmax)]
    if cfg.get("hidden"):
        args.append("--headless")
    if cfg.get("record"):
        args.append("--record")
    if cfg.get("test"):
        args.append("--test")
    if not cfg.get("cursor", True):
        args.append("--no-cursor")
    if not cfg.get("resize", True):
        args.append("--no-resize")
    if not cfg.get("charts", True):
        args.append("--no-charts")
    if not cfg.get("center", True):
        args.append("--no-center")
    args += ["--pointer-size", f"{clamp(float(cfg.get('psize', 1.25)), 0.7, 2.5):g}"]
    size = str(cfg.get("size", "1920x1080"))
    if re.fullmatch(r"\d{3,4}x\d{3,4}", size):
        args += ["--size", size]
    return args, hours


class Runner:
    def __init__(self):
        self.proc = None
        self.kind = None
        self.started = None
        self.hours = 0.0
        self.timer = None
        self.scheduled_for = None
        self.last_exit = None
        self.user_stopped = False
        self.lock = threading.RLock()

    # ---- state
    def running(self):
        return self.proc is not None and self.proc.poll() is None

    def state(self):
        if self.running():
            return "stopping" if STOP_FILE.exists() else ("signin" if self.kind == "login" else "running")
        if self.scheduled_for:
            return "scheduled"
        return "idle"

    def status(self):
        ends = None
        if self.running() and self.kind == "run":
            ends = self.started + self.hours * 3600
        return dict(state=self.state(), started=self.started if self.running() else None, ends=ends,
                    scheduled_for=self.scheduled_for.timestamp() if self.scheduled_for else None,
                    last_exit=self.last_exit, stopped=self.user_stopped,
                    log=tail_log(), recordings=list_recordings())

    # ---- actions
    def _spawn(self, args, kind, hours=0.0):
        with self.lock:
            if self.running():
                return
            self.timer = None
            self.scheduled_for = None
            STOP_FILE.unlink(missing_ok=True)
            logf = open(LOG, "w", encoding="utf-8")
            logf.write(f"[panel] {datetime.now():%H:%M:%S} starting: {' '.join(args)}\n")
            logf.flush()
            flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
            env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
            self.proc = subprocess.Popen([bot_python(), "-u", str(BOT), *args], cwd=str(HERE),
                                         stdout=logf, stderr=subprocess.STDOUT,
                                         stdin=subprocess.DEVNULL, creationflags=flags, env=env)
            logf.close()
            self.kind, self.started, self.hours, self.last_exit = kind, time.time(), hours, None
            self.user_stopped = False
            threading.Thread(target=self._watch, args=(self.proc,), daemon=True).start()

    def _watch(self, proc):
        code = proc.wait()
        with self.lock:
            if self.proc is proc:
                self.last_exit = code
        try:
            with open(LOG, "a", encoding="utf-8") as f:
                f.write(f"[panel] {datetime.now():%H:%M:%S} bot exited (code {code})\n")
        except OSError:
            pass

    def start(self, cfg):
        with self.lock:
            if self.running() or self.scheduled_for:
                return dict(ok=False, error="Already running or scheduled. Press Stop first.")
            args, hours = build_args(cfg)
            start_at = str(cfg.get("start_at", "")).strip()
            if start_at:
                m = re.fullmatch(r"(\d{1,2}):(\d{2})", start_at)
                if not m or int(m.group(1)) > 23 or int(m.group(2)) > 59:
                    return dict(ok=False, error="Start time must look like 09:30")
                now = datetime.now()
                when = now.replace(hour=int(m.group(1)), minute=int(m.group(2)), second=0, microsecond=0)
                if when <= now:
                    when += timedelta(days=1)
                self.scheduled_for = when
                self.timer = threading.Timer((when - now).total_seconds(), self._spawn, (args, "run", hours))
                self.timer.daemon = True
                self.timer.start()
                day = "today" if when.date() == now.date() else "tomorrow"
                return dict(ok=True, message=f"NOT started yet: scheduled for {day} at {when:%H:%M}. "
                                             "Press Stop to cancel, or clear the 'Start at' box to start now.")
            self._spawn(args, "run", hours)
            return dict(ok=True, message="Started. The browser window should appear within about 30 seconds - "
                                         "watch the log below.")

    def login(self):
        with self.lock:
            if self.running() or self.scheduled_for:
                return dict(ok=False, error="Stop the bot first.")
            self._spawn(["--login"], "login")
            return dict(ok=True, message="Sign-in window opening")

    def stop(self):
        with self.lock:
            was_scheduled = self.scheduled_for is not None
            if self.timer:
                self.timer.cancel()
            self.timer = None
            self.scheduled_for = None
            proc = self.proc
            if proc is not None and proc.poll() is None:
                self.user_stopped = True
                STOP_FILE.write_text("stop")
                grace = 25 if self.kind == "login" else 150
                threading.Thread(target=self._force_stop, args=(proc, grace), daemon=True).start()
                if self.kind == "login":
                    return dict(ok=True, message="Closing the sign-in window.")
                return dict(ok=True, message="Stopping - it finishes the current row and saves the video.")
        return dict(ok=True, message="Scheduled start cancelled." if was_scheduled else "Nothing is running.")

    @staticmethod
    def _force_stop(proc, grace):
        for wait, action in ((grace, proc.terminate), (15, proc.kill)):
            try:
                proc.wait(timeout=wait)
                return
            except subprocess.TimeoutExpired:
                action()


RUNNER = Runner()


def tail_log(max_bytes=24000, max_lines=120):
    try:
        with open(LOG, "rb") as f:
            f.seek(0, os.SEEK_END)
            size = f.tell()
            f.seek(max(0, size - max_bytes))
            text = f.read().decode("utf-8", "replace")
    except OSError:
        return ""
    return "\n".join(text.splitlines()[-max_lines:])


def list_recordings():
    if not REC_DIR.exists():
        return []
    files = sorted(REC_DIR.glob("*.webm"), key=lambda p: p.stat().st_mtime, reverse=True)
    return [dict(name=p.name, mb=round(p.stat().st_size / 1048576, 1)) for p in files[:30]]


PAGE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Excel Bot Panel</title>
<style>
:root{--bg:#f4f5f7;--card:#fff;--text:#1d2330;--muted:#6a7385;--line:#e3e6ec;--accent:#1f7a4d;--accent-text:#fff;
--danger:#c0392b;--info:#2455c4;--logbg:#101521;--logtext:#cfe3d8}
@media (prefers-color-scheme:dark){:root{--bg:#12151c;--card:#1b2029;--text:#e8ebf1;--muted:#97a0b3;--line:#2b3240;
--accent:#34a56f;--accent-text:#06140d;--danger:#e0675a;--info:#7da2ff;--logbg:#0b0e14;--logtext:#bfe0cd}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.45 system-ui,Segoe UI,Roboto,sans-serif}
main{max-width:1000px;margin:0 auto;padding:24px 16px 48px}
h1{font-size:22px;margin:0 0 4px}
.sub{color:var(--muted);margin:0 0 20px}
.grid{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:16px}
@media (max-width:760px){.grid{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px}
.card h2{font-size:13px;letter-spacing:.06em;text-transform:uppercase;color:var(--muted);margin:0 0 12px}
label{display:block;font-size:13px;color:var(--muted);margin:10px 0 4px}
input[type=number],input[type=time],select{width:100%;padding:8px 10px;border:1px solid var(--line);
border-radius:8px;background:var(--bg);color:var(--text);font:inherit}
.row{display:flex;gap:10px}.row>div{flex:1}
.check{display:flex;align-items:center;gap:8px;margin:8px 0;color:var(--text);font-size:14px}
.check small{color:var(--muted)}
.btns{display:flex;flex-wrap:wrap;gap:10px;margin-top:16px}
button{font:inherit;padding:9px 16px;border-radius:8px;border:1px solid var(--line);background:var(--card);
color:var(--text);cursor:pointer}
button.primary{background:var(--accent);color:var(--accent-text);border-color:var(--accent);font-weight:600}
button.danger{color:var(--danger);border-color:var(--danger)}
button:disabled{opacity:.4;cursor:not-allowed}
.pill{display:inline-block;padding:3px 12px;border-radius:99px;font-size:13px;font-weight:600;border:1px solid var(--line)}
.pill.running{color:var(--accent);border-color:var(--accent)}
.pill.stopping,.pill.scheduled,.pill.signin{color:var(--info);border-color:var(--info)}
.pill.idle{color:var(--muted)}
.meta{color:var(--muted);margin:10px 0 0;min-height:22px}
#msg{margin-top:10px;min-height:20px;font-size:14px}
pre{background:var(--logbg);color:var(--logtext);padding:12px;border-radius:8px;height:260px;overflow:auto;
font:12.5px/1.5 Consolas,Menlo,monospace;margin:0;white-space:pre-wrap;word-break:break-word}
ul{list-style:none;margin:0;padding:0}
li{padding:6px 0;border-top:1px solid var(--line);display:flex;justify-content:space-between;gap:10px}
li:first-child{border-top:0}a{color:var(--info);text-decoration:none}
.full{grid-column:1/-1}
</style></head><body><main>
<h1>Excel Bot Panel</h1>
<p class="sub">Set it up, press Start, and carry on with your day. The bot runs in the background.</p>
<div class="grid">
 <section class="card">
  <h2>Run settings</h2>
  <div class="row"><div><label for="hours">How long (hours; 4.75 = 4 h 45 min)</label>
   <input id="hours" type="number" min="0.02" max="24" step="0.25" value="4.75"></div>
  <div><label for="start_at">Start at (leave empty to start now)</label>
   <div class="row"><input id="start_at" type="time">
   <button type="button" id="clear_time" style="flex:0 0 auto;padding:6px 12px">Clear</button></div></div></div>
  <label for="mode">What it does</label>
  <select id="mode"><option value="mixed">Mix of both (recommended)</option>
   <option value="single">One workbook, several sheets</option>
   <option value="per-template">A new workbook for each sheet type</option></select>
  <div class="row"><div><label for="speed">Typing speed</label>
   <select id="speed"><option value="0.8">Faster</option><option value="1" selected>Normal (human pace)</option>
   <option value="1.4">Slower</option><option value="2">Very slow</option></select></div>
  <div><label>Rows per sheet (min 50)</label><div class="row">
   <input id="rmin" type="number" min="50" max="300" value="70" aria-label="Minimum rows">
   <input id="rmax" type="number" min="50" max="300" value="120" aria-label="Maximum rows"></div></div></div>
  <label for="psize">Pointer size (bigger shows better in recordings)</label>
  <select id="psize"><option value="1">Normal</option><option value="1.25" selected>Large</option>
   <option value="1.6">Extra large</option></select>
  <div style="margin-top:8px">
   <div class="check"><input type="checkbox" id="hidden"><label for="hidden" style="margin:0;color:inherit">
    Run hidden <small>(no browser window, your PC stays free)</small></label></div>
   <div class="check"><input type="checkbox" id="record"><label for="record" style="margin:0;color:inherit">
    Record a video <small>(one file per workbook)</small></label></div>
   <div class="check"><input type="checkbox" id="cursor" checked><label for="cursor" style="margin:0;color:inherit">
    Show the on-screen pointer</label></div>
   <div class="check"><input type="checkbox" id="resize" checked><label for="resize" style="margin:0;color:inherit">
    Widen columns to fit</label></div>
   <div class="check"><input type="checkbox" id="charts" checked><label for="charts" style="margin:0;color:inherit">
    Create pie charts</label></div>
   <div class="check"><input type="checkbox" id="center" checked><label for="center" style="margin:0;color:inherit">
    Center the headings</label></div>
   <div class="check"><input type="checkbox" id="test"><label for="test" style="margin:0;color:inherit">
    Quick test <small>(one small table and one pie chart, then stop)</small></label></div>
  </div>
  <div class="btns">
   <button class="primary" id="start">Start</button>
   <button class="danger" id="stop">Stop</button>
   <button id="login">Sign in to Microsoft</button>
  </div>
  <div id="msg"></div>
 </section>
 <section class="card">
  <h2>Status</h2>
  <span id="pill" class="pill idle">Idle</span>
  <p class="meta" id="meta"></p>
  <h2 style="margin-top:18px">Recordings</h2>
  <ul id="recs"><li><span style="color:var(--muted)">None yet</span></li></ul>
  <div class="btns"><button id="quit">Quit panel</button></div>
 </section>
 <section class="card full"><h2>Live log</h2><pre id="log">Waiting...</pre></section>
</div></main>
<script>
const $ = id => document.getElementById(id);
const fields = ["hours","start_at","mode","speed","rmin","rmax","psize"];
const boxes = ["hidden","record","cursor","resize","charts","center","test"];
const KEEP = fields.filter(f=>f!=="start_at");      // the start time is never remembered
function load(){try{const s=JSON.parse(localStorage.getItem("botpanel4")||"{}");
 KEEP.forEach(f=>{if(s[f]!==undefined)$(f).value=s[f]});
 boxes.forEach(b=>{if(s[b]!==undefined)$(b).checked=s[b]});}catch(e){}}
function save(){try{const s={};KEEP.forEach(f=>s[f]=$(f).value);boxes.forEach(b=>s[b]=$(b).checked);
 localStorage.setItem("botpanel4",JSON.stringify(s));}catch(e){}}
function cfg(){const c={};fields.forEach(f=>c[f]=$(f).value);boxes.forEach(b=>c[b]=$(b).checked);return c;}
async function post(path,body){
 const r=await fetch(path,{method:"POST",headers:{"Content-Type":"application/json","X-Panel":"1"},
  body:JSON.stringify(body||{})});return r.json();}
function say(text,bad){const m=$("msg");m.textContent=text||"";m.style.color=bad?"var(--danger)":"var(--muted)";}
const NAMES={idle:"Idle",running:"Running",stopping:"Stopping...",scheduled:"Scheduled",signin:"Sign-in window open"};
function fmt(sec){sec=Math.max(0,Math.round(sec));const h=Math.floor(sec/3600),m=Math.floor(sec%3600/60);
 return h?`${h}h ${m}m`:`${m}m`;}
function clock(t){return new Date(t*1000).toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"});}
let last=null;
function render(s){
 last=s;
 const pill=$("pill");pill.textContent=NAMES[s.state]||s.state;pill.className="pill "+s.state;
 const busy=s.state!=="idle";
 $("start").disabled=busy;$("login").disabled=busy;$("stop").disabled=!busy;
 let meta="";
 if(s.state==="running"&&s.ends){meta=`Started ${clock(s.started)} - ends about ${clock(s.ends)} - ${fmt(s.ends-Date.now()/1000)} left`;}
 else if(s.state==="scheduled"){meta=`Will start at ${clock(s.scheduled_for)}`;}
 else if(s.state==="stopping"){meta="Finishing the current row and saving the video...";}
 else if(s.state==="idle"&&s.stopped){meta="Last run was stopped by you.";}
 else if(s.state==="idle"&&s.last_exit!==null&&s.last_exit!==undefined){
  meta=s.last_exit===0?"Last run finished normally.":`Last run ended with an error (code ${s.last_exit}). See the log.`;}
 $("meta").textContent=meta;
 const log=$("log"),near=log.scrollTop+log.clientHeight>=log.scrollHeight-40;
 log.textContent=s.log||"(no log yet)";if(near)log.scrollTop=log.scrollHeight;
 const ul=$("recs");ul.innerHTML="";
 if(!s.recordings.length){const li=document.createElement("li");
  li.innerHTML='<span style="color:var(--muted)">None yet</span>';ul.appendChild(li);}
 s.recordings.forEach(r=>{const li=document.createElement("li"),a=document.createElement("a"),sp=document.createElement("span");
  a.href="/rec/"+encodeURIComponent(r.name);a.textContent=r.name;a.setAttribute("download",r.name);
  sp.textContent=r.mb+" MB";sp.style.color="var(--muted)";li.append(a,sp);ul.appendChild(li);});
}
async function refresh(){try{const r=await fetch("/api/status");render(await r.json());}catch(e){say("Panel not reachable",true);}}
$("start").onclick=async()=>{const c=cfg();
 if(c.start_at&&!confirm("This will NOT start now. It is set to start at "+c.start_at+" (tomorrow if that time has passed). Continue?"))return;
 save();say("");const r=await post("/api/start",c);say(r.ok?r.message:r.error,!r.ok);refresh();};
$("clear_time").onclick=()=>{$("start_at").value="";};
$("stop").onclick=async()=>{const r=await post("/api/stop");say(r.message);refresh();};
$("login").onclick=async()=>{const r=await post("/api/login");say(r.ok?r.message:r.error,!r.ok);refresh();};
$("quit").onclick=async()=>{if(!confirm("Stop the bot and close this panel?"))return;
 await post("/api/quit");document.body.innerHTML='<main><h1>Panel closed</h1><p class="sub">You can close this tab.</p></main>';};
[...fields,...boxes].forEach(id=>$(id).addEventListener("change",save));
load();refresh();setInterval(refresh,2000);
</script></body></html>
"""


class Handler(BaseHTTPRequestHandler):
    server_version = "BotPanel/1.0"

    def log_message(self, *args):
        pass

    # ---- plumbing
    def _send(self, code, body, ctype="application/json", extra=None):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj))

    def _allowed(self):
        if not CFG["remote"]:
            host = self.headers.get("Host", "").rsplit(":", 1)[0].strip("[]")
            if host not in ("127.0.0.1", "localhost"):       # blocks DNS-rebinding tricks
                self._json(dict(ok=False, error="Forbidden"), 403)
                return False
        if CFG["password"]:
            hdr = self.headers.get("Authorization", "")
            ok = False
            if hdr.startswith("Basic "):
                try:
                    pw = base64.b64decode(hdr[6:]).decode("utf-8").partition(":")[2]
                    ok = hmac.compare_digest(pw, CFG["password"])
                except Exception:
                    ok = False
            if not ok:
                self._send(401, "Password required", "text/plain",
                           {"WWW-Authenticate": 'Basic realm="Excel Bot Panel"'})
                return False
        return True

    # ---- routes
    def do_GET(self):
        if not self._allowed():
            return
        path = self.path.split("?")[0]
        if path == "/":
            self._send(200, PAGE, "text/html; charset=utf-8")
        elif path == "/api/status":
            self._json(RUNNER.status())
        elif path.startswith("/rec/"):
            self._serve_recording(path[5:])
        else:
            self._json(dict(ok=False, error="Not found"), 404)

    def _serve_recording(self, raw):
        from urllib.parse import unquote
        name = unquote(raw)
        f = REC_DIR / name
        if "/" in name or "\\" in name or not name.endswith(".webm") or not f.is_file():
            self._json(dict(ok=False, error="Not found"), 404)
            return
        try:
            self.send_response(200)
            self.send_header("Content-Type", "video/webm")
            self.send_header("Content-Length", str(f.stat().st_size))
            self.send_header("Content-Disposition", f'attachment; filename="{name}"')
            self.end_headers()
            with open(f, "rb") as fh:
                while chunk := fh.read(1 << 20):
                    self.wfile.write(chunk)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def do_POST(self):
        if not self._allowed():
            return
        if self.headers.get("X-Panel") != "1":              # blocks cross-site form posts
            self._json(dict(ok=False, error="Forbidden"), 403)
            return
        try:
            n = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(min(n, 10000)) or b"{}")
        except (ValueError, json.JSONDecodeError):
            self._json(dict(ok=False, error="Bad request"), 400)
            return
        path = self.path.split("?")[0]
        try:
            if path == "/api/start":
                self._json(RUNNER.start(body))
            elif path == "/api/stop":
                self._json(RUNNER.stop())
            elif path == "/api/login":
                self._json(RUNNER.login())
            elif path == "/api/quit":
                self._json(dict(ok=True))
                threading.Thread(target=self._quit, daemon=True).start()
            else:
                self._json(dict(ok=False, error="Not found"), 404)
        except (ValueError, TypeError) as e:
            self._json(dict(ok=False, error=f"Invalid setting: {e}"), 400)

    @staticmethod
    def _quit():
        RUNNER.stop()
        proc = RUNNER.proc
        if proc is not None:
            try:
                proc.wait(timeout=30)
            except subprocess.TimeoutExpired:
                proc.kill()
        os._exit(0)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--password", default="")
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    CFG["remote"] = a.host not in ("127.0.0.1", "localhost")
    CFG["password"] = a.password
    if CFG["remote"] and not a.password:
        raise SystemExit("Listening on a network address needs --password.")
    url = f"http://127.0.0.1:{a.port}"
    try:
        server = ThreadingHTTPServer((a.host, a.port), Handler)
    except OSError:                                         # port busy: panel is probably already running
        print(f"Could not start: port {a.port} is already in use. If the panel is already running, "
              f"open {url} in your browser.", flush=True)
        if not a.no_browser:
            webbrowser.open(url)
        return
    print(f"Excel Bot Panel running at {url}  (Ctrl+C to quit)", flush=True)
    if not a.no_browser:
        threading.Timer(0.8, webbrowser.open, (url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        RUNNER.stop()


if __name__ == "__main__":
    main()