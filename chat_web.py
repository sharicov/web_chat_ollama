"""Web UI for the Ollama + office-tools chat. Run:  python chat_web.py
Env: MODEL, CTX (context size, default 32768), PORT (8000), HOST (0.0.0.0), FILES_DIR, CHAT_DIR, CHAT_TOKEN."""
import base64, datetime, io, json, os, queue, re, secrets, socket, threading, time, uuid
from pathlib import Path

import ollama, qrcode
from flask import Flask, Response, jsonify, redirect, request, send_from_directory
from PIL import Image, ImageOps

import tools_office as T

HERE = Path(__file__).parent
DEFAULT_MODEL = T.MODEL
TOKEN = os.environ.get("CHAT_TOKEN", "")
IMG = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}
INLINE = IMG | {".pdf"}                       # everything else is served as a download only
WEB_TOOLS = {"web_search", "fetch_page"}
DATA = Path(os.environ.get("CHAT_DIR", Path.home() / ".local" / "share" / "chat_web"))
CHATS_DIR = DATA / "chats"
CHATS_DIR.mkdir(parents=True, exist_ok=True)
GROUPS_F = DATA / "groups.json"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024
LOCK = threading.RLock()
CH, GROUPS, RUNS = {}, [], {}                  # chats by id, chat groups, last run per chat


# ---------- access ----------
LOGIN = """<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Local chat</title><body style="font:16px system-ui;max-width:22rem;margin:20vh auto;padding:1rem">
<h2>Access token</h2><form method="post" action="/login"><input name="token" type="password" autofocus
style="width:100%;padding:.6rem;font:inherit;margin:.5rem 0" placeholder="Token"><button style="padding:.5rem 1rem;font:inherit">Open</button></form>
<p style="color:#667085">Or open the link printed in the terminal (it ends with ?token=...).</p>"""

def _token_ok(t: str) -> bool:
    return secrets.compare_digest(t or "", TOKEN)

@app.before_request
def _auth():
    if TOKEN and request.path != "/login":
        t = request.args.get("token") or request.cookies.get("token") or request.headers.get("X-Token") or ""
        if not _token_ok(t):
            if request.path == "/" or request.accept_mimetypes.accept_html:
                return Response(LOGIN, 401, mimetype="text/html")
            return jsonify(error="unauthorized: missing or wrong token"), 401

@app.post("/login")
def login():
    if TOKEN and not _token_ok(request.form.get("token", "")):
        return Response(LOGIN, 401, mimetype="text/html")
    r = redirect("/")
    if TOKEN:
        r.set_cookie("token", TOKEN, max_age=365 * 86400, httponly=True, samesite="Lax")
    return r

@app.after_request
def _after(r):
    r.headers["X-Content-Type-Options"] = "nosniff"
    if TOKEN and _token_ok(request.args.get("token", "")) and request.args.get("token"):
        r.set_cookie("token", TOKEN, max_age=365 * 86400, httponly=True, samesite="Lax")
    return r


# ---------- storage: one small json per chat (+ one for its messages), groups in groups.json ----------
META = ("id", "title", "group", "pinned", "created", "updated", "paused", "running", "auto", "ui")

def _write(path: Path, obj):
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)

def save_meta(c):
    with LOCK:
        _write(CHATS_DIR / f"{c['id']}.json", {k: c.get(k) for k in META})

def save_msgs(c):
    if c.get("m") is None:
        return
    raw = [dict(x, images=[base64.b64encode(i).decode() for i in x["images"]]) if x.get("images") else x
           for x in list(c["m"])]
    with LOCK:
        _write(CHATS_DIR / f"{c['id']}.msgs.json", raw)

def msgs(c) -> list:
    if c.get("m") is None:
        try:
            raw = json.loads((CHATS_DIR / f"{c['id']}.msgs.json").read_text(encoding="utf-8"))
        except Exception:
            raw = [{"role": "system", "content": T.SYSTEM}]
        for x in raw:
            if x.get("images"):
                x["images"] = [base64.b64decode(i) for i in x["images"]]
        c["m"] = raw
    return c["m"]

def save_groups():
    with LOCK:
        _write(GROUPS_F, GROUPS)

def load_all():
    for f in CHATS_DIR.glob("*.json"):
        if f.name.endswith(".msgs.json"):
            continue
        try:
            c = json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            continue
        c["m"] = None
        c.setdefault("ui", [])
        if c.get("running"):                   # the server stopped mid-turn: offer Resume
            c["running"], c["paused"] = False, True
            c["ui"].append({"role": "assistant", "text": "", "paused": True})
            save_meta(c)
        CH[c["id"]] = c
    try:
        GROUPS[:] = json.loads(GROUPS_F.read_text(encoding="utf-8"))
    except Exception:
        pass

def new_chat(group=None) -> dict:
    now = time.time()
    c = {"id": uuid.uuid4().hex[:12], "title": "New chat", "group": group, "pinned": False, "created": now,
         "updated": now, "paused": False, "running": False, "auto": True, "ui": [],
         "m": [{"role": "system", "content": T.SYSTEM}]}
    with LOCK:
        CH[c["id"]] = c
    save_meta(c)
    save_msgs(c)
    return c

def pub(c) -> dict:
    r = RUNS.get(c["id"])
    return {"id": c["id"], "title": c["title"], "group": c.get("group"), "pinned": bool(c.get("pinned")),
            "updated": c["updated"], "paused": bool(c.get("paused")), "busy": bool(r and not r.done)}


# ---------- helpers ----------
def ev(**d) -> str:
    return json.dumps(d, ensure_ascii=False) + "\n"

def safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", Path(name or "").name).strip(" .") or "file"

def unique(name: str, base: Path = None) -> Path:
    base = base or T.BASE
    p, i = base / name, 1
    while p.exists():
        p = base / f"{Path(name).stem}_{i}{Path(name).suffix}"
        i += 1
    return p

def img_bytes(p: Path) -> bytes:
    im = ImageOps.exif_transpose(Image.open(p)).convert("RGB")   # fix phone rotation
    im.thumbnail((1536, 1536))
    b = io.BytesIO()
    im.save(b, "JPEG", quality=85)
    return b.getvalue()

def trim_old_tool_output(m: list):
    for x in m[:-4]:
        if x.get("role") == "tool" and len(x["content"]) > 300:
            x["content"] = x["content"][:300] + " ...[trimmed]"

def system_prompt(P: dict) -> str:
    s = T.SYSTEM + " Today is " + datetime.date.today().strftime("%A, %d %B %Y") + "."
    s += (" Web search is enabled." if P["web"] else
          " Web access is DISABLED by the user: do not search or open pages; answer from your own knowledge "
          "and say so when current information would be needed.")
    s += (" Read-only mode is ON: you can only create or change files inside the 'output' folder (copy_file an "
          "item into 'output' to edit a copy); copying, moving and deleting outside 'output' is blocked until the "
          "user turns Read-only off." if P["ro"] else
          " Read-only mode is OFF: you may copy, move, rename and delete files and folders. Never delete or "
          "overwrite anything the user did not clearly ask for, and say exactly what you will delete.")
    return s

def unload(model: str):                        # free the GPU/RAM after a pause
    try:
        ollama.chat(model=model, messages=[], keep_alive=0)
    except Exception:
        pass


# ---------- background runs: a turn keeps going when the browser tab is closed or another chat is opened ----------
class Run:
    def __init__(self):
        self.events, self.done, self.stop, self.ui_len = [], False, None, None
        self.cond = threading.Condition()
    def push(self, line: str):
        with self.cond:
            self.events.append(line)
            self.cond.notify_all()
    def finish(self):
        with self.cond:
            self.done = True
            self.cond.notify_all()

def run_tool(run: Run, name: str, args: dict, P: dict):
    """Run a tool in a worker thread; stream its progress; stop quickly when the run is stopped or paused."""
    q, cancel, res = queue.Queue(), threading.Event(), {}
    def work():
        T.ctx.emit, T.ctx.cancel = q.put, cancel
        T.ctx.readonly, T.ctx.model, T.ctx.num_ctx = P["ro"], P["model"], P["ctx"]
        try:
            res["out"] = T.TOOLS[name](**args)
        except Exception as e:
            res["out"] = f"Tool error: {e}"
        q.put(None)
    threading.Thread(target=work, daemon=True).start()
    while True:
        if run.stop:
            cancel.set()
            return ""
        try:
            e = q.get(timeout=0.4)
        except queue.Empty:
            continue
        if e is None:
            break
        yield ev(**e)
    return res["out"]

def turn(c: dict, run: Run, P: dict):
    m, ui, model = msgs(c), c["ui"], P["model"]
    m[0] = {"role": "system", "content": system_prompt(P)}
    if P["resume"]:
        if ui and ui[-1].get("paused"):
            ui.pop()
        base_m, base_ui = len(m), len(ui)
    else:
        imgs, notes, names = [], [], []
        for n in P["atts"]:
            try:
                p = T._raw(n)
            except ValueError:
                continue
            if not p.is_file():
                continue
            rel = T._rel(p)
            names.append(rel)
            if p.suffix.lower() in IMG:
                try:
                    imgs.append(img_bytes(p))
                    notes.append(f"{rel} (photo, shown to you)")
                    continue
                except Exception:
                    pass
            notes.append(rel)
        text = P["text"]
        um = {"role": "user", "content": text + (f"\n\n[Attached, saved in the working folder: {', '.join(notes)}]" if notes else "")}
        if imgs:                                 # keep images only for the newest photo message
            for x in m:
                x.pop("images", None)
            um["images"] = imgs
        base_m, base_ui = len(m), len(ui)
        m.append(um)
        ui.append({"role": "user", "text": text, "files": names})
        if c.get("auto"):
            c["title"], c["auto"] = (text or (names[0] if names else "") or "New chat")[:48].strip(), False
    run.ui_len = len(ui)
    c.update(running=True, paused=False, updated=time.time())
    save_meta(c)
    save_msgs(c)

    tools = [f for n, f in T.TOOLS.items() if P["web"] or n not in WEB_TOOLS]
    shown, step = "", len(m)
    try:
        for _ in range(24):
            if run.stop:
                break
            trim_old_tool_output(m)
            step = len(m)
            yield ev(t="status", text="model working...")
            txt, calls = "", []
            stream = ollama.chat(model=model, messages=m, tools=tools, think=P["think"], stream=True,
                                 options={"num_ctx": P["ctx"]})
            try:
                for ch in stream:
                    if run.stop:
                        break
                    mm = ch.message
                    if mm.thinking:
                        yield ev(t="think", text=mm.thinking)
                    if mm.content:
                        txt += mm.content
                        yield ev(t="token", text=mm.content)
                    calls += mm.tool_calls or []
            finally:
                stream.close()
            shown = txt
            if run.stop:
                break
            am = {"role": "assistant", "content": txt}
            if calls:
                am["tool_calls"] = [{"function": {"name": x.function.name,
                                                  "arguments": dict(x.function.arguments)}} for x in calls]
            m.append(am)
            if not calls:
                ui.append({"role": "assistant", "text": txt})
                break
            for x in calls:
                name, args = x.function.name, dict(x.function.arguments)
                yield ev(t="tool", name=name, args=args)
                if name in WEB_TOOLS and not P["web"]:
                    out = "Web access is disabled by the user."
                else:
                    out = yield from run_tool(run, name, args, P)
                if run.stop:
                    break
                yield ev(t="tool_done", name=name, result=str(out)[:2500])
                m.append({"role": "tool", "tool_name": name, "content": str(out)})
            if run.stop:
                break
            save_msgs(c)
        else:
            yield ev(t="status", text="stopped: too many steps")
        if run.stop:
            del m[step:]                         # drop the unfinished step; finished steps stay
            if run.stop == "pause":
                c["paused"] = True
                ui.append({"role": "assistant", "text": shown, "paused": True})
                yield ev(t="paused")
            else:
                if shown.strip():
                    m.append({"role": "assistant", "content": shown})
                ui.append({"role": "assistant", "text": (shown + "\n\n" if shown.strip() else "") + "*(stopped)*"})
                yield ev(t="stopped")
        else:
            yield ev(t="done")
    except Exception as e:
        del m[base_m:]
        del ui[base_ui:]
        if P["resume"]:
            c["paused"] = True
            ui.append({"role": "assistant", "text": "", "paused": True})
        hint = " (this model may not accept images: pick a vision model)" if "image" in str(e).lower() else ""
        yield ev(t="error", text=f"{e}{hint}")
    finally:
        c.update(running=False, updated=time.time())
        save_meta(c)
        save_msgs(c)
        if run.stop == "pause":
            threading.Thread(target=unload, args=(model,), daemon=True).start()

def execute(c: dict, run: Run, P: dict):
    try:
        for line in turn(c, run, P):
            run.push(line)
    except Exception as e:
        run.push(ev(t="error", text=str(e)))
    finally:
        c["running"] = False
        run.finish()

def params(d: dict) -> dict:
    nctx = max(2048, min(int(d.get("ctx") or T.CTX), 1048576))
    return {"model": d.get("model") or DEFAULT_MODEL, "think": bool(d.get("think")),
            "web": d.get("web", True) is not False, "ro": d.get("readonly", True) is not False,
            "ctx": nctx, "text": (d.get("text") or "").strip(), "atts": d.get("attachments") or [],
            "resume": bool(d.get("resume"))}


# ---------- routes: chat ----------
@app.get("/")
def index():
    return Response((HERE / "index.html").read_text(encoding="utf-8"), mimetype="text/html")

@app.post("/api/chat")
def chat():
    d = request.get_json(force=True)
    c = CH.get(d.get("sid"))
    if not c:
        return jsonify(error="unknown chat"), 404
    P = params(d)
    with LOCK:
        r = RUNS.get(c["id"])
        if r and not r.done:
            return jsonify(error="This chat is still busy."), 409
        if P["resume"] and not c.get("paused"):
            return jsonify(error="Nothing to resume."), 400
        if not P["resume"] and not (P["text"] or P["atts"]):
            return jsonify(error="Empty message."), 400
        run = RUNS[c["id"]] = Run()
    threading.Thread(target=execute, args=(c, run, P), daemon=True).start()
    return jsonify(ok=True)

@app.post("/api/stop")
def stop():
    d = request.get_json(force=True)
    r = RUNS.get(d.get("sid"))
    if r and not r.done:
        r.stop = "pause" if d.get("mode") == "pause" else "stop"
    return jsonify(ok=True)

@app.get("/api/stream")
def stream():
    run, i = RUNS.get(request.args.get("sid")), int(request.args.get("from", 0))
    def gen():
        nonlocal i
        while run:
            with run.cond:
                if i >= len(run.events) and not run.done:
                    run.cond.wait(timeout=15)
                chunk = run.events[i:]
                i += len(chunk)
                finished = run.done and i >= len(run.events)
            yield from chunk
            if finished:
                return
            if not chunk:
                yield ev(t="ping")
    return Response(gen(), mimetype="application/x-ndjson",
                    headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})

@app.get("/api/history")
def history():
    c = CH.get(request.args.get("sid"))
    if not c:
        return jsonify(error="unknown chat"), 404
    r = RUNS.get(c["id"])
    running = bool(r and not r.done)
    n = r.ui_len if running and r.ui_len is not None else len(c["ui"])
    return jsonify(ui=c["ui"][:n], title=c["title"], paused=bool(c.get("paused")), running=running)

@app.get("/api/models")
def models():
    try:
        names = sorted(x.model for x in ollama.list().models)
    except Exception:
        names = []
    return jsonify(models=names, ctx=T.CTX,
                   default=DEFAULT_MODEL if DEFAULT_MODEL in names or not names else names[0])


# ---------- routes: chat list, groups, search ----------
@app.get("/api/chats")
def chats():
    return jsonify(chats=[pub(c) for c in CH.values()], groups=GROUPS)

@app.post("/api/chats")
def chats_new():
    g = (request.get_json(silent=True) or {}).get("group")
    return jsonify(pub(new_chat(g if any(x["id"] == g for x in GROUPS) else None)))

@app.patch("/api/chats/<cid>")
def chats_patch(cid):
    c, d = CH.get(cid), request.get_json(force=True)
    if not c:
        return jsonify(error="unknown chat"), 404
    if isinstance(d.get("title"), str) and d["title"].strip():
        c["title"], c["auto"] = d["title"].strip()[:120], False
    if "group" in d:
        c["group"] = d["group"] if any(x["id"] == d["group"] for x in GROUPS) else None
    if "pinned" in d:
        c["pinned"] = bool(d["pinned"])
    save_meta(c)
    return jsonify(pub(c))

@app.delete("/api/chats/<cid>")
def chats_del(cid):
    c = CH.pop(cid, None)
    r = RUNS.pop(cid, None)
    if r and not r.done:
        r.stop = "stop"
    for suffix in (".json", ".msgs.json"):
        (CHATS_DIR / f"{cid}{suffix}").unlink(missing_ok=True)
    return jsonify(ok=bool(c))

@app.post("/api/groups")
def groups_new():
    name = ((request.get_json(force=True) or {}).get("name") or "").strip()[:80]
    if not name:
        return jsonify(error="name required"), 400
    g = {"id": uuid.uuid4().hex[:8], "name": name, "pinned": False}
    GROUPS.append(g)
    save_groups()
    return jsonify(g)

@app.patch("/api/groups/<gid>")
def groups_patch(gid):
    g, d = next((x for x in GROUPS if x["id"] == gid), None), request.get_json(force=True)
    if not g:
        return jsonify(error="unknown group"), 404
    if isinstance(d.get("name"), str) and d["name"].strip():
        g["name"] = d["name"].strip()[:80]
    if "pinned" in d:
        g["pinned"] = bool(d["pinned"])
    save_groups()
    return jsonify(g)

@app.delete("/api/groups/<gid>")
def groups_del(gid):
    GROUPS[:] = [x for x in GROUPS if x["id"] != gid]
    for c in CH.values():                      # chats of a deleted group are kept, ungrouped
        if c.get("group") == gid:
            c["group"] = None
            save_meta(c)
    save_groups()
    return jsonify(ok=True)

@app.get("/api/search")
def search():
    q = (request.args.get("q") or "").strip().casefold()
    out = []
    if len(q) >= 2:
        for c in sorted(CH.values(), key=lambda c: -c["updated"]):
            if q in c["title"].casefold():
                out.append({"chat": c["id"], "title": c["title"], "group": c.get("group"), "i": -1,
                            "role": "title", "snip": c["title"]})
            for i, mm in enumerate(c["ui"]):
                t = mm.get("text") or ""
                k = t.casefold().find(q)
                if k >= 0:
                    out.append({"chat": c["id"], "title": c["title"], "group": c.get("group"), "i": i,
                                "role": mm["role"], "snip": t[max(0, k - 50): k + len(q) + 90].replace("\n", " ")})
            if len(out) >= 200:
                break
    return jsonify(out[:200])


# ---------- routes: files ----------
@app.post("/api/upload")
def upload():
    out = []
    try:
        d = T._p(request.form.get("dir", "")) if request.form.get("dir", "").strip("/ .") else T.BASE
    except ValueError:
        return jsonify(error="bad folder"), 400
    d.mkdir(parents=True, exist_ok=True)
    for f in request.files.getlist("files"):
        p = unique(safe(f.filename), d)
        f.save(p)
        out.append({"name": T._rel(p), "size": p.stat().st_size})
    return jsonify(out)

@app.get("/api/files")
def files():
    d = request.args.get("dir", "").strip("/ .")
    try:
        p = T._p(d) if d else T.BASE
    except ValueError:
        return jsonify(error="bad folder"), 400
    if not p.is_dir():
        return jsonify(error="folder not found"), 404
    dirs, fs = [], []
    for x in sorted(p.iterdir(), key=lambda x: x.name.lower()):
        try:
            if x.is_dir():
                dirs.append({"name": x.name, "path": T._rel(x)})
            elif x.is_file():
                st = x.stat()
                fs.append({"name": x.name, "path": T._rel(x), "size": st.st_size, "mtime": st.st_mtime,
                           "image": x.suffix.lower() in IMG})
        except OSError:
            pass
    fs.sort(key=lambda f: -f["mtime"])
    return jsonify(dir=d, dirs=dirs, files=fs)

@app.get("/files/<path:name>")
def get_file(name):
    dl = request.args.get("dl") == "1" or Path(name).suffix.lower() not in INLINE
    return send_from_directory(T.BASE, name, as_attachment=dl)

@app.delete("/api/files/<path:name>")
def del_file(name):
    try:
        T._p(name).unlink(missing_ok=True)
    except (ValueError, OSError) as e:
        return jsonify(error=str(e)), 400
    return jsonify(ok=True)


def lan_ip() -> str:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("10.255.255.255", 1))     # no packet is sent
        return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        s.close()


load_all()

if __name__ == "__main__":
    host, port = os.environ.get("HOST", "0.0.0.0"), int(os.environ.get("PORT", 8000))
    q_tok = f"?token={TOKEN}" if TOKEN else ""
    url = f"http://{lan_ip()}:{port}/" + q_tok
    print(f"Model: {DEFAULT_MODEL} | context: {T.CTX} | files: {T.BASE} (new files go to {T.OUTDIR})")
    print(f"Chats saved in: {CHATS_DIR}\n{T.ocr_status()}\nThis PC:  http://127.0.0.1:{port}/{q_tok}\nPhone/LAN: {url}   (scan the QR code)")
    if not TOKEN:
        print("WARNING: no CHAT_TOKEN set: anyone on your network can use the chat and your files.")
    q = qrcode.QRCode(border=1)
    q.add_data(url)
    q.print_ascii(invert=True)
    app.run(host=host, port=port, threaded=True)
