"""Hamber.host in one file.

    python app.py                   start, then open http://localhost:5000
    python app.py --build-sandbox   (needs Docker) lock every user's Python app in its own box

Without Docker, only the first account created can run Python apps, with NO isolation.
Folders: templates/ (pages), static/ (style, script, images), data/ (created on first run).
"""
import importlib.util
import subprocess
import sys

NEEDED = {"flask": "flask>=3.0", "openpyxl": "openpyxl>=3.1", "waitress": "waitress>=3.0", "segno": "segno>=1.6"}
missing = [package for module, package in NEEDED.items() if not importlib.util.find_spec(module)]
if missing:
    print("Installing:", ", ".join(missing))
    subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])

import atexit
import base64
import hashlib
import http.client
import io
import json
import os
import re
import secrets
import shutil
import signal
import socket
import stat
import tempfile
import threading
import time
import uuid
import zipfile
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from datetime import datetime
from functools import wraps
from pathlib import Path
from pathlib import Path, PurePosixPath

import segno
from flask import (Flask, Response, abort, flash, g, redirect, render_template, request,
                   send_file, send_from_directory, session, url_for)
from openpyxl import Workbook, load_workbook
from werkzeug.security import check_password_hash, generate_password_hash



# ==============================================================================
# EXCEL DATABASE
# ==============================================================================
SCHEMA = {
    "users": ["id", "email", "password_hash", "created"],
    "sites": ["name", "user_id", "created", "updated", "paused", "lock", "kind"],
    "activity": ["user_id", "time", "text"],
}


class ExcelDB:
    def __init__(self, path):
        self.path = Path(path)
        self.lock = threading.RLock()
        self.data = {t: [] for t in SCHEMA}
        if self.path.exists():
            wb = load_workbook(self.path)
            for table, cols in SCHEMA.items():
                if table not in wb.sheetnames:  # file from an older version
                    continue
                rows = wb[table].iter_rows(values_only=True)
                header = next(rows)
                for row in rows:
                    old = dict(zip(header, row))
                    self.data[table].append({c: "" if old.get(c) is None else str(old[c]) for c in cols})
        else:
            self._save()

    def _save(self):
        wb = Workbook()
        wb.remove(wb.active)
        for table, cols in SCHEMA.items():
            ws = wb.create_sheet(table)
            ws.append(cols)
            for row in self.data[table]:
                ws.append([row.get(c, "") for c in cols])
            for i in range(len(cols)):
                ws.column_dimensions["ABCDEFGHIJKL"[i]].width = 24
        tmp = self.path.with_suffix(".tmp.xlsx")
        wb.save(tmp)
        os.replace(tmp, self.path)

    def find(self, table, **match):
        with self.lock:
            return [dict(r) for r in self.data[table] if all(r[k] == v for k, v in match.items())]

    def one(self, table, **match):
        rows = self.find(table, **match)
        return rows[0] if rows else None

    def insert(self, table, row):
        with self.lock:
            self.data[table].append({c: row.get(c, "") for c in SCHEMA[table]})
            self._save()

    def update(self, table, match, changes):
        with self.lock:
            for r in self.data[table]:
                if all(r[k] == v for k, v in match.items()):
                    r.update(changes)
            self._save()

    def delete(self, table, **match):
        with self.lock:
            self.data[table] = [r for r in self.data[table] if not all(r[k] == v for k, v in match.items())]
            self._save()

# ==============================================================================
# VISITS, HISTORY, STARTER TEMPLATES
# ==============================================================================
class Stats:
    """Page views per site per day. No visitor details are stored."""

    def __init__(self, path):
        self.path, self.lock, self.saved = Path(path), threading.RLock(), 0
        try:
            self.data = json.loads(self.path.read_text())
        except (OSError, ValueError):
            self.data = {}
        atexit.register(self.save)

    def hit(self, name):
        with self.lock:
            days = self.data.setdefault(name, {})
            today = date.today().isoformat()
            days[today] = days.get(today, 0) + 1
            if time.time() - self.saved > 5:
                self.save()

    def save(self):
        with self.lock:
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps(self.data))
            os.replace(tmp, self.path)
            self.saved = time.time()

    def total(self, name):
        with self.lock:
            return sum(self.data.get(name, {}).values())

    def last(self, name, n):
        with self.lock:
            days = self.data.get(name, {})
            dates = (date.today() - timedelta(i) for i in range(n - 1, -1, -1))
            return [(d.strftime("%d %b"), days.get(d.isoformat(), 0)) for d in dates]

    def rename(self, old, new):
        with self.lock:
            self.data[new] = self.data.pop(old, {})
            self.save()

    def forget(self, name):
        with self.lock:
            self.data.pop(name, None)
            self.save()


class History:
    """Keeps the last KEEP versions of each site."""
    KEEP = 5

    def __init__(self, root):
        self.root = Path(root)

    def snapshot(self, name, source):
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f") + "-" + uuid.uuid4().hex[:4]
        shutil.copytree(source, self.root / name / stamp)
        # prune() is separate so a restore can finish reading its source first

    def prune(self, name):
        for old in self._all(name)[self.KEEP:]:
            shutil.rmtree(old, ignore_errors=True)

    def _all(self, name):
        folder = self.root / name
        return sorted(folder.iterdir(), reverse=True) if folder.is_dir() else []

    def list(self, name):
        out = []
        for v in self._all(name)[:self.KEEP]:
            when = datetime.strptime(v.name[:15], "%Y%m%d-%H%M%S").strftime("%d %b %Y, %H:%M:%S")
            out.append(dict(id=v.name, when=when, files=sum(p.is_file() for p in v.rglob("*"))))
        return out

    def folder(self, name, version):
        return next((v for v in self._all(name) if v.name == version), None)

    def rename(self, old, new):
        shutil.rmtree(self.root / new, ignore_errors=True)
        if (self.root / old).is_dir():
            (self.root / old).rename(self.root / new)

    def forget(self, name):
        shutil.rmtree(self.root / name, ignore_errors=True)


def _page(title, body, extra=""):
    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<link rel="icon" href="favicon.png">
<style>
  body {{ margin: 0; min-height: 100vh; display: grid; place-content: center; text-align: center;
         padding: 24px; font-family: system-ui, sans-serif; color: #fff;
         background: linear-gradient(135deg, #0f172a, #1d4ed8); }}
  h1 {{ font-size: clamp(36px, 9vw, 72px); margin: 0 0 8px; }}
  a {{ display: block; margin: 10px auto; padding: 14px; width: min(320px, 80vw); color: #fff;
      border: 1px solid #ffffff66; border-radius: 40px; text-decoration: none; }}
  a:hover {{ background: #ffffff22; }}
  .logo {{ width: min(170px, 45vw); filter: drop-shadow(0 0 30px #60a5faaa); animation: float 4s ease-in-out infinite; }}
  .made {{ opacity: .6; font-size: 13px; margin-top: 32px; }}
  @keyframes float {{ 50% {{ transform: translateY(-10px); }} }}
  @media (prefers-reduced-motion: reduce) {{ .logo {{ animation: none; }} }}
  {extra}
</style>
</head>
<body>
<main>
<img class="logo" src="hammer.png" alt="Hammer logo">
{body}
<p class="made">Made with Hamber.host</p>
</main>
</body>
</html>
"""


FLASK_STARTER = """from datetime import datetime

from flask import Flask, request

app = Flask(__name__)


@app.route("/", methods=["GET", "POST"])
def home():
    name = request.form.get("name", "friend")
    return f'''<link rel="icon" href="/static/favicon.png">
    <img src="/static/hammer.png" alt="Hammer logo" width="160">
    <h1>Hello {name.replace("<", "&lt;")}!</h1>
    <p>Python is running. Server time: {datetime.now():%H:%M:%S}</p>
    <form method="post"><input name="name" placeholder="Your name"> <button>Greet</button></form>'''
"""

TEMPLATES = {
    "portfolio": ("Portfolio", _page("{name} | Portfolio",
        "<h1>Hi, I am {name}</h1>\n<p>I build things for the web.</p>\n<a href='#'>My projects</a>\n<a href='#'>Contact me</a>")),
    "links": ("Link page", _page("{name} | Links",
        "<h1>@{name}</h1>\n<a href='#'>YouTube</a>\n<a href='#'>Instagram</a>\n<a href='#'>GitHub</a>")),
    "soon": ("Coming soon", _page("{name} | Coming soon",
        "<h1>Coming soon</h1>\n<p>{name} is being forged.</p>")),
}

# ==============================================================================
# PYTHON APP RUNNER
# ==============================================================================
SERVE_PY = r'''"""Starts a user's app.py. Runs inside the sandbox (or locally in PY_APPS=local mode)."""
import os
import sys

import flask
from waitress import serve

sys.path.insert(0, os.getcwd())
flask.Flask.run = lambda *a, **k: None  # a user's app.run() must not take over

import app as user_module  # noqa: E402

application = getattr(user_module, "app", None) or getattr(user_module, "application", None)
if not callable(application):
    sys.exit("app.py must define a variable called 'app', for example: app = Flask(__name__)")
serve(application, host=os.environ.get("HAMBER_BIND", "127.0.0.1"), port=int(os.environ["PORT"]))
'''

SANDBOX_LIBRARIES = ['flask', 'waitress', 'flask-cors', 'flask-sqlalchemy', 'flask-login', 'flask-wtf', 'sqlalchemy', 'requests', 'httpx', 'beautifulsoup4', 'numpy', 'pandas', 'matplotlib', 'pillow', 'openpyxl', 'python-dotenv', 'pyjwt', 'markdown', 'qrcode']


def build_sandbox():
    with tempfile.TemporaryDirectory() as folder:
        recipe = "FROM python:3.12-slim\nRUN pip install --no-cache-dir " + " ".join(SANDBOX_LIBRARIES) + "\n"
        Path(folder, "Dockerfile").write_text(recipe)
        subprocess.check_call(["docker", "build", "-t", IMAGE, folder])


IMAGE = os.environ.get("PY_IMAGE", "hamber-python")
MEMORY = os.environ.get("APP_MEMORY", "512m")
CPUS = os.environ.get("APP_CPUS", "1")
IDLE = 15 * 60


class RunError(Exception):
    pass


def detect():
    mode = os.environ.get("PY_APPS", "").lower()
    if mode in ("", "docker") and shutil.which("docker"):
        if subprocess.run(["docker", "image", "inspect", IMAGE], capture_output=True).returncode == 0:
            return "docker"
    public = (os.environ.get("HTTPS") == "1" or os.environ.get("BASE_DOMAIN")
              or os.environ.get("BIND", "127.0.0.1") != "127.0.0.1")
    return "local" if mode in ("", "local") and not public else "off"


class Runner:
    def __init__(self, logs):
        self.logs = Path(logs)
        self.logs.mkdir(parents=True, exist_ok=True)
        self.mode = detect()
        self.apps, self.locks, self.guard = {}, {}, threading.Lock()
        self.serve = (self.logs.parent / "serve.py").resolve()  # helper that starts user apps
        self.serve.write_text(SERVE_PY, encoding="utf-8")
        atexit.register(self.stop_all)
        if threading.current_thread() is threading.main_thread():
            signal.signal(signal.SIGTERM, lambda *a: sys.exit(0))  # also clean up when killed
        threading.Thread(target=self._reap, daemon=True).start()

    def _lock(self, name):
        with self.guard:
            return self.locks.setdefault(name, threading.RLock())

    def log_path(self, name):
        return self.logs / f"{name}.log"

    def port(self, name, folder):
        """Return the port of the running app, starting it if needed."""
        if self.mode == "off":
            raise RunError("Python apps are not enabled on this server.")
        with self._lock(name):
            running = self.apps.get(name)
            if running and running["proc"].poll() is None:
                running["used"] = time.time()
                return running["port"]
            self.stop(name)
            return self._start(name, Path(folder).resolve())

    def _start(self, name, folder):
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            port = s.getsockname()[1]
        if self.mode == "docker":
            box = f"hamber-app-{name}"
            subprocess.run(["docker", "rm", "-f", box], capture_output=True)
            user = ["--user", f"{os.getuid()}:{os.getgid()}"] if hasattr(os, "getuid") else []
            cmd = ["docker", "run", "--rm", "--name", box, "-p", f"127.0.0.1:{port}:8000",
                   "-v", f"{folder}:/site", "-v", f"{self.serve}:/serve.py:ro", "-w", "/site",
                   "--read-only", "--tmpfs", "/tmp", "--memory", MEMORY, "--cpus", CPUS,
                   "--pids-limit", "128", "--cap-drop", "ALL", "--security-opt", "no-new-privileges",
                   *user, "-e", "PORT=8000", "-e", "HAMBER_BIND=0.0.0.0", "-e", "HOME=/tmp",
                   "-e", "PYTHONDONTWRITEBYTECODE=1", "-e", "PYTHONUNBUFFERED=1",
                   IMAGE, "python", "/serve.py"]
            env = None
        else:
            cmd = [sys.executable, str(self.serve)]
            keep = ("PATH", "SYSTEMROOT", "TEMP", "TMP", "HOME", "USERPROFILE", "APPDATA")
            env = {k: os.environ[k] for k in keep if k in os.environ}
            env.update(PORT=str(port), PYTHONDONTWRITEBYTECODE="1", PYTHONUNBUFFERED="1")
        with self.log_path(name).open("wb") as log:
            proc = subprocess.Popen(cmd, cwd=folder, env=env, stdout=log, stderr=subprocess.STDOUT)
        self.apps[name] = {"proc": proc, "port": port, "used": time.time()}
        deadline = time.time() + 30
        while time.time() < deadline and proc.poll() is None:
            if self._ready(port):
                return port
            time.sleep(0.2)
        self.stop(name)
        raise RunError("The app did not start. The owner can read why under Logs.")

    @staticmethod
    def _ready(port):
        # Docker opens the port before the app listens, so wait for a real HTTP reply.
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=20) as s:
                s.sendall(b"HEAD /__hamber_ready HTTP/1.0\r\nHost: localhost\r\n\r\n")
                return s.recv(5) == b"HTTP/"
        except OSError:
            return False

    def stop(self, name):
        with self._lock(name):
            running = self.apps.pop(name, None)
            if not running:
                return
            if self.mode == "docker":
                subprocess.run(["docker", "rm", "-f", f"hamber-app-{name}"], capture_output=True)
            running["proc"].terminate()
            try:
                running["proc"].wait(timeout=10)
            except subprocess.TimeoutExpired:
                running["proc"].kill()

    @contextmanager
    def frozen(self, name):
        """Keep an app stopped while the server reads or changes its files."""
        with self._lock(name):
            self.stop(name)
            yield

    def stop_all(self):
        for name in list(self.apps):
            self.stop(name)

    def _reap(self):
        while True:
            time.sleep(60)
            for name, a in list(self.apps.items()):
                if time.time() - a["used"] > IDLE:
                    self.stop(name)

# ==============================================================================
# WEB APP
# ==============================================================================
ROOT = Path(__file__).resolve().parent
DATA = Path(os.environ.get("HAMBER_DATA", ROOT / "data"))
SITES = DATA / "sites"
SITES.mkdir(parents=True, exist_ok=True)

BASE_DOMAIN = os.environ.get("BASE_DOMAIN", "hamber.host").lower()
HTTPS = os.environ.get("HTTPS") == "1"
MAIN_HOSTS = {BASE_DOMAIN, "www." + BASE_DOMAIN, "localhost", "127.0.0.1"}

EDITABLE = {".py", ".toml", ".ini", ".yml", ".yaml", ".sql", ".html", ".htm", ".css", ".js", ".mjs", ".json", ".txt", ".md", ".xml", ".csv", ".svg"}
RESERVED = {"www", "admin", "api", "app", "mail", "smtp", "ftp", "ns1", "ns2", "login", "signin",
            "account", "secure", "support", "static", "dashboard", "hamber", "root", "billing"}
NAME_RE = re.compile(r"[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?")  # DNS label rules
EMAIL_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+")


def secret_key():
    f = DATA / "secret.key"
    if not f.exists():
        f.write_text(secrets.token_hex(32))
    return f.read_text()


app = Flask(__name__)
app.config.update(
    SECRET_KEY=secret_key(),
    MAX_CONTENT_LENGTH=None,
    MAX_FORM_MEMORY_SIZE=None,
    MAX_FORM_PARTS=None,
    # No cookie Domain is set, so hosted subdomains never receive the login cookie.
    SESSION_COOKIE_NAME="__Host-hamber" if HTTPS else "hamber",
    SESSION_COOKIE_SECURE=HTTPS,
    SESSION_COOKIE_SAMESITE="Lax",
)
db = ExcelDB(DATA / "hamber.xlsx")
attempts = {}
runner = Runner(DATA / "logs")
stats = Stats(DATA / "stats.json")
history = History(DATA / "versions")


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def host_name():
    return request.host.split(":")[0].lower().rstrip(".")


def site_url(name):
    host, _, port = request.host.partition(":")
    base = "localhost" if host == "127.0.0.1" or host.endswith("localhost") else BASE_DOMAIN
    return f"{request.scheme}://{name}.{base}{':' + port if port else ''}/"


# ---------- serving hosted sites (runs before every dashboard route) ----------
@app.before_request
def route_by_host():
    host = host_name()
    if host in MAIN_HOSTS:
        return check_csrf()
    name = None
    for suffix in ("." + BASE_DOMAIN, ".localhost"):
        if host.endswith(suffix):
            name = host[: -len(suffix)]
    site = db.one("sites", name=name) if name else None
    if not site:
        g.hosted = True
        return error_page(404, "No site here yet", "This address is not in use on Hamber.host.",
                          claim=name if name and NAME_RE.fullmatch(name) and name not in RESERVED else None)
    g.hosted = True
    if site["paused"] == "yes":
        return error_page(503, "Site paused", "The owner has paused this site for now.")
    if site["lock"]:
        denied = check_lock(site)
        if denied:
            return denied
    if site["kind"] == "python":
        return proxy(site)
    if request.method not in ("GET", "HEAD"):
        abort(405)
    folder = SITES / name
    path = request.path.lstrip("/")
    if not path or path.endswith("/"):
        path += "index.html"
    elif (folder / path).is_dir():
        return redirect(request.path + "/")
    if (folder / path).is_file():
        resp = send_from_directory(folder, path)
        if request.method == "GET" and path.lower().endswith((".html", ".htm")) and "preview" not in request.args:
            stats.hit(name)
    elif (folder / "404.html").is_file():
        resp = send_from_directory(folder, "404.html")
        resp.status_code = 404
    else:
        abort(404)
    resp.headers["Cache-Control"] = "no-cache"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    return resp


HOP = {"connection", "keep-alive", "proxy-authenticate", "proxy-authorization", "te", "trailer",
       "transfer-encoding", "upgrade", "host", "expect"}


def proxy(site):
    """Pass the request to the site's running Python app."""
    name = site["name"]
    if python_mode(site["user_id"]) == "off":
        return error_page(502, "App not running", "Python apps are not enabled for this account.")
    try:
        port = runner.port(name, SITES / name)
    except RunError as e:
        return error_page(502, "App not running", str(e))
    headers = {k: v for k, v in request.headers if k.lower() not in HOP}
    headers["Host"] = request.host
    headers["X-Forwarded-For"] = request.remote_addr or ""
    headers["X-Forwarded-Proto"] = request.scheme
    if site["lock"]:
        headers.pop("Authorization", None)  # the site password is not the app's business
    body = request.stream if request.method not in ("GET", "HEAD", "OPTIONS") else None
    if body is not None:
        headers["Content-Length"] = str(request.content_length or 0)
    raw = request.environ.get("REQUEST_URI") or request.full_path.rstrip("?")
    if not raw.startswith("/"):
        raw = request.full_path.rstrip("?")
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=60)
    try:
        conn.request(request.method, raw, body=body, headers=headers)
        upstream = conn.getresponse()
    except (OSError, http.client.HTTPException):
        conn.close()
        return error_page(502, "App not responding", "The app crashed or took too long to answer.")

    def stream():
        try:
            while chunk := upstream.read1(65536):
                yield chunk
        finally:
            conn.close()

    resp = Response(stream(), status=upstream.status,
                    headers=[(k, v) for k, v in upstream.getheaders() if k.lower() not in HOP])
    if "Content-Type" not in dict(upstream.getheaders()):
        resp.headers.pop("Content-Type", None)
    if (request.method == "GET" and upstream.status == 200 and "preview" not in request.args
            and "text/html" in upstream.headers.get("Content-Type", "")):
        stats.hit(name)
    return resp


unlocked = set()  # remembers correct passwords so every image is not re-hashed


def check_lock(site):
    auth = request.authorization
    key = ("lock", site["name"], request.remote_addr)
    recent = [t for t in attempts.get(key, []) if time.time() - t < 300]
    if auth and auth.password:
        proof = (site["lock"], hashlib.sha256(auth.password.encode()).hexdigest())
        if proof in unlocked:
            return None
        if len(recent) < 10:
            if check_password_hash(site["lock"], auth.password):
                unlocked.add(proof)
                return None
            attempts[key] = recent + [time.time()]
    body, code = error_page(401, "Password needed", "This site is private. Reload and enter its password.")
    return body, code, {"WWW-Authenticate": f'Basic realm="{site["name"]}", charset="UTF-8"'}


def check_csrf():
    if request.method == "POST":
        token = session.get("csrf")
        if not token or not secrets.compare_digest(token.encode(), request.form.get("csrf", "").encode()):
            abort(400, "Your form expired. Go back, reload the page and try again.")


@app.after_request
def protect_dashboard(resp):
    if host_name() in MAIN_HOSTS:
        resp.headers["X-Frame-Options"] = "DENY"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        resp.headers["Referrer-Policy"] = "same-origin"
    return resp


@app.context_processor
def helpers():
    def csrf():
        if "csrf" not in session:
            session["csrf"] = secrets.token_hex(16)
        return session["csrf"]
    user = current_user()
    owned = db.find("sites", user_id=user["id"]) if user else []
    return dict(csrf=csrf, base=BASE_DOMAIN, site_url=site_url, user=user, owned=[s["name"] for s in owned])


def log(text, uid=None):
    uid = uid or g.user["id"]
    with db.lock:
        db.data["activity"].append({"user_id": uid, "time": now(), "text": text})
        mine = [r for r in db.data["activity"] if r["user_id"] == uid]
        for old in mine[:-100]:
            db.data["activity"].remove(old)
        db._save()


def owner_id():
    """The first account ever created. Without Docker, only its Python code may run."""
    f = DATA / "owner.txt"
    if not f.exists():
        first = db.data["users"][:1]
        if not first:
            return None
        f.write_text(first[0]["id"])
    return f.read_text().strip()


def python_mode(uid):
    if runner.mode == "local" and uid != owner_id():
        return "off"
    return runner.mode


def current_user():
    uid = session.get("uid")
    user = db.one("users", id=uid) if uid else None
    return user if user and session.get("v") == user["password_hash"][-16:] else None


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        g.user = current_user()
        if not g.user:
            return redirect(url_for("login", next=request.full_path.rstrip("?")))
        return view(*args, **kwargs)
    return wrapped


def my_site(name):
    row = db.one("sites", name=name, user_id=g.user["id"])
    if not row:
        abort(404)
    return row


def my_sites():
    return db.find("sites", user_id=g.user["id"])


# ---------- home and login ----------
@app.get("/")
def home():
    return render_template("home.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    nxt = request.values.get("next", "")
    if not nxt.startswith("/") or nxt.startswith("//") or "\\" in nxt:
        nxt = url_for("dashboard")
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        recent = [t for t in attempts.get(request.remote_addr, []) if time.time() - t < 300]
        if len(recent) >= 10:
            flash("Too many attempts. Wait five minutes and try again.")
        elif request.form.get("mode") == "signup":
            if not EMAIL_RE.fullmatch(email) or len(email) > 120:
                flash("Enter a valid email address.")
            elif len(password) < 8:
                flash("Use a password with at least 8 characters.")
            else:
                with db.lock:
                    if db.one("users", email=email):
                        flash("That email already has an account. Log in instead.")
                    else:
                        uid = uuid.uuid4().hex
                        db.insert("users", dict(id=uid, email=email, created=now(),
                                                password_hash=generate_password_hash(password)))
                        return start_session(uid, nxt)
        else:
            user = db.one("users", email=email)
            if user and check_password_hash(user["password_hash"], password):
                return start_session(user["id"], nxt)
            attempts[request.remote_addr] = recent + [time.time()]
            flash("Wrong email or password.")
    return render_template("login.html", next=nxt)


def start_session(uid, nxt):
    owner_id()
    session.clear()
    session["uid"] = uid
    session["v"] = db.one("users", id=uid)["password_hash"][-16:]
    log("Signed in", uid)
    return redirect(nxt)


@app.post("/logout")
def logout():
    session.clear()
    return redirect(url_for("home"))


# ---------- upload ----------
def name_problem(name):
    if not NAME_RE.fullmatch(name):
        return "Use lowercase letters, numbers or hyphens (not at the start or end)."
    if name in RESERVED:
        return "That name is reserved."
    if db.one("sites", name=name):
        return "That name is already taken."


def safe_rel(raw):
    p = PurePosixPath(raw.replace("\\", "/"))
    if p.is_absolute() or ".." in p.parts or ":" in raw or "\0" in raw or not p.parts:
        raise ValueError(f"Unsafe file path: {raw}")
    return p


def unzip(f, out, stage):
    found = {}
    try:
        with zipfile.ZipFile(f.stream) as zf:
            for info in zf.infolist():
                if info.is_dir() or junk(info.filename):
                    continue
                if stat.S_ISLNK(info.external_attr >> 16):
                    raise ValueError("Links are not allowed in the zip.")
                rel = safe_rel(info.filename)
                target = stage / uuid.uuid4().hex
                with zf.open(info) as src, target.open("wb") as dst:
                    shutil.copyfileobj(src, dst)
                found[rel] = target
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError):
        raise ValueError(f"{f.filename} is damaged or password protected.")
    except OSError:
        raise ValueError(f"Could not unpack {f.filename}. The server disk may be full.")
    out.update(strip_top(found))


def junk(path):
    parts = path.replace("\\", "/").split("/")
    return "__MACOSX" in parts or parts[-1] in ("Thumbs.db", "desktop.ini") or parts[-1].startswith(".")


def strip_top(files):
    """A single wrapping folder (my-site/index.html) is removed."""
    if files and len({p.parts[0] for p in files}) == 1 and all(len(p.parts) > 1 for p in files):
        return {PurePosixPath(*p.parts[1:]): b for p, b in files.items()}
    return files


def collect(files, stage, partial=False, kind="static"):
    """Save uploads into the stage folder. Return {relative path: file on disk}."""
    files = [f for f in files if f and f.filename and not junk(f.filename)]
    if not files:
        raise ValueError("Choose a file first.")
    out, loose = {}, {}
    for f in files:
        if f.filename.lower().endswith(".zip"):
            unzip(f, out, stage)
        else:
            rel = safe_rel(f.filename)
            target = stage / uuid.uuid4().hex
            f.save(target)
            loose[rel] = target
    out.update(strip_top(loose))
    if not partial and len(out) == 1 and kind == "python":
        (p, src), = out.items()
        if p.suffix.lower() == ".py":
            out = {PurePosixPath("app.py"): src}
    elif not partial and len(out) == 1:
        (p, src), = out.items()
        if p.suffix.lower() in (".html", ".htm"):
            out = {PurePosixPath("index.html"): src}
    if not partial:
        check_content(out, kind)
    return out


def main_file(kind):
    return "app.py" if kind == "python" else "index.html"


def check_content(out, kind="static"):
    if PurePosixPath(main_file(kind)) not in out:
        raise ValueError(f"Your site needs an {main_file(kind)} file.")


def staging():
    return tempfile.TemporaryDirectory(dir=DATA, prefix=".upload-")


def scrub(name):
    """Remove symlinks, so an app cannot make the server read files outside its folder."""
    for folder, dirs, files in os.walk(SITES / name):
        for entry in dirs + files:
            path = os.path.join(folder, entry)
            if os.path.islink(path):
                os.unlink(path)


def read_site(name):
    scrub(name)
    folder = SITES / name
    return {PurePosixPath(p.relative_to(folder).as_posix()): p
            for p in folder.rglob("*") if p.is_file()}


def publish(name, content):
    with runner.frozen(name):
        _publish(name, content)


def _publish(name, content):
    tmp = Path(tempfile.mkdtemp(dir=SITES, prefix=".new-"))
    try:
        for rel, src in content.items():
            target = tmp.joinpath(*rel.parts)
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(src, target)
        if (SITES / name).exists():
            scrub(name)
            history.snapshot(name, SITES / name)
            history.prune(name)
        shutil.rmtree(SITES / name, ignore_errors=True)
        tmp.rename(SITES / name)
        history.prune(name)
    except OSError:
        raise ValueError("Could not save: file names clash, are too long, or the disk is full.")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@app.route("/new", methods=["GET", "POST"])
@login_required
def new_site():
    name = request.values.get("name", "").strip().lower()
    done = None
    if request.method == "POST":
        try:
            with staging() as stage:
                template = request.form.get("template")
                kind = "python" if request.form.get("kind") == "python" or template == "flask" else "static"
                if kind == "python" and python_mode(g.user["id"]) == "off":
                    raise ValueError("Python apps are not enabled on this server. See README.")
                if template == "flask":
                    page = Path(stage) / "app.py"
                    page.write_text(FLASK_STARTER, encoding="utf-8")
                    content = {PurePosixPath("app.py"): page,
                               PurePosixPath("static/hammer.png"): ROOT / "static" / "hammer-small.png",
                               PurePosixPath("static/favicon.png"): ROOT / "static" / "favicon.png"}
                elif template in TEMPLATES:
                    page = Path(stage) / "index.html"
                    page.write_text(TEMPLATES[template][1].replace("{name}", name if NAME_RE.fullmatch(name) else ""),
                                    encoding="utf-8")
                    content = {PurePosixPath("index.html"): page,
                               PurePosixPath("hammer.png"): ROOT / "static" / "hammer-small.png",
                               PurePosixPath("favicon.png"): ROOT / "static" / "favicon.png"}
                else:
                    content = collect(request.files.getlist("files"), Path(stage), kind=kind)
                with db.lock:
                    problem = name_problem(name)
                    if problem:
                        raise ValueError(problem)
                    publish(name, content)
                    db.insert("sites", dict(name=name, user_id=g.user["id"], created=now(), updated=now(), kind=kind))
            log(f"Published {name}")
            done = name
        except ValueError as e:
            flash(str(e))
    elif name and name_problem(name):
        flash(name_problem(name))
    return render_template("new.html", name=name, done=done, templates=TEMPLATES, python_mode=python_mode(g.user["id"]))


@app.post("/sites/<name>/upload")
@login_required
def reupload(name):
    add = request.form.get("mode") == "add"
    try:
        kind = my_site(name)["kind"]
        with staging() as stage:
            content = collect(request.files.getlist("files"), Path(stage), partial=add, kind=kind)
            with db.lock:
                my_site(name)
                if add:
                    content = {**read_site(name), **content}
                    check_content(content, kind)
                publish(name, content)
                db.update("sites", {"name": name}, {"updated": now()})
        log(f"Uploaded files to {name}")
        flash(f"{name} was updated.")
    except ValueError as e:
        flash(str(e))
    return redirect(url_for("dashboard"))


@app.get("/sites/<name>/download")
@login_required
def download(name):
    my_site(name)
    buf = tempfile.TemporaryFile(dir=DATA)
    with db.lock, runner.frozen(name), zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, strict_timestamps=False) as zf:
        for rel, src in read_site(name).items():
            zf.write(src, str(rel))
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"{name}.zip")


@app.get("/api/check")
def check_name():
    name = request.args.get("name", "").strip().lower()
    problem = name_problem(name)
    ideas = []
    if problem and NAME_RE.fullmatch(name):
        ideas = [c for c in (f"{name[:26]}-site", f"my-{name[:28]}", f"{name[:28]}-hq")
                 if not name_problem(c)]
    if problem and ("taken" in problem or "reserved" in problem):
        problem = f"{name}.{BASE_DOMAIN} is not available."
    return {"available": not problem, "message": problem or f"{name}.{BASE_DOMAIN} is available.",
            "suggestions": ideas}


@app.post("/files/new")
@login_required
def file_new():
    name = request.form.get("site", "")
    path = request.form.get("path", "").strip()
    try:
        with db.lock, runner.frozen(name):
            my_site(name)
            scrub(name)
            rel = safe_rel(path)
            if rel.suffix.lower() not in EDITABLE or junk(str(rel)):
                raise ValueError("Use a text file name such as about.html or style.css.")
            target = (SITES / name).joinpath(*rel.parts)
            if target.exists():
                raise ValueError("That file already exists.")
            try:
                target.parent.mkdir(parents=True, exist_ok=True)
                target.touch()
            except OSError:
                raise ValueError("That file name cannot be used.")
        return redirect(url_for("files_page", site=name, path=str(rel)))
    except ValueError as e:
        flash(str(e))
        return redirect(url_for("files_page", site=name))


@app.post("/files/delete")
@login_required
def file_delete():
    name, path = request.form.get("site", ""), request.form.get("path", "")
    with db.lock, runner.frozen(name):
        kind = my_site(name)["kind"]
        content = read_site(name)
        rel = PurePosixPath(path)
        if rel not in content:
            abort(404)
        if str(rel) == main_file(kind):
            flash(f"{rel} is your main file and cannot be deleted.")
        else:
            history.snapshot(name, SITES / name)
            history.prune(name)
            content[rel].unlink()
            db.update("sites", {"name": name}, {"updated": now()})
            flash(f"{path} deleted.")
    return redirect(url_for("files_page", site=name))


# ---------- dashboard ----------
@app.get("/dashboard")
@login_required
def dashboard():
    sites = my_sites()
    for s in sites:
        sizes = [p.stat().st_size for p in (SITES / s["name"]).rglob("*") if p.is_file() and not p.is_symlink()]
        s["files"], s["bytes"] = len(sizes), sum(sizes)
    for s in sites:
        s["views"] = stats.total(s["name"])
    return render_template("dashboard.html", tab="home", sites=sites, python_mode=python_mode(g.user["id"]), views=sum(s["views"] for s in sites),
                           files=sum(s["files"] for s in sites), used=sum(s["bytes"] for s in sites))


@app.get("/files")
@login_required
def files_page():
    sites = my_sites()
    name = request.args.get("site") or (sites[0]["name"] if sites else "")
    files, path, text = [], request.args.get("path", ""), None
    kind = "static"
    if name:
        kind = my_site(name)["kind"]
        with runner.frozen(name):
            scrub(name)
        folder = SITES / name
        files = sorted(p.relative_to(folder).as_posix() for p in folder.rglob("*")
                       if p.is_file() and p.suffix.lower() in EDITABLE)
        path = path or (main_file(kind) if main_file(kind) in files else "")
        if path in files:
            with runner.frozen(name):
                scrub(name)
                if (folder / path).is_file():
                    text = (folder / path).read_text(encoding="utf-8", errors="replace")
    return render_template("files.html", tab="files", sites=sites, name=name,
                           files=files, path=path, text=text, kind=kind, main=main_file(kind))


@app.post("/files")
@login_required
def files_save():
    name, path = request.form.get("site", ""), request.form.get("path", "")
    with db.lock, runner.frozen(name):
        my_site(name)
        scrub(name)
        folder = (SITES / name).resolve()
        target = (folder / path).resolve()
        if not target.is_relative_to(folder) or not target.is_file() or target.suffix.lower() not in EDITABLE:
            abort(404)
        history.snapshot(name, folder)
        history.prune(name)
        target.write_text(request.form.get("text", "").replace("\r\n", "\n"), encoding="utf-8")
        db.update("sites", {"name": name}, {"updated": now()})
    log(f"Edited {path} on {name}")
    flash(f"{path} saved.")
    return redirect(url_for("files_page", site=name, path=path))


def drop_site(name):
    db.delete("sites", name=name)
    with runner.frozen(name):
        shutil.rmtree(SITES / name, ignore_errors=True)
    runner.log_path(name).unlink(missing_ok=True)
    history.forget(name)
    stats.forget(name)


@app.post("/sites/<name>/pause")
@login_required
def pause(name):
    paused = "" if my_site(name)["paused"] == "yes" else "yes"
    db.update("sites", {"name": name}, {"paused": paused})
    runner.stop(name)
    log(f"{'Paused' if paused else 'Resumed'} {name}")
    flash(f"{name} is {'paused' if paused else 'live again'}.")
    return redirect(url_for("dashboard"))


@app.get("/sites/<name>/qr.svg")
@login_required
def qr(name):
    my_site(name)
    buf = io.BytesIO()
    segno.make(site_url(name)).save(buf, kind="svg", scale=6, border=2, light="#ffffff")
    return Response(buf.getvalue(), mimetype="image/svg+xml")


@app.get("/analytics")
@login_required
def analytics():
    sites = my_sites()
    rows = [dict(name=s["name"], days=stats.last(s["name"], 14), total=stats.total(s["name"])) for s in sites]
    return render_template("analytics.html", tab="analytics", rows=rows)


@app.get("/history")
@login_required
def history_page():
    rows = [dict(name=s["name"], versions=history.list(s["name"])) for s in my_sites()]
    return render_template("history.html", tab="history", rows=rows)


@app.post("/history/<name>")
@login_required
def restore(name):
    with db.lock:
        my_site(name)
        folder = history.folder(name, request.form.get("version", ""))
        if not folder:
            abort(404)
        try:
            publish(name, {PurePosixPath(p.relative_to(folder).as_posix()): p
                           for p in folder.rglob("*") if p.is_file()})
            db.update("sites", {"name": name}, {"updated": now()})
            log(f"Restored an earlier version of {name}")
            flash(f"{name} was restored. The version you replaced is saved in history.")
        except ValueError as e:
            flash(str(e))
    return redirect(url_for("history_page"))


def back(message):
    flash(message)
    return redirect(url_for("dashboard"))


@app.post("/sites/<name>/rename")
@login_required
def rename(name):
    new = request.form.get("new", "").strip().lower()
    with db.lock:
        my_site(name)
        problem = name_problem(new)
        if problem:
            return back(problem)
        with runner.frozen(name):
            scrub(name)
            (SITES / name).rename(SITES / new)
        runner.log_path(name).unlink(missing_ok=True)
        history.rename(name, new)
        stats.rename(name, new)
        db.update("sites", {"name": name}, {"name": new, "updated": now()})
        log(f"Renamed {name} to {new}")
    return back(f"{name} is now {new}.")


@app.post("/sites/<name>/duplicate")
@login_required
def duplicate(name):
    new = request.form.get("new", "").strip().lower()
    with db.lock:
        site = my_site(name)
        problem = name_problem(new)
        if problem:
            return back(problem)
        try:
            with runner.frozen(name):
                publish(new, read_site(name))
        except ValueError as e:
            return back(str(e))
        db.insert("sites", dict(name=new, user_id=g.user["id"], created=now(), updated=now(),
                                lock=site["lock"], kind=site["kind"]))
        log(f"Copied {name} to {new}")
    return back(f"{new} was created as a copy of {name}.")


@app.post("/sites/<name>/lock")
@login_required
def lock_site(name):
    my_site(name)
    password = request.form.get("password", "")
    if request.form.get("action") == "unlock":
        db.update("sites", {"name": name}, {"lock": ""})
        log(f"Removed the password from {name}")
        return back(f"{name} is public now.")
    if len(password) < 4:
        return back("Use a site password with at least 4 characters.")
    db.update("sites", {"name": name}, {"lock": generate_password_hash(password)})
    log(f"Set a password on {name}")
    return back(f"{name} now asks for a password.")


@app.post("/account/password")
@login_required
def change_password():
    new = request.form.get("new", "")
    key = ("change", g.user["id"])
    recent = [t for t in attempts.get(key, []) if time.time() - t < 300]
    if len(recent) >= 10:
        flash("Too many attempts. Wait five minutes.")
    elif not check_password_hash(g.user["password_hash"], request.form.get("password", "")):
        attempts[key] = recent + [time.time()]
        flash("Current password is wrong.")
    elif len(new) < 8:
        flash("Use a new password with at least 8 characters.")
    else:
        db.update("users", {"id": g.user["id"]}, {"password_hash": generate_password_hash(new)})
        start_session(g.user["id"], url_for("account"))
        log("Changed password")
        flash("Password changed. Other devices were signed out.")
    return redirect(url_for("account"))


@app.get("/logs/<name>")
@login_required
def logs(name):
    my_site(name)
    text = ""
    path = runner.log_path(name)
    if path.exists():
        with path.open("rb") as f:
            f.seek(max(0, path.stat().st_size - 20000))
            text = f.read().decode(errors="replace")
    return render_template("logs.html", tab="home", name=name, text=text)


@app.post("/sites/<name>/restart")
@login_required
def restart(name):
    my_site(name)
    runner.stop(name)
    return back(f"{name} will restart on its next visit.")


@app.get("/activity")
@login_required
def activity():
    return render_template("activity.html", tab="activity",
                           items=db.find("activity", user_id=g.user["id"])[::-1])


@app.route("/delete", methods=["GET", "POST"])
@login_required
def delete_page():
    if request.method == "POST":
        name = request.form.get("site", "")
        with db.lock:
            my_site(name)
            if request.form.get("confirm", "").strip().lower() != name:
                flash("The name did not match. Nothing was deleted.")
            else:
                drop_site(name)
                log(f"Deleted {name}")
                flash(f"{name} was deleted.")
        return redirect(url_for("delete_page"))
    return render_template("delete.html", tab="delete", sites=my_sites())


@app.route("/account", methods=["GET", "POST"])
@login_required
def account():
    if request.method == "POST":
        if not check_password_hash(g.user["password_hash"], request.form.get("password", "")):
            flash("Wrong password. Your account was not deleted.")
        else:
            with db.lock:
                for s in my_sites():
                    drop_site(s["name"])
                db.delete("activity", user_id=g.user["id"])
                db.delete("users", id=g.user["id"])
            session.clear()
            flash("Your account and sites were deleted.")
            return redirect(url_for("home"))
    return render_template("account.html", tab="account", sites=my_sites())


def main_url():
    if host_name() in MAIN_HOSTS:
        return "/"
    port = request.host.partition(":")[2]
    local = host_name().endswith(".localhost")
    return f"{request.scheme}://{'localhost' if local else BASE_DOMAIN}{':' + port if port else ''}/"


SMALL_HAMMER = base64.b64encode((ROOT / "static" / "hammer-small.png").read_bytes()).decode()


def error_page(code, title, text, claim=None):
    return render_template("error.html", code=code, title=title, text=text,
                           home=main_url(), claim=claim, hammer=SMALL_HAMMER), code


ERRORS = {
    400: ("Something expired", "Go back, reload the page and try again."),
    403: ("No access", "You are not allowed to open this."),
    404: ("Page not found", "The page you are looking for does not exist."),
    405: ("Not allowed", "That action is not supported here."),
    413: ("Upload too large", "The server could not accept a file this big."),
    401: ("Password needed", "This site is private."),
    502: ("App not running", "This app could not be reached."),
    503: ("Unavailable", "Try again later."),
    500: ("Something broke", "That is our fault. Try again in a moment."),
}


def handle_error(e):
    code = getattr(e, "code", 500)
    return error_page(code, *ERRORS[code])


for code in ERRORS:
    app.register_error_handler(code, handle_error)


if __name__ == "__main__":
    if "--build-sandbox" in sys.argv:
        build_sandbox()
    from waitress import serve
    port = int(os.environ.get("PORT", 5000))
    print(f"Hamber.host running at http://localhost:{port}")
    print(f"Python apps: {runner.mode}")
    serve(app, threads=16, host=os.environ.get("BIND", "127.0.0.1"), port=port, max_request_body_size=1 << 50)
