"""Local HTTP server: REST API + static UI."""
from __future__ import annotations

import ipaddress
import json
import mimetypes
import os
import secrets
import socket
import sys
import threading
import time
import urllib.parse
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from . import config, jobs, kinds

STORE: jobs.Store | None = None
STATIC_DIR: Path = config.web_dir()

# Per-run token guarding /api/shutdown and /api/reveal. It is handed to the
# UI as a SameSite=Strict cookie when index.html is served, so only pages
# served by this server can present it; other websites cannot read or send it.
SESSION_TOKEN = secrets.token_urlsafe(32)
TOKEN_COOKIE = "ff_token"

# Uploads larger than this are rejected (override: FILEFORGE_MAX_UPLOAD_MB).
MAX_UPLOAD_BYTES = int(os.environ.get("FILEFORGE_MAX_UPLOAD_MB", "2048")) * 1024 * 1024

FFMPEG_URL = "https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip"
LINK_URLS = {
    "libreoffice": "https://www.libreoffice.org/download/download-libreoffice/",
    "ffmpeg": "https://ffmpeg.org/download.html",
    "office": "https://www.microsoft.com/microsoft-365",
}

_install_state = {"state": "idle", "progress": 0, "message": ""}


def _content_type(path: Path) -> str:
    ext = path.suffix.lower()
    special = {
        ".js": "text/javascript; charset=utf-8",
        ".mjs": "text/javascript; charset=utf-8",
        ".css": "text/css; charset=utf-8",
        ".html": "text/html; charset=utf-8",
        ".json": "application/json; charset=utf-8",
        ".svg": "image/svg+xml",
        ".woff2": "font/woff2",
        ".woff": "font/woff",
        ".ttf": "font/ttf",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".ico": "image/x-icon",
        ".webmanifest": "application/manifest+json",
    }
    if ext in special:
        return special[ext]
    return mimetypes.guess_type(str(path))[0] or "application/octet-stream"


def _ascii_fallback(name: str) -> str:
    """Plain ASCII filename for the Content-Disposition `filename=` parameter.

    Some browsers ignore `filename*` and fall back to a generic name with no
    extension; sending both keeps the extension either way.
    """
    stem, ext = os.path.splitext(name)
    keep = "".join(ch for ch in stem if 32 <= ord(ch) < 127 and ch not in '"\\/')
    keep = keep.strip(" ._-")
    while "  " in keep:
        keep = keep.replace("  ", " ")
    if not keep:
        keep = "file"
    clean_ext = "".join(ch for ch in ext if ch.isascii() and (ch.isalnum() or ch == "."))
    return keep + clean_ext


class Handler(BaseHTTPRequestHandler):
    server_version = "FileForge/" + config.VERSION
    protocol_version = "HTTP/1.1"

    # ------------------------------------------------------------- utilities
    def log_message(self, fmt, *args):  # keep the console quiet
        pass

    def _send_json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    # ------------------------------------------------------------ security --
    def _same_origin(self) -> bool:
        """True unless the request provably comes from another website.

        Browsers always send Origin on POST and on cross-origin requests, so
        a present-but-foreign Origin (or Sec-Fetch-Site: cross-site) means a
        page on some other site is calling this local API: reject it. The UI
        is served from this same origin, so its Origin matches Host exactly.
        Requests with no Origin (curl, typing the URL) are not browser-driven
        cross-site calls and are allowed through to the endpoint checks.
        """
        if self.headers.get("Sec-Fetch-Site") == "cross-site":
            return False
        # DNS-rebinding guard: only answer to localhost / IP-literal hosts,
        # never to a public hostname that happens to resolve here.
        host = (self.headers.get("Host", "").rsplit(":", 1)[0]
                .strip("[]").lower())
        if host not in ("localhost",):
            try:
                ipaddress.ip_address(host)
            except ValueError:
                return False
        origin = self.headers.get("Origin")
        if not origin:
            return True
        parsed = urllib.parse.urlparse(origin)
        return parsed.scheme == "http" and parsed.netloc == self.headers.get("Host", "")

    def _has_token(self) -> bool:
        presented = self.headers.get("X-FileForge-Token", "")
        if not presented:
            for part in self.headers.get("Cookie", "").split(";"):
                name, _, value = part.strip().partition("=")
                if name == TOKEN_COOKIE:
                    presented = value
                    break
        return bool(presented) and secrets.compare_digest(presented, SESSION_TOKEN)

    def _guard_api(self) -> bool:
        """Reject cross-site API calls. Returns False if already answered."""
        if self._same_origin():
            return True
        self.close_connection = True  # request body (if any) stays unread
        self._send_json({"error": "forbidden: cross-origin request"}, 403)
        return False

    def _send_file(self, path: Path, download_name: str | None = None, extra_headers=None):
        if not path or not path.exists():
            self._send_json({"error": "not found"}, 404)
            return
        size = path.stat().st_size
        self.send_response(200)
        self.send_header("Content-Type", _content_type(path) if not download_name else "application/octet-stream")
        self.send_header("Content-Length", str(size))
        if download_name:
            quoted = urllib.parse.quote(download_name)
            fallback = _ascii_fallback(download_name)
            self.send_header(
                "Content-Disposition",
                f"attachment; filename=\"{fallback}\"; filename*=UTF-8''{quoted}",
            )
        for name, value in extra_headers or ():
            self.send_header(name, value)
        self.end_headers()
        with open(path, "rb") as fh:
            while True:
                chunk = fh.read(1024 * 256)
                if not chunk:
                    break
                self.wfile.write(chunk)

    def _body_bytes(self) -> bytes:
        length = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(length) if length else b""

    # ------------------------------------------------------------------ GET --
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        try:
            if path.startswith("/api/") and not self._guard_api():
                return None
            if path == "/api/info":
                return self._send_json(self._info())
            if path == "/api/job":
                jid = (query.get("id") or [""])[0]
                job = STORE.get_job(jid)
                if not job:
                    return self._send_json({"error": "job not found"}, 404)
                return self._send_json(job.as_dict())
            if path == "/api/download":
                jid = (query.get("id") or [""])[0]
                job = STORE.get_job(jid)
                if not job:
                    return self._send_json({"error": "job not found"}, 404)
                if (query.get("all") or ["0"])[0] in ("1", "true"):
                    target = STORE.job_zip(job)
                    if not target:
                        return self._send_json({"error": "no outputs"}, 404)
                    return self._send_file(target, target.name)
                idx = int((query.get("item") or ["-1"])[0])
                target = STORE.item_file(job, idx)
                if not target:
                    return self._send_json({"error": "no outputs"}, 404)
                return self._send_file(target, target.name)
            if path == "/api/install/ffmpeg/status":
                return self._send_json(_install_state)
            if path == "/api/links":
                return self._send_json(LINK_URLS)
            if path == "/api/ping":
                return self._send_json({"ok": True, "version": config.VERSION})
            if path.startswith("/api/"):
                return self._send_json({"error": "unknown endpoint"}, 404)
            return self._serve_static(path)
        except BrokenPipeError:
            return
        except Exception as exc:  # pragma: no cover
            try:
                self._send_json({"error": str(exc)}, 500)
            except Exception:
                pass

    def _serve_static(self, path: str):
        rel = path.lstrip("/") or "index.html"
        target = (STATIC_DIR / rel).resolve()
        if not str(target).startswith(str(STATIC_DIR.resolve())):
            return self._send_json({"error": "forbidden"}, 403)
        if target.is_dir():
            target = target / "index.html"
        if not target.exists():
            target = STATIC_DIR / "index.html"
        headers = None
        if target == STATIC_DIR / "index.html":
            headers = [("Set-Cookie",
                        f"{TOKEN_COOKIE}={SESSION_TOKEN}; Path=/; SameSite=Strict; HttpOnly")]
        return self._send_file(target, extra_headers=headers)

    # ----------------------------------------------------------------- POST --
    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)
        try:
            if not self._guard_api():
                return None
            if path in ("/api/shutdown", "/api/reveal") and not self._has_token():
                return self._send_json({"error": "forbidden: missing session token"}, 403)
            if path == "/api/upload":
                return self._handle_upload(query)
            if path == "/api/convert":
                payload = json.loads(self._body_bytes() or b"{}")
                pairs = [(i["id"], str(i["target"]).lower()) for i in payload.get("items", [])]
                if not pairs:
                    return self._send_json({"error": "لا توجد ملفات للتحويل"}, 400)
                job = STORE.start_job(pairs)
                return self._send_json(job.as_dict())
            if path == "/api/install/ffmpeg":
                threading.Thread(target=_install_ffmpeg, daemon=True).start()
                return self._send_json({"state": "started"})
            if path == "/api/shutdown":
                self._send_json({"ok": True})
                threading.Thread(target=lambda: (time.sleep(0.4), os._exit(0)), daemon=True).start()
                return None
            if path == "/api/reveal":
                # open the folder holding a finished job (desktop convenience)
                jid = (query.get("id") or [""])[0]
                job = STORE.get_job(jid)
                if job and job.dir.exists():
                    if sys.platform.startswith("win"):
                        os.startfile(str(job.dir))  # type: ignore[attr-defined]
                    elif sys.platform == "darwin":
                        os.system(f'open "{job.dir}"')
                    else:
                        os.system(f'xdg-open "{job.dir}" >/dev/null 2>&1 &')
                return self._send_json({"ok": True})
            return self._send_json({"error": "unknown endpoint"}, 404)
        except KeyError as exc:
            return self._send_json({"error": f"ملف غير معروف: {exc}"}, 400)
        except Exception as exc:
            return self._send_json({"error": str(exc)}, 500)

    def _handle_upload(self, query):
        name = (query.get("name") or [""])[0] or "file.bin"
        name = urllib.parse.unquote(name)
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            return self._send_json({"error": "طلب غير صالح"}, 400)
        if not length:
            return self._send_json({"error": "ملف فارغ"}, 400)
        if length > MAX_UPLOAD_BYTES:
            self.close_connection = True  # body is not read
            return self._send_json(
                {"error": f"الملف أكبر من الحد الأقصى ({MAX_UPLOAD_BYTES // (1024 * 1024)} MB)"}, 413)
        safe = Path(name).name
        suffix = "." + kinds.ext_of(safe) if kinds.ext_of(safe) else ".bin"
        import uuid

        tmp = config.work_dir() / "uploads" / (uuid.uuid4().hex + suffix)
        tmp.parent.mkdir(parents=True, exist_ok=True)
        remaining = length
        with open(tmp, "wb") as fh:
            while remaining > 0:
                chunk = self.rfile.read(min(1024 * 512, remaining))
                if not chunk:
                    break
                fh.write(chunk)
                remaining -= len(chunk)
        # register through the store so ids stay consistent
        up = jobs.Upload(name=safe, path=tmp)
        STORE.uploads[up.id] = up
        if up.ext and not kinds.is_supported(up.ext):
            return self._send_json({"error": "صيغة غير مدعومة", "file": up.as_dict()}, 415)
        return self._send_json(up.as_dict())

    # ------------------------------------------------------------------ misc --
    def do_OPTIONS(self):
        # The UI is same-origin and needs no CORS grant; foreign sites get none.
        if not self._same_origin():
            return self._send_json({"error": "forbidden: cross-origin request"}, 403)
        self.send_response(204)
        self.send_header("Access-Control-Allow-Headers", "Content-Type, X-FileForge-Token")
        self.send_header("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
        self.send_header("Content-Length", "0")
        self.end_headers()
        return None

    def _info(self):
        formats = {}
        for ext in kinds.ALL_KNOWN:
            targets = kinds.targets_for(ext)
            if targets:
                formats[ext] = {
                    "category": kinds.category_of(ext),
                    "label": kinds.LABELS.get(ext, ext.upper()),
                    "targets": targets,
                }
        return {
            "app": config.APP_NAME,
            "version": config.VERSION,
            "engines": config.engines(),
            "formats": formats,
            "counts": _counts(),
        }


def _counts():
    exts = [e for e in kinds.ALL_KNOWN if kinds.targets_for(e)]
    pairs = sum(len(kinds.targets_for(e)) for e in exts)
    return {"inputs": len(exts), "pairs": pairs}


def _install_ffmpeg():
    import shutil
    import tempfile
    import urllib.request

    if config.find_ffmpeg():
        _install_state.update({"state": "done", "progress": 100, "message": "FFmpeg already available"})
        return
    _install_state.update({"state": "downloading", "progress": 1, "message": "جارٍ التنزيل…"})
    try:
        dest = config.data_dir() / "bin"
        dest.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as tmp:
            zip_path = Path(tmp) / "ffmpeg.zip"
            with urllib.request.urlopen(FFMPEG_URL, timeout=60) as resp, open(zip_path, "wb") as fh:
                total = int(resp.headers.get("Content-Length") or 0)
                read = 0
                while True:
                    chunk = resp.read(1024 * 256)
                    if not chunk:
                        break
                    fh.write(chunk)
                    read += len(chunk)
                    if total:
                        _install_state["progress"] = min(95, int(read / total * 90) + 5)
            _install_state.update({"state": "extracting", "progress": 95, "message": "جارٍ فك الضغط…"})
            with zipfile.ZipFile(zip_path) as zf:
                for member in zf.namelist():
                    if member.lower().endswith(("ffmpeg.exe", "/ffmpeg")):
                        data = zf.read(member)
                        out = dest / Path(member).name
                        out.write_bytes(data)
                        try:
                            os.chmod(out, 0o755)
                        except Exception:
                            pass
                        break
        _install_state.update({"state": "done", "progress": 100, "message": "تم تثبيت FFmpeg"})
    except Exception as exc:
        _install_state.update({"state": "error", "progress": 0, "message": f"تعذّر التنزيل: {exc}"})


def find_free_port(start: int, host: str = "127.0.0.1") -> int:
    for port in range(start, start + 40):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind((host, port))
                return port
            except OSError:
                continue
    raise RuntimeError("لا يوجد منفذ حر متاح.")


def run(host: str = "127.0.0.1", port: int = 8760, open_browser: bool = True) -> None:
    global STORE, STATIC_DIR
    config.ensure_dirs()
    STORE = jobs.Store()
    STATIC_DIR = config.web_dir()
    if not (STATIC_DIR / "index.html").exists():
        raise SystemExit(f"UI files are missing: {STATIC_DIR}")
    actual = find_free_port(port, host)
    httpd = ThreadingHTTPServer((host, actual), Handler)
    httpd.daemon_threads = True
    url = f"http://{'127.0.0.1' if host in ('0.0.0.0', '') else host}:{actual}/"
    try:
        print(f"\n  {config.APP_NAME} {config.VERSION}\n  {url}\n  (Ctrl+C to stop)\n", flush=True)
    except Exception:
        pass
    if host not in ("127.0.0.1", "localhost", "::1"):
        print("  WARNING: bound to a non-localhost interface; anyone on this "
              "network can use the converter API.", flush=True)
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        try:
            print("\nFileForge stopped.")
        except Exception:
            pass
    finally:
        httpd.server_close()
