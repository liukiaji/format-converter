# -*- coding: utf-8 -*-
"""
万能格式转换工具 · 本地服务
启动后在浏览器打开图形界面（默认 http://127.0.0.1:8765）。
仅监听本机回环地址，不上传任何文件到外网。
"""
from __future__ import annotations

import json
import logging
import os
import shutil
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
import uuid
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent
WORK_DIR = ROOT_DIR / "workspace"
UPLOAD_DIR = WORK_DIR / "uploads"
RESULT_DIR = WORK_DIR / "results"
TMP_DIR = WORK_DIR / "tmp"
THUMB_DIR = TMP_DIR / "thumbs"
WEB_DIR = APP_DIR / "web"

for _d in (WORK_DIR, UPLOAD_DIR, RESULT_DIR, TMP_DIR, THUMB_DIR):
    _d.mkdir(parents=True, exist_ok=True)

sys.path.insert(0, str(APP_DIR))
import engine  # noqa: E402
import pdftools  # noqa: E402

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(WORK_DIR / "server.log", encoding="utf-8")],
)
log = logging.getLogger("fc")

PORT = int(os.environ.get("FC_PORT", "8765"))
HOST = "127.0.0.1"

_lock = threading.Lock()
_uploads = {}   # id -> {path, name}
_downloads = {}  # token -> path
_convert_sem = threading.Semaphore(2)  # 控制并发，避免 Office 实例打架
_started_at = time.time()

MIME = {
    ".html": "text/html; charset=utf-8", ".htm": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8", ".json": "application/json; charset=utf-8",
    ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp",
    ".svg": "image/svg+xml", ".ico": "image/x-icon", ".pdf": "application/pdf", ".txt": "text/plain; charset=utf-8",
    ".md": "text/markdown; charset=utf-8", ".mp3": "audio/mpeg", ".wav": "audio/wav", ".mp4": "video/mp4",
    ".csv": "text/csv; charset=utf-8", ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
}


def _json_bytes(obj) -> bytes:
    return json.dumps(obj, ensure_ascii=False).encode("utf-8")


def _safe_name(name: str) -> str:
    name = os.path.basename((name or "file").replace("\\", "/")).strip() or "file"
    name = "".join(ch for ch in name if ch not in '<>:"|?*\x00').strip(" .")
    return name or "file"


def _register_download(path: Path) -> str:
    tok = uuid.uuid4().hex
    with _lock:
        _downloads[tok] = Path(path)
    return tok


def _fmt_size(n: int) -> str:
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    return f"{n / 1024 / 1024:.2f} MB"


_EDGE_EXE = next((p for p in (
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
) if os.path.exists(p)), None)
_WINWORD_EXE = r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE"
_BROWSERABLE = {".pdf", ".html", ".htm", ".txt", ".md", ".svg", ".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".json"}
_WORDABLE = {".docx", ".doc", ".docm", ".rtf"}


def _default_open_exe(ext: str):
    """查询注册表中该扩展名默认打开程序的 exe 路径（查不到返回 None）。"""
    import re
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, ext) as k:
            prog = winreg.QueryValueEx(k, "")[0]
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog + r"\shell\open\command") as k:
                cmd = winreg.QueryValueEx(k, "")[0]
        except OSError:
            cmd = prog
        m = re.search(r'"([^"]+?\.exe)"|^([^\s"]+?\.exe)', cmd or "", re.I)
        return (m.group(1) or m.group(2)) if m else None
    except Exception:
        return None


def _open_with_default(path: Path):
    """用默认程序打开文件；关联程序缺失或失效时自动回退（Edge 预览 / Word 打开）。"""
    ext = path.suffix.lower()
    exe = _default_open_exe(ext) if ext else None
    if exe and os.path.exists(exe):
        try:
            os.startfile(str(path))  # noqa: S606
            return
        except OSError:
            pass
    if _EDGE_EXE and ext in _BROWSERABLE:
        subprocess.Popen([_EDGE_EXE, str(path)])
        return
    if os.path.exists(_WINWORD_EXE) and ext in (_WORDABLE | {".pdf"}):
        subprocess.Popen([_WINWORD_EXE, "/n", str(path)])
        return
    os.startfile(str(path))  # 最后交给系统默认处理


def _info_payload():
    c = engine.caps()
    srcs = []
    targets_count = {}
    for e in engine.supported_source_exts():
        fam = engine.FAMILY_OF.get(e, "other")
        tg = engine.targets_for(e)
        if not tg:
            continue
        targets_count[e] = len(tg)
        srcs.append({"ext": e, "label": engine.EXT_LABEL.get(e, e.upper()), "family": fam,
                     "family_label": engine.FAMILY_LABEL.get(fam, fam)})
    return {
        "name": "万能格式转换工具",
        "version": "1.3.0",
        "port": PORT,
        "uptime": int(time.time() - _started_at),
        "targets_count": targets_count,
        "capabilities": {
            "office_word": bool(c["office"]["word"]),
            "office_excel": bool(c["office"]["excel"]),
            "office_powerpoint": bool(c["office"]["powerpoint"]),
            "pandoc": bool(c["pandoc"]),
            "pandoc_version": c.get("pandoc_version") or "",
            "ffmpeg": bool(c["ffmpeg"]),
            "pymupdf": bool(c["pymupdf"]),
            "pillow": bool(c["pillow"]),
            "pdftools": True,
            "ocr": pdftools._ocr_available(),
        },
        "tool_count": len(pdftools.catalog()),
        "families": engine.FAMILY_LABEL,
        "sources": srcs,
        "targets_count": targets_count,
        "work_dir": str(RESULT_DIR),
    }


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "FormatConverter/1.0"

    # ---------- 基础响应 ----------
    def _send(self, code, body: bytes, ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if extra:
            for k, v in extra.items():
                self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass

    def _json(self, obj, code=200):
        self._send(code, _json_bytes(obj))

    def _err(self, msg, code=400):
        self._json({"ok": False, "error": msg}, code)

    def log_message(self, fmt, *args):  # 静默默认 stderr 日志
        log.info("%s - %s", self.address_string(), fmt % args)

    def _read_body(self) -> bytes:
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0:
            return b""
        buf = bytearray()
        while len(buf) < n:
            chunk = self.rfile.read(min(1024 * 1024, n - len(buf)))
            if not chunk:
                break
            buf.extend(chunk)
        return bytes(buf)

    def _read_json(self):
        raw = self._read_body()
        try:
            return json.loads(raw.decode("utf-8")) if raw else {}
        except Exception:
            return {}

    # ---------- GET ----------
    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        path = u.path
        qs = urllib.parse.parse_qs(u.query)
        try:
            if path == "/" or path == "/index.html":
                f = WEB_DIR / "index.html"
                if not f.exists():
                    return self._send(500, b"index.html missing", "text/plain; charset=utf-8")
                return self._send(200, f.read_bytes(), "text/html; charset=utf-8")
            if path == "/api/ping":
                return self._json({"ok": True, "app": "format-converter", "version": "1.3.0"})
            if path == "/api/info":
                return self._json({"ok": True, **_info_payload()})
            if path == "/api/tools":
                return self._json({"ok": True, "tools": pdftools.catalog_public()})
            if path == "/api/thumb":
                return self._api_thumb(qs)
            if path == "/api/download":
                tok = (qs.get("f") or [""])[0]
                with _lock:
                    p = _downloads.get(tok)
                if not p or not Path(p).exists():
                    return self._err("文件不存在或链接已过期", 404)
                p = Path(p)
                mime = MIME.get(p.suffix.lower(), "application/octet-stream")
                fn = urllib.parse.quote(p.name)
                head = {"Content-Disposition": f"attachment; filename*=UTF-8''{fn}", "Content-Length": str(p.stat().st_size)}
                self.send_response(200)
                self.send_header("Content-Type", mime)
                for k, v in head.items():
                    self.send_header(k, v)
                self.end_headers()
                try:
                    with open(p, "rb") as fh:
                        shutil.copyfileobj(fh, self.wfile, 1024 * 1024)
                except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
                    pass
                return
            return self._err("接口不存在", 404)
        except Exception as e:
            log.error("GET %s error: %s\n%s", self.path, e, traceback.format_exc())
            return self._err(f"服务内部错误：{e}", 500)

    # ---------- POST ----------
    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        path = u.path
        qs = urllib.parse.parse_qs(u.query)
        try:
            if path == "/api/upload":
                return self._api_upload(qs)
            if path == "/api/convert":
                return self._api_convert(self._read_json())
            if path == "/api/tool":
                return self._api_tool(self._read_json())
            if path == "/api/open":
                return self._api_open(self._read_json())
            if path == "/api/clear":
                return self._api_clear(self._read_json())
            if path == "/api/shutdown":
                self._json({"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
            return self._err("接口不存在", 404)
        except Exception as e:
            log.error("POST %s error: %s\n%s", self.path, e, traceback.format_exc())
            return self._err(f"服务内部错误：{e}", 500)

    # ---------- 接口实现 ----------
    def _api_upload(self, qs):
        name = _safe_name(urllib.parse.unquote((qs.get("name") or ["file"])[0]))
        data = self._read_body()
        if not data:
            return self._err("文件内容为空")
        fid = uuid.uuid4().hex[:12]
        d = UPLOAD_DIR / fid
        d.mkdir(parents=True, exist_ok=True)
        p = d / name
        p.write_bytes(data)
        ext = engine.canon(p.suffix)
        targets = engine.targets_for(ext)
        with _lock:
            _uploads[fid] = {"path": p, "name": name}
        fam = engine.FAMILY_OF.get(ext, "other")
        self._json({
            "ok": True,
            "id": fid,
            "name": name,
            "size": len(data),
            "ext": ext,
            "family": fam,
            "family_label": engine.FAMILY_LABEL.get(fam, fam),
            "targets": targets,
            "supported": bool(targets),
        })

    def _api_convert(self, body):
        fid = body.get("id") or ""
        target = engine.canon(str(body.get("target") or ""))
        quality = body.get("quality") or "high"
        try:
            dpi = int(body.get("dpi") or 200)
        except Exception:
            dpi = 200
        with _lock:
            rec = _uploads.get(fid)
        if not rec:
            return self._err("上传记录不存在，请重新添加文件", 404)
        if not target:
            return self._err("缺少目标格式")
        src = rec["path"]
        src_ext = engine.canon(src.suffix)
        targets = {t["ext"]: t for t in engine.targets_for(src_ext)}
        if target not in targets:
            return self._err(f"该文件不支持转换为 .{target}")

        out_dir = RESULT_DIR / fid
        out_dir.mkdir(parents=True, exist_ok=True)
        t0 = time.time()
        with _convert_sem:
            try:
                res = engine.convert(src, target, out_dir=out_dir, opts={"quality": quality, "dpi": dpi}, overwrite=True)
            except engine.ConvertError as e:
                log.warning("convert fail %s -> %s: %s", src.name, target, e)
                return self._json({"ok": False, "error": str(e), "id": fid})
            except Exception as e:
                log.error("convert crash %s -> %s: %s\n%s", src.name, target, e, traceback.format_exc())
                return self._json({"ok": False, "error": f"转换异常：{type(e).__name__}: {e}", "id": fid})

        outputs = []
        for p in res["outputs"]:
            p = Path(p)
            tok = _register_download(p)
            outputs.append({
                "name": p.name,
                "path": str(p),
                "size": p.stat().st_size,
                "size_text": _fmt_size(p.stat().st_size),
                "ext": p.suffix.lstrip(".").lower(),
                "url": f"/api/download?f={tok}",
            })
        log.info("convert ok %s -> %s | %s | %.1fs", src.name, target, "→".join(res["route"]), res["elapsed"])
        self._json({
            "ok": True,
            "id": fid,
            "target": target,
            "outputs": outputs,
            "route": res["route"],
            "fidelity": res["fidelity"],
            "elapsed": res["elapsed"],
            "note": res.get("note") or "",
            "verify": res.get("verify"),
            "dir": str(out_dir),
        })

    def _api_tool(self, body):
        """执行 PDF 工具箱中的一个工具：{tool, ids:[上传id...], params:{...}}。"""
        tool_id = str(body.get("tool") or "")
        ids = body.get("ids") or []
        if isinstance(ids, str):
            ids = [ids]
        params = body.get("params") or {}
        if not isinstance(params, dict):
            params = {}
        t = pdftools.get_tool(tool_id)
        if t is None:
            return self._err("未知的工具")
        if t.get("available") is False:
            return self._json({"ok": False, "error": t.get("hint") or "该工具当前不可用"})
        if not ids:
            return self._json({"ok": False, "error": "请先添加要处理的文件"})
        if not t["multi"] and len(ids) > 1:
            return self._json({"ok": False, "error": f"“{t['name']}”一次只能处理 1 个文件，请只保留一个"})
        if len(ids) < int(t.get("min", 1)):
            return self._json({"ok": False, "error": f"“{t['name']}”需要至少 {t.get('min', 1)} 个文件"})
        with _lock:
            recs = [_uploads.get(i) for i in ids]
        if any(r is None for r in recs):
            return self._err("上传记录不存在，请重新添加文件", 404)
        files = [r["path"] for r in recs]
        accept = set(t.get("accept") or [])
        bad = [f for f in files if engine.canon(f.suffix) not in accept]
        if bad:
            exts = "、".join(f".{p.suffix.lstrip('.')}" for p in bad[:4])
            return self._json({"ok": False, "error": f"“{t['name']}”不支持这些文件类型：{exts}"})
        out_dir = RESULT_DIR / str(ids[0]) / f"tool_{tool_id}"
        try:
            shutil.rmtree(out_dir, ignore_errors=True)
        except Exception:
            pass
        out_dir.mkdir(parents=True, exist_ok=True)
        t0 = time.time()
        with _convert_sem:
            try:
                res = pdftools.run(tool_id, files, params, out_dir)
            except pdftools.ToolError as e:
                log.warning("tool fail %s: %s", tool_id, e)
                return self._json({"ok": False, "error": str(e)})
            except Exception as e:
                log.error("tool crash %s: %s\n%s", tool_id, e, traceback.format_exc())
                return self._json({"ok": False, "error": f"工具异常：{type(e).__name__}: {e}"})
        outputs = []
        for p in res["outputs"]:
            p = Path(p)
            if not p.exists():
                continue
            size = p.stat().st_size
            tok = _register_download(p)
            outputs.append({
                "name": p.name, "path": str(p), "size": size, "size_text": _fmt_size(size),
                "ext": p.suffix.lstrip(".").lower(), "url": f"/api/download?f={tok}",
                "pages": res.get("pages") if len(res["outputs"]) == 1 else 1,
            })
        if not outputs:
            return self._json({"ok": False, "error": "工具没有产生输出文件"})
        log.info("tool ok %s | %s | %.1fs", tool_id, res["summary"], res["elapsed"])
        level = res.get("level", "pass")
        verify = {
            "level": level, "ok": level != "fail",
            "pages": res.get("pages") or 1,
            "summary": res.get("summary") or "",
            "checks": res.get("checks") or [],
        }
        self._json({
            "ok": True,
            "tool": tool_id,
            "outputs": outputs,
            "route": [],
            "fidelity": res.get("fidelity", 3),
            "elapsed": res.get("elapsed", round(time.time() - t0, 2)),
            "note": res.get("note") or "",
            "summary": res.get("summary") or "",
            "verify": verify,
            "dir": str(out_dir),
        })

    def _api_thumb(self, qs):
        """输出文件缩略图（PDF 首页 / 图片），用于界面内的结果预览。"""
        tok = (qs.get("f") or [""])[0]
        with _lock:
            p = _downloads.get(tok)
        if not p or not Path(p).exists():
            return self._err("文件不存在或链接已过期", 404)
        p = Path(p)
        try:
            page = max(1, int((qs.get("page") or ["1"])[0]))
        except Exception:
            page = 1
        try:
            w = int((qs.get("w") or ["720"])[0])
        except Exception:
            w = 720
        w = max(160, min(1800, w))
        ext = p.suffix.lower()
        cache = THUMB_DIR / f"{tok}_p{page}_w{w}.png"
        if not cache.exists():
            try:
                if ext == ".pdf":
                    import pymupdf

                    doc = pymupdf.open(str(p))
                    page = min(page, doc.page_count)
                    pg = doc[page - 1]
                    zoom = w / max(1.0, pg.rect.width)
                    pix = pg.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
                    pix.save(str(cache))
                    doc.close()
                elif ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tiff", ".tif", ".ico"):
                    from PIL import Image

                    im = Image.open(p)
                    try:
                        im.seek(0)
                    except Exception:
                        pass
                    if ext == ".ico":
                        im = im.convert("RGBA")
                    has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
                    if has_alpha:
                        bg = Image.new("RGB", im.size, (255, 255, 255))
                        rgba = im.convert("RGBA")
                        bg.paste(rgba, mask=rgba.split()[-1])
                        im = bg
                    else:
                        im = im.convert("RGB")
                    if im.width > w:
                        im = im.resize((w, max(1, round(im.height * w / im.width))), Image.LANCZOS)
                    im.save(str(cache), "PNG")
                else:
                    return self._err("该类型没有可预览的缩略图", 415)
            except Exception as e:
                log.warning("thumb fail %s: %s", p, e)
                return self._err("缩略图生成失败", 500)
        body = cache.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", "image/png")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "private, max-age=3600")
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass
        return

    def _api_open(self, body):
        p = str(body.get("path") or "")
        mode = str(body.get("mode") or "select")  # select 选中文件 / folder 打开目录
        if not p:
            return self._err("缺少路径")
        target = Path(p).resolve()
        root = WORK_DIR.resolve()
        try:
            target.relative_to(root)
        except ValueError:
            return self._err("只允许打开转换工作目录内的文件", 403)
        if not target.exists():
            return self._err("文件或目录不存在", 404)
        try:
            if target.is_dir():
                os.startfile(str(target))  # noqa: S606
            elif mode == "open":
                _open_with_default(target)
            elif mode == "folder":
                os.startfile(str(target.parent))  # noqa: S606
            else:
                subprocess.Popen(["explorer", "/select,", str(target)])
            return self._json({"ok": True})
        except Exception as e:
            return self._err(f"无法打开文件：{e}", 500)

    def _api_clear(self, body):
        fid = str(body.get("id") or "")
        if not fid:
            return self._err("缺少 id")
        with _lock:
            rec = _uploads.pop(fid, None)
        for d in (UPLOAD_DIR / fid, RESULT_DIR / fid):
            shutil.rmtree(d, ignore_errors=True)
        return self._json({"ok": True, "removed": bool(rec)})


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def _port_in_use(port):
    import socket

    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.4)
    try:
        return s.connect_ex((HOST, port)) == 0
    except Exception:
        return False
    finally:
        s.close()


def main(argv=None):
    global PORT
    import argparse

    ap = argparse.ArgumentParser(description="万能格式转换工具 本地服务")
    ap.add_argument("--port", type=int, default=PORT)
    ap.add_argument("--open", action="store_true", help="启动后自动打开浏览器")
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args(argv)

    port = args.port
    if _port_in_use(port):
        # 已有实例在运行：直接打开浏览器即可
        url = f"http://{HOST}:{port}/"
        if args.open and not args.no_browser:
            webbrowser.open(url)
        return 0
    PORT = port
    srv = Server((HOST, port), Handler)
    url = f"http://{HOST}:{port}/"
    log.info("服务启动 %s", url)
    print(f"万能格式转换工具已启动：{url}  （关闭本窗口或点击页面「退出程序」即可停止）")
    if args.open and not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
        log.info("服务已停止")
    return 0


if __name__ == "__main__":
    sys.exit(main())
