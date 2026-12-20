"""PC 作为同步服务端（q16 扫码同步）：手机扫 PC 屏上的二维码，然后走 HTTP 拉/推。

口径与手机端 mobile/app.py 的在线 API 对齐：
    GET  /api/ping                 免口令
    GET  /api/projects             要口令
    GET  /api/project/<名称>        要口令
    POST /api/project/<名称>        要口令
口令放 core.DATA_DIR / "sync_token.txt"，6 位「小写字母+数字」（与手机端同一字符集：
abcdefghjkmnpqrstuvwxyz23456789，去掉易混的 i/l/o）；服务端校验口径与手机端一致。
读写全部走 core；监听默认 0.0.0.0:8801，只在用户显式点开启后才启动。
"""
from __future__ import annotations

import datetime as dt
import json
import secrets
import socket
import threading
import time
import urllib.parse
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from socketserver import ThreadingMixIn

import core
from version import __version__

SCHEMA_VERSION = 2
GENERATOR = "daily-report-pc"
DEFAULT_PORT = 8801
DEFAULT_BIND = "0.0.0.0"
MAX_BODY = 20 * 1024 * 1024

TOKEN_CHARS = "abcdefghjkmnpqrstuvwxyz23456789"   # 生成用：与手机端 secrets 同一字符集（去易混）
_TOKEN_VALID_CHARS = set("abcdefghijklmnopqrstuvwxyz0123456789")  # 校验用：6 位小写字母+数字
TOKEN_LEN = 6

# 与手机端 0.7.2 同一套口令失败退避参数
TOKEN_FAIL_LOCK_AFTER = 5
TOKEN_FAIL_LOCK_HARD_AFTER = 10
TOKEN_FAIL_LOCK_SECONDS = 60
TOKEN_FAIL_LOCK_HARD_SECONDS = 300
_TOKEN_FAILS: dict[str, dict] = {}
_TOKEN_FAILS_LOCK = threading.Lock()

_WRITE_LOCK = threading.RLock()

_REC_KNOWN_KEYS = {
    "date", "stage", "daily", "tomorrow", "issue", "done",
    "rest", "shift", "day_names", "night_names",
}
_PC_EXTRA_KEYS = ("tomorrow_shift", "tomorrow_day", "tomorrow_night")


class PcSyncError(RuntimeError):
    """服务启停失败（带用户看得懂的提示）。"""

    def __init__(self, message: str, hint: str = ""):
        super().__init__(message)
        self.message = message
        self.hint = hint


# --------------------------------------------------------------------------
# 口令（与手机端同字符集、同长度）
# --------------------------------------------------------------------------
def token_path() -> Path:
    return Path(core.DATA_DIR) / "sync_token.txt"


def is_valid_token(text: str) -> bool:
    """校验口径：6 位「小写字母+数字」（a-z0-9），与扫码端口径一致；生成仍用易混字母剔除版。"""
    text = str(text or "")
    return len(text) == TOKEN_LEN and all(ch in _TOKEN_VALID_CHARS for ch in text)


def get_token(create: bool = True) -> str:
    """读口令文件；不存在或内容非法时重新生成 6 位字母数字口令。"""
    p = token_path()
    try:
        text = p.read_text(encoding="utf-8").strip()
    except OSError:
        text = ""
    if is_valid_token(text):
        return text
    if not create:
        return ""
    token = "".join(secrets.choice(TOKEN_CHARS) for _ in range(TOKEN_LEN))
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(token, encoding="utf-8")
    except OSError:
        pass
    return token


# --------------------------------------------------------------------------
# 口令失败退避（按来源地址；回环 127.* 不计、不锁；不把口令写日志/异常）
# --------------------------------------------------------------------------
def _token_now() -> float:
    return time.time()


def _is_loopback(addr: str) -> bool:
    addr = str(addr or "").strip()
    return addr in ("127.0.0.1", "::1", "localhost") or addr.startswith("127.")


def _lock_seconds_for(count: int) -> int:
    if count >= TOKEN_FAIL_LOCK_HARD_AFTER:
        return TOKEN_FAIL_LOCK_HARD_SECONDS
    if count >= TOKEN_FAIL_LOCK_AFTER:
        return TOKEN_FAIL_LOCK_SECONDS
    return 0


def _lock_remaining(source: str) -> int:
    if not source:
        return 0
    with _TOKEN_FAILS_LOCK:
        rec = _TOKEN_FAILS.get(source)
        if not rec:
            return 0
        remain = float(rec.get("until") or 0) - _token_now()
        if remain <= 0:
            return 0
        whole = int(remain)
        return whole + 1 if remain > whole else whole


def _note_token_fail(source: str) -> int:
    if not source:
        return 0
    with _TOKEN_FAILS_LOCK:
        if len(_TOKEN_FAILS) > 256:
            now = _token_now()
            for key in [k for k, v in _TOKEN_FAILS.items()
                        if float(v.get("until") or 0) <= now
                        and int(v.get("count") or 0) < TOKEN_FAIL_LOCK_AFTER]:
                _TOKEN_FAILS.pop(key, None)
        rec = _TOKEN_FAILS.get(source) or {"count": 0, "until": 0.0}
        count = int(rec.get("count") or 0) + 1
        rec["count"] = count
        seconds = _lock_seconds_for(count)
        if seconds:
            rec["until"] = _token_now() + seconds
        _TOKEN_FAILS[source] = rec
    return _lock_remaining(source)


def _reset_token_fail(source: str) -> None:
    if source:
        with _TOKEN_FAILS_LOCK:
            _TOKEN_FAILS.pop(source, None)


def check_token(given: str, source: str) -> tuple[bool, int]:
    """校验口令；返回 (是否通过, 被锁剩余秒数)。回环来源不计失败、不锁。"""
    want = get_token(create=False)
    if not want:
        return False, 0
    src = "" if _is_loopback(source) else str(source or "").strip()
    locked = _lock_remaining(src) > 0
    ok = bool(given) and given == want
    if locked:
        if not ok:
            _note_token_fail(src)
        return False, _lock_remaining(src)
    if ok:
        _reset_token_fail(src)
        return True, 0
    return False, _note_token_fail(src)


# --------------------------------------------------------------------------
# 记录 JSON <-> core 记录（与手机端 rec_to_json / rec_from_json 同构）
# --------------------------------------------------------------------------
def rec_to_json(rec: dict) -> dict:
    out = dict(rec)
    day = rec.get("date")
    out["date"] = day.isoformat() if hasattr(day, "isoformat") else str(day or "")
    out["day_names"] = list(rec.get("day_names") or [])
    out["night_names"] = list(rec.get("night_names") or [])
    if rec.get("extra"):
        out["extra"] = dict(rec["extra"])
    return out


def rec_from_json(data) -> dict | None:
    if not isinstance(data, dict):
        return None
    try:
        day = dt.date.fromisoformat(str(data.get("date", ""))[:10])
    except (ValueError, TypeError):
        return None
    rec = {
        "date": day,
        "stage": str(data.get("stage") or ""),
        "daily": str(data.get("daily") or ""),
        "tomorrow": str(data.get("tomorrow") or ""),
        "issue": str(data.get("issue") or ""),
        "done": str(data.get("done") or core.DONE_OPTIONS[0]),
        "rest": bool(data.get("rest")),
        "shift": bool(data.get("shift")),
        "day_names": [str(x) for x in (data.get("day_names") or []) if str(x).strip()],
        "night_names": [str(x) for x in (data.get("night_names") or []) if str(x).strip()],
    }
    extra = {
        k: v for k, v in data.items()
        if k not in _REC_KNOWN_KEYS and k != "extra" and not str(k).startswith("_")
    }
    if isinstance(data.get("extra"), dict):
        extra.update(data["extra"])
    if extra:
        rec["extra"] = extra
    return rec


def _with_extra(rec: dict, meta: dict) -> dict:
    """把 meta.record_meta 里存的未知字段挂回记录，保证跨端往返不丢。"""
    extra = (meta.get("record_meta") or {}).get(rec["date"].isoformat(), {}).get("extra")
    if extra:
        rec = dict(rec)
        rec["extra"] = dict(extra)
    return rec


def _pc_known_from_extra(extra: dict) -> dict:
    out: dict = {}
    if "tomorrow_shift" in extra:
        out["tomorrow_shift"] = bool(extra["tomorrow_shift"])
    if "tomorrow_day" in extra:
        out["tomorrow_day"] = [str(x) for x in (extra["tomorrow_day"] or [])]
    if "tomorrow_night" in extra:
        out["tomorrow_night"] = [str(x) for x in (extra["tomorrow_night"] or [])]
    return out


def _merge_member_names(meta: dict, names) -> bool:
    fn = getattr(core, "add_members_to_meta", None)
    if fn is not None:
        return bool(fn(meta, names))
    changed = False
    pool = meta.setdefault("members", [])
    for person in names or []:
        person = str(person or "").strip()
        if person and not core.is_placeholder_name(person) and person not in pool:
            pool.append(person)
            changed = True
    return changed


def _iso_now() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def merge_into(name: str, incoming: list[dict], replace: bool,
               meta_in: dict | None = None) -> dict:
    """与手机端 merge_into 同一合并口径（按日期并集；replace=True 以对方为准）。"""
    meta_in = meta_in or {}
    if not core.project_dir(name).exists():
        core.create_project(
            name,
            meta_in.get("contract_days", ""),
            meta_in.get("entry_date", ""),
            meta_in.get("lead", ""),
        )
    records = core.read_records(name)
    meta = core.load_meta(name)
    changed = False
    by_date = {r["date"]: r for r in records}
    added = updated = 0
    for rec in incoming:
        extra = rec.get("extra") or {}
        if rec["date"] in by_date:
            if replace:
                by_date[rec["date"]] = rec
                updated += 1
        else:
            by_date[rec["date"]] = rec
            added += 1
        meta.setdefault("record_meta", {})[rec["date"].isoformat()] = {
            "stage": rec.get("stage", ""),
            "tomorrow": rec.get("tomorrow", ""),
            "done": rec.get("done", core.DONE_OPTIONS[0]),
            "rest": bool(rec.get("rest")),
            **({"extra": dict(extra)} if extra else {}),
            **_pc_known_from_extra(extra),
        }
        if _merge_member_names(
                meta,
                list(rec.get("day_names") or []) + list(rec.get("night_names") or [])):
            changed = True
    if _merge_member_names(meta, meta_in.get("members") or []):
        changed = True
    for key in ("lead", "entry_date", "stage"):
        value = str(meta_in.get(key) or "").strip()
        if value and value != str(meta.get(key) or ""):
            meta[key] = value
            changed = True
    days = meta_in.get("contract_days")
    if days not in (None, "") and meta.get("contract_days") in (None, ""):
        meta["contract_days"] = days
        changed = True
    members = list(meta.get("members") or [])
    status_map = {person: core.normalize_member_status(status, default=status)
                  for person, status in (meta.get("member_status") or {}).items()}
    for person, status in (meta_in.get("member_status") or {}).items():
        person = str(person or "").strip()
        status = core.normalize_member_status(status, default=status)
        if person in members and status and status_map.get(person) != status:
            status_map[person] = status
            changed = True
    meta["member_status"] = status_map
    if added or updated or changed:
        meta["updated_at"] = _iso_now()
        core.save_meta(meta)
        if added or updated:
            core.write_records(name, [by_date[d] for d in sorted(by_date)], meta)
    return {"added": added, "updated": updated, "total": len(by_date),
            "meta_changed": changed}


# --------------------------------------------------------------------------
# 局域网地址 / 二维码内容
# --------------------------------------------------------------------------
def detect_lan_ip() -> str:
    """取本机局域网 IPv4；拿不到返回空串。"""
    try:
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            sock.connect(("10.255.255.255", 1))
            ip = sock.getsockname()[0]
            if ip and not ip.startswith("127.") and ip != "0.0.0.0":
                return ip
        finally:
            sock.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if ip and not ip.startswith("127.") and ip != "0.0.0.0":
                return ip
    except OSError:
        pass
    return ""


def build_qr_text(host_name: str, ip: str, port: int, token: str) -> str:
    """统一同步二维码 JSON（与手机端 q15 同协议，role=pc）。"""
    payload = {
        "app": "daily-report",
        "kind": "sync",
        "v": 1,
        "role": "pc",
        "name": str(host_name or ""),
        "url": f"http://{ip}:{int(port)}",
        "token": str(token or ""),
        "schema": SCHEMA_VERSION,
    }
    return json.dumps(payload, ensure_ascii=False, separators=(",", ":"))


# --------------------------------------------------------------------------
# HTTP 处理
# --------------------------------------------------------------------------
class _Handler(BaseHTTPRequestHandler):
    server_version = "DailyReportPC/" + __version__

    def log_message(self, format, *args):  # noqa: A002 - 与基类签名一致
        return  # 不写访问日志：避免任何口令相关的输出落日志

    def _send_json(self, status: int, payload: dict, headers: dict | None = None) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            for key, value in (headers or {}).items():
                self.send_header(key, str(value))
            self.end_headers()
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, OSError):
            pass

    def _client_addr(self) -> str:
        try:
            return str(self.client_address[0] or "")
        except (IndexError, TypeError):
            return ""

    def _require_token(self) -> bool:
        given = (self.headers.get("X-Sync-Token") or "").strip()
        ok, remain = check_token(given, self._client_addr())
        if ok:
            return True
        if remain > 0:
            self._send_json(429, {
                "ok": False,
                "error": f"口令错误次数过多，请 {remain} 秒后再试",
                "retry_after": remain,
            }, headers={"Retry-After": str(remain)})
        else:
            self._send_json(401, {"ok": False, "error": "同步口令不对"})
        return False

    def _decoded_path(self) -> str:
        raw = self.path.split("?", 1)[0]
        return urllib.parse.unquote(raw)

    def do_GET(self):  # noqa: N802 - 基类命名
        path = self._decoded_path()
        if path == "/api/ping":
            try:
                count = len(core.list_projects())
            except Exception:
                count = 0
            self._send_json(200, {
                "ok": True,
                "version": __version__,
                "needs_token": bool(get_token(create=False)),
                "projects": count,
                "role": "pc",
                "schema": SCHEMA_VERSION,
            })
            return
        if path == "/api/projects":
            if not self._require_token():
                return
            self._handle_projects()
            return
        if path.startswith("/api/project/"):
            if not self._require_token():
                return
            self._handle_get_project(path[len("/api/project/"):])
            return
        self._send_json(404, {"ok": False, "error": "接口不存在"})

    def do_POST(self):  # noqa: N802 - 基类命名
        path = self._decoded_path()
        if not path.startswith("/api/project/"):
            self._send_json(404, {"ok": False, "error": "接口不存在"})
            return
        if not self._require_token():
            return
        self._handle_push_project(path[len("/api/project/"):])

    def _handle_projects(self) -> None:
        with _WRITE_LOCK:
            try:
                core.flush_pending_writes()
            except Exception:
                pass
        items = []
        try:
            metas = core.list_projects()
        except Exception as exc:  # noqa: BLE001
            self._send_json(500, {"ok": False, "error": f"读取项目列表失败：{exc}"})
            return
        for meta in metas:
            name = meta.get("name", "")
            try:
                st = core.project_stats(name, timeout=2.0)
            except Exception:
                st = {}
            items.append({
                "name": name,
                "days": st.get("record_count", 0),
                "person_days": st.get("used_person_days", 0),
                "last": st.get("last_date", ""),
            })
        self._send_json(200, {"ok": True, "projects": items})

    def _handle_get_project(self, name: str) -> None:
        try:
            meta = core.load_meta(name)
        except FileNotFoundError:
            self._send_json(404, {"ok": False, "error": "项目不存在"})
            return
        except Exception as exc:  # noqa: BLE001
            self._send_json(500, {"ok": False, "error": f"读取项目失败：{exc}"})
            return
        with _WRITE_LOCK:
            try:
                core.flush_pending_writes(name)
            except Exception:
                pass
            try:
                records = core.read_records(name)
            except Exception as exc:  # noqa: BLE001
                self._send_json(500, {"ok": False, "error": f"读取记录失败：{exc}"})
                return
        project_meta = {
            "name": meta.get("name", name),
            "contract_days": meta.get("contract_days"),
            "entry_date": meta.get("entry_date", ""),
            "lead": meta.get("lead", ""),
            "stage": meta.get("stage", ""),
            "members": meta.get("members") or [],
            "member_status": {person: core.normalize_member_status(status, default=status)
                              for person, status in (meta.get("member_status") or {}).items()},
        }
        try:
            records_json = [rec_to_json(_with_extra(r, meta)) for r in records]
        except Exception as exc:  # noqa: BLE001
            self._send_json(500, {"ok": False, "error": f"记录序列化失败：{exc}"})
            return
        self._send_json(200, {
            "ok": True,
            "schemaVersion": SCHEMA_VERSION,
            "generator": GENERATOR,
            "meta": project_meta,
            "records": records_json,
        })

    def _handle_push_project(self, name: str) -> None:
        raw_len = self.headers.get("Content-Length")
        if raw_len in (None, ""):
            length = 0
        else:
            try:
                length = int(raw_len)
            except (TypeError, ValueError):
                self._send_json(400, {"ok": False, "error": "Content-Length 无效"})
                return
            if length < 0:
                self._send_json(400, {"ok": False, "error": "Content-Length 无效"})
                return
        if length > MAX_BODY:
            self._send_json(413, {"ok": False, "error": "请求体过大"})
            return
        try:
            body = self.rfile.read(length) if length > 0 else b""
        except OSError:
            self._send_json(400, {"ok": False, "error": "读取请求体失败"})
            return
        if not body:
            payload = {}
        else:
            try:
                payload = json.loads(body.decode("utf-8"))
            except (ValueError, UnicodeDecodeError):
                self._send_json(400, {"ok": False, "error": "请求体不是有效 JSON"})
                return
        if not isinstance(payload, dict):
            self._send_json(400, {"ok": False, "error": "请求体不是 JSON 对象"})
            return
        try:
            remote_version = int(payload.get("schemaVersion") or 1)
        except (TypeError, ValueError):
            remote_version = 1
        if remote_version > SCHEMA_VERSION:
            self._send_json(409, {
                "ok": False,
                "error": (f"对方数据版本过新（{remote_version} > 本机 "
                          f"{SCHEMA_VERSION}），请先升级本机"),
            })
            return
        raw_records = payload.get("records") or []
        if not isinstance(raw_records, list):
            raw_records = []
        incoming = [rec_from_json(r) for r in raw_records]
        incoming = [r for r in incoming if r]
        try:
            with _WRITE_LOCK:
                res = merge_into(name, incoming, bool(payload.get("replace")),
                                 payload.get("meta"))
                try:
                    core.flush_pending_writes(name)
                except Exception:
                    pass
        except ValueError as exc:
            self._send_json(400, {"ok": False, "error": str(exc)})
            return
        except Exception as exc:  # noqa: BLE001
            self._send_json(500, {"ok": False, "error": f"合并写入失败：{exc}"})
            return
        self._send_json(200, {"ok": True, "schemaVersion": SCHEMA_VERSION, **res})


class _ThreadingHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True
    # Windows 上 SO_REUSEADDR 允许抢绑已监听的端口：关掉它，端口占用才会如实报错
    allow_reuse_address = False

    def server_bind(self):
        # Windows 还有一层：仅靠关 SO_REUSEADDR，别的程序先占了 127.0.0.1:port 时
        # 我们绑 0.0.0.0:port 仍可能成功（端口被共享）。SO_EXCLUSIVEADDRUSE 才能
        # 如实报「端口被占用」。
        exclusive = getattr(socket, "SO_EXCLUSIVEADDRUSE", None)
        if exclusive is not None:
            try:
                self.socket.setsockopt(socket.SOL_SOCKET, exclusive, 1)
            except OSError:
                pass
        super().server_bind()


class PcSyncServer:
    """PC 侧同步服务端：显式 start 才监听；stop 立即释放端口。"""

    def __init__(self):
        self._httpd = None
        self._thread = None
        self._bind = ""
        self._port = 0
        self._lock = threading.Lock()

    @property
    def is_running(self) -> bool:
        return self._httpd is not None

    @property
    def port(self) -> int:
        return self._port

    @property
    def bind(self) -> str:
        return self._bind

    def start(self, port: int = DEFAULT_PORT, bind: str = DEFAULT_BIND):
        with self._lock:
            if self._httpd is not None:
                return self
            try:
                port_num = int(port)
            except (TypeError, ValueError):
                raise PcSyncError("端口号不对", "请填 1-65535 的数字")
            if port_num < 0 or port_num > 65535:
                raise PcSyncError("端口号超出范围", "请填 1-65535 的数字")
            try:
                httpd = _ThreadingHTTPServer((bind, port_num), _Handler)
            except OSError as exc:
                raise PcSyncError(
                    f"端口 {port_num} 被占用或无法监听：{exc}",
                    "换一个端口再试（或先关掉占用该端口的程序）")
            self._httpd = httpd
            self._bind = bind
            self._port = int(httpd.server_address[1])
            self._thread = threading.Thread(
                target=httpd.serve_forever, name="pc_sync_server", daemon=True)
            self._thread.start()
            return self

    def stop(self) -> None:
        with self._lock:
            httpd = self._httpd
            thread = self._thread
            self._httpd = None
            self._thread = None
            self._bind = ""
            self._port = 0
        if httpd is not None:
            try:
                httpd.shutdown()
            except Exception:
                pass
            try:
                httpd.server_close()
            except Exception:
                pass
        if thread is not None and thread is not threading.current_thread():
            thread.join(timeout=3.0)
