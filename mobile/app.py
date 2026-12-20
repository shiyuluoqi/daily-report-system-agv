"""每日工作日报 · 手机网页版（v0.1）

设计目标：
  · 数据全部存在手机/本机本地目录（不用服务器），台账仍是 xlsx；
  · 导出「导入格式 xlsx」，拷回电脑直接用日报系统的「直接导入」；
  · 也能把电脑导出的导入模板 xlsx 传进来导入，跟电脑端格式一致；
  · 界面按手机宽度设计，单手可填今日日报。

数据目录优先级：
  1) 环境变量 DAILY_REPORT_PROJECTS（电脑端同款变量）
  2) 环境变量 PY2APK_DATA_DIR（Android 下由运行环境提供）+ /日报数据
  3) 本文件旁边 local_data（电脑上直接跑时用，不碰真实数据）
"""

from __future__ import annotations

import datetime as dt
import hashlib
import io
import json
import os
import secrets
import shutil
import socket
import sys
import tempfile
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path

BASE = Path(__file__).resolve().parent
# 打包进 APK 时 core.py / ledger.py 与本文件同目录；在项目里直接跑时它们在上一级
for _p in (BASE, BASE.parent):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

APP_VERSION = "1.0.2"

# 同步协议版本：包内 manifest.json 与在线 API 都会带上。
# 2 = 增加 manifest + 未知字段原样保留 + xlsx 附带 rest/done 两列
SCHEMA_VERSION = 2
GENERATOR = "daily-report-mobile/1.0.2"
REC_KNOWN_KEYS = {
    "date", "stage", "daily", "tomorrow", "issue", "done",
    "rest", "shift", "day_names", "night_names",
}


def _writable(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".w"
        probe.write_text("1", encoding="utf-8")
        probe.unlink()
        return True
    except Exception:
        return False


def _data_root() -> Path:
    env = os.environ.get("DAILY_REPORT_PROJECTS")
    if env:
        return Path(env).parent
    # 安卓：py2apk 每次安装都会重新解压 files/pyhome，数据绝不能放在里面，
    # 否则换个 APK 版本就把台账清空了。放在 pyhome 的兄弟目录（files/日报数据）。
    probe = BASE
    for _ in range(6):
        if probe.name == "pyhome":
            sibling = probe.parent / "日报数据"
            if _writable(sibling):
                return sibling
            break
        if probe.parent == probe:
            break
        probe = probe.parent
    cands: list[Path] = []
    apk_dir = os.environ.get("PY2APK_DATA_DIR")
    if apk_dir:
        cands.append(Path(apk_dir) / "日报数据")   # Android
    cands.append(BASE / "local_data")             # 电脑上直接跑
    home = os.environ.get("HOME")
    if home:
        cands.append(Path(home) / "日报数据")
    for cand in cands:
        if _writable(cand):
            return cand
    fallback = Path(tempfile.gettempdir()) / "日报数据"
    if _writable(fallback):
        return fallback
    return BASE / "local_data"


DATA_ROOT = _data_root()
os.environ["DAILY_REPORT_PROJECTS"] = str(DATA_ROOT / "projects")

# 0.8.0：PC v4.7+ 起 save_record 默认防抖异步落盘；移动端保存接口对用户返回
# 成功前必须已经落到磁盘（关掉 App 立刻不丢数据），所以在 import core 之前
# 强制同步写（core 在 import 时读这个环境变量，见 core.DEFERRED_WRITE）。
os.environ["DAILY_REPORT_SYNC_WRITES"] = "1"

import core  # noqa: E402  （必须在设置 PROJECTS_DIR 之后导入）

from flask import Flask, abort, redirect, request, send_file, url_for  # noqa: E402

app = Flask(__name__)
PORT = int(os.environ.get("PORT", 5000))
HOST = os.environ.get("MOBILE_HOST", "127.0.0.1")

# 与电脑版共用同一套选项（core 是唯一口径源）
DONE_OPTIONS = list(core.DONE_OPTIONS)

SYNC_TOKEN_FILE = DATA_ROOT / "sync_token.txt"
SYNC_CONF_FILE = DATA_ROOT / "sync.json"
# 本机口令也会种成 cookie，给手机自己的 WebView 用（表单提交带不了自定义头）。
TOKEN_COOKIE = "dr_sync_token"


# --------------------------------------------------------------------------
# 同步：电脑 ↔ 手机（同一局域网，一台跑服务，另一台来拉/推）
# --------------------------------------------------------------------------
def sync_token(create: bool = True) -> str:
    """同步口令：首次调用时生成并写到数据目录，服务端和客户端都用它。"""
    try:
        text = SYNC_TOKEN_FILE.read_text(encoding="utf-8").strip()
        if text:
            return text
    except OSError:
        pass
    if not create:
        return ""
    token = "".join(secrets.choice("abcdefghjkmnpqrstuvwxyz23456789") for _ in range(6))
    try:
        SYNC_TOKEN_FILE.parent.mkdir(parents=True, exist_ok=True)
        SYNC_TOKEN_FILE.write_text(token, encoding="utf-8")
    except OSError:
        pass
    return token


def load_sync_conf() -> dict:
    try:
        return json.loads(SYNC_CONF_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_sync_conf(conf: dict) -> None:
    try:
        SYNC_CONF_FILE.parent.mkdir(parents=True, exist_ok=True)
        SYNC_CONF_FILE.write_text(json.dumps(conf, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


def rec_to_json(rec: dict) -> dict:
    out = dict(rec)
    out["date"] = rec["date"].isoformat()
    out["day_names"] = list(rec.get("day_names") or [])
    out["night_names"] = list(rec.get("night_names") or [])
    if rec.get("extra"):
        out["extra"] = dict(rec["extra"])
    return out


def rec_from_json(data: dict) -> dict | None:
    if not isinstance(data, dict):
        return None
    day = parse_day(str(data.get("date", ""))[:10])
    if day is None:
        return None
    def _names(value) -> list[str]:
        if isinstance(value, str):
            return core.split_names(value)
        if isinstance(value, (list, tuple)):
            return [str(x) for x in value if str(x).strip()]
        return []
    rec = {
        "date": day,
        "stage": str(data.get("stage") or ""),
        "daily": str(data.get("daily") or ""),
        "tomorrow": str(data.get("tomorrow") or ""),
        "issue": str(data.get("issue") or ""),
        "done": str(data.get("done") or DONE_OPTIONS[0]),
        "rest": bool(data.get("rest")),
        "shift": bool(data.get("shift")),
        "day_names": _names(data.get("day_names")),
        "night_names": _names(data.get("night_names")),
    }
    # 不认识的字段原样留着，别丢：存进 extra，回传时再带出去
    extra = {
        k: v for k, v in data.items()
        if k not in REC_KNOWN_KEYS and k != "extra" and not k.startswith("_")
    }
    if isinstance(data.get("extra"), dict):
        extra.update(data["extra"])
    if extra:
        rec["extra"] = extra
    return rec


# 电脑版 read_records() 会从 record_meta 顶层读这几个键，绕一圈同步回来时必须放回顶层，
# 否则数据虽然还在 extra 里，电脑端界面看不到。
PC_EXTRA_KEYS = ("tomorrow_shift", "tomorrow_day", "tomorrow_night")


def _pc_known_from_extra(extra: dict) -> dict:
    out: dict = {}
    if "tomorrow_shift" in extra:
        out["tomorrow_shift"] = bool(extra["tomorrow_shift"])
    if "tomorrow_day" in extra:
        out["tomorrow_day"] = [str(x) for x in (extra["tomorrow_day"] or [])]
    if "tomorrow_night" in extra:
        out["tomorrow_night"] = [str(x) for x in (extra["tomorrow_night"] or [])]
    return out


def _iso_now() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def _parse_iso(value):
    """宽松解析 ISO 时间（电脑版的 generated_at / updated_at 都是这种写法）。"""
    text = str(value or "").strip()
    if not text:
        return None
    try:
        return dt.datetime.fromisoformat(text)
    except ValueError:
        try:
            return dt.datetime.strptime(text[:10], "%Y-%m-%d")
        except ValueError:
            return None


def _fmt_dt(value) -> str:
    stamp = _parse_iso(value) if not isinstance(value, dt.datetime) else value
    return stamp.strftime("%Y-%m-%d %H:%M") if stamp else ""


def _merge_member_names(meta: dict, names) -> bool:
    """把名字并入项目成员池，返回是否有变化。

    优先走 core 的唯一入口 add_members_to_meta（它自带占位符过滤）；
    core 若是旧版没有这个函数，退回 is_placeholder_name 逐个过滤。
    不要在这里另写一套过滤逻辑——散着加正是「无」漏进成员池的根因。
    """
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


def merge_into(name: str, incoming: list[dict], replace: bool, meta_in: dict | None = None) -> dict:
    """把一批记录并进本地项目台账。replace=True 时同一天以对方为准。

    项目参数按电脑版 v4.1 同一套规则合并（core._merge_overview）：
      · lead / entry_date / stage 有值就覆盖；
      · contract_days 只在本地为空时补；
      · 人员取并集，在职状态并进去。
    """
    if "/" in (name or ""):
        raise ValueError("项目名称不能包含斜杠 /")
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
        if not isinstance(rec, dict) or "date" not in rec:
            continue
        if rec["date"] in by_date:
            if not replace:
                # 本地同日记录整条保留：record_meta（明日计划/完成状态/休息标记/
                # stage/extra）也不能被远端覆盖，否则 xlsx 里的日报与 meta 错位。
                # 与电脑版 import_records 跳过已存在日期的口径一致。
                continue
            by_date[rec["date"]] = rec
            updated += 1
        else:
            by_date[rec["date"]] = rec
            added += 1
        meta.setdefault("record_meta", {})[rec["date"].isoformat()] = {
            "stage": rec.get("stage", ""),
            "tomorrow": rec.get("tomorrow", ""),
            "done": rec.get("done", DONE_OPTIONS[0]),
            "rest": bool(rec.get("rest")),
            **({"extra": dict(rec["extra"])} if rec.get("extra") else {}),
            **_pc_known_from_extra(rec.get("extra") or {}),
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
    # 状态只并给「此刻仍在成员池里的人」，与电脑版 core._merge_overview 同一口径。
    # 池子刚被上面的入口清洗过，占位符已不在 members 里，因此来件里的「无/空」等
    # 幽灵键不会借这条通道又被并回来。
    members = list(meta.get("members") or [])
    status_map = dict(meta.get("member_status") or {})
    for person, status in (meta_in.get("member_status") or {}).items():
        person = str(person or "").strip()
        status = _normalize_member_status_value(status) if status else status
        if person in members and status and status_map.get(person) != status:
            status_map[person] = status
            changed = True
    meta["member_status"] = status_map
    if added or updated or changed:
        meta["updated_at"] = _iso_now()     # 与电脑版一致：合并完就把本项目的修改时间推到当下
        core.save_meta(meta)
        if added or updated:
            core.write_records(name, [by_date[d] for d in sorted(by_date)], meta)
    return {"added": added, "updated": updated, "total": len(by_date),
            "meta_changed": changed}


def http_json(url: str, token: str = "", payload=None, timeout: float = 8.0):
    headers = {"X-Sync-Token": token}
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=data, headers=headers,
                                 method="POST" if payload is not None else "GET")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


# --------------------------------------------------------------------------
# 口令失败退避（APK-08 / 0.7.2）
#
# 6 位口令空间不大，开着局域网访问时不做限速就能被慢慢猜。这里按「失败来源
# 地址」计数：连续失败到阈值就锁一段时间，锁定期内口令对也不放行（否则猜中
# 一次就能立刻通行，退避等于没有）。
#   · 回环（手机自己的 WebView / adb forward）不计、不锁 —— 否则手机自己做
#     同步会被自己锁死。
#   · 进程内字典，重启清零；本轮明确不落盘（避免口令相关的可持久化状态）。
#   · 只记「来源 + 计数 + 解锁时刻」，不记口令，也不把口令写日志/异常。
# 阈值写成常量，测试直接改常量与时钟，不用真的等 60 秒。
# --------------------------------------------------------------------------
TOKEN_FAIL_LOCK_AFTER = 5           # 连续失败到几次开始锁
TOKEN_FAIL_LOCK_HARD_AFTER = 10     # 连续失败到几次改用长锁
TOKEN_FAIL_LOCK_SECONDS = 60        # 短锁秒数
TOKEN_FAIL_LOCK_HARD_SECONDS = 300  # 长锁秒数

_TOKEN_FAILS: dict[str, dict] = {}


def _token_now() -> float:
    """当前时间戳（秒）。抽成函数是为了测试能把时钟往前拨，不用真等。"""
    return time.time()


def _fail_source() -> str:
    """失败计数键 = 来源地址；回环返回空串（空串一律不计、不锁）。"""
    if _is_loopback():
        return ""
    return (request.remote_addr or "").strip()


def _lock_seconds_for(count: int) -> int:
    """连续失败 count 次该锁多久；0 = 不锁。"""
    if count >= TOKEN_FAIL_LOCK_HARD_AFTER:
        return TOKEN_FAIL_LOCK_HARD_SECONDS
    if count >= TOKEN_FAIL_LOCK_AFTER:
        return TOKEN_FAIL_LOCK_SECONDS
    return 0


def _lock_remaining(source: str) -> int:
    """该来源还剩几秒解锁；0 = 没锁（含回环/无记录）。"""
    if not source:
        return 0
    rec = _TOKEN_FAILS.get(source)
    if not rec:
        return 0
    remain = float(rec.get("until") or 0) - _token_now()
    if remain <= 0:
        return 0
    whole = int(remain)
    return whole + 1 if remain > whole else whole


def _note_token_fail(source: str) -> int:
    """记一次失败，必要时上锁；返回剩余锁定秒数（0 = 还没到阈值）。"""
    if not source:
        return 0
    if len(_TOKEN_FAILS) > 256:
        # 只是防内存无界增长：丢掉已经解锁且计数很低的来源
        now = _token_now()
        for key in [k for k, v in _TOKEN_FAILS.items()
                    if float(v.get("until") or 0) <= now and int(v.get("count") or 0) < TOKEN_FAIL_LOCK_AFTER]:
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
    """成功一次即清零（连错 4 次 + 对 1 次 + 再错 4 次不该被锁）。"""
    if source:
        _TOKEN_FAILS.pop(source, None)


def _check_token() -> bool:
    want = sync_token()
    if not want:
        return True
    source = _fail_source()
    locked = _lock_remaining(source) > 0
    # 五种取法任一命中即通过（不能写成 or 链：or 会在第一个非空值处停下，
    # 而「从电脑地址导入」的表单里同时带着电脑口令 token 和本机口令 my_token，
    # 一旦先命中电脑口令就永远比不过本机口令，功能直接坏）。
    #   · X-Sync-Token：电脑端 / PC 一键同步走这条
    #   · ?token=     ：浏览器里手工打开时用
    #   · my_token    ：手机页面表单的「本机口令」（入站校验用）
    #   · token        ：手机页面表单的「电脑口令」位（出站拉包用，仅兜底）
    #   · cookie       ：服务端给 WebView 种下的，让手机页面零改动
    candidates = (
        request.headers.get("X-Sync-Token"),
        request.args.get("token"),
        request.form.get("my_token"),
        request.form.get("token"),
        request.cookies.get(TOKEN_COOKIE),
    )
    ok = any(value == want for value in candidates if value)
    if locked:
        # 锁定期内即使口令正确也拒绝（让「猜中一次就通行」不成立）。
        # 但锁定期内**继续猜错**仍然计数：连错到 10 次要升级成 300 秒长锁，
        # 否则被锁后怎么打都是同一个 60 秒，暴力方等着就行。
        if not ok:
            _note_token_fail(source)
        return False
    if ok:
        _reset_token_fail(source)   # 成功一次即清零
        return True
    _note_token_fail(source)
    return False


# --------------------------------------------------------------------------
# 全局访问守卫（APK-06）
#
# 手机自己的 WebView 访问的是 127.0.0.1，而 adb forward 过来的请求在手机侧看
# remote_addr 同样是 127.0.0.1 —— 这两种都是「本机自己人」，放行；
# 一旦开了「允许局域网访问」，同网段来的请求 remote_addr 是局域网 IP，
# 就一律要求口令。这样写而不是给每个端点贴校验，是为了不漏门。
# --------------------------------------------------------------------------

# 免口令白名单：只留探活，供电脑/手机互相判断在线状态
GUARD_OPEN_PATHS = frozenset({"/health", "/api/ping", "/favicon.ico"})


def _is_loopback() -> bool:
    """请求是不是来自本机（WebView 或 adb forward）。"""
    addr = (request.remote_addr or "").strip()
    return addr in ("127.0.0.1", "::1", "localhost") or addr.startswith("127.")


def _deny_guard():
    """拒绝：API 走 JSON，页面走结果页，一律 401。

    被退避锁住时文案换成「口令错误次数过多，请 N 秒后再试」，并在响应体里带
    retry_after（秒），同时给标准头 Retry-After —— API 调用方读字段、浏览器读文案。
    """
    remain = _lock_remaining(_fail_source())
    if remain > 0:
        msg = f"口令错误次数过多，请 {remain} 秒后再试"
        tips = [
            f"这个来源连续输错口令，已锁定 {remain} 秒",
            "手机 App 自己的访问不受影响（回环不计次数）",
        ]
    else:
        msg = "同步口令不对"
        tips = [
            "这个地址需要同步口令才能访问",
            "在请求头加 X-Sync-Token，或 URL 带 ?token=，或表单带 token / my_token",
            "口令在手机 App「同步」页里（点「点此显示」）",
        ]
    if request.path.startswith("/api/") or _wants_json():
        payload = {"ok": False, "error": msg}
        if remain > 0:
            payload["retry_after"] = remain
            payload["lines"] = [msg] + tips
        resp = app.response_class(json.dumps(payload, ensure_ascii=False),
                                  mimetype="application/json")
    else:
        # _sync_result 在页面分支返回的是 HTML 字符串，必须先包成响应对象
        # 才能改状态码（直接 str.status_code = 401 会 AttributeError → 500）
        resp = app.make_response(_sync_result(msg, tips, ok=False))
    resp.status_code = 401
    if remain > 0:
        resp.headers["Retry-After"] = str(remain)
    return resp


@app.before_request
def _access_guard():
    if request.path in GUARD_OPEN_PATHS:
        return None
    if _is_loopback():
        return None
    if _check_token():
        return None
    return _deny_guard()


@app.after_request
def _plant_token_cookie(resp):
    """本机访问时把口令种进 cookie，手机 WebView 后续的表单/链接就不用改模板。"""
    want = sync_token()
    if not want or not _is_loopback():
        return resp
    if request.cookies.get(TOKEN_COOKIE) == want:
        return resp
    if (resp.mimetype or "").startswith("text/html"):
        resp.set_cookie(TOKEN_COOKIE, want, max_age=365 * 24 * 3600,
                        httponly=True, samesite="Lax")
    return resp


def allow_lan() -> bool:
    """「允许局域网访问」开关，存在 sync.json 里，改完重启生效。"""
    return bool(load_sync_conf().get("allow_lan"))


def effective_host() -> str:
    """实际监听地址：环境变量显式指定优先，否则看开关，默认只听本机。"""
    env = (os.environ.get("MOBILE_HOST") or "").strip()
    if env and env not in ("127.0.0.1", "localhost"):
        return env
    return "0.0.0.0" if allow_lan() else "127.0.0.1"


# --------------------------------------------------------------------------
# 扫码同步（v0.9.0 / q15）：统一二维码 JSON、回环保护的二维码接口、
# 原生扫码结果中继（WebView 无 JS 桥，靠 localhost 一次性 nonce 接力）
# --------------------------------------------------------------------------
SCAN_PENDING_TTL = 120.0
_SCAN_LOCK = threading.Lock()
_SCAN = {"nonce": "", "requested_at": 0.0, "result": None}


def _lan_ip() -> str:
    """本机局域网 IPv4；仅当当前监听不是回环时才返回（HOST 默认仍 127.0.0.1）。"""
    host = effective_host()
    if host in ("127.0.0.1", "localhost", "::1"):
        return ""
    if host not in ("0.0.0.0", "::"):
        return host
    ip = ""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.connect(("10.255.255.255", 1))   # 不发包，只为取路由源地址
            ip = s.getsockname()[0]
        finally:
            s.close()
    except OSError:
        ip = ""
    if not ip or ip.startswith("127.") or ip.startswith("169.254."):
        ip = ""
        try:
            for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
                cand = info[4][0]
                if cand and not cand.startswith("127.") and not cand.startswith("169.254."):
                    ip = cand
                    break
        except OSError:
            ip = ""
    return ip


def sync_qr_ready() -> tuple[bool, str]:
    """能否给别的设备展示二维码：必须已开局域网访问（实际监听非回环）且有 LAN IP。"""
    if effective_host() in ("127.0.0.1", "localhost", "::1"):
        return False, "当前是「仅本机（安全默认）」。先到「设置」勾选「允许局域网访问」，重启 App 后再来显示二维码。"
    if not _lan_ip():
        return False, "没拿到本机的局域网 IP：请先连上和对方同一个 Wi-Fi / 热点，再来显示二维码。"
    return True, ""


def sync_qr_payload() -> dict:
    """统一同步二维码 JSON（手机/电脑同一协议）。"""
    ip = _lan_ip()
    return {
        "app": "daily-report",
        "kind": "sync",
        "v": 1,
        "role": "phone",
        "name": "手机版",
        "url": f"http://{ip}:{PORT}",
        "token": sync_token(),
        "schema": SCHEMA_VERSION,
    }


def build_sync_qr_text() -> str:
    return json.dumps(sync_qr_payload(), ensure_ascii=False, separators=(",", ":"))


def parse_sync_qr(text: str) -> tuple[dict | None, str]:
    """解析统一同步二维码，返回 (data, 错误文案)。坏码/非本应用码/版本过新分别给文案。"""
    try:
        data = json.loads((text or "").strip())
    except (ValueError, TypeError):
        return None, "不是本应用的同步码"
    if not isinstance(data, dict):
        return None, "不是本应用的同步码"
    if data.get("app") != "daily-report" or data.get("kind") != "sync":
        return None, "不是本应用的同步码"
    try:
        ver = int(data.get("v") or 0)
        schema = int(data.get("schema") or 0)
    except (TypeError, ValueError):
        return None, "不是本应用的同步码"
    if ver > 1:
        return None, "同步码版本过新，请先升级本应用"
    if schema > SCHEMA_VERSION:
        return None, "对方数据版本过新，请先升级本应用"
    role = str(data.get("role") or "")
    if role not in ("phone", "pc"):
        return None, "不是本应用的同步码"
    url = str(data.get("url") or "").strip().rstrip("/")
    token = str(data.get("token") or "").strip()
    if not url.startswith(("http://", "https://")) or len(token) != 6:
        return None, "不是本应用的同步码"
    return {
        "role": role,
        "name": str(data.get("name") or ""),
        "url": url,
        "token": token,
        "schema": schema,
    }, ""


def _qr_svg(text: str) -> bytes:
    """纯包 qrcode 生成 SVG（不引 Pillow）。"""
    import qrcode
    import qrcode.image.svg
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,
                       box_size=10, border=2)
    qr.add_data(text)
    qr.make(fit=True)
    img = qr.make_image(image_factory=qrcode.image.svg.SvgPathImage)
    buf = io.BytesIO()
    img.save(buf)
    return buf.getvalue()


def _scan_expired() -> bool:
    return not _SCAN["nonce"] or (time.time() - float(_SCAN["requested_at"] or 0)) > SCAN_PENDING_TTL


# --------------------------------------------------------------------------
# 页面骨架
# --------------------------------------------------------------------------
CSS = """
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;font:16px/1.55 -apple-system,"PingFang SC","Microsoft YaHei",Roboto,sans-serif;
     background:#f4f6f9;color:#1b2733;padding-bottom:84px}
a{color:#1a68d1;text-decoration:none}
header{position:sticky;top:0;z-index:9;background:#1f6fd0;color:#fff;padding:12px 14px;
       padding-top:calc(12px + env(safe-area-inset-top));display:flex;align-items:center;gap:10px}
header .t{font-size:17px;font-weight:600;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
header a{color:#fff;font-size:15px;opacity:.92}
main{padding:12px 12px 8px}
.card{background:#fff;border-radius:14px;padding:14px;margin-bottom:12px;
      box-shadow:0 1px 3px rgba(16,34,58,.08)}
.card h3{margin:0 0 10px;font-size:15px;color:#5b6b7c;font-weight:600}
.row{display:flex;justify-content:space-between;align-items:baseline;gap:10px;padding:7px 0;
     border-bottom:1px solid #eef2f6}
.row:last-child{border-bottom:none}
.row .k{color:#6b7c8f;font-size:14px}
.row .v{font-size:15px;font-weight:600}
.big{font-size:22px;font-weight:700;color:#1f6fd0}
label{display:block;font-size:14px;color:#5b6b7c;margin:12px 0 6px}
input[type=text],input[type=date],input[type=number],textarea,select{
  width:100%;padding:12px;font-size:16px;border:1px solid #d5dee7;border-radius:10px;
  background:#fbfcfe;color:#1b2733;font-family:inherit}
textarea{min-height:92px;resize:vertical;line-height:1.5}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:4px}
.chip{display:inline-flex;align-items:center;gap:6px;padding:9px 13px;border-radius:20px;
      background:#eef3f9;border:1px solid #dbe5ef;font-size:15px;color:#33465a}
.chip input{display:none}
.chip.on{background:#1f6fd0;border-color:#1f6fd0;color:#fff}
.btn{display:block;width:100%;padding:14px;border:none;border-radius:12px;font-size:17px;
     font-weight:600;color:#fff;background:#1f6fd0;margin-top:14px}
.btn.ghost{background:#e9eef5;color:#1b2733}
.btn.danger{background:#fdeceb;color:#c0392b}
.btn.small{padding:10px;font-size:15px;margin-top:8px}
.bar{position:fixed;left:0;right:0;bottom:0;background:#fff;padding:10px 12px;
     padding-bottom:calc(10px + env(safe-area-inset-bottom));box-shadow:0 -1px 6px rgba(16,34,58,.1)}
.bar .btn{margin-top:0}
.muted{color:#8496a8;font-size:13px}
.tag{display:inline-block;padding:2px 8px;border-radius:6px;background:#eef3f9;
     color:#5b6b7c;font-size:12px;margin-left:6px}
.tag.rest{background:#fff4e0;color:#a86a00}
.tag.off{background:#fdeceb;color:#c0392b}
.list a{display:block;padding:10px 0;border-bottom:1px solid #eef2f6;color:#1b2733}
.list a:last-child{border-bottom:none}
.empty{text-align:center;color:#8496a8;padding:26px 0;font-size:15px}
.hint{background:#eef6ff;border-left:3px solid #1f6fd0;padding:10px 12px;border-radius:8px;
      font-size:14px;color:#3a4d61;margin-bottom:12px}
.ok{background:#eaf7ee;border-left:3px solid #2e9e57;padding:10px 12px;border-radius:8px;
    font-size:14px;color:#1f6b3c;margin-bottom:12px}
.err{background:#fdecec;border-left:3px solid #c0392b;padding:10px 12px;border-radius:8px;
     font-size:14px;color:#8c2b20;margin-bottom:12px}
.home-head{padding:18px 4px 6px}
.home-title{font-size:26px;font-weight:800;color:#1b2733}
.home-sub{color:#8496a8;font-size:14px;margin-top:6px}
.entry-no{display:inline-block;background:#e8f1fb;color:#1a68d1;font-size:12px;font-weight:700;
          padding:2px 8px;border-radius:6px;margin-bottom:8px}
.entry-title{font-size:18px;font-weight:700;margin-bottom:6px}
.steps .st{display:flex;gap:10px;align-items:flex-start;padding:6px 0}
.steps .no{background:#eef3f9;color:#1a68d1;font-size:12px;font-weight:700;border-radius:4px;
           padding:1px 7px;flex:none;margin-top:2px}
.steps .ti{font-weight:600;font-size:14px}
.steps .de{color:#8496a8;font-size:12px}
.selwrap{position:relative}
.selbtn{width:100%;text-align:left;padding:12px;font-size:16px;border:1px solid #d5dee7;border-radius:10px;
        background:#fbfcfe;color:#1b2733;font-family:inherit}
.selbtn:after{content:"▾";float:right;color:#8496a8}
.selmenu{display:none;position:absolute;left:0;right:0;top:100%;z-index:20;background:#fff;
         border:1px solid #d5dee7;border-radius:10px;box-shadow:0 4px 14px rgba(16,34,58,.15);overflow:hidden}
.selmenu.open{display:block}
.selmenu button{display:block;width:100%;text-align:left;padding:12px 14px;border:none;background:#fff;
                font-size:16px;font-family:inherit;color:#1b2733}
.selmenu button.sel{background:#e8f1fb;color:#1a68d1;font-weight:600}
.grey{background:#eef1f4 !important;color:#93a3b3 !important}
.modal{display:none;position:fixed;left:0;right:0;top:0;bottom:0;z-index:50;
       background:rgba(12,22,36,.45);align-items:flex-end;justify-content:center}
.modal.open{display:flex}
.sheet{background:#fff;width:100%;border-radius:16px 16px 0 0;padding:16px 14px 22px}
.sheet .sheet-title{font-weight:700;font-size:16px;margin-bottom:10px;text-align:center;color:#1b2733}
"""

JS = """
document.addEventListener('click', function (e) {
  var chip = e.target.closest('.chip');
  if (chip && chip.querySelector('input')) {
    e.preventDefault();
    var box = chip.querySelector('input');
    if (box.disabled) { return; }
    box.checked = !box.checked;
    chip.classList.toggle('on', box.checked);
    try { chip.dispatchEvent(new Event('chipchange', {bubbles: true})); } catch (err) {}
    return;
  }
});
"""

# 今日日报表单的页内脚本：白夜班互斥、人员 chips 与手填框实时双向同步、
# 阶段自绘下拉（不触发原生 select 弹框）、今天休息锁定内容。
FORM_JS = r"""
(function () {
  var f = document.getElementById('f');
  if (!f) return;
  function parseNames(v) {
    return (v || '').replace(/[、，,;；\s]+/g, ' ').split(/\s+/).filter(Boolean);
  }
  function readText(field) {
    var input = f.querySelector('input[name="' + field + '"]');
    return input ? parseNames(input.value) : [];
  }
  function writeText(field, arr) {
    var input = f.querySelector('input[name="' + field + '"]');
    if (input) input.value = arr.join('、');
  }
  function namesOf(field) {
    var arr = readText(field);
    Array.prototype.forEach.call(f.querySelectorAll('input[name="' + field + '_pick"]:checked'), function (c) {
      if (arr.indexOf(c.value) < 0) arr.push(c.value);
    });
    return arr;
  }
  function setChips(field, arr) {
    Array.prototype.forEach.call(f.querySelectorAll('input[name="' + field + '_pick"]'), function (c) {
      var on = arr.indexOf(c.value) >= 0;
      c.checked = on;
      var chip = c.closest('.chip');
      if (chip) chip.classList.toggle('on', on);
    });
  }
  // q36：两组出勤互相独立 —— 今日（day_names/night_names）与明日（tomorrow_day/tomorrow_night）。
  // 组内白夜班互斥、手填框与 chips 双向同步；两组之间不互相影响。
  var PAIRS = [
    { day: 'day_names', night: 'night_names', shiftBox: 'shiftBox', nightBox: 'nightBox',
      dayLabel: 'dayLabel', dayText: '今日出勤人员', shiftText: '白班出勤人员' },
    { day: 'tomorrow_day', night: 'tomorrow_night', shiftBox: 'tmShiftBox', nightBox: 'tmNightBox',
      dayLabel: 'tmDayLabel', dayText: '明日出勤人员', shiftText: '明日白班人员' }
  ];
  function pairOf(field) {
    for (var i = 0; i < PAIRS.length; i++) {
      if (PAIRS[i].day === field || PAIRS[i].night === field) return PAIRS[i];
    }
    return null;
  }
  function otherField(field) {
    var p = pairOf(field);
    if (!p) return field;
    return field === p.day ? p.night : p.day;
  }
  // 手填框变化：chips 实时跟着勾/不勾；同一人不再留在另一侧（白夜班互斥）
  function onTextEdit(field) {
    var arr = readText(field);
    setChips(field, arr);
    var other = otherField(field);
    var otherArr = readText(other).filter(function (m) { return arr.indexOf(m) < 0; });
    writeText(other, otherArr);
    setChips(other, otherArr);
  }
  // 点 chip：取消时把该人从手填框里删掉；勾上时加入手填框；另一侧同名一并移除
  // （旧逻辑取「手填框 ∪ 已勾 chip」的并集，取消后手填框仍留着名字，导致永远取消不了）
  function onChipToggle(field, name, checked) {
    var arr = readText(field).filter(function (m) { return m !== name; });
    if (checked) arr.push(name);
    writeText(field, arr);
    setChips(field, arr);
    if (checked) {
      var other = otherField(field);
      var otherArr = readText(other).filter(function (m) { return m !== name; });
      writeText(other, otherArr);
      setChips(other, otherArr);
    }
  }
  // 把手填框与 chips 对齐（初始化 / 取消休息后恢复）：白班优先，同人从夜班移走
  function initPair(p) {
    var day = namesOf(p.day);
    writeText(p.day, day);
    setChips(p.day, day);
    var night = namesOf(p.night).filter(function (m) { return day.indexOf(m) < 0; });
    writeText(p.night, night);
    setChips(p.night, night);
  }
  function initNames() {
    PAIRS.forEach(initPair);
  }
  initNames();
  PAIRS.forEach(function (p) {
    [p.day, p.night].forEach(function (field) {
      var input = f.querySelector('input[name="' + field + '"]');
      if (input) input.addEventListener('input', function () { onTextEdit(field); });
      Array.prototype.forEach.call(f.querySelectorAll('input[name="' + field + '_pick"]'), function (el) {
        el.addEventListener('change', function () { onChipToggle(field, el.value, el.checked); });
      });
    });
  });
  var stageBtn = f.querySelector('#stageBtn');
  var stageMenu = f.querySelector('#stageMenu');
  var stageInput = f.querySelector('#stageInput');
  function closeStage() { if (stageMenu) stageMenu.classList.remove('open'); }
  function syncShift() {
    PAIRS.forEach(function (p) {
      var sb = f.querySelector('#' + p.shiftBox);
      var nb = f.querySelector('#' + p.nightBox);
      if (sb && nb) nb.style.display = sb.checked ? 'block' : 'none';
      var lb = f.querySelector('#' + p.dayLabel);
      if (lb) lb.textContent = sb && sb.checked ? p.shiftText : p.dayText;
    });
  }
  function syncRest() {
    var rb = f.querySelector('#restBox');
    var rest = !!(rb && rb.checked);
    Array.prototype.forEach.call(f.querySelectorAll('.content'), function (el) {
      if (rest) { el.value = ''; el.disabled = true; el.classList.add('grey'); }
      else { el.disabled = false; el.classList.remove('grey'); }
    });
    Array.prototype.forEach.call(
      f.querySelectorAll('#attendBox input, #tmAttendBox input, #shiftBox, #tmShiftBox'),
      function (el) {
      el.disabled = rest;
      el.classList.toggle('grey', rest);
      if (rest && el.type === 'checkbox') {
        el.checked = false;
        var chip = el.closest('.chip');
        if (chip) chip.classList.remove('on');
      }
    });
    if (stageBtn) stageBtn.disabled = rest;
    var hint = f.querySelector('#restHint');
    if (hint) hint.style.display = rest ? 'block' : 'none';
    if (!rest) { syncShift(); initNames(); }
  }
  f.addEventListener('chipchange', function (e) {
    var chip = e.target.closest ? e.target.closest('.chip') : null;
    if (!chip) return;
    var box = chip.querySelector('input');
    if (!box) return;
    var pick = box.name.match(/^(day_names|night_names|tomorrow_day|tomorrow_night)_pick$/);
    if (pick) onChipToggle(pick[1], box.value, box.checked);
    if (box.id === 'shiftBox' || box.id === 'tmShiftBox') syncShift();
    if (box.id === 'restBox') syncRest();
  });
  if (stageBtn && stageMenu && stageInput) {
    stageBtn.addEventListener('click', function (e) {
      e.preventDefault();
      if (!stageBtn.disabled) stageMenu.classList.toggle('open');
    });
    Array.prototype.forEach.call(stageMenu.querySelectorAll('button'), function (b) {
      b.addEventListener('click', function (e) {
        e.preventDefault();
        stageInput.value = b.getAttribute('data-value');
        stageBtn.textContent = b.textContent;
        Array.prototype.forEach.call(stageMenu.querySelectorAll('button'), function (x) {
          x.classList.toggle('sel', x === b);
        });
        closeStage();
      });
    });
    document.addEventListener('click', function (e) {
      if (!(stageBtn.contains(e.target) || stageMenu.contains(e.target))) closeStage();
    });
  }
  // 保存：必填项不过 / 日期为空时给页面内可见提示（WebView 里原生校验气泡可能不显示，像「点了没反应」）
  function showFormError(msg) {
    var box = f.querySelector('#fErr');
    if (!box) {
      box = document.createElement('div');
      box.id = 'fErr';
      box.className = 'err';
      f.insertBefore(box, f.firstChild);
    }
    box.textContent = msg;
    box.style.display = 'block';
    try { box.scrollIntoView({ block: 'center' }); } catch (err) {}
  }
  var dateInput = f.querySelector('input[name="date"]');
  if (dateInput) dateInput.addEventListener('invalid', function () {
    showFormError('日期为空或格式不对：请重新选择日期');
  });
  var saveBtn = f.querySelector('button[type="submit"]');
  if (saveBtn) saveBtn.addEventListener('click', function (e) {
    if (dateInput && !dateInput.value) {
      e.preventDefault();
      showFormError('日期为空或格式不对：请重新选择日期');
    }
  });
  f.addEventListener('submit', function (e) {
    if (!saveBtn) return;
    if (saveBtn.getAttribute('data-busy') === '1') { e.preventDefault(); return; }
    saveBtn.setAttribute('data-busy', '1');
    saveBtn.textContent = '保存中…';
    // 万一提交没跳走（网络/服务异常），6 秒后恢复按钮，避免一直卡在「保存中…」
    setTimeout(function () {
      saveBtn.removeAttribute('data-busy');
      saveBtn.textContent = '保存';
    }, 6000);
  });
  syncRest();
})();
"""


def layout(title: str, body: str, back: str | None = None, version: str = "",
           head_extra: str = "") -> str:
    back_html = f'<a href="{back}">‹ 返回</a>' if back else ""
    return f"""<!doctype html>
<html lang="zh-CN"><head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#1f6fd0">
<title>{q(title)}</title><style>{CSS}</style>{head_extra}</head>
<body>
<header>{back_html}<div class="t">{q(title)}</div><a href="/about">设置</a></header>
<main>{body}</main>
<footer class="muted" style="text-align:center;padding:8px">{version or ('日报手机版 v' + APP_VERSION)}</footer>
<script>{JS}</script>
</body></html>"""


def q(v: str | None) -> str:
    return ((v or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("'", "&#39;"))


def _uname(name: str | None) -> str:
    """项目名放进 URL 路径段时的编码（# % & + 空格 等必须编码，否则链接会断）。"""
    return urllib.parse.quote(name or "", safe="")


def parse_day(text: str | None) -> dt.date | None:
    try:
        return dt.datetime.strptime((text or "").strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def is_rest(rec: dict) -> bool:
    return bool(rec.get("rest"))


def week_cn(day: dt.date) -> str:
    return "周" + "一二三四五六日"[day.weekday()]


# --------------------------------------------------------------------------
# 首页：与电脑版一致的两个入口（新建项目日报 / 项目日报）
# --------------------------------------------------------------------------
@app.get("/")
def index():
    items = core.list_projects()
    body = f"""<div class="home-head">
  <div class="home-title">每日工作日报</div>
  <div class="home-sub">项目台账 · 日报填写 · 补写与导入</div>
</div>
<div class="card">
  <div class="entry-no">01</div>
  <div class="entry-title">新建项目日报</div>
  <div class="muted">录入项目名称、合同人天、入场时间与负责人，生成「项目名称+日报」的 Excel 台账文件。</div>
  <a class="btn" href="/new">＋ 创建新项目</a>
</div>
<div class="card">
  <div class="entry-no">02</div>
  <div class="entry-title">项目日报</div>
  <div class="muted">当前共有 {len(items)} 个项目。选择项目后可填写今日日报、补写历史日报或导入其他项目日报。</div>
  <a class="btn" href="/projects">打开项目列表</a>
</div>
<div class="card">
  <h3>使用流程</h3>
  <div class="steps">
    <div class="st"><span class="no">1</span><div><div class="ti">创建项目</div><div class="de">填写名称、合同人天、入场时间与负责人，生成台账。</div></div></div>
    <div class="st"><span class="no">2</span><div><div class="ti">填写今日日报</div><div class="de">内容栏自动增高，出勤人员排班，人数自动统计。</div></div></div>
    <div class="st"><span class="no">3</span><div><div class="ti">补写与导入</div><div class="de">选择已填日期补写，其他项目日报一键导入。</div></div></div>
  </div>
</div>
<div class="card">
  <h3>小提示</h3>
  <div class="muted">· 台账保存为「项目名称日报.xlsx」，可直接用 Excel 打开查看或打印。</div>
  <div class="muted">· 除日期外，每天默认沿用前一天内容；补写时出勤人员保持不变。</div>
  <div class="muted">· 出勤人员分白班/夜班，同一人不会同时出现在两个班次。</div>
</div>
<a class="btn ghost" href="/sync">⇅ 同步</a>
<div class="muted" style="margin-top:14px;text-align:center">数据位置：{q(str(DATA_ROOT))}</div>"""
    return layout("每日工作日报", body)


@app.get("/projects")
def projects_list():
    items = core.list_projects()
    cards = []
    for meta in items:
        name = meta.get("name", "")
        st = {}
        try:
            st = core.project_stats(name, timeout=2.0)
            days = st.get("record_count", 0)
            pd = st.get("used_person_days", 0)
            last = st.get("last_date") or "—"
        except Exception:
            days, pd, last = 0, 0, "—"
        contract = meta.get("contract_days") or "—"
        warn = ' <span class="tag off">统计降级</span>' if st.get("stats_unavailable") else ""
        if "/" in name:
            # URL 路由无法承载带斜杠的项目名（%2F 会被服务器还原成路径分隔符），
            # 不渲染成坏链接；改名前在电脑端处理。
            cards.append(f"""<div class="card proj-nolink" style="display:block;color:inherit;opacity:.75">
  <div style="font-size:17px;font-weight:700;margin-bottom:6px">{q(name)} <span class="tag off">名称含 / 暂不可打开</span></div>
  <div class="muted">已填写 <b>{days}</b> 天 · 已用 <b>{pd}</b> 人天 · 合同 <b>{contract}</b> 人天</div>
  <div class="muted">最近：{q(str(last))}</div>
</div>""")
            continue
        cards.append(f"""<a class="card proj" href="/p/{_uname(name)}" data-name="{q(name)}" style="display:block;color:inherit">
  <div style="font-size:17px;font-weight:700;margin-bottom:6px">{q(name)}{warn}</div>
  <div class="muted">已填写 <b>{days}</b> 天 · 已用 <b>{pd}</b> 人天 · 合同 <b>{contract}</b> 人天</div>
  <div class="muted">最近：{q(str(last))}</div>
</a>""")
    listbody = "".join(cards) or '<div class="empty">还没有项目<br><span class="muted">点下面的按钮新建一个</span></div>'
    body = listbody + f"""<a class="btn" href="/new">＋ 新建项目</a>
<div style="height:10px"></div>
<a class="btn ghost" href="/sync">⇅ 同步</a>
<div class="muted" style="margin-top:10px;text-align:center">长按项目卡片可编辑或删除</div>
<div class="modal" id="projMenu"><div class="sheet">
  <div class="sheet-title" id="menuName"></div>
  <a class="btn ghost" id="menuEdit" href="#">编辑项目</a>
  <form method="post" id="delForm" onsubmit="return confirm('确定删除该项目？项目台账与全部日报都会删除，且不可恢复。')">
    <input type="hidden" name="confirm" value="1">
    <button class="btn danger" type="submit">删除项目</button>
  </form>
  <button class="btn ghost" type="button" id="menuCancel">取消</button>
</div></div>
<script>
(function () {{
  var menu = document.getElementById('projMenu');
  var nameEl = document.getElementById('menuName');
  var editEl = document.getElementById('menuEdit');
  var delForm = document.getElementById('delForm');
  var timer = null, long = false;
  function openMenu(name) {{
    nameEl.textContent = name;
    editEl.href = '/p/' + encodeURIComponent(name) + '/edit';
    delForm.action = '/p/' + encodeURIComponent(name) + '/delete';
    menu.classList.add('open');
  }}
  function closeMenu() {{ menu.classList.remove('open'); }}
  Array.prototype.forEach.call(document.querySelectorAll('.proj'), function (el) {{
    var name = el.getAttribute('data-name');
    function start() {{
      long = false;
      if (timer) clearTimeout(timer);
      timer = setTimeout(function () {{ long = true; openMenu(name); }}, 600);
    }}
    function cancel() {{ if (timer) {{ clearTimeout(timer); timer = null; }} }}
    el.addEventListener('touchstart', start, {{passive: true}});
    el.addEventListener('touchend', cancel);
    el.addEventListener('touchmove', cancel);
    el.addEventListener('mousedown', start);
    el.addEventListener('mouseup', cancel);
    el.addEventListener('mouseleave', cancel);
    el.addEventListener('contextmenu', function (e) {{ e.preventDefault(); openMenu(name); }});
    el.addEventListener('click', function (e) {{
      if (long) {{ e.preventDefault(); e.stopPropagation(); long = false; }}
    }});
  }});
  document.getElementById('menuCancel').onclick = closeMenu;
  menu.addEventListener('click', function (e) {{ if (e.target === menu) closeMenu(); }});
}})();
</script>"""
    return layout("项目日报", body, back="/")


@app.route("/new", methods=["GET", "POST"])
def new_project():
    err = ""
    if request.method == "POST":
        try:
            pname = (request.form.get("name", "") or "").strip()
            if "/" in pname:
                raise ValueError("项目名称不能包含斜杠 /")
            core.create_project(
                pname,
                request.form.get("contract_days", ""),
                request.form.get("entry_date", ""),
                request.form.get("lead", ""),
            )
            return redirect("/projects")
        except Exception as exc:
            err = str(exc)
    body = f"""{f'<div class="err">{q(err)}</div>' if err else ''}
<form method="post">
  <div class="card">
    <label>项目名称</label><input type="text" name="name" required placeholder="例如：界面演示项目">
    <label>合同人天（可留空）</label><input type="number" name="contract_days" step="0.5" min="0" placeholder="例如 80">
    <label>入场时间（可留空）</label><input type="date" name="entry_date">
    <label>负责人（可留空）</label><input type="text" name="lead" placeholder="例如：张工">
  </div>
  <button class="btn" type="submit">创建</button>
</form>"""
    return layout("新建项目", body, back="/projects")


@app.route("/p/<name>/edit", methods=["GET", "POST"])
def edit_project(name: str):
    """编辑项目信息（与电脑版一致：名称/合同人天/入场时间/负责人/阶段）。"""
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        abort(404)
    err = ""
    if request.method == "POST":
        try:
            nn = request.form.get("name", "").strip()
            if "/" in nn:
                raise ValueError("项目名称不能包含斜杠 /")
            new_name = core.update_project(
                name,
                nn,
                request.form.get("contract_days", "").strip(),
                request.form.get("entry_date", "").strip(),
                request.form.get("lead", "").strip(),
            )
            stage = (request.form.get("stage") or "").strip()
            if stage:
                m2 = core.load_meta(new_name)
                m2["stage"] = stage
                core.save_meta(m2)
            return redirect("/projects")
        except Exception as exc:
            err = str(exc)
            try:
                meta = core.load_meta(name) if core.project_dir(name).exists() else meta
            except Exception:
                pass
    days_val = meta.get("contract_days")
    days_val = "" if days_val in (None, "") else str(days_val)
    stage = meta.get("stage") or core.STAGES[0]
    stage_opts = "".join(
        f'<option value="{q(s)}"{" selected" if s == stage else ""}>{q(s)}</option>' for s in core.STAGES
    )
    body = f"""{f'<div class="err">{q(err)}</div>' if err else ''}
<form method="post">
  <div class="card">
    <label>项目名称</label>
    <input type="text" name="name" required value="{q(meta.get('name', name))}">
    <label>合同人天（可留空）</label>
    <input type="number" name="contract_days" step="0.5" min="0" value="{q(days_val)}">
    <label>入场时间（可留空）</label>
    <input type="date" name="entry_date" value="{q(meta.get('entry_date') or '')}">
    <label>负责人（可留空）</label>
    <input type="text" name="lead" value="{q(meta.get('lead') or '')}">
    <label>项目阶段</label>
    <select name="stage">{stage_opts}</select>
  </div>
  <button class="btn" type="submit">保存修改</button>
</form>"""
    return layout("编辑项目信息", body, back="/projects")


@app.post("/p/<name>/delete")
def delete_project_route(name: str):
    """删除项目（页面二次确认后才提交 confirm=1）。"""
    if request.form.get("confirm") != "1":
        abort(400)
    try:
        core.delete_project(name)
    except FileNotFoundError:
        abort(404)
    return redirect("/projects")


# --------------------------------------------------------------------------
# 项目页
# --------------------------------------------------------------------------
@app.get("/p/<name>")
def project(name: str):
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        abort(404)
    try:
        stats = core.project_stats(name, timeout=2.0)
    except Exception:
        stats = {"record_count": 0, "used_person_days": 0, "last_date": "", "stats_unavailable": True}
    records = core.read_records(name)
    recent = sorted(records, key=lambda r: r["date"], reverse=True)
    today = dt.date.today()
    has_today = any(r["date"] == today for r in records)

    rows = []
    for rec in recent:
        tags = ""
        if is_rest(rec):
            tags = '<span class="tag rest">休息</span>'
        elif rec.get("shift"):
            tags = '<span class="tag">白夜班</span>'
        names = "、".join(rec.get("day_names") or [])
        rows.append(
            f'<a href="/p/{_uname(name)}/form?d={rec["date"].isoformat()}">'
            f'<b>{rec["date"].strftime("%m-%d")}</b> {week_cn(rec["date"])}{tags}'
            f'<span class="muted"> · {q(rec.get("stage", ""))}</span>'
            f'<div class="muted" style="margin-top:2px">{q((rec.get("daily") or "（空）")[:40])}'
            f'{"　👥 " + q(names) if names else ""}</div></a>'
        )
    list_html = f'<div class="card list">{"".join(rows)}</div>' if rows else '<div class="card empty">还没有日报</div>'

    cta = "补写今日日报" if has_today else "填写今日日报"
    body = f"""
<div class="card">
  <div class="row"><span class="k">已填写</span><span class="big">{stats.get('record_count', 0)}<span class="muted" style="font-size:14px"> 天</span></span></div>
  <div class="row"><span class="k">已用人天</span><span class="v">{stats.get('used_person_days', 0)}</span></div>
  <div class="row"><span class="k">合同人天</span><span class="v">{q(str(meta.get('contract_days') or '—'))}</span></div>
  <div class="row"><span class="k">最近一条</span><span class="v">{q(stats.get('last_date') or '—')}</span></div>
  <div class="row"><span class="k">当前阶段</span><span class="v">{q(meta.get('stage') or '—')}</span></div>
</div>
<a class="btn" href="/p/{_uname(name)}/form">{cta}</a>
<div style="height:10px"></div>
<a class="btn ghost" href="/p/{_uname(name)}/copy">📋 复制日报</a>
<div style="height:10px"></div>
<a class="btn ghost" href="/p/{_uname(name)}/members">人员管理（{len(meta.get('members') or [])} 人）</a>
<div style="height:10px"></div>
<a class="btn ghost" href="/p/{_uname(name)}/export">导出 / 导入</a>
<h3 style="margin:18px 4px 8px;font-size:15px;color:#5b6b7c">最近日报（共 {len(records)} 条）</h3>
{list_html}"""
    return layout(name, body, back="/projects")


# --------------------------------------------------------------------------
# 今日日报表单
# --------------------------------------------------------------------------
def _member_status_label(st: str | None) -> str:
    """人员状态只有「在职 / 不在」；旧数据里的「离职」统一显示为「不在」。"""
    return "在职" if st == "在职" else "不在"


def _absent_status_code() -> str:
    """写入用的「不在」；core 还没升级到 MEMBER_STATUSES 含「不在」时暂退回旧码「离职」。"""
    return "不在" if "不在" in getattr(core, "MEMBER_STATUSES", ()) else "离职"


def _normalize_member_status_value(value) -> str:
    """旧同步包里的「离职」等旧值并入前先归一；写盘统一用当前 core 认的状态码。"""
    fn = getattr(core, "normalize_member_status", None)
    if fn is not None:
        return fn(value)
    return "在职" if _member_status_label(value) == "在职" else _absent_status_code()


def _last_work_record_before(records, day):
    """上一条非休息日的记录（默认预填时跳过休息日，不把「休息」当默认带过来）。"""
    prev = None
    for r in sorted(records, key=lambda x: x["date"]):
        if r["date"] < day and not r.get("rest"):
            prev = r
    return prev


@app.route("/p/<name>/form", methods=["GET", "POST"])
def form(name: str):
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        abort(404)

    records = core.read_records(name)
    err = ""

    if request.method == "POST":
        day = parse_day(request.form.get("date"))
        if day is None:
            err = "日期格式不对"
        else:
            rest = request.form.get("rest") == "1"
            shift = request.form.get("shift") == "1"
            daily = (request.form.get("daily") or "").strip()
            tomorrow = (request.form.get("tomorrow") or "").strip()
            issue = (request.form.get("issue") or "").strip()
            day_names = core.split_names(request.form.get("day_names", ""))
            night_names = core.split_names(request.form.get("night_names", "")) if shift else []
            # 同一人不能同时在白班与夜班：服务端兜底按「白班优先」去掉夜班里的重复人
            overlap = set(day_names) & set(night_names)
            if overlap:
                night_names = [n for n in night_names if n not in overlap]
            existing = next((r for r in records if r["date"] == day), None)
            prev = _last_work_record_before(records, day)
            # q36：明日出勤是表单上独立的一块（tomorrow_shift/tomorrow_day/tomorrow_night）。
            # 老版本页面（1.0.1 及以前）不提交这三个字段，仍按原行为从源记录沿用，避免丢数据。
            has_tm_form = any(k in request.form for k in
                              ("tomorrow_shift", "tomorrow_day", "tomorrow_night"))
            if rest:
                daily, tomorrow, issue = "休息", "", ""
                shift, day_names, night_names = False, [], []
                done = "休息"
                tm_shift, tm_day, tm_night = False, [], []
            else:
                done = DONE_OPTIONS[0]   # 0.9.1 起手机端不展示「完成状态」，固定写「已完成」
                if has_tm_form:
                    tm_shift = request.form.get("tomorrow_shift") == "1"
                    tm_day = core.split_names(request.form.get("tomorrow_day", ""))
                    tm_night = core.split_names(request.form.get("tomorrow_night", "")) if tm_shift else []
                    tm_overlap = set(tm_day) & set(tm_night)
                    if tm_overlap:
                        tm_night = [n for n in tm_night if n not in tm_overlap]
                else:
                    src = existing if existing is not None else prev
                    tm_shift = bool(src.get("tomorrow_shift")) if src else False
                    tm_day = list(src.get("tomorrow_day") or []) if src else []
                    tm_night = list(src.get("tomorrow_night") or []) if src else []
            rec = {
                "date": day,
                "stage": request.form.get("stage") or meta.get("stage") or core.STAGES[0],
                "daily": daily,
                "tomorrow": tomorrow,
                "issue": issue,
                "done": done,
                "rest": rest,
                "shift": shift,
                "day_names": day_names,
                "night_names": night_names,
                "tomorrow_shift": tm_shift,
                "tomorrow_day": tm_day,
                "tomorrow_night": tm_night,
            }
            try:
                core.save_record(name, rec)
                return redirect(f"/p/{_uname(name)}?saved=1")
            except Exception:
                err = traceback.format_exc(limit=2)

    # 取默认值：当天已有记录优先；否则沿用「上一条非休息日」的内容/阶段/人员配置（含白夜班/明日安排）
    day = parse_day(request.args.get("d")) or dt.date.today()
    current = next((r for r in records if r["date"] == day), None)
    prev = _last_work_record_before(records, day)
    base = current if current is not None else (prev or {})
    rest_on = bool(current.get("rest")) if current is not None else False
    if rest_on:
        daily_val = tomorrow_val = issue_val = ""
        day_sel, night_sel = set(), set()
        shift_on = False
        tm_shift_on = False
        tm_day_sel, tm_night_sel = set(), set()
        stage = base.get("stage") or meta.get("stage") or core.STAGES[0]
    else:
        daily_val = base.get("daily", "")
        tomorrow_val = base.get("tomorrow", "")
        issue_val = base.get("issue", "")
        day_sel = set(base.get("day_names") or [])
        night_sel = set(base.get("night_names") or [])
        shift_on = bool(base.get("shift") or night_sel)
        stage = base.get("stage") or meta.get("stage") or core.STAGES[0]
        if current is not None:
            tm_shift_on = bool(current.get("tomorrow_shift") or (current.get("tomorrow_night") or []))
            tm_day_sel = set(current.get("tomorrow_day") or [])
            tm_night_sel = set(current.get("tomorrow_night") or [])
        else:
            # 新日期（无当日记录）：明日出勤默认空白，白夜班开关沿用今日（与 PC 新填页一致）
            tm_shift_on = shift_on
            tm_day_sel, tm_night_sel = set(), set()
    _status_map = meta.get("member_status") or {}
    members = [m for m in (meta.get("members") or [])
               if _member_status_label(_status_map.get(m, "在职")) == "在职"]

    def chips(field: str, selected: set) -> str:
        if not members:
            return '<div class="muted">人员池为空，可以直接在下面手填</div>'
        out = []
        for m in members:
            on = m in selected
            out.append(
                f'<div class="chip{" on" if on else ""}">'
                f'<input type="checkbox" name="{field}_pick" value="{q(m)}"{" checked" if on else ""}>{q(m)}</div>'
            )
        return "".join(out)

    stage_btns = "".join(
        f'<button type="button" class="{"sel" if s == stage else ""}" data-value="{q(s)}">{q(s)}</button>'
        for s in core.STAGES
    )
    dis = " disabled" if rest_on else ""
    grey = " grey" if rest_on else ""

    body = f"""{f'<div class="err"><pre style="white-space:pre-wrap">{q(err)}</pre></div>' if err else ''}
<form method="post" action="/p/{_uname(name)}/form" id="f">
  <div class="card">
    <label>今日日期</label>
    <input type="date" name="date" value="{day.isoformat()}" required>
    <label>项目阶段</label>
    <div class="selwrap" id="stageWrap">
      <button type="button" class="selbtn" id="stageBtn"{dis}>{q(stage)}</button>
      <div class="selmenu" id="stageMenu">{stage_btns}</div>
      <input type="hidden" name="stage" id="stageInput" value="{q(stage)}">
    </div>
    <label>每日工作汇报</label>
    <textarea name="daily" class="content{grey}"{dis} placeholder="今天做了什么">{q(daily_val)}</textarea>
    <label>明日工作内容</label>
    <textarea name="tomorrow" class="content{grey}"{dis} placeholder="明天计划做什么">{q(tomorrow_val)}</textarea>
    <label>问题点 / 风险</label>
    <textarea name="issue" class="content{grey}"{dis} style="min-height:64px" placeholder="没有就留空">{q(issue_val)}</textarea>
    <div class="muted" id="restHint" style="margin-top:8px;display:{'block' if rest_on else 'none'}">今日休息：内容置空并锁定，保存后台账记「休息」。</div>
  </div>

  <div class="card" id="todayAtt">
    <h3>今日出勤</h3>
    <div class="chips" style="align-items:center">
      <label class="chip{" on" if rest_on else ""}">
        <input type="checkbox" name="rest" value="1" id="restBox"{" checked" if rest_on else ""}>今天休息
      </label>
      <label class="chip{" on" if shift_on else ""}">
        <input type="checkbox" name="shift" value="1" id="shiftBox" data-shift="1"{" checked" if shift_on else ""}>有白夜班
      </label>
    </div>
    <div id="attendBox">
      <label id="dayLabel" style="margin-top:16px">{"白班出勤人员" if shift_on else "今日出勤人员"}</label>
      <div class="chips" id="dayChips">{chips('day_names', day_sel)}</div>
      <input type="text" name="day_names" id="dayNames" style="margin-top:8px" placeholder="也可以手填，用、分隔"
             value="{q(core.join_names(sorted(day_sel)))}"{dis}>
      <div id="nightBox" style="{'display:block' if shift_on else 'display:none'}">
        <label>夜班人员</label>
        <div class="chips" id="nightChips">{chips('night_names', night_sel)}</div>
        <input type="text" name="night_names" id="nightNames" style="margin-top:8px" placeholder="夜班人员，用、分隔"
               value="{q(core.join_names(sorted(night_sel)))}"{dis}>
      </div>
    </div>
  </div>

  <div class="card" id="tomorrowAtt">
    <h3>明日出勤</h3>
    <div class="chips" style="align-items:center">
      <label class="chip{" on" if tm_shift_on else ""}" id="tmShiftChip">
        <input type="checkbox" name="tomorrow_shift" value="1" id="tmShiftBox"{" checked" if tm_shift_on else ""}{dis}>明日有白夜班
      </label>
    </div>
    <div id="tmAttendBox">
      <label id="tmDayLabel" style="margin-top:16px">{"明日白班人员" if tm_shift_on else "明日出勤人员"}</label>
      <div class="chips" id="tmDayChips">{chips('tomorrow_day', tm_day_sel)}</div>
      <input type="text" name="tomorrow_day" id="tmDayNames" style="margin-top:8px" placeholder="明日出勤人员，也可以手填，用、分隔"
             value="{q(core.join_names(sorted(tm_day_sel)))}"{dis}>
      <div id="tmNightBox" style="{'display:block' if tm_shift_on else 'display:none'}">
        <label>明日夜班人员</label>
        <div class="chips" id="tmNightChips">{chips('tomorrow_night', tm_night_sel)}</div>
        <input type="text" name="tomorrow_night" id="tmNightNames" style="margin-top:8px" placeholder="明日夜班人员，用、分隔"
               value="{q(core.join_names(sorted(tm_night_sel)))}"{dis}>
      </div>
    </div>
    <div class="muted" style="margin-top:8px">明日出勤只用于「复制日报」，不写入台账。</div>
  </div>

  <div class="bar"><button class="btn" type="submit">保存</button></div>
</form>
<script>{FORM_JS}</script>"""
    title = f"{name} · {day.strftime('%m-%d')} {week_cn(day)}"
    return layout(title, body, back=f"/p/{_uname(name)}")


@app.get("/p/<name>/copy")
def copy_report(name: str):
    """按电脑版同一格式生成「复制日报」文本（格式定义在 core.report_copy_text）。"""
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        return layout("项目不存在", '<div class="card">项目不存在</div>', back="/")
    records = core.read_records(name)
    day = parse_day(request.args.get("d") or "")
    chosen = None
    if day:
        chosen = next((r for r in records if r["date"] == day), None)
    if chosen is None and records:
        today = dt.date.today()
        chosen = next((r for r in records if r["date"] == today), records[-1])
    if chosen is None:
        return layout(f"{name} · 复制日报",
                      '<div class="card">这个项目还没有日报可复制</div>',
                      back=f"/p/{_uname(name)}")
    slot = (meta.get("record_meta") or {}).get(chosen["date"].isoformat(), {})
    tm_shift = slot.get("tomorrow_shift", chosen.get("tomorrow_shift", False))
    tm_day = slot.get("tomorrow_day") or chosen.get("tomorrow_day") or []
    tm_night = slot.get("tomorrow_night") or chosen.get("tomorrow_night") or []
    text = core.report_copy_text(
        str(meta.get("name") or name),
        chosen.get("stage") or meta.get("stage") or core.STAGES[0],
        chosen["date"],
        chosen.get("daily", ""),
        chosen.get("tomorrow", ""),
        chosen.get("issue", ""),
        (chosen.get("shift"), chosen.get("day_names"), chosen.get("night_names")),
        (tm_shift, tm_day, tm_night),
    )
    body = f"""<div class="card">
  <label>{q(chosen['date'].isoformat())} 的日报 · 复制后可直接粘到微信/钉钉</label>
  <textarea id="txt" readonly style="min-height:330px;font-family:Consolas,Menlo,monospace;font-size:13px;line-height:1.5">{q(text)}</textarea>
  <button class="btn" type="button" id="copyBtn" onclick="doCopy()">📋 复制</button>
  <div class="muted" id="tip" style="margin-top:10px"></div>
</div>
<script>
function doCopy() {{
  var el = document.getElementById('txt');
  var tip = document.getElementById('tip');
  var btn = document.getElementById('copyBtn');
  function done(ok) {{
    btn.textContent = ok ? '✅ 已复制' : '❌ 复制失败';
    tip.textContent = ok ? '已复制到剪贴板，去微信/钉钉粘贴即可' : '请长按上面的文本手动全选复制';
    tip.style.color = ok ? '#0a7d32' : '#c0392b';
    tip.scrollIntoView({{block: 'nearest'}});
  }}
  function legacy() {{
    try {{
      el.focus();
      el.setSelectionRange(0, el.value.length);
      done(document.execCommand('copy'));
    }} catch (e) {{ done(false); }}
  }}
  if (navigator.clipboard && navigator.clipboard.writeText) {{
    navigator.clipboard.writeText(el.value).then(function () {{ done(true); }}, legacy);
  }} else {{ legacy(); }}
}}
</script>"""
    return layout(f"{name} · 复制日报", body, back=f"/p/{_uname(name)}")


@app.post("/p/<name>/delete/<day>")
def delete_day(name: str, day: str):
    d = parse_day(day)
    if d:
        core.delete_record(name, d)
    return redirect(f"/p/{_uname(name)}")


# --------------------------------------------------------------------------
# 人员
# --------------------------------------------------------------------------
@app.route("/p/<name>/members", methods=["GET", "POST"])
def members(name: str):
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        abort(404)
    msg = ""
    if request.method == "POST":
        action = request.form.get("action")
        person = (request.form.get("person") or "").strip()
        try:
            if action == "add" and person:
                core.add_member(name, person)
                msg = f"已添加：{person}"
            elif action == "remove" and person:
                core.remove_member(name, person)
                msg = f"已删除：{person}"
            elif action == "toggle" and person:
                cur = _member_status_label((meta.get("member_status") or {}).get(person, "在职"))
                core.set_member_status(name, person, _absent_status_code() if cur == "在职" else "在职")
                msg = "状态已更新"
            meta = core.load_meta(name)
        except Exception as exc:
            msg = f"操作失败：{exc}"
    people = meta.get("members") or []
    status = meta.get("member_status") or {}
    rows = []
    for p in people:
        st = _member_status_label(status.get(p, "在职"))
        tag = '<span class="tag">在职</span>' if st == "在职" else '<span class="tag off">不在</span>'
        btn = "设为不在" if st == "在职" else "设为在职"
        rows.append(f"""<div class="row">
  <span>{q(p)}{tag}</span>
  <span>
    <form method="post" style="display:inline"><input type="hidden" name="action" value="toggle">
      <input type="hidden" name="person" value="{q(p)}">
      <button class="btn small ghost" style="display:inline;width:auto;padding:6px 10px">{btn}</button></form>
    <form method="post" style="display:inline"><input type="hidden" name="action" value="remove">
      <input type="hidden" name="person" value="{q(p)}">
      <button class="btn small danger" style="display:inline;width:auto;padding:6px 10px">删除</button></form>
  </span></div>""")
    body = f"""{f'<div class="ok">{q(msg)}</div>' if msg else ''}
<div class="hint">人员状态只有「在职」和「不在」：标为「不在」表示该人不在本项目，
不再出现在日报出勤待选名单里；历史数据里的旧状态会自动显示为「不在」。</div>
<div class="card">{''.join(rows) or '<div class="empty">还没有人员</div>'}</div>
<form method="post">
  <input type="hidden" name="action" value="add">
  <div class="card"><label>添加人员</label>
    <input type="text" name="person" placeholder="姓名"></div>
  <button class="btn" type="submit">添加</button>
</form>"""
    return layout(f"{name} · 人员", body, back=f"/p/{_uname(name)}")


# --------------------------------------------------------------------------
# 导出 / 导入
# --------------------------------------------------------------------------
@app.get("/p/<name>/export")
def export_page(name: str):
    try:
        core.load_meta(name)
    except FileNotFoundError:
        abort(404)
    n = len(core.read_records(name))
    if n:
        export_links = f"""<a class="btn" href="/p/{_uname(name)}/export/import-xlsx?to=download">📥 导出导入格式 xlsx</a>
<div style="height:10px"></div>
<a class="btn ghost" href="/p/{_uname(name)}/export/ledger?to=download">📥 导出台账 xlsx（含总日报/人员统计）</a>"""
    else:
        export_links = '<div class="hint">这个项目还没有日报记录，先填写日报再导出。</div>'
    body = f"""
<div class="hint">点下面按钮会把文件<b>存到手机「下载」目录</b>，再用微信/QQ 发到电脑；
拷到电脑后打开日报系统 → 项目 → 直接导入即可。</div>
<div class="card">
  <div class="row"><span class="k">当前记录</span><span class="v">{n} 条</span></div>
</div>
{export_links}
<div style="height:10px"></div>
<a class="btn ghost" href="/template?to=download">📥 导出空白导入模板</a>
<h3 style="margin:18px 4px 8px;font-size:15px;color:#5b6b7c">从电脑导入</h3>
<div class="muted" style="padding:0 4px 8px">把电脑端导出的导入模板发到手机「下载」，再去选文件导入（同一天已存在的记录会跳过）：</div>
<a class="btn ghost" href="/sync/local">📱 从手机「下载」导入</a>"""
    return layout(f"{name} · 导出导入", body, back=f"/p/{_uname(name)}")


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _build_xlsx(writer) -> bytes:
    """在数据目录下的临时文件夹里生成 xlsx，读完立即删掉（手机上不能留垃圾）。"""
    base = DATA_ROOT / "_tmp"
    base.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="x", dir=str(base)))
    try:
        path = tmp_dir / "out.xlsx"
        writer(path)
        return path.read_bytes()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _deliver(data: bytes, filename: str, mime: str = XLSX_MIME):
    """导出文件交给用户。

    Android WebView 不处理 a[download] / Content-Disposition，手机上点「下载」没有任何反应，
    所以手机端统一带 ?to=download，由服务端把文件写进「下载」目录并给出路径。
    """
    if (request.args.get("to") or "").lower() in ("download", "save", "1"):
        target_dir = _download_dir()
        if not target_dir:
            return _sync_result("找不到手机「下载」目录", _storage_steps(), ok=False)
        target = target_dir / filename
        try:
            target.write_bytes(data)
        except OSError as exc:
            return _sync_result("写入「下载」目录失败", [str(exc)] + _storage_steps(), ok=False)
        return _sync_result("已保存到手机「下载」", [
            f"文件名：{filename}",
            f"大小：{round(len(data) / 1024, 1)} KB",
            f"完整位置：{target}",
            "在「文件管理 → 下载」里能找到它，用微信/QQ 发给电脑。",
        ])
    return send_file(io.BytesIO(data), mimetype=mime, as_attachment=True,
                     download_name=filename)


@app.get("/p/<name>/export/import-xlsx")
def export_import_xlsx(name: str):
    if len(core.read_records(name)) == 0:
        return _sync_result("该项目还没有日报记录", ["先在项目里填写日报，再回来导出导入格式 xlsx。"],
                            ok=False)
    data = _build_xlsx(lambda p: core.export_records(name, p))
    return _deliver(data, f"{core.safe_name(name)}_导入格式.xlsx")


@app.get("/p/<name>/export/ledger")
def export_ledger(name: str):
    path = core.excel_path(name)
    if not path.exists():
        abort(404)
    return _deliver(path.read_bytes(), path.name)


@app.get("/template")
def template():
    def write(p: Path) -> None:
        try:
            core.export_template(p)
            return
        except Exception:
            pass
        # 公共模板文件不在（比如装到手机上，assets 没打进去）就现生成一个 8 列空表
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font

        wb = Workbook()
        ws = wb.active
        ws.title = core.SHEET_MAIN
        for i, head in enumerate(core.HEADERS, start=1):
            cell = ws.cell(row=1, column=i, value=head)
            cell.font = Font(name="宋体", size=12, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col, width in zip("ABCDEFGH", (14, 18, 46, 46, 34, 12, 20, 20)):
            ws.column_dimensions[col].width = width
        wb.save(p)

    data = _build_xlsx(write)
    return _deliver(data, core.TEMPLATE_NAME)


@app.post("/p/<name>/import")
def do_import(name: str):
    try:
        core.load_meta(name)
    except FileNotFoundError:
        abort(404)
    up = request.files.get("file")
    if not up or not up.filename:
        return redirect(f"/p/{_uname(name)}/export")
    base = DATA_ROOT / "_tmp"
    base.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="u", dir=str(base)))
    tmp = tmp_dir / "in.xlsx"
    up.save(tmp)
    try:
        parsed, errors = core.parse_import_file(tmp)
        try:
            sections = core.parse_import_sections(tmp)
        except Exception:
            sections = None
        added, skipped = core.import_records(name, parsed, sections)
        note = f"导入完成：新增 {added} 条，跳过 {skipped} 条（日期已存在）"
        cls = "ok"
    except Exception as exc:
        note, cls = f"导入失败：{exc}", "err"
        errors = []
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    errs = ""
    if errors:
        errs = '<div class="card"><h3>解析提示</h3>' + "".join(
            f'<div class="muted">{q(str(e))}</div>' for e in errors[:10]
        ) + "</div>"
    body = f'<div class="{cls}">{q(note)}</div>{errs}<a class="btn" href="/p/{_uname(name)}">回到项目</a>'
    return layout("导入结果", body, back=f"/p/{_uname(name)}")


# --------------------------------------------------------------------------
# 设置 / 健康检查
# --------------------------------------------------------------------------
@app.get("/about")
def about():
    projects = [m.get("name", "") for m in core.list_projects()]
    body = f"""
<div class="card">
  <div class="row"><span class="k">版本</span><span class="v">v{APP_VERSION}</span></div>
  <div class="row"><span class="k">项目数</span><span class="v">{len(projects)}</span></div>
</div>
<div class="card">
  <h3>数据位置</h3>
  <div class="muted" style="word-break:break-all">{q(str(DATA_ROOT))}</div>
  <div class="muted" style="margin-top:8px">台账、meta.json 都在这里；导出的 xlsx 拷回电脑即可与电脑版对齐。</div>
</div>
<div class="card">
  <h3>手机存储权限</h3>
  <div class="muted">导入 / 导出同步包要读写手机「下载」目录。装好后第一次打开时，软件会自动跳到系统的
  「所有文件访问」开关页，打开即可（<b>只需一次</b>）；只填日报的话不需要这个权限。</div>
  <div class="muted" style="margin-top:8px">当时点了「拒绝」或没弹出来，按这个路径手动开一次：</div>
  <div class="muted" style="margin-top:6px">设置 → 应用设置 → 应用管理 → 每日工作日报 → 权限管理 → 所有文件访问权限 → 允许</div>
  <div class="muted" style="margin-top:6px">小米 / HyperOS 找不到该项时，先点「其他权限」，或在设置里直接搜「所有文件访问」。</div>
</div>
<div class="card">
  <h3>怎么把数据同步到电脑</h3>
  <div class="muted">1）项目页 → 导出 / 导入 → 导出导入格式 xlsx<br>
  2）把文件传到电脑，日报系统里点「直接导入」<br>
  3）电脑端的改动也可以导出模板，再传回手机在这个页面导入</div>
</div>
<div class="card">
  <h3>同步包（与电脑版 v4.1 互通）</h3>
  <div class="muted">导出的同步包结构跟电脑版 v4.1 完全一样：项目总览同步.json ＋ 同步包清单.json ＋
  项目导入格式/项目_导入格式.xlsx。项目参数只放在 json 里，不写进 Excel 台账。</div>
  <div class="muted" style="margin-top:6px">合并规则也一致：同一天保留本机已有内容（勾「同一天以包里为准」才覆盖）；
  本机项目比包更新时跳过该项目（勾「强制以包为准」才照导）。</div>
</div>
<div class="card">
  <h3>允许局域网访问</h3>
  <div class="muted">默认只允许手机自己访问（连电脑请用 USB 数据线 + adb forward）。
  勾选后本机才会监听局域网地址，<b>重启 App 生效</b>；同网段的电脑要连时必须带同步口令。</div>
  <form method="post" action="/settings/lan" style="margin-top:10px">
    <label class="chip" style="display:inline-flex">
      <input type="checkbox" name="allow_lan" value="1"{" checked" if allow_lan() else ""}>允许局域网访问（重启生效）
    </label>
    <button class="btn ghost" type="submit" style="margin-top:8px">保存</button>
  </form>
  <div class="muted" style="margin-top:8px">当前状态：{"已开放局域网" if allow_lan() else "仅本机（安全默认）"}</div>
</div>"""
    return layout("设置", body, back="/")


@app.post("/settings/lan")
def settings_lan():
    """「允许局域网访问」开关。改完要重启 App 才生效（监听地址在启动时定）。"""
    on = request.form.get("allow_lan") == "1"
    conf = load_sync_conf()
    conf["allow_lan"] = on
    save_sync_conf(conf)
    state = "已勾选，重启 App 后开始监听局域网" if on else "已取消，重启 App 后恢复为仅本机"
    return _sync_result("设置已保存", [
        state,
        "提示：开放局域网后，同网段设备访问本机所有接口都需要同步口令。",
        "平时不用可以关掉，只有电脑要 Wi-Fi 同步时再打开。",
    ])


@app.get("/health")
def health():
    return {"ok": True, "version": APP_VERSION, "data": str(DATA_ROOT), "port": PORT}


# --------------------------------------------------------------------------
# 同步 API（供另一台设备拉取 / 推送）
# --------------------------------------------------------------------------
@app.get("/api/ping")
def api_ping():
    return {
        "ok": True,
        "version": APP_VERSION,
        "needs_token": bool(sync_token()),
        "projects": len(core.list_projects()),
        "data": str(DATA_ROOT),
    }


@app.get("/api/projects")
def api_projects():
    if not _check_token():
        return {"ok": False, "error": "同步口令不对"}, 401
    items = []
    for meta in core.list_projects():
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
    return {"ok": True, "projects": items}


@app.get("/api/project/<name>")
def api_project(name: str):
    if not _check_token():
        return {"ok": False, "error": "同步口令不对"}, 401
    try:
        meta = core.load_meta(name)
    except FileNotFoundError:
        return {"ok": False, "error": "项目不存在"}, 404
    raw_status = meta.get("member_status") or {}
    norm = getattr(core, "normalize_member_status", None)
    if callable(norm):
        status_out = {person: norm(value) for person, value in raw_status.items()}
    else:
        status_out = dict(raw_status)
    return {
        "ok": True,
        "schemaVersion": SCHEMA_VERSION,
        "generator": GENERATOR,
        "meta": {
            "name": meta.get("name", name),
            "contract_days": meta.get("contract_days"),
            "entry_date": meta.get("entry_date", ""),
            "lead": meta.get("lead", ""),
            "stage": meta.get("stage", ""),
            "members": meta.get("members") or [],
            "member_status": status_out,
        },
        "records": [rec_to_json(_with_extra(r, meta)) for r in core.read_records(name)],
    }


def _with_extra(rec: dict, meta: dict) -> dict:
    """把 meta.record_meta 里存的未知字段挂回记录，保证跨端往返不丢。"""
    extra = (meta.get("record_meta") or {}).get(rec["date"].isoformat(), {}).get("extra")
    if extra:
        rec = dict(rec)
        rec["extra"] = dict(extra)
    return rec


@app.post("/api/project/<name>")
def api_push_project(name: str):
    if not _check_token():
        return {"ok": False, "error": "同步口令不对"}, 401
    payload = request.get_json(force=True, silent=True)
    if not isinstance(payload, dict):
        return {"ok": False, "error": "请求体必须是 JSON 对象"}, 400
    try:
        remote_version = int(payload.get("schemaVersion") or 1)
    except (TypeError, ValueError):
        return {"ok": False, "error": "schemaVersion 无效"}, 400
    if remote_version < 1:
        remote_version = 1
    if remote_version > SCHEMA_VERSION:
        return {
            "ok": False,
            "error": f"对方数据版本过新（{remote_version} > 本机 {SCHEMA_VERSION}），请先升级本机",
        }, 409
    raw_records = payload.get("records")
    if raw_records is None:
        raw_records = []
    if not isinstance(raw_records, list):
        return {"ok": False, "error": "records 必须是数组"}, 400
    meta_in = payload.get("meta")
    if meta_in is not None and not isinstance(meta_in, dict):
        return {"ok": False, "error": "meta 必须是对象"}, 400
    incoming = [rec_from_json(r) for r in raw_records if isinstance(r, dict)]
    incoming = [r for r in incoming if r]
    try:
        res = merge_into(name, incoming, bool(payload.get("replace")), meta_in or {})
    except ValueError as exc:
        return {"ok": False, "error": str(exc)}, 400
    return {"ok": True, "schemaVersion": SCHEMA_VERSION, **res}


# --------------------------------------------------------------------------
# 同步页面（手动拉取 / 推送）
# --------------------------------------------------------------------------
def _sync_target(default_host: str = "") -> tuple[str, str]:
    conf = load_sync_conf()
    url = (request.form.get("url") or conf.get("url") or default_host or "").strip().rstrip("/")
    token = (request.form.get("token") or conf.get("token") or "").strip()
    if url:
        conf.update({"url": url, "token": token})
        save_sync_conf(conf)
    return url, token


@app.get("/sync")
def sync_page():
    conf = load_sync_conf()
    url = conf.get("url", "")
    token = conf.get("token", "")
    my_token = sync_token()
    projects = core.list_projects()
    ready = storage_ready()
    storage_card = (
        _perm_card()
    ) if not ready else '<div class="muted" style="padding:0 4px 8px">✅ 已允许读取手机存储 · 同步包可导出 / 导入</div>'
    rows = "".join(
        f'<div class="row"><span class="k">{q(m.get("name", ""))}</span>'
        f'<span class="v">{len(core.read_records(m.get("name", "")))} 条</span></div>'
        for m in projects
    ) or '<div class="empty">本机还没有项目</div>'
    # 口令不进 HTML（0.7.1）：页面里只有 ••••••，点「点此显示」才按需取一次，
    # 取到后只存在 JS 变量里，不回写 DOM 属性、不进页面源码。
    tok_js = """<script>
function toggleMytok(btn){
  var b = document.getElementById('mytok');
  if (b.textContent !== '\u2022\u2022\u2022\u2022\u2022\u2022') {
    b.textContent = '\u2022\u2022\u2022\u2022\u2022\u2022';
    btn.textContent = '\u70b9\u6b64\u663e\u793a';
    return;
  }
  if (window.__mytok) {
    b.textContent = window.__mytok;
    btn.textContent = '\u9690\u85cf';
    return;
  }
  btn.disabled = true;
  btn.textContent = '\u53d6\u53e3\u4ee4\u2026';
  fetch('/sync/token', {headers: {'Accept': 'application/json'}, cache: 'no-store'})
    .then(function (r) { return r.ok ? r.json() : null; })
    .then(function (d) {
      window.__mytok = (d && d.token) || '';
      if (window.__mytok) {
        b.textContent = window.__mytok;
        btn.textContent = '\u9690\u85cf';
      } else {
        btn.textContent = '\u70b9\u6b64\u663e\u793a';
        alert('\u53d6\u53e3\u4ee4\u5931\u8d25\uff1a\u9875\u9762\u8bf7\u5237\u65b0\u540e\u91cd\u8bd5');
      }
    })
    .catch(function () {
      btn.textContent = '\u70b9\u6b64\u663e\u793a';
      alert('\u53d6\u53e3\u4ee4\u5931\u8d25\uff1a\u7f51\u7edc\u5f02\u5e38\uff0c\u8bf7\u91cd\u8bd5');
    })
    .finally(function () { btn.disabled = false; });
}
</script>"""
    qr_ok, qr_why = sync_qr_ready()
    if qr_ok:
        qr_card = """<div class="card">
  <h3>显示同步二维码（给对方扫）</h3>
  <div class="muted">对方用手机扫这个码，就能自动填好本机地址和口令。</div>
  <button class="btn ghost" type="button" onclick="showQr()">📱 显示同步二维码</button>
  <div id="qrBox" style="margin-top:10px;text-align:center"></div>
  <div id="qrUrl" class="muted" style="margin-top:6px;text-align:center"></div>
  <div class="muted" style="margin-top:8px"><b>只给信任的人扫！</b>二维码含本机同步口令，请勿投屏 / 截图外发。</div>
</div>"""
    else:
        qr_card = f"""<div class="card">
  <h3>显示同步二维码（给对方扫）</h3>
  <div class="muted">{q(qr_why)}</div>
</div>"""
    scan_card = """<div class="card">
  <h3>扫码同步（手机 ↔ 手机 / 手机 ↔ 电脑）</h3>
  <div class="muted">让对方在同步页点「显示同步二维码」，再用本机扫一下：自动填入对方地址和口令，然后选择拉取或推送。打开扫码页后也可以点「从相册选图」识别二维码照片。</div>
  <button class="btn" type="button" onclick="startScan()">📷 扫码连接</button>
  <div id="scanMsg" class="muted" style="margin-top:8px"></div>
  <div id="scanInfo" class="card" style="display:none;margin-top:10px"></div>
</div>"""
    scan_js = """<script>
var scanTimer = null, scanNonce = '', scanWaited = 0;
function _esc(s){ return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function(c){
  return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function stopScanPoll(){ if(scanTimer){ clearInterval(scanTimer); scanTimer=null; } }
function showQr(){
  var box=document.getElementById('qrBox'), u=document.getElementById('qrUrl');
  fetch('/sync/qr', {cache:'no-store', headers:{'Accept':'application/json'}})
    .then(function(r){ return r.json(); })
    .then(function(d){
      if(!d.ok){ box.innerHTML=''; u.textContent=d.message||'生成二维码失败'; return; }
      box.innerHTML=d.svg;
      u.textContent='地址：'+d.url+'　（口令已编入二维码，只给信任的人扫）';
    }).catch(function(){ u.textContent='获取二维码失败，请重试'; });
}
function fillPeer(d){
  var us=document.querySelectorAll('input[name=url]');
  for(var i=0;i<us.length;i++){ us[i].value=d.url; }
  var ts=document.querySelectorAll('input[name=token]');
  for(var j=0;j<ts.length;j++){ ts[j].value=d.token; }
  var info=document.getElementById('scanInfo');
  info.style.display='block';
  info.innerHTML='<div class="ok"><b>已识别对方</b></div>'+
    '<div class="muted">地址：'+_esc(d.url)+'</div>'+
    '<div class="muted">类型：'+(d.role==='pc'?'电脑':'手机')+'　协议版本：'+_esc(String(d.schema||2))+'</div>'+
    '<div class="muted">请选择下面「↓ 从对方拉取」或「↑ 推送给对方」；冲突规则与手动填地址一致。</div>';
}
function startScan(){
  var msg=document.getElementById('scanMsg');
  stopScanPoll();
  msg.textContent='正在准备相机…';
  fetch('/sync/scan/request', {method:'POST', headers:{'Accept':'application/json'}})
    .then(function(r){ return r.json(); })
    .then(function(d){
      if(!d.ok){ msg.textContent='发起扫码失败，请重试或手动输入地址/口令'; return; }
      scanNonce=d.nonce; scanWaited=0; msg.textContent='请对准对方的同步二维码…';
      scanTimer=setInterval(function(){
        scanWaited+=700;
        fetch('/sync/scan/result?nonce='+encodeURIComponent(scanNonce), {cache:'no-store'})
          .then(function(r){ return r.json(); })
          .then(function(s){
            if(s.status==='pending'){
              if(scanWaited>90000){ stopScanPoll(); msg.textContent='扫码超时，请重试或手动输入地址/口令'; }
              return;
            }
            stopScanPoll();
            if(s.status==='ok'){ fillPeer(s); msg.textContent='扫码成功，已自动填入对方地址和口令'; }
            else if(s.status==='bad'){ msg.textContent=s.message||'不是本应用的同步码'; }
            else if(s.status==='cancelled'){ msg.textContent='已取消扫码，可重试或手动输入地址/口令'; }
            else if(s.status==='denied'){ msg.textContent='相机权限被拒绝：可再点一次「扫码连接」重新授权，或手动输入地址/口令'; }
            else if(s.status==='permanent_denied'){ msg.textContent='相机权限被永久拒绝：请到 系统设置→应用→每日工作日报→权限→相机 开启，或手动输入地址/口令'; }
            else if(s.status==='error'){ msg.textContent='扫码失败：'+(s.message||'请重试'); }
            else { msg.textContent='扫码未完成或已取消，请重试'; }
          }).catch(function(){});
      }, 700);
    }).catch(function(){ msg.textContent='发起扫码失败，请重试'; });
}
function showSyncMask(){
  stopScanPoll();
  fetch('/sync/scan/cancel', {method:'POST', keepalive:true}).catch(function(){});
  var m=document.getElementById('syncMask'); if(m){ m.style.display='flex'; }
}
document.addEventListener('DOMContentLoaded', function(){
  var forms=document.querySelectorAll('form');
  for(var i=0;i<forms.length;i++){
    var a=forms[i].getAttribute('action')||'';
    if(a.indexOf('/sync/pull')===0 || a.indexOf('/sync/push')===0 ||
       a.indexOf('/sync/import-pack')===0 || a.indexOf('/sync/save-all')===0){
      forms[i].addEventListener('submit', showSyncMask);
    }
  }
});
window.addEventListener('pagehide', function(){
  if(scanTimer){ stopScanPoll(); try{ navigator.sendBeacon('/sync/scan/cancel'); }catch(e){} }
});
</script>"""
    body = f"""
<div class="hint">同一 Wi-Fi 下：电脑上双击「启动电脑端同步服务.bat」（它会把地址和口令打出来），
在下面填进去就能互相拉取 / 推送。手机没网时也能照常填日报，回到 Wi-Fi 再同步。</div>
{storage_card}
{scan_card}
{qr_card}

<form method="post" action="/sync/pull">
  <div class="card">
    <h3>电脑上的地址 / 口令</h3>
    <label>地址</label>
    <input type="text" name="url" value="{q(url)}" placeholder="http://192.168.1.23:8801">
    <label>同步口令</label>
    <input type="text" name="token" value="" placeholder="{q('已保存，留空沿用' if token else '电脑启动窗口里显示的那 6 位')}">
    <div class="muted" style="margin-top:8px">本机口令：
      <b id="mytok" style="letter-spacing:2px">••••••</b>
      <button class="btn small ghost" type="button" style="display:inline;width:auto;padding:4px 10px;margin-left:6px"
              onclick="toggleMytok(this)">点此显示</button>
    </div>
    <div class="muted" style="margin-top:6px">别的设备要连本机时用这个。
      <b>本页含口令，勿投屏 / 截图外发。</b></div>
  </div>
  <label class="chip" style="display:inline-flex">
    <input type="checkbox" name="replace" value="1" checked>同一天以电脑为准（覆盖本机）
  </label>
  <button class="btn" type="submit">↓ 从对方拉取</button>
</form>

<form method="post" action="/sync/push" style="margin-top:14px">
  <input type="hidden" name="url" value="{q(url)}">
  <input type="hidden" name="token" value="">
  <label class="chip" style="display:inline-flex">
    <input type="checkbox" name="replace" value="1">同一天以手机为准（覆盖电脑）
  </label>
  <button class="btn ghost" type="submit">↑ 推送给对方</button>
</form>

<div class="card" style="margin-top:16px">
  <h3>不方便连 Wi-Fi 时：同步包</h3>
  <div class="muted">打成一个 zip，用微信/网盘发过去；对方导入后按日期合并。</div>
  <div class="muted" style="margin-top:6px">结构与电脑版 v4.1 一致（项目总览同步.json ＋ 同步包清单.json ＋
  项目导入格式 xlsx），电脑端「项目 → 导入同步包」能直接收；电脑端 v4.1 导出的同步包也能在这里导入。</div>
  <form method="post" action="/sync/save-all" style="margin-top:10px">
    <button class="btn" type="submit">📥 导出同步包到手机「下载」</button>
  </form>
  <div class="muted" style="margin-top:6px">文件名形如 <b>日报同步包_20261213_1812.zip</b>：
前缀固定、日期递增，每次导出都新建一个、不覆盖旧的。存好后在「文件管理 → 下载」里找，用微信/QQ 发给电脑。</div>
  <a class="btn ghost" href="/sync/local" style="margin-top:10px">📱 离线导入（从手机「下载」目录选）</a>
  <form method="post" action="/sync/import-pack-url" style="margin-top:14px">
    <input type="hidden" name="url" value="{q(url)}">
    <label>本机口令（在电脑浏览器里打开本页时填；手机上本机访问可留空）</label>
    <input type="text" name="my_token" value="" placeholder="6 位本机口令">
    <label>从地址导入（手机上用这个，不会弹文件选择器）</label>
    <input type="text" name="pack_url" value="{q(url + '/sync/export-all' if url else '')}"
           placeholder="http://192.168.1.23:8801/sync/export-all">
    <label class="chip" style="display:inline-flex;margin-top:10px">
      <input type="checkbox" name="replace" value="1">同一天以包里为准
    </label>
    <label class="chip" style="display:inline-flex;margin-top:10px">
      <input type="checkbox" name="force" value="1">强制以包为准（本机更新过也照导）
    </label>
    <button class="btn ghost" type="submit">↓ 从电脑地址导入同步包</button>
  </form>
  <details style="margin-top:14px">
    <summary class="muted">在电脑浏览器里打开本页时才用得上：直接选文件</summary>
    <form method="post" action="/sync/import-pack" enctype="multipart/form-data" style="margin-top:6px">
      <label>本机口令（电脑浏览器打开时填；手机上可留空）</label>
      <input type="text" name="token" value="" placeholder="6 位本机口令">
      <input type="file" name="file" accept=".zip" style="font-size:15px">
      <button class="btn ghost" type="submit" style="margin-top:8px">↑ 选文件导入</button>
    </form>
  </details>
</div>

<div class="card" style="margin-top:16px">
  <h3>本机项目（{len(projects)} 个）</h3>{rows}
</div>
<div id="syncMask" style="display:none;position:fixed;left:0;top:0;right:0;bottom:0;background:rgba(110,110,110,.86);z-index:99999;align-items:center;justify-content:center;color:#fff;font-size:20px;font-weight:600;letter-spacing:1px">正在同步中…</div>
{scan_js}
{tok_js}"""
    return layout("同步", body, back="/")


@app.get("/sync/token")
def sync_token_api():
    """按需返回本机 6 位口令（页面里不再写明文）。

    走统一的 _access_guard：回环（手机自己 / adb forward）放行；局域网来源
    仍要口令，没有就 401 —— 不会形成「要口令才能拿口令」的死锁。
    """
    tok = sync_token()
    return {"ok": True, "token": tok, "needs_token": bool(tok)}


@app.get("/sync/qr")
def sync_qr_api():
    """生成展示用二维码（回环保护；仅已开局域网且有 LAN IP 时可用）。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机访问二维码接口"}, 403
    ready, msg = sync_qr_ready()
    if not ready:
        return {"ok": False, "message": msg}
    try:
        svg = _qr_svg(build_sync_qr_text())
    except Exception:
        return {"ok": False, "message": "生成二维码失败：本机缺少二维码库（qrcode），请重新安装 App"}
    ip = _lan_ip()
    resp = app.response_class(json.dumps({
        "ok": True,
        "svg": svg.decode("utf-8", "replace"),
        "url": f"http://{ip}:{PORT}",
        "port": PORT,
        "role": "phone",
        "schema": SCHEMA_VERSION,
        "warning": "只给信任的人扫",
    }, ensure_ascii=False), mimetype="application/json")
    resp.headers["Cache-Control"] = "no-store"
    return resp


@app.post("/sync/scan/request")
def sync_scan_request():
    """页面点「扫码连接」：登记一次性 nonce，原生壳轮询到后开相机。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机"}, 403
    nonce = secrets.token_hex(12)
    with _SCAN_LOCK:
        _SCAN["nonce"] = nonce
        _SCAN["requested_at"] = time.time()
        _SCAN["result"] = None
    return {"ok": True, "nonce": nonce}


@app.post("/sync/scan/cancel")
def sync_scan_cancel():
    """页面退出/取消：作废旧 nonce 并清掉未取走的结果，防旧结果串码。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机"}, 403
    with _SCAN_LOCK:
        _SCAN["nonce"] = ""
        _SCAN["requested_at"] = 0.0
        _SCAN["result"] = None
    return {"ok": True}


@app.get("/internal/scan/pending")
def internal_scan_pending():
    """原生 ScanBridgeService 轮询：有没有待扫码请求（只回 nonce）。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机"}, 403
    with _SCAN_LOCK:
        if not _scan_expired():
            return {"ok": True, "nonce": _SCAN["nonce"]}
    return {"ok": True, "nonce": ""}


@app.post("/internal/scan/result")
def internal_scan_result():
    """原生 QrScanActivity 回传扫描结果（带一次性 nonce 校验）。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机"}, 403
    payload = request.get_json(silent=True) or {}
    nonce = str(payload.get("nonce") or "")
    status = str(payload.get("status") or "error")
    with _SCAN_LOCK:
        if _scan_expired() or nonce != _SCAN["nonce"]:
            return {"ok": False, "error": "stale"}, 409
        if status == "ok":
            data, err = parse_sync_qr(str(payload.get("text") or ""))
            if data is None:
                _SCAN["result"] = {"nonce": nonce, "status": "bad", "message": err}
            else:
                _SCAN["result"] = {"nonce": nonce, "status": "ok", **data}
        else:
            _SCAN["result"] = {"nonce": nonce, "status": status,
                               "message": str(payload.get("error") or "")}
        _SCAN["nonce"] = ""
        _SCAN["requested_at"] = 0.0
    return {"ok": True}


@app.get("/sync/scan/result")
def sync_scan_result():
    """页面 JS 轮询扫码结果（只认自己的 nonce）。"""
    if not _is_loopback():
        return {"ok": False, "error": "只允许本机"}, 403
    nonce = str(request.args.get("nonce") or "")
    with _SCAN_LOCK:
        if not _scan_expired() and nonce == _SCAN["nonce"]:
            return {"ok": True, "status": "pending"}
        res = _SCAN["result"]
    if not res or str(res.get("nonce") or "") != nonce:
        return {"ok": True, "status": "none"}
    return {"ok": True, **res}


def _wants_json() -> bool:
    """机器调用要 JSON，人用浏览器要页面。

    判定：请求带了 X-Sync-Token 头（浏览器表单不会带），且 Accept 里没有 text/html。
    电脑版 phone_sync.push_pack 正好满足这两条，所以它零改动就能读到 counts。
    """
    if "X-Sync-Token" not in request.headers:
        return False
    accept = (request.headers.get("Accept") or "").lower()
    return "text/html" not in accept


def _bump(stats: dict | None, **kw) -> None:
    if stats is None:
        return
    for key, value in kw.items():
        stats[key] = stats.get(key, 0) + value


def _sync_result(title: str, lines: list[str], ok: bool = True,
                 stats: dict | None = None):
    cls = "ok" if ok else "err"
    items = "".join(f'<div class="muted" style="padding:4px 0">{q(x)}</div>' for x in lines)
    if _wants_json():
        payload = {"ok": bool(ok), "title": title, "lines": list(lines)}
        if stats is not None:
            payload["counts"] = {k: int(stats.get(k) or 0) for k in
                                 ("projects", "added", "updated", "total",
                                  "skipped", "failed")}
        return app.response_class(json.dumps(payload, ensure_ascii=False),
                                  mimetype="application/json")
    body = f'<div class="{cls}"><b>{q(title)}</b></div><div class="card">{items}</div><a class="btn" href="/">回到首页</a>'
    return layout("同步结果", body, back="/sync")


@app.post("/sync/pull")
def sync_pull():
    url, token = _sync_target()
    if not url:
        return _sync_result("没填电脑地址", ["先在上面填电脑地址，例如 http://192.168.1.23:8801"], ok=False)
    replace = request.form.get("replace") == "1"
    lines: list[str] = []
    try:
        info = http_json(url + "/api/ping", token)
        lines.append(f"已连上电脑（v{info.get('version')}，{info.get('projects')} 个项目）")
        data = http_json(url + "/api/projects", token)
        for item in data.get("projects", []):
            name = item["name"]
            one = http_json(url + "/api/project/" + urllib.parse.quote(name), token)
            remote_version = int(one.get("schemaVersion") or 1)
            if remote_version > SCHEMA_VERSION:
                return _sync_result(
                    f"电脑端数据版本过新（{remote_version} > 本机支持的 {SCHEMA_VERSION}）",
                    lines + ["先把本机程序（或 APK）升级到新版再来拉取，否则会丢字段"],
                    ok=False,
                )
            incoming = [rec_from_json(r) for r in one.get("records", [])]
            res = merge_into(name, [r for r in incoming if r], replace, one.get("meta"))
            lines.append(f"{name}：新增 {res['added']}，覆盖 {res['updated']}，合计 {res['total']} 条")
    except urllib.error.HTTPError as exc:
        return _sync_result(f"电脑拒绝了请求（HTTP {exc.code}）",
                            lines + ["多半是同步口令不对，核对电脑窗口里显示的 6 位口令"], ok=False)
    except Exception as exc:
        return _sync_result("连接电脑失败", lines + [str(exc)], ok=False)
    return _sync_result("拉取完成", lines)


@app.post("/sync/push")
def sync_push():
    url, token = _sync_target()
    if not url:
        return _sync_result("没填电脑地址", ["先在上面填电脑地址"], ok=False)
    replace = request.form.get("replace") == "1"
    lines: list[str] = []
    try:
        http_json(url + "/api/ping", token)
        for meta in core.list_projects():
            name = meta.get("name", "")
            payload = {
                "schemaVersion": SCHEMA_VERSION,
                "records": [rec_to_json(_with_extra(r, meta)) for r in core.read_records(name)],
                "replace": replace,
                "meta": {
                    "contract_days": meta.get("contract_days"),
                    "entry_date": meta.get("entry_date", ""),
                    "lead": meta.get("lead", ""),
                    "stage": meta.get("stage", ""),
                    "members": meta.get("members") or [],
                    "member_status": meta.get("member_status") or {},
                },
            }
            res = http_json(url + "/api/project/" + urllib.parse.quote(name), token, payload)
            lines.append(f"{name}：电脑端新增 {res.get('added')}，覆盖 {res.get('updated')}，合计 {res.get('total')} 条")
    except urllib.error.HTTPError as exc:
        return _sync_result(f"电脑拒绝了请求（HTTP {exc.code}）", lines + ["核对同步口令"], ok=False)
    except Exception as exc:
        return _sync_result("连接电脑失败", lines + [str(exc)], ok=False)
    return _sync_result("推送完成", lines)


PACK_SUFFIX = "_导入格式.xlsx"

# 同步包文件名口径：特殊前缀 + 日期（YYYYMMDD_HHMM），字符串排序就是时间顺序，
# 每次导出都生成新文件、不覆盖旧的。注意：只加在外层 zip 上，
# 包里的 xlsx 名不能带日期 —— 导入时是拿它还原项目名的。
PACK_PREFIX = "日报同步包_"


def pack_filename(when: dt.datetime | None = None) -> str:
    when = when or dt.datetime.now()
    return f"{PACK_PREFIX}{when:%Y%m%d_%H%M}.zip"


# 电脑版 v4.1 起同步包改成「项目总览同步.json + 同步包清单.json + 项目导入格式/*.xlsx」。
# 常量优先取 core 的口径（core 是两端唯一口径源），取不到再落回字面量。
SYNC_FORMAT = getattr(core, "SYNC_FORMAT", "daily-report-sync")
SYNC_FORMAT_VERSION = getattr(core, "SYNC_FORMAT_VERSION", 1)
SYNC_OVERVIEW_NAME = getattr(core, "SYNC_OVERVIEW_NAME", "项目总览同步.json")
SYNC_MANIFEST_NAME = getattr(core, "SYNC_MANIFEST_NAME", "同步包清单.json")
SYNC_PROJECTS_DIR = getattr(core, "SYNC_PROJECTS_DIR", "项目导入格式")


def project_overview(meta: dict) -> dict:
    """项目零散参数（负责人、入场时间、合同人天、阶段、人员）。与电脑版保持同一份。"""
    helper = getattr(core, "project_overview", None)
    if callable(helper):
        return helper(meta)
    return {
        "name": str(meta.get("name") or ""),
        "lead": str(meta.get("lead") or ""),
        "entry_date": str(meta.get("entry_date") or ""),
        "contract_days": meta.get("contract_days"),
        "stage": str(meta.get("stage") or ""),
        "members": list(meta.get("members") or []),
        "member_status": dict(meta.get("member_status") or {}),
        "created_at": str(meta.get("created_at") or ""),
        "updated_at": str(meta.get("updated_at") or ""),
    }


def _pack_json(zf, member: str) -> dict:
    """读包里的一个 json；缺失 / 损坏 / 不是对象一律当成空，绝不报错。"""
    try:
        raw = zf.read(member)
    except (KeyError, OSError, RuntimeError, zipfile.BadZipFile):
        return {}
    try:
        obj = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeDecodeError):
        return {}
    return obj if isinstance(obj, dict) else {}


def sync_pack_info(zf) -> dict:
    """认出同步包并给出可预览的信息。

    kind: pc        = 电脑版 v4.1 新格式（项目总览同步.json / 同步包清单.json）
          legacy    = 老手机版格式（只有 manifest.json + 平铺 xlsx）
          unknown   = 不是日报的同步包
    上层规则：格式不对、缺文件、字段不认识都只是"读不出来"，不抛异常。
    """
    try:
        members = zf.namelist()
    except (zipfile.BadZipFile, OSError):
        return {"kind": "unknown", "projects": [], "empty_projects": []}
    names = {Path(m).name for m in members}
    overview = _pack_json(zf, SYNC_OVERVIEW_NAME) if SYNC_OVERVIEW_NAME in names else {}
    manifest = _pack_json(zf, SYNC_MANIFEST_NAME) if SYNC_MANIFEST_NAME in names else {}
    legacy = _pack_json(zf, "manifest.json") if "manifest.json" in names else {}

    merged: dict[str, dict] = {}
    kind = "unknown"
    if overview or manifest:
        ok_overview = overview.get("format") in (None, SYNC_FORMAT)
        ok_manifest = manifest.get("format") in (None, SYNC_FORMAT)
        if ok_overview and ok_manifest:
            kind = "pc"
            for item in overview.get("projects") or []:
                if not isinstance(item, dict):
                    continue
                name = str(item.get("name") or "").strip()
                if name:
                    merged[name] = dict(item)
            for item in manifest.get("projects") or []:
                if not isinstance(item, dict):
                    continue
                name = str(item.get("name") or "").strip()
                if not name:
                    continue
                entry = merged.setdefault(name, {"name": name})
                entry["file"] = item.get("file") or ""
                entry["sha256"] = item.get("sha256") or ""
                entry["record_count"] = item.get("record_count",
                                                 entry.get("record_count", 0))
    if kind == "unknown":
        has_xlsx = any(Path(m).name.lower().endswith(".xlsx")
                       and not Path(m).name.startswith("~$") for m in members)
        if legacy or has_xlsx:
            kind = "legacy"
        for member in (members if kind == "legacy" else ()):
            base = Path(member).name
            if not base.lower().endswith(".xlsx") or base.startswith("~$"):
                continue
            name = base[: -len(".xlsx")]
            if name.endswith("_导入格式"):
                name = name[: -len("_导入格式")]
            if name:
                merged[name] = {"name": name, "file": member,
                                "record_count": 0, "legacy": True}

    info = {
        "kind": kind,
        "format_version": manifest.get("format_version")
        or overview.get("format_version") or 0,
        "schema_version": legacy.get("schemaVersion") or 0,
        "app_version": (manifest.get("app_version") or overview.get("app_version")
                        or legacy.get("generator") or ""),
        "generated_at": (manifest.get("generated_at") or overview.get("generated_at")
                         or legacy.get("exportedAt") or ""),
        "empty_projects": [str(x) for x in (manifest.get("empty_projects") or [])],
        "projects": list(merged.values()),
    }
    info["record_total"] = sum(int(p.get("record_count") or 0) for p in info["projects"])
    return info


def pack_summary(info: dict) -> str:
    """一行话说清这个包：谁生成的、什么时候、几个项目几条记录。"""
    if not info or info.get("kind", "unknown") == "unknown":
        return ""
    who = "电脑版" if info.get("kind") == "pc" else "手机版"
    ver = str(info.get("app_version") or "").replace("daily-report-mobile/", "")
    parts = ["生成 " + (_fmt_dt(info.get("generated_at")) or "时间未知")]
    if ver:
        parts.append(f"{who} {ver}")
    else:
        parts.append(who)
    parts.append(f"{len(info.get('projects') or [])} 个项目")
    if info.get("record_total"):
        parts.append(f"共 {info['record_total']} 条日报")
    if info.get("empty_projects"):
        parts.append(f"空项目 {len(info['empty_projects'])} 个")
    return " · ".join(parts)

# 离线导入：手机上这些目录里出现的 zip / xlsx 都能直接导入。
# 每项是 (根目录, 再往下走几层) —— 微信 / QQ / 钉钉收到的文件都放在 Download 的子目录里
# （Download/WeiXin、Download/DingTalk、Download/QQ），只扫一层是扫不到的。
LOCAL_SCAN_TARGETS: tuple[tuple[str, int], ...] = (
    ("/sdcard/Download", 2),
    ("/storage/emulated/0/Download", 2),
    ("/sdcard/tencent/QQfile_recv", 1),
    ("/sdcard/Documents", 1),
    ("/sdcard", 0),
)

# 兼容旧名（测试脚本里引用过）
LOCAL_SCAN_ROOTS = tuple(t[0] for t in LOCAL_SCAN_TARGETS)

DOWNLOAD_DIRS = ("/sdcard/Download", "/storage/emulated/0/Download")


def _local_allowed(path: Path) -> bool:
    text = str(path).replace("\\", "/").lower()
    env = os.environ.get("DAILY_REPORT_DOWNLOAD_DIR")
    if env:
        base = str(Path(env)).replace("\\", "/").lower().rstrip("/")
        if text.startswith(base):
            return True
    return any(text.startswith(root.lower()) for root in LOCAL_SCAN_ROOTS)


def _storage_writable(root: str) -> bool:
    """这个目录能不能真的建/删文件（「所有文件访问」没开时会 False）。"""
    p = Path(root)
    try:
        return p.is_dir() and _writable(p)
    except OSError:
        return False


def _download_dir() -> Path | None:
    """「下载」目录。

    注意：实测（Android 14 / MIUI）app 即使没开「所有文件访问」，也**能往「下载」里写**
    自己新建的文件 —— 受限的只是"读别人放的文件"。所以这里不预检写权限，
    真写失败再由调用方报错，免得把能用的导出误判成不可用。
    """
    env = os.environ.get("DAILY_REPORT_DOWNLOAD_DIR")
    if env:
        p = Path(env)
        return p if p.is_dir() else None
    for root in DOWNLOAD_DIRS:
        p = Path(root)
        try:
            if p.is_dir():
                return p
        except OSError:
            continue
    return None


def storage_ready() -> bool:
    """能不能读到「下载」里由别的应用放进去的文件（这才需要「所有文件访问」）。

    判据是目录里数得到东西：没开权限时 iterdir() 不报错，只是永远返回空。
    每次现算 —— 用户去设置里开完权限回来一刷新就生效。
    """
    d = _download_dir()
    if not d:
        return False
    try:
        for _ in d.iterdir():
            return True
    except OSError:
        return False
    return False


def _storage_steps() -> list[str]:
    return [
        "手机没给本应用「所有文件访问」权限，所以读不到、也写不进「下载」目录。",
        "打开方法（只需一次，之后一直有效）：",
        "设置 → 应用设置 → 应用管理 → 每日工作日报 → 权限管理 → 所有文件访问权限 → 允许",
        "小米 / HyperOS 若在这个路径找不到该项，先点「其他权限」，或在设置里直接搜索「所有文件访问」。",
        "授权后回到本页点「刷新」即可，不用重装。",
    ]


# 注意：不要在 WebView 里跳 intent:// —— 实测直接白屏报 net::ERR_UNKNOWN_URL_SCHEME
# （py2apk 的 MainActivity 没实现 shouldOverrideUrlLoading）。授权由 APK 的启动壳
# （原生启动壳 HikBoot）在原生层申请，页面这里只负责说明。
def _perm_card() -> str:
    """权限说明卡片（纯文字步骤；真正的申请在启动时由原生壳做）。"""
    return (
        '<div class="err"><b>「下载」目录读不到（还差一个权限）</b><br>'
        + "<br>".join(q(x) for x in _storage_steps()[1:3])
        + '<br><span class="muted">如果装好后第一次打开时没弹系统开关页，按上面的路径手动开一次即可。</span>'
        + '</div>'
    )


def _is_report_file(name: str) -> bool:
    low = name.lower()
    return any(k in low for k in ("日报", "同步包", "导入格式", "dailyreport"))


def _peek_pack(path: Path) -> dict | None:
    """看这个文件是不是同步包（只读 zip 目录和两个小 json，不解压内容）。"""
    if path.suffix.lower() != ".zip":
        return None
    try:
        with zipfile.ZipFile(path) as zf:
            return sync_pack_info(zf)
    except (zipfile.BadZipFile, OSError, RuntimeError, ValueError):
        return None


def _scan_local_files(limit: int = 80) -> tuple[list[dict], str]:
    """扫手机上的 zip / xlsx，返回 (文件列表, 提示)。

    授了「所有文件访问」后能读到微信/QQ/钉钉收到的文件（它们在 Download 的子目录里）。
    """
    seen: set[str] = set()
    items: list[dict] = []
    denied: list[str] = []

    def add(p: Path) -> None:
        key = str(p).lower()
        try:
            real = os.path.realpath(str(p)).lower()
        except OSError:
            real = key
        if key in seen or real in seen:
            return
        seen.add(key)
        seen.add(real)
        try:
            stat = p.stat()
        except OSError:
            return
        info = _peek_pack(p)
        items.append({
            "path": str(p),
            "name": p.name,
            "from": p.parent.name or "/",
            "kind": "同步包" if p.suffix.lower() == ".zip" else "单项目 xlsx",
            "size_kb": round(stat.st_size / 1024, 1),
            "mtime": dt.datetime.fromtimestamp(stat.st_mtime).strftime("%m-%d %H:%M"),
            "ts": stat.st_mtime,
            # 名字看不出来也不算数，能认出包结构就是日报的同步包（有人会改名再发过来）
            "hit": _is_report_file(p.name) or bool(info and info.get("kind") != "unknown"),
            "pack": info,
        })

    def walk(base: Path, depth: int) -> None:
        if len(items) >= limit:
            return
        try:
            entries = sorted(base.iterdir(), key=lambda x: x.name.lower())
        except PermissionError:
            denied.append(str(base))
            return
        except OSError:
            return
        for p in entries:
            if len(items) >= limit:
                return
            try:
                if p.is_dir():
                    if depth > 0 and not p.name.startswith("."):
                        walk(p, depth - 1)
                    continue
                if not p.is_file():
                    continue
            except OSError:
                continue
            if p.suffix.lower() in (".zip", ".xlsx"):
                add(p)

    targets = LOCAL_SCAN_TARGETS
    env = os.environ.get("DAILY_REPORT_DOWNLOAD_DIR")
    if env:
        targets = ((env, 2),) + targets
    for root, depth in targets:
        base = Path(root)
        try:
            if not base.exists():
                continue
        except OSError:
            continue
        walk(base, depth)

    # 与日报相关的排前面，其余按时间新→旧
    items.sort(key=lambda x: (not x["hit"], -x["ts"]))
    note = ""
    if denied:
        note = "这些目录读不到：" + "、".join(sorted(set(denied))[:3])
    return items, note


@app.get("/sync/local")
def sync_local():
    ready = storage_ready()
    items, note = _scan_local_files()
    hits = sum(1 for it in items if it["hit"])

    def row(it: dict) -> str:
        tag = ('<span style="display:inline-block;margin-left:6px;padding:1px 6px;border-radius:6px;'
               'background:#e8f3ff;color:#1a6fc4;font-size:12px;font-weight:600">日报相关</span>') if it["hit"] else ""
        where = f' · 来源 {q(it["from"])}' if it["from"] not in ("Download",) else ""
        pack = it.get("pack") or {}
        summary = pack_summary(pack) if pack else ""
        # 能读出包结构就直接告诉用户这个包是什么（生成时间 / 版本 / 项目数 / 条数）
        detail = f'<div class="muted" style="color:#1a6fc4">{q(summary)}</div>' if summary else ""
        look = (f'<a class="btn small ghost" style="width:auto;padding:8px 10px;margin:0 0 0 6px;text-decoration:none"'
                f' href="/sync/pack?path={q(it["path"])}">查看</a>') if summary else ""
        return (
            f'<form method="post" action="/sync/import-local" style="border-bottom:1px solid #eef2f6;padding:10px 0">'
            f'<input type="hidden" name="path" value="{q(it["path"])}">'
            f'<div style="display:flex;justify-content:space-between;align-items:center;gap:8px">'
            f'<div style="min-width:0"><div style="font-weight:600;word-break:break-all">{q(it["name"])}{tag}</div>'
            f'<div class="muted">{q(it["kind"])} · {it["size_kb"]} KB · {q(it["mtime"])}{where}</div>'
            f'{detail}</div>'
            f'<div style="display:flex;align-items:center">{look}'
            f'<button class="btn small ghost" style="width:auto;padding:8px 14px;margin:0">导入</button></div></div>'
            f"</form>"
        )

    # 有日报相关文件时，其余杂七杂八的压缩进折叠区，别把界面塞满
    rel = [it for it in items if it["hit"]]
    rest = [it for it in items if not it["hit"]]
    if rel:
        rows = "".join(row(it) for it in rel)
        if rest:
            rows += ('<details style="margin-top:10px"><summary class="muted">'
                     f'其他 {len(rest)} 个 zip / xlsx（一般不是日报的）</summary>'
                     + "".join(row(it) for it in rest) + "</details>")
    else:
        rows = "".join(row(it) for it in items)
    if not ready:
        head = _perm_card()
    else:
        head = (f'<div class="muted" style="padding:0 4px 8px">✅ 已允许读取手机存储 · 找到 {len(items)} 个可导入文件'
                + (f"，其中 {hits} 个与日报相关" if hits else "") + "</div>")
    extra = f'<div class="err">{q(note)}</div>' if note else ""
    empty = ('<div class="empty">还没找到可导入的 zip / xlsx<br>'
             '<span class="muted">把同步包用微信/QQ 发到手机（存到「下载」），再点刷新</span></div>')
    body = f"""
<div class="hint">不走网络也能导入：把 <b>日报同步包_日期.zip</b>（或单个项目的 xlsx）用微信/QQ 发到手机、存到「下载」，
或者用数据线拷到手机「下载」目录（含微信/QQ/钉钉的子文件夹），然后在这里点「导入」。</div>
{head}{extra}
<div class="card">{rows or empty}</div>
<a class="btn ghost" href="/sync/local">刷新列表</a>
<div class="muted" style="margin-top:14px;text-align:center">已扫描：下载目录（含微信/QQ/钉钉子文件夹）、Documents</div>"""
    return layout("离线导入", body, back="/sync")


@app.get("/sync/pack")
def sync_pack_view():
    """导入前先看看包里有什么：生成时间、版本、项目、每项目条数、本地是否已有。"""
    raw = (request.args.get("path") or "").strip()
    path = Path(raw)
    if not raw or not _local_allowed(path) or not path.is_file():
        return _sync_result("选的文件不存在", [raw or "（空）"], ok=False)
    try:
        with zipfile.ZipFile(path) as zf:
            info = sync_pack_info(zf)
    except (zipfile.BadZipFile, OSError) as exc:
        return _sync_result("打不开这个文件", [str(exc)], ok=False)
    if info["kind"] == "unknown":
        return _sync_result("认不出这个 zip", [
            "里面既没有「项目总览同步.json / 同步包清单.json」（电脑版 v4.1），也没有「manifest.json」（手机版）",
            "如果确认是日报同步包，也可以直接在列表里点「导入」试一次",
        ], ok=False)

    def proj_row(item: dict) -> str:
        name = str(item.get("name") or "")
        local = core.project_dir(name).exists()
        try:
            local_count = len(core.read_records(name)) if local else 0
            local_meta = core.load_meta(name) if local else {}
        except (OSError, ValueError):
            local_count, local_meta = 0, {}
        state = (f"本机已有 {local_count} 条" if local else "本机没有，将新建")
        params = []
        for label, key in (("负责人", "lead"), ("入场", "entry_date"),
                           ("合同人天", "contract_days"), ("阶段", "stage")):
            value = item.get(key)
            if value not in (None, ""):
                params.append(f"{label} {value}")
        members = item.get("members") or []
        if members:
            params.append("人员 " + "/".join(str(x) for x in members[:6]))
        count = item.get("record_count") or 0
        return ('<div class="row" style="border-bottom:1px solid #eef2f6;padding:8px 0">'
                f'<span class="k" style="min-width:0;word-break:break-all">{q(name)}</span>'
                f'<span class="v">{count} 条 · {q(state)}</span></div>'
                + (f'<div class="muted" style="padding:0 0 6px">{q(" · ".join(params))}</div>'
                   if params else ""))

    rows = "".join(proj_row(it) for it in info["projects"]) or \
        '<div class="empty">这个包里没有项目</div>'
    empty = ""
    if info["empty_projects"]:
        empty = ('<div class="muted" style="padding:6px 0">无日报的空项目（只带参数）：'
                 + q("、".join(info["empty_projects"])) + "</div>")
    body = f"""
<div class="card">
  <h3>{q(Path(path).name)}</h3>
  <div class="muted" style="color:#1a6fc4">{q(pack_summary(info))}</div>
  <div class="muted" style="margin-top:6px">大小 {round(path.stat().st_size / 1024, 1)} KB ·
  格式 {q("v" + str(info.get("format_version") or info.get("schema_version") or "1"))}</div>
</div>
<div class="card"><h3>包内项目（{len(info["projects"])} 个）</h3>{rows}{empty}</div>
<form method="post" action="/sync/import-local">
  <input type="hidden" name="path" value="{q(str(path))}">
  <label class="chip" style="display:inline-flex">
    <input type="checkbox" name="replace" value="1">同一天以包里为准（覆盖本机）
  </label>
  <label class="chip" style="display:inline-flex">
    <input type="checkbox" name="force" value="1">强制以包为准（本机更新过也照导）
  </label>
  <div class="muted" style="padding:0 4px 8px">两个都不勾时：同一天保留本机已有内容；
  本机项目比包更新时整包跳过该项目（与电脑版规则一致）。</div>
  <button class="btn" type="submit">导入这个包</button>
</form>
<a class="btn ghost" href="/sync/local">返回列表</a>"""
    return layout("包内容", body, back="/sync/local")


@app.post("/sync/import-local")
def sync_import_local():
    raw = (request.form.get("path") or "").strip()
    path = Path(raw)
    if not raw or not _local_allowed(path) or not path.exists():
        return _sync_result("选的文件不存在", [raw or "（空）"], ok=False)
    try:
        data = path.read_bytes()
    except PermissionError:
        return _sync_result("没有读取权限",
                            ["去「设置 → 应用 → 每日工作日报 → 权限」打开「所有文件访问」"], ok=False)
    except OSError as exc:
        return _sync_result("读取失败", [str(exc)], ok=False)
    replace = request.form.get("replace") == "1"
    force = request.form.get("force") == "1"
    if path.suffix.lower() == ".zip":
        return _do_import_pack(data, replace, force)
    # 单个项目的 xlsx：用文件名当项目名
    name = path.stem
    if name.endswith("_导入格式"):
        name = name[: -len("_导入格式")]
    base = DATA_ROOT / "_tmp"
    base.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="l", dir=str(base)))
    try:
        target = tmp_dir / "in.xlsx"
        target.write_bytes(data)
        parsed, errors = core.parse_import_file(target)
        res = merge_into(name, parsed, replace)
    except Exception as exc:
        return _sync_result("导入失败", [str(exc)], ok=False)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    line = f"{name}：新增 {res['added']}，覆盖 {res['updated']}，合计 {res['total']} 条"
    if errors:
        line += f"（{len(errors)} 行有提示）"
    return _sync_result("导入完成", [line])


def _build_sync_pack() -> tuple[bytes, list[str]] | None:
    """打同步包；没有可导出的日报时返回 None。

    结构跟电脑版 v4.1 完全一致（format_version=1），电脑端点「导入同步包」就能收：
      项目总览同步.json        项目参数（负责人/入场/人天/阶段/人员状态）
      同步包清单.json          生成时间、程序版本、每项目条数与 sha256
      项目导入格式/<项目>_导入格式.xlsx
    项目参数只放在 json 里，不写进 xlsx 台账。另外仍写一份老的 manifest.json，
    让 0.6.6 及更早的手机端也能导入（它只按文件名认 xlsx，会忽略多出来的 json）。
    """
    projects = core.list_projects()
    if not projects:
        return None
    generated = _iso_now()
    overview: list[dict] = []
    files: list[dict] = []
    empty: list[str] = []
    names: list[str] = []
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in projects:
            name = str(item.get("name") or "").strip()
            if not name:
                continue
            try:
                meta = core.load_meta(name)
            except (OSError, ValueError):
                continue
            info = project_overview(meta)
            records = core.read_records(name)
            info["record_count"] = len(records)
            info["last_date"] = records[-1]["date"].isoformat() if records else ""
            overview.append(info)
            if not records:
                empty.append(name)
                continue
            data = _build_xlsx(lambda p, n=name: core.export_records(n, p))
            rel = f"{SYNC_PROJECTS_DIR}/{core.safe_name(name)}{PACK_SUFFIX}"
            zf.writestr(rel, data)
            files.append({"name": name, "file": rel, "record_count": len(records),
                          "sha256": hashlib.sha256(data).hexdigest(),
                          "size": len(data)})
            names.append(name)
        if not overview:
            return None
        manifest = {
            "format": SYNC_FORMAT,
            "format_version": SYNC_FORMAT_VERSION,
            "app_version": APP_VERSION,
            "generated_at": generated,
            "project_count": len(overview),
            "empty_projects": empty,
            "projects": files,
        }
        payload = {
            "format": SYNC_FORMAT,
            "format_version": SYNC_FORMAT_VERSION,
            "app_version": APP_VERSION,
            "generated_at": generated,
            "note": "项目参数只放在本文件，不写入各项目 Excel 台账。",
            "projects": overview,
        }
        legacy = {
            "schemaVersion": SCHEMA_VERSION,
            "generator": GENERATOR,
            "exportedAt": generated,
            "projects": [{"name": p["name"], "records": p["record_count"]}
                         for p in overview],
        }
        zf.writestr(SYNC_OVERVIEW_NAME, json.dumps(payload, ensure_ascii=False, indent=2))
        zf.writestr(SYNC_MANIFEST_NAME, json.dumps(manifest, ensure_ascii=False, indent=2))
        zf.writestr("manifest.json", json.dumps(legacy, ensure_ascii=False, indent=2))
    buf.seek(0)
    return buf.getvalue(), names


@app.get("/sync/export-all")
def sync_export_all():
    """直接下载同步包（电脑网页版用）。

    手机上的 WebView 不处理下载，点了不会有任何反应，所以手机端走 /sync/save-all。
    """
    # 口令由 _access_guard 统一把关（APK-06），这里不再单独贴校验。
    pack = _build_sync_pack()
    if not pack:
        return _sync_result("本机没有可导出的日报", ["先填几条日报再导出同步包"], ok=False)
    data, _names = pack
    return _deliver(data, pack_filename(), "application/zip")


@app.post("/sync/save-all")
def sync_save_all():
    """把同步包写进手机「下载」目录 —— WebView 不下载文件，只能服务端落盘。"""
    target_dir = _download_dir()
    if not target_dir:
        return _sync_result("找不到手机「下载」目录", _storage_steps(), ok=False)
    pack = _build_sync_pack()
    if not pack:
        return _sync_result("本机没有可导出的日报", ["先填几条日报再导出同步包"], ok=False)
    data, names = pack
    fn = pack_filename()
    target = target_dir / fn
    # 同一分钟内导出两次也不覆盖：日报同步包_20261213_1812_2.zip
    if target.exists():
        stem = fn[:-4]
        i = 2
        while (target_dir / f"{stem}_{i}.zip").exists():
            i += 1
        fn = f"{stem}_{i}.zip"
        target = target_dir / fn
    try:
        target.write_bytes(data)
    except OSError as exc:
        return _sync_result("写入「下载」目录失败", [str(exc)] + _storage_steps(), ok=False)
    return _sync_result("同步包已保存到手机「下载」", [
        f"文件名：{fn}",
        f"大小：{round(len(data) / 1024, 1)} KB（{len(names)} 个项目：{'、'.join(names)}）",
        f"完整位置：{target}",
        "在手机「文件管理 → 下载」里能找到它，用微信/QQ 发给电脑即可。",
        "电脑上：日报系统 → 项目 → 直接导入（或网页版 → 同步 → 选文件导入）。",
    ])


@app.post("/sync/import-pack")
def sync_import_pack():
    """把同步包里的每个 xlsx 按文件名还原成项目并合并记录（通过上传文件）。"""
    # 口令由 _access_guard 统一把关（APK-06）。
    up = request.files.get("file")
    if not up or not up.filename:
        return _sync_result("没选文件", ["用下面的「从电脑地址导入」更省事"], ok=False)
    return _do_import_pack(up.read(), request.form.get("replace") == "1",
                           request.form.get("force") == "1")


@app.post("/sync/import-pack-url")
def sync_import_pack_url():
    """不用文件选择器：手机直接按地址把同步包下载下来导入。

    Android WebView 不保证实现 onShowFileChooser，<input type=file> 会点了没反应，
    所以手机上一律走这条。地址默认是「电脑地址 + /sync/export-all」。
    """
    # 口令由 _access_guard 统一把关（APK-06）。
    url, token = _sync_target()
    target = (request.form.get("pack_url") or "").strip()
    if not target:
        if not url:
            return _sync_result("没填地址", ["填电脑地址后重试，例如 http://192.168.1.23:8801"], ok=False)
        target = url.rstrip("/") + "/sync/export-all"
    if not target.startswith("http"):
        target = "http://" + target
    try:
        req = urllib.request.Request(target, headers={"X-Sync-Token": token})
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
    except urllib.error.HTTPError as exc:
        return _sync_result(f"下载同步包失败（HTTP {exc.code}）",
                            [f"地址：{target}", "口令不对或该地址不是同步服务"], ok=False)
    except Exception as exc:
        return _sync_result("下载同步包失败", [f"地址：{target}", str(exc)], ok=False)
    return _do_import_pack(data, request.form.get("replace") == "1",
                           request.form.get("force") == "1")


def _import_pc_pack(zf, info: dict, tmp_dir: Path, replace: bool, force: bool,
                    stats: dict | None = None) -> list[str]:
    """电脑版 v4.1 同步包：逐项目合并，规则与电脑版 core.import_sync_package 一致。

      · 默认「以时间较晚者为准」：本地项目 updated_at 晚于包的 generated_at 就跳过；
      · force=True 时忽略上面的判断，照包导入；
      · replace 只影响同一天的日报（本机已有则保留，勾了才覆盖）；
      · 项目参数按 core._merge_overview 的规则合并；
      · 单个项目失败不影响其它项目。

    stats：传了就把逐项目计数累加进去（给机器调用看的 counts）。
    """
    generated = _parse_iso(info.get("generated_at"))
    members = set(zf.namelist())
    lines: list[str] = []
    for item in info.get("projects") or []:
        name = str(item.get("name") or "").strip()
        rel = str(item.get("file") or "").strip()
        if not name and rel:                     # 总览缺失时用文件名还原项目名
            name = Path(rel).stem
            if name.endswith("_导入格式"):
                name = name[: -len("_导入格式")]
        if not name:
            continue
        exists = core.project_dir(name).exists()
        if exists and not force:
            try:
                local_updated = _parse_iso(core.load_meta(name).get("updated_at"))
            except (OSError, ValueError):
                local_updated = None
            if local_updated and generated and local_updated > generated:
                lines.append(
                    f"{name}：本地数据更新（{_fmt_dt(local_updated)} 晚于包 "
                    f"{_fmt_dt(generated)}），已跳过；要以包为准就勾「强制以包为准」"
                )
                _bump(stats, skipped=1)
                continue
        try:
            parsed: list[dict] = []
            warns: list[str] = []
            if rel and rel in members:
                target = tmp_dir / ("in_" + Path(rel).name)
                with zf.open(rel) as src, open(target, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                parsed, warns = core.parse_import_file(target)
            res = merge_into(name, parsed, replace, item)
            _bump(stats, projects=1, added=res["added"], updated=res["updated"],
                  total=res["total"])
            line = (f"{name}：{'更新' if exists else '新建'} · 新增 {res['added']}，"
                    f"覆盖 {res['updated']}，合计 {res['total']} 条")
            if res.get("meta_changed"):
                line += " · 项目参数已按包同步"
            if warns:
                line += f"（{len(warns)} 行有提示）"
            lines.append(line)
        except Exception as exc:                  # 单个项目失败不影响其它项目
            lines.append(f"{name}：导入失败 —— {exc}")
            _bump(stats, failed=1)
    if info.get("empty_projects"):
        lines.append("无日报项目（只合并参数）：" + "、".join(info["empty_projects"]))
    return lines


def _do_import_pack(data: bytes, replace: bool, force: bool = False):
    """同步包字节流 → 逐个项目还原并合并。

    电脑版 v4.1 新格式与老手机版格式（manifest.json + 平铺 xlsx）都认；
    认不出来的 zip 一律给一句人话，不抛异常。
    """
    base = DATA_ROOT / "_tmp"
    base.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="p", dir=str(base)))
    stats: dict = {"projects": 0, "added": 0, "updated": 0, "total": 0,
                   "skipped": 0, "failed": 0}
    try:
        pack = tmp_dir / "pack.zip"
        pack.write_bytes(data)
        try:
            zf = zipfile.ZipFile(pack)
        except zipfile.BadZipFile:
            return _sync_result("下载到的不是有效 zip", ["确认地址指向同步包（.zip）"],
                                ok=False, stats=stats)
        with zf:
            info = sync_pack_info(zf)
            if info["kind"] == "pc":
                lines = [f"电脑版同步包：{pack_summary(info)}"]
                merged = _import_pc_pack(zf, info, tmp_dir, replace, force, stats)
                if not merged:
                    lines.append("包里没有项目（电脑端导出时可能一个都没勾选）")
                lines += merged
                return _sync_result("同步包导入完成", lines, stats=stats)
            if info["kind"] == "unknown":
                return _sync_result("认不出这个 zip", [
                    "里面没有 项目总览同步.json / 同步包清单.json（电脑版 v4.1 同步包），",
                    "也没有 manifest.json 或 *_导入格式.xlsx（手机版同步包）。",
                ], ok=False, stats=stats)
            manifest = _pack_json(zf, "manifest.json")
            try:
                remote_version = int(manifest.get("schemaVersion") or 1)
            except (TypeError, ValueError):
                remote_version = 1
            if remote_version > SCHEMA_VERSION:
                return _sync_result(
                    f"同步包版本过新（{remote_version} > 本机支持的 {SCHEMA_VERSION}）",
                    ["先把本机程序（或 APK）升级到新版，再导入这个包",
                     f"生成端：{manifest.get('generator') or '未知'}",
                     "旧版本强行导入会丢字段，所以这里直接拒绝"],
                    ok=False,
                    stats=stats,
                )
            lines = [
                f"手机版同步包：{pack_summary(info)}"
                + (f" · schemaVersion={remote_version}" if manifest else "")
            ]
            for member in zf.namelist():
                fn = Path(member).name
                if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
                    continue
                name = fn[: -len(".xlsx")]
                if name.endswith("_导入格式"):
                    name = name[: -len("_导入格式")]
                target = tmp_dir / fn
                with zf.open(member) as src, open(target, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                try:
                    parsed, errors = core.parse_import_file(target)
                    res = merge_into(name, parsed, replace)
                    _bump(stats, projects=1, added=res["added"], updated=res["updated"],
                          total=res["total"])
                    lines.append(
                        f"{name}：新增 {res['added']}，覆盖 {res['updated']}，合计 {res['total']} 条"
                        + (f"（{len(errors)} 行有提示）" if errors else "")
                    )
                except Exception as exc:
                    lines.append(f"{name}：导入失败 —— {exc}")
                    _bump(stats, failed=1)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    if len(lines) <= 1:
        return _sync_result("包里没有可识别的 xlsx", ["同步包应由日报系统导出"],
                            ok=False, stats=stats)
    return _sync_result("同步包导入完成", lines, stats=stats)


if __name__ == "__main__":
    core.ensure_dirs()
    import socket

    host = effective_host()
    print("=" * 52)
    print("  每日工作日报 · 手机网页版 v" + APP_VERSION)
    print("=" * 52)
    print("数据目录: " + str(DATA_ROOT))
    print("同步口令: " + sync_token())
    print(f"本机访问: http://127.0.0.1:{PORT}")
    if host in ("0.0.0.0", "::"):
        print("")
        print("!! 已开放局域网访问（设置里的开关是开着的）")
        print("!! 同网段设备可访问本机，所有接口都要求同步口令")
        print("!! 不打算用 Wi-Fi 同步时，请到「设置 → 允许局域网访问」关掉")
    else:
        print("局域网访问: 已关闭（只允许本机 / adb forward）")
    if host not in ("127.0.0.1", "localhost"):
        try:
            print("局域网地址（手机要连同一个 Wi-Fi）:")
            for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
                ip = info[4][0]
                if not ip.startswith("127.") and not ip.startswith("169.254."):
                    print(f"  http://{ip}:{PORT}")
        except Exception:
            pass
        print(f"  （没列出来就运行 ipconfig 看 IPv4 地址，拼成 http://该地址:{PORT}）")
    print("按 Ctrl+C 结束")
    print("=" * 52, flush=True)
    app.run(host=host, port=PORT, debug=False)
