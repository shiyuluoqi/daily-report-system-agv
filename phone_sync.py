# -*- coding: utf-8 -*-
"""手机同步三件套：从手机拉同步包、三模式并集合并、把合并结果推回手机。

设计要点（v4.4）：
- 本模块不依赖 Tk，可被单测直接调用；
- 合并语义：日报按日期取并集（两端独有日期都保留），同日期冲突时听「主端」；
  项目参数（负责人/入场/合同人天/阶段/人员/在职状态）整包取主端；
- 三模式：newer（默认，比 updated_at，较新一方为主端，缺失/非法时降级为 PC 主端并标注原因）、
  pc（永远 PC 为主端）、app（永远手机为主端）；
- 数据安全：写盘前对将被改动/新建的项目自动备份（复用 core 的 备份/<日期>/<项目>/导入模板.xlsx 结构，
  可在「备份还原」页直接还原）；
- 口令只进请求头与内存，不写日志、不写同步包、不进异常信息。
"""
from __future__ import annotations

import datetime as dt
import json
import shutil
import socket
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from pathlib import Path

import core

MODE_NEWER = "newer"
MODE_PC = "pc"
MODE_APP = "app"
MODE_LABELS = {MODE_NEWER: "时间靠后为准", MODE_PC: "以 PC 为准", MODE_APP: "以 APP 为准"}
MODES = tuple(MODE_LABELS)

DEFAULT_PORT = 5000
USB_ADDRESS = "127.0.0.1:15000"      # adb forward tcp:15000 tcp:5000 后的地址
FETCH_PATH = "/sync/export-all"
PUSH_PATH = "/sync/import-pack"


class PhoneSyncError(Exception):
    """带「怎么办」提示的同步错误；message 不会包含口令。"""

    def __init__(self, message: str, hint: str = ""):
        super().__init__(message)
        self.message = message
        self.hint = hint

    def as_dict(self) -> dict:
        return {"error": self.message, "hint": self.hint}


def parse_address(address: str, default_port: int = DEFAULT_PORT) -> tuple[str, int]:
    """把 '192.168.1.5:5000' / '192.168.1.5' / 'http://host:port' 解析成 (host, port)。"""
    text = str(address or "").strip()
    for prefix in ("http://", "https://"):
        if text.lower().startswith(prefix):
            text = text[len(prefix):]
    text = text.rstrip("/")
    if not text:
        raise PhoneSyncError("请先填写手机地址", "例如 192.168.1.20:5000；USB 连接填 127.0.0.1:15000")
    host, port = text, default_port
    if ":" in text:
        head, _, tail = text.rpartition(":")
        if not head:
            raise PhoneSyncError(f"地址「{text}」缺少主机名",
                                 "格式应为 IP:端口，例如 192.168.1.20:5000")
        host, port_text = head, tail
        try:
            port = int(port_text)
        except ValueError:
            raise PhoneSyncError(f"端口「{port_text}」不是数字",
                                 "端口是 4 位数字，默认 5000；USB 场景是 15000")
    if not host:
        raise PhoneSyncError("地址里没有主机名", "例如 192.168.1.20:5000")
    if not (0 < port < 65536):
        raise PhoneSyncError(f"端口 {port} 超出范围", "端口应在 1~65535；手机默认 5000")
    return host, port


def _url(host: str, port: int, path: str) -> str:
    return f"http://{host}:{port}{path}"


def _friendly(exc: BaseException, host: str, port: int, action: str) -> PhoneSyncError:
    """把网络异常翻成人话：原因 + 下一步。"""
    if isinstance(exc, PhoneSyncError):
        return exc
    if isinstance(exc, urllib.error.HTTPError):
        code = exc.code
        if code in (401, 403):
            return PhoneSyncError(f"口令不对（手机返回 {code}）",
                                  "看手机上「同步」页显示的 6 位口令，重新输入")
        if code == 404:
            return PhoneSyncError(f"手机上没有这个接口（404）",
                                  "手机版太旧了，请升级到 0.6.9 或更新版本")
        if code >= 500:
            return PhoneSyncError(f"手机端处理失败（{code}）",
                                  "先在手机上重开一次同步页再试；仍然失败请把手机日志发给开发")
        return PhoneSyncError(f"手机返回错误 {code}", "换「时间靠后为准」重试一次，或先用同步包手动导入")
    if isinstance(exc, urllib.error.URLError):
        reason = getattr(exc, "reason", exc)
        if isinstance(reason, (socket.timeout, TimeoutError)):
            return PhoneSyncError(
                f"连接超时（{host}:{port}）",
                "多半是手机和电脑不在同一网段，或被防火墙/热点隔离拦住了。"
                f"先确认两者在同一 Wi-Fi 下能互相访问；着急就改用 USB："
                f"adb forward tcp:15000 tcp:5000 后地址填 {USB_ADDRESS}")
        if isinstance(reason, ConnectionRefusedError):
            return PhoneSyncError(
                f"对方拒绝连接（{host}:{port}）",
                "手机 App 默认只监听本机，Wi-Fi 同步需要先在手机里打开「允许局域网访问」"
                "（默认关闭，勾选后重启生效）；或者改用 USB 数据线："
                f"adb forward tcp:15000 tcp:5000 后地址填 {USB_ADDRESS}")
        if isinstance(reason, socket.gaierror):
            return PhoneSyncError(f"地址解析不了（{host}）",
                                  "检查 IP 是否写错；也可以改用 USB：adb forward tcp:15000 tcp:5000 后填 127.0.0.1:15000")
        return PhoneSyncError(
            f"{action}时连不上手机（{reason}）",
            "确认手机在线、地址端口正确；Wi-Fi 场景还需在手机里打开「允许局域网访问」，"
            "或改用 USB（先 adb forward tcp:15000 tcp:5000）")
    if isinstance(exc, (socket.timeout, TimeoutError)):
        return PhoneSyncError(f"{action}超时",
                              "先确认手机和电脑同一网段、没被防火墙拦；也可改用 USB 数据线同步")
    return PhoneSyncError(f"{action}失败：{exc}", "换「时间靠后为准」重试；仍失败请用同步包手动导入")


def _request(url: str, token: str, *, data: bytes | None = None,
             content_type: str | None = None, timeout: float = 10,
             action: str = "同步") -> bytes:
    headers = {"X-Sync-Token": str(token or "")}
    if content_type:
        headers["Content-Type"] = content_type
    req = urllib.request.Request(url, data=data, headers=headers,
                                 method="POST" if data is not None else "GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read()
    except BaseException as exc:      # 统一翻译成人话（口令不会出现在这里）
        parsed = urllib.parse.urlsplit(url)
        raise _friendly(exc, parsed.hostname or "", parsed.port or DEFAULT_PORT, action)


def fetch_phone_pack(host: str, port: int = DEFAULT_PORT, token: str = "",
                     timeout: float = 10, address: str | None = None) -> bytes:
    """从手机拉一份同步包（zip 字节）。address 给了就按它解析 host/port。"""
    if address:
        host, port = parse_address(address, port)
    body = _request(_url(host, port, FETCH_PATH), token, timeout=timeout,
                    action="拉取手机同步包")
    if not body:
        raise PhoneSyncError("手机返回了空包", "手机上可能一个项目都没有；先在手机上建一条日报再同步")
    if not zipfile.is_zipfile(_BytesReader(body)):
        raise PhoneSyncError("手机返回的不是同步包（zip 已损坏或版本不匹配）",
                             "确认手机版是 0.6.9 或更新版本；仍失败请用「导出同步包」手动传")
    return body


class _BytesReader:
    """给 zipfile.is_zipfile 用的最小文件对象（避免落盘）。"""

    def __init__(self, data: bytes):
        self._data = data
        self._pos = 0

    def read(self, size: int = -1) -> bytes:
        if size is None or size < 0:
            chunk, self._pos = self._data[self._pos:], len(self._data)
            return chunk
        chunk = self._data[self._pos:self._pos + size]
        self._pos += len(chunk)
        return chunk

    def seek(self, offset: int, whence: int = 0) -> int:
        if whence == 0:
            self._pos = offset
        elif whence == 1:
            self._pos += offset
        else:
            self._pos = len(self._data) + offset
        return self._pos

    def tell(self) -> int:
        return self._pos


def _multipart(fields: dict[str, str], file_field: str, filename: str,
               payload: bytes) -> tuple[bytes, str]:
    boundary = "----DailyReportSync" + uuid.uuid4().hex
    parts: list[bytes] = []
    for key, value in (fields or {}).items():
        parts.append(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"{key}\"\r\n\r\n"
            f"{value}\r\n".encode("utf-8"))
    parts.append(
        f"--{boundary}\r\nContent-Disposition: form-data; name=\"{file_field}\"; "
        f"filename=\"{filename}\"\r\nContent-Type: application/zip\r\n\r\n".encode("utf-8"))
    parts.append(payload)
    parts.append(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    return b"".join(parts), f"multipart/form-data; boundary={boundary}"


def push_pack(host: str, port: int = DEFAULT_PORT, token: str = "",
              zip_bytes: bytes | None = None, timeout: float = 30,
              address: str | None = None, filename: str = "pc_sync.zip") -> dict:
    """把合并后的同步包推给手机（force=1&replace=1，保证手机落到合并结果）。"""
    if address:
        host, port = parse_address(address, port)
    if not zip_bytes:
        raise PhoneSyncError("没有要推送的内容", "先点「同步」再推；或检查导出是否成功")
    body, content_type = _multipart({"force": "1", "replace": "1"}, "file", filename, zip_bytes)
    raw = _request(_url(host, port, PUSH_PATH), token, data=body,
                   content_type=content_type, timeout=timeout, action="推送合并结果")
    summary: dict = {}
    try:
        parsed = json.loads(raw.decode("utf-8", "replace") or "{}")
        if isinstance(parsed, dict):
            summary = parsed
    except ValueError:
        summary = {"raw": raw[:200].decode("utf-8", "replace")}
    return {"ok": True, "status": 200, "summary": summary, "bytes": len(zip_bytes)}


def _decide_main(mode: str, pc_last: str, pc_count: int,
                 app_last: str, app_count: int) -> tuple[str, str]:
    """判定主端，返回 (pc/app, 原因)。

    判定键是 (最近日报日期, 日报条数) 的字典序：大者为主端，完全相同时 PC 为主端。
    不用 updated_at —— 手机每次导入都会把 updated_at 刷成「现在」，用它比必然误判；
    而且两端时间戳都是无时区的本机时间，机器时钟偏差也会歪。
    """
    if mode == MODE_PC:
        return MODE_PC, "按「以 PC 为准」指定"
    if mode == MODE_APP:
        return MODE_APP, "按「以 APP 为准」指定"
    pc_key = (str(pc_last or ""), int(pc_count or 0))
    app_key = (str(app_last or ""), int(app_count or 0))
    if app_key > pc_key:
        return MODE_APP, (f"手机更靠后（最近日报 {app_last or '无'} / {app_count} 条 > "
                          f"PC {pc_last or '无'} / {pc_count} 条）")
    if pc_key > app_key:
        return MODE_PC, (f"PC 更靠后（最近日报 {pc_last or '无'} / {pc_count} 条 > "
                         f"手机 {app_last or '无'} / {app_count} 条）")
    return MODE_PC, (f"两端一致（最近日报 {pc_last or '无'} / {pc_count} 条），"
                     "按约定以 PC 为主端")


def _backup_project(name: str) -> str:
    """把项目的导入模板备份进 备份/<日期>/<项目>/，与「备份还原」页共用结构。"""
    today = dt.date.today().isoformat()
    out = core.backup_root() / today / core.safe_name(name) / core.BACKUP_FILE_NAME
    out.parent.mkdir(parents=True, exist_ok=True)
    records = core.read_records(name)
    core.export_records(name, out, records)
    (out.parent / core.BACKUP_INFO_NAME).write_text(
        json.dumps({"name": name, "date": today, "records": len(records),
                    "backed_at": core._iso_now(), "reason": "phone_sync"},
                   ensure_ascii=False, indent=2), encoding="utf-8")
    return str(out)


def _apply_params(meta: dict, item: dict, main: str, created: bool) -> None:
    """项目参数整包取主端：主端是 PC 就保留本地、只补空；主端是手机就整包覆盖。"""
    if main == MODE_PC and not created:
        # 主端是 PC：本地已有的参数一律不动，只把本地缺的补上（成员池只增不删）
        for key in ("lead", "entry_date", "stage"):
            value = str(item.get(key) or "").strip()
            if value and not str(meta.get(key) or "").strip():
                meta[key] = value
        if item.get("contract_days") not in (None, "") and meta.get("contract_days") in (None, ""):
            meta["contract_days"] = item.get("contract_days")
        core.add_members_to_meta(meta, item.get("members") or [])
        raw_status = meta.get("member_status") or {}
        status = {m: core.normalize_member_status(v) for m, v in raw_status.items()}
        changed = status != raw_status
        members = set(meta.get("members") or [])
        for member, value in (item.get("member_status") or {}).items():
            value = core.normalize_member_status(value, default="")
            if member in members and value and status.get(member) != value:
                status[member] = value
                changed = True
        if changed:
            meta["member_status"] = status
        return
    for key in ("lead", "entry_date", "stage"):
        value = item.get(key)
        if value not in (None, ""):
            meta[key] = value
    if item.get("contract_days") not in (None, ""):
        meta["contract_days"] = item.get("contract_days")
    pack_members = [str(m).strip() for m in (item.get("members") or [])
                    if not core.is_placeholder_name(m)]
    kept = []
    for member in pack_members:
        if member not in kept:
            kept.append(member)
    if kept or created:
        meta["members"] = kept
    status = {}
    for member, value in (item.get("member_status") or {}).items():
        value = core.normalize_member_status(value, default="")
        if member in kept and value:
            status[member] = value
    meta["member_status"] = status
    meta["updated_at"] = core._iso_now()


def merge_with_phone(pack_bytes: bytes, mode: str = MODE_NEWER,
                     names: list[str] | None = None, backup: bool = True,
                     pack_name: str = "phone_sync.zip") -> dict:
    """把手机同步包与本地台账按三模式合并并落盘，返回逐项目报告。"""
    if mode not in MODES:
        raise PhoneSyncError(f"未知的同步模式：{mode}",
                             "可选：newer（时间靠后为准）/ pc（以 PC 为准）/ app（以 APP 为准）")
    if not pack_bytes:
        raise PhoneSyncError("手机同步包是空的", "重新点一次同步；或先在手机上导出同步包再导入")
    wanted: list[str] | None = None
    if names is not None:
        wanted = []
        for raw in names:
            name = str(raw or "").strip()
            if name and name not in wanted:
                wanted.append(name)

    core.ensure_dirs()
    tmp = Path(tempfile.mkdtemp(prefix="phonesync_", dir=str(core.DATA_DIR)))
    pack_path = tmp / pack_name
    pack_path.write_bytes(pack_bytes)
    try:
        pkg = core.read_sync_package(pack_path)
        report = {"mode": mode, "mode_label": MODE_LABELS[mode],
                  "generated_at": pkg.get("generated_at", ""),
                  "app_version": pkg.get("app_version", ""),
                  "projects": [], "errors": [], "backups": []}
        wanted_set = set(wanted) if wanted is not None else None
        with zipfile.ZipFile(pack_path) as z:
            members = set(z.namelist())
            for item in pkg["projects"]:
                name = str(item.get("name") or "").strip()
                if not name:
                    continue
                if wanted_set is not None and name not in wanted_set:
                    continue
                entry = {"name": name, "added": 0, "updated": 0, "kept": 0, "conflicts": 0,
                         "main": MODE_PC, "main_reason": "", "created": False,
                         "backup": "", "record_total": 0}
                try:
                    _merge_one(z, members, tmp, item, mode, entry, backup, report)
                except PhoneSyncError as exc:
                    report["errors"].append({"name": name, **exc.as_dict()})
                    continue
                except Exception as exc:      # 单个项目失败不影响其它项目
                    report["errors"].append({"name": name, "error": str(exc), "hint": ""})
                    continue
                report["projects"].append(entry)
        missing = [n for n in (wanted or []) if n not in {p["name"] for p in report["projects"]}
                   and n not in {e["name"] for e in report["errors"]}]
        for name in missing:
            report["errors"].append({"name": name, "error": "手机同步包里没有这个项目",
                                     "hint": "先在手机上打开该项目并填一条日报，或在「范围」里改成全部项目"})
        return report
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _merge_one(z: zipfile.ZipFile, members: set[str], tmp: Path, item: dict,
               mode: str, entry: dict, backup: bool, report: dict) -> None:
    name = entry["name"]
    rel = str(item.get("file") or "").strip()
    local_exists = core.meta_path(name).exists()
    local_meta = core.load_meta(name) if local_exists else {}
    phone_records: list[dict] = []
    sections: dict = {}
    if rel:
        if rel not in members:
            raise PhoneSyncError(f"同步包里缺少 {name} 的明细表",
                                 "让手机重新导出一次；或改用「导入同步包」手动处理")
        xlsx = tmp / f"p_{core.safe_name(name)}.xlsx"
        xlsx.write_bytes(z.read(rel))
        phone_records, _warn = core.parse_import_file(xlsx)
        try:
            sections = core.parse_import_sections(xlsx)
        except Exception:
            sections = {}

    local_records = core.read_records(name) if local_exists else []
    pc_last = local_records[-1]["date"].isoformat() if local_records else ""
    pc_count = len(local_records)
    app_last = str(item.get("last_date") or "")
    if not app_last and phone_records:
        app_last = max(r["date"] for r in phone_records).isoformat()
    app_count = int(item.get("record_count") or len(phone_records) or 0)
    main, reason = _decide_main(mode, pc_last, pc_count, app_last, app_count)
    entry["main"], entry["main_reason"] = main, reason
    entry["pc_last_date"], entry["app_last_date"] = pc_last, app_last
    entry["pc_count"], entry["app_count"] = pc_count, app_count
    entry["winner"] = main
    entry["reason"] = reason
    entry["pc_updated_at"] = str(local_meta.get("updated_at") or "")
    entry["app_updated_at"] = str(item.get("updated_at") or "")

    local_map = {r["date"]: r for r in local_records}
    phone_map = {r["date"]: r for r in phone_records}
    merged: dict[dt.date, dict] = {}
    for date in sorted(set(local_map) | set(phone_map)):
        in_local, in_phone = date in local_map, date in phone_map
        if in_local and in_phone:
            entry["conflicts"] += 1
            if main == MODE_APP:
                merged[date] = phone_map[date]
                if _differs(local_map[date], phone_map[date]):
                    entry["updated"] += 1
            else:
                merged[date] = local_map[date]
        elif in_phone:
            merged[date] = phone_map[date]
            entry["added"] += 1
        else:
            merged[date] = local_map[date]
            entry["kept"] += 1

    will_change = bool(entry["added"] or entry["updated"] or not local_exists)
    if backup and will_change and local_exists and local_records:
        entry["backup"] = _backup_project(name)
        report["backups"].append({"name": name, "path": entry["backup"]})

    meta = dict(local_meta) if local_exists else {}
    if not local_exists:
        created = core.create_project(name, item.get("contract_days"),
                                      item.get("entry_date"), item.get("lead") or "")
        meta = core.load_meta(name)
        entry["created"] = True
    _apply_params(meta, item, main, entry["created"])
    if sections:
        stages = sections.get("stages") or {}
        summary = meta.setdefault("stage_summary", {})
        for stage, info in stages.items():
            current = summary.get(stage) or {}
            if not current.get("extra_days") and not current.get("deviation"):
                summary[stage] = {"extra_days": info.get("extra_days", ""),
                                  "deviation": info.get("deviation", "")}
    if merged:
        # 只改 records 不改 record_meta 会「台账改了、元数据没改」：下一步必须一起重建
        _rebuild_record_meta(meta, merged)
        core.write_records(name, [merged[d] for d in sorted(merged)], meta)
        # v4.7：台账写盘改为延迟落盘，同步（手机推送/拉取）这一侧必须当场落盘再回执
        core.flush_pending_writes(name)
    else:
        core.save_meta(meta)
    entry["record_total"] = len(merged)


def _rebuild_record_meta(meta: dict, merged: dict) -> None:
    """按合并后的最终记录重建 meta["record_meta"]。

    台账里「阶段、明日计划、是否完成、休息、明日排班」这几列不是从 records 直接写的：
    ledger.read_workbook 读回时优先取 meta["record_meta"][日期]（ledger.py 读取段），
    core.write_records 写盘时也把这份 meta 一起落盘。合并只换 records 的话，
    主端换成了手机、可这几列仍是 PC 的旧值，下次读回又把旧值顶上来（看似合并成功、
    实际数据没跟上）。
    """
    record_meta = meta.setdefault("record_meta", {})
    for date, rec in merged.items():
        record_meta[date.isoformat()] = {
            "stage": str(rec.get("stage") or ""),
            "tomorrow": str(rec.get("tomorrow") or ""),
            "done": str(rec.get("done") or "已完成"),
            "rest": bool(rec.get("rest")),
            "tomorrow_shift": bool(rec.get("tomorrow_shift")),
            "tomorrow_day": list(rec.get("tomorrow_day") or []),
            "tomorrow_night": list(rec.get("tomorrow_night") or []),
        }


def _differs(a: dict, b: dict) -> bool:
    keys = ("daily", "tomorrow", "issue", "stage", "done", "rest",
            "shift", "day_names", "night_names")
    for key in keys:
        left, right = a.get(key), b.get(key)
        if isinstance(left, list) or isinstance(right, list):
            if list(left or []) != list(right or []):
                return True
        elif (left or "") != (right or ""):
            return True
    return False
