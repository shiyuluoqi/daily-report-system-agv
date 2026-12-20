# -*- coding: utf-8 -*-
"""日报系统核心数据层。

职责：
- 项目元数据（项目名称、合同人天、入场时间、负责人、人员池）的读写；
- 每个项目对应一个 Excel 台账（<项目名称>日报.xlsx），以 assets 中的模板为基准；
- 日报记录的追加 / 修改 / 查询；
- 其他项目日报导入、导入模板导出。

本模块不依赖 tkinter，便于脚本化测试。
"""
from __future__ import annotations

import datetime as dt
import copy
import hashlib
import json
import math
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import warnings
import zipfile
import atexit
from collections import OrderedDict
from pathlib import Path

import ledger
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

try:                       # Phase B1 影子索引库；文件缺失时退化为「无影子库」
    import shadow_db
except Exception:          # noqa: BLE001 - 绝不能因为可选模块影响台账正本
    shadow_db = None

warnings.filterwarnings("ignore", message="Data Validation extension is not supported")

APP_DIR = Path(__file__).resolve().parent
# 打包成 exe 后：数据放在 exe 同级目录，资源从 PyInstaller 解包目录读取
BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else APP_DIR
_RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR))
_DEFAULT_PROJECTS = BASE_DIR / "data" / "projects"
PROJECTS_DIR = Path(os.environ.get("DAILY_REPORT_PROJECTS", str(_DEFAULT_PROJECTS)))
DATA_DIR = PROJECTS_DIR.parent
ASSETS_DIR = _RESOURCE_DIR / "assets"
TEMPLATE_NAME = "项目日报导入模板.xlsx"

SHEET_MAIN = "日报"
SHEET_LISTS = "下拉数据"

# 模板中的 8 列，顺序与表头必须保持一致
HEADERS = [
    "今日日期",
    "项目阶段",
    "每日工作汇报",
    "明日工作内容",
    "问题点/风险",
    "是否有白夜班",
    "白班出勤人员",
    "夜班出勤人员",
]

STAGES = ["基础实施", "基础功能调试", "系统业务联调", "试运行"]

# 完成状态：写入台账「是否完成」列，也出现在导出 xlsx 的「完成情况」列。
# 电脑端是唯一口径源，手机端直接 import 这个常量。
DONE_OPTIONS = ("已完成", "进行中", "未完成")

# 导出时附在 8 列之后的附加列：让 rest / done 在同步往返时不丢。
# 旧版本按 8 列读取，多出来的列会被忽略，因此向后兼容。
EXTRA_HEADERS = ("是否休息", "完成情况")


def report_copy_text(project: str, stage: str, date, daily: str = "", tomorrow: str = "",
                     issue: str = "", attendance=None, tomorrow_attendance=None) -> str:
    """生成「复制日报」用的纯文本（电脑版与手机版共用这一份格式）。

    attendance / tomorrow_attendance 传 (shift, day_names, night_names)。
    """

    def block(label: str, att) -> str:
        shift, day_names, night_names = (att or (False, [], []))
        day_names = [n for n in (day_names or []) if n]
        night_names = [n for n in (night_names or []) if n]
        if shift:
            lines = [f"{label}:"]
            if day_names:
                lines.append("白班: " + ",".join(day_names))
            if night_names:
                lines.append("夜班: " + ",".join(night_names))
            if not day_names and not night_names:
                lines.append("无")
            return "\n".join(lines)
        return f"{label}: " + (",".join(day_names) if day_names else "无")

    day_text = date.strftime("%Y-%m-%d") if hasattr(date, "strftime") else str(date or "")
    blocks = [
        project,
        f"项目阶段: {stage}",
        f"{day_text}日报",
        "",
        "每日工作汇报",
        (daily or "").strip(),
        "",
        "明日工作内容",
        (tomorrow or "").strip(),
        "",
        "工作量偏差量/问题点",
        (issue or "").strip(),
        "",
        block("今日出勤人员", attendance),
        block("明日出勤人员", tomorrow_attendance),
    ]
    return "\n".join(blocks)

NAME_BAD_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')
NAME_SPLIT = re.compile(r"[、,，;；/|\s]+")
# 出勤人员列常见占位符：休息日/未排班时会被写成这些词。它们不是真人，
# 解析与并入人员池时都要滤掉，否则人员池会攒出一个「无」。
NAME_PLACEHOLDERS = frozenset({"无", "空", "-", "—", "−", "－", "–", "暂无", "none", "null", "nan"})


def is_placeholder_name(token) -> bool:
    """判断某个「姓名」是否只是占位符（无 / 空 / 横杠等），而不是真实人员。"""
    text = str(token if token is not None else "").strip().lower()
    return (not text) or text in NAME_PLACEHOLDERS


MEMBER_STATUSES = ("在职", "不在")
# 早期版本把「不在本项目」写成「离职」；老 meta 和旧同步包读到时统一归一为「不在」。
MEMBER_STATUS_ALIASES = {"离职": "不在"}


def normalize_member_status(value, default: str = "在职") -> str:
    """人员状态归一：未知/非法值回落 default（默认「在职」），「离职」当「不在」。"""
    text = str(value or "").strip()
    text = MEMBER_STATUS_ALIASES.get(text, text)
    return text if text in MEMBER_STATUSES else default


def add_members_to_meta(meta: dict, names) -> bool:
    """把一批名字并入 meta["members"] 的唯一入口，自动过滤占位符；返回是否有变化。

    保存日报、导入 xlsx、导入同步包、手动加人员都必须走这里，避免各处各写一套
    逻辑，漏掉某一处就把「无」「空」「-」攒进人员池。

    并入前先清洗存量池：老数据里已经攒下的占位符一并删掉，member_status 里对应的
    幽灵键也删，避免成员池干净了人员状态页还挂着「无」。无变化时返回 False（幂等）。
    """
    changed = False
    pool = meta.get("members")
    if not isinstance(pool, list):      # 兜底：历史数据里可能是 None 或其它类型
        pool = []
        meta["members"] = pool
        changed = True
    kept = [n for n in pool if not is_placeholder_name(n)]
    if len(kept) != len(pool):
        pool[:] = kept          # 就地改，调用方手里的同一个 list 也会跟着干净
        changed = True
    status = meta.get("member_status")
    if isinstance(status, dict):
        for gone in [k for k in list(status) if is_placeholder_name(k)]:
            status.pop(gone, None)
            changed = True
        for person, value in list(status.items()):
            if value in MEMBER_STATUS_ALIASES:
                status[person] = MEMBER_STATUS_ALIASES[value]
                changed = True
    for raw in names or []:
        name = str(raw if raw is not None else "").strip()
        if not name or is_placeholder_name(name) or name in pool:
            continue
        pool.append(name)
        changed = True
    return changed


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def ensure_dirs() -> None:
    PROJECTS_DIR.mkdir(parents=True, exist_ok=True)


def safe_name(name: str) -> str:
    """把项目名称转成可用于文件夹/文件名的形式。"""
    cleaned = NAME_BAD_CHARS.sub("_", (name or "").strip())
    cleaned = cleaned.strip(" .")
    return cleaned or "未命名项目"


def template_path() -> Path | None:
    p = ASSETS_DIR / TEMPLATE_NAME
    if p.exists():
        return p
    fallback = Path.home() / "Desktop" / TEMPLATE_NAME
    if fallback.exists():
        return fallback
    return None


def parse_date(value) -> dt.date | None:
    """兼容 date/datetime/常见中英文日期字符串。"""
    if value is None or value == "":
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value).strip()
    text = text.replace("年", "-").replace("月", "-").replace("日", "")
    text = text.replace("/", "-").replace(".", "-").replace(" ", "")
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def split_names(value) -> list[str]:
    if value is None:
        return []
    text = str(value).strip()
    if not text:
        return []
    return [x for x in NAME_SPLIT.split(text) if x and not is_placeholder_name(x)]


def join_names(names: list[str]) -> str:
    return "、".join(names)


# --------------------------------------------------------------------------
# 项目元数据
# --------------------------------------------------------------------------
def project_dir(name: str) -> Path:
    return PROJECTS_DIR / safe_name(name)


def excel_path(name: str) -> Path:
    """台账文件路径；顺带把该项目的待落盘改动写下去。

    v4.7 起台账写盘是延迟的。凡是「把台账文件交给外部」的地方（打开 Excel、
    导出、备份、测试、手机端读取）都从这里取路径，先落盘再返回，
    保证外面看到的一定是最新内容。
    """
    path = project_dir(name) / f"{safe_name(name)}日报.xlsx"
    if not _writer_busy() and not getattr(_WRITE_STATE, "suppress_flush", False):
        flush_pending_writes(name)
        if _has_pending(name):
            # 后台线程正握着这一份写（flush 会跳过写中的项目）：等它落地再交出去，
            # 否则外部程序会读到上一版台账（v4.7.1 修：导出/Excel/手机读到旧内容）
            _wait_pending_gone(name)
    return path


def meta_path(name: str) -> Path:
    return project_dir(name) / "meta.json"


def business_path(name: str) -> Path:
    return project_dir(name) / f"{safe_name(name)}业务完成情况.xlsx"


# meta.json 的文本缓存：(指纹, 原文) —— 命中就不必每次保存都开文件读盘
_META_TEXT_CACHE: dict = {}


def load_meta(name: str) -> dict:
    """读项目元数据（带按指纹校验的文本缓存，省掉每次保存都开文件）。"""
    p = meta_path(name)
    fingerprint = _file_fingerprint(p)
    if fingerprint is None:
        raise FileNotFoundError(f"项目不存在：{name}")
    key = str(p)
    hit = _META_TEXT_CACHE.get(key)
    if hit is not None and hit[0] == fingerprint:
        return json.loads(hit[1])
    text = p.read_text(encoding="utf-8")
    meta = json.loads(text)
    _META_TEXT_CACHE[key] = (fingerprint, text)
    return meta


def save_meta(meta: dict) -> None:
    d = project_dir(meta["name"])
    if not d.exists():
        ensure_dirs()
        d.mkdir(parents=True, exist_ok=True)
    p = meta_path(meta["name"])
    text = json.dumps(meta, ensure_ascii=False, indent=2)
    p.write_text(text, encoding="utf-8")
    fingerprint = _file_fingerprint(p)
    if fingerprint is not None:
        _META_TEXT_CACHE[str(p)] = (fingerprint, text)
    # meta 里的阶段/明日计划会并进日报记录，改过 meta 就让解析缓存失效
    invalidate_records_cache(meta.get("name"))


def _list_projects_blocking() -> list[dict]:
    ensure_dirs()
    items: list[dict] = []
    for d in PROJECTS_DIR.iterdir():
        if not d.is_dir():
            continue
        mp = d / "meta.json"
        if not mp.exists():
            continue
        try:
            with mp.open("r", encoding="utf-8") as f:
                meta = json.load(f)
        except (OSError, json.JSONDecodeError):
            continue
        meta.setdefault("name", d.name)
        meta.setdefault("members", [])
        meta["_dir"] = str(d)
        items.append(meta)
    items.sort(key=lambda m: m.get("created_at", ""), reverse=True)
    return items


# --------------------------------------------------------------------------
# 磁盘读取边界：慢盘 / 网络盘上的读取一律带超时，超时降级而不是卡住界面
# --------------------------------------------------------------------------
PROJECT_LIST_TIMEOUT = 3.0    # 项目列表最多阻塞多久（秒）
STATS_TIMEOUT = 2.5           # 单个项目统计最多阻塞多久（秒）
STATS_RETRY_COOLDOWN = 10.0   # 超时/失败后多久再试（秒）
STATS_CACHE_TTL = 8.0         # 内存统计结果有效期（秒），期间完全不碰磁盘
STATS_MAX_INFLIGHT = 4        # 同时挂起的统计读取线程上限


class _Task:
    """把一次阻塞调用放到后台线程，调用方按超时等待。"""

    def __init__(self) -> None:
        self.done = threading.Event()
        self.result = None
        self.error: BaseException | None = None

    def run(self, fn, *args) -> None:
        try:
            self.result = fn(*args)
        except BaseException as exc:  # noqa: BLE001 - 原样转交给等待方
            self.error = exc
        finally:
            self.done.set()


class StorageUnavailable(OSError):
    """数据源读不到（网络盘断开、共享无凭据等），区别于「文件确实不存在」。"""


def _bounded_call(fn, *args, timeout: float):
    """在守护线程里执行 fn；超时抛 TimeoutError（线程继续跑完，不再阻塞界面）。"""
    task = _Task()
    threading.Thread(target=task.run, args=(fn, *args),
                     name="dsh-bounded", daemon=True).start()
    if not task.done.wait(timeout):
        raise TimeoutError(f"{getattr(fn, '__name__', 'call')} 超过 {timeout:.1f}s")
    if task.error is not None:
        raise task.error
    return task.result


_NETWORK_WINERRORS = {
    53: "网络路径不存在",
    59: "网络连接意外中断",
    64: "指定的网络名不再可用",
    67: "找不到网络名",
    1231: "网络不可用",
    1232: "网络位置不可达",
    1326: "登录失败（无凭据访问共享）",
}


def _describe_os_error(exc: OSError) -> str:
    """把 OSError/WinError 翻成一句能显示给用户的话。"""
    code = getattr(exc, "winerror", None) or exc.errno
    text = _NETWORK_WINERRORS.get(code)
    if text:
        return f"{text}（{code}）"
    return f"{type(exc).__name__}: {exc.strerror or exc}"


def _is_network_error(exc: OSError) -> bool:
    code = getattr(exc, "winerror", None)
    if code is None:
        code = exc.errno
    return code in _NETWORK_WINERRORS


def _raise_if_unreachable(exc: OSError) -> None:
    """网络类错误统一升级成 StorageUnavailable，避免被当成「文件不存在」。"""
    if _is_network_error(exc):
        raise StorageUnavailable(_describe_os_error(exc)) from exc


# 项目列表缓存（超时兜底用）
_projects_cache: tuple[float, list[dict]] | None = None
_projects_retry_at = 0.0
_storage_problem = ""

# 项目统计缓存（降级兜底用）
_stats_cache: "dict[str, tuple[float, dict]]" = {}
_stats_last_good: "dict[str, dict]" = {}
_stats_tasks: "dict[str, _Task]" = {}
_stats_retry_at: "dict[str, float]" = {}
_stats_problem: "dict[str, str]" = {}
_stats_lock = threading.Lock()


def _set_storage_problem(text: str) -> None:
    global _storage_problem
    _storage_problem = text


def storage_warning() -> str:
    """最近一次数据目录读取失败的提示；空串表示正常。"""
    return _storage_problem


def invalidate_projects_cache() -> None:
    """项目增删改后调用：下一次一定重新枚举，但仍保留上次结果做超时兜底。"""
    global _projects_cache, _projects_retry_at
    if _projects_cache is not None:
        _projects_cache = (0.0, _projects_cache[1])
    _projects_retry_at = 0.0


def remember_project_stats(name: str, stats: dict) -> None:
    """写入台账后把已知统计塞进内存缓存，省掉一次磁盘读取。"""
    _stats_cache[name] = (time.monotonic() + STATS_CACHE_TTL, dict(stats))
    _stats_last_good[name] = dict(stats)
    _stats_retry_at.pop(name, None)
    _stats_problem.pop(name, None)


def reset_stats_cache() -> None:
    """测试与排障用：清空统计/列表的内存状态。"""
    _stats_cache.clear()
    _stats_last_good.clear()
    _stats_tasks.clear()
    _stats_retry_at.clear()
    _stats_problem.clear()
    invalidate_projects_cache()
    _set_storage_problem("")


def list_projects(timeout: float | None = None) -> list[dict]:
    """项目列表；数据目录在慢盘/网络盘上超时则回退到上一次结果，不卡界面。"""
    global _projects_cache, _projects_retry_at
    now = time.monotonic()
    if _projects_cache is not None and _projects_cache[0] > now:
        return copy.deepcopy(_projects_cache[1])
    if _projects_retry_at > now:
        return copy.deepcopy(_projects_cache[1]) if _projects_cache else []
    limit = PROJECT_LIST_TIMEOUT if timeout is None else float(timeout)
    try:
        items = _bounded_call(_list_projects_blocking, timeout=limit)
    except TimeoutError:
        _projects_retry_at = time.monotonic() + STATS_RETRY_COOLDOWN
        _set_storage_problem(f"数据目录响应超时（>{limit:.1f}s），列表为上一次结果")
        return copy.deepcopy(_projects_cache[1]) if _projects_cache else []
    except OSError as exc:
        _projects_retry_at = time.monotonic() + STATS_RETRY_COOLDOWN
        _set_storage_problem(f"数据目录不可访问：{_describe_os_error(exc)}")
        return copy.deepcopy(_projects_cache[1]) if _projects_cache else []
    _projects_cache = (time.monotonic() + STATS_CACHE_TTL, items)
    _projects_retry_at = 0.0
    _set_storage_problem("")
    return copy.deepcopy(items)


def create_project(name: str, contract_days, entry_date, lead: str) -> dict:
    """新建项目：生成元数据 + 仅含表头的 Excel 台账。"""
    name = (name or "").strip()
    if not name:
        raise ValueError("项目名称不能为空")
    if project_dir(name).exists():
        raise ValueError(f"项目已存在：{name}")

    days = None
    if contract_days not in (None, ""):
        try:
            days = float(contract_days)
        except (TypeError, ValueError):
            raise ValueError("合同人天必须是数字")
        if days <= 0:
            raise ValueError("合同人天必须大于 0")
        if days.is_integer():
            days = int(days)

    entry = parse_date(entry_date)
    if entry_date not in (None, "") and entry is None:
        raise ValueError("入场时间格式不正确，应为 YYYY-MM-DD")

    now = dt.datetime.now()
    meta = {
        "name": name,
        "contract_days": days,
        "entry_date": entry.isoformat() if entry else "",
        "lead": (lead or "").strip(),
        "members": [],
        "member_status": {},
        "stage": STAGES[0],
        "record_meta": {},
        "created_at": now.isoformat(timespec="seconds"),
        "updated_at": now.isoformat(timespec="seconds"),
    }
    project_dir(name).mkdir(parents=True, exist_ok=True)
    write_records(name, [], meta=meta, immediate=True)
    save_meta(meta)
    invalidate_projects_cache()
    return meta


_KEEP = object()


def _parse_dept_days(value):
    """项目部对应使用人天：可空、非负、可为小数（只存项目 meta，不进台账）。"""
    if value in (None, ""):
        return None
    try:
        days = float(value)
    except (TypeError, ValueError):
        raise ValueError("项目部对应使用人天必须是数字")
    if not math.isfinite(days):
        raise ValueError("项目部对应使用人天必须是数字")
    if days < 0:
        raise ValueError("项目部对应使用人天不能为负数")
    if days.is_integer():
        days = int(days)
    return days


def update_project(name: str, new_name: str, contract_days, entry_date,
                   lead: str, dept_days=_KEEP) -> str:
    """修改项目名称/负责人/合同人天/入场时间/项目部对应使用人天；
    改名时同步重命名目录与台账文件。

    dept_days 不传（_KEEP）表示不改动该字段，兼容旧调用方；
    传空串/None 表示清空；只写入 meta，不碰 Excel 台账。
    """
    meta = load_meta(name)
    old_name = meta.get("name") or name
    new_name = (new_name or "").strip()
    if not new_name:
        raise ValueError("项目名称不能为空")

    days = None
    if contract_days not in (None, ""):
        try:
            days = float(contract_days)
        except (TypeError, ValueError):
            raise ValueError("合同人天必须是数字")
        if days <= 0:
            raise ValueError("合同人天必须大于 0")
        if days.is_integer():
            days = int(days)

    dept = _KEEP
    if dept_days is not _KEEP:
        dept = _parse_dept_days(dept_days)

    entry = parse_date(entry_date)
    if entry_date not in (None, "") and entry is None:
        raise ValueError("入场时间格式不正确，应为 YYYY-MM-DD")

    old_safe = safe_name(old_name)
    new_safe = safe_name(new_name)
    old_dir = project_dir(old_name)
    new_dir = project_dir(new_name)
    if new_safe != old_safe and new_dir.exists() \
            and old_safe.casefold() != new_safe.casefold():
        raise ValueError(f"项目已存在：{new_name}")

    # 改名要动目录和文件名：先把待落盘的台账写下去，别让后台线程写到旧路径
    flush_pending_writes(old_name)
    if new_safe != old_safe:
        try:
            old_dir.rename(new_dir)
        except PermissionError:
            raise PermissionError("台账正在被 Excel 打开，无法改名，请先关闭后重试。")
        except OSError as exc:
            raise OSError(f"无法重命名项目目录：{exc}")
        try:
            old_excel = new_dir / f"{old_safe}日报.xlsx"
            new_excel = new_dir / f"{new_safe}日报.xlsx"
            if old_excel.exists() and not new_excel.exists():
                old_excel.rename(new_excel)
            old_biz = new_dir / f"{old_safe}业务完成情况.xlsx"
            new_biz = new_dir / f"{new_safe}业务完成情况.xlsx"
            if old_biz.exists() and not new_biz.exists():
                old_biz.rename(new_biz)
        except OSError as exc:
            raise OSError(f"台账文件改名失败：{exc}")
        # 影子索引库跟着项目名改名（连同 WAL 边车文件），否则新项目名下找不到 db、L2 断链
        try:
            for suffix in ("", "-wal", "-shm"):
                old_db = new_dir / f"{old_safe}.db{suffix}"
                new_db = new_dir / f"{new_safe}.db{suffix}"
                if old_db.exists() and not new_db.exists():
                    old_db.rename(new_db)
        except OSError as exc:
            raise OSError(f"索引库文件改名失败：{exc}")

    meta["name"] = new_name
    meta["contract_days"] = days
    if dept is not _KEEP:
        meta["dept_days"] = dept
    meta["entry_date"] = entry.isoformat() if entry else ""
    meta["lead"] = (lead or "").strip()
    meta["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    save_meta(meta)
    invalidate_records_cache(old_name)
    invalidate_records_cache(new_name)
    _stats_cache.pop(old_name, None)
    _stats_cache.pop(new_name, None)
    invalidate_projects_cache()
    return new_name


def touch_meta(meta: dict) -> None:
    meta["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    save_meta(meta)


def delete_project(name: str) -> None:
    """删除整个项目目录（台账、业务表、meta）。"""
    d = project_dir(name).resolve()
    root = PROJECTS_DIR.resolve()
    if root != d and root not in d.parents:
        raise ValueError("拒绝删除：路径不在项目目录内")
    if not d.exists():
        raise FileNotFoundError(f"项目不存在：{name}")
    _drop_pending(name)
    shutil.rmtree(d)
    invalidate_records_cache(name)
    _stats_cache.pop(name, None)
    invalidate_projects_cache()


def remove_member(name: str, member: str) -> list[str]:
    """删除人员，并从所有日报及明日出勤中移除，重算人天。"""
    member = (member or "").strip()
    if not member:
        raise ValueError("姓名不能为空")
    meta = load_meta(name)
    members = list(meta.get("members") or [])
    if member not in members:
        raise ValueError(f"人员不在项目中：{member}")
    members = [m for m in members if m != member]
    meta["members"] = members
    (meta.get("member_status") or {}).pop(member, None)

    records = _records_for_update(name)
    for rec in records:
        rec["day_names"] = [m for m in (rec.get("day_names") or []) if m != member]
        rec["night_names"] = [m for m in (rec.get("night_names") or []) if m != member]
        # v4.7：明日出勤也存在记录里一份（延迟落盘时读的是内存记录，不再从 meta 回填）
        rec["tomorrow_day"] = [m for m in (rec.get("tomorrow_day") or []) if m != member]
        rec["tomorrow_night"] = [m for m in (rec.get("tomorrow_night") or []) if m != member]
        if rec.get("shift") and not rec["night_names"]:
            rec["shift"] = False
        if rec.get("tomorrow_shift") and not rec["tomorrow_night"]:
            rec["tomorrow_shift"] = False

    for info in (meta.get("record_meta") or {}).values():
        if not isinstance(info, dict):
            continue
        for key in ("tomorrow_day", "tomorrow_night"):
            if key in info:
                info[key] = [m for m in (info.get(key) or []) if m != member]
        if info.get("tomorrow_shift") and not info.get("tomorrow_night"):
            info["tomorrow_shift"] = False

    meta["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    save_meta(meta)
    write_records(name, records, meta)
    return members


def list_members(name: str) -> list[dict]:
    """项目人员及状态；无状态的老项目默认在职。"""
    meta = load_meta(name)
    statuses = meta.get("member_status") or {}
    result = []
    for member in meta.get("members") or []:
        status = normalize_member_status(statuses.get(member, "在职"))
        result.append({"name": member, "status": status})
    return result


def active_members(name: str) -> list[str]:
    return [m["name"] for m in list_members(name) if m["status"] == "在职"]


def set_member_status(name: str, member: str, status: str) -> None:
    status = normalize_member_status(status, default="")
    if status not in MEMBER_STATUSES:
        raise ValueError("状态只能是 在职 或 不在")
    meta = load_meta(name)
    members = meta.get("members") or []
    if member not in members:
        raise ValueError(f"人员不在项目中：{member}")
    statuses = meta.setdefault("member_status", {})
    statuses[member] = status
    meta["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    save_meta(meta)


def add_member(name: str, member: str) -> list[str]:
    member = (member or "").strip()
    if not member:
        raise ValueError("姓名不能为空")
    if len(member) > 20:
        raise ValueError("姓名过长")
    if is_placeholder_name(member):
        raise ValueError("「无」「空」「-」这类占位符不能当人员姓名")
    meta = load_meta(name)
    if add_members_to_meta(meta, [member]):
        meta.setdefault("member_status", {})[member] = "在职"
        save_meta(meta)
    return list(meta.get("members") or [])


# --------------------------------------------------------------------------
# Excel 台账
# --------------------------------------------------------------------------
_THIN = Side(style="thin", color="9AA4B2")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEAD_FILL = PatternFill("solid", fgColor="E8F0FE")
_HEAD_FONT = Font(name="宋体", size=14, bold=True)
_BODY_FONT = Font(name="等线", size=11)
_COL_WIDTHS = {"A": 14, "B": 18, "C": 46, "D": 46, "E": 34, "F": 12, "G": 20, "H": 20}
_LINE_HEIGHT = 20


def _cjk_len(text: str) -> float:
    n = 0.0
    for ch in text:
        n += 2.0 if ord(ch) > 127 else 1.0
    return n


def _estimate_lines(text: str, width_chars: float) -> int:
    if not text:
        return 1
    usable = max(width_chars * 0.60 - 1, 4)
    lines = 0
    for para in str(text).split("\n"):
        lines += max(1, math.ceil(_cjk_len(para) / usable))
    return lines


def _row_height(record: dict) -> float:
    pairs = [
        (record.get("daily", ""), _COL_WIDTHS["C"]),
        (record.get("tomorrow", ""), _COL_WIDTHS["D"]),
        (record.get("issue", ""), _COL_WIDTHS["E"]),
    ]
    lines = max(_estimate_lines(t, w) for t, w in pairs)
    return min(409, max(32, lines * _LINE_HEIGHT + 10))


def _get_or_create_sheet(wb, title: str):
    if title in wb.sheetnames:
        return wb[title]
    return wb.create_sheet(title)


def _write_lists(ws, members: list[str]) -> None:
    ws["A1"] = "项目阶段"
    ws["B1"] = "出勤人员"
    for cell in ("A1", "B1"):
        ws[cell].font = _HEAD_FONT
        ws[cell].fill = _HEAD_FILL
        ws[cell].alignment = Alignment(horizontal="center", vertical="center")
        ws[cell].border = _BORDER
    for i, stage in enumerate(STAGES, start=2):
        ws.cell(row=i, column=1, value=stage)
    names = list(dict.fromkeys([m for m in members if m]))
    for i, person in enumerate(names, start=2):
        ws.cell(row=i, column=2, value=person)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    ws.row_dimensions[1].height = 22


def write_records(name: str, records: list[dict], meta: dict | None = None,
                  immediate: bool = False) -> Path:
    """按「现场管理表」版式重写台账（v4.7：写盘延迟 + 防抖合并，见本节说明）。

    immediate=True 时当场落盘（新建项目这种「文件必须立刻存在」的场景用）。
    """
    # 以调用方传入的 name 为准，避免复制目录后 meta["name"] 仍旧导致写入别的项目
    meta = dict(meta) if meta else load_meta(name)
    meta["name"] = name
    meta.setdefault("record_meta", {})
    sorted_records = sorted(records, key=lambda r: r["date"])
    out = _raw_excel_path(name)
    # 台账被 Excel 打开时立刻报错；连续改动的同一次落盘只检查一次，省掉重复开文件
    if not DEFERRED_WRITE or not _has_pending(name):
        _guard_ledger_writable(out)
    try:
        mtime = out.stat().st_mtime_ns
    except OSError:
        mtime = None
    meta["stats"] = {
        "record_count": len(sorted_records),
        "used_person_days": used_person_days(sorted_records),
        "last_date": sorted_records[-1]["date"].isoformat() if sorted_records else "",
        "excel_mtime": mtime,
    }
    if DEFERRED_WRITE and not immediate:
        save_meta(meta)
        remember_project_stats(name, meta["stats"])
        invalidate_projects_cache()
        _enqueue_ledger_write(out, name, sorted_records, meta)
        # 把待落盘内容挂进解析缓存：连续改动时下一次读的是内存，不必重新解析台账
        _store_records_cache(name, sorted_records, out)
        return out
    _write_ledger_files(out, name, sorted_records, meta)
    invalidate_records_cache(name)
    try:
        meta["stats"]["excel_mtime"] = out.stat().st_mtime_ns
    except OSError:
        pass
    save_meta(meta)
    remember_project_stats(name, meta["stats"])
    invalidate_projects_cache()
    return out


def write_business(name: str, meta: dict | None = None) -> Path:
    """生成/覆盖独立的业务完成情况空表。"""
    meta = meta or load_meta(name)
    return ledger.write_business_workbook(
        business_path(name), meta.get("name", name), meta.get("lead", "")
    )


def ensure_business(name: str) -> Path:
    """业务完成情况表不存在时补建，已存在则原样保留（避免覆盖人工填写）。"""
    path = business_path(name)
    if not path.exists():
        write_business(name)
    return path


BUSINESS_FIELDS = ("business", "progress", "remaining", "issue", "plan_finish", "actual_finish")
MAX_BUSINESS_ROWS = 50
MAX_EXTRA_DAYS_ROWS = 50


def business_rows(name: str) -> list[dict]:
    """台账内「业务完成情况」工作表的数据，至少保留一行。"""
    meta = load_meta(name)
    rows = meta.get("business_rows") or []
    result = []
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) and isinstance(rows[i], dict) else {}
        data = {key: str(row.get(key, "") or "") for key in BUSINESS_FIELDS}
        # 兼容旧版单列“完成时间”：并入实际完成时间
        if not data["actual_finish"] and row.get("finish"):
            data["actual_finish"] = str(row.get("finish") or "")
        result.append(data)
    return result


def save_business_rows(name: str, rows: list[dict]) -> Path:
    """保存业务完成情况（最多 50 行），并重写台账。"""
    if len(rows) > MAX_BUSINESS_ROWS:
        raise ValueError(f"业务完成情况最多 {MAX_BUSINESS_ROWS} 行，请先删除多余行")
    meta = load_meta(name)
    clean = []
    for row in list(rows):
        clean.append({key: str((row or {}).get(key, "") or "") for key in BUSINESS_FIELDS})
    if not clean:
        clean.append({key: "" for key in BUSINESS_FIELDS})
    meta["business_rows"] = clean
    save_meta(meta)
    return write_records(name, read_records(name), meta)


EXTRA_DAYS_FIELDS = ("stage", "business", "days")


def extra_days_rows(name: str) -> list[dict]:
    """台账内「计划外人天」工作表的行数据，至少保留一行。"""
    meta = load_meta(name)
    rows = meta.get("extra_days_rows") or []
    result = []
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) and isinstance(rows[i], dict) else {}
        item = {}
        for key in EXTRA_DAYS_FIELDS:
            value = row.get(key, "")
            item[key] = "" if value in (None, "") else str(value)
        result.append(item)
    return result


def save_extra_days_rows(name: str, rows: list[dict]) -> Path:
    """保存计划外人天明细（最多 50 行），并重写台账。"""
    if len(rows) > MAX_EXTRA_DAYS_ROWS:
        raise ValueError(f"计划外人天最多 {MAX_EXTRA_DAYS_ROWS} 行，请先删除多余行")
    meta = load_meta(name)
    clean = []
    for row in list(rows):
        row = row or {}
        stage = str(row.get("stage", "") or "").strip()
        business = str(row.get("business", "") or "").strip()
        days = row.get("days", "")
        if isinstance(days, str):
            days = days.strip()
        if days in ("", None):
            days = ""
        else:
            try:
                days = float(days)
            except (TypeError, ValueError):
                raise ValueError("计划外人天必须是数字")
            if days < 0:
                raise ValueError("计划外人天不能为负数")
            if days.is_integer():
                days = int(days)
        clean.append({"stage": stage, "business": business, "days": days})
    if not clean:
        clean.append({"stage": "", "business": "", "days": ""})
    meta["extra_days_rows"] = clean
    save_meta(meta)
    return write_records(name, read_records(name), meta)


def stage_overview(name: str):
    """阶段汇总数据：阶段、日期区间、汇报日数、人天、计划外人天、偏差原因。"""
    records = read_records(name)
    meta = load_meta(name)
    groups = ledger.stage_groups(records)
    saved = meta.get("stage_summary") or {}
    extra_by_stage = {}
    for row in extra_days_rows(name):
        stage = str(row.get("stage", "") or "").strip()
        if not stage:
            continue
        try:
            days = float(row.get("days") or 0)
        except (TypeError, ValueError):
            continue
        if not days:
            continue
        extra_by_stage.setdefault(stage, []).append(
            {"business": str(row.get("business", "") or ""), "days": days})
    for item in groups:
        info = saved.get(item["stage"], {}) or {}
        auto_items = extra_by_stage.get(item["stage"]) or []
        if auto_items:
            total = sum(x["days"] for x in auto_items)
            item["extra_days"] = int(total) if float(total).is_integer() else round(total, 2)
            item["extra_items"] = auto_items
        else:
            item["extra_days"] = info.get("extra_days", "")
            item["extra_items"] = []
        item["deviation"] = info.get("deviation", "")
    total_deviation = (saved.get("__total__", {}) or {}).get("deviation", "")
    return groups, total_deviation


def save_stage_summary(name: str, values: dict, total_deviation: str = "") -> Path:
    """保存阶段级的计划外人天与偏差原因，并重写台账。"""
    meta = load_meta(name)
    summary = {}
    for stage, item in values.items():
        extra = item.get("extra_days", "")
        if extra not in ("", None):
            try:
                extra = float(extra)
            except (TypeError, ValueError):
                raise ValueError(f"「{stage}」的计划外人天必须是数字")
            if extra < 0:
                raise ValueError(f"「{stage}」的计划外人天不能为负数")
            if extra.is_integer():
                extra = int(extra)
        summary[stage] = {
            "extra_days": extra,
            "deviation": str(item.get("deviation", "") or ""),
        }
    summary["__total__"] = {"deviation": str(total_deviation or "")}
    meta["stage_summary"] = summary
    save_meta(meta)
    return write_records(name, read_records(name), meta)


# 台账解析缓存。
# 键 = (项目名, 台账绝对路径, 台账指纹, meta 指纹)：
#   - 项目名 + 绝对路径 → 跨项目（含同名不同目录）不串；
#   - 台账指纹（mtime_ns + size + ino）→ 外部改过 Excel 自动失效；
#   - meta 指纹 → 阶段/明日计划由 meta 补齐，meta 单独改过也要失效；
#   - 条目上限 + LRU 淘汰 → 长时间开着不会无限涨内存；
#   - 写入台账后由 invalidate_records_cache() 立刻清掉，
#     不依赖 mtime 精度（exFAT / 网络盘 mtime 粒度可达 2 秒）。
_RECORD_CACHE_MAX = 8
_RECORD_CACHE: "OrderedDict[tuple, tuple[tuple, list[dict]]]" = OrderedDict()


def _file_fingerprint(path: Path):
    """文件指纹；文件不存在返回 None（不缓存），网络不可达则抛 StorageUnavailable。"""
    try:
        st = path.stat()
    except OSError as exc:
        _raise_if_unreachable(exc)
        return None
    return (st.st_mtime_ns, st.st_size, st.st_ino)


def records_cache_key(name: str, path: Path | None = None) -> tuple:
    """键 = (项目名, 台账绝对路径, 台账指纹)；meta 变更由 save_meta 直接失效。"""
    path = path or _raw_excel_path(name)
    return (safe_name(name), str(path), _file_fingerprint(path))


def _store_records_cache(name: str, records: list[dict],
                         path: Path | None = None) -> None:
    """按当前指纹写入缓存并做 LRU 淘汰。"""
    cache_key = records_cache_key(name, path)
    if cache_key[2] is None:
        return
    # 存一份字段级快照即可：read_records 返回前还会再深拷贝，外面改不到缓存
    _RECORD_CACHE[cache_key] = (cache_key, _snapshot_records(records))
    _RECORD_CACHE.move_to_end(cache_key)
    while len(_RECORD_CACHE) > _RECORD_CACHE_MAX:
        _RECORD_CACHE.popitem(last=False)


def invalidate_records_cache(name: str | None = None) -> None:
    """写台账后调用：清掉该项目（name=None 时清全部）的解析缓存。"""
    if name is None:
        _RECORD_CACHE.clear()
        return
    target = str(_raw_excel_path(name))
    for key in [k for k in _RECORD_CACHE if k[1] == target]:
        _RECORD_CACHE.pop(key, None)


def records_cache_stats() -> dict:
    """自检用：当前缓存条目数与各条目所属项目。"""
    return {"size": len(_RECORD_CACHE), "max": _RECORD_CACHE_MAX,
            "projects": [k[0] for k in _RECORD_CACHE]}


# --------------------------------------------------------------------------
# 台账落盘节流（v4.7）：改内存 + 标脏 + 防抖合并 + 后台单线程落盘
#
# 原来「保存一条」要把整本台账重写一遍（1200 条项目 = 176 张工作表，实测
# 3.5~5.6 秒），全压在界面线程上，点保存就卡住。现在：
#   - 改动先落内存（_PENDING_WRITES），同一项目连续改动合并成一次落盘；
#   - 停手 WRITE_DEBOUNCE 秒后由后台线程真正写 xlsx（临时文件 + 原子替换）；
#   - 读路径优先读内存里的待落盘数据，所以「保存完立刻能看到」不变；
#   - 退出、切项目、导出、导入、同步手机、把台账文件交给外部之前先 flush；
#   - 落盘前比对文件指纹，被别的程序改过就停下报冲突，不静默覆盖；
#   - 排障可设环境变量 DAILY_REPORT_SYNC_WRITES=1 退回逐次同步写。
# --------------------------------------------------------------------------
WRITE_DEBOUNCE = 0.30          # 停手多久后落盘（秒）
WRITE_FAIL_RETRY = 2.0         # 写失败后多久重试（秒）
DEFERRED_WRITE = os.environ.get("DAILY_REPORT_SYNC_WRITES", "").strip().lower() not in (
    "1", "true", "yes", "on")

_PENDING_WRITES: "OrderedDict[str, dict]" = OrderedDict()
_PENDING_LOCK = threading.RLock()
_PENDING_EVENT = threading.Event()
_WRITE_LOCK = threading.RLock()
_WRITE_ACTIVE = threading.Event()
_WRITE_STATE = threading.local()
_WRITER_THREAD = None
_WRITE_ERRORS: dict = {}
_WRITE_CONFLICTS: dict = {}

# 落盘进度（v4.7.1）：界面据此显示「正在保存 项目…(2/3)」并允许中途取消。
# 约定：取消只中止「后面的项目」，已经写好的保留，没写的仍留在内存队列里
# （绝不从队列丢失），所以取消之后退出必须再拦一次，别让取消变成静默丢数据。
_FLUSH_STATUS = {"active": False, "total": 0, "done": 0, "current": "",
                 "cancelled": False, "written": 0, "reason": "", "failed": []}
_FLUSH_STATUS_LOCK = threading.Lock()
_FLUSH_CANCEL = threading.Event()


def flush_progress() -> dict:
    """落盘进度快照；只读内存，界面可以 100 毫秒级轮询。"""
    with _FLUSH_STATUS_LOCK:
        snap = dict(_FLUSH_STATUS)
        snap["failed"] = list(_FLUSH_STATUS["failed"])
    with _PENDING_LOCK:
        snap["pending"] = len(_PENDING_WRITES)
    return snap


def cancel_flush() -> bool:
    """请求取消正在进行的落盘：只中止后面的项目，改动不会丢。"""
    with _FLUSH_STATUS_LOCK:
        if not _FLUSH_STATUS["active"]:
            return False
        _FLUSH_STATUS["cancelled"] = True
    _FLUSH_CANCEL.set()
    return True


def _flush_begin(total: int, reason: str) -> None:
    _FLUSH_CANCEL.clear()
    with _FLUSH_STATUS_LOCK:
        _FLUSH_STATUS.update(active=True, total=total, done=0, current="",
                             cancelled=False, written=0, reason=reason, failed=[])


def _flush_mark(done: int, current: str, written: int) -> None:
    with _FLUSH_STATUS_LOCK:
        _FLUSH_STATUS.update(active=True, done=done, current=current, written=written)


def _flush_note_failure(name: str, error: str) -> None:
    with _FLUSH_STATUS_LOCK:
        _FLUSH_STATUS["failed"].append({"name": name, "error": error})


def _flush_end(cancelled: bool) -> None:
    _FLUSH_CANCEL.clear()
    with _FLUSH_STATUS_LOCK:
        _FLUSH_STATUS.update(active=False, current="", cancelled=cancelled)


def _writer_busy() -> bool:
    """当前线程是否正在执行落盘（防止导出/备份里再触发 flush 造成自等）。"""
    return bool(getattr(_WRITE_STATE, "busy", False))


def _raw_excel_path(name: str) -> Path:
    """内部取台账路径：不触发落盘 flush（写盘、读盘路径里用）。"""
    previous = getattr(_WRITE_STATE, "suppress_flush", False)
    _WRITE_STATE.suppress_flush = True
    try:
        return excel_path(name)
    finally:
        _WRITE_STATE.suppress_flush = previous


def _pending_records(path) -> list[dict] | None:
    with _PENDING_LOCK:
        item = _PENDING_WRITES.get(str(path))
    return item["records"] if item else None


def _drop_pending(name: str) -> None:
    """丢掉该项目的待落盘数据（删除项目、改名等场景）。"""
    key = str(_raw_excel_path(name))
    with _PENDING_LOCK:
        _PENDING_WRITES.pop(key, None)
        _WRITE_ERRORS.pop(key, None)
        _WRITE_CONFLICTS.pop(key, None)


def _guard_ledger_writable(path: Path) -> None:
    """台账被 Excel 打开时立刻报错：延迟落盘会把错误藏进后台线程。"""
    if not path.exists():
        return
    try:
        with path.open("ab"):
            pass
    except PermissionError:
        raise PermissionError(
            f"无法写入 {path.name}，请先关闭正在打开该文件的 Excel 后重试。")
    except OSError:
        return


_SHADOW_STATE: dict[str, dict] = {}


def _shadow_sync(name: str, records: list[dict], meta: dict | None) -> None:
    """Phase B1.1 影子索引库：跟着这一次落盘，同事务镜像一份结构化 db。

    开关 ``sqlite_truth`` 为 off（默认）时**立刻返回**：不建目录、不建文件、不开连接，
    落盘行为与 v4.8 逐字节等价。影子写失败只记账，绝不抛给调用方——xlsx 才是正本。
    读取路径（read_records）不经过这里，仍走 xlsx。
    """
    if shadow_db is None or not shadow_db.enabled():
        return
    try:
        # 显式传 PROJECTS_DIR：影子库必须跟台账同一个项目根，不能各自去猜环境变量
        info = shadow_db.sync_project(name, records, meta or {}, root=PROJECTS_DIR)
        _SHADOW_STATE[name] = {"ok": True, "at": dt.datetime.now().isoformat(timespec="seconds"),
                               "rows": info.get("rows"), "path": info.get("path"), "error": ""}
    except BaseException as exc:      # noqa: BLE001 - 索引库失败不能影响正本落盘
        _SHADOW_STATE[name] = {"ok": False, "at": dt.datetime.now().isoformat(timespec="seconds"),
                               "rows": None, "path": "", "error": f"{type(exc).__name__}: {exc}"}


def shadow_state(name: str | None = None) -> dict:
    """影子库现状（给界面/诊断用）：开关模式 + 最近一次影子写结果。"""
    if shadow_db is None:
        return {"available": False, "mode": "off", "last": {}}
    mode = shadow_db.mode()
    if name is not None:
        return {"available": True, "mode": mode, "last": _SHADOW_STATE.get(name, {})}
    return {"available": True, "mode": mode, "last": dict(_SHADOW_STATE)}


def shadow_summary() -> dict:
    """系统详情页用的影子库汇总：开关 + 最近一次影子写 + 各项目 L2 累计。

    只读、永不抛异常：模块缺失 / 目录缺失 / 单个库读坏都降级成可显示的空结构，
    界面读不到状态时不能崩（主队 2026-12-14 派发 q6）。L2 计数从各项目库
    ``sync_state`` 汇总（``l2_run_count`` / ``l2_pass_count`` / ``l2_normalized_total``
    / ``l2_normalized_kinds``），口径与 ``shadow_db.record_l2`` 一致。
    """
    out = {
        "available": False, "mode": "off", "last": {}, "last_write": {},
        "projects_total": 0, "projects_with_db": 0,
        "l2_run_count": 0, "l2_pass_count": 0,
        "l2_normalized_total": 0, "l2_kinds": {},
        "l2_last_at": "", "l2_last_passed": None,
        "l2_alarm_projects": 0, "error": "",
    }
    try:
        base = shadow_state()
        out["available"] = bool(base.get("available"))
        out["mode"] = str(base.get("mode") or "off")
        out["last"] = dict(base.get("last") or {})
    except Exception as exc:                      # noqa: BLE001
        out["error"] = f"{type(exc).__name__}: {exc}"
        return out

    latest_at = ""
    for name, entry in out["last"].items():
        if not isinstance(entry, dict):
            continue
        at = str(entry.get("at") or "")
        if not latest_at or at > latest_at:
            latest_at = at
            out["last_write"] = {"name": name, **entry}

    if shadow_db is None:
        return out
    try:
        dirs = []
        if PROJECTS_DIR.exists():
            dirs = sorted(p for p in PROJECTS_DIR.iterdir() if p.is_dir())
        out["projects_total"] = len(dirs)
        for pdir in dirs:
            name = pdir.name
            try:
                if not shadow_db.db_path(name, PROJECTS_DIR).exists():
                    continue
                info = shadow_db.stats(name, PROJECTS_DIR)
            except Exception:                     # noqa: BLE001 - 单个坏库不影响汇总
                continue
            out["projects_with_db"] += 1
            state = info.get("sync_state") or {}
            try:
                out["l2_run_count"] += int(state.get("l2_run_count") or 0)
                out["l2_pass_count"] += int(state.get("l2_pass_count") or 0)
                out["l2_normalized_total"] += int(state.get("l2_normalized_total") or 0)
                for kind, count in (state.get("l2_normalized_kinds") or {}).items():
                    out["l2_kinds"][str(kind)] = (
                        int(out["l2_kinds"].get(str(kind)) or 0) + int(count or 0))
                if state.get("l2_alarm"):
                    out["l2_alarm_projects"] += 1
                stamp = str(state.get("l2_last_at") or "")
                if stamp and stamp >= out["l2_last_at"]:
                    out["l2_last_at"] = stamp
                    out["l2_last_passed"] = bool(state.get("l2_last_passed"))
            except (TypeError, ValueError):
                continue
    except Exception as exc:                      # noqa: BLE001
        out["error"] = f"{type(exc).__name__}: {exc}"
    return out


def _write_ledger_files(path: Path, name: str, records: list[dict],
                        meta: dict | None = None) -> None:
    """真正写盘：整表台账 + 项目目录里的「导入模板_备份.xlsx」（+ 可选影子库）。"""
    if meta is None:
        # 延迟落盘时不必在保存那一刻深拷贝 meta：写盘时从磁盘读最新的即可
        meta = load_meta(name)
    ledger.write_workbook(path, records, meta)
    backup = project_dir(name) / "导入模板_备份.xlsx"
    try:
        if records:
            export_records(name, backup, records)
        else:
            tpl = template_path()
            if tpl is not None:
                shutil.copyfile(tpl, backup)
    except Exception:  # noqa: BLE001 - 备份失败不能阻断正常保存
        pass
    # 正本写成功之后才动影子库（顺序固定：xlsx 失败则 db 不更新，避免 db 比台账更新）
    _shadow_sync(name, records, meta)


def _ensure_writer_thread() -> None:
    global _WRITER_THREAD
    if _WRITER_THREAD is not None and _WRITER_THREAD.is_alive():
        return
    with _PENDING_LOCK:
        if _WRITER_THREAD is not None and _WRITER_THREAD.is_alive():
            return
        _WRITER_THREAD = threading.Thread(
            target=_writer_loop, name="ledger-writer", daemon=True)
        _WRITER_THREAD.start()


def _writer_loop() -> None:
    while True:
        try:
            _PENDING_EVENT.wait(1.0)
            _PENDING_EVENT.clear()
            while True:
                now = time.monotonic()
                batch = []
                wait = None
                with _PENDING_LOCK:
                    for key in list(_PENDING_WRITES):
                        item = _PENDING_WRITES[key]
                        if item.get("conflicted") or item.get("writing"):
                            continue
                        if item["due"] <= now:
                            # 不从队列里移出：写盘期间读请求仍要能看到最新内存数据
                            item["writing"] = True
                            batch.append((key, item))
                        else:
                            delay = item["due"] - now
                            wait = delay if wait is None else min(wait, delay)
                if not batch:
                    if wait is None:
                        break
                    _PENDING_EVENT.wait(max(0.01, min(wait, 1.0)))
                    _PENDING_EVENT.clear()
                    continue
                for key, item in batch:
                    _flush_item(key, item)
        except Exception:  # noqa: BLE001 - 落盘线程不能因为一次异常就死掉
            time.sleep(0.2)


def _flush_item(key: str, item: dict) -> bool:
    """把一条待落盘数据写到磁盘；返回是否写成功。"""
    name = item["name"]
    path = item["path"]
    _WRITE_STATE.busy = True
    _WRITE_ACTIVE.set()
    try:
        if not project_dir(name).exists():
            # 项目已被删除（或目录被清掉），待落盘数据没有意义了
            with _PENDING_LOCK:
                _PENDING_WRITES.pop(key, None)
                _WRITE_ERRORS.pop(key, None)
                _WRITE_CONFLICTS.pop(key, None)
            return False
        current = _file_fingerprint(path)
        expected = item.get("base_fp")
        if expected is not None and current is not None and current != expected:
            # 落盘前发现文件被外部改过：不覆盖，保留数据等用户决定
            with _PENDING_LOCK:
                item["conflicted"] = True
                item.pop("writing", None)
                _PENDING_WRITES[key] = item
                _WRITE_ERRORS.pop(key, None)
                _WRITE_CONFLICTS[key] = {
                    "name": name,
                    "path": str(path),
                    "records": len(item["records"]),
                    "detected_at": dt.datetime.now().isoformat(timespec="seconds"),
                }
            return False
        with _WRITE_LOCK:
            # 写盘前再取一次队列里的最新版本：等待期间可能又改过（合并落盘）
            with _PENDING_LOCK:
                latest = _PENDING_WRITES.get(key)
                if latest is None:
                    latest = item
                latest["writing"] = True
                records = latest["records"]
                meta = latest.get("meta")
            _write_ledger_files(path, name, records, meta)
        invalidate_records_cache(name)
        with _PENDING_LOCK:
            latest.pop("writing", None)
            latest["base_fp"] = _file_fingerprint(path)
            latest["conflicted"] = False
            if _PENDING_WRITES.get(key) is latest:
                # 写的就是队列里最新那份 → 清空；期间若又改过则保留等下一轮
                _PENDING_WRITES.pop(key, None)
            _WRITE_ERRORS.pop(key, None)
            _WRITE_CONFLICTS.pop(key, None)
        return True
    except BaseException as exc:  # noqa: BLE001 - 写失败要能自愈，不能打死线程
        with _PENDING_LOCK:
            _WRITE_ERRORS[key] = f"{type(exc).__name__}: {exc}"
            item.pop("writing", None)
            item["due"] = time.monotonic() + WRITE_FAIL_RETRY
            _PENDING_WRITES.setdefault(key, item)
            _PENDING_EVENT.set()
        return False
    finally:
        _WRITE_ACTIVE.clear()
        _WRITE_STATE.busy = False


def _has_pending(name: str) -> bool:
    key = str(_raw_excel_path(name))
    with _PENDING_LOCK:
        return key in _PENDING_WRITES


def _wait_pending_gone(name: str, timeout: float = 60.0) -> bool:
    """等某个项目的待落盘数据真正落地（含后台线程正在写的那份）。

    返回 True = 已干净；False = 超时仍没落地（写失败/冲突未决），调用方自己决定
    要不要继续把旧文件交出去。
    """
    key = str(_raw_excel_path(name))
    deadline = time.monotonic() + timeout
    last_try = 0.0
    while time.monotonic() < deadline:
        with _PENDING_LOCK:
            item = _PENDING_WRITES.get(key)
        if item is None:
            return True
        if item.get("conflicted"):
            return False          # 冲突未决：等用户选，别把旧文件当最新的用
        if not item.get("writing") and time.monotonic() - last_try > 0.25:
            # 没在写却还挂着：说明在等防抖，自己催一把
            last_try = time.monotonic()
            flush_pending_writes(name)
        time.sleep(0.02)
    return False


_RECORD_LIST_FIELDS = ("day_names", "night_names", "tomorrow_day", "tomorrow_night")


def _snapshot_records(records: list[dict]) -> list[dict]:
    """记录值的浅快照（字段里的列表也复制一份）。

    台账记录的字段只有「标量 + 字符串列表」，逐字段复制比重型 deepcopy 快几十倍，
    1200 条从约 12ms 降到 0.3ms，且不会被调用方后续改动污染。
    """
    snapshot = []
    for rec in records:
        item = dict(rec)
        for key in _RECORD_LIST_FIELDS:
            value = item.get(key)
            if isinstance(value, list):
                item[key] = list(value)
        snapshot.append(item)
    return snapshot


def _records_for_update(name: str) -> list[dict]:
    """保存/删除前取一份可安全改写的记录（优先内存里的待落盘数据）。"""
    path = _raw_excel_path(name)
    pending = _pending_records(path)
    if pending is not None:
        return _snapshot_records(pending)
    records = _read_records_impl(name)
    return _snapshot_records(records)


def _enqueue_ledger_write(path: Path, name: str, records: list[dict], meta: dict) -> None:
    key = str(path)
    with _PENDING_LOCK:
        existing = _PENDING_WRITES.get(key)
        base_fp = existing["base_fp"] if existing else _file_fingerprint(path)
        conflicted = bool(existing and existing.get("conflicted"))
        _PENDING_WRITES[key] = {
            "name": name,
            "path": path,
            "records": _snapshot_records(records),
            "meta": None,
            "base_fp": base_fp,
            "conflicted": conflicted,
            "due": time.monotonic() + WRITE_DEBOUNCE,
        }
        _PENDING_WRITES.move_to_end(key)
    _PENDING_EVENT.set()
    _ensure_writer_thread()


def flush_pending_writes(name: str | None = None, force: bool = False,
                         reason: str = "") -> int:
    """立刻把待落盘的台账写到磁盘，返回写了几份。

    退出程序、切换项目、导出/导入、同步手机、以及任何「要把台账文件交给外部」
    之前都必须先调它，保证外面看到的一定是最新内容。

    v4.7.1 起落盘过程会上报进度（flush_progress），并支持 cancel_flush() 中途
    取消：取消只停后面的项目，未写的项目仍留在 _PENDING_WRITES 里（数据不丢）。
    """
    if _writer_busy():
        return 0
    # 先等后台正在写的那一份结束（写完会把自己从队列里移除），避免重复写同一份
    with _WRITE_LOCK:
        pass
    key_filter = str(_raw_excel_path(name)) if name else None
    keys: list[str] = []
    names: dict[str, str] = {}
    with _PENDING_LOCK:
        for key in list(_PENDING_WRITES):
            if key_filter and key != key_filter:
                continue
            item = _PENDING_WRITES[key]
            if item.get("writing"):
                continue
            if item.get("conflicted") and not force:
                continue           # 冲突未决：不动它，等用户选「以我为准 / 重新加载」
            keys.append(key)
            names[key] = str(item.get("name") or "")
    if not keys:
        return 0
    _flush_begin(len(keys), reason or "保存")
    written = 0
    done = 0
    cancelled = False
    try:
        for key in keys:
            if _FLUSH_CANCEL.is_set():
                cancelled = True
                break
            _flush_mark(done, names.get(key, ""), written)
            # 逐个从队列取出：中途取消时，还没轮到的项目仍留在队列里（不会丢）
            with _PENDING_LOCK:
                item = _PENDING_WRITES.get(key)
                if item is None or item.get("writing"):
                    done += 1
                    continue
                _PENDING_WRITES.pop(key, None)
            if _flush_item(key, item):
                written += 1
            else:
                with _PENDING_LOCK:
                    error = _WRITE_ERRORS.get(key)
                if error:
                    _flush_note_failure(names.get(key, ""), str(error))
            done += 1
        _flush_mark(done, "", written)
    finally:
        _flush_end(cancelled)
    return written


def writer_state(name: str | None = None) -> dict:
    """界面状态栏用：有没有未落盘的改动、是否正在写、冲突与上次错误。"""
    key_filter = str(_raw_excel_path(name)) if name else None
    with _PENDING_LOCK:
        items = []
        for key, item in _PENDING_WRITES.items():
            if key_filter and key != key_filter:
                continue
            items.append({"name": item["name"], "records": len(item["records"]),
                          "conflicted": bool(item.get("conflicted")),
                          "due_in": round(item["due"] - time.monotonic(), 3)})
        conflicts = [dict(v) for k, v in _WRITE_CONFLICTS.items()
                     if not key_filter or k == key_filter]
        errors = [v for k, v in _WRITE_ERRORS.items()
                  if not key_filter or k == key_filter]
        error_items = []
        for k, v in _WRITE_ERRORS.items():
            if key_filter and k != key_filter:
                continue
            pending_item = _PENDING_WRITES.get(k)
            error_items.append({
                "name": str((pending_item or {}).get("name") or Path(k).name),
                "error": str(v),
            })
    return {
        "dirty": bool(items),
        "pending": len(items),
        "items": items,
        "writing": _WRITE_ACTIVE.is_set(),
        "writing_any": _WRITE_ACTIVE.is_set() or bool(items),
        "conflicts": conflicts,
        "errors": errors,
        "error_items": error_items,
        "flush": flush_progress(),
    }


def pending_writes() -> dict:
    """自检用：待落盘条数（名字 → 记录数）。"""
    with _PENDING_LOCK:
        return {item["name"]: len(item["records"]) for item in _PENDING_WRITES.values()}


def last_write_error(name: str | None = None) -> str:
    key_filter = str(_raw_excel_path(name)) if name else None
    with _PENDING_LOCK:
        return "; ".join(v for k, v in _WRITE_ERRORS.items()
                         if not key_filter or k == key_filter)


def discard_pending_writes(name: str) -> None:
    """丢掉某个项目的内存改动（重新加载磁盘版本时用）。"""
    _drop_pending(name)
    invalidate_records_cache(name)


def resolve_write_conflict(name: str, mode: str = "mine") -> dict:
    """处理「文件被外部修改」：mode="mine" 以内存为准覆盖，"reload" 放弃内存改动。"""
    key = str(_raw_excel_path(name))
    with _PENDING_LOCK:
        item = _PENDING_WRITES.get(key)
        _WRITE_CONFLICTS.pop(key, None)
    if item is None:
        invalidate_records_cache(name)
        return {"resolved": False, "mode": mode}
    if mode == "mine":
        item["conflicted"] = False
        item["base_fp"] = _file_fingerprint(item["path"])
        with _PENDING_LOCK:
            _PENDING_WRITES[key] = item
        flush_pending_writes(name, force=True)
        return {"resolved": True, "mode": "mine"}
    with _PENDING_LOCK:
        _PENDING_WRITES.pop(key, None)
        _WRITE_ERRORS.pop(key, None)
    invalidate_records_cache(name)
    return {"resolved": True, "mode": "reload"}


def stale_write_files() -> list[dict]:
    """残留的未完成写入：上次被强制结束/断电时留下的 .writing.tmp。"""
    found: list[dict] = []
    try:
        if not PROJECTS_DIR.exists():
            return found
        dirs = [d for d in PROJECTS_DIR.iterdir() if d.is_dir()]
    except OSError:
        return found
    for folder in dirs:
        try:
            leftovers = list(folder.glob("*" + ledger.TMP_SUFFIX))
        except OSError:
            continue
        for tmp in leftovers:
            try:
                stat = tmp.stat()
            except OSError:
                continue
            found.append({
                "project": folder.name,
                "path": str(tmp),
                "size": stat.st_size,
                "time": dt.datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds"),
            })
    found.sort(key=lambda item: item["time"])
    return found


def recover_pending_write(tmp_path) -> dict:
    """把残留的 .writing.tmp 恢复成正式台账（先确认它能打开，再原子替换）。"""
    tmp = Path(tmp_path)
    if not tmp.exists():
        raise FileNotFoundError(f"残留文件不存在：{tmp}")
    name = tmp.name
    if name.endswith(ledger.TMP_SUFFIX):
        name = name[: -len(ledger.TMP_SUFFIX)]
    target = tmp.with_name(name)
    # 先确认这份残留是完整的 xlsx（可能是写了一半的文件）：openpyxl 只认 .xlsx
    # 扩展名，这里直接用 zip 结构校验，不落额外文件。
    if not zipfile.is_zipfile(tmp):
        raise ValueError(f"残留文件不完整，无法恢复：{tmp.name}")
    with zipfile.ZipFile(tmp) as zf:
        if "xl/workbook.xml" not in zf.namelist():
            raise ValueError(f"残留文件不完整，无法恢复：{tmp.name}")
    os.replace(tmp, target)
    project = target.parent.name
    invalidate_records_cache(project)
    _stats_cache.pop(project, None)
    invalidate_projects_cache()
    return {"project": project, "path": str(target)}


def discard_pending_write(tmp_path) -> bool:
    """丢弃残留的 .writing.tmp。"""
    tmp = Path(tmp_path)
    try:
        tmp.unlink()
    except FileNotFoundError:
        return False
    return True


atexit.register(flush_pending_writes)


def _read_records_impl(name: str) -> list[dict]:
    """读取新版权台账的每日记录；阶段/明日计划从 meta 补齐。"""
    path = _raw_excel_path(name)
    cache_key = records_cache_key(name, path)
    if cache_key[2] is None:
        # 台账文件不存在（网络不可达已在 _file_fingerprint 里抛 StorageUnavailable）
        return []
    cached = _RECORD_CACHE.get(cache_key)
    if cached is not None:
        _RECORD_CACHE.move_to_end(cache_key)
        # 深拷贝：调用方就地改 day_names 等嵌套列表时不会污染缓存
        return copy.deepcopy(cached[1])
    try:
        meta = load_meta(name)
    except (FileNotFoundError, json.JSONDecodeError):
        meta = {}
    records = ledger.read_workbook(path, meta)
    _strip_placeholder_names(records)
    _clean_placeholder_text(records)
    _store_records_cache(name, records, path)
    return records


def read_records(name: str) -> list[dict]:
    """读取台账记录；内存里有待落盘数据时直接读内存（保存完立刻可见）。"""
    path = _raw_excel_path(name)
    pending = _pending_records(path)
    if pending is not None:
        return copy.deepcopy(pending)
    return _read_records_impl(name)


def _strip_placeholder_names(records: list[dict]) -> None:
    """台账里休息日/未排班的出勤列会写着「无」，读回来时按占位符抹掉。

    不抹的话会形成回路：台账写「无」→ 读回变成出勤人员「无」→ 导出同步包也被写
    成「无」→ 手机导入后人员池里多出一个叫「无」的成员。
    """
    for rec in records:
        for key in ("day_names", "night_names", "tomorrow_day", "tomorrow_night"):
            values = rec.get(key)
            if isinstance(values, list):
                rec[key] = [n for n in values if not is_placeholder_name(n)]


def _clean_placeholder_text(records: list[dict]) -> None:
    """台账里空单元格写成 ``/``，读回就变成「有值」的 ``/``，再经导出/同步包把
    无信息量的占位符带给下游（v4.8 及以前就存在）。读出口统一清成空串。

    「休息」是表意文本（休息日的日报列），不在此列——它只在 L2 比对时按
    ``rest_day`` 规则折算，读出口保留原样给界面显示。
    """
    for rec in records:
        for key in ("stage", "daily", "tomorrow", "issue"):
            value = rec.get(key)
            if isinstance(value, str) and value.strip() in ("/", "／"):
                rec[key] = ""


def get_record(name: str, date: dt.date) -> dict | None:
    for rec in read_records(name):
        if rec["date"] == date:
            return rec
    return None


def save_record(name: str, record: dict, keep_attendance: bool = False) -> Path:
    """按日期写入或更新一条记录；keep_attendance=True 时保留原出勤人员。"""
    date = parse_date(record.get("date"))
    if date is None:
        raise ValueError("日期无效")
    record = dict(record)
    record["date"] = date

    records = _records_for_update(name)
    existing = None
    for rec in records:
        if rec["date"] == date:
            existing = rec
            break
    if existing is not None:
        if keep_attendance and not record.get("rest"):
            record["shift"] = existing["shift"]
            record["day_names"] = existing["day_names"]
            record["night_names"] = existing["night_names"]
        records[records.index(existing)] = record
    else:
        if keep_attendance:
            raise ValueError("该日期没有可补写的日报")
        record.setdefault("shift", False)
        record.setdefault("day_names", [])
        record.setdefault("night_names", [])
        records.append(record)

    # 出勤人员里的占位符（休息日/未排班写的「无」等）一律不入库
    record["day_names"] = [n for n in (record.get("day_names") or [])
                           if not is_placeholder_name(n)]
    record["night_names"] = [n for n in (record.get("night_names") or [])
                             if not is_placeholder_name(n)]

    meta = load_meta(name)
    if record.get("stage"):
        meta["stage"] = record["stage"]
    meta.setdefault("record_meta", {})[date.isoformat()] = {
        "stage": record.get("stage", ""),
        "tomorrow": record.get("tomorrow", ""),
        "done": record.get("done", "已完成"),
        "rest": bool(record.get("rest")),
        "tomorrow_shift": bool(record.get("tomorrow_shift")),
        "tomorrow_day": list(record.get("tomorrow_day") or []),
        "tomorrow_night": list(record.get("tomorrow_night") or []),
    }
    # 出勤人员自动并入人员池，方便下次拖拽（统一走唯一入口，自动过滤占位符）
    add_members_to_meta(meta, list(record.get("day_names") or [])
                        + list(record.get("night_names") or []))

    # write_records 内部会先把 meta（record_meta / 人员池）落盘，这里不再重复写一次
    path = write_records(name, records, meta)
    return path


def delete_record(name: str, date: dt.date) -> None:
    records = [r for r in _records_for_update(name) if r["date"] != date]
    meta = load_meta(name)
    meta.setdefault("record_meta", {}).pop(date.isoformat(), None)
    save_meta(meta)
    write_records(name, records, meta)


def last_record_before(name: str, date: dt.date) -> dict | None:
    candidates = [r for r in read_records(name) if r["date"] < date]
    return candidates[-1] if candidates else None


# --------------------------------------------------------------------------
# 导入 / 模板导出
# --------------------------------------------------------------------------
_HEADER_MAP = {
    "date": ("今日日期", "日期", "填报日期", "日报日期"),
    "stage": ("项目阶段", "阶段"),
    "daily": ("每日工作汇报", "工作汇报", "今日工作", "今日工作内容"),
    "tomorrow": ("明日工作内容", "明日计划", "明日工作"),
    "issue": ("问题点/风险", "工作量偏差量/问题点", "问题点", "风险", "偏差"),
    "shift": ("是否有白夜班", "白夜班", "班次"),
    "day": ("白班出勤人员", "白班", "白班人员"),
    "night": ("夜班出勤人员", "夜班", "夜班人员"),
    "rest": ("是否休息", "休息"),
    "done": ("完成情况", "完成状态"),
}


def _norm_header(value) -> str:
    if value is None:
        return ""
    return re.sub(r"[\s\n\r]+", "", str(value))


def _match_header(value) -> str | None:
    text = _norm_header(value)
    if not text:
        return None
    for key, aliases in _HEADER_MAP.items():
        for alias in aliases:
            if text == _norm_header(alias):
                return key
    return None


def parse_import_file(path) -> tuple[list[dict], list[str]]:
    """解析导入文件，返回 (记录列表, 警告列表)。找不到有效表头时抛 ValueError。"""
    path = Path(path)
    if not path.exists():
        raise ValueError("文件不存在")
    if path.suffix.lower() != ".xlsx":
        raise ValueError("仅支持 .xlsx 文件")
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:  # 文件损坏 / 被占用
        raise ValueError(f"无法读取文件：{exc}")

    warnings: list[str] = []
    target_ws = None
    header_row = 0
    col_map: dict[str, int] = {}
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, 10) + 1):
            mapping: dict[str, int] = {}
            for c in range(1, min(ws.max_column, 20) + 1):
                key = _match_header(ws.cell(row=r, column=c).value)
                if key and key not in mapping:
                    mapping[key] = c
            if "date" in mapping and ("daily" in mapping or "tomorrow" in mapping):
                target_ws, header_row, col_map = ws, r, mapping
                break
        if target_ws is not None:
            break
    if target_ws is None:
        raise ValueError("未找到有效表头（至少需要“今日日期”和“每日工作汇报”列）")

    records: list[dict] = []
    seen: dict = {}
    for r in range(header_row + 1, target_ws.max_row + 1):
        def get(key: str):
            col = col_map.get(key)
            if col is None:
                return None
            return target_ws.cell(row=r, column=col).value

        date = parse_date(get("date"))
        if date is None:
            if any(get(k) not in (None, "") for k in ("daily", "tomorrow", "issue")):
                warnings.append(f"第 {r} 行日期无法识别，已跳过")
            continue
        if date in seen:
            warnings.append(f"第 {r} 行日期 {date} 重复，已跳过")
            continue
        shift_raw = str(get("shift") or "").strip()
        day_names = split_names(get("day"))
        night_names = split_names(get("night"))
        if shift_raw in ("是", "白夜班", "白班+夜班", "白班和夜班"):
            shift = True
        elif shift_raw in ("否", "无", ""):
            shift = bool(night_names)
        else:
            shift = bool(night_names)
        if not shift:
            day_names = day_names + night_names
            night_names = []
        rest_raw = str(get("rest") or "").strip()
        rest = rest_raw in ("是", "休息", "y", "Y", "true", "True", "1")
        done_raw = str(get("done") or "").strip()
        daily_text = str(get("daily") or "")
        if rest and not daily_text.strip():
            daily_text = "休息"
        rec = {
            "date": date,
            "stage": str(get("stage") or "").strip() or STAGES[0],
            "daily": daily_text,
            "tomorrow": str(get("tomorrow") or ""),
            "issue": str(get("issue") or ""),
            "done": done_raw or ("休息" if rest else "已完成"),
            "rest": rest,
            "shift": shift,
            "day_names": day_names,
            "night_names": night_names,
        }
        seen[date] = rec
        records.append(rec)

    if not records:
        raise ValueError("文件里没有可导入的日报数据")
    return records, warnings


def parse_import_sections(path) -> dict:
    """读取导出文件里的「阶段汇总填写」「业务完成情况」，没有则返回空。"""
    path = Path(path)
    result = {"stages": {}, "total_deviation": "", "business": [], "extra_days": []}
    if not path.exists():
        return result
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:
        return result

    # 阶段汇总
    sheet = wb["阶段汇总填写"] if "阶段汇总填写" in wb.sheetnames else None
    if sheet is not None:
        for r in range(2, min(sheet.max_row, 200) + 1):
            stage = str(sheet.cell(r, 1).value or "").strip()
            if not stage:
                continue
            if stage.startswith("合计"):
                dev = str(sheet.cell(r, 6).value or "").strip()
                if dev:
                    result["total_deviation"] = dev
                break
            extra = sheet.cell(r, 5).value
            if isinstance(extra, str):
                extra = extra.strip()
                if extra in ("", "/", "—"):
                    extra = ""
                else:
                    try:
                        extra = float(extra)
                        if extra.is_integer():
                            extra = int(extra)
                    except ValueError:
                        extra = ""
            elif extra is None:
                extra = ""
            dev = str(sheet.cell(r, 6).value or "").strip()
            if dev == "/":
                dev = ""
            if extra != "" or dev:
                result["stages"][stage] = {"extra_days": extra, "deviation": dev}

    # 业务完成情况（新版 6 列；旧版 5 列兼容）
    sheet = wb["业务完成情况"] if "业务完成情况" in wb.sheetnames else None
    if sheet is not None:
        headers = [str(sheet.cell(1, c).value or "") for c in range(1, 7)]
        new_layout = "预计" in headers[4] and "实际" in headers[5]
        for r in range(2, min(sheet.max_row, 50) + 1):
            row = {
                "business": str(sheet.cell(r, 1).value or "").strip(),
                "progress": str(sheet.cell(r, 2).value or "").strip(),
                "remaining": str(sheet.cell(r, 3).value or "").strip(),
                "issue": str(sheet.cell(r, 4).value or "").strip(),
                "plan_finish": str(sheet.cell(r, 5).value or "").strip() if new_layout else "",
                "actual_finish": str(sheet.cell(r, 6 if new_layout else 5).value or "").strip(),
            }
            if any(row.values()):
                result["business"].append(row)
            if len(result["business"]) >= 50:
                break

    # 计划外人天
    sheet = wb["计划外人天"] if "计划外人天" in wb.sheetnames else None
    if sheet is not None:
        for r in range(2, min(sheet.max_row, 30) + 1):
            stage = str(sheet.cell(r, 1).value or "").strip()
            business = str(sheet.cell(r, 2).value or "").strip()
            if stage.startswith("合计"):
                break
            days = sheet.cell(r, 3).value
            if isinstance(days, str):
                days = days.strip()
                if days in ("", "/", "—"):
                    days = ""
                else:
                    try:
                        days = float(days)
                        if days.is_integer():
                            days = int(days)
                    except ValueError:
                        days = ""
            elif days is None:
                days = ""
            if stage or business or days != "":
                result["extra_days"].append(
                    {"stage": stage, "business": business, "days": days})
            if len(result["extra_days"]) >= 50:
                break
    return result


def import_records(name: str, parsed: list[dict],
                   sections: dict | None = None) -> tuple[int, int]:
    """把解析结果并入项目台账，返回 (新增条数, 已存在跳过条数)。"""
    existing = read_records(name)
    existing_dates = {r["date"] for r in existing}
    meta = load_meta(name)
    record_meta = meta.setdefault("record_meta", {})
    added = 0
    skipped = 0
    for rec in parsed:
        if rec["date"] in existing_dates:
            skipped += 1
            continue
        existing.append(rec)
        existing_dates.add(rec["date"])
        record_meta[rec["date"].isoformat()] = {
            "stage": rec.get("stage", ""),
            "tomorrow": rec.get("tomorrow", ""),
            "done": rec.get("done", "已完成"),
            "rest": bool(rec.get("rest")),
        }
        added += 1
        add_members_to_meta(meta, list(rec.get("day_names") or [])
                            + list(rec.get("night_names") or []))
    extra_changed = False
    if sections:
        stages = sections.get("stages") or {}
        summary = meta.setdefault("stage_summary", {})
        for stage, info in stages.items():
            current = summary.get(stage) or {}
            if not current.get("extra_days") and not current.get("deviation"):
                summary[stage] = {
                    "extra_days": info.get("extra_days", ""),
                    "deviation": info.get("deviation", ""),
                }
                extra_changed = True
        total_dev = (sections.get("total_deviation") or "").strip()
        if total_dev and not (summary.get("__total__") or {}).get("deviation"):
            summary["__total__"] = {"deviation": total_dev}
            extra_changed = True
        business = sections.get("business") or []
        if business:
            current_business = meta.get("business_rows") or []
            blank = all(not str((row or {}).get(k, "")).strip()
                        for row in current_business
                        for k in BUSINESS_FIELDS)
            if blank:
                meta["business_rows"] = business[:50]
                extra_changed = True
        extra_days = sections.get("extra_days") or []
        if extra_days:
            current_extra = meta.get("extra_days_rows") or []
            blank = all(not str((row or {}).get(k, "")).strip()
                        for row in current_extra
                        for k in EXTRA_DAYS_FIELDS)
            if blank:
                meta["extra_days_rows"] = extra_days[:50]
                extra_changed = True

    if added or extra_changed:
        save_meta(meta)
        write_records(name, existing, meta)
    return added, skipped


def export_records(name: str, dest, records: list[dict] | None = None) -> Path:
    """把项目的全部日报导出为「导入模板」的 8 列 + 2 个附加列（是否休息 / 完成情况）。

    附加列放在最后，旧版本读 8 列时会被忽略，不影响兼容；新版本靠它把
    rest / done 两个字段也带过去，避免同步往返时丢字段。
    """
    if not _writer_busy():
        flush_pending_writes(name)
    records = read_records(name) if records is None else records
    if not records:
        raise ValueError("该项目还没有日报记录，无法导出")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_MAIN
    header_fill = PatternFill("solid", fgColor="BFBFBF")
    for col, header in enumerate(list(HEADERS) + list(EXTRA_HEADERS), start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(name="宋体", size=14, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    ws.row_dimensions[1].height = 38

    for idx, rec in enumerate(records, start=2):
        shift = bool(rec.get("shift"))
        day_names = list(rec.get("day_names") or [])
        night_names = list(rec.get("night_names") or [])
        if not shift:
            day_names = day_names + night_names
            night_names = []
        values = [
            rec["date"],
            rec.get("stage", ""),
            rec.get("daily", ""),
            rec.get("tomorrow", ""),
            rec.get("issue", ""),
            "是" if shift else "否",
            join_names(day_names),
            join_names(night_names),
            "是" if rec.get("rest") else "否",
            rec.get("done", "休息" if rec.get("rest") else "已完成"),
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = _BODY_FONT
            cell.border = _BORDER
            if col == 1:
                cell.number_format = "yyyy/mm/dd"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[idx].height = _row_height(rec)

    for letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width

    # 附带阶段汇总与业务完成情况，方便整包交接
    groups, total_dev = stage_overview(name)
    _add_export_stage_sheet(wb, groups, total_dev)
    _add_export_business_sheet(wb, business_rows(name))
    _add_export_extra_days_sheet(wb, extra_days_rows(name))
    wb.active = 0

    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def _export_header(ws, headers, widths):
    fill = PatternFill("solid", fgColor="BFBFBF")
    for col, (text, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col, value=text)
        cell.font = Font(name="宋体", size=12, bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 30


def _add_export_stage_sheet(wb, groups, total_dev):
    ws = wb.create_sheet("阶段汇总填写")
    ws.sheet_view.showGridLines = False
    _export_header(ws, ["阶段", "日期区间", "汇报日数", "实际人天",
                        "计划外人天", "工作量偏差量以及原因分析"],
                   [16, 26, 9, 9, 11, 56])
    total_days = sum(g.get("days", 0) for g in groups)
    total_people = sum(g.get("person_days", 0) for g in groups)
    extra_values = [g.get("extra_days") for g in groups
                    if isinstance(g.get("extra_days"), (int, float))]
    total_extra = sum(extra_values) if extra_values else ""
    for idx, g in enumerate(groups, start=2):
        span = (f"{g['start']:%Y/%m/%d}–{g['end']:%Y/%m/%d}"
                if g.get("start") else "/")
        values = [g["stage"], span, g.get("days", 0), g.get("person_days", 0),
                  g.get("extra_days", ""), g.get("deviation", "")]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = Font(name="宋体", size=10)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center" if col in (3, 4, 5) else "left",
                                       vertical="center", wrap_text=True)
        ws.row_dimensions[idx].height = max(
            26, 15 * _estimate_lines(str(g.get("deviation", "")), 50) + 8)
    total_row = 2 + len(groups)
    total_values = ["合计", "", total_days, total_people, total_extra, total_dev or ""]
    for col, value in enumerate(total_values, start=1):
        cell = ws.cell(row=total_row, column=col, value=value)
        cell.font = Font(name="宋体", size=10, bold=True)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center" if col in (3, 4, 5) else "left",
                                   vertical="center", wrap_text=True)
    ws.row_dimensions[total_row].height = 24
    ws.freeze_panes = "A2"


def _add_export_business_sheet(wb, rows):
    ws = wb.create_sheet("业务完成情况")
    ws.sheet_view.showGridLines = False
    _export_header(ws, ["业务", "完成进度", "剩余工作", "问题点", "预计完成时间", "实际完成时间"],
                   [16, 12, 22, 24, 14, 14])
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) else {}
        values = [row.get("business", ""), row.get("progress", ""),
                  row.get("remaining", ""), row.get("issue", ""),
                  row.get("plan_finish", ""), row.get("actual_finish", "")]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=2 + i, column=col, value=value or None)
            cell.font = Font(name="宋体", size=10)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center" if col in (2, 5) else "left",
                                       vertical="center", wrap_text=True)
        ws.row_dimensions[2 + i].height = 26
    ws.freeze_panes = "A2"


def _add_export_extra_days_sheet(wb, rows):
    ws = wb.create_sheet("计划外人天")
    ws.sheet_view.showGridLines = False
    _export_header(ws, ["项目阶段", "业务名称", "计划外人天损耗"], [18, 32, 16])
    total = 0
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) else {}
        value = row.get("days", "")
        if value not in ("", None):
            try:
                total += float(value)
            except (TypeError, ValueError):
                pass
        values = [row.get("stage", ""), row.get("business", ""),
                  value if value not in ("", None) else ""]
        for col, item in enumerate(values, start=1):
            cell = ws.cell(row=2 + i, column=col, value=item or None)
            cell.font = Font(name="宋体", size=10)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center" if col == 3 else "left",
                                       vertical="center", wrap_text=True)
        ws.row_dimensions[2 + i].height = 26
    total_row = 2 + max(1, len(rows))
    ws.cell(row=total_row, column=1, value="合计").font = Font(name="宋体", size=10, bold=True)
    ws.merge_cells(start_row=total_row, start_column=1,
                   end_row=total_row, end_column=2)
    for col in (1, 2, 3):
        cell = ws.cell(row=total_row, column=col)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill("solid", fgColor="D9E2F3")
    ws.cell(row=total_row, column=3,
            value=int(total) if float(total).is_integer() else round(total, 2))
    ws.freeze_panes = "A2"


def export_template(dest) -> Path:
    src = template_path()
    if src is None:
        raise FileNotFoundError("模板文件缺失")
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, dest)
    return dest


def project_summary(name: str) -> dict:
    """项目详情用摘要；统计数字优先走 meta 缓存。"""
    meta = load_meta(name)
    meta.update(project_stats(name))
    return meta


def _compute_project_stats(name: str) -> dict:
    """统计的阻塞实现（在工作线程里跑）。优先用 meta 里的缓存数字。"""
    # 先确认项目目录可达：网络盘断开时这里直接抛 StorageUnavailable，
    # 不会被误判成「项目不存在 → 0 天 0 人天」。
    if _file_fingerprint(project_dir(name)) is None:
        raise FileNotFoundError(f"项目不存在：{name}")
    meta = load_meta(name)
    stats = meta.get("stats") or {}
    path = _raw_excel_path(name)
    fingerprint = _file_fingerprint(path)
    mtime = fingerprint[0] if fingerprint else None
    if ({"record_count", "used_person_days", "last_date"} <= set(stats)
            and stats.get("excel_mtime") == mtime):
        return dict(stats)
    records = read_records(name)
    stats = {
        "record_count": len(records),
        "used_person_days": used_person_days(records),
        "last_date": records[-1]["date"].isoformat() if records else "",
        "excel_mtime": mtime,
    }
    meta["stats"] = stats
    save_meta(meta)
    # save_meta 刚才把解析缓存失效了；本次解析结果仍然有效，重新挂回去
    _store_records_cache(name, records, path)
    return dict(stats)


def _degraded_stats(name: str, reason: str) -> dict:
    """统计不可读时的降级结果：给上次已知数字 + 明确标记，界面据此提示。"""
    last_stats = _stats_last_good.get(name) or {}
    return {
        "record_count": last_stats.get("record_count", 0),
        "used_person_days": last_stats.get("used_person_days", 0),
        "last_date": last_stats.get("last_date", ""),
        "excel_mtime": last_stats.get("excel_mtime"),
        "stats_unavailable": True,
        "stats_stale": bool(last_stats),
        "stats_error": reason,
    }


def project_stats(name: str, timeout: float | None = None) -> dict:
    """项目列表用的轻量统计。

    边界处理：
    - 内存结果 8s 内直接返回，完全不碰磁盘（网络盘不会每次都卡）；
    - 磁盘读取放到守护线程，最多等 timeout 秒；超时返回上次已知数字
      并带 stats_unavailable/stats_error，界面提示「统计源不可达」；
    - 失败后冷却 10s 自动重试，恢复可访问后无需手动干预即可拿到新数字；
    - 只吞「明确表示读不到」的异常（权限/网络），其他 OSError 照常抛出，
      不把真实故障变成静默的 0。
    """
    limit = STATS_TIMEOUT if timeout is None else float(timeout)
    now = time.monotonic()
    cached = _stats_cache.get(name)
    if cached is not None and cached[0] > now:
        return dict(cached[1])

    with _stats_lock:
        task = _stats_tasks.get(name)
        retry_at = _stats_retry_at.get(name, 0.0)
        if task is not None and retry_at > now:
            # 上一轮已判定超时、线程还挂着：直接降级，不再让界面多等一次
            wait = max(1, int(retry_at - now + 0.999))
            return _degraded_stats(
                name, f"{_stats_problem.get(name, '统计源暂时不可用')}，{wait}s 后自动重试")
        if task is None:
            if retry_at > now:
                wait = max(1, int(retry_at - now + 0.999))
                return _degraded_stats(
                    name, f"{_stats_problem.get(name, '统计源暂时不可用')}，{wait}s 后自动重试")
            inflight = sum(1 for t in _stats_tasks.values() if not t.done.is_set())
            if inflight >= STATS_MAX_INFLIGHT:
                return _degraded_stats(name, "统计读取排队中，稍后自动重试")
            task = _Task()
            _stats_tasks[name] = task
            threading.Thread(target=_run_stats_task, args=(name, task),
                             name=f"dsh-stats-{safe_name(name)}", daemon=True).start()

    if not task.done.wait(limit):
        with _stats_lock:
            # 摘掉挂起的任务：让冷却期过后的重试能起新线程，
            # 否则一条永远卡住的读取会把该项目一直锁死。
            if _stats_tasks.get(name) is task:
                _stats_tasks.pop(name, None)
            _stats_retry_at[name] = time.monotonic() + STATS_RETRY_COOLDOWN
            _stats_problem[name] = f"统计源响应超时（>{limit:.1f}s）"
        return _degraded_stats(name, _stats_problem[name])

    if task.error is not None:
        handled = _handle_stats_error(name, task.error)
        if handled is not None:
            return handled
        raise task.error
    return dict(task.result)


def _run_stats_task(name: str, task: "_Task") -> None:
    """后台线程主体：跑完无论调用方是否还在等，都把结果登记进缓存。"""
    try:
        task.result = _compute_project_stats(name)
    except BaseException as exc:  # noqa: BLE001 - 交给等待方分类
        task.error = exc
    finally:
        with _stats_lock:
            if _stats_tasks.get(name) is task:
                _stats_tasks.pop(name, None)
            if task.error is None and task.result is not None:
                # 调用方已超时返回也没关系：恢复可访问后下次调用直接秒回
                _stats_cache[name] = (time.monotonic() + STATS_CACHE_TTL,
                                      dict(task.result))
                _stats_last_good[name] = dict(task.result)
                _stats_retry_at.pop(name, None)
                _stats_problem.pop(name, None)
        task.done.set()


def _handle_stats_error(name: str, exc: BaseException) -> dict | None:
    """把「明确读不到」的异常降级成提示；其余异常返回 None 交给上层抛出。"""
    if isinstance(exc, StorageUnavailable):
        reason = f"统计源不可达：{exc}"
        with _stats_lock:
            _stats_retry_at[name] = time.monotonic() + STATS_RETRY_COOLDOWN
            _stats_problem[name] = reason
        return _degraded_stats(name, reason)
    if isinstance(exc, (FileNotFoundError, json.JSONDecodeError)):
        # 项目/台账不存在：快速失败，保持原有语义
        raise exc
    reason = None
    if isinstance(exc, PermissionError):
        reason = "无权限读取统计（检查文件是否被占用）"
    elif isinstance(exc, OSError):
        if _is_network_error(exc):
            reason = f"统计源不可达：{_describe_os_error(exc)}"
    if reason is None:
        return None
    with _stats_lock:
        _stats_retry_at[name] = time.monotonic() + STATS_RETRY_COOLDOWN
        _stats_problem[name] = reason
    return _degraded_stats(name, reason)


def used_person_days(records: list[dict]) -> int:
    """按每个汇报日去重后的人天合计；休息日不计。"""
    total = 0
    for rec in records:
        if rec.get("rest"):
            continue
        people = set(rec.get("day_names") or []) | set(rec.get("night_names") or [])
        total += len(people)
    return total


def project_used_person_days(name: str) -> int:
    return used_person_days(read_records(name))


# --------------------------------------------------------------------------
# 同步包：导出 / 导入
#
# 同步包是一个 zip：
#   项目总览同步.json        项目零散参数（负责人、入场时间、合同人天、阶段、人员、人员状态），
#                            这些信息只留在 zip 里，不会写进各项目的 Excel 台账；
#   同步包清单.json          生成时间、程序版本、每个项目对应的导入文件与 sha256；
#   项目导入格式/<项目>_导入格式.xlsx   每个项目一份，格式与「导出为导入格式」一致。
# 导入策略：默认以时间较晚的一方为准——同步包生成时间晚于本地项目更新时间，
# 才用同步包合并；本地更新则跳过（可用 force 强制覆盖）。
# --------------------------------------------------------------------------
SYNC_FORMAT = "daily-report-sync"
SYNC_FORMAT_VERSION = 1
SYNC_OVERVIEW_NAME = "项目总览同步.json"
SYNC_MANIFEST_NAME = "同步包清单.json"
SYNC_PROJECTS_DIR = "项目导入格式"
SYNC_STEM = "每日工作日报_同步包"

try:  # 版本号只用于同步包清单展示，取不到也不影响功能
    from version import __version__ as APP_VERSION  # noqa: E402
except Exception:  # pragma: no cover
    APP_VERSION = "0.0"


def _iso_now() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def _parse_iso(value):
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


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def effective_entry_date(meta: dict, records: list[dict] | None = None) -> str:
    """项目入场时间：有日报时取最早一条日报的日期，否则回退 meta['entry_date']。

    只做显示/同步包推导，不改写 meta 与台账；日报记录通常按日期升序，仍逐条取最小。
    """
    if records is None:
        name = str((meta or {}).get("name") or "").strip()
        records = []
        if name:
            try:
                records = read_records(name)
            except Exception:  # noqa: BLE001 - 读不到日报时按无日报兜底
                records = []
    earliest = None
    for rec in records or []:
        value = rec.get("date") if isinstance(rec, dict) else None
        if isinstance(value, dt.datetime):
            value = value.date()
        elif isinstance(value, str):
            value = parse_date(value)
        if isinstance(value, dt.date) and (earliest is None or value < earliest):
            earliest = value
    if earliest is not None:
        return earliest.isoformat()
    return str((meta or {}).get("entry_date") or "")


def project_overview(meta: dict, records: list[dict] | None = None) -> dict:
    """项目零散参数（负责人、入场时间等）。只进同步包，不进台账。"""
    return {
        "name": str(meta.get("name") or ""),
        "lead": str(meta.get("lead") or ""),
        "entry_date": effective_entry_date(meta, records),
        "contract_days": meta.get("contract_days"),
        "dept_days": meta.get("dept_days"),
        "stage": str(meta.get("stage") or STAGES[0]),
        "members": list(meta.get("members") or []),
        "member_status": {person: normalize_member_status(value)
                          for person, value in (meta.get("member_status") or {}).items()},
        "created_at": str(meta.get("created_at") or ""),
        "updated_at": str(meta.get("updated_at") or ""),
    }


def export_sync_package(dest, names: list[str] | None = None,
                        only_with_records: bool = False) -> dict:
    """导出同步包 zip。

    names：要同步的项目名列表，按传入顺序导出，重复项自动去掉；
    None 表示导出全部项目；传空列表（或全部是空白名）直接报错，
    避免导出一个什么都不含的同步包。未列在 names 里的项目不会进入同步包。
    没有任何日报的项目只在「项目总览同步」里留一条空记录（record_count=0），
    不生成 xlsx。
    """
    if not _writer_busy():
        flush_pending_writes()
    dest = Path(dest)
    if dest.suffix.lower() != ".zip":
        dest = dest.with_suffix(".zip")
    dest.parent.mkdir(parents=True, exist_ok=True)
    if names is None:
        names = [p.get("name") for p in _list_projects_blocking() if p.get("name")]
    else:
        picked: list[str] = []
        for raw in names:
            name = str(raw or "").strip()
            if name and name not in picked:
                picked.append(name)
        if not picked:
            raise ValueError("请至少选择一个要同步的项目")
        names = picked
    generated = _iso_now()
    ensure_dirs()
    tmp = Path(tempfile.mkdtemp(prefix="sync_", dir=str(DATA_DIR)))
    overview: list[dict] = []
    files: list[dict] = []
    empty: list[str] = []
    failed: list[dict] = []
    try:
        for name in names:
            try:
                meta = load_meta(name)
            except (OSError, ValueError) as exc:
                failed.append({"name": name, "error": str(exc)})
                continue
            records = read_records(name)
            info = project_overview(meta, records)
            info["record_count"] = len(records)
            info["last_date"] = records[-1]["date"].isoformat() if records else ""
            if records:
                fname = f"{safe_name(name)}_导入格式.xlsx"
                path = tmp / fname
                try:
                    export_records(name, path, records)
                except (OSError, ValueError) as exc:
                    info["export_error"] = str(exc)
                    failed.append({"name": name, "error": str(exc)})
                else:
                    rel = f"{SYNC_PROJECTS_DIR}/{fname}"
                    files.append({"name": name, "file": rel, "record_count": len(records),
                                  "sha256": _file_sha256(path), "size": path.stat().st_size})
            elif not only_with_records:
                empty.append(name)
                overview.append(info)
                continue
            else:
                continue
            overview.append(info)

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
        with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(SYNC_OVERVIEW_NAME,
                       json.dumps(payload, ensure_ascii=False, indent=2))
            for item in files:
                z.write(tmp / Path(item["file"]).name, item["file"])
            z.writestr(SYNC_MANIFEST_NAME,
                       json.dumps(manifest, ensure_ascii=False, indent=2))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return {
        "path": str(dest),
        "generated_at": generated,
        "project_count": len(overview),
        "with_records": len(files),
        "empty_projects": empty,
        "failed": failed,
        "bytes": dest.stat().st_size if dest.exists() else 0,
    }


def read_sync_package(path) -> dict:
    """读取同步包，只解析清单与项目总览，不做任何写入。"""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"同步包不存在：{path}")
    if path.suffix.lower() != ".zip":
        raise ValueError("同步包应为 .zip 文件")
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            manifest = {}
            overview = {}
            if SYNC_MANIFEST_NAME in names:
                manifest = json.loads(z.read(SYNC_MANIFEST_NAME).decode("utf-8-sig"))
            if SYNC_OVERVIEW_NAME in names:
                overview = json.loads(z.read(SYNC_OVERVIEW_NAME).decode("utf-8-sig"))
    except zipfile.BadZipFile:
        raise ValueError("同步包不是有效的 zip 文件（可能已损坏）")
    if not manifest and not overview:
        raise ValueError("同步包里没有清单或项目总览，无法识别")
    if manifest.get("format") not in (None, SYNC_FORMAT) or \
            overview.get("format") not in (None, SYNC_FORMAT):
        raise ValueError("不是每日工作日报的同步包")

    merged: dict[str, dict] = {}
    for item in overview.get("projects") or []:
        name = str((item or {}).get("name") or "").strip()
        if name:
            merged[name] = dict(item)
    for item in manifest.get("projects") or []:
        name = str((item or {}).get("name") or "").strip()
        if not name:
            continue
        entry = merged.setdefault(name, {"name": name})
        entry["file"] = item.get("file") or ""
        entry["sha256"] = item.get("sha256") or ""
        entry["record_count"] = item.get("record_count", entry.get("record_count", 0))
    return {
        "path": str(path),
        "generated_at": manifest.get("generated_at") or overview.get("generated_at") or "",
        "app_version": manifest.get("app_version") or overview.get("app_version") or "",
        "empty_projects": list(manifest.get("empty_projects") or []),
        "projects": list(merged.values()),
        "bytes": path.stat().st_size,
    }


def _merge_overview(meta: dict, item: dict) -> bool:
    """把同步包里的项目参数合并进 meta（只补空 / 覆盖非空值），返回是否有变化。"""
    changed = False
    for key in ("lead", "entry_date", "stage"):
        value = str(item.get(key) or "").strip()
        if value and value != str(meta.get(key) or ""):
            meta[key] = value
            changed = True
    days = item.get("contract_days")
    if days not in (None, "") and meta.get("contract_days") in (None, ""):
        meta["contract_days"] = days
        changed = True
    if item.get("dept_days") not in (None, "") and meta.get("dept_days") in (None, ""):
        try:
            meta["dept_days"] = _parse_dept_days(item.get("dept_days"))
        except ValueError:
            pass
        else:
            changed = True
    if add_members_to_meta(meta, item.get("members") or []):
        changed = True
    members = list(meta.get("members") or [])
    raw_status = meta.get("member_status") or {}
    status = {person: normalize_member_status(value)
              for person, value in raw_status.items()}
    if status != raw_status:
        changed = True
    for member, value in (item.get("member_status") or {}).items():
        value = normalize_member_status(value, default="")
        if member in members and value and status.get(member) != value:
            status[member] = value
            changed = True
    meta["member_status"] = status
    if changed:
        meta["updated_at"] = _iso_now()
    return changed


def import_sync_package(path, force: bool = False) -> dict:
    """导入同步包：默认「以时间较晚者为准」，本地更新则跳过该项目。"""
    if not _writer_busy():
        flush_pending_writes()
    pkg = read_sync_package(path)
    generated = _parse_iso(pkg.get("generated_at"))
    result = {
        "path": pkg["path"],
        "generated_at": pkg.get("generated_at", ""),
        "app_version": pkg.get("app_version", ""),
        "created": [], "updated": [], "skipped": [], "errors": [],
    }
    ensure_dirs()
    tmp = Path(tempfile.mkdtemp(prefix="syncin_", dir=str(DATA_DIR)))
    try:
        with zipfile.ZipFile(Path(path)) as z:
            for member in z.namelist():
                p = Path(member)
                if p.is_absolute() or ".." in p.parts:
                    raise ValueError("同步包包含不安全路径")
            z.extractall(tmp)
        for item in pkg["projects"]:
            name = str(item.get("name") or "").strip()
            if not name:
                continue
            rel = str(item.get("file") or "").strip()
            src = (tmp / rel) if rel else None
            exists = meta_path(name).exists()
            if exists and not force:
                try:
                    local_updated = _parse_iso(load_meta(name).get("updated_at"))
                except (OSError, ValueError):
                    local_updated = None
                if local_updated and generated and local_updated > generated:
                    result["skipped"].append({
                        "name": name,
                        "reason": "本地数据更新，已保留本地",
                        "local_updated_at": local_updated.isoformat(timespec="seconds"),
                        "package_generated_at": pkg.get("generated_at", ""),
                    })
                    continue
            try:
                if not exists:
                    create_project(name, item.get("contract_days"),
                                   item.get("entry_date"), item.get("lead") or "")
                added = skipped = 0
                if src is not None and src.exists():
                    parsed, _warn = parse_import_file(src)
                    sections = parse_import_sections(src)
                    added, skipped = import_records(name, parsed, sections)
                meta = load_meta(name)
                if _merge_overview(meta, item):
                    save_meta(meta)
                entry = {"name": name, "added": added, "skipped": skipped,
                         "package_records": item.get("record_count", 0),
                         "total_records": len(read_records(name))}
                (result["created"] if not exists else result["updated"]).append(entry)
            except Exception as exc:  # 单个项目失败不影响其它项目
                result["errors"].append({"name": name, "error": str(exc)})
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    invalidate_projects_cache()
    if result["created"] or result["updated"]:
        for name in [e["name"] for e in result["created"] + result["updated"]]:
            invalidate_records_cache(name)
            _stats_cache.pop(name, None)
    return result


# --------------------------------------------------------------------------
# 备份还原：每天备份一次每个项目的「导入模板」，默认保留 10 天，最多 180 天
# --------------------------------------------------------------------------
BACKUP_DIRNAME = "备份"
BACKUP_FILE_NAME = "导入模板.xlsx"
BACKUP_INFO_NAME = "项目.json"
BACKUP_DEFAULT_DAYS = 10
BACKUP_MIN_DAYS = 1
BACKUP_MAX_DAYS = 180


def backup_root() -> Path:
    # 备份放在数据目录旁边（发布包即 <发布目录>\备份），随台账一起搬迁
    return DATA_DIR.parent / BACKUP_DIRNAME


def _setting(name: str, default):
    try:
        import settings as _settings
        return _settings.load().get(name, default)
    except Exception:
        return default


def backup_enabled() -> bool:
    return bool(_setting("backup_enabled", False))


def backup_days(days=None) -> int:
    value = days if days is not None else _setting("backup_days", BACKUP_DEFAULT_DAYS)
    try:
        value = int(value)
    except (TypeError, ValueError):
        value = BACKUP_DEFAULT_DAYS
    return max(BACKUP_MIN_DAYS, min(BACKUP_MAX_DAYS, value))


def _backup_dates() -> list[Path]:
    root = backup_root()
    if not root.exists():
        return []
    items = [d for d in root.iterdir()
             if d.is_dir() and re.fullmatch(r"\d{4}-\d{2}-\d{2}", d.name)]
    return sorted(items, key=lambda p: p.name, reverse=True)


def _trim_backups(days: int) -> list[str]:
    removed: list[str] = []
    for old in _backup_dates()[days:]:
        try:
            shutil.rmtree(old)
            removed.append(old.name)
        except OSError:
            pass
    return removed


def _backup_l2_checks(names: list[str]) -> list[dict]:
    """每日备份后的 L2 全量校验（主队 2026-12-14 派发 q6）。

    复用 ``tools\\p3_equiv_db.compare_project``（同一份 ``normalize.py`` 与字段比对逻辑，
    不另写一套）；它内部按「归一化后零差异」才给 ``l2_pass_count`` +1，且同一项目
    同一自然日最多 +1（同日重复通过只记 run/last_at/last_passed），有差异只计 run、
    不计 pass，门槛口径不放宽。只在 ``sqlite_truth=on`` 且项目已有影子库时跑；
    任何异常只记账，绝不阻断备份本身。
    """
    results: list[dict] = []
    if shadow_db is None or not shadow_db.enabled():
        return results
    try:
        if str(APP_DIR) not in sys.path:
            sys.path.insert(0, str(APP_DIR))
        from tools import p3_equiv_db as _equiv        # noqa: PLC0415 - 可选模块延迟导入
    except Exception as exc:                            # noqa: BLE001
        return [{"project": "", "status": "error", "passed": False,
                 "compared": 0, "diffs": 0, "normalized": 0,
                 "error": f"L2 校验器不可用：{type(exc).__name__}: {exc}", "l2": {}}]
    for name in names:
        stamp = dt.datetime.now().isoformat(timespec="seconds")
        try:
            if not shadow_db.db_path(name, PROJECTS_DIR).exists():
                continue
            res = _equiv.compare_project(name, root=PROJECTS_DIR, record=True)
            summary = {
                "project": name,
                "status": str(res.get("status") or "error"),
                "passed": res.get("status") == "ok",
                "compared": int(res.get("compared") or 0),
                "diffs": len(res.get("diffs") or []),
                "normalized": sum((res.get("normalized_by_kind") or {}).values()),
                "error": str(res.get("error") or ""),
                "l2": res.get("l2") or {},
            }
            results.append(summary)
            entry = _SHADOW_STATE.setdefault(name, {})
            entry["l2"] = {"at": stamp, "passed": summary["passed"],
                           "status": summary["status"], "diffs": summary["diffs"],
                           "error": summary["error"]}
        except Exception as exc:                        # noqa: BLE001
            message = f"{type(exc).__name__}: {exc}"
            results.append({"project": name, "status": "error", "passed": False,
                            "compared": 0, "diffs": 0, "normalized": 0,
                            "error": message, "l2": {}})
            entry = _SHADOW_STATE.setdefault(name, {})
            entry["l2"] = {"at": stamp, "passed": False, "status": "error",
                           "diffs": 0, "error": message}
    return results


def run_daily_backup(force: bool = False, days=None) -> dict:
    """备份每个项目的导入模板到 备份/<日期>/<项目>/导入模板.xlsx，并按保留天数清理。"""
    if not _writer_busy():
        flush_pending_writes()
    days = backup_days(days)
    today = dt.date.today().isoformat()
    target = backup_root() / today
    done: list[str] = []
    skipped: list[str] = []
    errors: list[dict] = []
    names: list[str] = []
    for meta in _list_projects_blocking():
        name = str(meta.get("name") or "")
        if not name:
            continue
        names.append(name)
        out = target / safe_name(name) / BACKUP_FILE_NAME
        if out.exists() and not force:
            skipped.append(name)
            continue
        try:
            records = read_records(name)
            if not records:
                skipped.append(name)
                continue
            out.parent.mkdir(parents=True, exist_ok=True)
            export_records(name, out, records)
            (out.parent / BACKUP_INFO_NAME).write_text(
                json.dumps({"name": name, "date": today,
                            "records": len(records),
                            "backed_at": _iso_now()}, ensure_ascii=False, indent=2),
                encoding="utf-8")
            done.append(name)
        except Exception as exc:
            errors.append({"name": name, "error": str(exc)})
    removed = _trim_backups(days)
    l2_results = _backup_l2_checks(names)
    return {"date": today, "done": done, "skipped": skipped,
            "errors": errors, "removed": removed, "days": days,
            "l2": l2_results}


def list_backups() -> list[dict]:
    """列出备份：按日期倒序，每个日期下按项目列出文件。"""
    out: list[dict] = []
    for day_dir in _backup_dates():
        projects = []
        for pdir in sorted(day_dir.iterdir()):
            if not pdir.is_dir():
                continue
            f = pdir / BACKUP_FILE_NAME
            if not f.exists():
                continue
            name = pdir.name
            try:
                info = json.loads((pdir / BACKUP_INFO_NAME).read_text(encoding="utf-8"))
                name = str(info.get("name") or name)
            except (OSError, ValueError):
                pass
            try:
                size = f.stat().st_size
                stamp = dt.datetime.fromtimestamp(f.stat().st_mtime).strftime("%H:%M")
            except OSError:
                size, stamp = 0, ""
            projects.append({"folder": pdir.name, "name": name,
                             "size": size, "time": stamp})
        out.append({"date": day_dir.name, "dir": str(day_dir),
                    "projects": projects, "count": len(projects)})
    return out


def restore_backup(date: str, folder: str) -> dict:
    """把某天某项目的备份模板重新导入该项目（不删除已有日报，按日期合并）。"""
    if not _writer_busy():
        flush_pending_writes()
    base = backup_root() / str(date) / str(folder)
    src = base / BACKUP_FILE_NAME
    if not src.exists():
        raise FileNotFoundError(f"备份文件不存在：{src}")
    name = str(folder)
    try:
        name = str(json.loads((base / BACKUP_INFO_NAME).read_text(encoding="utf-8"))
                   .get("name") or folder)
    except (OSError, ValueError):
        pass
    created = False
    if not meta_path(name).exists():
        create_project(name, None, "", "")
        created = True
    parsed, warns = parse_import_file(src)
    sections = parse_import_sections(src)
    added, skipped = import_records(name, parsed, sections)
    invalidate_projects_cache()
    invalidate_records_cache(name)
    _stats_cache.pop(name, None)
    return {"name": name, "created": created, "added": added,
            "skipped": skipped, "warnings": warns}


def maybe_daily_backup(force: bool = False) -> dict | None:
    """开关打开且今天还没备份时执行一次；返回备份结果或 None。"""
    if not force and not backup_enabled():
        return None
    if not force and (backup_root() / dt.date.today().isoformat()).exists():
        return None
    return run_daily_backup(force=force)


def maybe_daily_backup_async() -> bool:
    """后台触发每日备份，避免卡住界面；返回是否真的启动了线程。"""
    if not backup_enabled():
        return False
    if (backup_root() / dt.date.today().isoformat()).exists():
        return False

    def _worker():
        try:
            run_daily_backup()
        except Exception:
            pass

    threading.Thread(target=_worker, name="daily-backup", daemon=True).start()
    return True
