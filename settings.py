# -*- coding: utf-8 -*-
"""用户偏好：主题、背景。"""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PATH = ROOT / "settings.json"

DEFAULTS = {
    "theme": "auto",       # auto / light / dark
    "background": "none",  # 已移除大肥鱼，保留字段兼容
    "backup_enabled": False,  # 每天自动备份各项目导入模板
    "backup_days": 10,        # 备份保留天数 1~180
    "phone_address": "",      # 「同步手机」上次用的地址（含端口）
    "phone_mode": "newer",    # newer / pc / app
    "phone_token": "",        # 只有勾了「记住本机口令」才落盘
    "phone_remember_token": False,
    "pc_sync_port": 8801,     # q16：PC 当同步主机的监听端口
    "sqlite_truth": "off",    # Phase B1 影子索引库开关：off / on / degraded
    "show_status_bar": False,  # q33：底部保存状态栏默认隐藏，仅本机设置
}

PHONE_MODES = ("newer", "pc", "app")
SQLITE_MODES = ("off", "on", "degraded")

BACKUP_MIN_DAYS = 1
BACKUP_MAX_DAYS = 180
BACKUP_DEFAULT_DAYS = 10


def _as_bool(value) -> bool:
    if isinstance(value, str):
        return value.strip().lower() in ("1", "true", "yes", "on", "是")
    return bool(value)


def _as_days(value) -> int:
    try:
        days = int(value)
    except (TypeError, ValueError):
        days = BACKUP_DEFAULT_DAYS
    return max(BACKUP_MIN_DAYS, min(BACKUP_MAX_DAYS, days))


def _as_port(value) -> int:
    try:
        port = int(value)
    except (TypeError, ValueError):
        return 8801
    return port if 1 <= port <= 65535 else 8801

LIGHT = {
    "BG": "#F3F5F9", "CARD": "#FFFFFF", "BORDER": "#D9E0EC",
    "TEXT": "#111827", "MUTED": "#4B5563", "ACCENT": "#2563EB",
    "ACCENT_DARK": "#1D4ED8", "SOFT": "#E8F0FE", "SOFT_BG": "#F8FAFD",
    "GREEN": "#15803D", "RED": "#B91C1C",
}
DARK = {
    "BG": "#111827", "CARD": "#1F2937", "BORDER": "#374151",
    "TEXT": "#F9FAFB", "MUTED": "#9CA3AF", "ACCENT": "#3B82F6",
    "ACCENT_DARK": "#93C5FD", "SOFT": "#374151", "SOFT_BG": "#273244",
    "GREEN": "#34D399", "RED": "#F87171",
}


def load() -> dict:
    data = dict(DEFAULTS)
    try:
        raw = json.loads(PATH.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            data.update({k: raw[k] for k in DEFAULTS if k in raw})
    except (OSError, ValueError):
        pass
    if data["theme"] not in ("auto", "light", "dark"):
        data["theme"] = "auto"
    data["background"] = "none"
    data["backup_enabled"] = _as_bool(data.get("backup_enabled"))
    data["backup_days"] = _as_days(data.get("backup_days"))
    data["phone_address"] = str(data.get("phone_address") or "")
    data["phone_mode"] = (data.get("phone_mode") if data.get("phone_mode") in PHONE_MODES
                          else "newer")
    data["phone_token"] = str(data.get("phone_token") or "")
    data["phone_remember_token"] = _as_bool(data.get("phone_remember_token"))
    data["pc_sync_port"] = _as_port(data.get("pc_sync_port"))
    data["sqlite_truth"] = (data.get("sqlite_truth")
                            if data.get("sqlite_truth") in SQLITE_MODES else "off")
    data["show_status_bar"] = _as_bool(data.get("show_status_bar"))
    return data


def save(data: dict) -> None:
    clean = dict(DEFAULTS)
    clean.update({k: data[k] for k in DEFAULTS if k in data})
    clean["backup_enabled"] = _as_bool(clean.get("backup_enabled"))
    clean["backup_days"] = _as_days(clean.get("backup_days"))
    clean["phone_address"] = str(clean.get("phone_address") or "")
    clean["phone_mode"] = (clean.get("phone_mode") if clean.get("phone_mode") in PHONE_MODES
                           else "newer")
    clean["phone_remember_token"] = _as_bool(clean.get("phone_remember_token"))
    clean["pc_sync_port"] = _as_port(clean.get("pc_sync_port"))
    clean["phone_token"] = (str(clean.get("phone_token") or "")
                            if clean["phone_remember_token"] else "")
    clean["sqlite_truth"] = (clean.get("sqlite_truth")
                             if clean.get("sqlite_truth") in SQLITE_MODES else "off")
    clean["show_status_bar"] = _as_bool(clean.get("show_status_bar"))
    PATH.write_text(json.dumps(clean, ensure_ascii=False, indent=2), encoding="utf-8")


def system_is_dark() -> bool:
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        return int(value) == 0
    except Exception:
        return False


def effective_theme(data: dict | None = None) -> str:
    data = data or load()
    if data["theme"] == "auto":
        return "dark" if system_is_dark() else "light"
    return data["theme"]


def palette(data: dict | None = None) -> dict:
    return DARK if effective_theme(data) == "dark" else LIGHT
