# -*- coding: utf-8 -*-
"""可复用界面控件：卡片、滚动区、自动增高文本框、出勤人员拖拽区、日历。"""
from __future__ import annotations

import calendar
import ctypes
import datetime as dt
import math
import sys
import time
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk


def _enable_dpi_awareness() -> None:
    """声明 DPI 感知，避免 Windows 位图拉伸导致文字发虚。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PER_MONITOR_DPI_AWARE
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


_enable_dpi_awareness()

SCALE = 1.0


def set_scale(value: float) -> None:
    global SCALE
    try:
        SCALE = max(1.0, float(value))
    except (TypeError, ValueError):
        SCALE = 1.0


def px(value):
    """把 96dpi 设计尺寸换算为当前 DPI 的像素。"""
    try:
        return max(0, int(round(float(value) * SCALE)))
    except (TypeError, ValueError):
        return value

# 配色（启动时按设置/系统深浅色选择）
import settings as _settings
_PAL = _settings.palette()
BG = _PAL["BG"]
CARD = _PAL["CARD"]
BORDER = _PAL["BORDER"]
TEXT = _PAL["TEXT"]
MUTED = _PAL["MUTED"]
ACCENT = _PAL["ACCENT"]
ACCENT_DARK = _PAL["ACCENT_DARK"]
SOFT = _PAL["SOFT"]
SOFT_BG = _PAL["SOFT_BG"]
GREEN = _PAL["GREEN"]
RED = _PAL["RED"]
FONT_FAMILY = "Microsoft YaHei UI"


def font(size: int = 10, bold: bool = False, family: str = FONT_FAMILY):
    return (family, size, "bold" if bold else "normal")


def fmt_date(value: dt.date) -> str:
    return value.strftime("%Y-%m-%d")


def center_window(win, width: int, height: int, parent=None) -> None:
    win.update_idletasks()
    if parent is not None and parent.winfo_exists():
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        x = px + max(0, (pw - width) // 2)
        y = py + max(0, (ph - height) // 2)
    else:
        x = (win.winfo_screenwidth() - width) // 2
        y = (win.winfo_screenheight() - height) // 3
    win.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")


class Card(tk.Frame):
    def __init__(self, master, **kw):
        kw.setdefault("bg", CARD)
        kw.setdefault("highlightbackground", BORDER)
        kw.setdefault("highlightthickness", 1)
        kw.setdefault("bd", 0)
        super().__init__(master, **kw)


def make_button(master, text, command, kind="primary", width=None, pady=None, padx=None):
    padx = px(18) if padx is None else padx
    pady = px(7) if pady is None else pady
    palette = {
        "primary": (ACCENT, "#FFFFFF", ACCENT_DARK),
        "secondary": ("#E3EAF6", TEXT, "#D3DDEF"),
        "ghost": (CARD, MUTED, "#F1F5F9"),
        "danger": ("#FDECEC", RED, "#FADADA"),
        "success": (GREEN, "#FFFFFF", "#166534"),
    }[kind]
    bg, fg, active = palette
    btn = tk.Button(
        master,
        text=text,
        command=command,
        font=font(10, bold=(kind in ("primary", "success"))),
        bg=bg,
        fg=fg,
        activebackground=active,
        activeforeground=fg,
        relief="flat",
        bd=0,
        padx=padx,
        pady=pady,
        cursor="hand2",
        highlightthickness=0,
    )
    if width:
        btn.configure(width=width)
    return btn


class ScrollFrame(tk.Frame):
    """带竖向滚动条的容器，内容放在 self.body。"""

    def __init__(self, master, bg=BG):
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vbar.pack(side="right", fill="y")
        self.body = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.body.bind("<Configure>", self._on_body)
        self.canvas.bind("<Configure>", self._on_canvas)
        self._scroll_job = None
        self.canvas.bind("<Enter>", self._bind_wheel)
        self.canvas.bind("<Leave>", self._unbind_wheel)

    def _on_body(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._sync_scrollbar()

    def _on_canvas(self, event):
        self.canvas.itemconfigure(self._win, width=event.width)
        self._sync_scrollbar()

    def _sync_scrollbar(self):
        if self._scroll_job is not None:
            return
        self._scroll_job = self.after_idle(self._apply_scrollbar)

    def _apply_scrollbar(self):
        self._scroll_job = None
        try:
            need = self.body.winfo_reqheight() > self.canvas.winfo_height() + 1
            if need and not self.vbar.winfo_ismapped():
                self.vbar.pack(side="right", fill="y")
            elif not need and self.vbar.winfo_ismapped():
                self.vbar.pack_forget()
        except tk.TclError:
            pass

    def _bind_wheel(self, _event=None):
        self.canvas.bind_all("<MouseWheel>", self._wheel)

    def _unbind_wheel(self, event=None):
        # 指针只是移进了 canvas 内的子控件（Tk 也会给 canvas 发 <Leave>）时不解绑，
        # 否则页面滚轮会随指针进入卡片而失效。
        if event is not None:
            try:
                w = self.winfo_containing(event.x_root, event.y_root)
            except (tk.TclError, AttributeError):
                w = None
            if w is not None and self._is_inside(w):
                return
        self.canvas.unbind_all("<MouseWheel>")

    def _is_inside(self, widget):
        """widget 是否就是本 ScrollFrame（canvas / body 或其子控件）。"""
        if widget is None:
            return False
        try:
            if widget in (self, self.canvas, self.body):
                return True
            return str(widget).startswith(str(self.body) + ".")
        except tk.TclError:
            return False

    def _is_nested_scrollable(self, widget):
        """widget（或其 body 内祖先）是否是自带滚轮的嵌套可滚动控件。

        嵌套 Text / Listbox / Treeview（内容超出可视区）或显式绑过
        <MouseWheel> 的子控件，滚轮归它自己，外层页面不抢。
        """
        w = widget
        while w is not None and w not in (self.body, self.canvas, self):
            try:
                if w.bind("<MouseWheel>"):
                    return True
                if isinstance(w, (tk.Text, tk.Listbox, ttk.Treeview)):
                    first, last = w.yview()
                    if first > 0.0 or last < 1.0:
                        return True
            except (tk.TclError, TypeError, ValueError):
                pass
            w = w.master
        return False

    def _wheel(self, event):
        if self.canvas.winfo_height() >= self.body.winfo_reqheight():
            return
        widget = getattr(event, "widget", None)
        if not self._is_inside(widget):
            try:
                widget = self.winfo_containing(event.x_root, event.y_root)
            except (tk.TclError, AttributeError):
                widget = None
        if not self._is_inside(widget) or self._is_nested_scrollable(widget):
            return
        delta = getattr(event, "delta", 0)
        if not delta:
            return
        steps = int(-delta / 120)
        if steps == 0:
            steps = -1 if delta > 0 else 1
        self.canvas.yview_scroll(steps, "units")


class AutoText(tk.Text):
    """按内容自动增高的多行输入框；一行约 35 个中文字符。"""

    def __init__(self, master, min_lines=3, chars_per_line=35, **kw):
        self._fnt = tkfont.Font(family=FONT_FAMILY, size=11)
        char_w = max(1, self._fnt.measure("中"))
        avg_w = max(1, self._fnt.measure("0"))
        width_chars = max(12, math.ceil(chars_per_line * char_w / avg_w))
        kw.setdefault("bg", CARD)
        kw.setdefault("fg", TEXT)
        kw.setdefault("insertbackground", TEXT)
        kw.setdefault("relief", "flat")
        kw.setdefault("bd", 0)
        kw.setdefault("highlightthickness", 1)
        kw.setdefault("highlightbackground", BORDER)
        kw.setdefault("highlightcolor", ACCENT)
        kw.setdefault("padx", px(10))
        kw.setdefault("pady", px(8))
        kw.setdefault("spacing1", px(2))
        kw.setdefault("spacing3", px(2))
        kw.setdefault("wrap", "char")
        super().__init__(
            master,
            height=min_lines,
            width=width_chars,
            font=self._fnt,
            **kw,
        )
        self.min_lines = min_lines
        self._job = None
        self.bind("<KeyRelease>", self._schedule, add="+")
        self.bind("<<Paste>>", self._schedule, add="+")
        self.bind("<Configure>", self._schedule, add="+")

    def _schedule(self, _event=None):
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
        self._job = self.after(25, self._fit)

    def _fit(self):
        self._job = None
        try:
            self.update_idletasks()
            res = self.count("1.0", "end-1c", "displaylines")
            breaks = int(res[0]) if isinstance(res, (tuple, list)) else int(res or 0)
            lines = max(self.min_lines, breaks + 1)
            if int(self.cget("height")) != lines:
                self.configure(height=lines)
        except (tk.TclError, TypeError, ValueError, IndexError):
            pass

    def set_text(self, value: str) -> None:
        self.delete("1.0", "end")
        if value:
            self.insert("1.0", value)
        self._schedule()

    def get_text(self) -> str:
        return self.get("1.0", "end-1c")


class AddMemberDialog(tk.Toplevel):
    def __init__(self, parent, existing: list[str], on_ok):
        super().__init__(parent)
        self.title("添加出勤人员")
        self.configure(bg=CARD)
        self.resizable(False, False)
        self.on_ok = on_ok
        self.existing = set(existing)

        body = tk.Frame(self, bg=CARD, padx=px(22), pady=px(18))
        body.pack(fill="both", expand=True)
        tk.Label(body, text="人员姓名", font=font(10), bg=CARD, fg=TEXT).pack(anchor="w")
        self.entry = tk.Entry(body, font=font(12), width=24, relief="flat",
                              highlightthickness=1, highlightbackground=BORDER,
                              highlightcolor=ACCENT)
        self.entry.pack(fill="x", pady=(px(6), px(4)), ipady=px(5))
        self.hint = tk.Label(body, text="添加后可在下方拖拽安排班次", font=font(9),
                             bg=CARD, fg=MUTED)
        self.hint.pack(anchor="w")
        self.err = tk.Label(body, text="", font=font(9), bg=CARD, fg=RED)
        self.err.pack(anchor="w", pady=(px(4), px(0)))

        btns = tk.Frame(body, bg=CARD)
        btns.pack(fill="x", pady=(px(14), px(0)))
        make_button(btns, "取消", self.destroy, kind="secondary",
                    padx=px(16), pady=px(6)).pack(side="right")
        make_button(btns, "确定添加", self._submit, kind="primary",
                    padx=px(16), pady=px(6)).pack(side="right", padx=(px(0), px(8)))

        self.bind("<Return>", lambda _e: self._submit())
        self.bind("<Escape>", lambda _e: self.destroy())
        center_window(self, px(320), px(205), parent)
        self.transient(parent)
        self.grab_set()
        self.entry.focus_set()

    def _submit(self):
        name = self.entry.get().strip()
        if not name:
            self.err.configure(text="请输入姓名")
            return
        if name in self.existing:
            self.err.configure(text="该人员已在列表中")
            return
        try:
            self.on_ok(name)
        except Exception as exc:  # 交给调用方决定提示方式
            self.err.configure(text=str(exc))
            return
        self.destroy()


class RemoveMemberDialog(tk.Toplevel):
    """从项目中删除人员，并提示会重算所有日报。"""

    def __init__(self, parent, members, on_ok):
        super().__init__(parent)
        self.title("删除出勤人员")
        self.configure(bg=CARD)
        self.resizable(False, False)
        self.on_ok = on_ok
        self.members = list(members)

        body = tk.Frame(self, bg=CARD, padx=px(22), pady=px(18))
        body.pack(fill="both", expand=True)
        tk.Label(body, text="选择要删除的人员", font=font(10, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        self.combo = ttk.Combobox(body, values=self.members, state="readonly",
                                  width=26, font=font(11))
        self.combo.pack(fill="x", pady=(px(8), px(6)))
        if self.members:
            self.combo.current(0)
        tk.Label(body, text="删除后，所有日报中的该人员都会移除，并重新计算人天。",
                 font=font(9), bg=CARD, fg=MUTED, wraplength=px(300),
                 justify="left").pack(anchor="w")
        self.err = tk.Label(body, text="", font=font(9), bg=CARD, fg=RED)
        self.err.pack(anchor="w", pady=(px(6), px(0)))

        btns = tk.Frame(body, bg=CARD)
        btns.pack(fill="x", pady=(px(12), px(0)))
        make_button(btns, "取消", self.destroy, kind="secondary",
                    padx=px(16), pady=px(6)).pack(side="right")
        make_button(btns, "删除", self._submit, kind="danger",
                    padx=px(16), pady=px(6)).pack(side="right", padx=(px(0), px(8)))

        self.bind("<Escape>", lambda _e: self.destroy())
        center_window(self, px(340), px(230), parent)
        self.transient(parent)
        self.grab_set()

    def _submit(self):
        name = self.combo.get().strip()
        if not name:
            self.err.configure(text="没有可删除的人员")
            return
        try:
            self.on_ok(name)
        except Exception as exc:
            self.err.configure(text=str(exc))
            return
        self.destroy()


class AttendancePicker(tk.Frame):
    """待选人员 + 可拖拽的班次行。"""

    def __init__(self, master, members, shift=True, readonly=False,
                 on_add=None, on_change=None, on_delete=None):
        super().__init__(master, bg=CARD)
        self.members = list(dict.fromkeys(members))
        self.readonly = readonly
        self.on_add = on_add
        self.on_change = on_change
        self.on_delete = on_delete
        self.shift_mode = bool(shift)
        self.assign = {"day": [], "night": []}
        self._zones: dict[str, tk.Widget] = {}
        self._drag = None
        self._layout_jobs: set[str] = set()
        self._build()

    # ---------------- 结构 ----------------
    def _build(self):
        for child in self.winfo_children():
            child.destroy()
        self._zones = {}

        head = tk.Frame(self, bg=CARD)
        head.pack(fill="x")
        tk.Label(head, text="待选人员", font=font(10, bold=True), bg=CARD, fg=TEXT).pack(side="left")
        self.pool_hint = tk.Label(head, text="", font=font(9), bg=CARD, fg=MUTED)
        self.pool_hint.pack(side="left", padx=(px(8), px(0)))
        # 添加/删除人员统一放在项目详情的「人员管理」页

        pool = tk.Frame(self, bg=SOFT_BG, highlightthickness=1,
                        highlightbackground=BORDER, height=px(54))
        pool.pack(fill="x", pady=(px(8), px(10)))
        pool.pack_propagate(False)
        self.pool_zone = pool
        self._zones["pool"] = pool
        pool.bind("<Configure>", lambda e, z=pool: self._layout_zone(z))

        rows = tk.Frame(self, bg=CARD)
        rows.pack(fill="x")
        rows.columnconfigure(1, weight=1)
        if self.shift_mode:
            self._add_target_row(rows, 0, "day", "白班出勤")
            self._add_target_row(rows, 1, "night", "夜班出勤")
        else:
            self._add_target_row(rows, 0, "day", "今日出勤")

        self._refresh()

    def _add_target_row(self, parent, row_index, key, label_text):
        label = tk.Label(parent, text=label_text, font=font(10), bg=CARD, fg=MUTED,
                         width=8, anchor="w")
        label.grid(row=row_index, column=0, sticky="w", pady=(px(0), px(8)))
        zone = tk.Frame(parent, bg=SOFT_BG, highlightthickness=1,
                        highlightbackground=BORDER, height=px(46))
        zone.grid(row=row_index, column=1, sticky="ew", pady=(px(0), px(8)))
        zone.pack_propagate(False)
        self._zones[key] = zone
        zone.bind("<Configure>", lambda e, z=zone: self._layout_zone(z))

    # ---------------- 数据 ----------------
    def set_readonly(self, readonly):
        readonly = bool(readonly)
        if self.readonly == readonly:
            return
        self.readonly = readonly
        self._refresh()

    def set_members(self, members):
        self.members = list(dict.fromkeys(members))
        for key in ("day", "night"):
            self.assign[key] = [m for m in self.assign[key] if m in self.members]
        self._build()

    def set_shift(self, shift: bool):
        shift = bool(shift)
        if shift == self.shift_mode:
            return
        if shift:
            self.assign["night"] = []
        else:
            self.assign["day"] = list(dict.fromkeys(self.assign["day"] + self.assign["night"]))
            self.assign["night"] = []
        self.shift_mode = shift
        self._build()

    def set_data(self, shift: bool, day_names, night_names):
        self.shift_mode = bool(shift)
        day = [m for m in (day_names or []) if m]
        night = [m for m in (night_names or []) if m]
        for person in list(day) + list(night):
            if person not in self.members:
                self.members.append(person)
        if not self.shift_mode:
            day = list(dict.fromkeys(day + night))
            night = []
        self.assign = {"day": day, "night": night}
        self._build()

    def get_data(self):
        day = list(self.assign["day"])
        night = list(self.assign["night"]) if self.shift_mode else []
        return self.shift_mode, day, night

    def headcount(self) -> int:
        return len(set(self.assign["day"]) | set(self.assign["night"]))

    # ---------------- 渲染 ----------------
    def _refresh(self):
        for key, zone in self._zones.items():
            for child in zone.winfo_children():
                child.destroy()

        used = set(self.assign["day"]) | set(self.assign["night"])
        pool_names = [m for m in self.members if m not in used]
        for name in pool_names:
            self._make_chip(self.pool_zone, name, "pool")
        for key in ("day", "night"):
            if key == "night" and not self.shift_mode:
                continue
            for name in self.assign[key]:
                self._make_chip(self._zones[key], name, key)

        self.pool_hint.configure(
            text=f"（{len(pool_names)} 人未安排，拖到下方班次行）" if not self.readonly
            else "（补写模式不可调整出勤人员）"
        )
        for zone in self._zones.values():
            self.after_idle(lambda z=zone: self._layout_zone(z))
        if self.on_change:
            self.on_change()

    def _make_chip(self, zone, name, source):
        chip = tk.Label(
            zone,
            text=name,
            font=font(10),
            bg=SOFT,
            fg=ACCENT_DARK if not self.readonly else MUTED,
            padx=px(10),
            pady=px(4),
            bd=0,
            cursor="hand2" if not self.readonly else "arrow",
        )
        chip._name = name
        chip._source = source
        if not self.readonly:
            chip.bind("<Button-1>", lambda e, c=chip: self._drag_start(e, c))
            chip.bind("<B1-Motion>", self._drag_move)
            chip.bind("<ButtonRelease-1>", self._drag_drop)
            chip.bind("<Double-Button-1>", lambda e, c=chip: self._quick_move(c))
            chip.bind("<Enter>", lambda e, c=chip: c.configure(bg="#D7E5FD"))
            chip.bind("<Leave>", lambda e, c=chip: c.configure(bg=SOFT))
        return chip

    def _layout_zone(self, zone):
        try:
            if not zone.winfo_exists():
                return
            chips = [w for w in zone.winfo_children() if isinstance(w, tk.Label)]
            zone.update_idletasks()
            width = zone.winfo_width()
        except tk.TclError:
            return
        if width <= 10:
            width = 560
        x, y, row_h = px(8), px(6), 0
        for chip in chips:
            w = chip.winfo_reqwidth()
            h = chip.winfo_reqheight()
            if x > px(8) and x + w > width - px(8):
                x, y = px(8), y + row_h + px(6)
                row_h = 0
            chip.place(x=x, y=y)
            x += w + px(6)
            row_h = max(row_h, h)
        need = max(px(46), y + row_h + px(8))
        if abs(zone.winfo_height() - need) > 1:
            zone.configure(height=need)

    # ---------------- 拖拽 ----------------
    def _drag_start(self, event, chip):
        if self.readonly:
            return
        self._drag = {
            "chip": chip,
            "name": chip._name,
            "source": chip._source,
            "dx": event.x_root - chip.winfo_rootx(),
            "dy": event.y_root - chip.winfo_rooty(),
            "start_x": event.x_root,
            "start_y": event.y_root,
            "moved": False,
        }
        chip.configure(bg=ACCENT, fg="#FFFFFF")

    def _move_chip(self, x_root, y_root):
        drag = self._drag
        if not drag:
            return
        chip = drag["chip"]
        top = self.winfo_toplevel()
        try:
            chip.place(in_=top, x=x_root - top.winfo_rootx() - drag["dx"],
                       y=y_root - top.winfo_rooty() - drag["dy"])
            chip.lift()
        except tk.TclError:
            pass

    def _drag_move(self, event):
        drag = self._drag
        if not drag:
            return
        if not drag["moved"]:
            dx = abs(event.x_root - drag["start_x"])
            dy = abs(event.y_root - drag["start_y"])
            if max(dx, dy) <= px(3):
                return
            drag["moved"] = True
        self._move_chip(event.x_root, event.y_root)

    def _drag_drop(self, event):
        drag = self._drag
        self._drag = None
        if not drag:
            return
        target = self._zone_at(event.x_root, event.y_root)
        if target is None:
            target = drag["source"]
        if target == drag["source"]:
            # 原地点击不重建控件，否则双击事件会被销毁的 chip 吃掉
            if drag.get("moved"):
                self._refresh()
            else:
                drag["chip"].configure(bg=SOFT,
                                       fg=MUTED if self.readonly else ACCENT_DARK)
            return
        self._assign(drag["name"], drag["source"], target)

    def _zone_at(self, x_root, y_root):
        for key, zone in self._zones.items():
            if not zone.winfo_ismapped():
                continue
            x, y = zone.winfo_rootx(), zone.winfo_rooty()
            if x <= x_root <= x + zone.winfo_width() and y <= y_root <= y + zone.winfo_height():
                return key
        return None

    def _assign(self, name, source, target):
        if target == "night" and not self.shift_mode:
            target = "day"
        if source != "pool":
            if name in self.assign[source]:
                self.assign[source].remove(name)
        if target in ("day", "night"):
            self.assign[target].append(name)
        # 去重
        for key in ("day", "night"):
            self.assign[key] = list(dict.fromkeys(self.assign[key]))
        used = set(self.assign["day"]) | set(self.assign["night"])
        if len(used) != len(self.assign["day"]) + len(self.assign["night"]):
            # 同一人只保留一处（优先保留掉入行）
            if target in ("day", "night"):
                other = "night" if target == "day" else "day"
                if name in self.assign[other]:
                    self.assign[other].remove(name)
        self._refresh()

    def _quick_move(self, chip):
        """双击循环：待选 → 白班 → 夜班 → 回收。"""
        if self.readonly:
            return
        self._drag = None
        name, source = chip._name, chip._source
        if source == "pool":
            target = "day"
        elif source == "day" and self.shift_mode:
            target = "night"
        else:
            target = "pool"
        self._assign(name, source, target)

    def _add_member(self):
        if self.readonly or not self.on_add:
            return
        AddMemberDialog(self, self.members, self._on_member_added)

    def _remove_member(self):
        if self.readonly or not self.on_delete or not self.members:
            return
        RemoveMemberDialog(self, self.members, self._on_member_removed)

    def _on_member_removed(self, name):
        self.on_delete(name)

    def _on_member_added(self, name):
        self.on_add(name)  # 由外层持久化并回传成员列表
        if name not in self.members:
            self.members.append(name)
        self._refresh()


class CalendarDialog(tk.Toplevel):
    """年月日选择；enabled 限定可选日期，双击直接选中。"""

    NAV_ANIM_MS = 150
    NAV_FRAME_MS = 16

    def __init__(self, parent, on_pick, initial=None, enabled=None,
                 title="选择日期", hint="", written=None, rest=None):
        super().__init__(parent)
        self.title(title)
        self.configure(bg=CARD)
        self.resizable(False, False)
        self.on_pick = on_pick
        self.enabled = set(enabled) if enabled is not None else None
        self.written_dates = set(written or ())
        self.rest_dates = set(rest or ())
        self.selected = initial or dt.date.today()
        self.view_year = self.selected.year
        self.view_month = self.selected.month
        self._parent = parent
        self._ready = False
        self._animating = False
        self._anim_job = None
        self._anim_start = 0.0
        self._anim_dir = 0
        self._day_states = []

        outer = tk.Frame(self, bg=CARD, padx=px(14), pady=px(12))
        outer.pack(fill="both", expand=True)

        header = tk.Frame(outer, bg=CARD)
        header.pack(fill="x")
        self.btn_prev_year = make_button(
            header, "«", lambda: self._go(-12), kind="ghost", padx=px(8), pady=px(2))
        self.btn_prev_year.pack(side="left")
        self.btn_prev_month = make_button(
            header, "‹", self._prev_month, kind="ghost", padx=px(10), pady=px(2))
        self.btn_prev_month.pack(side="left")
        self.title_label = tk.Label(header, text="", font=font(11, bold=True), bg=CARD, fg=TEXT)
        self.title_label.pack(side="left", expand=True)
        self.btn_next_year = make_button(
            header, "»", lambda: self._go(12), kind="ghost", padx=px(8), pady=px(2))
        self.btn_next_year.pack(side="right")
        self.btn_next_month = make_button(
            header, "›", self._next_month, kind="ghost", padx=px(10), pady=px(2))
        self.btn_next_month.pack(side="right")

        if hint:
            tk.Label(outer, text=hint, font=font(9), bg=CARD, fg=MUTED,
                     wraplength=px(300), justify="left").pack(fill="x", pady=(px(2), px(6)))

        body = tk.Frame(outer, bg=CARD)
        body.pack(fill="both", expand=True)
        self.cal_canvas = tk.Canvas(body, bg=CARD, highlightthickness=0,
                                    bd=0, height=px(180))
        self.cal_scroll = ttk.Scrollbar(body, orient="vertical",
                                        command=self.cal_canvas.yview)
        self.cal_canvas.configure(yscrollcommand=self.cal_scroll.set)
        self.cal_canvas.pack(side="left", fill="both", expand=True)
        self.cal_scroll.pack(side="right", fill="y")
        self.grid_frame = tk.Frame(self.cal_canvas, bg=CARD)
        self._cal_window = self.cal_canvas.create_window(
            (0, 0), window=self.grid_frame, anchor="nw")
        self.grid_frame.bind(
            "<Configure>",
            lambda _e: self.cal_canvas.configure(
                scrollregion=self.cal_canvas.bbox("all")))
        self.cal_canvas.bind("<Configure>", self._on_calendar_configure)
        self.cal_scroll.pack_forget()
        self._render()

        footer = tk.Frame(outer, bg=CARD)
        footer.pack(fill="x", pady=(px(8), px(0)))
        make_button(footer, "取消", self.destroy, kind="secondary", padx=px(12), pady=px(4)).pack(side="right")
        make_button(footer, "确定", self._confirm, kind="primary", padx=px(12), pady=px(4)).pack(side="right", padx=(px(0), px(6)))
        make_button(footer, "今天", self._today, kind="ghost", padx=px(10), pady=px(4)).pack(side="left")

        self.bind("<Escape>", lambda _e: self.destroy())
        self._ready = True
        self._fit_size()
        self.transient(parent)
        self.grab_set()

    def _prev_month(self):
        self._go(-1)

    def _next_month(self):
        self._go(1)

    # ------------------------------------------------------------ 边界与动画
    def _month_index(self):
        return self.view_year * 12 + (self.view_month - 1)

    def _bounds(self):
        """enabled 非空时返回可写月份区间 [最早月索引, 最晚月索引]；否则 None（不设界）。"""
        if not self.enabled:
            return None
        lo, hi = min(self.enabled), max(self.enabled)
        return lo.year * 12 + (lo.month - 1), hi.year * 12 + (hi.month - 1)

    def _month_in_bounds(self, idx):
        b = self._bounds()
        return b is None or b[0] <= idx <= b[1]

    def _apply_nav_state(self):
        """按边界与动画态刷新四个导航按钮的可用性。"""
        anim = self._animating
        idx = self._month_index()
        for btn, tgt in (
                (self.btn_prev_year, idx - 12),
                (self.btn_prev_month, idx - 1),
                (self.btn_next_month, idx + 1),
                (self.btn_next_year, idx + 12)):
            allowed = (not anim) and self._month_in_bounds(tgt)
            try:
                btn.configure(state="normal" if allowed else "disabled",
                              cursor="hand2" if allowed else "arrow",
                              disabledforeground="#C7CDD8")
            except tk.TclError:
                pass

    def _go(self, delta_months):
        """换月/换年唯一入口：校验边界 → 切到目标月 → 播放滑动过渡动画。"""
        if self._animating:
            return
        target = self._month_index() + delta_months
        if not self._month_in_bounds(target):
            return
        year, month0 = divmod(target, 12)
        self.view_year, self.view_month = year, month0 + 1
        self._animating = True
        self._render()
        self._start_anim(delta_months)

    def _start_anim(self, delta_months):
        self._anim_dir = -1 if delta_months < 0 else 1
        width = self.cal_canvas.winfo_width()
        if width <= 1:
            width = px(300)
        try:
            self.cal_canvas.coords(self._cal_window, self._anim_dir * width, 0)
        except tk.TclError:
            self._finish_anim()
            return
        self._anim_start = time.perf_counter()
        self._anim_width = width
        self._anim_job = self.after(self.NAV_FRAME_MS, self._anim_step)

    def _anim_step(self):
        self._anim_job = None
        try:
            if not self.winfo_exists():
                return
            elapsed_ms = (time.perf_counter() - self._anim_start) * 1000.0
            t = min(1.0, elapsed_ms / float(self.NAV_ANIM_MS))
            # ease-out：先快后慢，结尾稳定停在 0
            ease = 1.0 - (1.0 - t) * (1.0 - t)
            x = round(self._anim_dir * self._anim_width * (1.0 - ease))
            self.cal_canvas.coords(self._cal_window, x, 0)
            if t >= 1.0:
                self._finish_anim()
            else:
                self._anim_job = self.after(self.NAV_FRAME_MS, self._anim_step)
        except Exception:
            self._finish_anim()

    def _finish_anim(self):
        """动画收尾（含异常兜底）：一律跳到终态——坐标归零、按钮/日期格恢复可用。"""
        job, self._anim_job = self._anim_job, None
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        self._animating = False
        try:
            if not self.winfo_exists():
                return
            self.cal_canvas.coords(self._cal_window, 0, 0)
            for btn, ok in self._day_states:
                try:
                    btn.configure(state="normal" if ok else "disabled",
                                  cursor="hand2" if ok else "arrow")
                except tk.TclError:
                    pass
            self._apply_nav_state()
            self._sync_calendar_scroll()
        except Exception:
            pass

    def destroy(self):
        job, self._anim_job = self._anim_job, None
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        super().destroy()

    def _render(self):
        for child in self.grid_frame.winfo_children():
            child.destroy()
        self._day_states = []
        self.title_label.configure(text=f"{self.view_year}年{self.view_month}月")
        for col, name in enumerate(("一", "二", "三", "四", "五", "六", "日")):
            tk.Label(self.grid_frame, text=name, font=font(9), bg=CARD, fg=MUTED, width=4).grid(
                row=0, column=col, pady=(px(0), px(2))
            )
        cal = calendar.Calendar(firstweekday=0)
        weeks = cal.monthdayscalendar(self.view_year, self.view_month)
        today = dt.date.today()
        for r, week in enumerate(weeks, start=1):
            for c, day in enumerate(week):
                if day == 0:
                    continue
                date = dt.date(self.view_year, self.view_month, day)
                ok = self.enabled is None or date in self.enabled
                interactive = ok and not self._animating
                is_selected = date == self.selected
                is_today = date == today
                if not ok:
                    bg, fg = CARD, "#C7CDD8"
                elif is_selected:
                    bg, fg = ACCENT, "#FFFFFF"
                elif date in self.rest_dates:
                    bg, fg = "#DBEAFE", "#1D4ED8"
                elif date in self.written_dates:
                    bg, fg = "#FDEAD7", "#C2410C"
                elif self.enabled is not None:
                    bg, fg = "#DCFCE7", "#15803D"
                elif is_today:
                    bg, fg = SOFT, ACCENT_DARK
                else:
                    bg, fg = CARD, TEXT
                btn = tk.Button(
                    self.grid_frame,
                    text=str(day),
                    font=font(10, bold=(ok and (is_today or is_selected))),
                    bg=bg,
                    fg=fg,
                    activebackground="#DBEAFE",
                    activeforeground=TEXT,
                    relief="flat",
                    bd=0,
                    width=3,
                    pady=px(3),
                    cursor="hand2" if interactive else "arrow",
                    state="normal" if interactive else "disabled",
                    disabledforeground="#C7CDD8",
                    command=lambda d=date: self._select(d),
                )
                btn.grid(row=r, column=c, padx=px(1), pady=px(1))
                self._day_states.append((btn, ok))
                if ok:
                    btn.bind("<Double-Button-1>", lambda _e, d=date: self._pick(d))
        self._bind_calendar_wheel(self.grid_frame)
        self.after_idle(self._sync_calendar_scroll)
        self._apply_nav_state()

    def _bind_calendar_wheel(self, widget):
        widget.bind("<MouseWheel>", self._on_calendar_wheel)
        for child in widget.winfo_children():
            self._bind_calendar_wheel(child)

    def _on_calendar_wheel(self, event):
        if self._animating:
            return "break"
        if self.grid_frame.winfo_reqheight() > self.cal_canvas.winfo_height():
            self.cal_canvas.yview_scroll(int(-event.delta / 120), "units")
            return "break"

    def _sync_calendar_scroll(self):
        if not self.grid_frame.winfo_exists():
            return
        self.update_idletasks()
        height = max(1, self.grid_frame.winfo_reqheight())
        self.cal_canvas.configure(scrollregion=(0, 0, 1, height))
        self._toggle_calendar_scroll()

    def _on_calendar_configure(self, event):
        self.cal_canvas.itemconfigure(self._cal_window, width=event.width)
        self.after_idle(self._toggle_calendar_scroll)

    def _toggle_calendar_scroll(self):
        if not self.grid_frame.winfo_exists():
            return
        canvas_height = self.cal_canvas.winfo_height()
        if canvas_height <= 1:
            return
        height = max(1, self.grid_frame.winfo_reqheight())
        if height > canvas_height + 1:
            if not self.cal_scroll.winfo_ismapped():
                self.cal_scroll.pack(side="right", fill="y")
        else:
            self.cal_canvas.yview_moveto(0)
            if self.cal_scroll.winfo_ismapped():
                self.cal_scroll.pack_forget()
    def _fit_size(self):
        self.update_idletasks()
        # 正常屏幕下让日历网格完整显示；只有窗口被屏幕高度限制时才出现滚动条
        self.cal_canvas.configure(height=max(px(120), self.grid_frame.winfo_reqheight()))
        self.update_idletasks()
        width = max(px(320), self.winfo_reqwidth())
        weeks = len(calendar.Calendar(firstweekday=0).monthdayscalendar(
            self.view_year, self.view_month))
        # 始终按最多 6 周预留高度：切换月份时窗口不上下跳，确定按钮位置固定
        height = self.winfo_reqheight() + max(0, 6 - weeks) * px(36)
        max_height = max(px(360), self.winfo_screenheight() - px(80))
        height = min(height, max_height)
        center_window(self, width, height, self._parent)
        self.after_idle(self._sync_calendar_scroll)

    def _select(self, date):
        if self._animating:
            return
        self.selected = date
        self._render()

    def _pick(self, date):
        if self._animating:
            return
        if self.enabled is not None and date not in self.enabled:
            return
        cb = self.on_pick
        self.destroy()
        cb(date)

    def _confirm(self):
        self._pick(self.selected)

    def _today(self):
        today = dt.date.today()
        if self.enabled is not None and today not in self.enabled:
            return
        self._pick(today)


class HoverTooltip:
    """通用 Tk 悬停提示（q33）。

    鼠标悬停约 400ms 后出现，移出、点击、失焦或控件销毁时自动收起；
    限宽换行、不抢焦点、不阻塞操作。
    """

    def __init__(self, widget, text: str, delay: int = 400, wraplength: int = 320):
        self.widget = widget
        self.text = str(text)
        self.delay = max(0, int(delay))
        self.wraplength = wraplength
        self._after_id = None
        self._tip = None
        try:
            widget._hover_tooltip = self
        except Exception:
            pass
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")
        widget.bind("<FocusOut>", self._leave, add="+")
        widget.bind("<Destroy>", self._on_destroy, add="+")

    def _enter(self, _event=None):
        self._cancel_pending()
        try:
            self._after_id = self.widget.after(self.delay, self._show)
        except tk.TclError:
            self._after_id = None

    def _leave(self, _event=None):
        self._cancel_pending()
        self.hide()

    def _cancel_pending(self):
        if self._after_id:
            try:
                self.widget.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None

    def _show(self):
        self._after_id = None
        if self._tip is not None:
            return
        widget = self.widget
        try:
            if not widget.winfo_exists() or not widget.winfo_viewable():
                return
            tip = tk.Toplevel(widget)
            self._tip = tip
            tip.wm_overrideredirect(True)
            try:
                tip.attributes("-topmost", True)
            except tk.TclError:
                pass
            tk.Label(
                tip, text=self.text, font=font(9), bg="#FFF8E1", fg=TEXT,
                justify="left", wraplength=px(self.wraplength), relief="solid",
                bd=1, padx=px(8), pady=px(6),
            ).pack()
            tip.update_idletasks()
            x = widget.winfo_pointerx() + px(14)
            y = widget.winfo_pointery() + px(18)
            screen_w = tip.winfo_screenwidth()
            screen_h = tip.winfo_screenheight()
            req_w = tip.winfo_reqwidth()
            req_h = tip.winfo_reqheight()
            if x + req_w > screen_w:
                x = max(0, screen_w - req_w - px(8))
            if y + req_h > screen_h:
                y = max(0, widget.winfo_rooty() - req_h - px(8))
            tip.geometry(f"+{x}+{y}")
        except tk.TclError:
            self.hide()

    def hide(self):
        tip = self._tip
        self._tip = None
        if tip is not None:
            try:
                tip.destroy()
            except tk.TclError:
                pass

    def _on_destroy(self, event=None):
        if event is None or getattr(event, "widget", None) is self.widget:
            self._cancel_pending()
            self.hide()
