# -*- coding: utf-8 -*-
"""日报系统界面。"""
from __future__ import annotations

import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import core
import pc_sync_server
import phone_sync
import qr_encode
import settings
from version import __version__

ASSETS_ICON = core.ASSETS_DIR / "app.ico"

from widgets import (
    ACCENT, ACCENT_DARK, BG, BORDER, CARD, GREEN, MUTED, RED, SOFT, SOFT_BG, TEXT,
    AddMemberDialog, AttendancePicker, AutoText, CalendarDialog, Card, HoverTooltip,
    ScrollFrame, center_window, fmt_date, font, make_button, px, set_scale,
)


def _safe_focus(widget) -> None:
    """延迟到 idle 再聚焦时，控件可能已经被切页销毁：销毁了就安静跳过。

    不加判断的话，after_idle 里对已销毁控件 focus_set 会抛 TclError
    （bad window path name），在控制台刷一串红色堆栈，看着像程序出错。
    """
    try:
        if widget is not None and widget.winfo_exists():
            widget.focus_set()
    except tk.TclError:
        pass


TIPS = {
    "sync_phone_list": "作用：把手机上的日报拉下来与本机合并，可把合并结果推回手机。"
                       "警告：推回会覆盖手机上同一天的记录，且需要手机当前显示的 6 位口令。",
    "export_sync": "作用：把勾选项目的参数与日报打包成同步包，便于传给手机或另一台电脑。"
                   "警告：同步包会带走所选项目的数据，请确认勾选范围后再导出。",
    "import_sync": "作用：读取另一个同步包并合并到本机项目。"
                   "警告：合并会改动本机台账，导入前会自动备份，重要数据仍建议自行另存。",
    "import_direct": "作用：选择一个导入模板 Excel 文件新建项目。"
                     "警告：项目名称与现有项目冲突时可能被拒绝或产生混淆，请先确认名称。",
    "new_project": "作用：填写项目参数并生成「项目名称日报.xlsx」台账。"
                   "警告：项目名称决定台账文件名，创建后改名会同步重命名文件，请避免特殊字符。",
    "delete_project": "作用：删除该项目及其全部日报数据。"
                      "警告：会删除该项目台账与数据、不可恢复，建议先导出同步包备份。",
    "sync_phone_detail": "作用：只同步当前这个项目的日报到手机或从手机合并。"
                         "警告：合并后推回会覆盖手机上同一天的记录，操作前先确认项目与口令。",
    "entry_date": "作用：该项目还没有日报时，用它作为入场时间；有日报后自动取最早一条日报日期。"
                  "警告：已有日报时这里填的日期不会改变显示，只作为无日报时的兜底。",
    "contract_days": "作用：记录合同约定的总人天，用于和已用人天对照。"
                     "警告：只保存项目参数、不改台账文件；请填数字。",
    "dept_days": "作用：记录项目部对应给该项目的人天，用于投入使用对照。"
                 "警告：可留空、不能为负；只用于显示与同步包，不写进 Excel 台账。",
}


def _meta_line(meta: dict) -> str:
    parts = []
    if meta.get("lead"):
        parts.append(f"负责人：{meta['lead']}")
    if meta.get("contract_days") not in (None, ""):
        parts.append(f"合同人天：{meta['contract_days']}")
    if meta.get("dept_days") not in (None, ""):
        parts.append(f"项目部对应使用人天：{meta['dept_days']}")
    entry = core.effective_entry_date(meta)
    if entry:
        parts.append(f"入场时间：{entry}")
    return "　·　".join(parts) if parts else "未填写项目信息"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"每日工作日报 v{__version__}")
        self.configure(bg=BG)
        self.update_idletasks()
        dpi = float(self.winfo_fpixels("1i"))
        self.scale = max(1.0, dpi / 96.0)
        set_scale(self.scale)
        try:
            self.tk.call("tk", "scaling", dpi / 72.0)
        except tk.TclError:
            pass
        width = min(px(1080), int(self.winfo_screenwidth() * 0.95))
        height = min(px(820), int(self.winfo_screenheight() * 0.94))
        self.minsize(px(980), px(720))
        center_window(self, width, height)
        self._setup_style()
        try:
            icon = ASSETS_ICON
            if icon.exists():
                self.iconbitmap(default=str(icon))
        except tk.TclError:
            pass
        self.container = tk.Frame(self, bg=BG)
        self.container.pack(fill="both", expand=True)
        self._build_status_bar()
        self._current = None
        self._back_action = None
        self.current_project: str | None = None
        self.bind("<Escape>", self._on_escape)
        self.protocol("WM_DELETE_WINDOW", self.quit_app)
        for seq in ("<Control-q>", "<Control-Q>"):
            self.bind_all(seq, lambda _e=None: self.quit_app())
        self.show_main()
        # 每日自动备份（开关在系统详情，默认关闭）：后台线程跑，不阻塞界面
        self.after(1500, core.maybe_daily_backup_async)
        # 启动时把窗口带到前台（用户主动双击打开，避免被其他窗口挡住误以为没打开）
        self.after(120, self._bring_to_front)
        # 台账写盘状态条：常驻显示有没有未落盘的改动（v4.7）
        self.after(400, self._refresh_write_status)
        self.after(300, self._check_stale_writes)

    # ------------------------------------------------- 写盘状态条（v4.7）
    def _build_status_bar(self):
        """窗口底部常驻状态条：有没有未落盘的改动 + 写失败重试。"""
        bar = tk.Frame(self, bg=BG)
        self.status_bar = bar
        self._show_status_bar = bool(settings.load().get("show_status_bar"))
        self._status_bar_packed = False
        if self._show_status_bar:
            self._pack_status_bar()
        tk.Frame(bar, bg=BORDER, height=max(1, px(1))).pack(side="top", fill="x")
        inner = tk.Frame(bar, bg=BG)
        inner.pack(side="top", fill="x", padx=px(12), pady=px(4))
        self.write_status = tk.Label(inner, text="已全部保存", font=font(9), bg=BG, fg=MUTED,
                                     anchor="w")
        self.write_status.pack(side="left")
        self.write_retry = make_button(inner, "重试写入", self._retry_writes,
                                       kind="ghost", padx=px(8), pady=px(2))
        self.write_cancel = make_button(inner, "取消保存", self._cancel_writes,
                                        kind="ghost", padx=px(8), pady=px(2))
        self._status_state: dict = {}
        self._flushing = False
        self._quitting = False

    def _pack_status_bar(self):
        if not self._status_bar_packed:
            self.status_bar.pack(side="bottom", fill="x", before=self.container)
            self._status_bar_packed = True

    def _unpack_status_bar(self):
        if self._status_bar_packed:
            self.status_bar.pack_forget()
            self._status_bar_packed = False

    def _status_bar_needed(self, state: dict) -> bool:
        flush = state.get("flush") or {}
        return bool(self._show_status_bar or state.get("error_items")
                    or flush.get("active") or state.get("dirty") or state.get("writing"))

    def _apply_write_status(self, state: dict | None = None) -> dict:
        """按当前写盘状态更新状态条文案（只读内存，不碰磁盘）。返回状态快照。"""
        state = state or core.writer_state()
        self._status_state = state
        if self._status_bar_needed(state):
            self._pack_status_bar()
        else:
            self._unpack_status_bar()
        flush = state.get("flush") or {}
        error_items = state.get("error_items") or []
        dirty = bool(state.get("dirty")) or bool(state.get("writing"))
        active = bool(flush.get("active"))
        if active:
            total = max(1, int(flush.get("total") or 1))
            done = int(flush.get("done") or 0)
            current = str(flush.get("current") or "")
            step = min(done + 1, total)
            text = (f"正在保存 {current}…({step}/{total})" if current
                    else f"正在保存…({done}/{total})")
            self.write_status.configure(text=text, fg=ACCENT_DARK)
        elif error_items:
            first = error_items[0]
            self.write_status.configure(
                text=f"保存 {first.get('name', '')} 失败：{str(first.get('error', ''))[:80]}",
                fg=RED)
        elif flush.get("cancelled") and dirty:
            self.write_status.configure(
                text="已取消落盘 · 改动仍在内存，请稍后重试保存", fg=ACCENT_DARK)
        elif dirty:
            self.write_status.configure(text="有未落盘改动 · 正在写文件…", fg=ACCENT_DARK)
        else:
            self.write_status.configure(text="已全部保存", fg=GREEN)
        want_retry = bool(error_items) and not active
        if want_retry and not self.write_retry.winfo_manager():
            self.write_retry.pack(side="right")
        elif not want_retry and self.write_retry.winfo_manager():
            self.write_retry.pack_forget()
        want_cancel = active and self._flush_thread_alive()
        if want_cancel and not self.write_cancel.winfo_manager():
            self.write_cancel.pack(side="right", padx=(px(6), 0))
        elif not want_cancel and self.write_cancel.winfo_manager():
            self.write_cancel.pack_forget()
        return state

    def _flush_thread_alive(self) -> bool:
        thread = getattr(self, "_flush_worker", None)
        return bool(thread is not None and thread.is_alive())

    def _refresh_write_status(self):
        """每 350 毫秒轮询一次写盘状态；落盘进行中时加快到 120 毫秒。"""
        try:
            state = self._apply_write_status()
            conflicts = state.get("conflicts") or []
            if conflicts:
                self._ask_write_conflict(conflicts[0])
            interval = 120 if (state.get("flush") or {}).get("active") else 350
        except tk.TclError:
            return
        try:
            self.after(interval, self._refresh_write_status)
        except tk.TclError:
            pass

    def _flush_with_progress(self, name: str | None = None, reason: str = "保存",
                             cancelable: bool = True) -> bool:
        """落盘并等它完成，但期间事件循环仍在跑、状态条按项目粒度推进。

        要求（主队验收）：flush 全程状态条文本变化次数 ≥ 脏项目数；flush 期间界面
        不假死（定时器回调照常返回）；可取消，取消不丢内存里的改动。
        """
        if self._flushing:
            return False
        try:
            state = core.writer_state(name)
        except Exception:  # noqa: BLE001 - 状态查不到就当没脏数据
            return False
        if not (state.get("dirty") or state.get("writing")):
            return True
        done_flag = {"done": False}

        def work():
            try:
                core.flush_pending_writes(name, reason=reason)
            except Exception:  # noqa: BLE001 - 失败原因由状态条显示
                pass
            finally:
                done_flag["done"] = True

        self._flushing = True
        self._flush_worker = threading.Thread(target=work, name="ui-flush", daemon=True)
        self._flush_worker.start()
        try:
            while not done_flag["done"]:
                try:
                    self._apply_write_status()
                    self.update()          # 处理事件：窗口能重绘、定时器回调照常返回
                except tk.TclError:
                    break
                self._flush_worker.join(0.04)
        finally:
            self._flushing = False
        try:
            self._apply_write_status()
        except tk.TclError:
            pass
        try:
            return not core.writer_state(name).get("dirty")
        except Exception:  # noqa: BLE001
            return False

    def _cancel_writes(self):
        """取消正在进行的落盘：只停后面的项目，改动仍在内存里不丢。"""
        core.cancel_flush()
        try:
            self.write_status.configure(
                text="正在取消…（已写完的保留，其余留在内存）", fg=ACCENT_DARK)
        except tk.TclError:
            pass

    def _ask_write_conflict(self, conflict: dict):
        """落盘前发现台账被外部改过：让用户选「以我为准 / 重新加载」。"""
        name = str(conflict.get("name") or "")
        keep = messagebox.askyesno(
            "文件已被外部修改",
            f"「{name}」的台账在磁盘上被别的程序改过了（可能是另一台电脑、手机同步或"
            f"在资源管理器里手工改过）。\n\n"
            f"选「是」= 以我为准：用当前界面里的内容覆盖磁盘上的版本\n"
            f"选「否」= 重新加载：放弃尚未落盘的改动，读取磁盘上的版本",
            parent=self,
        )
        core.resolve_write_conflict(name, "mine" if keep else "reload")
        if not keep and self.current_project == name:
            self.show_project(name, flash="已重新加载磁盘上的版本")
        self._refresh_write_status()

    def _retry_writes(self):
        self.write_status.configure(text="正在重试写入…", fg=ACCENT_DARK)
        self.update_idletasks()
        try:
            self._flush_with_progress(reason="重试写入")
        except Exception as exc:  # noqa: BLE001 - 失败原因显示在状态条上
            self.write_status.configure(text=f"写入失败：{exc}", fg=RED)
            return
        self._refresh_write_status()

    def _check_stale_writes(self):
        """启动时发现上次没写完的残留临时文件：让用户选恢复还是丢弃。"""
        if "--smoke" in sys.argv or "--diag" in sys.argv:
            return
        try:
            leftovers = core.stale_write_files()
        except Exception:  # noqa: BLE001 - 检查失败不影响启动
            return
        if not leftovers:
            return
        names = "、".join(sorted({str(item["project"]) for item in leftovers}))
        recover = messagebox.askyesno(
            "上次写入未完成",
            f"发现 {len(leftovers)} 个没写完的临时文件（{names}）。\n\n"
            f"选「是」= 尽量用这份残留内容恢复台账\n"
            f"选「否」= 丢弃残留文件（台账保持上一次完整版本）",
            parent=self,
        )
        for item in leftovers:
            try:
                if recover:
                    core.recover_pending_write(item["path"])
                else:
                    core.discard_pending_write(item["path"])
            except Exception:  # noqa: BLE001 - 半截文件恢复不了就丢掉
                core.discard_pending_write(item["path"])
        self.show_main()

    def quit_app(self):
        """Ctrl+Q / 关窗：先带进度落盘；没落盘成功就不许静默退出。

        「取消保存」只中止落盘、改动留在内存，所以退出这里必须再拦一次，
        否则取消就成了静默丢数据的后门。
        """
        if self._quitting:
            return
        self._quitting = True
        try:
            state = core.writer_state()
            if state.get("dirty") or state.get("writing"):
                self._flush_with_progress(reason="退出前保存")
            state = core.writer_state()
            if not (state.get("dirty") or state.get("errors")):
                self._pc_sync_cleanup()
                return self.destroy()
            error_items = state.get("error_items") or []
            cancelled = bool((state.get("flush") or {}).get("cancelled"))
            head = ("已取消落盘，改动还在内存队列里" if cancelled
                    else "还有未落盘的改动")
            detail = ""
            if error_items:
                detail = f"\n\n上次写入失败：{str(error_items[0].get('error', ''))[:120]}"
            answer = messagebox.askyesnocancel(
                "还有未落盘的改动",
                f"{head}，没有写进台账文件。{detail}\n\n"
                f"选「是」= 立即保存后再退出\n"
                f"选「否」= 不保存直接退出（这次的改动会丢）\n"
                f"点「取消」= 留在程序里继续",
                parent=self,
            )
            if answer is None:
                return
            if answer:
                self._flush_with_progress(reason="退出前保存（重试）")
                state = core.writer_state()
                if state.get("dirty"):
                    if not messagebox.askyesno(
                            "仍然没有保存成功",
                            "还是没能写进台账文件，未落盘的改动会丢失。确定退出？",
                            parent=self):
                        return
        except Exception:  # noqa: BLE001 - 退出路径不能因为异常把窗口焊死
            pass
        finally:
            self._quitting = False
        self._pc_sync_cleanup()
        self.destroy()

    def _bring_to_front(self):
        try:
            self.deiconify()
            self.state("normal")
            self.lift()
            self.attributes("-topmost", True)
            self.update_idletasks()
            self.focus_force()
            self.after(500, lambda: self.attributes("-topmost", False))
            try:
                with (core.BASE_DIR / "_startup.log").open("a", encoding="utf-8") as f:
                    f.write(f"window={self.wm_geometry()} state={self.state()} "
                            f"viewable={self.winfo_viewable()}\n")
            except OSError:
                pass
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ 基础
    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TCombobox", fieldbackground=CARD, background=CARD,
                        foreground=TEXT, arrowcolor=TEXT, bordercolor=BORDER,
                        lightcolor=BORDER, darkcolor=BORDER, padding=6)
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", CARD), ("disabled", "#F3F5F9")],
            foreground=[("readonly", TEXT), ("disabled", MUTED)],
            selectbackground=[("readonly", CARD)],
            selectforeground=[("readonly", TEXT)],
        )
        style.configure("TRadiobutton", background=CARD, foreground=TEXT,
                        focuscolor=CARD)
        style.map("TRadiobutton", background=[("active", CARD)])
        style.configure("Vertical.TScrollbar", background="#D8DEE9",
                        troughcolor=BG, bordercolor=BG, arrowcolor=MUTED,
                        relief="flat")
        style.configure("TEntry", fieldbackground=CARD, bordercolor=BORDER,
                        lightcolor=BORDER, darkcolor=BORDER)

    def _on_escape(self, _event=None):
        callback = getattr(self, "_back_action", None)
        if callable(callback):
            callback()
            return "break"

    def _swap(self, screen: tk.Frame):
        self.title(f"每日工作日报 v{__version__}")
        if self._current is not None:
            self._current.destroy()
        self._current = screen
        screen.pack(fill="both", expand=True)

    def _header(self, parent, title: str, subtitle: str = "", back=None,
                right: tk.Widget | None = None) -> tk.Frame:
        bar = tk.Frame(parent, bg=BG)
        left = tk.Frame(bar, bg=BG)
        left.pack(side="left", fill="y")
        if back is not None:
            self._back_action = back
            make_button(left, "‹  返回", back, kind="ghost", padx=px(10), pady=px(4)).pack(
                side="left", padx=(px(0), px(10)))
        titles = tk.Frame(left, bg=BG)
        titles.pack(side="left")
        tk.Label(titles, text=title, font=font(17, bold=True), bg=BG, fg=TEXT).pack(anchor="w")
        if subtitle:
            tk.Label(titles, text=subtitle, font=font(9), bg=BG, fg=MUTED).pack(anchor="w")
        if right is not None:
            right.pack(side="right")
        return bar

    def _tip_icon(self, parent, tip: str, bg: str | None = None) -> tk.Label:
        """小号 ⓘ 提示图标，悬停显示作用与警告。"""
        icon = tk.Label(parent, text="ⓘ", font=font(9),
                        bg=bg or parent.cget("bg"), fg=MUTED, cursor="hand2")
        HoverTooltip(icon, tip)
        return icon

    def _tip_right_button(self, parent, button, tip: str, pad: int = 4,
                          padx=None, pady=None) -> None:
        """按钮靠右排列时，在按钮左侧补一个 ⓘ 图标并给两者都挂悬停提示。"""
        kwargs = {}
        if padx is not None:
            kwargs["padx"] = padx
        if pady is not None:
            kwargs["pady"] = pady
        button.pack(side="right", **kwargs)
        HoverTooltip(button, tip)
        self._tip_icon(parent, tip).pack(side="right", padx=(px(0), px(pad)))

    # ------------------------------------------------------------------ 主界面
    def show_system_detail(self):
        cfg = settings.load()
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "系统详情",
                              "制作人与版本更新记录、界面主题", back=self.show_main)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body

        info = Card(body)
        info.pack(fill="x")
        iin = tk.Frame(info, bg=CARD, padx=px(26), pady=px(18))
        iin.pack(fill="x")
        tk.Label(iin, text="制作人：shiyuluoqi", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(iin, text=f"当前版本：v{__version__}　·　正式版",
                 font=font(10), bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(4), px(0)))

        ch_card = Card(body)
        ch_card.pack(fill="x", pady=(px(12), px(0)))
        cin = tk.Frame(ch_card, bg=CARD, padx=px(22), pady=px(14))
        cin.pack(fill="x")
        tk.Label(cin, text="版本更新记录", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w", pady=(px(0), px(6)))
        changelog = ""
        try:
            changelog = (core.BASE_DIR / "CHANGELOG.md").read_text(encoding="utf-8")
        except OSError:
            changelog = "暂无更新记录"
        ch_box = tk.Frame(cin, bg=SOFT_BG)
        ch_box.pack(fill="x")
        txt = tk.Text(ch_box, height=16, font=font(9), bg=SOFT_BG, fg=TEXT,
                      relief="flat", bd=0, wrap="word", padx=px(10), pady=px(8))
        ch_vbar = ttk.Scrollbar(ch_box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=ch_vbar.set)
        txt.pack(side="left", fill="both", expand=True)
        ch_vbar.pack(side="right", fill="y")
        txt.insert("1.0", changelog)
        txt.configure(state="disabled")
        self.changelog_text = txt
        self.changelog_scrollbar = ch_vbar

        def _changelog_wheel(event):
            """框内滚轮只滚更新记录，不带动外层页面。"""
            delta = getattr(event, "delta", 0)
            if not delta:
                return "break"
            steps = int(-delta / 120)
            if steps == 0:
                steps = -1 if delta > 0 else 1
            txt.yview_scroll(steps, "units")
            return "break"

        def _changelog_key(event):
            """聚焦更新记录时 PageUp/PageDown/Home/End 可滚（只读不改内容）。"""
            if event.keysym == "Prior":
                txt.yview_scroll(-1, "pages")
            elif event.keysym == "Next":
                txt.yview_scroll(1, "pages")
            elif event.keysym == "Home":
                txt.yview_moveto(0.0)
            elif event.keysym == "End":
                txt.yview_moveto(1.0)
            else:
                return None
            return "break"

        for _w in (txt, ch_box, ch_vbar):
            _w.bind("<MouseWheel>", _changelog_wheel)
        for _seq in ("<Prior>", "<Next>", "<Home>", "<End>"):
            txt.bind(_seq, _changelog_key)

        theme_card = Card(body)
        theme_card.pack(fill="x", pady=(px(12), px(0)))
        tin = tk.Frame(theme_card, bg=CARD, padx=px(26), pady=px(18))
        tin.pack(fill="x")
        tk.Label(tin, text="界面主题", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        line1 = tk.Frame(tin, bg=CARD)
        line1.pack(fill="x", pady=(px(10), px(6)))
        tk.Label(line1, text="主题", font=font(10, bold=True), bg=CARD,
                 fg=TEXT, width=8, anchor="w").pack(side="left")
        theme_labels = {"auto": "跟随系统", "light": "浅色", "dark": "深色"}
        self.detail_theme = ttk.Combobox(
            line1, values=list(theme_labels.values()), state="readonly",
            width=14, font=font(10))
        self.detail_theme.set(theme_labels.get(cfg.get("theme"), "跟随系统"))
        self.detail_theme.pack(side="left")
        tk.Label(line1, text="跟随系统颜色时自动切换浅色/深色", font=font(9),
                 bg=CARD, fg=MUTED).pack(side="left", padx=(px(10), px(0)))
        self.detail_status_bar_var = tk.BooleanVar(value=bool(cfg.get("show_status_bar")))
        tk.Checkbutton(tin, text="显示底部保存状态栏（默认隐藏）",
                       variable=self.detail_status_bar_var, font=font(10),
                       bg=CARD, fg=TEXT, activebackground=CARD,
                       selectcolor=CARD, highlightthickness=0, bd=0).pack(
            anchor="w", pady=(px(8), px(0)))
        tk.Label(tin, text="隐藏后：保存中、未落盘或写入失败时仍会临时显示状态栏与重试按钮，"
                           "全部保存后自动收起。",
                 font=font(9), bg=CARD, fg=MUTED, justify="left",
                 wraplength=px(860)).pack(anchor="w", pady=(px(4), px(0)))

        actions = tk.Frame(tin, bg=CARD)
        actions.pack(fill="x", pady=(px(8), px(0)))
        make_button(actions, "保存设置", self._save_settings, kind="primary",
                    padx=px(18), pady=px(7)).pack(side="right")
        make_button(actions, "版本更新程序", self._open_updater, kind="secondary",
                    padx=px(14), pady=px(7)).pack(side="right", padx=(px(0), px(8)))
        tk.Label(actions, text="主题保存后重启程序生效", font=font(9),
                 bg=CARD, fg=MUTED).pack(side="left")

        bk_card = Card(body)
        bk_card.pack(fill="x", pady=(px(12), px(0)))
        bin_ = tk.Frame(bk_card, bg=CARD, padx=px(26), pady=px(18))
        bin_.pack(fill="x")
        tk.Label(bin_, text="同步与备份", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(bin_, text="每天备份一次各项目的导入模板，可在「导入同步包」页里查看与还原。",
                 font=font(9), bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(4), px(10)))
        self.backup_var = tk.BooleanVar(value=bool(cfg.get("backup_enabled")))
        tk.Checkbutton(bin_, text="每天自动备份（默认关闭）", variable=self.backup_var,
                       font=font(10), bg=CARD, fg=TEXT, activebackground=CARD,
                       selectcolor=CARD, highlightthickness=0, bd=0).pack(anchor="w")
        dline = tk.Frame(bin_, bg=CARD)
        dline.pack(fill="x", pady=(px(8), px(0)))
        tk.Label(dline, text="保留天数", font=font(10, bold=True), bg=CARD,
                 fg=TEXT, width=8, anchor="w").pack(side="left")
        self.backup_days_var = tk.StringVar(value=str(int(cfg.get("backup_days") or 10)))
        tk.Spinbox(dline, from_=core.BACKUP_MIN_DAYS, to=core.BACKUP_MAX_DAYS,
                   increment=1, textvariable=self.backup_days_var, width=6,
                   font=font(10), bg=CARD, fg=TEXT, relief="flat",
                   highlightthickness=1, highlightbackground=BORDER,
                   buttonbackground=CARD).pack(side="left")
        tk.Label(dline, text=f"天（默认 10，可设 1–{core.BACKUP_MAX_DAYS}）",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(10), px(0)))
        bline = tk.Frame(bin_, bg=CARD)
        bline.pack(fill="x", pady=(px(10), px(0)))
        make_button(bline, "立即备份一次", self._backup_now, kind="secondary",
                    padx=px(14), pady=px(7)).pack(side="left")
        make_button(bline, "打开备份目录", self._open_backup_dir, kind="ghost",
                    padx=px(12), pady=px(7)).pack(side="left", padx=(px(8), px(0)))
        tk.Label(bline, text="开关与天数点「保存设置」生效", font=font(9),
                 bg=CARD, fg=MUTED).pack(side="left", padx=(px(12), px(0)))

        idx_card = Card(body)
        idx_card.pack(fill="x", pady=(px(12), px(0)))
        iin = tk.Frame(idx_card, bg=CARD, padx=px(26), pady=px(18))
        iin.pack(fill="x")
        tk.Label(iin, text="数据索引库（影子库）", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        try:
            summary = core.shadow_summary()
            if not isinstance(summary, dict):
                summary = {}
        except Exception as exc:                      # 界面读不到状态时不能崩
            summary = {"error": f"{type(exc).__name__}: {exc}"}
        mode = str(summary.get("mode") or "off")
        mode_text = {"on": "已开启（保存时同步写入影子库）",
                     "degraded": "已降级（不写影子库）"}.get(mode, "未开启（默认）")
        lines = [f"开关状态：sqlite_truth={mode}　·　{mode_text}"]
        lw = summary.get("last_write") or {}
        if lw:
            if lw.get("ok"):
                lines.append(
                    f"最近一次影子写：成功 · {lw.get('at', '')}　"
                    f"项目 {lw.get('name', '')} · {lw.get('rows', '')} 条")
            else:
                lines.append(
                    f"最近一次影子写：失败 · {lw.get('at', '')}　"
                    f"项目 {lw.get('name', '')} · {lw.get('error', '')}")
        else:
            lines.append("最近一次影子写：暂无记录")
        lines.append(
            f"L2 校验：运行 {summary.get('l2_run_count', 0)} 次 / "
            f"归一化后零差异通过 {summary.get('l2_pass_count', 0)} 次 / "
            f"累计归一化 {summary.get('l2_normalized_total', 0)} 处")
        kinds = summary.get("l2_kinds") or {}
        if kinds:
            kind_labels = {"slash": "空值占位符 /", "rest_day": "休息日「休息」"}
            lines.append("　归一化类别：" + "；".join(
                f"{kind_labels.get(k, k)}×{v}" for k, v in sorted(kinds.items())))
        if summary.get("l2_last_at"):
            lines.append(
                f"　最近一次 L2：{summary.get('l2_last_at')} · "
                f"{'通过（零差异）' if summary.get('l2_last_passed') else '未通过'}")
        if summary.get("l2_alarm_projects"):
            lines.append(
                f"　漂移告警：{summary.get('l2_alarm_projects')} 个项目"
                "本次归一化次数超历史均值 2 倍")
        lines.append(
            f"含索引库的项目：{summary.get('projects_with_db', 0)} / "
            f"{summary.get('projects_total', 0)}")
        if not summary.get("available", False):
            lines.append("影子库模块不可用（库文件缺失），仅显示基础状态")
        if summary.get("error"):
            lines.append(f"读取异常：{summary['error']}")
        for index, line in enumerate(lines):
            if "失败" in line or "未通过" in line or "异常" in line:
                color = RED
            elif index == 0:
                color = TEXT
            else:
                color = MUTED
            tk.Label(iin, text=line, font=font(10 if index == 0 else 9),
                     bg=CARD, fg=color, anchor="w", justify="left",
                     wraplength=px(880)).pack(anchor="w",
                                              pady=(px(4 if index == 0 else 2), px(0)))
        tk.Label(iin, text="L2 在每日备份之后自动执行：归一化后零差异才计「通过」，"
                           "有差异只计运行次数、不计通过。",
                 font=font(9), bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(8), px(0)))

        self._swap(screen)

    def _open_updater(self):
        path = core.BASE_DIR / "更新程序" / "版本更新程序.pyw"
        if not path.exists():
            messagebox.showinfo("版本更新程序", "更新程序目录缺失，请重新解压发布包。")
            return
        try:
            subprocess.Popen([sys.executable, str(path)], cwd=str(core.BASE_DIR))
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    def _save_settings(self):
        theme_labels = {"跟随系统": "auto", "浅色": "light", "深色": "dark"}
        theme = theme_labels.get(self.detail_theme.get(), "auto")
        cfg = settings.load()
        cfg["theme"] = theme
        try:
            cfg["backup_days"] = int(float(str(self.backup_days_var.get()).strip()))
        except (AttributeError, TypeError, ValueError):
            cfg["backup_days"] = settings.BACKUP_DEFAULT_DAYS
        try:
            cfg["backup_enabled"] = bool(self.backup_var.get())
        except AttributeError:
            pass
        try:
            cfg["show_status_bar"] = bool(self.detail_status_bar_var.get())
        except AttributeError:
            pass
        settings.save(cfg)
        # q33：底部状态栏开关立即生效，不需要重启
        self._show_status_bar = bool(cfg.get("show_status_bar"))
        try:
            self._apply_write_status()
        except tk.TclError:
            pass
        if messagebox.askyesno(
                "保存成功",
                "设置已保存。底部状态栏开关已立即生效；主题需要重启程序生效。\n"
                "是否立即重启程序以应用主题？"):
            self._restart_app()
        else:
            messagebox.showinfo("已保存", "底部状态栏开关已生效；主题下次启动程序时生效。")

    def _restart_app(self):
        self.destroy()
        os.execl(sys.executable, sys.executable, *sys.argv)

    def show_main(self):
        self._back_action = None
        screen = tk.Frame(self.container, bg=BG)
        screen.pack(fill="both", expand=True)
        wrap = tk.Frame(screen, bg=BG, padx=px(54), pady=px(40))
        wrap.pack(fill="both", expand=True)

        top = tk.Frame(wrap, bg=BG)
        top.pack(fill="x")
        tk.Label(top, text="每日工作日报", font=font(26, bold=True), bg=BG, fg=TEXT).pack(anchor="w")
        tk.Label(top, text="项目台账 · 日报填写 · 补写与导入", font=font(11),
                 bg=BG, fg=MUTED).pack(anchor="w", pady=(px(6), px(0)))
        make_button(top, "系统详情", self.show_system_detail, kind="ghost",
                    padx=px(10), pady=px(5)).pack(side="right", anchor="n")

        projects = core.list_projects()
        storage_warn = core.storage_warning()
        if storage_warn:
            tk.Label(wrap, text="⚠  " + storage_warn, font=font(10), bg="#FDECEA",
                     fg=RED, padx=px(12), pady=px(8), anchor="w", justify="left",
                     wraplength=px(900)).pack(fill="x", pady=(px(12), px(0)))
        cards = tk.Frame(wrap, bg=BG)
        cards.pack(fill="x", pady=(px(30), px(0)))
        cards.columnconfigure(0, weight=1, uniform="c")
        cards.columnconfigure(1, weight=1, uniform="c")

        self._main_card(
            cards, 0, "新建项目日报",
            "录入项目名称、合同人天、入场时间与负责人，\n生成「项目名称+日报」的 Excel 台账文件。",
            "＋ 创建新项目", self.show_new_project,
        )
        self._main_card(
            cards, 1, "项目日报",
            f"当前共有 {len(projects)} 个项目。\n选择项目后可填写今日日报、补写历史日报或导入其他项目日报。",
            "打开项目列表", self.show_projects,
        )

        flow = Card(wrap)
        flow.pack(fill="x", pady=(px(18), px(0)))
        finner = tk.Frame(flow, bg=CARD, padx=px(30), pady=px(22))
        finner.pack(fill="both", expand=True)
        tk.Label(finner, text="使用流程", font=font(11, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        steps = [
            ("1", "创建项目", "填写名称、合同人天、入场时间与负责人，生成台账。"),
            ("2", "填写今日日报", "内容栏自动增高，出勤人员拖拽排班，人数自动统计。"),
            ("3", "补写与导入", "日历选择已填日期补写，其他项目日报一键导入。"),
        ]
        line = tk.Frame(finner, bg=CARD)
        line.pack(fill="x", pady=(px(14), px(0)))
        for i, (no, title, desc) in enumerate(steps):
            col = tk.Frame(line, bg=CARD)
            col.pack(side="left", fill="x", expand=True, padx=(px(0), px(18)) if i < 2 else 0)
            head = tk.Frame(col, bg=CARD)
            head.pack(anchor="w")
            tk.Label(head, text=no, font=font(9, bold=True), bg=SOFT, fg=ACCENT_DARK,
                     padx=px(7), pady=px(1)).pack(side="left")
            tk.Label(head, text=title, font=font(10, bold=True), bg=CARD,
                     fg=TEXT).pack(side="left", padx=(px(6), px(0)))
            tk.Label(col, text=desc, font=font(9), bg=CARD, fg=MUTED, justify="left",
                     wraplength=px(300)).pack(anchor="w", pady=(px(6), px(0)))

        tips = Card(wrap)
        tips.pack(fill="x", pady=(px(14), px(0)))
        tinner = tk.Frame(tips, bg=CARD, padx=px(30), pady=px(14))
        tinner.pack(fill="x")
        tk.Label(tinner, text="小提示", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        for tip in (
            "台账保存为「项目名称日报.xlsx」，可直接用 Excel 打开查看或打印。",
            "除日期外，每天默认沿用前一天内容；补写时出勤人员保持不变。",
            "拖到白班/夜班排班；双击姓名：待选→白班→夜班→回收。",
        ):
            tk.Label(tinner, text="·  " + tip, font=font(9), bg=CARD,
                     fg=MUTED).pack(anchor="w", pady=(px(4), px(0)))

        footer = tk.Frame(wrap, bg=BG)
        footer.pack(side="bottom", fill="x", pady=(px(26), px(0)))
        tk.Label(footer, text=f"v{__version__}　·　数据目录：{core.DATA_DIR}",
                 font=font(9), bg=BG, fg=MUTED).pack(side="left")
        tk.Label(footer, text="模板：项目日报导入模板.xlsx", font=font(9),
                 bg=BG, fg=MUTED).pack(side="right")

        self._swap(screen)

    def _main_card(self, parent, col, title, desc, btn_text, command):
        card = Card(parent, height=px(215))
        card.grid(row=0, column=col, sticky="ew",
                  padx=(px(0), px(12)) if col == 0 else (12, 0))
        card.grid_propagate(False)
        inner = tk.Frame(card, bg=CARD, padx=px(30), pady=px(26))
        inner.pack(fill="both", expand=True)

        mark = tk.Label(inner, text="01" if col == 0 else "02", font=font(10, bold=True),
                        bg=SOFT, fg=ACCENT_DARK, padx=px(10), pady=px(3))
        mark.pack(anchor="w")
        tk.Label(inner, text=title, font=font(16, bold=True), bg=CARD, fg=TEXT).pack(
            anchor="w", pady=(px(16), px(8)))
        desc_label = tk.Label(inner, text=desc, font=font(10), bg=CARD, fg=MUTED,
                              justify="left", wraplength=px(320))
        desc_label.pack(anchor="w")
        card.bind("<Configure>",
                  lambda e, lbl=desc_label: lbl.configure(
                      wraplength=max(px(220), e.width - px(80))))
        make_button(inner, btn_text, command, kind="primary",
                    padx=px(20), pady=px(9)).pack(anchor="w", pady=(px(24), px(0)))

    # ------------------------------------------------------------------ 直接导入项目
    def show_import_project(self):
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(
            screen, "直接导入项目",
            "选择导入模板 Excel，项目名称、合同人天、入场时间、负责人手工填写",
            back=self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(18), px(28)))
        card = Card(scroll.body)
        card.pack(fill="x", pady=(px(0), px(12)))
        inner = tk.Frame(card, bg=CARD, padx=px(30), pady=px(26))
        inner.pack(fill="x")

        tk.Label(inner, text="导入文件", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        file_line = tk.Frame(inner, bg=CARD)
        file_line.pack(fill="x", pady=(px(8), px(16)))
        self.ip_file_var = tk.StringVar()
        self.ip_path = ""
        file_entry = tk.Entry(file_line, textvariable=self.ip_file_var, font=font(10),
                              state="readonly", readonlybackground=SOFT_BG,
                              relief="flat", highlightthickness=1,
                              highlightbackground=BORDER)
        file_entry.pack(side="left", fill="x", expand=True, ipady=px(5))
        make_button(file_line, "选择文件", self._pick_import_file,
                    kind="secondary", padx=px(12), pady=px(4)).pack(
            side="left", padx=(px(8), px(0)))
        make_button(file_line, "下载模板", self._download_template,
                    kind="ghost", padx=px(10), pady=px(4)).pack(
            side="left", padx=(px(6), px(0)))

        self.ip_vars = {}
        fields = [
            ("name", "项目名称", "用于生成「项目名称日报.xlsx」", "entry"),
            ("days", "合同人天", "数字，例如 260", "entry"),
            ("entry_date", "入场时间", "格式 YYYY-MM-DD", "date"),
            ("lead", "负责人", "姓名", "entry"),
        ]
        for key, label, hint, kind in fields:
            row = tk.Frame(inner, bg=CARD)
            row.pack(fill="x", pady=(px(0), px(16)))
            tip_key = {"days": "contract_days", "entry_date": "entry_date"}.get(key)
            if tip_key:
                self._tip_icon(row, TIPS[tip_key]).pack(
                    side="left", anchor="n", pady=px(4))
            tk.Label(row, text=label, font=font(10, bold=True), bg=CARD, fg=TEXT,
                     width=10, anchor="w").pack(side="left", anchor="n", pady=px(4))
            holder = tk.Frame(row, bg=CARD)
            holder.pack(side="left", fill="x", expand=True)
            var = tk.StringVar()
            if key == "entry_date":
                var.set(fmt_date(dt.date.today()))
                line = tk.Frame(holder, bg=CARD)
                line.pack(fill="x")
                entry = tk.Entry(line, textvariable=var, font=font(11), width=16,
                                 relief="flat", highlightthickness=1,
                                 highlightbackground=BORDER, highlightcolor=ACCENT)
                entry.pack(side="left", ipady=px(5), ipadx=px(4))
                make_button(line, "选择日期", lambda v=var: self._pick_date(v),
                            kind="secondary", padx=px(10), pady=px(3)).pack(
                    side="left", padx=(px(8), px(0)))
            else:
                entry = tk.Entry(holder, textvariable=var, font=font(11), relief="flat",
                                 highlightthickness=1, highlightbackground=BORDER,
                                 highlightcolor=ACCENT, width=40 if key == "name" else 18)
                if key == "name":
                    entry.pack(fill="x", ipady=px(6), ipadx=px(4))
                    entry.focus_set()
                else:
                    entry.pack(side="left", ipady=px(6), ipadx=px(4))
            tk.Label(holder, text=hint, font=font(9), bg=CARD, fg=MUTED).pack(
                anchor="w", pady=(px(4), px(0)))
            self.ip_vars[key] = var

        actions = tk.Frame(inner, bg=CARD)
        actions.pack(fill="x", pady=(px(4), px(0)))
        self.ip_status = tk.Label(actions, text="还没有选择导入文件",
                                  font=font(9), bg=CARD, fg=MUTED,
                                  justify="left", wraplength=px(640))
        self.ip_status.pack(side="left")
        make_button(actions, "开始导入", self._do_import_project, kind="primary",
                    padx=px(22), pady=px(8)).pack(side="right")
        make_button(actions, "取消", self.show_projects, kind="secondary",
                    padx=px(16), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        self._swap(screen)

    def _pick_import_file(self):
        path = filedialog.askopenfilename(
            title="选择导入模板",
            filetypes=[("Excel 导入模板", "*.xlsx")])
        if not path:
            return
        try:
            parsed, warnings = core.parse_import_file(path)
            sections = core.parse_import_sections(path)
        except Exception as exc:
            self.ip_path = ""
            self.ip_file_var.set("")
            self.ip_status.configure(text=str(exc), fg=RED)
            return
        self.ip_path = path
        self.ip_file_var.set(Path(path).name)
        text = (f"已选择：{Path(path).name}，{len(parsed)} 条日报"
                f"（{fmt_date(parsed[0]['date'])} ~ {fmt_date(parsed[-1]['date'])}）")
        if sections.get("stages"):
            text += f"；阶段汇总 {len(sections['stages'])} 个阶段"
        if sections.get("business"):
            text += f"；业务完成情况 {len(sections['business'])} 行"
        if warnings:
            text += f"；{len(warnings)} 条警告"
        self.ip_status.configure(text=text, fg=ACCENT_DARK)

    def _do_import_project(self):
        name = self.ip_vars["name"].get().strip()
        if not name:
            self.ip_status.configure(text="请填写项目名称", fg=RED)
            return
        if not self.ip_path:
            self.ip_status.configure(text="请先选择导入文件", fg=RED)
            return
        try:
            meta = core.create_project(
                name,
                self.ip_vars["days"].get().strip(),
                self.ip_vars["entry_date"].get().strip(),
                self.ip_vars["lead"].get().strip(),
            )
        except Exception as exc:
            self.ip_status.configure(text=str(exc), fg=RED)
            return
        try:
            parsed, warnings = core.parse_import_file(self.ip_path)
            sections = core.parse_import_sections(self.ip_path)
            added, skipped = core.import_records(meta["name"], parsed, sections)
        except Exception as exc:
            try:
                core.delete_project(meta["name"])
            except Exception:
                pass
            self.ip_status.configure(text=f"导入失败：{exc}", fg=RED)
            return
        text = f"已导入「{meta['name']}」：新增 {added} 条日报"
        if skipped:
            text += f"，跳过重复 {skipped} 条"
        if warnings:
            text += f"，{len(warnings)} 条警告"
        self.show_project(meta["name"], flash=text)

    # ------------------------------------------------------------------ 新建项目
    def show_new_project(self):
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "新建项目日报", "创建后会生成 Excel 台账并出现在项目列表中",
                              back=self.show_main)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(18), px(30)))
        card = Card(scroll.body)
        card.pack(fill="x", pady=(px(0), px(12)))
        inner = tk.Frame(card, bg=CARD, padx=px(30), pady=px(26))
        inner.pack(fill="x")

        self.np_vars = {}
        self.np_entries = []
        fields = [
            ("name", "项目名称", "用于文件名，生成「项目名称日报.xlsx」", "entry"),
            ("days", "合同人天", "数字，例如 120", "entry"),
            ("entry_date", "入场时间", "格式 YYYY-MM-DD", "date"),
            ("lead", "负责人", "姓名", "entry"),
        ]
        for key, label, hint, kind in fields:
            row = tk.Frame(inner, bg=CARD)
            row.pack(fill="x", pady=(px(0), px(16)))
            tip_key = {"days": "contract_days", "entry_date": "entry_date"}.get(key)
            if tip_key:
                self._tip_icon(row, TIPS[tip_key]).pack(
                    side="left", anchor="n", pady=px(4))
            tk.Label(row, text=label, font=font(10, bold=True), bg=CARD, fg=TEXT,
                     width=10, anchor="w").pack(side="left", anchor="n", pady=px(4))
            holder = tk.Frame(row, bg=CARD)
            holder.pack(side="left", fill="x", expand=True)
            var = tk.StringVar()
            if kind == "date":
                var.set(fmt_date(dt.date.today()))
                line = tk.Frame(holder, bg=CARD)
                line.pack(fill="x")
                entry = tk.Entry(line, textvariable=var, font=font(11), width=16,
                                 relief="flat", highlightthickness=1,
                                 highlightbackground=BORDER, highlightcolor=ACCENT)
                entry.pack(side="left", ipady=px(5), ipadx=px(4))
                make_button(line, "选择日期", lambda v=var: self._pick_date(v),
                            kind="secondary", padx=px(10), pady=px(3)).pack(side="left", padx=(px(8), px(0)))
            else:
                entry = tk.Entry(holder, textvariable=var, font=font(11), relief="flat",
                                 highlightthickness=1, highlightbackground=BORDER,
                                 highlightcolor=ACCENT, width=40 if key == "name" else 18)
                if key == "name":
                    entry.pack(fill="x", ipady=px(6), ipadx=px(4))
                else:
                    entry.pack(side="left", ipady=px(6), ipadx=px(4))
                if key == "name":
                    entry.focus_set()
            self.np_entries.append(entry)
            tk.Label(holder, text=hint, font=font(9), bg=CARD, fg=MUTED).pack(
                anchor="w", pady=(px(4), px(0)))
            self.np_vars[key] = var

        actions = tk.Frame(inner, bg=CARD)
        actions.pack(fill="x", pady=(px(4), px(0)))
        self.np_status = tk.Label(actions, text="", font=font(9), bg=CARD, fg=RED)
        self.np_status.pack(side="left")
        make_button(actions, "创建项目", self._do_create_project, kind="primary",
                    padx=px(22), pady=px(8)).pack(side="right")
        make_button(actions, "取消", self.show_main, kind="secondary",
                    padx=px(16), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        tip = tk.Label(scroll.body,
                       text="提示：新项目台账只保留表头，第一天填写时各栏为空；之后每日默认沿用前一天内容。",
                       font=font(9), bg=BG, fg=MUTED, justify="left")
        tip.pack(anchor="w")

        self._swap(screen)
        for ent in self.np_entries:
            ent.bind("<Return>", lambda _e: self._do_create_project())
        self.after_idle(lambda: _safe_focus(self.np_entries[0]))

    def _do_create_project(self):
        name = self.np_vars["name"].get().strip()
        try:
            meta = core.create_project(
                name,
                self.np_vars["days"].get().strip(),
                self.np_vars["entry_date"].get().strip(),
                self.np_vars["lead"].get().strip(),
            )
        except Exception as exc:
            self.np_status.configure(text=str(exc))
            return
        self.show_projects(flash=f"已创建项目「{meta['name']}」，台账已生成：{core.excel_path(meta['name']).name}")

    # ------------------------------------------------------------------ 项目列表
    def show_projects(self, flash: str = ""):
        # 离开项目详情：先把该项目的待落盘改动写下去（v4.7）
        current = getattr(self, "current_project", None)
        if current:
            try:
                self._flush_with_progress(current, reason=f"保存 {current}")
            except Exception:  # noqa: BLE001 - 写失败由状态条提示，不挡返回
                pass
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "项目日报", "选择项目进入日报功能", back=self.show_main,
                              right=None)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))
        btn = make_button(header, "＋ 新建项目", self.show_new_project, kind="primary",
                          padx=px(14), pady=px(6))
        self._tip_right_button(header, btn, TIPS["new_project"])
        btn = make_button(header, "直接导入", self.show_import_project, kind="secondary",
                          padx=px(14), pady=px(6))
        self._tip_right_button(header, btn, TIPS["import_direct"], padx=(px(0), px(8)))
        btn = make_button(header, "导入同步包", self.show_sync, kind="secondary",
                          padx=px(14), pady=px(6))
        self._tip_right_button(header, btn, TIPS["import_sync"], padx=(px(0), px(8)))
        btn = make_button(header, "导出同步包", self.show_export_sync, kind="secondary",
                          padx=px(14), pady=px(6))
        self._tip_right_button(header, btn, TIPS["export_sync"], padx=(px(0), px(8)))
        btn = make_button(header, "同步手机", lambda: self.show_phone_sync(""),
                          kind="secondary", padx=px(14), pady=px(6))
        self._tip_right_button(header, btn, TIPS["sync_phone_list"], padx=(px(0), px(8)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body

        if flash:
            tk.Label(body, text="✓  " + flash, font=font(10), bg="#E9F7EF",
                     fg=GREEN, padx=px(12), pady=px(8), anchor="w").pack(fill="x", pady=(px(0), px(12)))

        projects = core.list_projects()
        storage_warn = core.storage_warning()
        if storage_warn:
            tk.Label(body, text="⚠  " + storage_warn, font=font(10), bg="#FDECEA",
                     fg=RED, padx=px(12), pady=px(8), anchor="w", justify="left",
                     wraplength=px(900)).pack(fill="x", pady=(px(0), px(12)))
        if not projects:
            empty = Card(body)
            empty.pack(fill="x")
            inner = tk.Frame(empty, bg=CARD, padx=px(30), pady=px(46))
            inner.pack(fill="x")
            tk.Label(inner, text="还没有项目", font=font(13, bold=True),
                     bg=CARD, fg=TEXT).pack()
            tk.Label(inner, text="先创建一个新项目日报，生成台账后即可每日填写。",
                     font=font(10), bg=CARD, fg=MUTED).pack(pady=(px(8), px(16)))
            make_button(inner, "创建第一个项目", self.show_new_project,
                        kind="primary", padx=px(18), pady=px(8)).pack()
        else:
            for meta in projects:
                self._project_row(body, meta)

        self._swap(screen)

    def _project_row(self, parent, meta):
        name = meta["name"]
        card = Card(parent)
        card.pack(fill="x", pady=(px(0), px(10)))
        inner = tk.Frame(card, bg=CARD, padx=px(22), pady=px(16))
        inner.pack(fill="x")

        left = tk.Frame(inner, bg=CARD)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=name, font=font(13, bold=True), bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(left, text=_meta_line(meta), font=font(9), bg=CARD, fg=MUTED).pack(
            anchor="w", pady=(px(4), px(0)))

        stats_note = ""
        try:
            stats = core.project_stats(name)
            count = stats.get("record_count", 0)
            used_days = stats.get("used_person_days", 0)
            if stats.get("stats_unavailable"):
                stats_note = stats.get("stats_error") or "统计源不可达，数字为上次结果"
        except Exception as exc:
            count = 0
            used_days = 0
            stats_note = f"统计读取失败：{exc}"
        if stats_note:
            tk.Label(left, text="⚠ " + stats_note, font=font(9), bg=CARD,
                     fg=RED, anchor="w", justify="left",
                     wraplength=px(340)).pack(anchor="w", pady=(px(4), px(0)))
        stat = tk.Frame(inner, bg=CARD)
        stat.pack(side="right", padx=(px(12), px(16)))
        stat.columnconfigure(0, minsize=px(52))
        stat.columnconfigure(1, minsize=px(64))
        tk.Label(stat, text="已填写", font=font(10, bold=True),
                 bg=CARD, fg=ACCENT_DARK, anchor="e").grid(
            row=0, column=0, sticky="e")
        tk.Label(stat, text=f"{count} 天", font=font(10, bold=True),
                 bg=CARD, fg=ACCENT_DARK, anchor="e").grid(
            row=0, column=1, sticky="e")

        delete_btn = make_button(inner, "删除", lambda: self._delete_project(name),
                                 kind="danger", width=5, padx=px(10), pady=px(6))
        self._tip_right_button(inner, delete_btn, TIPS["delete_project"],
                               padx=(px(8), px(0)))
        btn = make_button(inner, "进入  ›", lambda: self.show_project(name),
                          kind="secondary", width=7, padx=px(14), pady=px(6))
        btn.pack(side="right")
        make_button(inner, "编辑", lambda: self.show_edit_project(name),
                    kind="ghost", width=5, padx=px(10), pady=px(6)).pack(
            side="right", padx=(px(8), px(0)))
        used = tk.Frame(inner, bg=CARD)
        used.pack(side="right", padx=(px(12), px(8)))
        tk.Label(used, text=f"已用人天 {used_days}", font=font(10, bold=True),
                 bg=CARD, fg=ACCENT_DARK, width=11, anchor="e").pack(anchor="e")
        for widget in (card, inner, left):
            widget.bind("<Double-Button-1>", lambda _e, n=name: self.show_project(n))
        card.configure(cursor="hand2")
        return None

    # ------------------------------------------------------------------ 同步包
    def show_export_sync(self, flash: str = ""):
        """选择项目后导出同步包：没勾选的项目不会进入同步包。"""
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(
            screen, "导出同步包",
            "勾选需要同步的项目；没勾选的项目不会进入同步包",
            back=self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))
        make_button(header, "开始导出", self._do_export_sync, kind="primary",
                    padx=px(14), pady=px(6)).pack(side="right")

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body
        if flash:
            tk.Label(body, text="✓  " + flash, font=font(10), bg="#E9F7EF",
                     fg=GREEN, padx=px(12), pady=px(8), anchor="w").pack(
                fill="x", pady=(px(0), px(12)))

        projects = core.list_projects()
        self.export_pick: dict[str, tk.BooleanVar] = {}
        self.export_counts: dict[str, int] = {}

        card = Card(body)
        card.pack(fill="x")
        inn = tk.Frame(card, bg=CARD, padx=px(24), pady=px(16))
        inn.pack(fill="x")
        tk.Label(inn, text="选择要同步的项目", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(inn, text="同步包会带走所选项目的参数（负责人、入场时间、合同人天、"
                           "阶段、人员与在职状态）和各项目日报；这些参数只存在同步包里，"
                           "不会写进 Excel 台账。",
                 font=font(9), bg=CARD, fg=MUTED, justify="left",
                 wraplength=px(880)).pack(anchor="w", pady=(px(4), px(10)))
        bar = tk.Frame(inn, bg=CARD)
        bar.pack(fill="x")
        make_button(bar, "全选", lambda: self._export_pick_all(True), kind="ghost",
                    width=5, padx=px(10), pady=px(5)).pack(side="left")
        make_button(bar, "全不选", lambda: self._export_pick_all(False), kind="ghost",
                    width=6, padx=px(10), pady=px(5)).pack(side="left", padx=(px(8), px(0)))
        make_button(bar, "只选有日报的", self._export_pick_with_records, kind="ghost",
                    width=11, padx=px(10), pady=px(5)).pack(side="left", padx=(px(8), px(0)))
        self.export_count = tk.Label(bar, text="", font=font(10, bold=True),
                                     bg=CARD, fg=ACCENT_DARK, anchor="e")
        self.export_count.pack(side="right")

        if not projects:
            empty = Card(body)
            empty.pack(fill="x", pady=(px(12), px(0)))
            ein = tk.Frame(empty, bg=CARD, padx=px(30), pady=px(38))
            ein.pack(fill="x")
            tk.Label(ein, text="还没有项目", font=font(13, bold=True),
                     bg=CARD, fg=TEXT).pack()
            tk.Label(ein, text="先创建项目并填写日报，再导出同步包。",
                     font=font(10), bg=CARD, fg=MUTED).pack(pady=(px(8), px(14)))
            make_button(ein, "去新建项目", self.show_new_project,
                        kind="primary", padx=px(18), pady=px(8)).pack()
        else:
            for meta in projects:
                self._export_pick_row(body, meta)
        self._export_pick_update_count()
        self._swap(screen)

    def _export_pick_row(self, parent, meta):
        name = meta["name"]
        card = Card(parent)
        card.pack(fill="x", pady=(px(10), px(0)))
        inner = tk.Frame(card, bg=CARD, padx=px(20), pady=px(14))
        inner.pack(fill="x")
        var = tk.BooleanVar(value=True)
        self.export_pick[name] = var
        try:
            count = core.project_stats(name).get("record_count", 0)
        except Exception:
            count = 0
        self.export_counts[name] = count

        left = tk.Frame(inner, bg=CARD)
        left.pack(side="left", fill="x", expand=True)
        title = tk.Checkbutton(left, text=name, variable=var, font=font(12, bold=True),
                               bg=CARD, fg=TEXT, activebackground=CARD,
                               activeforeground=TEXT, selectcolor=CARD,
                               highlightthickness=0, bd=0, anchor="w", cursor="hand2",
                               padx=px(2), pady=px(1))
        title.pack(anchor="w")
        tk.Label(left, text=_meta_line(meta), font=font(9), bg=CARD, fg=MUTED).pack(
            anchor="w", padx=(px(24), px(0)), pady=(px(2), px(0)))
        right = tk.Frame(inner, bg=CARD)
        right.pack(side="right", padx=(px(12), px(16)))
        state = tk.Label(right, text="", font=font(9, bold=True), bg=CARD, fg=GREEN)
        state.pack(anchor="e")
        tk.Label(right, text=f"已填写 {count} 天", font=font(10, bold=True),
                 bg=CARD, fg=ACCENT_DARK, width=11, anchor="e").pack(
            anchor="e", pady=(px(2), px(0)))

        def _refresh(*_a):
            picked = bool(var.get())
            state.configure(text="✓ 将同步" if picked else "不加入同步包",
                            fg=GREEN if picked else MUTED)
            title.configure(fg=TEXT if picked else MUTED)
            self._export_pick_update_count()

        var.trace_add("write", _refresh)
        # 整行可点：点卡片任意空白处也能切换勾选（点勾选框本身不会重复触发）
        for widget in (card, inner, left, right, state):
            widget.bind("<Button-1>", lambda _e, v=var: v.set(not v.get()))
        _refresh()
        return card

    def _export_pick_all(self, value: bool):
        for var in getattr(self, "export_pick", {}).values():
            var.set(bool(value))
        self._export_pick_update_count()

    def _export_pick_with_records(self):
        for name, var in getattr(self, "export_pick", {}).items():
            var.set(self.export_counts.get(name, 0) > 0)
        self._export_pick_update_count()

    def _export_pick_update_count(self):
        label = getattr(self, "export_count", None)
        picks = getattr(self, "export_pick", {})
        try:
            if label is None or not label.winfo_exists():
                return
            chosen = sum(1 for v in picks.values() if v.get())
            label.configure(text=f"已选 {chosen} / 共 {len(picks)} 个项目")
        except tk.TclError:
            return

    def _do_export_sync(self):
        names = [n for n, v in getattr(self, "export_pick", {}).items() if v.get()]
        if not names:
            messagebox.showwarning("未选择项目",
                                   "请至少勾选一个需要同步的项目；没勾选的项目不会进入同步包。")
            return
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
        dest = filedialog.asksaveasfilename(
            title="导出同步包",
            defaultextension=".zip",
            initialfile=f"{core.SYNC_STEM}_{stamp}.zip",
            filetypes=[("同步包", "*.zip")],
        )
        if not dest:
            return
        try:
            info = core.export_sync_package(dest, names=names)
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        lines = [f"已导出 {info['project_count']} 个项目的参数（勾选 {len(names)} 个）：",
                 os.path.basename(info["path"]),
                 f"含日报数据的项目 {info['with_records']} 个，"
                 f"暂无日报的项目 {len(info['empty_projects'])} 个，"
                 f"大小 {info['bytes'] / 1024:.0f} KB"]
        if info["failed"]:
            lines.append("失败项目：" + "、".join(f["name"] for f in info["failed"]))
        messagebox.showinfo("导出完成", "\n".join(lines))
        self.show_projects(flash=f"已导出同步包 {os.path.basename(info['path'])}")

    def show_sync(self, flash: str = ""):
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(
            screen, "导入同步包",
            "并入其它电脑的同步包；默认以时间较晚的一方为准，本地更新的项目会保留",
            back=self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))
        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body
        if flash:
            tk.Label(body, text="✓  " + flash, font=font(10), bg="#E9F7EF",
                     fg=GREEN, padx=px(12), pady=px(8), anchor="w").pack(
                fill="x", pady=(px(0), px(12)))

        card = Card(body)
        card.pack(fill="x")
        inn = tk.Frame(card, bg=CARD, padx=px(24), pady=px(18))
        inn.pack(fill="x")
        tk.Label(inn, text="选择同步包", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(inn, text="同步包内含项目参数（负责人、入场时间、合同人天、人员状态）"
                           "与各项目日报；这些参数只存在同步包里，不会写进 Excel 台账。",
                 font=font(9), bg=CARD, fg=MUTED, justify="left",
                 wraplength=px(880)).pack(anchor="w", pady=(px(4), px(10)))
        self.sync_path = ""
        line = tk.Frame(inn, bg=CARD)
        line.pack(fill="x")
        make_button(line, "选择同步包…", self._pick_sync, kind="secondary",
                    padx=px(14), pady=px(6)).pack(side="left")
        self.sync_label = tk.Label(line, text="未选择文件", font=font(9),
                                   bg=CARD, fg=MUTED)
        self.sync_label.pack(side="left", padx=(px(10), px(0)))
        line2 = tk.Frame(inn, bg=CARD)
        line2.pack(fill="x", pady=(px(10), px(8)))
        self.sync_force = tk.BooleanVar(value=False)
        tk.Checkbutton(line2, text="强制以同步包为准（忽略本地更新时间）",
                       variable=self.sync_force, font=font(9), bg=CARD, fg=TEXT,
                       activebackground=CARD, selectcolor=CARD,
                       highlightthickness=0, bd=0).pack(side="left")
        self.sync_preview = tk.Text(inn, height=9, font=font(9), bg=SOFT_BG, fg=TEXT,
                                    relief="flat", bd=0, wrap="word",
                                    padx=px(10), pady=px(8))
        self.sync_preview.pack(fill="x")
        self.sync_preview.insert("1.0", "选择同步包后会在这里显示内容，确认后再导入。")
        self.sync_preview.configure(state="disabled")
        actions = tk.Frame(inn, bg=CARD)
        actions.pack(fill="x", pady=(px(10), px(0)))
        self.sync_btn = make_button(actions, "开始导入", self._run_sync_import,
                                    kind="primary", padx=px(18), pady=px(7))
        self.sync_btn.pack(side="right")
        self.sync_btn.configure(state="disabled")
        self.sync_status = tk.Label(actions, text="", font=font(9), bg=CARD, fg=MUTED)
        self.sync_status.pack(side="left")

        bcard = Card(body)
        bcard.pack(fill="x", pady=(px(12), px(0)))
        bin_ = tk.Frame(bcard, bg=CARD, padx=px(24), pady=px(18))
        bin_.pack(fill="x")
        tk.Label(bin_, text="备份还原", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        cfg = settings.load()
        enabled = bool(cfg.get("backup_enabled"))
        days = int(cfg.get("backup_days") or 10)
        state_text = (f"已开启：每天自动备份各项目的导入模板，保留 {days} 天"
                      if enabled else
                      "未开启：可在「系统详情」里打开每日自动备份")
        tk.Label(bin_, text=state_text, font=font(9), bg=CARD,
                 fg=GREEN if enabled else MUTED).pack(anchor="w", pady=(px(4), px(10)))
        bline = tk.Frame(bin_, bg=CARD)
        bline.pack(fill="x")
        make_button(bline, "立即备份一次", self._backup_now, kind="secondary",
                    padx=px(14), pady=px(6)).pack(side="left")
        make_button(bline, "刷新列表", self._refresh_backups, kind="ghost",
                    padx=px(12), pady=px(6)).pack(side="left", padx=(px(8), px(0)))
        make_button(bline, "还原所选", self._restore_selected_backup, kind="primary",
                    padx=px(14), pady=px(6)).pack(side="right")
        make_button(bline, "打开备份目录", self._open_backup_dir, kind="ghost",
                    padx=px(12), pady=px(6)).pack(side="right", padx=(px(0), px(8)))
        listbox = tk.Frame(bin_, bg=SOFT_BG, highlightthickness=1,
                           highlightbackground=BORDER)
        listbox.pack(fill="x", pady=(px(10), px(0)))
        self.backup_list = tk.Listbox(listbox, height=8, font=font(9), bg=SOFT_BG,
                                      fg=TEXT, relief="flat", bd=0,
                                      selectbackground=SOFT, activestyle="none")
        self.backup_list.pack(fill="x", padx=px(6), pady=px(6))
        self._backup_map = []
        self.backup_status = tk.Label(bin_, text="", font=font(9), bg=CARD, fg=MUTED)
        self.backup_status.pack(anchor="w", pady=(px(8), px(0)))
        self._swap(screen)
        self._refresh_backups()

    def _set_preview(self, text: str):
        self.sync_preview.configure(state="normal")
        self.sync_preview.delete("1.0", "end")
        self.sync_preview.insert("1.0", text)
        self.sync_preview.configure(state="disabled")

    def _pick_sync(self):
        path = filedialog.askopenfilename(
            title="选择同步包", filetypes=[("同步包", "*.zip")])
        if not path:
            return
        try:
            pkg = core.read_sync_package(path)
        except Exception as exc:
            self.sync_path = ""
            self.sync_btn.configure(state="disabled")
            self._set_preview(f"读取失败：{exc}")
            return
        self.sync_path = path
        self.sync_label.configure(text=os.path.basename(path))
        self.sync_btn.configure(state="normal")
        lines = [f"文件：{os.path.basename(path)}（{pkg['bytes'] / 1024:.0f} KB）",
                 f"生成时间：{pkg.get('generated_at') or '未知'}"
                 f"　程序版本：v{pkg.get('app_version') or '未知'}",
                 f"包含项目 {len(pkg['projects'])} 个："]
        for item in pkg["projects"]:
            name = item["name"]
            count = item.get("record_count") or 0
            if core.meta_path(name).exists():
                try:
                    local_at = str(core.load_meta(name).get("updated_at") or "")
                except Exception:
                    local_at = ""
                mark = f"本地已有（更新于 {local_at or '未知'}）"
            else:
                mark = "本机新建"
            lines.append(f"  · {name}　包内 {count} 条日报　{mark}")
        lines.append("")
        lines.append("导入规则：同步包生成时间晚于本地更新时间才合并，"
                     "本地更新的项目默认跳过；勾选「强制以同步包为准」可覆盖。")
        self._set_preview("\n".join(lines))

    def _run_sync_import(self):
        if not self.sync_path:
            messagebox.showinfo("导入同步包", "先选择一个同步包。")
            return
        try:
            result = core.import_sync_package(self.sync_path,
                                              force=bool(self.sync_force.get()))
        except Exception as exc:
            self.sync_status.configure(text=f"导入失败：{exc}", fg=RED)
            messagebox.showerror("导入失败", str(exc))
            return
        parts = []
        if result["created"]:
            parts.append(f"新建 {len(result['created'])} 个")
        if result["updated"]:
            parts.append(f"合并 {len(result['updated'])} 个")
        if result["skipped"]:
            parts.append(f"跳过 {len(result['skipped'])} 个（本地更新）")
        if result["errors"]:
            parts.append(f"失败 {len(result['errors'])} 个")
        summary = "、".join(parts) or "没有可导入的项目"
        detail = [f"同步包生成时间：{result['generated_at'] or '未知'}"]
        for entry in result["created"]:
            detail.append(f"  新建 {entry['name']}：新增 {entry['added']} 条，"
                          f"跳过重复 {entry['skipped']} 条")
        for entry in result["updated"]:
            detail.append(f"  合并 {entry['name']}：新增 {entry['added']} 条，"
                          f"跳过重复 {entry['skipped']} 条")
        for entry in result["skipped"]:
            detail.append(f"  跳过 {entry['name']}：{entry['reason']}")
        for entry in result["errors"]:
            detail.append(f"  失败 {entry['name']}：{entry['error']}")
        messagebox.showinfo("导入完成", summary + "\n\n" + "\n".join(detail))
        self.show_sync(flash=f"导入同步包完成：{summary}")

    def _refresh_backups(self):
        if not hasattr(self, "backup_list"):
            return
        self.backup_list.delete(0, "end")
        self._backup_map = []
        try:
            backups = core.list_backups()
        except Exception as exc:
            self.backup_status.configure(text=f"读取备份失败：{exc}", fg=RED)
            return
        if not backups:
            self.backup_status.configure(
                text="还没有备份。点「立即备份一次」，或在系统详情里打开每日自动备份。",
                fg=MUTED)
            return
        for day in backups:
            for proj in day["projects"]:
                self.backup_list.insert(
                    "end",
                    f"{day['date']}  {proj['time']}  {proj['name']}"
                    f"　{proj['size'] / 1024:.0f} KB")
                self._backup_map.append((day["date"], proj["folder"]))
        total = sum(len(d["projects"]) for d in backups)
        self.backup_status.configure(
            text=f"共 {len(backups)} 天、{total} 份备份；选中后点「还原所选」按日期合并回项目。",
            fg=MUTED)

    def _backup_now(self):
        try:
            info = core.run_daily_backup(force=True)
        except Exception as exc:
            messagebox.showerror("备份失败", str(exc))
            return
        text = (f"已备份 {len(info['done'])} 个项目到 备份\\{info['date']}"
                f"（保留 {info['days']} 天）")
        if info["skipped"]:
            text += f"\n跳过 {len(info['skipped'])} 个（没有日报或已存在）"
        if info["errors"]:
            text += "\n失败：" + "；".join(f"{e['name']}（{e['error']}）"
                                          for e in info["errors"])
        if info["removed"]:
            text += "\n已清理过期备份：" + "、".join(info["removed"])
        l2_rows = info.get("l2") or []
        if l2_rows:
            passed = sum(1 for r in l2_rows if r.get("passed"))
            text += f"\nL2 一致性校验：{passed}/{len(l2_rows)} 个项目归一化后零差异"
            bad_rows = [r for r in l2_rows if not r.get("passed")]
            if bad_rows:
                text += "\nL2 未通过：" + "；".join(
                    f"{r.get('project', '')}（{r.get('status', '')}"
                    f"{'：' + r['error'] if r.get('error') else ''}）"
                    for r in bad_rows[:5])
                if len(bad_rows) > 5:
                    text += f" 等 {len(bad_rows)} 个"
        messagebox.showinfo("备份完成", text)
        self._refresh_backups()
        if hasattr(self, "backup_status"):
            self.backup_status.configure(text=text.splitlines()[0], fg=GREEN)

    def _restore_selected_backup(self):
        selection = list(self.backup_list.curselection())
        if not selection:
            messagebox.showinfo("还原备份", "先在列表里选一条备份。")
            return
        date, folder = self._backup_map[selection[0]]
        if not messagebox.askyesno(
                "还原备份",
                f"把 {date} 的「{folder}」备份合并回对应项目？\n"
                "已有日报不会被删除，只补缺失的日期。"):
            return
        try:
            info = core.restore_backup(date, folder)
        except Exception as exc:
            messagebox.showerror("还原失败", str(exc))
            return
        text = (f"已还原 {info['name']}：新增 {info['added']} 条，"
                f"跳过重复 {info['skipped']} 条")
        if info["created"]:
            text = "项目原来不存在，已按备份重建。\n" + text
        messagebox.showinfo("还原完成", text)
        self.backup_status.configure(text=text.splitlines()[-1], fg=GREEN)

    def _open_backup_dir(self):
        path = core.backup_root()
        try:
            path.mkdir(parents=True, exist_ok=True)
            subprocess.Popen(["explorer", str(path)])
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    # ------------------------------------------------------------------ 人员管理
    def show_members(self, name: str, flash: str = ""):
        try:
            members = core.list_members(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "人员管理",
                              f"{name} · 设置在职/不在，或删除人员",
                              back=lambda: self.show_project(name))
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))
        if flash:
            tk.Label(screen, text="✓  " + flash, font=font(10), bg="#E9F7EF",
                     fg=GREEN, padx=px(12), pady=px(8), anchor="w").pack(
                fill="x", padx=px(40), pady=(px(10), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body

        list_card = Card(body)
        list_card.pack(fill="x")
        inner = tk.Frame(list_card, bg=CARD, padx=px(24), pady=px(16))
        inner.pack(fill="x")
        if not members:
            tk.Label(inner, text="还没有人员，先在下方添加。", font=font(10),
                     bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(4), px(8)))
        for item in members:
            row = tk.Frame(inner, bg=CARD)
            row.pack(fill="x", pady=(px(4), px(8)))
            tk.Label(row, text=item["name"], font=font(11, bold=True), bg=CARD,
                     fg=TEXT, width=14, anchor="w").pack(side="left")
            status_var = tk.StringVar(value=item["status"])
            combo = ttk.Combobox(row, textvariable=status_var, state="readonly",
                                 values=list(core.MEMBER_STATUSES), width=8,
                                 font=font(10))
            combo.pack(side="left", padx=(px(4), px(16)))

            def on_status(_e=None, member=item["name"], var=status_var,
                          old=item["status"]):
                try:
                    core.set_member_status(name, member, var.get())
                except Exception as exc:
                    var.set(old)
                    messagebox.showerror("保存失败", str(exc))

            combo.bind("<<ComboboxSelected>>", on_status)
            make_button(row, "删除", lambda m=item["name"]: self._delete_member_page(name, m),
                        kind="danger", padx=px(10), pady=px(4)).pack(side="right")
            if item["status"] == "不在":
                tk.Label(row, text="历史日报保留，最新日报不再显示", font=font(9),
                         bg=CARD, fg=MUTED).pack(side="right", padx=(px(0), px(12)))

        add_card = Card(body)
        add_card.pack(fill="x", pady=(px(12), px(0)))
        add_inner = tk.Frame(add_card, bg=CARD, padx=px(24), pady=px(16))
        add_inner.pack(fill="x")
        tk.Label(add_inner, text="添加人员", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        line = tk.Frame(add_inner, bg=CARD)
        line.pack(fill="x", pady=(px(8), px(0)))
        self.member_add_var = tk.StringVar()
        entry = tk.Entry(line, textvariable=self.member_add_var, font=font(11),
                         width=20, relief="flat", highlightthickness=1,
                         highlightbackground=BORDER, highlightcolor=ACCENT)
        entry.pack(side="left", ipady=px(5), ipadx=px(4))
        make_button(line, "添加", lambda: self._add_member_page(name),
                    kind="primary", padx=px(16), pady=px(5)).pack(
            side="left", padx=(px(8), px(0)))
        entry.bind("<Return>", lambda _e: self._add_member_page(name))

        self._swap(screen)

    def _add_member_page(self, name):
        member = self.member_add_var.get().strip()
        if not member:
            return
        try:
            core.add_member(name, member)
        except Exception as exc:
            messagebox.showerror("添加失败", str(exc))
            return
        self.show_members(name, flash=f"已添加人员：{member}")

    def _delete_member_page(self, name, member):
        if not messagebox.askyesno(
                "删除人员",
                f"将从所有日报中删除「{member}」，并重新计算人天。\n"
                "如果只是不在本项目，请把状态改为「不在」，历史日报会保留。\n\n确定删除吗？"):
            return
        try:
            core.remove_member(name, member)
        except Exception as exc:
            messagebox.showerror("删除失败", str(exc))
            return
        self.show_members(name, flash=f"已删除人员：{member}")

    # ------------------------------------------------------------------ 编辑项目
    def show_edit_project(self, name: str):
        try:
            meta = core.load_meta(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "编辑项目信息",
                              "项目名称、负责人、合同人天、项目部对应使用人天、入场时间都可以修改",
                              back=self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(18), px(30)))
        card = Card(scroll.body)
        card.pack(fill="x", pady=(px(0), px(12)))
        inner = tk.Frame(card, bg=CARD, padx=px(30), pady=px(26))
        inner.pack(fill="x")

        self.ep_vars = {}
        fields = [
            ("name", "项目名称", "改名会同步重命名台账目录和 Excel 文件", "entry"),
            ("days", "合同人天", "数字，例如 120", "entry"),
            ("dept_days", "项目部对应使用人天", "数字，可留空，例如 12.5；不能为负", "entry"),
            ("entry_date", "入场时间（无日报时使用）",
             "已有日报时显示最早一条日报日期；这里仅作无日报时的兜底", "date"),
            ("lead", "负责人", "姓名", "entry"),
        ]
        label_width = max(10, max(len(label) for _, label, _, _ in fields) * 2)
        for key, label, hint, kind in fields:
            row = tk.Frame(inner, bg=CARD)
            row.pack(fill="x", pady=(px(0), px(16)))
            tip_key = {"days": "contract_days", "dept_days": "dept_days",
                       "entry_date": "entry_date"}.get(key)
            if tip_key:
                self._tip_icon(row, TIPS[tip_key]).pack(
                    side="left", anchor="n", pady=px(4))
            tk.Label(row, text=label, font=font(10, bold=True), bg=CARD, fg=TEXT,
                     width=label_width, anchor="w").pack(side="left", anchor="n", pady=px(4))
            holder = tk.Frame(row, bg=CARD)
            holder.pack(side="left", fill="x", expand=True)
            var = tk.StringVar()
            if key == "days":
                value = meta.get("contract_days")
                var.set("" if value in (None, "") else str(value))
            elif key == "dept_days":
                value = meta.get("dept_days")
                var.set("" if value in (None, "") else str(value))
            elif key == "entry_date":
                value = meta.get("entry_date") or ""
                parsed = core.parse_date(value) if value else None
                var.set(fmt_date(parsed) if parsed else value)
            else:
                var.set(str(meta.get(key) or ""))
            if kind == "date":
                line = tk.Frame(holder, bg=CARD)
                line.pack(fill="x")
                entry = tk.Entry(line, textvariable=var, font=font(11), width=16,
                                 relief="flat", highlightthickness=1,
                                 highlightbackground=BORDER, highlightcolor=ACCENT)
                entry.pack(side="left", ipady=px(5), ipadx=px(4))
                make_button(line, "选择日期", lambda v=var: self._pick_entry_date(v),
                            kind="secondary", padx=px(10), pady=px(3)).pack(
                    side="left", padx=(px(8), px(0)))
            else:
                entry = tk.Entry(holder, textvariable=var, font=font(11), relief="flat",
                                 highlightthickness=1, highlightbackground=BORDER,
                                 highlightcolor=ACCENT, width=40 if key == "name" else 18)
                if key == "name":
                    entry.pack(fill="x", ipady=px(6), ipadx=px(4))
                    entry.focus_set()
                else:
                    entry.pack(side="left", ipady=px(6), ipadx=px(4))
            tk.Label(holder, text=hint, font=font(9), bg=CARD, fg=MUTED).pack(
                anchor="w", pady=(px(4), px(0)))
            self.ep_vars[key] = var

        actions = tk.Frame(inner, bg=CARD)
        actions.pack(fill="x", pady=(px(4), px(0)))
        make_button(actions, "保存修改", lambda: self._save_edit_project(name),
                    kind="primary", padx=px(22), pady=px(8)).pack(side="right")
        make_button(actions, "取消", self.show_projects, kind="secondary",
                    padx=px(16), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        self._swap(screen)

    def _pick_entry_date(self, var):
        initial = core.parse_date(var.get()) or dt.date.today()
        CalendarDialog(self, lambda picked: var.set(fmt_date(picked)),
                       initial=initial, title="选择入场时间")

    def _save_edit_project(self, name):
        try:
            new_name = core.update_project(
                name,
                self.ep_vars["name"].get().strip(),
                self.ep_vars["days"].get().strip(),
                self.ep_vars["entry_date"].get().strip(),
                self.ep_vars["lead"].get().strip(),
                dept_days=self.ep_vars["dept_days"].get().strip(),
            )
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        if self.current_project == name:
            self.current_project = new_name
        self.show_projects(flash=f"项目信息已保存：{new_name}")

    # ------------------------------------------------------------------ 项目详情
    def show_project(self, name: str, flash: str = ""):
        # 切换项目：先把上一个项目的待落盘改动写下去（v4.7 延迟落盘的兜底之一）
        previous = getattr(self, "current_project", None)
        if previous and previous != name:
            try:
                self._flush_with_progress(previous, reason=f"保存 {previous}")
            except Exception:  # noqa: BLE001 - 写失败由状态条提示，不挡切页
                pass
        try:
            meta = core.load_meta(name)
            records = core.read_records(name)
            meta["record_count"] = len(records)
            meta["last_date"] = records[-1]["date"].isoformat() if records else ""
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            self.show_projects()
            return
        self.current_project = name
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, name, _meta_line(meta), back=self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))
        detail_sync = make_button(header, "同步手机", lambda: self.show_phone_sync(name),
                                  kind="primary", padx=px(14), pady=px(6))
        self._tip_right_button(header, detail_sync, TIPS["sync_phone_detail"])
        if flash:
            tk.Label(screen, text="✓  " + flash, font=font(10), bg="#E9F7EF",
                     fg=GREEN, padx=px(12), pady=px(8), anchor="w").pack(
                fill="x", padx=px(40), pady=(px(10), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(0)))
        wrap = tk.Frame(scroll.body, bg=BG)
        wrap.pack(fill="both", expand=True, pady=(px(0), px(20)))

        info = Card(wrap)
        info.pack(fill="x")
        inner = tk.Frame(info, bg=CARD, padx=px(24), pady=px(14))
        inner.pack(fill="x")
        stats = [
            ("已填写日报", f"{meta.get('record_count', 0)} 天"),
            ("最近填写", meta.get("last_date") or "—"),
            ("当前阶段", meta.get("stage") or core.STAGES[0]),
            ("Excel 台账", core.excel_path(name).name),
        ]
        for i, (label, value) in enumerate(stats):
            cell = tk.Frame(inner, bg=CARD)
            cell.pack(side="left", expand=True, fill="x")
            tk.Label(cell, text=label, font=font(9), bg=CARD, fg=MUTED).pack(anchor="w")
            tk.Label(cell, text=value, font=font(11, bold=True), bg=CARD, fg=TEXT).pack(
                anchor="w", pady=(px(2), px(0)))

        cards = tk.Frame(wrap, bg=BG)
        cards.pack(fill="x", pady=(px(18), px(0)))
        cards.rowconfigure(0, weight=1)
        for i in range(3):
            cards.columnconfigure(i, weight=1, uniform="opt")

        options = [
            ("1", "今日日报填写", "填写今天的日期、项目阶段、工作内容、明日计划与出勤人员；除日期外默认沿用前一天内容。",
             "开始填写", lambda: self.show_form(name, "today")),
            ("2", "日报补写", "从日历中选择已填写过的日期，修改除出勤人员以外的栏目；保存后 Excel 台账同步更新。",
             "选择日期", lambda: self._pick_edit_date(name)),
            ("3", "其他项目日报导入", "把其他项目的日报 Excel 并入当前项目台账，支持模板下载与重复日期自动跳过。",
             "进入导入", lambda: self.show_import(name)),
        ]
        self.option_cards = []
        for col, (no, title, desc, btn_text, command) in enumerate(options):
            card = Card(cards)
            card.grid(row=0, column=col, sticky="nsew", padx=px(6))
            self.option_cards.append(card)
            inner = tk.Frame(card, bg=CARD, padx=px(24), pady=px(20))
            inner.pack(fill="both", expand=True)
            tk.Label(inner, text=no, font=font(20, bold=True), bg=CARD,
                     fg="#C9D6EA").pack(anchor="w")
            tk.Label(inner, text=title, font=font(13, bold=True), bg=CARD,
                     fg=TEXT).pack(anchor="w", pady=(px(4), px(8)))
            desc_label = tk.Label(inner, text=desc, font=font(9), bg=CARD, fg=MUTED,
                                  justify="left", wraplength=px(250))
            desc_label.pack(anchor="w")
            card.bind("<Configure>",
                      lambda e, lbl=desc_label: lbl.configure(
                          wraplength=max(px(180), e.width - px(56))))
            make_button(inner, btn_text, command, kind="primary",
                        padx=px(16), pady=px(7)).pack(side="bottom", anchor="w",
                                                      pady=(px(18), px(0)))

        tools = tk.Frame(wrap, bg=BG)
        tools.pack(fill="x", pady=(px(16), px(0)))
        make_button(tools, "打开 Excel 台账", lambda: self._open_file(core.excel_path(name)),
                    kind="secondary", padx=px(14), pady=px(6)).pack(side="left")
        make_button(tools, "业务完成情况填写", lambda: self.show_business(name),
                    kind="secondary", padx=px(14), pady=px(6)).pack(side="left", padx=(px(8), 0))
        make_button(tools, "阶段汇总填写", lambda: self.show_stage_summary(name),
                    kind="secondary", padx=px(14), pady=px(6)).pack(side="left", padx=(px(8), 0))
        make_button(tools, "人员管理", lambda: self.show_members(name),
                    kind="secondary", padx=px(14), pady=px(6)).pack(side="left", padx=(px(8), 0))
        make_button(tools, "打开台账所在文件夹",
                    lambda: self._open_folder(core.project_dir(name)),
                    kind="ghost", padx=px(12), pady=px(6)).pack(side="left", padx=(px(8), px(0)))
        make_button(tools, "导出为导入格式", lambda: self._export_records(name),
                    kind="secondary", padx=px(14), pady=px(6)).pack(side="left", padx=(px(8), px(0)))
        make_button(tools, "计划外人天", lambda: self.show_extra_days(name),
                    kind="secondary", padx=px(14), pady=px(6)).pack(
            side="left", padx=(px(8), px(0)))
        tk.Label(wrap,
                 text="修改会直接写入台账文件；请先关闭正在打开该文件的 Excel。",
                 font=font(9), bg=BG, fg=MUTED, justify="left",
                 anchor="w", wraplength=px(720)).pack(fill="x", pady=(px(6), px(0)))

        recent = Card(wrap)
        recent.pack(fill="x", pady=(px(16), px(0)))
        rinner = tk.Frame(recent, bg=CARD, padx=px(24), pady=px(16))
        rinner.pack(fill="x")
        rhead = tk.Frame(rinner, bg=CARD)
        rhead.pack(fill="x")
        tk.Label(rhead, text="最近日报", font=font(11, bold=True), bg=CARD,
                 fg=TEXT).pack(side="left")
        tk.Label(rhead, text=f"共 {len(records)} 天", font=font(9), bg=CARD,
                 fg=MUTED).pack(side="right")
        make_button(rhead, "删除日报", lambda: self._delete_daily_report(name),
                    kind="ghost", padx=px(8), pady=px(3)).pack(
            side="right", padx=(px(0), px(12)))
        if not records:
            tk.Label(rinner, text="还没有日报记录，从「今日日报填写」开始。", font=font(9),
                     bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(10), px(0)))
        else:
            need_scroll = len(records) > 7
            holder_h = px(300) if need_scroll else max(px(44), len(records) * px(36) + px(8))
            holder = tk.Frame(rinner, bg=CARD, height=holder_h)
            holder.pack(fill="x", pady=(px(8), px(0)))
            holder.pack_propagate(False)
            canvas = tk.Canvas(holder, bg=CARD, highlightthickness=0, bd=0)
            vbar = ttk.Scrollbar(holder, orient="vertical", command=canvas.yview)
            canvas.configure(yscrollcommand=vbar.set)
            if need_scroll:
                vbar.pack(side="right", fill="y")
            canvas.pack(side="left", fill="both", expand=True)
            inner_list = tk.Frame(canvas, bg=CARD)
            win = canvas.create_window((0, 0), window=inner_list, anchor="nw")

            def on_inner(_e=None):
                canvas.configure(scrollregion=canvas.bbox("all"))

            def on_canvas(event):
                canvas.itemconfigure(win, width=event.width)
                on_inner()

            def on_wheel(event):
                if inner_list.winfo_reqheight() <= canvas.winfo_height():
                    return None
                canvas.yview_scroll(int(-event.delta / 120), "units")
                return "break"

            inner_list.bind("<Configure>", on_inner)
            canvas.bind("<Configure>", on_canvas)
            canvas.bind("<MouseWheel>", on_wheel)

            for rec in reversed(records):
                row = tk.Frame(inner_list, bg=CARD, cursor="hand2")
                row.pack(fill="x", pady=(px(10), px(0)))
                date_label = tk.Label(row, text=fmt_date(rec["date"]), font=font(10, bold=True),
                                      bg=CARD, fg=TEXT, width=12, anchor="w")
                date_label.pack(side="left")
                stage_label = tk.Label(row, text=rec.get("stage") or "—", font=font(9), bg=CARD,
                                       fg=MUTED, width=12, anchor="w")
                stage_label.pack(side="left")
                snippet = (rec.get("daily") or "（无内容）").replace("\n", " / ")
                if len(snippet) > 42:
                    snippet = snippet[:42] + "…"
                text_label = tk.Label(row, text=snippet, font=font(9), bg=CARD, fg=TEXT,
                                      anchor="w")
                text_label.pack(side="left", fill="x", expand=True)
                people = set(rec.get("day_names") or []) | set(rec.get("night_names") or [])
                people_label = tk.Label(row, text=f"{len(people)} 人", font=font(9), bg=CARD,
                                        fg=ACCENT_DARK, width=6)
                people_label.pack(side="left", padx=(px(8), px(6)))
                for widget in (row, date_label, stage_label, text_label, people_label):
                    widget.bind("<Double-Button-1>",
                                lambda e, d=rec["date"]: self.show_form(name, "edit", d))
                    widget.bind("<MouseWheel>", on_wheel)

            # 最近日报整块区域优先接管滚轮，避免滚动整页
            def bind_recent_wheel(widget):
                widget.bind("<MouseWheel>", on_wheel)
                for child in widget.winfo_children():
                    bind_recent_wheel(child)

            bind_recent_wheel(recent)

        self._swap(screen)

    @staticmethod
    def _find_excel():
        """直接定位 EXCEL.EXE，避开被反作弊拦截的 explorer.exe。"""
        import winreg

        candidates = []
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
                try:
                    with winreg.OpenKey(
                            root,
                            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
                            0, winreg.KEY_READ | view) as key:
                        value, _ = winreg.QueryValueEx(key, "")
                        if value:
                            candidates.append(value)
                except OSError:
                    pass
        for base in (os.environ.get("ProgramFiles"),
                     os.environ.get("ProgramFiles(x86)"),
                     os.environ.get("LOCALAPPDATA")):
            if not base:
                continue
            candidates.extend([
                str(Path(base) / "Microsoft Office" / "root" / "Office16" / "EXCEL.EXE"),
                str(Path(base) / "Microsoft Office" / "Office16" / "EXCEL.EXE"),
            ])
        for value in candidates:
            text = str(value).strip().strip('"')
            if text.lower().endswith(".exe") and Path(text).exists():
                return text
        return ""

    # ------------------------------------------------------------------ 同步手机
    def show_phone_sync(self, name: str = ""):
        """拉取手机同步包 → 按三模式并集合并 → 可选把合并结果推回手机。"""
        cfg = settings.load()
        screen = tk.Frame(self.container, bg=BG)
        header = self._header(
            screen, "同步手机",
            "谁的时间靠后就以谁为准；同一天冲突听主端，两端独有的日期都保留",
            back=(lambda: self.show_project(name)) if name else self.show_projects)
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(16), px(28)))
        body = scroll.body

        # ---- q16：电脑当同步主机，手机扫码 ----
        try:
            default_pc_port = int(cfg.get("pc_sync_port") or pc_sync_server.DEFAULT_PORT)
        except (TypeError, ValueError):
            default_pc_port = pc_sync_server.DEFAULT_PORT
        pc_card = Card(body)
        pc_card.pack(fill="x", pady=(px(0), px(12)))
        pc_in = tk.Frame(pc_card, bg=CARD, padx=px(24), pady=px(16))
        pc_in.pack(fill="x")
        tk.Label(pc_in, text="手机扫我（电脑当同步主机）", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(pc_in,
                 text="勾选「允许手机扫码同步（局域网）」后，用手机 App 的「扫码连接」扫下面的"
                      "二维码，自动把本机地址和口令填进手机。默认关闭；离开本页或关窗会自动停止服务。",
                 font=font(9), bg=CARD, fg=MUTED, justify="left",
                 wraplength=px(880)).pack(anchor="w", pady=(px(4), px(10)))
        pc_row = tk.Frame(pc_in, bg=CARD)
        pc_row.pack(fill="x")
        self.pc_sync_on_var = tk.BooleanVar(value=False)
        tk.Checkbutton(pc_row, text="允许手机扫码同步（局域网）",
                       variable=self.pc_sync_on_var, command=self._pc_sync_toggle,
                       font=font(10), bg=CARD, fg=TEXT, activebackground=CARD,
                       selectcolor=CARD).pack(side="left")
        tk.Label(pc_row, text="端口", font=font(10), bg=CARD, fg=TEXT).pack(
            side="left", padx=(px(18), px(0)))
        self.pc_sync_port_var = tk.StringVar(value=str(default_pc_port))
        tk.Entry(pc_row, textvariable=self.pc_sync_port_var, font=font(10),
                 width=8).pack(side="left", padx=(px(8), px(18)))
        make_button(pc_row, "显示二维码", self._pc_sync_show_qr, kind="secondary",
                    padx=px(14), pady=px(6)).pack(side="left")
        make_button(pc_row, "停止服务", self._pc_sync_stop, kind="ghost",
                    padx=px(14), pady=px(6)).pack(side="left", padx=(px(8), px(0)))
        self.pc_sync_status_var = tk.StringVar(value="已停止")
        tk.Label(pc_in, textvariable=self.pc_sync_status_var, font=font(9),
                 bg=CARD, fg=TEXT).pack(anchor="w", pady=(px(10), px(0)))
        self.pc_sync_qr_label = tk.Label(pc_in, bg="white", fg=TEXT, text="")
        self.pc_sync_qr_label.pack(anchor="w", pady=(px(8), px(0)))
        self._pc_sync_qr_photo = None
        self.pc_sync_url_var = tk.StringVar(value="")
        tk.Label(pc_in, textvariable=self.pc_sync_url_var, font=font(9),
                 bg=CARD, fg=TEXT).pack(anchor="w", pady=(px(6), px(0)))
        tk.Label(pc_in, text="只给信任的人扫：二维码含本机同步口令，请勿截图外发或投屏。",
                 font=font(9), bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(4), px(0)))

        card = Card(body)
        card.pack(fill="x")
        inn = tk.Frame(card, bg=CARD, padx=px(24), pady=px(16))
        inn.pack(fill="x")
        tk.Label(inn, text="手机地址与口令", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(inn,
                 text=f"推荐用 USB：先在电脑执行 adb forward tcp:15000 tcp:5000，"
                      f"地址填 {phone_sync.USB_ADDRESS}（现在就能用）。"
                      "走 Wi-Fi 时填「手机IP:5000」，且需要先在手机 App 里打开"
                      "「允许局域网访问」（默认关闭，勾选后重启生效）。",
                 font=font(9), bg=CARD, fg=MUTED, justify="left",
                 wraplength=px(880)).pack(anchor="w", pady=(px(4), px(10)))

        row = tk.Frame(inn, bg=CARD)
        row.pack(fill="x")
        tk.Label(row, text="地址", font=font(10), bg=CARD, fg=TEXT).pack(side="left")
        self.phone_addr_var = tk.StringVar(
            value=cfg.get("phone_address") or phone_sync.USB_ADDRESS)
        tk.Entry(row, textvariable=self.phone_addr_var, font=font(10), width=24).pack(
            side="left", padx=(px(8), px(18)))
        tk.Label(row, text="6 位口令", font=font(10), bg=CARD, fg=TEXT).pack(side="left")
        self.phone_token_var = tk.StringVar(value=str(cfg.get("phone_token") or ""))
        tk.Entry(row, textvariable=self.phone_token_var, font=font(10), width=10,
                 show="*").pack(side="left", padx=(px(8), px(18)))
        self.phone_remember_var = tk.BooleanVar(value=bool(cfg.get("phone_remember_token")))
        tk.Checkbutton(row, text="记住本机口令", variable=self.phone_remember_var,
                       font=font(9), bg=CARD, fg=MUTED, activebackground=CARD,
                       selectcolor=CARD).pack(side="left")

        mode_row = tk.Frame(inn, bg=CARD)
        mode_row.pack(fill="x", pady=(px(12), px(0)))
        tk.Label(mode_row, text="冲突模式", font=font(10), bg=CARD, fg=TEXT).pack(side="left")
        self.phone_mode_var = tk.StringVar(
            value=cfg.get("phone_mode") or phone_sync.MODE_NEWER)
        for mode in phone_sync.MODES:
            tk.Radiobutton(mode_row, text=phone_sync.MODE_LABELS[mode], value=mode,
                           variable=self.phone_mode_var, font=font(9), bg=CARD, fg=TEXT,
                           activebackground=CARD, selectcolor=CARD).pack(
                side="left", padx=(px(10), px(0)))

        scope_row = tk.Frame(inn, bg=CARD)
        scope_row.pack(fill="x", pady=(px(10), px(0)))
        tk.Label(scope_row, text="同步范围", font=font(10), bg=CARD, fg=TEXT).pack(side="left")
        self.phone_scope_var = tk.StringVar(value="one" if name else "all")
        if name:
            tk.Radiobutton(scope_row, text=f"只同步「{name}」", value="one",
                           variable=self.phone_scope_var, font=font(9), bg=CARD,
                           fg=TEXT, activebackground=CARD, selectcolor=CARD).pack(
                side="left", padx=(px(10), px(0)))
        tk.Radiobutton(scope_row, text="全部项目", value="all",
                       variable=self.phone_scope_var, font=font(9), bg=CARD, fg=TEXT,
                       activebackground=CARD, selectcolor=CARD).pack(
            side="left", padx=(px(8), px(0)))
        if not name:
            tk.Label(scope_row, text="（「只同步当前项目」请从项目详情的「同步手机」进入）",
                     font=font(9), bg=CARD, fg=MUTED).pack(
                side="left", padx=(px(10), px(0)))
        self.phone_push_var = tk.BooleanVar(value=True)
        tk.Checkbutton(scope_row, text="合并后推回手机（覆盖手机上同一天的记录）",
                       variable=self.phone_push_var, font=font(9), bg=CARD, fg=MUTED,
                       activebackground=CARD, selectcolor=CARD).pack(
            side="left", padx=(px(18), px(0)))

        bar = tk.Frame(inn, bg=CARD)
        bar.pack(fill="x", pady=(px(14), px(0)))
        make_button(bar, "开始同步", lambda: self._do_phone_sync(name), kind="primary",
                    padx=px(18), pady=px(8)).pack(side="left")
        tk.Label(bar, text="同步前会自动备份将被改动的项目，可在「导入同步包」页还原。",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(12), px(0)))

        result = Card(body)
        result.pack(fill="x", pady=(px(12), px(0)))
        rin = tk.Frame(result, bg=CARD, padx=px(24), pady=px(16))
        rin.pack(fill="x")
        tk.Label(rin, text="同步结果", font=font(11, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        self.phone_result = tk.Text(rin, height=12, font=font(9), bg=SOFT_BG, fg=TEXT,
                                    bd=0, wrap="word", padx=px(10), pady=px(8))
        self.phone_result.pack(fill="x", pady=(px(8), px(0)))
        self.phone_result.insert("1.0", "点「开始同步」后这里会逐项目列出新增/覆盖/保留/冲突与主端判定。")
        self.phone_result.configure(state="disabled")

        def _phone_page_gone(event):
            if event.widget is screen:
                self._pc_sync_cleanup()

        screen.bind("<Destroy>", _phone_page_gone, add="+")
        self._swap(screen)

    # ---- q16：电脑当同步主机，手机扫码 ----
    def _pc_sync_status(self, text: str):
        var = getattr(self, "pc_sync_status_var", None)
        if var is not None:
            try:
                var.set(text)
            except tk.TclError:
                pass

    def _pc_sync_clear_qr(self):
        self._pc_sync_qr_photo = None
        label = getattr(self, "pc_sync_qr_label", None)
        if label is not None:
            try:
                label.configure(image="", text="")
            except tk.TclError:
                pass
        var = getattr(self, "pc_sync_url_var", None)
        if var is not None:
            try:
                var.set("")
            except tk.TclError:
                pass

    def _pc_sync_start(self) -> bool:
        port_text = (self.pc_sync_port_var.get() or "").strip()
        try:
            port = int(port_text)
        except (TypeError, ValueError):
            self._pc_sync_status("端口号不对：请填 1-65535 的数字")
            try:
                self.pc_sync_on_var.set(False)
            except tk.TclError:
                pass
            return False
        server = getattr(self, "pc_sync_server", None)
        if server is None:
            server = pc_sync_server.PcSyncServer()
            self.pc_sync_server = server
        try:
            server.start(port=port)
        except pc_sync_server.PcSyncError as exc:
            hint = f"（{exc.hint}）" if exc.hint else ""
            self._pc_sync_status(f"启动失败：{exc.message}{hint}")
            try:
                self.pc_sync_on_var.set(False)
            except tk.TclError:
                pass
            self._pc_sync_clear_qr()
            return False
        # 只持久化端口（开关状态不持久化）
        try:
            cfg = settings.load()
            cfg["pc_sync_port"] = server.port
            settings.save(cfg)
        except Exception:  # noqa: BLE001 - 端口记不住不影响本次服务
            pass
        ip = pc_sync_server.detect_lan_ip()
        addr = f"http://{ip}:{server.port}" if ip else f"端口 {server.port}"
        self._pc_sync_status(f"服务运行中 · {addr}（点「显示二维码」生成二维码）")
        return True

    def _pc_sync_toggle(self):
        if self.pc_sync_on_var.get():
            self._pc_sync_start()
        else:
            self._pc_sync_stop()

    def _pc_sync_stop(self):
        server = getattr(self, "pc_sync_server", None)
        if server is not None:
            try:
                server.stop()
            except Exception:  # noqa: BLE001
                pass
        self._pc_sync_clear_qr()
        try:
            self.pc_sync_on_var.set(False)
        except tk.TclError:
            pass
        self._pc_sync_status("已停止")

    def _pc_sync_cleanup(self):
        server = getattr(self, "pc_sync_server", None)
        if server is not None:
            try:
                server.stop()
            except Exception:  # noqa: BLE001
                pass
        self._pc_sync_clear_qr()

    def _pc_sync_show_qr(self):
        server = getattr(self, "pc_sync_server", None)
        if server is None or not server.is_running:
            on_var = getattr(self, "pc_sync_on_var", None)
            if on_var is None or not on_var.get():
                self._pc_sync_status("请先勾选「允许手机扫码同步（局域网）」再显示二维码")
                return
            if not self._pc_sync_start():
                return
        ip = pc_sync_server.detect_lan_ip()
        if not ip:
            self._pc_sync_clear_qr()
            self._pc_sync_status(
                "没拿到本机的局域网 IP：请先连上和手机同一个 Wi-Fi / 热点，再显示二维码")
            return
        token = pc_sync_server.get_token(create=True)
        port = server.port
        try:
            import io as _io
            import socket as _socket

            from PIL import Image as _Image
            from PIL import ImageTk as _ImageTk

            host_name = _socket.gethostname() or "电脑"
            qr_text = pc_sync_server.build_qr_text(host_name, ip, port, token)
            matrix = qr_encode.encode_matrix(qr_text)
            png = qr_encode.matrix_to_png(matrix, scale=6, border=4)
            photo = _ImageTk.PhotoImage(_Image.open(_io.BytesIO(png)))
        except Exception as exc:  # noqa: BLE001 - 缺 PIL/出图失败只提示，不崩
            self._pc_sync_clear_qr()
            self._pc_sync_status(f"生成二维码失败：{exc}")
            return
        self._pc_sync_qr_photo = photo
        label = getattr(self, "pc_sync_qr_label", None)
        if label is not None:
            try:
                label.configure(image=photo, text="")
            except tk.TclError:
                pass
        url_var = getattr(self, "pc_sync_url_var", None)
        if url_var is not None:
            try:
                url_var.set(f"地址：http://{ip}:{port}　口令：{token}　（只给信任的人扫）")
            except tk.TclError:
                pass
        self._pc_sync_status(f"服务运行中 · http://{ip}:{port}")

    def _phone_log(self, text: str):
        box = getattr(self, "phone_result", None)
        if box is None:
            return
        box.configure(state="normal")
        box.delete("1.0", "end")
        box.insert("1.0", text)
        box.configure(state="disabled")
        try:
            self.root.update_idletasks()
        except Exception:
            pass

    def _push_merged(self, report: dict, host: str, port: int, token: str) -> str:
        names = [p["name"] for p in report.get("projects") or [] if p.get("name")]
        if not names:
            return "没有可推送的项目"
        core.ensure_dirs()
        tmp = Path(tempfile.mkdtemp(prefix="phonepush_", dir=str(core.DATA_DIR)))
        try:
            out = tmp / "pc_sync.zip"
            core.export_sync_package(out, names=names)
            res = phone_sync.push_pack(host, port, token, out.read_bytes(), timeout=30)
            summary = res.get("summary") or {}
            brief = json.dumps(summary, ensure_ascii=False)
            return f"成功（手机返回 {brief[:120]}）"
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _do_phone_sync(self, name: str = ""):
        addr = self.phone_addr_var.get().strip()
        token = self.phone_token_var.get().strip()
        mode = self.phone_mode_var.get()
        scope = self.phone_scope_var.get()
        names = None if scope == "all" else ([name] if name else None)

        cfg = settings.load()
        cfg["phone_address"] = addr
        cfg["phone_mode"] = mode
        cfg["phone_remember_token"] = bool(self.phone_remember_var.get())
        cfg["phone_token"] = token if self.phone_remember_var.get() else ""
        try:
            settings.save(cfg)
        except OSError:
            pass

        if not token:
            self._phone_log("同步失败：还没填 6 位口令\n怎么办：看手机上「同步」页显示的口令，填进来再点开始同步")
            return
        self._phone_log("正在连接手机…")
        try:
            host, port = phone_sync.parse_address(addr)
            pack = phone_sync.fetch_phone_pack(host, port, token, timeout=10)
            self._phone_log(f"已拉取手机同步包（{len(pack)} 字节），正在合并…")
            report = phone_sync.merge_with_phone(pack, mode=mode, names=names)
            lines = [
                f"冲突模式：{report['mode_label']}　手机版本：{report['app_version'] or '未知'}　"
                f"包生成时间：{report['generated_at'] or '—'}",
                "",
            ]
            for item in report["projects"]:
                main_text = "PC" if item["main"] == phone_sync.MODE_PC else "手机"
                lines.append(
                    f"{item['name']}：新增 {item['added']}　覆盖 {item['updated']}　"
                    f"保留 {item['kept']}　冲突 {item['conflicts']}　主端＝{main_text}"
                    f"（{item['main_reason']}）")
                lines.append(
                    f"　　判定依据：PC 最近 {item.get('pc_last_date') or '无'} / "
                    f"{item.get('pc_count', 0)} 条　手机最近 "
                    f"{item.get('app_last_date') or '无'} / {item.get('app_count', 0)} 条　"
                    f"主端判定＝{'PC' if item.get('winner') == phone_sync.MODE_PC else '手机'}")
                if item.get("backup"):
                    lines.append(f"    已备份：{item['backup']}")
            for err in report["errors"]:
                hint = f"　怎么办：{err['hint']}" if err.get("hint") else ""
                lines.append(f"{err['name']}：失败 —— {err['error']}{hint}")
            if self.phone_push_var.get() and report["projects"]:
                lines.append("")
                try:
                    lines.append("推回手机：" + self._push_merged(report, host, port, token))
                except phone_sync.PhoneSyncError as exc:
                    lines.append(f"推回手机失败：{exc.message}　怎么办：{exc.hint}")
            self._phone_log("\n".join(lines))
        except phone_sync.PhoneSyncError as exc:
            self._phone_log(f"同步失败：{exc.message}\n怎么办：{exc.hint}")
        except Exception as exc:
            self._phone_log(
                f"同步失败：{exc}\n怎么办：确认手机在线、地址与口令正确；"
                "也可以用「导出同步包」手动传到手机导入")

    def _open_file(self, path):
        path = Path(path)
        if path.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
            excel = self._find_excel()
            if excel:
                try:
                    subprocess.Popen([excel, str(path)], cwd=str(path.parent),
                                     close_fds=True)
                    return
                except OSError:
                    pass
        try:
            os.startfile(str(path))
            return
        except OSError:
            pass
        # 不再回退到 explorer.exe：ACE 运行时启动 explorer 会报 0xc0000142
        try:
            self.clipboard_clear()
            self.clipboard_append(str(path))
        except tk.TclError:
            pass
        messagebox.showinfo(
            "台账位置",
            f"未能自动打开台账。路径已复制到剪贴板：\n\n{path}\n\n"
            "可手动用 Excel 打开该文件。")

    def show_business(self, name):
        try:
            rows = core.business_rows(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "业务完成情况填写",
                              f"{name} · 对应台账「业务完成情况」工作表",
                              back=lambda: self.show_project(name))
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        bar = tk.Frame(screen, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        bar.pack(side="bottom", fill="x")
        bar_inner = tk.Frame(bar, bg=CARD, padx=px(32), pady=px(12))
        bar_inner.pack(fill="x")
        tk.Label(bar_inner, text="保存后写入台账「业务完成情况」工作表，最多 50 行，点「增加一行」继续添加",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left")
        make_button(bar_inner, "保存", lambda: self._save_business(name),
                    kind="primary", padx=px(22), pady=px(8)).pack(side="right")
        make_button(bar_inner, "取消", lambda: self.show_project(name),
                    kind="secondary", padx=px(14), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(14), px(16)))
        card = Card(scroll.body)
        card.pack(fill="x")
        inner = tk.Frame(card, bg=CARD, padx=px(24), pady=px(20))
        inner.pack(fill="x")
        for col, (text, weight) in enumerate((
            ("业务", 1), ("完成进度", 1), ("剩余工作", 3), ("问题点", 3),
            ("预计完成时间", 2), ("实际完成时间", 2)
        )):
            inner.columnconfigure(col, weight=weight)
            tk.Label(inner, text=text, font=font(10, bold=True), bg=CARD, fg=TEXT,
                     anchor="w").grid(row=0, column=col, sticky="ew", padx=px(4), pady=(px(0), px(8)))

        self.business_vars = []
        self.business_grid = inner
        self.business_fields = ("business", "progress", "remaining", "issue",
                                "plan_finish", "actual_finish")
        for row in rows:
            self._add_business_row(row)
        self.business_add_btn = make_button(
            inner, "＋ 增加一行", lambda: self._add_business_row(), kind="secondary",
            padx=px(14), pady=px(6))
        self.business_add_btn.grid(
            row=1 + len(self.business_vars), column=0, columnspan=6,
            sticky="w", padx=px(4), pady=(px(10), px(2)))

        self._swap(screen)

    def _add_business_row(self, row=None):
        if len(self.business_vars) >= core.MAX_BUSINESS_ROWS:
            messagebox.showinfo("已达上限", f"业务完成情况最多 {core.MAX_BUSINESS_ROWS} 行")
            return
        row = row or {}
        i = len(self.business_vars)
        inner = self.business_grid
        vars_row = {}
        for col, key in enumerate(self.business_fields):
            value = row.get(key, "")
            if key in ("remaining", "issue"):
                widget = AutoText(inner, min_lines=2, chars_per_line=15)
                widget.set_text(value)
                widget.grid(row=1 + i, column=col, sticky="nsew",
                            padx=px(4), pady=px(4))
            else:
                var = tk.StringVar(value=value)
                entry = tk.Entry(inner, textvariable=var, font=font(10),
                                 relief="flat", highlightthickness=1,
                                 highlightbackground=BORDER, highlightcolor=ACCENT)
                entry.grid(row=1 + i, column=col, sticky="new",
                           padx=px(4), pady=px(4), ipady=px(3), ipadx=px(3))
                widget = var
            vars_row[key] = widget
        self.business_vars.append(vars_row)
        btn = getattr(self, "business_add_btn", None)
        if btn is not None and btn.winfo_exists():
            btn.grid(row=1 + len(self.business_vars), column=0, columnspan=6,
                     sticky="w", padx=px(4), pady=(px(10), px(2)))

    def _save_business(self, name):
        def value_of(widget):
            if hasattr(widget, "get_text"):
                return widget.get_text()
            return widget.get()

        rows = [{key: value_of(widget) for key, widget in row.items()}
                for row in self.business_vars]
        try:
            core.save_business_rows(name, rows)
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        self.show_project(name, flash="业务完成情况已保存")

    def show_extra_days(self, name):
        try:
            rows = core.extra_days_rows(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "计划外人天填写",
                              f"{name} · 对应台账「计划外人天」工作表",
                              back=lambda: self.show_project(name))
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        bar = tk.Frame(screen, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        bar.pack(side="bottom", fill="x")
        bar_inner = tk.Frame(bar, bg=CARD, padx=px(32), pady=px(12))
        bar_inner.pack(fill="x")
        tk.Label(bar_inner, text="保存后写入台账「计划外人天」工作表，最多 50 行，点「增加一行」继续添加",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left")
        make_button(bar_inner, "保存", lambda: self._save_extra_days(name),
                    kind="primary", padx=px(22), pady=px(8)).pack(side="right")
        make_button(bar_inner, "取消", lambda: self.show_project(name),
                    kind="secondary", padx=px(14), pady=px(8)).pack(
            side="right", padx=(px(0), px(10)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(14), px(16)))
        card = Card(scroll.body)
        card.pack(fill="x")
        inner = tk.Frame(card, bg=CARD, padx=px(24), pady=px(20))
        inner.pack(fill="x")
        for col, (text, weight) in enumerate((
            ("项目阶段", 2), ("业务名称", 4), ("计划外人天损耗", 2))):
            inner.columnconfigure(col, weight=weight)
            tk.Label(inner, text=text, font=font(10, bold=True), bg=CARD, fg=TEXT,
                     anchor="w").grid(row=0, column=col, sticky="ew",
                                      padx=px(6), pady=(px(0), px(8)))

        self.extra_days_vars = []
        self.extra_days_grid = inner
        for row in rows:
            self._add_extra_days_row(row)
        self.extra_days_add_btn = make_button(
            inner, "＋ 增加一行", lambda: self._add_extra_days_row(),
            kind="secondary", padx=px(14), pady=px(6))
        self.extra_days_add_btn.grid(
            row=1 + len(self.extra_days_vars), column=0, columnspan=3,
            sticky="w", padx=px(6), pady=(px(10), px(2)))

        self._swap(screen)

    def _add_extra_days_row(self, row=None):
        if len(self.extra_days_vars) >= core.MAX_EXTRA_DAYS_ROWS:
            messagebox.showinfo("已达上限", f"计划外人天最多 {core.MAX_EXTRA_DAYS_ROWS} 行")
            return
        row = row or {}
        i = len(self.extra_days_vars)
        inner = self.extra_days_grid
        stage_var = tk.StringVar(value=row.get("stage", ""))
        combo = ttk.Combobox(inner, textvariable=stage_var,
                             values=[""] + core.STAGES, state="readonly",
                             font=font(10))
        combo.grid(row=1 + i, column=0, sticky="ew", padx=px(6), pady=px(4))
        business_var = tk.StringVar(value=row.get("business", ""))
        tk.Entry(inner, textvariable=business_var, font=font(10), relief="flat",
                 highlightthickness=1, highlightbackground=BORDER,
                 highlightcolor=ACCENT).grid(
            row=1 + i, column=1, sticky="ew", padx=px(6), pady=px(4),
            ipady=px(5), ipadx=px(3))
        days_var = tk.StringVar(value=row.get("days", ""))
        tk.Entry(inner, textvariable=days_var, font=font(10), width=12,
                 relief="flat", highlightthickness=1,
                 highlightbackground=BORDER, highlightcolor=ACCENT).grid(
            row=1 + i, column=2, sticky="w", padx=px(6), pady=px(4),
            ipady=px(5), ipadx=px(3))
        self.extra_days_vars.append(
            {"stage": stage_var, "business": business_var, "days": days_var})
        btn = getattr(self, "extra_days_add_btn", None)
        if btn is not None and btn.winfo_exists():
            btn.grid(row=1 + len(self.extra_days_vars), column=0, columnspan=3,
                     sticky="w", padx=px(6), pady=(px(10), px(2)))

    def _save_extra_days(self, name):
        rows = [{key: var.get() for key, var in row.items()}
                for row in self.extra_days_vars]
        try:
            core.save_extra_days_rows(name, rows)
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        self.show_project(name, flash="计划外人天已保存")

    def show_stage_summary(self, name):
        try:
            groups, total_deviation = core.stage_overview(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return
        if not groups or groups[0]["stage"] == "—":
            messagebox.showinfo("暂无阶段", "先填写日报后再填写阶段汇总。")
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "阶段汇总填写",
                              f"{name} · 计划外人天从明细自动汇总，偏差原因人工填写",
                              back=lambda: self.show_project(name))
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        bar = tk.Frame(screen, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        bar.pack(side="bottom", fill="x")
        bar_inner = tk.Frame(bar, bg=CARD, padx=px(32), pady=px(12))
        bar_inner.pack(fill="x")
        tk.Label(bar_inner, text="计划外人天自动汇总；保存后写入台账顶部阶段汇总（F、G 列）",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left")
        make_button(bar_inner, "保存", lambda: self._save_stage_summary(name),
                    kind="primary", padx=px(22), pady=px(8)).pack(side="right")
        make_button(bar_inner, "取消", lambda: self.show_project(name),
                    kind="secondary", padx=px(14), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(14), px(16)))
        body = scroll.body

        self.stage_extra_vars = {}
        self.stage_dev_texts = {}
        for item in groups:
            card = Card(body)
            card.pack(fill="x", pady=(px(0), px(10)))
            inner = tk.Frame(card, bg=CARD, padx=px(24), pady=px(16))
            inner.pack(fill="x")
            tk.Label(inner, text=item["stage"], font=font(12, bold=True),
                     bg=CARD, fg=TEXT).pack(anchor="w")
            span = (f"{fmt_date(item['start'])} ~ {fmt_date(item['end'])}"
                    f"　·　{item['days']} 个汇报日　·　实际 {item['person_days']} 人天")
            tk.Label(inner, text=span, font=font(9), bg=CARD, fg=MUTED).pack(
                anchor="w", pady=(px(2), px(10)))

            total = item["extra_days"]
            total_text = "" if total in ("", None) else str(total)
            line = tk.Frame(inner, bg=CARD)
            line.pack(fill="x", pady=(px(0), px(4)))
            tk.Label(line, text="计划外人天", font=font(10, bold=True),
                     bg=CARD, fg=TEXT, width=10, anchor="w").pack(side="left")
            tk.Label(line, text=f"{total_text or '0'} 人天（自动汇总）",
                     font=font(11, bold=True), bg=CARD, fg=ACCENT_DARK).pack(side="left")
            auto_items = item.get("extra_items") or []
            if auto_items:
                for entry in auto_items:
                    business = entry.get("business") or "未命名业务"
                    days = entry.get("days", 0)
                    if float(days).is_integer():
                        days = int(days)
                    tk.Label(inner, text=f"· {business}：{days} 人天",
                             font=font(9), bg=CARD, fg=TEXT,
                             anchor="w", justify="left",
                             wraplength=px(900)).pack(
                        fill="x", padx=(px(80), px(0)), pady=px(1))
            else:
                tk.Label(inner, text="未填写计划外人天明细",
                         font=font(9), bg=CARD, fg=MUTED, anchor="w").pack(
                    fill="x", padx=(px(80), px(0)), pady=(px(0), px(4)))
            var = tk.StringVar(value=total_text)
            var.trace_add("write", lambda *_: self._update_stage_total())
            self.stage_extra_vars[item["stage"]] = var

            tk.Label(inner, text="工作量偏差量以及原因分析", font=font(10, bold=True),
                     bg=CARD, fg=TEXT).pack(anchor="w")
            txt = AutoText(inner, min_lines=2)
            txt.pack(fill="x", pady=(px(6), px(0)))
            txt.set_text(item["deviation"] or "")
            self.stage_dev_texts[item["stage"]] = txt

        total_card = Card(body)
        total_card.pack(fill="x", pady=(px(6), px(0)))
        tinner = tk.Frame(total_card, bg=CARD, padx=px(24), pady=px(16))
        tinner.pack(fill="x")
        tk.Label(tinner, text="合计", font=font(12, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        total_extra = float(sum(
            float(item["extra_days"]) for item in groups
            if isinstance(item["extra_days"], (int, float))
        ))
        self.stage_total_label = tk.Label(
            tinner,
            text=f"计划外人天合计：{int(total_extra) if total_extra.is_integer() else total_extra}"
                 f"（自动求和）",
            font=font(9), bg=CARD, fg=MUTED)
        self.stage_total_label.pack(anchor="w", pady=(px(2), px(10)))
        tk.Label(tinner, text="合计偏差说明", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        self.total_dev_text = AutoText(tinner, min_lines=2)
        self.total_dev_text.pack(fill="x", pady=(px(6), px(0)))
        self.total_dev_text.set_text(total_deviation or "")
        self._update_stage_total()

        self._swap(screen)

    def _update_stage_total(self):
        total = 0.0
        for var in getattr(self, "stage_extra_vars", {}).values():
            try:
                total += float(var.get() or 0)
            except (TypeError, ValueError):
                continue
        label = getattr(self, "stage_total_label", None)
        if label is not None and label.winfo_exists():
            text = int(total) if total.is_integer() else total
            label.configure(text=f"计划外人天合计：{text}（自动求和）")

    def _save_stage_summary(self, name):
        values = {}
        for stage, var in self.stage_extra_vars.items():
            text = var.get().strip()
            if text:
                try:
                    number = float(text)
                except ValueError:
                    messagebox.showerror("数字无效", f"「{stage}」的计划外人天必须是数字。")
                    return
                if number < 0:
                    messagebox.showerror("数字无效", f"「{stage}」的计划外人天不能为负数。")
                    return
            values[stage] = {
                "extra_days": text,
                "deviation": self.stage_dev_texts[stage].get_text(),
            }
        try:
            core.save_stage_summary(name, values, self.total_dev_text.get_text())
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        self.show_project(name, flash="阶段汇总已保存")

    def _delete_daily_report(self, name):
        records = core.read_records(name)
        if not records:
            messagebox.showinfo("没有日报", "该项目还没有已填写的日报。")
            return
        dates = {r["date"] for r in records}
        rest = {r["date"] for r in records if r.get("rest")}
        initial = records[-1]["date"]

        def picked(date):
            if not messagebox.askyesno(
                    "删除日报",
                    f"确定删除 {fmt_date(date)} 的日报吗？\n"
                    "删除后可以通过「日报补写」重新填写，默认沿用前一天内容。"):
                return
            try:
                core.delete_record(name, date)
            except Exception as exc:
                messagebox.showerror("删除失败", str(exc))
                return
            self.show_project(name, flash=f"已删除 {fmt_date(date)} 日报，可通过日报补写重新填写")

        CalendarDialog(
            self, picked, initial=initial, enabled=dates, written=dates, rest=rest,
            title="删除指定日报", hint="仅可选择已填写的日报；删除后可用日报补写重新填写。",
        )

    def _delete_project(self, name):
        if not messagebox.askyesno(
            "删除项目",
            f"确定删除项目「{name}」？\n台账、业务完成情况表和全部日报记录都会删除，且不可恢复。",
        ):
            return
        try:
            core.delete_project(name)
        except Exception as exc:
            messagebox.showerror("删除失败", str(exc))
            return
        self.show_projects(flash=f"已删除项目「{name}」")

    def _export_records(self, name):
        try:
            records = core.read_records(name)
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        if not records:
            messagebox.showinfo("无法导出", "该项目还没有日报记录，先填写后再导出。")
            return
        dest = filedialog.asksaveasfilename(
            title="导出为导入模板格式",
            defaultextension=".xlsx",
            initialfile=f"{name}日报_导入.xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if not dest:
            return
        try:
            core.export_records(name, dest)
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        self.show_project(name, flash=f"已导出 {len(records)} 天日报到 {os.path.basename(dest)}")

    def _open_business(self, name):
        try:
            path = core.ensure_business(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            return
        self._open_file(path)

    def _open_folder(self, path):
        path = str(path)
        if not os.path.exists(path):
            messagebox.showerror("打开失败", f"文件夹不存在：{path}")
            return
        try:
            os.startfile(path)
        except Exception:
            try:
                self.clipboard_clear()
                self.clipboard_append(str(path))
            except tk.TclError:
                pass
            messagebox.showinfo(
                "台账位置",
                f"资源管理器未能打开。路径已复制到剪贴板：\n\n{path}")

    # ------------------------------------------------------------------ 日期工具
    def _pick_date(self, var: tk.StringVar, on_pick=None):
        initial = core.parse_date(var.get()) or dt.date.today()

        def picked(date):
            var.set(fmt_date(date))
            if on_pick:
                on_pick(date)

        CalendarDialog(self, picked, initial=initial, title="选择日期")

    def _pick_edit_date(self, name):
        records = core.read_records(name)
        meta = core.load_meta(name)
        entry = core.parse_date(core.effective_entry_date(meta, records))
        today = dt.date.today()
        start = entry or (records[0]["date"] if records else today)
        if start > today:
            messagebox.showinfo("暂不可补写", "入场时间在未来，当前没有可补写的日期。")
            return
        enabled = {start + dt.timedelta(days=i) for i in range((today - start).days + 1)}
        # 先跳到最近可写的日期（今天），而不是最后一条记录（可能在未来）
        initial = today
        written = {r["date"] for r in records if not r.get("rest")}
        rest = {r["date"] for r in records if r.get("rest")}

        def picked(date):
            exists = core.get_record(name, date) is not None
            self.show_form(name, "edit" if exists else "backfill", date)

        CalendarDialog(
            self, picked, initial=initial, enabled=enabled, title="选择补写日期",
            hint="橙色：已填写；绿色：未填写可补；蓝色：休息日。",
            written=written, rest=rest,
        )

    # ------------------------------------------------------------------ 日报表单
    def show_form(self, name: str, mode: str = "today", date: dt.date | None = None):
        try:
            meta = core.load_meta(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            self.show_projects()
            return

        read_only = mode == "edit"
        fixed_date = mode in ("edit", "backfill")
        target_date = date or dt.date.today()
        existing = core.get_record(name, target_date)
        title = "日报补写" if mode != "today" else "今日日报填写"

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(
            screen,
            title,
            f"{name}　·　" + ("补写历史日报（出勤人员不可修改）" if read_only
                              else "补写历史日报（可录入出勤）" if mode == "backfill"
                              else "填写后写入 Excel 台账"),
            back=lambda: self.show_project(name),
        )
        header.pack(fill="x", padx=px(40), pady=(px(24), px(0)))

        bar = tk.Frame(screen, bg=CARD, highlightthickness=1,
                       highlightbackground=BORDER)
        bar.pack(side="bottom", fill="x")
        bar_inner = tk.Frame(bar, bg=CARD, padx=px(32), pady=px(12))
        bar_inner.pack(fill="x")
        self.form_hint = tk.Label(bar_inner, text="", font=font(9), bg=CARD, fg=MUTED)
        self.form_hint.pack(side="left")
        make_button(bar_inner, "保存日报", self._save_form, kind="primary",
                    padx=px(22), pady=px(8)).pack(side="right")
        make_button(bar_inner, "取消", lambda: self.show_project(name), kind="secondary",
                    padx=px(14), pady=px(8)).pack(side="right", padx=(px(0), px(10)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(14), px(16)))
        self.form_scroll = scroll
        card = Card(scroll.body)
        card.pack(fill="x")
        inner = tk.Frame(card, bg=CARD, padx=px(28), pady=px(24))
        inner.pack(fill="x")
        cols = tk.Frame(inner, bg=CARD)
        cols.pack(fill="x")

        side = tk.Frame(cols, bg=CARD, width=px(232))
        side.pack(side="right", fill="y", padx=(px(26), px(0)))
        side.pack_propagate(False)
        main = tk.Frame(cols, bg=CARD)
        main.pack(side="left", fill="x", expand=True)

        tk.Label(side, text="填写说明", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        side_tip = (
            "每行可容纳 35 个以上中文字符，\n"
            "内容多时输入框自动增高。\n\n"
            "除日期外默认沿用前一天内容，\n"
            "可直接修改。\n\n"
            "出勤人员：在项目详情「人员管理」\n"
            "添加/删除；填写页直接拖到\n"
            "白班/夜班行，双击可快速移动。\n\n"
            "未安排人员视为休息，\n"
            "不写入台账。\n\n"
            "保存后立即写入 Excel 台账。"
        )
        tk.Label(side, text=side_tip, font=font(9), bg=CARD, fg=MUTED,
                 justify="left", wraplength=px(232)).pack(anchor="w", pady=(px(10), px(0)))


        self.form_project = name
        self.form_mode = mode
        self.form_date = target_date
        self.date_var = tk.StringVar(value=fmt_date(target_date))
        self.stage_var = tk.StringVar(value=(existing or {}).get("stage") or meta.get("stage") or core.STAGES[0])
        self.shift_var = tk.BooleanVar(value=bool((existing or {}).get("shift")))
        self.members = list(meta.get("members") or [])
        self.active_names = core.active_members(name)

        # 1 今日日期
        self._form_row(main, "1  今日日期")
        date_line = tk.Frame(main, bg=CARD)
        date_line.pack(fill="x", pady=(px(6), px(16)))
        self.date_entry = tk.Entry(date_line, textvariable=self.date_var, font=font(11),
                                   width=16, relief="flat", highlightthickness=1,
                                   highlightbackground=BORDER, highlightcolor=ACCENT,
                                   state="disabled" if fixed_date else "normal",
                                   disabledbackground="#F3F5F9", disabledforeground=MUTED)
        self.date_entry.pack(side="left", ipady=px(5), ipadx=px(4))
        if not fixed_date:
            make_button(date_line, "选择日期", lambda: self._pick_date(self.date_var, self._date_picked),
                        kind="secondary", padx=px(10), pady=px(3)).pack(side="left", padx=(px(8), px(0)))
            make_button(date_line, "今天", self._goto_today, kind="ghost",
                        padx=px(10), pady=px(3)).pack(side="left", padx=(px(4), px(0)))
            self.date_entry.bind("<Return>", lambda _e: self._date_picked(None))
            self.date_entry.bind("<FocusOut>", lambda _e: self._date_picked(None))
        else:
            tk.Label(date_line, text="补写模式日期固定", font=font(9), bg=CARD,
                     fg=MUTED).pack(side="left", padx=(px(10), px(0)))

        # 1b 今日是否休息
        self.rest_var = tk.BooleanVar(value=bool((existing or {}).get("rest")))
        self.done_var = tk.StringVar(value=(existing or {}).get("done") or (
            "休息" if (existing or {}).get("rest")
            else (core.DONE_OPTIONS[0] if getattr(core, "DONE_OPTIONS", None) else "已完成")))
        rest_line = tk.Frame(main, bg=CARD)
        rest_line.pack(fill="x", pady=(px(0), px(14)))
        self.rest_check = ttk.Checkbutton(
            rest_line, text="今日休息（不施工）", variable=self.rest_var,
            command=self._rest_changed,
            state="disabled" if read_only else "normal")
        self.rest_check.pack(side="left")
        tk.Label(rest_line, text="勾选后下方全部标灰不可填写，保存后台账记休息",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(10), px(0)))

        # 2 项目阶段
        self._form_row(main, "2  项目阶段")
        stage_line = tk.Frame(main, bg=CARD)
        stage_line.pack(fill="x", pady=(px(6), px(16)))
        self.stage_box = ttk.Combobox(stage_line, textvariable=self.stage_var,
                                      values=core.STAGES, state="readonly",
                                      width=22, font=font(10))
        self.stage_box.pack(side="left", ipady=px(2))
        tk.Label(stage_line, text="基础实施 / 基础功能调试 / 系统业务联调 / 试运行",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(10), px(0)))

        # 3-5 文本栏
        self.text_widgets = {}
        for no, key, label in (
            ("3", "daily", "每日工作汇报"),
            ("4", "tomorrow", "明日工作内容"),
            ("5", "issue", "工作量偏差量/问题点"),
        ):
            self._form_row(main, f"{no}  {label}")
            holder = tk.Frame(main, bg=CARD)
            holder.pack(fill="x", pady=(px(6), px(16)))
            txt = AutoText(holder, min_lines=3)
            txt.pack(fill="x")
            txt.set_text((existing or {}).get(key, "") if existing else "")
            self.text_widgets[key] = txt

        # 6 白夜班
        self._form_row(main, "6  是否有白夜班")
        shift_line = tk.Frame(main, bg=CARD)
        shift_line.pack(fill="x", pady=(px(6), px(16)))
        self.shift_radios = []
        state = "disabled" if read_only else "normal"
        rb_yes = ttk.Radiobutton(shift_line, text="是", value=True, variable=self.shift_var,
                                 command=self._shift_changed, state=state)
        rb_yes.pack(side="left")
        rb_no = ttk.Radiobutton(shift_line, text="否", value=False, variable=self.shift_var,
                                command=self._shift_changed, state=state)
        rb_no.pack(side="left", padx=(px(16), px(0)))
        self.shift_radios = [rb_yes, rb_no]
        tk.Label(shift_line, text="选择“是”后出勤人员分为白班、夜班两行",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(14), px(0)))

        # 7 今日出勤人员
        self._form_row(main, "7  今日出勤人员")
        att_holder = tk.Frame(main, bg=CARD)
        att_holder.pack(fill="x", pady=(px(8), px(16)))
        self.attendance = AttendancePicker(
            att_holder,
            members=self.active_names,
            shift=self.shift_var.get(),
            readonly=read_only,
            on_change=self._update_count,
        )
        self.attendance.pack(fill="x")

        # 8 明日出勤人员（只用于复制，不写入台账）
        self._form_row(main, "8  明日出勤人员")
        tm_holder = tk.Frame(main, bg=CARD)
        tm_holder.pack(fill="x", pady=(px(8), px(16)))
        self.tomorrow_attendance = AttendancePicker(
            tm_holder,
            members=self.active_names,
            shift=self.shift_var.get(),
            readonly=read_only,
        )
        self.tomorrow_attendance.pack(fill="x")

        # 9 完成状态（写入台账「是否完成」列）
        self._form_row(main, "9  完成状态")
        done_line = tk.Frame(main, bg=CARD)
        done_line.pack(fill="x", pady=(px(6), px(16)))
        self.done_choices = list(getattr(core, "DONE_OPTIONS", ("已完成", "进行中", "未完成")))
        existing_done = (existing or {}).get("done")
        if existing_done and existing_done not in self.done_choices and not (existing or {}).get("rest"):
            self.done_choices = [existing_done] + self.done_choices
        self.done_box = ttk.Combobox(done_line, textvariable=self.done_var, values=self.done_choices,
                                     state="disabled" if read_only else "readonly",
                                     width=14, font=font(10))
        self.done_box.pack(side="left", ipady=px(2))
        tk.Label(done_line, text="写入台账「是否完成」列；勾了休息日固定为「休息」",
                 font=font(9), bg=CARD, fg=MUTED).pack(side="left", padx=(px(10), px(0)))

        # 10 自动统计
        self._form_row(main, "10  自动统计")
        self.count_label = tk.Label(main, text="", font=font(12, bold=True),
                                    bg=CARD, fg=ACCENT_DARK)
        self.count_label.pack(anchor="w", pady=(px(2), px(4)))

        self._swap(screen)

        if read_only:
            if existing:
                self.attendance.set_data(existing["shift"], existing["day_names"],
                                         existing["night_names"])
                self.tomorrow_attendance.set_data(
                    existing.get("tomorrow_shift", False),
                    existing.get("tomorrow_day", []),
                    existing.get("tomorrow_night", []))
                self.form_hint.configure(text=f"正在补写 {fmt_date(target_date)} 的日报，出勤人员保持不变",
                                         fg=MUTED)
            else:
                self.form_hint.configure(text="该日期没有日报", fg=RED)
        else:
            if existing:
                self.attendance.set_data(existing["shift"], existing["day_names"],
                                         existing["night_names"])
                self.tomorrow_attendance.set_data(
                    existing.get("tomorrow_shift", False),
                    existing.get("tomorrow_day", []),
                    existing.get("tomorrow_night", []))
                self.form_hint.configure(text=f"{fmt_date(target_date)} 已有日报，保存将更新该行", fg=ACCENT_DARK)
            else:
                prev_candidates = [r for r in core.read_records(name)
                                   if r["date"] < target_date and not r.get("rest")]
                prev = prev_candidates[-1] if prev_candidates else None
                if prev:
                    self._fill_from(prev, include_attendance=True,
                                    only_names=set(self.active_names))
                    self.form_hint.configure(
                        text=f"已沿用 {fmt_date(prev['date'])} 的内容预填，可直接修改", fg=MUTED)
                else:
                    self.form_hint.configure(text="首次填写，各栏为空", fg=MUTED)
        self._update_count()
        self._rest_snapshot = None
        self._rest_last = None
        self._rest_changed()
        self._build_copy_panel(side)

    def _build_copy_panel(self, side):
        tk.Label(side, text="复制日报", font=font(10, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w", pady=(px(16), px(6)))
        btn_line = tk.Frame(side, bg=CARD)
        btn_line.pack(fill="x", pady=(px(0), px(6)))
        self.copy_status = tk.Label(btn_line, text="", font=font(9), bg=CARD, fg=GREEN)
        self.copy_status.pack(side="left")
        make_button(btn_line, "复制日报", self._copy_report, kind="primary",
                    padx=px(10), pady=px(4)).pack(side="right")
        make_button(btn_line, "刷新", self._refresh_copy_preview, kind="ghost",
                    padx=px(7), pady=px(4)).pack(side="right", padx=(px(0), px(3)))
        box = tk.Frame(side, bg=SOFT, highlightthickness=1,
                       highlightbackground=BORDER)
        box.pack(fill="both", expand=True)
        self.copy_preview = tk.Text(
            box, height=10, font=font(9), bg=SOFT, fg=TEXT, relief="flat",
            bd=0, wrap="char", padx=px(8), pady=px(8))
        self.copy_preview.pack(fill="both", expand=True)
        self.copy_preview.insert("1.0", "填写后点「复制日报」，\n会按固定格式生成。")
        self.copy_preview.configure(state="disabled")

    def _report_copy_text(self):
        meta = core.load_meta(self.form_project)
        project = str(meta.get("name") or self.form_project)
        stage = self.stage_var.get().strip() or core.STAGES[0]
        date = core.parse_date(self.date_var.get()) or self.form_date
        return core.report_copy_text(
            project,
            stage,
            date,
            self.text_widgets["daily"].get_text(),
            self.text_widgets["tomorrow"].get_text(),
            self.text_widgets["issue"].get_text(),
            self.attendance.get_data(),
            self.tomorrow_attendance.get_data(),
        )

    def _refresh_copy_preview(self):
        text = self._report_copy_text()
        self.copy_preview.configure(state="normal")
        self.copy_preview.delete("1.0", "end")
        self.copy_preview.insert("1.0", text)
        self.copy_preview.configure(state="disabled")
        self.copy_status.configure(text="")

    def _copy_report(self):
        text = self._report_copy_text()
        self._refresh_copy_preview()
        self.clipboard_clear()
        self.clipboard_append(text)
        self.copy_status.configure(text="已复制")

    def _rest_changed(self):
        rest = bool(self.rest_var.get())
        read_only = self.form_mode == "edit"
        last = getattr(self, "_rest_last", None)
        if rest and last is False:
            # 用户从非休息切到休息：暂存原内容，取消勾选时可恢复
            self._rest_snapshot = {
                "texts": {k: self.text_widgets[k].get_text()
                          for k in ("daily", "tomorrow", "issue")},
                "stage": self.stage_var.get(),
                "shift": bool(self.shift_var.get()),
                "attendance": self.attendance.get_data(),
                "tomorrow_attendance": self.tomorrow_attendance.get_data(),
                "done": self.done_var.get(),
            }
        snapshot = None
        if not rest and last is True:
            snapshot = getattr(self, "_rest_snapshot", None)
            if snapshot:
                self.stage_var.set(snapshot["stage"])
                for key in ("daily", "tomorrow", "issue"):
                    self.text_widgets[key].set_text(snapshot["texts"][key])
                self.shift_var.set(snapshot["shift"])
                self.attendance.set_data(*snapshot["attendance"])
                self.tomorrow_attendance.set_data(*snapshot["tomorrow_attendance"])
                self.done_var.set(snapshot["done"])
        self._rest_last = rest
        self._rest_snapshot = None if rest is False else getattr(self, "_rest_snapshot", None)
        self.stage_box.configure(state="disabled" if rest else "readonly")
        if rest:
            # 休息日：界面显示清空，但保存时 rest 记录仍写「休息」占位给台账，
            # 打开休息记录时也按同样口径显示为空/不可编辑。
            for key in ("daily", "tomorrow", "issue"):
                self.text_widgets[key].set_text("")
            self.shift_var.set(False)
            self.attendance.set_data(False, [], [])
            self.tomorrow_attendance.set_data(False, [], [])
            self.done_var.set("休息")
        elif self.done_var.get().strip() == "休息":
            self.done_var.set(core.DONE_OPTIONS[0])
        if hasattr(self, "done_box"):
            if rest:
                self.done_box.configure(state="disabled")
            elif not read_only:
                self.done_box.configure(state="readonly")
        if hasattr(self, "tomorrow_attendance"):
            self.tomorrow_attendance.set_readonly(rest or read_only)
        for txt in self.text_widgets.values():
            txt.configure(state="disabled" if rest else "normal",
                          bg="#F3F5F9" if rest else CARD)
        for rb in getattr(self, "shift_radios", []):
            rb.configure(state="disabled" if (rest or read_only) else "normal")
        self.attendance.set_readonly(rest or read_only)
        if rest:
            self.count_label.configure(text="今日休息，不记人天")
        else:
            self._update_count()

    def _form_row(self, parent, label):
        row = tk.Frame(parent, bg=CARD)
        row.pack(fill="x", pady=(px(2), px(0)))
        tk.Label(row, text=label, font=font(11, bold=True), bg=CARD, fg=TEXT).pack(anchor="w")

    def _fill_from(self, record: dict, include_attendance=False, only_names=None):
        self.stage_var.set(record.get("stage") or core.STAGES[0])
        for key in ("daily", "tomorrow", "issue"):
            self.text_widgets[key].set_text(record.get(key, ""))
        self.shift_var.set(bool(record.get("shift")))
        if include_attendance:
            day = list(record.get("day_names", []))
            night = list(record.get("night_names", []))
            if only_names is not None:
                day = [m for m in day if m in only_names]
                night = [m for m in night if m in only_names]
            self.attendance.set_data(record.get("shift"), day, night)

    def _shift_changed(self):
        self.attendance.set_shift(self.shift_var.get())
        if hasattr(self, "tomorrow_attendance"):
            self.tomorrow_attendance.set_shift(self.shift_var.get())
        self._update_count()

    def _update_count(self):
        picker = getattr(self, "attendance", None)
        if picker is None:
            return
        try:
            count = picker.headcount()
            text = f"今日出勤人数：{count} 人"
            if hasattr(self, "count_label") and self.count_label.winfo_exists():
                self.count_label.configure(text=text)
        except tk.TclError:
            pass

    def _add_member(self, member: str):
        try:
            self.members = core.add_member(self.form_project, member)
        except Exception as exc:
            messagebox.showerror("添加失败", str(exc))
            return

    def _delete_member(self, member: str):
        self.members = core.remove_member(self.form_project, member)
        self.attendance.set_members(self.members)
        self.tomorrow_attendance.set_members(self.members)
        self.form_hint.configure(
            text=f"已删除出勤人员 {member}，所有日报已重算人天", fg=ACCENT_DARK)
        if hasattr(self, "copy_preview"):
            self._refresh_copy_preview()

    def _goto_today(self):
        self.date_var.set(fmt_date(dt.date.today()))
        self._date_picked(None)

    def _date_picked(self, _date):
        parsed = core.parse_date(self.date_var.get())
        if parsed is None:
            self.form_hint.configure(text="日期格式应为 YYYY-MM-DD", fg=RED)
            self.date_var.set(fmt_date(self.form_date))
            return
        if parsed == self.form_date:
            self.date_var.set(fmt_date(parsed))
            return
        self.form_date = parsed
        self.date_var.set(fmt_date(parsed))
        existing = core.get_record(self.form_project, parsed)
        self.active_names = core.active_members(self.form_project)
        self.attendance.set_members(self.active_names)
        self.tomorrow_attendance.set_members(self.active_names)
        self._rest_snapshot = None
        self._rest_last = None
        self.rest_var.set(bool((existing or {}).get("rest")))
        self._rest_changed()
        if existing:
            self._fill_from(existing, include_attendance=True)
            self.tomorrow_attendance.set_data(
                existing.get("tomorrow_shift", False),
                existing.get("tomorrow_day", []),
                existing.get("tomorrow_night", []))
            self.form_hint.configure(text=f"{fmt_date(parsed)} 已有日报，保存将更新该行", fg=ACCENT_DARK)
        else:
            self.tomorrow_attendance.set_data(self.shift_var.get(), [], [])
            prev_candidates = [r for r in core.read_records(self.form_project)
                               if r["date"] < parsed and not r.get("rest")]
            prev = prev_candidates[-1] if prev_candidates else None
            if prev:
                self._fill_from(prev, include_attendance=True,
                                only_names=set(self.active_names))
                self.form_hint.configure(
                    text=f"该日期尚无日报，已沿用 {fmt_date(prev['date'])} 的内容预填", fg=MUTED)
            else:
                for key in ("daily", "tomorrow", "issue"):
                    self.text_widgets[key].set_text("")
                self.attendance.set_data(False, [], [])
                self.stage_var.set(core.STAGES[0])
                self.form_hint.configure(text=f"{fmt_date(parsed)} 首次填写，各栏为空", fg=MUTED)
        self._rest_changed()
        self._update_count()

    def _save_form(self):
        project = self.form_project
        parsed = core.parse_date(self.date_var.get())
        if parsed is None:
            messagebox.showerror("日期无效", "请输入 YYYY-MM-DD 格式的日期。")
            return
        if self.form_mode in ("edit", "backfill") and parsed != self.form_date:
            messagebox.showerror("日期不可修改", "补写模式下日期固定。")
            return
        self.form_date = parsed

        rest = bool(self.rest_var.get())
        tomorrow = self.text_widgets["tomorrow"].get_text().strip()
        tm_shift, tm_day, tm_night = self.tomorrow_attendance.get_data()
        if rest:
            daily = "休息"
            tomorrow = ""
            issue = ""
            shift, day_names, night_names = False, [], []
        else:
            daily = self.text_widgets["daily"].get_text().strip()
            issue = self.text_widgets["issue"].get_text().strip()
            if not (daily or tomorrow or issue):
                if not messagebox.askyesno("内容为空", "三栏工作内容都为空，仍要保存吗？"):
                    return
            shift, day_names, night_names = self.attendance.get_data()
            if shift and not (day_names or night_names):
                if not messagebox.askyesno("未安排人员", "选择了白夜班但未安排出勤人员，仍要保存吗？"):
                    return

        record = {
            "date": parsed,
            "stage": self.stage_var.get().strip() or core.STAGES[0],
            "daily": daily,
            "tomorrow": tomorrow,
            "issue": issue,
            "shift": shift,
            "day_names": day_names,
            "night_names": night_names,
            "rest": rest,
            "done": "休息" if rest else (self.done_var.get().strip() or core.DONE_OPTIONS[0]),
            "tomorrow_shift": False if rest else tm_shift,
            "tomorrow_day": [] if rest else tm_day,
            "tomorrow_night": [] if rest else tm_night,
        }
        try:
            core.save_record(project, record, keep_attendance=(self.form_mode == "edit"))
        except PermissionError as exc:
            messagebox.showerror("保存失败", str(exc))
            return
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))
            return

        action = "休息" if rest else ("日报" if self.form_mode == "today" else "补写")
        self.show_project(project, flash=f"{fmt_date(parsed)} {action}提交成功")

    # ------------------------------------------------------------------ 导入
    def show_import(self, name: str):
        try:
            meta = core.load_meta(name)
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))
            self.show_projects()
            return

        screen = tk.Frame(self.container, bg=BG)
        header = self._header(screen, "其他项目日报导入", f"导入到 {name} 的台账",
                              back=lambda: self.show_project(name))
        header.pack(fill="x", padx=px(40), pady=(px(28), px(0)))

        scroll = ScrollFrame(screen)
        scroll.pack(fill="both", expand=True, padx=px(40), pady=(px(18), px(30)))
        body = scroll.body

        card = Card(body)
        card.pack(fill="x")
        inner = tk.Frame(card, bg=CARD, padx=px(30), pady=px(26))
        inner.pack(fill="x")
        tk.Label(inner, text="选择要导入的日报 Excel 文件", font=font(12, bold=True),
                 bg=CARD, fg=TEXT).pack(anchor="w")
        tk.Label(inner, text="支持本程序的导入模板，或其他列名相近的 .xlsx 日报表；相同日期的记录会自动跳过。",
                 font=font(9), bg=CARD, fg=MUTED).pack(anchor="w", pady=(px(4), px(14)))

        file_line = tk.Frame(inner, bg=CARD)
        file_line.pack(fill="x")
        self.import_var = tk.StringVar()
        entry = tk.Entry(file_line, textvariable=self.import_var, font=font(10),
                         relief="flat", highlightthickness=1,
                         highlightbackground=BORDER, highlightcolor=ACCENT)
        entry.pack(side="left", fill="x", expand=True, ipady=px(6), ipadx=px(4))
        make_button(file_line, "浏览…", self._browse_import, kind="secondary",
                    padx=px(12), pady=px(4)).pack(side="left", padx=(px(8), px(0)))

        self.import_status = tk.Label(inner, text="", font=font(9), bg=CARD, fg=MUTED,
                                      justify="left", wraplength=px(760))
        self.import_status.pack(anchor="w", pady=(px(12), px(0)))

        actions = tk.Frame(inner, bg=CARD)
        actions.pack(fill="x", pady=(px(16), px(0)))
        make_button(actions, "开始导入", self._do_import, kind="primary",
                    padx=px(18), pady=px(8)).pack(side="right")
        make_button(actions, "下载导入模板", self._download_template, kind="secondary",
                    padx=px(16), pady=px(8)).pack(side="right", padx=(px(0), px(10)))
        make_button(actions, "打开当前台账", lambda: self._open_file(core.excel_path(name)),
                    kind="ghost", padx=px(12), pady=px(8)).pack(side="left")

        tips = Card(body)
        tips.pack(fill="x", pady=(px(14), px(0)))
        tinner = tk.Frame(tips, bg=CARD, padx=px(28), pady=px(20))
        tinner.pack(fill="x")
        tk.Label(tinner, text="导入规则", font=font(11, bold=True), bg=CARD,
                 fg=TEXT).pack(anchor="w")
        rules = [
            "必需列：今日日期、每日工作汇报；其余列按表头名称自动识别。",
            "日期支持 2026/1/1、2026-01-01、2026年1月1日 等写法。",
            "同一日期已存在时保留现有记录，不覆盖。",
            "导入后出勤人员会自动加入项目人员池，便于后续拖拽安排。",
        ]
        for rule in rules:
            tk.Label(tinner, text="·  " + rule, font=font(9), bg=CARD, fg=MUTED).pack(
                anchor="w", pady=(px(6), px(0)))

        self.import_project = name
        self._swap(screen)

    def _browse_import(self):
        path = filedialog.askopenfilename(
            title="选择要导入的日报文件",
            filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")],
        )
        if path:
            self.import_var.set(path)

    def _do_import(self):
        path = self.import_var.get().strip().strip('"')
        if not path:
            self.import_status.configure(text="请先选择要导入的文件", fg=RED)
            return
        try:
            parsed, warnings = core.parse_import_file(path)
            sections = core.parse_import_sections(path)
        except Exception as exc:
            self.import_status.configure(text=f"解析失败：{exc}", fg=RED)
            return
        summary = f"解析到 {len(parsed)} 条日报（{fmt_date(parsed[0]['date'])} ~ {fmt_date(parsed[-1]['date'])}）"
        if sections.get("stages"):
            summary += f"；阶段汇总 {len(sections['stages'])} 个阶段"
        if sections.get("business"):
            summary += f"；业务完成情况 {len(sections['business'])} 行"
        if warnings:
            summary += "\n" + "\n".join(warnings[:5])
        self.import_status.configure(text=summary, fg=MUTED)
        if not messagebox.askyesno("确认导入", f"{summary}\n\n确定并入「{self.import_project}」的台账吗？"):
            self.import_status.configure(text="已取消导入", fg=MUTED)
            return
        try:
            added, skipped = core.import_records(self.import_project, parsed, sections)
        except PermissionError as exc:
            self.import_status.configure(text=str(exc), fg=RED)
            messagebox.showerror("导入失败", str(exc))
            return
        except Exception as exc:
            self.import_status.configure(text=f"导入失败：{exc}", fg=RED)
            messagebox.showerror("导入失败", str(exc))
            return
        text = f"✓ 导入完成：新增 {added} 条"
        if skipped:
            text += f"，跳过重复日期 {skipped} 条"
        self.import_status.configure(text=text, fg=GREEN)
        self.import_var.set("")

    def _download_template(self):
        dest = filedialog.asksaveasfilename(
            title="保存导入模板",
            defaultextension=".xlsx",
            initialfile=core.TEMPLATE_NAME,
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if not dest:
            return
        try:
            path = core.export_template(dest)
        except Exception as exc:
            messagebox.showerror("下载失败", str(exc))
            return
        self.import_status.configure(text=f"✓ 模板已保存到 {path}", fg=GREEN)


def run():
    app = App()
    app.mainloop()
