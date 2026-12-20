# -*- coding: utf-8 -*-
"""每日工作日报 —— 程序入口。"""
from __future__ import annotations

import sys
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import core  # noqa: E402
import ui  # noqa: E402
from version import __version__  # noqa: E402


def _smoke() -> int:
    """打包自检：在独立桌面创建窗口并检查关键资源，不显示到用户屏幕。"""
    import ctypes
    import datetime as dt
    import traceback
    from ctypes import wintypes

    log_path = core.BASE_DIR / "_smoke.log"
    lines = [f"time={dt.datetime.now().isoformat(timespec='seconds')}"]
    ok = True
    try:
        user32 = ctypes.windll.user32
        user32.CreateDesktopW.restype = wintypes.HANDLE
        user32.CreateDesktopW.argtypes = [
            wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p,
            wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
        ]
        desk = user32.CreateDesktopW("DSHReportSmoke", None, None, 0, 0x01FF, None)
        lines.append(f"desktop={desk}")
        if desk:
            ctypes.windll.user32.SetThreadDesktop(desk)

        app = ui.App()
        app.overrideredirect(True)
        app.update_idletasks()
        app.update()
        lines.append(f"window={app.winfo_width()}x{app.winfo_height()}")
        lines.append(f"template={core.template_path()}")
        lines.append(f"data_dir={core.DATA_DIR}")
        lines.append(f"projects={len(core.list_projects())}")

        probe = core.DATA_DIR / "_write_test.tmp"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        lines.append("data_writable=True")

        # 验证打包后的 Excel 读写链路（openpyxl 在精简依赖下仍可用）
        smoke_name = "__打包自检__"
        import shutil
        shutil.rmtree(core.project_dir(smoke_name), ignore_errors=True)
        core.create_project(smoke_name, 3, "2026-01-01", "自检")
        core.save_record(smoke_name, {
            "date": dt.date(2026, 1, 2),
            "stage": "基础实施",
            "daily": "自检内容",
            "tomorrow": "自检计划",
            "issue": "无",
            "shift": True,
            "day_names": ["甲"],
            "night_names": ["乙"],
        })
        saved = core.get_record(smoke_name, dt.date(2026, 1, 2))
        lines.append(f"excel_roundtrip={saved is not None and saved.get('daily') == '自检内容'}")
        business = core.ensure_business(smoke_name)
        lines.append(f"business_file={business.exists()}")
        business_ok = business.exists()
        shutil.rmtree(core.project_dir(smoke_name), ignore_errors=True)

        ok = (
            core.template_path() is not None
            and app.winfo_width() > 800
            and core.DATA_DIR.exists()
            and saved is not None
            and saved.get("daily") == "自检内容"
            and business_ok
        )
        app.destroy()
    except Exception:
        ok = False
        lines.append(traceback.format_exc())

    lines.append(f"ok={ok}")
    try:
        log_path.write_text("\n".join(lines), encoding="utf-8")
    except OSError:
        pass
    return 0 if ok else 2


def _diag() -> int:
    """记录 DPI 感知状态与窗口尺寸，便于排查 exe 启动环境差异。"""
    import ctypes
    lines = []
    try:
        shcore = ctypes.windll.shcore
        shcore.GetProcessDpiAwareness.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_int)]
        shcore.GetProcessDpiAwareness.restype = ctypes.c_long
        value = ctypes.c_int(-1)
        try:
            shcore.GetProcessDpiAwareness(ctypes.c_void_p(-1), ctypes.byref(value))
        except Exception as exc:
            lines.append(f"GetProcessDpiAwareness error={exc}")
        lines.append(f"awareness={value.value}")
        app = ui.App()
        app.withdraw()
        app.update_idletasks()
        lines.append(f"fpixels_1i={app.winfo_fpixels('1i')}")
        lines.append(f"tk_scaling={app.tk.call('tk', 'scaling')}")
        lines.append(f"screen={app.winfo_screenwidth()}x{app.winfo_screenheight()}")
        lines.append(f"scale={getattr(app, 'scale', None)}")
        lines.append(f"geometry={app.wm_geometry()}")
        lines.append(f"data_dir={core.DATA_DIR}")
        lines.append(f"template={core.template_path()}")
        app.destroy()
    except Exception:
        import traceback
        lines.append(traceback.format_exc())
    try:
        (core.BASE_DIR / "_diag.log").write_text("\n".join(lines), encoding="utf-8")
    except OSError:
        pass
    return 0


def _log_start() -> None:
    import datetime as dt
    import os
    try:
        (core.BASE_DIR / "_startup.log").write_text(
            f"time={dt.datetime.now().isoformat(timespec='seconds')}\n"
            f"version={__version__}\n"
            f"argv={sys.argv}\n"
            f"cwd={os.getcwd()}\n"
            f"frozen={getattr(sys, 'frozen', False)}\n"
            f"exe={sys.executable}\n",
            encoding="utf-8",
        )
    except OSError:
        pass


def main() -> None:
    _log_start()
    if "--diag" in sys.argv:
        raise SystemExit(_diag())
    if "--smoke" in sys.argv:
        raise SystemExit(_smoke())
    try:
        core.ensure_dirs()
        ui.run()
    except Exception:
        import ctypes
        import traceback
        text = traceback.format_exc()
        try:
            (core.BASE_DIR / "_error.log").write_text(text, encoding="utf-8")
        except OSError:
            pass
        try:
            ctypes.windll.user32.MessageBoxW(
                0,
                "程序启动失败，错误已记录到 _error.log。\n\n" + text[-600:],
                "每日工作日报",
                0x10,
            )
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
