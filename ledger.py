# -*- coding: utf-8 -*-
"""按「现场管理表」的版式生成/读取项目台账。

版式：
  1. 阶段汇总表（阶段目标 / 日期 / 工作量预估 / 实际人天 / 是否完成 / 计划外人天 / 偏差原因）
  2. 项目人天统计标题行
  3. 人员人天统计（姓名 / 人天 / 参与区间）
  4. 每日台账（日期 MMDD、计划、汇报 C:E 合并、是否完成、问题点、出勤人员、人天、累计人天）
  5. 合计行
  6. 阶段总结、业务完成情况（预留手工填写）
"""
from __future__ import annotations

import datetime as dt
import math
import os
import time
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, from_excel

SHEET_PREFIX = "总日报"
HEADER_FILL = PatternFill("solid", fgColor="B8CCE4")
HEADER_FONT = Font(name="黑体", size=9)
BODY_FONT = Font(name="微软雅黑", size=9.5)
NOTE_FONT = Font(name="微软雅黑", size=8.5)
DATE_FONT = Font(name="宋体", size=9)
THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

WIDTHS = {"A": 9.5, "B": 30.0, "C": 13.0, "D": 11.0, "E": 9.0,
          "F": 7.5, "G": 26.0, "H": 19.5, "I": 7.5, "J": 9.0}

DEFAULT_STAGES = ["基础实施", "基础功能调试", "系统业务联调", "试运行"]


# --------------------------------------------------------------------------
# 工具
# --------------------------------------------------------------------------
def _md(date: dt.date) -> str:
    return f"{date.month}/{date.day}"


def _mmdd(date: dt.date) -> str:
    return f"{date.month:02d}{date.day:02d}"


def _headcount(rec: dict) -> int:
    people = set(rec.get("day_names") or []) | set(rec.get("night_names") or [])
    return len(people)


def _people_text(rec: dict) -> str:
    day = list(rec.get("day_names") or [])
    night = list(rec.get("night_names") or [])
    if rec.get("shift") and night:
        first = " ".join(day)
        second = "夜班：" + " ".join(night)
        return (first + "\n" + second).strip("\n")
    return " ".join(day + night)


def _cjk_len(text: str) -> float:
    return sum(2.0 if ord(ch) > 127 else 1.0 for ch in text)


def _lines(text, width_chars: float) -> int:
    if not text:
        return 1
    usable = max(width_chars * 0.82 - 1, 4)
    total = 0
    for para in str(text).split("\n"):
        total += max(1, math.ceil(_cjk_len(para) / usable))
    return total


def _style_range(ws, r1, c1, r2, c2, font, align, fill=None, border=True):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = font
            cell.alignment = align
            if fill is not None:
                cell.fill = fill
            if border:
                cell.border = BORDER


def _put(ws, row, col, value, font=BODY_FONT, align=LEFT, fill=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    cell.alignment = align
    if fill is not None:
        cell.fill = fill
    cell.border = BORDER
    return cell


def _merge(ws, r1, c1, r2, c2):
    if r1 == r2 and c1 == c2:
        return
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def _stage_groups(records: list[dict]) -> list[dict]:
    groups: dict[str, dict] = {}
    order: list[str] = []
    for rec in records:
        if rec.get("rest"):
            continue
        stage = (rec.get("stage") or "").strip() or "未分类"
        if stage not in groups:
            groups[stage] = {"stage": stage, "dates": [], "person_days": 0}
            order.append(stage)
        g = groups[stage]
        g["dates"].append(rec["date"])
        g["person_days"] += _headcount(rec)
    out = []
    for stage in order:
        g = groups[stage]
        out.append({
            "stage": stage,
            "start": min(g["dates"]),
            "end": max(g["dates"]),
            "days": len(g["dates"]),
            "person_days": g["person_days"],
        })
    out.sort(key=lambda x: x["start"])
    return out


def _person_rows(records: list[dict]) -> list[dict]:
    stats: dict[str, dict] = {}
    for rec in records:
        for person in set(rec.get("day_names") or []) | set(rec.get("night_names") or []):
            if not person:
                continue
            item = stats.setdefault(person, {"name": person, "days": 0,
                                             "first": rec["date"], "last": rec["date"]})
            item["days"] += 1
            item["first"] = min(item["first"], rec["date"])
            item["last"] = max(item["last"], rec["date"])
    return sorted(stats.values(), key=lambda x: (-x["days"], x["first"], x["name"]))


def _sheet_title(records: list[dict]) -> str:
    if not records:
        return SHEET_PREFIX
    return f"{SHEET_PREFIX}{_mmdd(records[0]['date'])}-{_mmdd(records[-1]['date'])}"


# --------------------------------------------------------------------------
# 写入
# --------------------------------------------------------------------------
def write_workbook(path, records: list[dict], meta: dict) -> Path:
    records = sorted(records, key=lambda r: r["date"])
    wb = Workbook()
    ws = wb.active
    ws.title = _sheet_title(records)[:31]
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    for col, width in WIDTHS.items():
        ws.column_dimensions[col].width = width

    row = _write_stage_summary(ws, records, meta)
    row = _write_stage_review(ws, row, records)
    header_row, row = _write_daily(ws, row, records)

    people_ws = wb.create_sheet("人员统计")
    _write_personnel_sheet(people_ws, records)
    _write_business_sheet(wb, meta)
    _write_extra_days_sheet(wb, meta)
    _write_weekly_sheets(wb, records, meta)

    ws.freeze_panes = f"A{header_row + 1}"
    ws.print_title_rows = f"{header_row}:{header_row}"

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    # 先写临时文件再原子替换：写到一半被打断（关窗口/断电/进程被杀）时，
    # 原台账还是完整的旧版本，不会留下半截文件。
    tmp = tmp_path_for(path)
    for attempt in range(3):
        try:
            wb.save(tmp)
            _sync_file(tmp)
            os.replace(tmp, path)
            return path
        except PermissionError:
            _discard(tmp)
            if attempt == 2:
                raise PermissionError(
                    f"无法写入 {path.name}，请先关闭正在打开该文件的 Excel 后重试。"
                )
            time.sleep(0.08)
        except Exception:
            _discard(tmp)
            raise
    return path


TMP_SUFFIX = ".writing.tmp"


def tmp_path_for(path) -> Path:
    """台账的临时写入文件路径（原子替换用，残留即代表上次写入没写完）。"""
    path = Path(path)
    return path.with_name(path.name + TMP_SUFFIX)


def _sync_file(path) -> None:
    """落盘前把临时文件刷到磁盘，缩小断电丢数据的窗口。"""
    try:
        with open(path, "rb+") as handle:
            os.fsync(handle.fileno())
    except OSError:
        pass


def _discard(path) -> None:
    try:
        Path(path).unlink()
    except OSError:
        pass


def _write_stage_summary(ws, records, meta) -> int:
    stages = _stage_groups(records)
    if not stages:
        stages = [{"stage": "—", "start": None, "end": None, "days": 0, "person_days": 0}]
    last_stage_row = 1 + len(stages)
    total_row = last_stage_row + 1
    stats_row = total_row + 1
    total_person = sum(s["person_days"] for s in stages)
    total_days = sum(s["days"] for s in stages)
    latest_stage = stages[-1]["stage"] if records else ""

    # 表头
    headers = ["阶段目标", "日期", "工作量预估\n(人天)", "实际人天", "是否完成",
               "计划外人天", "工作量偏差量以及原因分析"]
    for col, text in enumerate(headers, start=1):
        _put(ws, 1, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    _merge(ws, 1, 7, 1, 10)
    _merge(ws, 1, 1, total_row, 1)
    ws.row_dimensions[1].height = 32

    stage_summary = meta.get("stage_summary") or {}
    auto_extra = {}
    for row in meta.get("extra_days_rows") or []:
        stage = str((row or {}).get("stage", "") or "").strip()
        if not stage:
            continue
        try:
            value = float((row or {}).get("days") or 0)
        except (TypeError, ValueError):
            continue
        auto_extra[stage] = auto_extra.get(stage, 0) + value
    for i, info in enumerate(stages):
        r = 2 + i
        if info["start"]:
            label = (f"{info['stage']}（{_md(info['start'])}–{_md(info['end'])}，"
                     f"{info['days']} 个汇报日）")
        else:
            label = "暂无日报记录"
        done = "已完成" if info["start"] else "—"
        if (info["stage"] == latest_stage and records
                and records[-1]["date"] >= dt.date.today()):
            done = "进行中"
        extra = stage_summary.get(info["stage"], {})
        extra_days = auto_extra.get(info["stage"], extra.get("extra_days", ""))
        deviation = extra.get("deviation", "")
        _put(ws, r, 2, label, BODY_FONT, LEFT)
        _put(ws, r, 3, "/", BODY_FONT, CENTER)
        _put(ws, r, 4, info["person_days"], BODY_FONT, CENTER)
        _put(ws, r, 5, done, BODY_FONT, CENTER)
        _put(ws, r, 6, extra_days if extra_days not in ("", None) else None,
             BODY_FONT, CENTER)
        _put(ws, r, 7, deviation, NOTE_FONT, LEFT)
        _merge(ws, r, 7, r, 10)
        _style_range(ws, r, 7, r, 10, NOTE_FONT, LEFT)
        ws.cell(row=r, column=7, value=deviation)
        ws.row_dimensions[r].height = max(
            30, 15 * max(_lines(label, 30), _lines(deviation, 62)) + 8)

    # 合计
    if records:
        end = records[-1]["date"]
        total_label = f"合计（截止 {_md(end)}）"
    else:
        total_label = "合计"
    contract = meta.get("contract_days")
    _put(ws, total_row, 2, total_label, BODY_FONT, LEFT)
    _put(ws, total_row, 3, contract if contract not in (None, "") else "/", BODY_FONT, CENTER)
    _put(ws, total_row, 4, total_person, BODY_FONT, CENTER)
    total_done = "—"
    if records:
        total_done = "进行中" if records[-1]["date"] >= dt.date.today() else "已完成"
    _put(ws, total_row, 5, total_done, BODY_FONT, CENTER)
    numeric = []
    for info in stages:
        value = (stage_summary.get(info["stage"], {}) or {}).get("extra_days")
        if isinstance(value, (int, float)):
            numeric.append(value)
    total_extra = sum(numeric) if numeric else None
    _put(ws, total_row, 6, total_extra, BODY_FONT, CENTER)
    total_dev = (stage_summary.get("__total__", {}) or {}).get("deviation", "")
    _put(ws, total_row, 7, total_dev, NOTE_FONT, LEFT)
    _merge(ws, total_row, 7, total_row, 10)
    _style_range(ws, total_row, 7, total_row, 10, NOTE_FONT, LEFT)
    ws.cell(row=total_row, column=7, value=total_dev)
    ws.row_dimensions[total_row].height = max(30, 15 * _lines(total_dev, 62) + 8)

    # 人天统计标题
    if records:
        span = f"{_md(records[0]['date'])}–{_md(records[-1]['date'])}"
        stats_text = (f"项目人天统计(总计：{total_person} 人天)"
                      f"（项目已用:{total_person} 人天；{span} 共 {total_days} 个汇报日）")
    else:
        stats_text = "项目人天统计(总计：0 人天)"
    _merge(ws, stats_row, 1, stats_row, 10)
    _style_range(ws, stats_row, 1, stats_row, 10, HEADER_FONT, LEFT, HEADER_FILL)
    ws.cell(row=stats_row, column=1, value=stats_text)
    ws.row_dimensions[stats_row].height = 20
    return stats_row


def _write_personnel_sheet(ws, records):
    """人员出勤统计单独成表，避免人数多时把日报挤出主表。"""
    people = _person_rows(records)
    total_days = len(records)
    total_person = sum(p["days"] for p in people)
    if not people:
        people = [{"name": "—", "days": 0, "first": None, "last": None}]

    ws.title = "人员统计"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 58

    title_row = 1
    _merge(ws, title_row, 1, title_row, 3)
    _style_range(ws, title_row, 1, title_row, 3, HEADER_FONT, LEFT, HEADER_FILL)
    ws.cell(row=title_row, column=1,
            value=f"人员出勤统计（共 {len(people)} 人 / {total_person} 人天 / {total_days} 个汇报日）")
    ws.row_dimensions[title_row].height = 22

    header = 2
    _put(ws, header, 1, "姓名", HEADER_FONT, CENTER, HEADER_FILL)
    _put(ws, header, 2, "人天", HEADER_FONT, CENTER, HEADER_FILL)
    _put(ws, header, 3, "出勤备注（参与区间）", HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[header].height = 20

    for i, person in enumerate(people):
        r = header + 1 + i
        _put(ws, r, 1, person["name"], BODY_FONT, CENTER)
        _put(ws, r, 2, person["days"], BODY_FONT, CENTER)
        if person["first"]:
            note = (f"{_md(person['first'])}–{_md(person['last'])} "
                    f"出勤 {person['days']} 天")
        else:
            note = "—"
        _put(ws, r, 3, note, NOTE_FONT, LEFT)
        ws.row_dimensions[r].height = 18

    total_row = header + len(people) + 1
    _put(ws, total_row, 1, "合计", BODY_FONT, CENTER)
    _put(ws, total_row, 2, total_person, BODY_FONT, CENTER)
    _put(ws, total_row, 3,
         f"{total_person} 人次 / {total_days} 个汇报日"
         f"（按「今日出勤人员」一人一天累计，不含明日出勤人员）",
         NOTE_FONT, LEFT)
    ws.row_dimensions[total_row].height = 22
    ws.freeze_panes = "A3"


def _write_daily(ws, start_row, records) -> tuple[int, int]:
    header = start_row + 1
    headers = ["日期", "每日工作计划\n(前一日“明日工作内容”)", "每日工作汇报",
               None, None, "是否完成", "工作量偏差量/问题点", "出勤人员", "人天", "累计人天"]
    for col, text in enumerate(headers, start=1):
        if text is None:
            continue
        _put(ws, header, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    _merge(ws, header, 3, header, 5)
    _style_range(ws, header, 3, header, 5, HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[header].height = 34

    cumulative = 0
    previous = None
    work_days = 0
    for i, rec in enumerate(records):
        r = header + 1 + i
        is_rest = bool(rec.get("rest"))
        plan = ""
        if previous and (rec["date"] - previous["date"]).days <= 7:
            plan = previous.get("tomorrow") or ""
        plan = plan or "/"
        if is_rest:
            report = "休息"
            issue = "/"
            people = "无"
            count = 0
            done = "/"
        else:
            report = rec.get("daily") or "/"
            issue = rec.get("issue") or "/"
            people = _people_text(rec) or "/"
            count = _headcount(rec)
            done = rec.get("done") or "已完成"
            work_days += 1
        cumulative += count

        cell = _put(ws, r, 1, rec["date"], DATE_FONT, CENTER)
        cell.number_format = "mmdd"
        _put(ws, r, 2, plan, NOTE_FONT, LEFT)
        _put(ws, r, 3, report, NOTE_FONT, LEFT)
        _merge(ws, r, 3, r, 5)
        _style_range(ws, r, 3, r, 5, NOTE_FONT, LEFT)
        _put(ws, r, 6, done, DATE_FONT, CENTER)
        _put(ws, r, 7, issue, NOTE_FONT, LEFT)
        _put(ws, r, 8, people, BODY_FONT, LEFT)
        _put(ws, r, 9, count, BODY_FONT, CENTER)
        _put(ws, r, 10, cumulative, BODY_FONT, CENTER)

        lines = max(_lines(plan, 30), _lines(report, 33), _lines(issue, 26),
                    _lines(people, 19.5))
        ws.row_dimensions[r].height = min(409, max(32, 17 * lines + 14))
        previous = rec

    total_row = header + len(records) + 1
    _put(ws, total_row, 1, f"合计（{work_days} 个汇报日）", BODY_FONT, CENTER)
    _merge(ws, total_row, 1, total_row, 8)
    _style_range(ws, total_row, 1, total_row, 8, BODY_FONT, CENTER)
    ws.cell(row=total_row, column=1, value=f"合计（{work_days} 个汇报日）")
    _put(ws, total_row, 9, cumulative, BODY_FONT, CENTER)
    _put(ws, total_row, 10, cumulative, BODY_FONT, CENTER)
    ws.row_dimensions[total_row].height = 20
    return header, total_row + 1


def _write_stage_review(ws, start_row, records):
    """阶段总结表放在日报上方，随冻结窗格一起固定。"""
    stages = _stage_groups(records)
    if not stages:
        stages = [{"stage": "—", "person_days": 0}]
    r = start_row + 1
    headers = ["阶段总结", "整体完成情况", None, None, "遗留工作/待客户", None,
               "主要问题", None, "人天", None]
    for col, text in enumerate(headers, start=1):
        if text is not None:
            _put(ws, r, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    _merge(ws, r, 2, r, 4)
    _merge(ws, r, 5, r, 6)
    _merge(ws, r, 7, r, 8)
    _merge(ws, r, 9, r, 10)
    _style_range(ws, r, 2, r, 4, HEADER_FONT, CENTER, HEADER_FILL)
    _style_range(ws, r, 5, r, 6, HEADER_FONT, CENTER, HEADER_FILL)
    _style_range(ws, r, 7, r, 8, HEADER_FONT, CENTER, HEADER_FILL)
    _style_range(ws, r, 9, r, 10, HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[r].height = 20

    for i, info in enumerate(stages):
        rr = r + 1 + i
        _put(ws, rr, 1, info["stage"], BODY_FONT, CENTER)
        _merge(ws, rr, 2, rr, 4)
        _merge(ws, rr, 5, rr, 6)
        _merge(ws, rr, 7, rr, 8)
        _merge(ws, rr, 9, rr, 10)
        _style_range(ws, rr, 2, rr, 4, NOTE_FONT, LEFT)
        _style_range(ws, rr, 5, rr, 6, NOTE_FONT, LEFT)
        _style_range(ws, rr, 7, rr, 8, NOTE_FONT, LEFT)
        _style_range(ws, rr, 9, rr, 10, BODY_FONT, CENTER)
        ws.cell(row=rr, column=9, value=f"{info['person_days']} 人天")
        ws.row_dimensions[rr].height = 42
    return r + len(stages) + 1


# --------------------------------------------------------------------------
# 读取
# --------------------------------------------------------------------------
def _parse_sheet_date(value, meta) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) in (3, 4):
        try:
            month = int(digits[:-2])
            day = int(digits[-2:])
        except ValueError:
            return None
        if not (1 <= month <= 12 and 1 <= day <= 31):
            return None
        year = dt.date.today().year
        entry = meta.get("entry_date") if meta else None
        if entry:
            try:
                year = dt.date.fromisoformat(entry).year
            except ValueError:
                pass
        try:
            return dt.date(year, month, day)
        except ValueError:
            return None
    return None


_SHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_MAX_READ_COLUMN = 12          # 台账只读到 H 列（8），留点余量；更远的列直接跳过


def _column_index(ref) -> int | None:
    """单元格坐标「AB12」→ 列号 28；只认字母前缀。"""
    number = 0
    for ch in str(ref or ""):
        if "A" <= ch <= "Z":
            number = number * 26 + (ord(ch) - 64)
        elif "a" <= ch <= "z":
            number = number * 26 + (ord(ch) - 96)
        else:
            break
    return number or None


def _shared_strings(zf, names: set) -> list[str]:
    if "xl/sharedStrings.xml" not in names:
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(_SHEET_NS + "t"))
            for si in root.iter(_SHEET_NS + "si")]


def _date_style_flags(zf, names: set) -> list[bool]:
    """cellXfs 每一档样式「是不是日期格式」，用来把日期序列号还原成日期。"""
    if "xl/styles.xml" not in names:
        return []
    root = ET.fromstring(zf.read("xl/styles.xml"))
    custom: dict = {}
    for fmt in root.iter(_SHEET_NS + "numFmt"):
        try:
            custom[int(fmt.get("numFmtId"))] = fmt.get("formatCode") or ""
        except (TypeError, ValueError):
            continue
    cellxfs = root.find(_SHEET_NS + "cellXfs")
    if cellxfs is None:
        return []
    flags: list[bool] = []
    for xf in cellxfs:
        try:
            fmt_id = int(xf.get("numFmtId") or 0)
        except (TypeError, ValueError):
            fmt_id = 0
        code = custom.get(fmt_id) or BUILTIN_FORMATS.get(fmt_id) or ""
        flags.append(bool(code) and is_date_format(code))
    return flags


def _sheet_part(target) -> str | None:
    """工作表在 zip 里的实际路径（rels 里给的是相对 xl/ 的路径）。"""
    text = str(target or "").strip()
    if not text:
        return None
    if text.startswith("/"):
        return text.lstrip("/")
    while text.startswith("../"):
        text = text[3:]
    if text.startswith("xl/"):
        return text
    return "xl/" + text


def _cell_value(cell, shared: list, date_styles: list, epoch):
    """把一档 <c> 解析成 Python 值，规则与 openpyxl 读普通工作簿一致。"""
    ctype = cell.get("t")
    if ctype == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(_SHEET_NS + "t"))
    node = cell.find(_SHEET_NS + "v")
    if node is None:
        return None
    text = node.text
    if text is None:
        return None
    if ctype == "s":
        try:
            return shared[int(text)]
        except (ValueError, IndexError):
            return None
    if ctype in ("str", "e"):
        return text
    if ctype == "b":
        return str(text).strip() == "1"
    text = str(text).strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return text
    if "e" not in text.lower() and "." not in text:
        number = int(number)
    style_id = cell.get("s")
    if style_id is not None and date_styles:
        try:
            is_date = date_styles[int(style_id)]
        except (TypeError, ValueError, IndexError):
            is_date = False
        if is_date:
            try:
                return from_excel(number, epoch)
            except (ValueError, OverflowError, TypeError):
                return number
    return number


def _parse_sheet_rows(path) -> list[list]:
    """直接解 xlsx（zip）：只解压「总日报」这一张表的 XML。"""
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("不是有效的 xlsx：缺少 xl/workbook.xml")
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels: dict = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels")):
                rels[rel.get("Id")] = rel.get("Target")
        first_part = None
        target_part = None
        for sheet in workbook.iter(_SHEET_NS + "sheet"):
            part = _sheet_part(rels.get(sheet.get(_REL_NS + "id")))
            if first_part is None:
                first_part = part
            if str(sheet.get("name") or "").startswith(SHEET_PREFIX):
                target_part = part
                break
        part = target_part or first_part
        if not part or part not in names:
            raise ValueError("找不到工作表")

        epoch = CALENDAR_WINDOWS_1900
        props = workbook.find(_SHEET_NS + "workbookPr")
        if props is not None and str(props.get("date1904") or "").strip().lower() in ("1", "true"):
            epoch = CALENDAR_MAC_1904

        shared = _shared_strings(zf, names)
        date_styles = _date_style_flags(zf, names)

        rows: list = []
        with zf.open(part) as handle:
            for _event, element in ET.iterparse(handle, events=("end",)):
                if element.tag != _SHEET_NS + "row":
                    continue
                row: list = []
                for cell in element:
                    if cell.tag != _SHEET_NS + "c":
                        continue
                    index = _column_index(cell.get("r"))
                    if index is None or index < 1 or index > _MAX_READ_COLUMN:
                        continue
                    while len(row) < index:
                        row.append(None)
                    row[index - 1] = _cell_value(cell, shared, date_styles, epoch)
                rows.append(row)
                element.clear()
    return rows


def _readonly_sheet_rows(path) -> list[list]:
    """兜底：openpyxl read_only 模式（只解析目标表，不整本加载样式）。"""
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = next((ws for ws in wb.worksheets
                      if ws.title.startswith(SHEET_PREFIX)), wb.active)
        if sheet is None:
            return []
        return [list(row) for row in sheet.iter_rows(values_only=True)]
    finally:
        try:
            wb.close()
        except Exception:  # noqa: BLE001 - 关闭失败不影响已读到的数据
            pass


def _load_sheet_rows(path) -> list[list]:
    """读出「总日报」整表的单元格值；快速通道失败时回退 openpyxl。

    1200 条日报的台账会生成 170+ 张周报工作表，整本加载要 1.8 秒，而打开台账
    只用到「总日报」一张。这里只解压该表，实测 36 毫秒（2026-12）。
    """
    try:
        rows = _parse_sheet_rows(path)
    except Exception:  # noqa: BLE001 - 任何结构异常都退回 openpyxl
        rows = None
    if rows:
        return rows
    return _readonly_sheet_rows(path)


def read_workbook(path, meta: dict | None = None) -> list[dict]:
    path = Path(path)
    if not path.exists():
        return []
    meta = meta or {}
    record_stages = meta.get("record_stages") or {}
    record_meta = meta.get("record_meta") or {}
    default_stage = meta.get("stage") or (DEFAULT_STAGES[0] if DEFAULT_STAGES else "")
    rows = _load_sheet_rows(path)
    if not rows:
        return []
    last_row = len(rows)

    def cell(row_index: int, column: int):
        """1 基坐标取单元格值，越界返回 None（等价于原 ws.cell(...).value）。"""
        if row_index < 1 or row_index > last_row:
            return None
        values = rows[row_index - 1]
        if column < 1 or column > len(values):
            return None
        return values[column - 1]

    header_row = None
    for r in range(1, min(last_row, 80) + 1):
        a = str(cell(r, 1) or "")
        c = str(cell(r, 3) or "")
        if "日期" in a and "每日工作汇报" in c:
            header_row = r
            break
    if header_row is None:
        return []

    records: list[dict] = []
    blanks = 0
    for r in range(header_row + 1, last_row + 1):
        a = cell(r, 1)
        if isinstance(a, str) and a.strip().startswith("合计"):
            break
        date = _parse_sheet_date(a, meta)
        if date is None:
            blanks += 1
            if blanks >= 2:
                break
            continue
        blanks = 0
        report = str(cell(r, 3) or "")
        done = str(cell(r, 6) or "").strip() or "已完成"
        issue = str(cell(r, 7) or "")
        people_raw = str(cell(r, 8) or "")

        day_names: list[str] = []
        night_names: list[str] = []
        for line in people_raw.splitlines() or [people_raw]:
            line = line.strip()
            if not line:
                continue
            if line.startswith("夜班"):
                body = line[2:].lstrip("：: ")
                night_names.extend(t for t in body.replace("、", " ").split() if t)
                continue
            for token in line.replace("、", " ").split():
                if not token or token == "/":
                    continue
                if "（夜）" in token or "(夜)" in token:
                    night_names.append(token.replace("（夜）", "").replace("(夜)", ""))
                elif "（白）" in token or "(白)" in token:
                    day_names.append(token.replace("（白）", "").replace("(白)", ""))
                else:
                    day_names.append(token)
        shift = bool(night_names)

        extra = record_meta.get(date.isoformat()) or {}
        records.append({
            "date": date,
            "stage": extra.get("stage") or record_stages.get(date.isoformat(), default_stage),
            "daily": report,
            "tomorrow": extra.get("tomorrow", ""),
            "issue": issue,
            "done": extra.get("done") or done,
            "shift": shift,
            "day_names": day_names,
            "night_names": night_names,
            "rest": bool(extra.get("rest")),
            "tomorrow_shift": bool(extra.get("tomorrow_shift")),
            "tomorrow_day": list(extra.get("tomorrow_day") or []),
            "tomorrow_night": list(extra.get("tomorrow_night") or []),
        })

    # B 列是“前一日制订的明日计划”，回填到前一条记录的 tomorrow
    for i, rec in enumerate(records):
        r = header_row + 1 + i
        plan = str(cell(r, 2) or "").strip()
        if i > 0 and plan and plan != "/" and not records[i - 1].get("tomorrow"):
            records[i - 1]["tomorrow"] = plan
    records.sort(key=lambda x: x["date"])
    return records


# --------------------------------------------------------------------------
# 独立的“业务完成情况”工作簿（供人工填写）
# --------------------------------------------------------------------------
BUSINESS_WIDTHS = {"A": 18.0, "B": 14.0, "C": 10.0, "D": 20.0, "E": 14.0,
                   "F": 12.0, "G": 20.0, "H": 12.0, "I": 14.0, "J": 12.0,
                   "K": 14.0, "L": 12.0}


def write_business_workbook(path, project_name: str = "", lead: str = "") -> Path:
    """生成与现场管理表底部一致的“业务完成情况”空表，供人工填写。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "业务完成情况"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, width in BUSINESS_WIDTHS.items():
        ws.column_dimensions[col].width = width

    headers = ["业务", "完成进度", None, "剩余工作", None, None,
               "问题点", None, "预计完成时间", None, "实际完成时间", None]
    for col, text in enumerate(headers, start=1):
        if text is not None:
            _put(ws, 1, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    _merge(ws, 1, 2, 1, 3)
    _merge(ws, 1, 4, 1, 6)
    _merge(ws, 1, 7, 1, 8)
    _merge(ws, 1, 9, 1, 10)
    _merge(ws, 1, 11, 1, 12)
    for c1, c2 in ((2, 3), (4, 6), (7, 8), (9, 10), (11, 12)):
        _style_range(ws, 1, c1, 1, c2, HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[1].height = 24

    for i in range(8):
        r = 2 + i
        _put(ws, r, 1, None, BODY_FONT, CENTER)
        _merge(ws, r, 2, r, 3)
        _merge(ws, r, 4, r, 6)
        _merge(ws, r, 7, r, 8)
        _merge(ws, r, 9, r, 10)
        _merge(ws, r, 11, r, 12)
        for c1, c2 in ((2, 3), (4, 6), (7, 8), (9, 10), (11, 12)):
            _style_range(ws, r, c1, r, c2, BODY_FONT, LEFT)
        ws.row_dimensions[r].height = 24

    ws.freeze_panes = "A2"
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    for attempt in range(3):
        try:
            wb.save(path)
            break
        except PermissionError:
            if attempt == 2:
                raise PermissionError(
                    f"无法写入 {path.name}，请先关闭正在打开该文件的 Excel 后重试。"
                )
    return path


WEEKDAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def _write_business_sheet(wb, meta):
    """业务完成情况作为台账内的工作表，人工填写。"""
    ws = wb.create_sheet("业务完成情况")
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, width in BUSINESS_WIDTHS.items():
        ws.column_dimensions[col].width = width

    headers = ["业务", "完成进度", None, "剩余工作", None, None,
               "问题点", None, "预计完成时间", None, "实际完成时间", None]
    for col, text in enumerate(headers, start=1):
        if text is not None:
            _put(ws, 1, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    for c1, c2 in ((2, 3), (4, 6), (7, 8), (9, 10), (11, 12)):
        _merge(ws, 1, c1, 1, c2)
        _style_range(ws, 1, c1, 1, c2, HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[1].height = 24

    rows = meta.get("business_rows") or []
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) and isinstance(rows[i], dict) else {}
        r = 2 + i
        actual = row.get("actual_finish", "") or row.get("finish", "")
        values = [(1, row.get("business", "")), (2, row.get("progress", "")),
                  (4, row.get("remaining", "")), (7, row.get("issue", "")),
                  (9, row.get("plan_finish", "")), (11, actual)]
        for col, value in values:
            _put(ws, r, col, value or None, BODY_FONT,
                 LEFT if col in (4, 7) else CENTER)
        for c1, c2 in ((2, 3), (4, 6), (7, 8), (9, 10), (11, 12)):
            _merge(ws, r, c1, r, c2)
            _style_range(ws, r, c1, r, c2, BODY_FONT, LEFT if c1 in (4, 7) else CENTER)
        ws.row_dimensions[r].height = 30
    ws.freeze_panes = "A2"


EXTRA_DAYS_WIDTHS = {"A": 18.0, "B": 32.0, "C": 16.0}


def _write_extra_days_sheet(wb, meta):
    """计划外人天明细：项目阶段、业务名称、计划外人天损耗。"""
    ws = wb.create_sheet("计划外人天")
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, width in EXTRA_DAYS_WIDTHS.items():
        ws.column_dimensions[col].width = width

    headers = ["项目阶段", "业务名称", "计划外人天损耗"]
    for col, text in enumerate(headers, start=1):
        _put(ws, 1, col, text, HEADER_FONT, CENTER, HEADER_FILL)
    ws.row_dimensions[1].height = 24

    rows = meta.get("extra_days_rows") or []
    total = 0
    for i in range(max(1, len(rows))):
        row = rows[i] if i < len(rows) and isinstance(rows[i], dict) else {}
        r = 2 + i
        _put(ws, r, 1, row.get("stage", "") or None, BODY_FONT, LEFT)
        _put(ws, r, 2, row.get("business", "") or None, BODY_FONT, LEFT)
        value = row.get("days", "")
        if value not in ("", None):
            try:
                total += float(value)
            except (TypeError, ValueError):
                pass
        _put(ws, r, 3, value if value not in ("", None) else None, BODY_FONT, CENTER)
        ws.row_dimensions[r].height = 28

    total_row = 2 + max(1, len(rows))
    _merge(ws, total_row, 1, total_row, 2)
    _put(ws, total_row, 1, "合计", BODY_FONT, CENTER, HEADER_FILL)
    _style_range(ws, total_row, 1, total_row, 2, BODY_FONT, CENTER, HEADER_FILL)
    total_value = int(total) if float(total).is_integer() else round(total, 2)
    _put(ws, total_row, 3, total_value, BODY_FONT, CENTER, HEADER_FILL)
    ws.freeze_panes = "A2"


def _style_week_blank(ws, r):
    _put(ws, r, 3, None, NOTE_FONT, LEFT)
    _merge(ws, r, 4, r, 7)
    _style_range(ws, r, 4, r, 7, NOTE_FONT, LEFT)
    for col in range(8, 13):
        _put(ws, r, col, None, BODY_FONT, CENTER)
    ws.row_dimensions[r].height = 24


def _write_weekly_sheets(wb, records, meta):
    """每个自然周（周一至周日）一张周报工作表。

    过去未填写的日期出勤记“休息”，未来未填写的日期留空。
    """
    if not records:
        return
    today = dt.date.today()
    entry = None
    try:
        entry = dt.date.fromisoformat(meta.get("entry_date") or "")
    except ValueError:
        entry = None

    by_date = {r["date"]: r for r in records}
    plans = {}
    previous = None
    for rec in records:
        plan = ""
        if previous and (rec["date"] - previous["date"]).days <= 7:
            plan = previous.get("tomorrow") or ""
        plans[rec["date"]] = plan or "/"
        previous = rec

    cumulative = {}
    running = 0
    for rec in records:
        running += _headcount(rec)
        cumulative[rec["date"]] = running

    weeks = sorted({r["date"] - dt.timedelta(days=r["date"].weekday()) for r in records},
                   reverse=True)
    for monday in weeks:
        sunday = monday + dt.timedelta(days=6)
        title = f"周报{monday.year}.{_mmdd(monday)}-{_mmdd(sunday)}"[:31]
        ws = wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        widths = {"A": 9.5, "B": 7.0, "C": 26.0, "D": 11.0, "E": 11.0,
                  "F": 11.0, "G": 11.0, "H": 9.0, "I": 20.0,
                  "J": 18.0, "K": 8.0, "L": 9.0}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

        headers = [("A", "日期"), ("B", "星期"), ("C", "每日工作计划"),
                   ("D", "每日工作汇报"), ("H", "是否完成"),
                   ("I", "工作量偏差量/问题点"), ("J", "出勤人员"),
                   ("K", "人天"), ("L", "累计人天")]
        for col, text in headers:
            _put(ws, 1, ws[col + "1"].column, text, HEADER_FONT, CENTER, HEADER_FILL)
        _merge(ws, 1, 4, 1, 7)
        _style_range(ws, 1, 4, 1, 7, HEADER_FONT, CENTER, HEADER_FILL)
        ws.row_dimensions[1].height = 30

        week_total = 0
        last_cum = 0
        for _d, _c in cumulative.items():
            if _d < monday:
                last_cum = _c
        for offset in range(7):
            day = monday + dt.timedelta(days=offset)
            r = 2 + offset
            rec = by_date.get(day)
            _put(ws, r, 1, day, DATE_FONT, CENTER).number_format = "mmdd"
            _put(ws, r, 2, WEEKDAYS[offset], DATE_FONT, CENTER)

            if rec:
                is_rest = bool(rec.get("rest"))
                if is_rest:
                    count = 0
                    plan = "/"
                    report = "休息"
                    done = "/"
                    issue = "/"
                    people = "无"
                else:
                    count = _headcount(rec)
                    plan = plans.get(day, "/")
                    report = rec.get("daily") or "/"
                    done = rec.get("done") or "已完成"
                    issue = rec.get("issue") or "/"
                    people = _people_text(rec) or "/"
                _put(ws, r, 3, plan, NOTE_FONT, LEFT)
                _put(ws, r, 4, report, NOTE_FONT, LEFT)
                _merge(ws, r, 4, r, 7)
                _style_range(ws, r, 4, r, 7, NOTE_FONT, LEFT)
                _put(ws, r, 8, done, DATE_FONT, CENTER)
                _put(ws, r, 9, issue, NOTE_FONT, LEFT)
                _put(ws, r, 10, people, BODY_FONT, LEFT)
                _put(ws, r, 11, count, BODY_FONT, CENTER)
                last_cum = cumulative.get(day, last_cum)
                _put(ws, r, 12, last_cum, BODY_FONT, CENTER)
                week_total += count
                lines = max(_lines(plan, 26),
                            _lines(report, 44),
                            _lines(issue, 20),
                            _lines(people, 18))
                ws.row_dimensions[r].height = min(409, max(26, 15 * lines + 10))
            elif entry and day < entry:
                _style_week_blank(ws, r)
            elif day < today:
                _put(ws, r, 3, "/", NOTE_FONT, LEFT)
                _put(ws, r, 4, "休息", NOTE_FONT, LEFT)
                _merge(ws, r, 4, r, 7)
                _style_range(ws, r, 4, r, 7, NOTE_FONT, LEFT)
                _put(ws, r, 8, "/", DATE_FONT, CENTER)
                _put(ws, r, 9, "/", NOTE_FONT, LEFT)
                _put(ws, r, 10, "无", BODY_FONT, CENTER)
                _put(ws, r, 11, 0, BODY_FONT, CENTER)
                _put(ws, r, 12, last_cum, BODY_FONT, CENTER)
                ws.row_dimensions[r].height = 24
            else:
                # 今天及未来未填写：整行留空，但保留表格边框
                _style_week_blank(ws, r)

        total_row = 9
        _put(ws, total_row, 1, "本周合计", BODY_FONT, CENTER)
        _merge(ws, total_row, 1, total_row, 10)
        _style_range(ws, total_row, 1, total_row, 10, BODY_FONT, CENTER)
        ws.cell(row=total_row, column=1, value="本周合计")
        _put(ws, total_row, 11, week_total, BODY_FONT, CENTER)
        if sunday < today:
            _put(ws, total_row, 12, last_cum, BODY_FONT, CENTER)
        ws.row_dimensions[total_row].height = 20
        ws.freeze_panes = "A2"


def stage_groups(records):
    """供界面复用的阶段分组。"""
    return _stage_groups(records)
