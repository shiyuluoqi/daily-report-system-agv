# -*- coding: utf-8 -*-
"""xlsx ↔ db 比对的占位符归一化口径 —— **唯一出口**（主队 2026-12-14 裁定 2 之一）。

为什么单独成模块：
    L2 校验器（``tools/p3_equiv_db.py``）和 B1.2 的 ``core.read_records``（db 分支）
    必须用**同一份实现 + 同一张常量表**清理占位符。两处各写一套，迟早漂移。

口径裁定（主队 2026-12-14）：
    选 (b)：**库里存原值**——内存真值是 ``"/"`` 就存 ``"/"``，写库侧不做归一化，
    这样「db == 内存真值」这一层永远可证，L2 的归一化统计也才有意义；
    归一化只在**读取/比对出口**执行。

只准收窄、不许放宽：
    新增归一化类别必须先在 ``NORMALIZE_KINDS`` 里登记，并报主队批准后合入。
    目前只有两类：``slash``（空单元格写 "/"）、``rest_day``（休息日整行写「休息」）。
    夜班前缀（``shift=True`` 才写「夜班：」）**不归一化**，由校验器的 preflight 报错。
"""
from __future__ import annotations

# 文本字段里允许出现占位符的列；done 不套占位符规则（休息日在 xlsx 里写 "/"，
# 但真值走 meta 回填，通常是「已完成」）
TEXT_FIELDS = ("stage", "daily", "tomorrow", "issue")
BOOL_FIELDS = ("rest", "shift", "tomorrow_shift")
NAME_FIELDS = ("day_names", "night_names", "tomorrow_day", "tomorrow_night")

# 出勤人员里的占位符（v4.3 起所有入口都在滤，这里复述一份用于比对）
PLACEHOLDER_NAMES = frozenset({"无", "空", "-", "—", "−", "－", "–", "暂无",
                               "none", "null", "nan"})
# xlsx 里的无信息量占位文本
BLANK_TEXT = frozenset({"/", "／"})
REST_DAY_TEXT = "休息"

NORMALIZE_KINDS = {
    "slash": "空单元格写 \"/\"（daily / tomorrow / issue 列）",
    "rest_day": "休息日整行占位（日报列写「休息」）",
}


def normalize_names(values) -> list[str]:
    """人员列表统一成 list[str]：拆字符串、滤占位符与空白。"""
    if isinstance(values, str):
        values = [v for v in values.replace("、", " ").split() if v]
    return [str(v) for v in (values or [])
            if str(v).strip() and str(v) not in PLACEHOLDER_NAMES]


def is_placeholder_text(value) -> bool:
    """该文本是否是 xlsx 的**无信息量占位符**（导出/同步包断言用）。

    只认 ``/`` 这类空占位；「休息」是表意文本（休息日的日报列），不算占位符，
    它只在比对归一化（``rest_day`` 规则）里折算，读出口不会清掉它。
    """
    return str(value if value is not None else "").strip() in BLANK_TEXT


def normalize_record(rec: dict, clean: bool = True) -> tuple[dict, list[str]]:
    """把一条记录折成可比较的规范形，返回 (规范记录, 触发的归一化类别列表)。

    ``clean=False`` 时不做占位符归一化（用于统计「归一化前后差异减少量」）。
    未在 ``NORMALIZE_KINDS`` 登记的类别一律不处理——宁可报差异，也不许悄悄放宽。
    """
    rest = bool(rec.get("rest"))
    kinds: list[str] = []

    def text(field: str, value) -> str:
        raw = str(value or "").replace("\r\n", "\n").strip()
        if not clean:
            return raw
        if field == "daily" and rest and raw == REST_DAY_TEXT:
            kinds.append("rest_day")
            return ""
        if raw in BLANK_TEXT:
            kinds.append("slash")
            return ""
        return raw

    item = {field: text(field, rec.get(field)) for field in TEXT_FIELDS}
    item["done"] = str(rec.get("done") or "").replace("\r\n", "\n").strip()
    for field in BOOL_FIELDS:
        item[field] = bool(rec.get(field))
    for field in NAME_FIELDS:
        item[field] = normalize_names(rec.get(field))
    return item, kinds
