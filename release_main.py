# -*- coding: utf-8 -*-
"""发布版入口：使用发布目录最外侧的「台账」作为数据目录。"""
from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
os.environ.setdefault("DAILY_REPORT_PROJECTS", str(ROOT / "台账"))
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from main import main  # noqa: E402

main()
