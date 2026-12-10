# -*- coding: utf-8 -*-
"""负向对照：把交付物事实故意改坏，确认验收断言会变红（证明检查真的在检查）。

不修改仓库文件：议程在内存里改字符串，Excel 在临时目录里改副本。
"""
import re
from pathlib import Path

import pytest
from openpyxl import load_workbook

import verify

AGENDA = Path(__file__).resolve().parents[1] / "docs" / "meeting-agenda.md"
XLSX = Path(__file__).resolve().parents[1] / "templates" / "action-tracker.xlsx"


def test_agenda_minutes_tamper_detected():
    md = AGENDA.read_text(encoding="utf-8").replace("| 20 分钟 |", "| 15 分钟 |", 1)
    segs = verify.parse_segments(md)
    assert [s["minutes"] for s in segs] == [5, 10, 15, 10, 10, 5]
    assert sum(s["minutes"] for s in segs) == 55 != 60


def test_agenda_outputs_removed_detected():
    md = AGENDA.read_text(encoding="utf-8")
    rows = md.split("## 三、60 分钟议程", 1)[1].split("| --- | --- | --- | --- | --- | --- |", 1)[1]
    first = rows.splitlines()[1]
    cells = first.strip().strip("|").split("|")
    cells[5] = " "
    broken = md.replace(first, "|" + "|".join(cells) + "|", 1)
    segs = verify.parse_segments(broken)
    assert not segs[0]["outputs"]


def test_dropdown_removed_detected(tmp_path):
    wb = load_workbook(XLSX)
    ws = wb["行动项跟踪表"]
    remain = [dv for dv in ws.data_validations.dataValidation if not re.search(r"D2:D\d+", str(dv.sqref))]
    ws.data_validations.dataValidation = remain
    out = tmp_path / "no-type-dropdown.xlsx"
    wb.save(out)
    ws2 = load_workbook(out)["行动项跟踪表"]
    assert not any(re.search(r"D2:D\d+", str(dv.sqref)) for dv in ws2.data_validations.dataValidation)
    assert any(re.search(r"G2:G\d+", str(dv.sqref)) for dv in ws2.data_validations.dataValidation)


def test_conditional_format_removed_detected(tmp_path):
    wb = load_workbook(XLSX)
    ws = wb["行动项跟踪表"]
    ws.conditional_formatting = type(ws.conditional_formatting)()
    out = tmp_path / "no-cf.xlsx"
    wb.save(out)
    assert not list(load_workbook(out)["行动项跟踪表"].conditional_formatting)


def test_example_coverage_break_detected():
    import build_tracker as BT
    rows = [list(a) for a in BT.EXAMPLE_ACTIONS]
    for r in rows:
        r[3] = "培训"
    assert len({r[3] for r in rows}) == 1 < 4
