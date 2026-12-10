# -*- coding: utf-8 -*-
"""Excel 模板回读测试：字段、下拉、逾期条件格式、示例数据。"""
import re
from datetime import date

import pytest
from openpyxl import load_workbook

import build_tracker as BT
from verify import simulate_overdue


@pytest.fixture(scope="module")
def wb(tmp_path_factory):
    p = tmp_path_factory.mktemp("tpl") / "t.xlsx"
    BT.build_workbook().save(p)
    return load_workbook(p)


def test_sheet_names(wb):
    assert wb.sheetnames == ["行动项跟踪表", "使用说明", "示例行动项"]


def test_field_names_verbatim(wb):
    assert [c.value for c in wb["行动项跟踪表"][1]] == [
        "action_id", "来源复盘编号", "问题描述", "行动类型", "负责角色",
        "截止日期", "状态", "关联改进提案编号", "完成证据"]


def _dv(ws, col):
    for dv in ws.data_validations.dataValidation:
        for rng in dv.sqref.ranges:
            if rng.min_col == rng.max_col == col:
                return dv, rng
    return None, None


def test_action_type_dropdown(wb):
    dv, rng = _dv(wb["行动项跟踪表"], 4)
    assert dv.type == "list"
    assert rng.min_row == 2 and rng.max_row == BT.MAX_ROW
    assert re.fullmatch(r'"(.+)"', dv.formula1).group(1).split(",") == ["改 SOP", "培训", "系统需求", "其他"]


def test_status_dropdown(wb):
    dv, _ = _dv(wb["行动项跟踪表"], 7)
    assert dv.type == "list"
    assert re.fullmatch(r'"(.+)"', dv.formula1).group(1).split(",") == ["未开始", "进行中", "已完成", "已取消", "逾期"]


def test_overdue_conditional_format(wb):
    ws = wb["行动项跟踪表"]
    rules = [(str(r.sqref), ru) for r in ws.conditional_formatting for ru in r.rules]
    assert len(rules) == 1
    sqref, rule = rules[0]
    assert sqref == f"A2:I{BT.MAX_ROW}"
    assert rule.type == "expression"
    f = rule.formula[0]
    assert "$F2<TODAY()" in f and "$G2<>\"\"" in f and "$G2<>\"已完成\"" in f and "$G2<>\"已取消\"" in f
    assert rule.dxf.fill.fgColor.rgb.endswith("FFC7CE")
    assert rule.dxf.font.color.rgb.endswith("9C0006")


@pytest.mark.parametrize("due,status,expect",[
    (date(2026, 11, 1), "未开始", True),
    (date(2026, 11, 1), "进行中", True),
    (date(2026, 11, 1), "逾期", True),
    (date(2026, 11, 1), "已完成", False),
    (date(2026, 11, 1), "已取消", False),
    # 空状态守卫：日期已过但状态没填 / 整片空白行，不得误标红
    (date(2026, 11, 1), None, False),
    (date(2026, 11, 1), "", False),
    (date(2026, 12, 31), "进行中", False),
])
def test_overdue_rule_semantics(due, status, expect):
    assert simulate_overdue(due, status, date(2026, 12, 10)) is expect


def test_examples_count_and_coverage(wb):
    rows = [r for r in wb["示例行动项"].iter_rows(min_row=2, values_only=True) if r[0]]
    assert len(rows) == 8
    assert {r[3] for r in rows} == {"改 SOP", "培训", "系统需求", "其他"}
    assert len({r[6] for r in rows}) >= 4
    assert len({r[0] for r in rows}) == 8


def test_examples_are_fictional(wb):
    blob = " ".join(str(v) for r in wb["示例行动项"].iter_rows(min_row=2, values_only=True) if r[0] for v in r)
    for token in ["有限公司", "集团", "股份"]:
        assert token not in blob
    assert not re.search(r"1[3-9]\d{9}", blob)
    assert "@" not in blob


def test_template_has_no_rows(wb):
    ws = wb["行动项跟踪表"]
    assert all(ws.cell(row=r, column=1).value in (None, "") for r in range(2, BT.MAX_ROW + 1))

