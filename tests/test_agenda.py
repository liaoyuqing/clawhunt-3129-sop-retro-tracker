# -*- coding: utf-8 -*-
"""议程文档（docs/meeting-agenda.md）与数据源的一致性测试。"""
import re

import pytest

import agenda_data as A
import build_agenda
import verify


@pytest.fixture(scope="module")
def md():
    return build_agenda.render_agenda()


def test_rendered_matches_committed_file():
    from pathlib import Path
    committed = (Path(__file__).resolve().parents[1] / "docs" / "meeting-agenda.md").read_text(encoding="utf-8")
    assert build_agenda.render_agenda() == committed


def test_six_segments_in_order(md):
    segs = verify.parse_segments(md)
    assert [s["name"] for s in segs] == [s["name"] for s in A.SEGMENTS]
    assert len(segs) == 6


def test_minutes_sum_to_60(md):
    segs = verify.parse_segments(md)
    assert [s["minutes"] for s in segs] == [5, 10, 20, 10, 10, 5]
    assert sum(s["minutes"] for s in segs) == 60


@pytest.mark.parametrize("idx", range(6))
def test_each_segment_has_host_inputs_outputs(md, idx):
    s = verify.parse_segments(md)[idx]
    assert s["host"].strip()
    assert len(s["inputs"]) >= 1
    assert len(s["outputs"]) >= 1


def test_roles_include_front_line_rep(md):
    section = md.split("## 二、参会角色与职责", 1)[1].split("## 三、", 1)[0]
    for role in ["主持人", "SOP 负责人", "数据记录员", "会所运营负责人"]:
        assert f"| {role} |" in section
    assert "一线执行代表（至少 1 名）" in section


def test_pre_meeting_requirement(md):
    pre = md.split("## 一、会前准备", 1)[1].split("## 二、", 1)[0]
    assert "前 2 个工作日" in pre
    assert "SOP 负责人" in pre
    assert "导出复盘数据包" in pre
    assert "数据质量检查" in pre
    assert pre.count("- [ ]") == 5


def test_timebox_is_contiguous(md):
    segs = verify.parse_segments(md)
    boxes = re.findall(r"\| (\d\d)–(\d\d) 分 \|", md)
    assert boxes[0][0] == "00" and boxes[-1][1] == "60"
    for (a0, a1), (b0, b1) in zip(boxes, boxes[1:]):
        assert a1 == b0

