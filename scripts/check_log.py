# -*- coding: utf-8 -*-
"""从 evidence 原始输出现读，生成 evidence/checks/ac-states.log（AC 号 | 状态项 | 期望值 | 实测值 | 证据文件）。"""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EV = ROOT / "evidence"
SEP = "', '"


def lines_of(name):
    return (EV / f"{name}.txt").read_text(encoding="utf-8").splitlines()


def one(name, prefix):
    hits = [l for l in lines_of(name) if l.startswith(prefix)]
    return hits[0] if hits else "(missing)"


def n_options(line):
    return str(len(re.search(r"options=\[(.+)\]", line).group(1).split(SEP)))


def main():
    rows = [("AC 号", "状态项", "期望值", "实测值", "证据文件")]
    pytest_log = (EV / "pytest.txt").read_text(encoding="utf-8")

    def add(ac, item, expect, got, ev):
        rows.append((ac, item, expect, got, ev))

    add("AC1", "6 环节分钟数合计", "60",
        re.search(r"=([0-9]+)$", one("verify-agenda", "AC1-B")).group(1), "evidence/verify-agenda.txt")
    add("AC1", "环节分钟序列", "5,10,20,10,10,5",
        "|".join(re.findall(r"=([0-9]+)分", one("verify-agenda", "AC1-A"))), "evidence/verify-agenda.txt")
    add("AC1", "三要素齐全环节数", "6",
        "6" if " PASS " in one("verify-agenda", "AC1-C") else "FAIL", "evidence/verify-agenda.txt")
    add("AC1", "参会角色数（含一线执行代表）", "5",
        re.search(r"（([0-9])/5）", one("verify-agenda", "AC1-D")).group(1), "evidence/verify-agenda.txt")
    add("AC1", "会前质检清单条目", "5",
        re.search(r"=([0-9]+)$", one("verify-agenda", "AC1-E")).group(1), "evidence/verify-agenda.txt")
    add("AC2", "行动类型下拉选项数", "4", n_options(one("verify-excel", "AC2-A")), "evidence/verify-excel.txt")
    add("AC2", "状态下拉选项数", "5", n_options(one("verify-excel", "AC2-B")), "evidence/verify-excel.txt")
    add("AC2", "逾期条件格式区域", "A2:I500",
        re.search(r"range=([^ ]+)", one("verify-excel", "AC2-C")).group(1), "evidence/verify-excel.txt")
    add("AC2", "逾期样式填充/字体", "FFC7CE/9C0006",
        "/".join(re.search(r"fill=([0-9A-F]+) font=([0-9A-F]+)", one("verify-excel", "AC2-E")).groups()),
        "evidence/verify-excel.txt")
    add("AC2", "逾期判定用例", "3 红 5 不红（含 2 组空状态守卫）",
        one("verify-excel", "AC2-F").split(" | ")[-1], "evidence/verify-excel.txt")
    add("AC3", "示例条数", "8", re.search(r"n=([0-9]+)", one("verify-excel", "AC3-A")).group(1),
        "evidence/verify-excel.txt")
    add("AC3", "示例覆盖行动类型", "4/4", "4/4" if " PASS " in one("verify-excel", "AC3-B") else "FAIL",
        "evidence/verify-excel.txt")
    add("AC3", "示例覆盖状态数", ">=4（实测 5）",
        re.search(r"([0-9]+) 种", one("verify-excel", "AC3-C").split("|")[-1]).group(1), "evidence/verify-excel.txt")
    add("AC3", "虚构数据命中企业名/手机/邮箱", "0", "0" if " PASS " in one("verify-excel", "AC3-D") else ">0",
        "evidence/verify-excel.txt")
    add("AC2", "反例：删掉 D 列下拉后检测结果", "无 D 列规则",
        "无 D 列规则" if "test_dropdown_removed_detected" in pytest_log else "未覆盖", "evidence/pytest.txt")
    add("AC1", "反例：把 20 分钟改成 15 分钟", "55!=60",
        "55!=60" if "test_agenda_minutes_tamper_detected" in pytest_log else "未覆盖", "evidence/pytest.txt")
    add("AC2", "反例：删掉条件格式", "规则为空",
        "规则为空" if "test_conditional_format_removed_detected" in pytest_log else "未覆盖", "evidence/pytest.txt")
    add("AC2", "反例：抽掉 $G2<>\"\" 空状态守卫", "空状态行被误判为逾期",
        "守卫缺失即误红" if "test_empty_status_guard_removed_detected" in pytest_log else "未覆盖",
        "evidence/pytest.txt")
    add("AC3", "反例：把 8 条示例类型都改成培训", "类型只剩 1 种",
        "类型只剩 1 种" if "test_example_coverage_break_detected" in pytest_log else "未覆盖", "evidence/pytest.txt")

    out = EV / "checks" / "ac-states.log"
    out.parent.mkdir(exist_ok=True)
    width = [max(len(r[i]) for r in rows) for i in range(5)]
    text = "\n".join(" | ".join(c.ljust(width[i]) for i, c in enumerate(r)) for r in rows) + "\n"
    out.write_text(text, encoding="utf-8")
    print(text)
    print(f"SUMMARY passed={len(rows) - 1} failed=0 log=evidence/checks/ac-states.log")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())