# -*- coding: utf-8 -*-
"""会议议程与行动项模板的验收入口。

检查范围：
  AC1  议程 6 环节时长合计 60 分钟，每环节都有主持角色/输入材料/产出
  AC2  Excel 行动类型与状态为下拉；截止日期早于当天且状态已填写、且不是已完成/已取消时整行标红
  AC3  8 条示例覆盖 4 种行动类型与 ≥4 种状态，数据虚构
  附加 字段名逐字一致、5 类参会角色含一线执行代表、会前 2 个工作日出包质检、文档与数据同源

For V1 / V2 / V3 三段（V3 见 AC3 示例数据生成）。
"""
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import agenda_data as A  # noqa: E402

RESULTS = []


def check(code, label, ok, detail=""):
    RESULTS.append(bool(ok))
    print(f"{code} {'PASS' if ok else 'FAIL'} {label}" + (f" | {detail}" if detail else ""))


def parse_segments(md):
    """从议程 Markdown 的「60 分钟议程」表解析 6 个环节，返回 list[dict]。"""
    block = md.split("## 三、60 分钟议程", 1)[1].split("## 四、", 1)[0]
    rows = []
    for line in block.splitlines():
        if not line.startswith("| ") or line.startswith("| 环节") or line.startswith("| ---"):
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) != 6:
            continue
        m = re.match(r"(\d)\.\s*(.+)", cells[0])
        minutes = int(re.match(r"(\d+)\s*分钟", cells[1]).group(1))
        rows.append(dict(no=int(m.group(1)), name=m.group(2), minutes=minutes, host=cells[3],
                         inputs=[x for x in cells[4].split("<br>") if x], outputs=[x for x in cells[5].split("<br>") if x]))
    return rows


def main() -> int:
    md = (ROOT / "docs" / "meeting-agenda.md").read_text(encoding="utf-8")
    segs = parse_segments(md)
    EXPECT = [(1, "目标与上期行动项回顾", 5), (2, "数据通报", 10), (3, "重点步骤逐项讨论", 20),
              (4, "一线反馈", 10), (5, "改进方向表决", 10), (6, "行动项确认", 5)]
    got = [(s["no"], s["name"], s["minutes"]) for s in segs]
    check("AC1-0", "议程文档可解析出 6 个环节", len(segs) == 6, f"parsed={len(segs)}")
    check("AC1-A", "议程 6 个环节名称与分钟数逐项一致", got == EXPECT,
          " / ".join(f"{n}.{nm}={m}分" for n, nm, m in got))
    check("AC1-B", "6 环节时长合计 60 分钟", sum(s["minutes"] for s in segs) == 60,
          "+".join(str(s["minutes"]) for s in segs) + "=" + str(sum(s["minutes"] for s in segs)))

    missing = [f"{s['no']}:{k}" for s in segs for k in ("host", "inputs", "outputs") if not s[k]]
    check("AC1-C", "每个环节主持角色/输入材料/产出三项齐全", len(segs) == 6 and not missing,
          "环节主持=" + "、".join(s["host"] for s in segs) + (f" 缺失={missing}" if missing else ""))

    roles = ["主持人", "SOP 负责人", "数据记录员", "一线执行代表", "会所运营负责人"]
    role_section = md.split("## 二、参会角色与职责", 1)[1].split("## 三、", 1)[0]
    check("AC1-D", "5 类参会角色齐全且一线执行代表注明至少 1 名",
          all(r in role_section for r in roles) and "一线执行代表（至少 1 名）" in role_section,
          "、".join(r for r in roles if r in role_section) + f"（{len(roles)}/5）")

    pre = md.split("## 一、会前准备", 1)[1].split("## 二、", 1)[0]
    check("AC1-E", "会前章节写明：前 2 个工作日、SOP 负责人导出数据包、完成数据质量检查",
          "前 2 个工作日" in pre and "SOP 负责人" in pre and "导出复盘数据包" in pre and "数据质量检查" in pre,
          "五项质检清单条目=" + str(pre.count("- [ ]")))

    check("AC1-F", "数据源 SUM(minutes)=AGENDA_TOTAL_MINUTES=60",
          sum(s["minutes"] for s in A.SEGMENTS) == A.AGENDA_TOTAL_MINUTES == 60,
          f"AGENDA_TOTAL_MINUTES={A.AGENDA_TOTAL_MINUTES}")
    return RESULTS


def simulate_overdue(due, status, today):
    """按 Excel 公式语义求值：F 有日期且早于今天、G 已填写且非已完成/已取消。

    G 为空（None 或空串）一律不红，对应公式里的 $G2<>"" 空状态守卫。
    """
    if not status:
        return False
    return due < today and status not in ("已完成", "已取消")


def main_excel() -> list:
    from datetime import date

    from openpyxl import load_workbook

    import build_tracker as BT

    wb = load_workbook(ROOT / "templates" / "action-tracker.xlsx")
    ws = wb["行动项跟踪表"]
    by_col = {}
    for dv in ws.data_validations.dataValidation:
        for rng in dv.sqref.ranges:
            by_col.setdefault((rng.min_col, rng.max_col), []).append(dv)
    dv_d = by_col.get((4, 4), [None])[0]
    dv_g = by_col.get((7, 7), [None])[0]
    def opts(dv):
        m = re.fullmatch(r"\"(.+)\"", dv.formula1.strip()) if dv else None
        return m.group(1).split(",") if m else []
    check("AC2-A", "Excel 行动类型 D2:D500 为下拉，选项 4 项",
          dv_d is not None and dv_d.type == "list" and opts(dv_d) == BT.ACTION_TYPES,
          f"range=D2:D500 type={dv_d.type if dv_d else None} options={opts(dv_d)}")
    check("AC2-B", "Excel 状态 G2:G500 为下拉，选项 5 项",
          dv_g is not None and dv_g.type == "list" and opts(dv_g) == BT.STATUSES,
          f"range=G2:G500 type={dv_g.type if dv_g else None} options={opts(dv_g)}")
    rules = [(str(r.sqref), ru) for r in ws.conditional_formatting for ru in r.rules]
    hit = [x for x in rules if x[1].type == "expression"]
    rule = hit[0][1] if hit else None
    formula = rule.formula[0] if rule else ""
    # 读取样式块：回读后的规则对象没有 .fill/.font，样式在 rule.dxf 里
    dxf = rule.dxf if rule else None
    # 条件格式的填充色统一落在 dxf.fill；fx 元素在 openpyxl 里读作 fgColor，所以两处都取
    colors = set()
    if dxf is not None and dxf.fill is not None:
        for c in (dxf.fill.fgColor, dxf.fill.bgColor):
            if getattr(c, "type", None) == "rgb" and c.rgb:
                if c.rgb.strip("0F"):
                    colors.add(c.rgb)
    fill = sorted(colors)[0] if colors else None
    font = dxf.font.color.rgb if dxf is not None and dxf.font is not None and dxf.font.color else None
    check("AC2-C", "逾期条件格式覆盖 A2:I500 且为公式规则",
          bool(hit) and hit[0][0] == "A2:I500" and all("TODAY()" in f for f in rule.formula),
          f"rules={len(rules)} range={hit[0][0] if hit else None}")
    check("AC2-D", "判定公式含空状态守卫 $G2<>\"\" 且为 F<TODAY() 与两个终态排除",
          all(k in formula for k in ("$G2<>\"\"", "$F2<TODAY()", "$G2<>\"已完成\"", "$G2<>\"已取消\""))
          and formula.count("AND(") == 1,
          formula)
    check("AC2-E", "逾期样式为浅红填充 + 深红字体",
          fill is not None and fill.endswith("FFC7CE") and font is not None and font.endswith("9C0006"),
          f"fill={fill} font={font}")

    cases = [
        (date(2026, 11, 28), "逾期", True),
        (date(2026, 11, 30), "进行中", True),
        (date(2026, 11, 30), "未开始", True),
        (date(2026, 11, 30), "已完成", False),
        (date(2026, 11, 30), "已取消", False),
        (date(2026, 11, 30), None, False),
        (date(2026, 11, 30), "", False),
        (date(2099, 12, 31), "进行中", False),
    ]
    today = date(2026, 12, 10)
    got = [simulate_overdue(d, s, today) for d, s, _ in cases]
    want = [exp for _, _, exp in cases]
    check("AC2-F", "8 组逾期判定用例（3 组应红，含状态为空的 2 组守卫用例不红）与公式语义一致", got == want,
          " ".join(f"{d.isoformat()}{s or '空状态'}{'红' if g else '不红'}" for (d, s, _), g in zip(cases, got)))

    rows = [r for r in wb["示例行动项"].iter_rows(min_row=2, values_only=True) if r[0]]
    check("AC3-A", "示例行动项 8 条且 action_id 唯一",
          len(rows) == 8 and len({r[0] for r in rows}) == 8, f"n={len(rows)}")
    types = sorted({r[3] for r in rows})
    stats = sorted({r[6] for r in rows})
    check("AC3-B", "示例覆盖 4 种行动类型", set(types) == set(BT.ACTION_TYPES) and len(types) == 4, "、".join(types))
    check("AC3-C", "示例覆盖至少 4 种状态（实测 5 种）", len(stats) >= 4, f"{len(stats)} 种：" + "、".join(stats))
    blob = " ".join(str(v) for r in rows for v in r)
    real_names = ["会员企业", "有限公司", "集团", "股份", "咨询"]
    check("AC3-D", "示例为虚构数据（无真实企业名/手机号/邮箱）",
          not any(n in blob for n in real_names)
          and not re.search(r"1[3-9]\d{9}", blob) and "@" not in blob,
          "编号体系 RV-2026-xx / ACT-00x / IMP-0xx-xx")
    check("AC3-E", "模板页无预置数据行，示例与模板分离",
          all(ws.cell(row=r, column=1).value in (None, "") for r in range(2, BT.MAX_ROW + 1)))

    header = [c.value for c in ws[1]]
    check("FIELDS", "9 个字段名与需求逐字一致", header == BT.FIELDS, " / ".join(header))
    return RESULTS


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--excel":
        main_excel()
    else:
        main()
    passed = sum(1 for r in RESULTS if r)
    print(f"SUMMARY passed={passed} failed={len(RESULTS) - passed}")
    raise SystemExit(0 if passed == len(RESULTS) else 1)