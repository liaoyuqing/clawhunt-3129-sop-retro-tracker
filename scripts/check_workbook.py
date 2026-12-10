# -*- coding: utf-8 -*-
"""回读 Excel 模板并逐项断言：字段、下拉校验、逾期条件格式、示例覆盖度。

输出每行以 PASS/FAIL 开头，末尾打印 SUMMARY passed=N failed=M，退出码 0/1。
"""
import re
import sys
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import build_tracker as BT  # noqa: E402

RESULTS = []


def check(code, label, ok, detail=""):
    RESULTS.append(ok)
    print(f"{code} {'PASS' if ok else 'FAIL'} {label}" + (f" | {detail}" if detail else ""))


def extract_list_formula(formula):
    m = re.fullmatch(r"\"(.+)\"", (formula or "").strip())
    return m.group(1).split(",") if m else []


def main() -> int:
    xlsx = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "templates" / "action-tracker.xlsx"
    wb = load_workbook(xlsx)
    print(f"WORKBOOK {xlsx.name} sheets={','.join(wb.sheetnames)}")

    ws = wb["行动项跟踪表"]
    header = [c.value for c in ws[1]]
    check("SHEET", "跟踪表 9 个字段名与需求逐字一致", header == BT.FIELDS, " / ".join(str(h) for h in header))

    def dv_for(col):
        for dv in ws.data_validations.dataValidation:
            wc = (2, ord(col) - 64)
            if any(rng.min_row <= wc[0] <= rng.max_row and rng.min_col <= wc[1] <= rng.max_col
                   for rng in dv.sqref.ranges):
                return str(dv.sqref), dv
        return None, None

    sq, dv = dv_for("D")
    opts = extract_list_formula(dv.formula1) if dv else []
    check("DROPDOWN-D", "行动类型为下拉选择且 4 项齐全", dv is not None and dv.type == "list" and opts == BT.ACTION_TYPES,
          f"range={sq} type={dv.type if dv else None} options={opts}")

    sq, dv = dv_for("G")
    opts = extract_list_formula(dv.formula1) if dv else []
    check("DROPDOWN-G", "状态为下拉选择且 5 项齐全", dv is not None and dv.type == "list" and opts == BT.STATUSES,
          f"range={sq} type={dv.type if dv else None} options={opts}")

    cf_list = []
    for rng in ws.conditional_formatting:
        for rule in rng.rules:
            cf_list.append((str(rng.sqref), rule.type, rule.formula))
    cf = [(r, t, f) for r, t, f in cf_list if t == "expression"]
    ok = len(cf) == 1 and cf[0][1] == "expression"
    formula = cf[0][2][0] if cf else ""
    check("CF-RANGE", "逾期条件格式为公式规则且覆盖 A2:I500", ok and cf[0][0] == f"A2:I{BT.MAX_ROW}", f"range={cf[0][0] if cf else None}")
    check("CF-FORMULA", "逾期判定谓词 = 截止日期早于今天(F<TODAY()) 且 状态已填写(G<>'') 且 不是已完成/已取消",
          "$F2<TODAY()" in formula and '$G2<>""' in formula and "已完成" in formula
          and "已取消" in formula and "ISNUMBER($F2)" in formula,
          formula)

    ex = wb["示例行动项"]
    rows = [r for r in ex.iter_rows(min_row=2, values_only=True) if r[0]]
    types = Counter(r[3] for r in rows)
    stats = Counter(r[6] for r in rows)
    check("EXAMPLE-COUNT", "示例行动项 8 条", len(rows) == 8, f"rows={len(rows)}")
    check("EXAMPLE-TYPES", "覆盖 4 种行动类型", set(types) == set(BT.ACTION_TYPES), str(dict(types)))
    check("EXAMPLE-STATUS", "覆盖全部 5 种状态（≥4 种即可，本单做到 5 种）", set(stats) == set(BT.STATUSES), str(dict(stats)))
    ids = [r[0] for r in rows]
    check("EXAMPLE-IDS", "action_id 唯一", len(set(ids)) == len(ids), ",".join(ids))
    check("EXAMPLE-FIELDS", "每条示例 9 个字段无空值", all(all(v not in (None, "") for v in r[:9]) for r in rows))

    empty_tracker = all(ws.cell(row=r, column=1).value in (None, "") for r in range(2, BT.MAX_ROW + 1))
    check("TEMPLATE-CLEAN", "跟踪表模板页不含数据行（示例只在示例页）", empty_tracker)

    passed = sum(1 for r in RESULTS if r)
    print(f"SUMMARY passed={passed} failed={len(RESULTS) - passed}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())