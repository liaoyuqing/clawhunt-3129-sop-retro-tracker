# -*- coding: utf-8 -*-
"""把示例行动项渲染成 docs/example-actions.md（表格 + 分布统计）。"""
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import build_tracker as BT  # noqa: E402


def render() -> str:
    out = ["# 示例行动项（8 条，全虚构）", "",
           "数据与 `templates/action-tracker.xlsx` 的「示例行动项」页同源（`scripts/build_tracker.py` 的 EXAMPLE_ACTIONS）。",
           "编号体系：ACT 行动项、RV 复盘会议、IMP 改进提案，均为演示用编号，不对应任何真实记录。", ""]
    out += ["| " + " | ".join(BT.FIELDS) + " |", "| " + " | ".join(["---"] * 9) + " |"]
    for a in BT.EXAMPLE_ACTIONS:
        out.append("| " + " | ".join(x.isoformat() if hasattr(x, "isoformat") else str(x) for x in a) + " |")
    out += [""]
    types = Counter(a[3] for a in BT.EXAMPLE_ACTIONS)
    stats = Counter(a[6] for a in BT.EXAMPLE_ACTIONS)
    out += ["## 覆盖度", ""]
    out.append("- 行动类型：" + "、".join(f"{k} {v} 条" for k, v in types.items()) + "（4/4）")
    out.append("- 状态：" + "、".join(f"{k} {v} 条" for k, v in stats.items()) + f"（{len(stats)}/5）")
    overdue = [a[0] for a in BT.EXAMPLE_ACTIONS if a[5].isoformat() < "2026-12-10" and a[6] not in ("已完成", "已取消")]
    out.append("- 以 2026-12-10 为「今天」时，逾期公式命中的行：" + "、".join(overdue))
    out.append("- 截止日期早于 2026-12-10 但状态为已完成/已取消、因而**不**标红的行：ACT-004（已完成）、ACT-007（已取消）")
    out.append("")
    return "\n".join(out)


def main():
    text = render()
    dst = ROOT / "docs" / "example-actions.md"
    dst.write_text(text, encoding="utf-8")
    print(f"written {dst.relative_to(ROOT).as_posix()} chars={len(text)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())