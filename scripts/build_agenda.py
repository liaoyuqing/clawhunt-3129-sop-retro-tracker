# -*- coding: utf-8 -*-
"""把 agenda_data 渲染成 docs/meeting-agenda.md（议程 Markdown 交付物）。"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import agenda_data as A  # noqa: E402


def render_agenda() -> str:
    total = sum(s["minutes"] for s in A.SEGMENTS)
    assert total == A.AGENDA_TOTAL_MINUTES, total
    out = [f"# {A.AGENDA_TITLE}", ""]
    out += ["- 适用场景：会员空间平台 SOP 复盘例会（演练数据，均为虚构）",
            "- 会议时长：60 分钟时间盒，超时由主持人截断",
            "- 参会角色：主持人、SOP 负责人、数据记录员、一线执行代表（至少 1 名）、会所运营负责人", ""]

    out += ["## 一、会前准备（会议前 2 个工作日）", ""]
    out += [f"**硬性要求：会议前 {A.PRE_MEETING_DAYS} 个工作日，由 {A.PRE_MEETING_OWNER} 导出复盘数据包，并完成数据质量检查。**",
            "未出包或质检未通过的会议顺延，不得以口头数据开会。", ""]
    out += ["| 时间点 | 责任人 | 动作 |", "| --- | --- | --- |"]
    out += [f"| {t} | {who} | {act} |" for t, who, act in A.PRE_MEETING_STEPS]
    out += ["", "### 数据质量检查清单（五项全过才算质检完成）", ""]
    out += [f"- [ ] {c}" for c in A.QUALITY_CHECKS]
    out += [""]

    out += ["## 二、参会角色与职责", "", "| 角色 | 建议人选 | 会议职责 |", "| --- | --- | --- |"]
    out += [f"| {r} | {w} | {d} |" for r, w, d in A.ROLES]
    out += ["", "一线执行代表为强制到会角色：每个复盘周期至少 1 名当月执行 SOP 的招商顾问或前台接待到会；缺位时会议只做数据通报，行动项表决顺延。", ""]

    out += ["## 三、60 分钟议程", "",
            "| 环节 | 时长 | 时间盒 | 主持角色 | 输入材料 | 产出 |",
            "| --- | --- | --- | --- | --- | --- |"]
    t = 0
    for s in A.SEGMENTS:
        box = f"{t:02d}–{t + s['minutes']:02d} 分"
        t += s["minutes"]
        ins = "<br>".join(s["inputs"])
        outs = "<br>".join(s["outputs"])
        out.append(f"| {s['no']}. {s['name']} | {s['minutes']} 分钟 | {box} | {s['host']} | {ins} | {outs} |")
    out += ["", f"合计：{' + '.join(str(s['minutes']) for s in A.SEGMENTS)} = {total} 分钟。", ""]

    out += ["### 环节执行要点", ""]
    for s in A.SEGMENTS:
        out.append(f"- **{s['no']}. {s['name']}（{s['minutes']} 分钟，主持：{s['host']}）**：{A.RULES[s['no'] - 1]}")
    out += [""]

    out += ["## 四、执行分工", "", "| 时间点 | 负责角色 | 动作 | 交付物 |", "| --- | --- | --- | --- |"]
    out += [f"| {a} | {b} | {c} | {d} |" for a, b, c, d in A.DIVISION]
    out += ["", "## 五、会后闭环", "",
            "会后 1 个工作日内，数据记录员把行动项登记进《行动项跟踪表》（模板见 templates/action-tracker.xlsx，字段与值域见 docs/usage-guide.md）；",
            "状态为「逾期」的行必须同时给出新的截止日期或取消理由，否则视为未闭环。", ""]
    return "\n".join(out)


def main() -> int:
    text = render_agenda()
    dst = ROOT / "docs" / "meeting-agenda.md"
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(text, encoding="utf-8")
    print(f"written {dst.relative_to(ROOT).as_posix()} chars={len(text)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
