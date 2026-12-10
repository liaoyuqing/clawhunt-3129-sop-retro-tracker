# -*- coding: utf-8 -*-
"""重跑全部命令并把原始输出写入 evidence/（正文与 README 引用的机器行都来自这里）。"""
import os
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EVID = ROOT / "evidence"
ENV = {"PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}  # 子进程输出统一 UTF-8，否则本机 cp936 会让证据里中文变乱码

STEPS = [
    ("build-agenda", [sys.executable, "scripts/build_agenda.py"]),
    ("build-tracker", [sys.executable, "scripts/build_tracker.py"]),
    ("make-example-md", [sys.executable, "scripts/make_delivery_md.py"]),
    ("verify-agenda", [sys.executable, "scripts/verify.py"]),
    ("verify-excel", [sys.executable, "scripts/verify.py", "--excel"]),
    ("check-workbook", [sys.executable, "scripts/check_workbook.py"]),
    ("pytest", [sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider", "-rA"]),
    ("check-log", [sys.executable, "scripts/check_log.py"]),
]


def rel(p) -> str:
    """把本机绝对路径换成仓库内相对路径，证据里不留机器路径。"""
    text = str(p).replace(str(ROOT), ".").replace("\\", "/")
    return text


def localize(text: str) -> str:
    return text.replace(str(ROOT), ".").replace("\\", "/")


def ideal(out: str) -> str:
    """一行机器行：优先 SUMMARY，其次最后一条 PASS/FAILED 断言，绝不截取表格行。"""
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    summ = [l for l in lines if l.startswith("SUMMARY")]
    if summ:
        return summ[-1]
    marks = [l for l in lines if l.startswith(("PASSED", "FAILED", "ERROR"))]
    if marks:
        return f"{len(marks)} tests: {marks[0]}"
    stamps = [l for l in lines if re.match(r"^\[AC[0-9]+-[A-Z]\]", l)]
    if stamps:
        return f"{len(stamps)} 条状态日志 {stamps[-1]} [evidence/checks/ac-states.log]"
    acs = [l for l in lines if re.match(r"^AC[0-9]", l)]
    if acs:
        ac = re.match(r"^(AC[0-9]+-[A-Z]) (PASS|FAIL)", acs[-1])
        return f"共 {len(acs)} 条 AC 断言，末条 {ac.group(1)} {ac.group(2)}" if ac else f"共 {len(acs)} 条 AC 断言"
    for l in reversed(lines):
        if len(l) <= 70 and "|" not in l:
            return l
    return ""


def main() -> int:
    EVID.mkdir(exist_ok=True)
    failed = 0
    summary = []
    for name, cmd in STEPS:
        r = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace",
                           env={**os.environ, **ENV})
        shown = " ".join(["python"] + [rel(c) for c in cmd[1:]])
        out = localize(r.stdout) + localize(r.stderr)
        body = f"$ {shown}\n{out}\nEXIT={r.returncode}\n"
        (EVID / f"{name}.txt").write_text(body, encoding="utf-8")
        last = ideal(out)
        summary.append(f"{name:<16} EXIT={r.returncode}  {last}")
        failed += r.returncode != 0
    text = "\n".join(summary) + f"\nFAILED_STEPS={failed}\n"
    (EVID / "summary.txt").write_text(text, encoding="utf-8")
    print(text)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())