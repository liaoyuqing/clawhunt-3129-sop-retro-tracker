# -*- coding: utf-8 -*-
"""重跑全部命令并把原始输出写入 evidence/（正文与 README 引用的机器行都来自这里）。"""
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EVID = ROOT / "evidence"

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


def main() -> int:
    EVID.mkdir(exist_ok=True)
    failed = 0
    summary = []
    for name, cmd in STEPS:
        r = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
        shown = " ".join(["python"] + [c.replace(str(ROOT), ".") for c in cmd[1:]])
        out = r.stdout.replace(str(ROOT), ".")
        body = f"$ {shown}\n{out}{r.stderr}\nEXIT={r.returncode}\n"
        (EVID / f"{name}.txt").write_text(body, encoding="utf-8")
        lines = [l for l in r.stdout.strip().splitlines() if l]
        tail = [l for l in lines if l.startswith("SUMMARY")] or lines[-1:]
        last = " ".join(tail)
        summary.append(f"{name:<16} EXIT={r.returncode}  {last}")
        failed += r.returncode != 0
    text = "\n".join(summary) + f"\nFAILED_STEPS={failed}\n"
    (EVID / "summary.txt").write_text(text, encoding="utf-8")
    print(text)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())