# -*- coding: utf-8 -*-
"""端到端：调用验收入口，所有检查项都应为 PASS。"""
import verify


def test_agenda_checks_pass():
    verify.RESULTS.clear()
    verify.main()
    assert verify.RESULTS and all(verify.RESULTS)


def test_excel_checks_pass():
    verify.RESULTS.clear()
    verify.main_excel()
    assert len(verify.RESULTS) == 12 and all(verify.RESULTS)
