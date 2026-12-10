# -*- coding: utf-8 -*-
"""生成《行动项跟踪表》Excel 模板。

三个工作表：
  1. 行动项跟踪表：9 个字段（与需求逐字一致）+ 数据验证下拉 + 逾期整行标红条件格式
  2. 使用说明：字段说明、值域、校验规则、制造逾期示例的操作步骤
  3. 示例行动项：8 条虚构示例（覆盖 4 种行动类型与 5 种状态）

模板只放字段定义与校验规则，不放任何示例数据；示例单独成页，
避免被误当成真实台账。
"""
from datetime import date

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---- 字段：与需求原文逐字一致 ----
FIELDS = [
    "action_id",
    "来源复盘编号",
    "问题描述",
    "行动类型",
    "负责角色",
    "截止日期",
    "状态",
    "关联改进提案编号",
    "完成证据",
]

# 行动类型：需求原文「改 SOP / 培训 / 系统需求 / 其他」，映射为不含空格的下拉值
ACTION_TYPES = ["改 SOP","培训","系统需求","其他"]

STATUSES = ["未开始","进行中","已完成","已取消","逾期"]

ROLES = ["主持人","SOP 负责人","数据记录员","一线执行代表","会所运营负责人","系统实施团队"]

# 逾期 = 截止日期 (F) 有值且早于今天 且 状态 (G) 已填写且既不是已完成也不是已取消
# $G2<>"" 是空状态守卫：截止日已过但状态还没填的行（含整片空白行）不算逾期，避免误标红。
OVERDUE_FORMULA = ('AND($F2<>"",ISNUMBER($F2),$G2<>"",$F2<TODAY(),'
                   '$G2<>"已完成",$G2<>"已取消")')

MAX_ROW = 500
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
OVERDUE_FILL = PatternFill("solid", fgColor="FFC7CE")
OVERDUE_FONT = Font(color="9C0006")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical="top", wrap_text=True)

# 8 条虚构示例：编号、来源复盘、问题、类型、负责角色、截止日期、状态、提案编号、证据
# 日期锚定 2026-12，覆盖「未开始/进行中/已完成/已取消/逾期」五种状态
EXAMPLE_ACTIONS = [
    ("ACT-001", "RV-2026-11", "会员入会步骤 3 材料核验超时，平均 38 分钟", "改 SOP", "SOP 负责人", date(2026, 12, 20), "进行中", "IMP-011-03", "SOP v2.4 变更记录"),
    ("ACT-002", "RV-2026-11", "招商顾问对新版商机登记表字段理解不一致", "培训", "一线执行代表", date(2026, 12, 15), "已完成", "IMP-011-05", "培训签到表与测评成绩"),
    ("ACT-003", "RV-2026-11", "资源对接发起需手工复制两次企业编号", "系统需求", "系统实施团队", date(2026, 11, 28), "逾期", "IMP-011-08", "需求单 REQ-2077"),
    ("ACT-004", "RV-2026-10", "前台接待话术与新版会员权益表述不一致", "改 SOP", "SOP 负责人", date(2026, 11, 30), "已完成", "IMP-010-02", "话术卡 v3 发放记录"),
    ("ACT-005", "RV-2026-10", "月度会员回访抽样量不足，SOP 未写明抽样下限", "其他", "会所运营负责人", date(2026, 12, 30), "未开始", "IMP-010-04", "抽样细则草案"),
    ("ACT-006", "RV-2026-10", "知识库条目审核缺少双人复核节点", "系统需求", "系统实施团队", date(2026, 12, 25), "进行中", "IMP-010-07", "测试环境复核流回执"),
    ("ACT-007", "RV-2026-11", "一线执行代表反映打卡节点过多，建议合并 2 个节点", "其他", "一线执行代表", date(2026, 12, 10), "已取消", "IMP-011-09", "表决留档：与合规要求冲突"),
    ("ACT-008", "RV-2026-11", "线上活动报名步骤 5 与小程序字段不一致", "培训", "数据记录员", date(2026, 12, 5), "逾期", "IMP-011-12", "字段对照表 v1"),
]

# ---- 列宽与对齐 ----
COL_WIDTHS = [11, 14, 46, 11, 18, 13, 10, 17, 30]
DATE_COLS = {6}


def _style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"


def _validate_cell(cell, col_idx):
    cell.alignment = WRAP
    cell.border = BOX
    if col_idx in DATE_COLS:
        cell.number_format = "yyyy-mm-dd"


def build_tracker_sheet(wb):
    ws = wb.active
    ws.title = "行动项跟踪表"
    ws.append(FIELDS)
    _style_header(ws, len(FIELDS))
    for i, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # 下拉校验：行动类型 (D) 与 状态 (G)，覆盖第 2 行到 MAX_ROW 行
    dv_type = DataValidation(
        type="list",
        formula1="\"" + ",".join(ACTION_TYPES) + "\"",
        allow_blank=True,
        showDropDown=False,  # False = 显示下拉箭头（openpyxl 语义与 Excel 相反）
        showErrorMessage=True,
        errorTitle="行动类型无效",
        error="只能选择：改 SOP / 培训 / 系统需求 / 其他",
    )
    dv_type.promptTitle = "行动类型"
    dv_type.prompt = "从下拉中选择，不得手填自由文本"
    dv_type.showInputMessage = True
    ws.add_data_validation(dv_type)
    dv_type.add(f"D2:D{MAX_ROW}")

    dv_status = DataValidation(
        type="list",
        formula1="\"" + ",".join(STATUSES) + "\"",
        allow_blank=True,
        showDropDown=False,
        showErrorMessage=True,
        errorTitle="状态无效",
        error="只能选择：未开始 / 进行中 / 已完成 / 已取消 / 逾期",
    )
    dv_status.promptTitle = "状态"
    dv_status.prompt = "已完成、已取消的行不会触发逾期标红"
    dv_status.showInputMessage = True
    ws.add_data_validation(dv_status)
    dv_status.add(f"G2:G{MAX_ROW}")

    # 逾期条件格式：整行标红；公式以 A2 为锚，作用于 A2:I{MAX_ROW}，相对引用自动平移
    ws.conditional_formatting.add(
        f"A2:I{MAX_ROW}",
        FormulaRule(formula=[OVERDUE_FORMULA], fill=OVERDUE_FILL, font=OVERDUE_FONT, stopIfTrue=False),
    )

    for r in range(2, MAX_ROW + 1):
        for c in range(1, len(FIELDS) + 1):
            _validate_cell(ws.cell(row=r, column=c), c)
    return ws


HELP_ROWS = [
    ("字段", "填写要求", "值域 / 格式"),
    ("action_id", "行动项唯一编号，会后登记时按 ACT-序号 递增，不复用"),
    ("来源复盘编号", "产生该行动项的复盘会议编号，格式 RV-年-月"),
    ("问题描述", "一句话写清现象与数据，不写结论或方案"),
    ("行动类型", "下拉选择：改 SOP / 培训 / 系统需求 / 其他"),
    ("负责角色", "从参会角色中指定单一责任人，可加系统实施团队"),
    ("截止日期", "填日期值（单元格格式 yyyy-mm-dd），不填文字日期"),
    ("状态", "下拉选择：未开始 / 进行中 / 已完成 / 已取消 / 逾期"),
    ("关联改进提案编号", "来自环节 5 表决通过的提案，格式 IMP-序号-序号"),
    ("完成证据", "证据形式与位置，例如变更记录编号、签到表、需求单号"),
]

RULES_TEXT = [
    "1. 冻结首行；行动类型与状态只能下拉选择，手填其他值会被 Excel 拒绝并提示。",
    "2. 逾期自动标红（可判定谓词）：截止日期早于今天（F<TODAY()）且状态已填写（G<>\"\"）且不是「已完成」「已取消」→ 整行 A:I 标红，否则不标红。",
    "   公式原样：AND($F2<>\"\",ISNUMBER($F2),$G2<>\"\",$F2<TODAY(),$G2<>\"已完成\",$G2<>\"已取消\")；比较对象是今天，不是数值 0。",
    "   状态为空的行不标红：空白行或刚登记还没填状态的行不会被误标成逾期。",
    "3. 「逾期」状态是人工确认状态：负责人确认无法按期时手动改为「逾期」并填写新的截止日期或取消理由。",
    "4. 已逾期但状态仍为「未开始/进行中/逾期」的行都会标红，因此红行就是会上逐条过的清单。",
    "5. 示例数据只放在「示例行动项」页，正式使用时不要整页复制到跟踪表，避免虚构数据混入真实台账。",
    "6. 跟踪表页未设工作表保护；如需限制篡改，可按团队规范对 D、G 两列加保护。",
]

CHECK_STEPS = [
    "制造逾期示例：在跟踪表第 2 行填 action_id=ACT-TEST，F2 填 2026-11-30（早于当天），G2 选「进行中」，整行立即变红。",
    "验证白名单：把 G2 改为「已完成」或「已取消」，红色立即消失，证明逾期判定排除了这两个终态。",
    "验证下拉：点 D2 单元格右侧箭头，应看到 改 SOP / 培训 / 系统需求 / 其他 四项；点 G2 应看到 5 个状态。",
    "无图形界面时可用 scripts/check_workbook.py 回读规则，命令输出 DROPDOWN/OVERDUE 各项 OK。",
]


def build_help_sheet(wb):
    ws = wb.create_sheet("使用说明")
    ws.append(["《行动项跟踪表》使用说明"]);
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:C1")
    r = 3
    ws.cell(row=r, column=1, value="一、字段与值域").font = Font(bold=True)
    r += 1
    for row in HELP_ROWS:
        for c, v in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="二、校验与自动标红规则").font = Font(bold=True)
    r += 1
    for t in RULES_TEXT:
        ws.cell(row=r, column=1, value=t)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="三、3 分钟自检步骤").font = Font(bold=True)
    r += 1
    for t in CHECK_STEPS:
        ws.cell(row=r, column=1, value=t)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        r += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 40
    for row in ws.iter_rows(min_row=1, max_row=r):
        for cell in row:
            cell.alignment = WRAP
    return ws


def build_example_sheet(wb):
    ws = wb.create_sheet("示例行动项")
    ws.append(FIELDS)
    _style_header(ws, len(FIELDS))
    for i, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for a in EXAMPLE_ACTIONS:
        ws.append(list(a))
    for r in range(2, 2 + len(EXAMPLE_ACTIONS)):
        for c in range(1, len(FIELDS) + 1):
            _validate_cell(ws.cell(row=r, column=c), c)
    return ws


def build_workbook():
    wb = Workbook()
    build_tracker_sheet(wb)
    build_help_sheet(wb)
    build_example_sheet(wb)
    return wb


def main(argv=None):
    import argparse
    from pathlib import Path

    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=None)
    args = parser.parse_args(argv)
    root = Path(__file__).resolve().parents[1]
    out = Path(args.out) if args.out else root / "templates" / "action-tracker.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    build_workbook().save(out)
    print(f"written {out} bytes={out.stat().st_size}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
