# 3129 · SOP 复盘会议议程与行动项跟踪表模板

会员空间平台（虚构演练场景）SOP 复盘模块的交付物：一份 60 分钟复盘会议标准议程、一份带下拉校验与逾期条件格式的 Excel 行动项跟踪表模板、一份使用说明，以及 8 条虚构示例行动项。所有数据均为虚构。

## 文件清单

| 路径 | 内容 |
| --- | --- |
| `docs/meeting-agenda.md` | 会议议程 Markdown：会前准备（前 2 个工作日出包+质检）、参会角色、60 分钟 6 环节议程、执行分工、会后闭环 |
| `templates/action-tracker.xlsx` | 行动项跟踪表 Excel 模板，三个工作表：行动项跟踪表 / 使用说明 / 示例行动项 |
| `docs/usage-guide.md` | 使用说明 Markdown：字段值域、校验规则、逾期自检步骤、命令行自检、常见问题 |
| `scripts/agenda_data.py` | 议程结构化数据（6 环节、角色、会前要求、分工），议程文档的唯一数据源 |
| `scripts/build_agenda.py` | 由数据源渲染 `docs/meeting-agenda.md` |
| `scripts/build_tracker.py` | 生成 `templates/action-tracker.xlsx`（字段、下拉、条件格式、8 条示例） |
| `scripts/verify.py` | 验收入口：AC1/AC2/AC3 逐项断言 + 字段名 + 参会角色 + 会前要求 |
| `scripts/check_workbook.py` | 只回读 xlsx 断言下拉与逾期规则存在（11 项） |
| `scripts/make_delivery_md.py` | 生成 `docs/example-actions.md`（8 条示例行动项的可读版） |
| `tests/` | pytest 用例：议程、模板、验收端到端、负向对照 |
| `scripts/record_evidence.py` | 重跑全部命令并把原始输出写入 `evidence/` |
| `scripts/check_log.py` | 从 evidence 现读生成 `evidence/checks/ac-states.log` |
| `evidence/` | 本次交付的命令原始输出与 checks 状态日志 |

## 环境与依赖

- Python 3.11+（实测 Python 3.11.9）
- 依赖：`openpyxl>=3.1,<4`、`pytest>=8,<9`（见 `requirements.txt`），均为纯本地库，不联网、无外部账号

```
pip install -r requirements.txt
```

## 运行（顺序是硬约束）

`verify.py` 与 `tests/` 读的是**生成物**（`docs/meeting-agenda.md`、`templates/action-tracker.xlsx`），不是数据源，所以必须先 build、再 verify：

```
python scripts/build_agenda.py      # 1. 渲染 docs/meeting-agenda.md
python scripts/build_tracker.py     # 2. 生成 templates/action-tracker.xlsx
python scripts/make_delivery_md.py  # 3. 生成示例行动项可读版 docs/example-actions.md
```

仓库里的这两个生成物是脚本产出的副本，由 `tests/test_agenda.py::test_rendered_matches_committed_file` 锁定内容一致；跳过上面的 build 直接跑 verify/pytest，只会校验已提交的副本。

## 测试与验收

```
python -m pytest                 # 全量用例 36 个，其中 6 个是负向对照
python scripts/verify.py         # AC1 + 附加议程检查，末行 SUMMARY passed=7 failed=0
python scripts/verify.py --excel # 追加 AC2/AC3 + 字段名检查，末行 SUMMARY passed=12 failed=0
python scripts/check_workbook.py # 仅回读 xlsx，末行 SUMMARY passed=11 failed=0
```

- 必跑顺序即硬约束：先 `build_agenda.py` + `build_tracker.py`，再 `verify.py` / `pytest`。议程渲染是确定性的，渲染结果与仓库副本逐字相等；xlsx 含生成时间戳，字节数每次略有不同，结构与规则由回读断言保证。

## 一键取证

```
python scripts/record_evidence.py   # 按上面的顺序重跑全部命令，写 evidence/summary.txt
```

## 关键设计

- **测试与交付物同源**：议程 Markdown 由 `agenda_data.py` 渲染，`verify.py` 再解析渲染出的 Markdown 断言 6 环节名称、分钟数与三要素，避免「文档写 60 分钟、实际不是」的一致性问题。
- **模板与示例分离**：跟踪表页只有字段名与校验规则（第 2–500 行空行预设校验），示例单独放在示例页，避免虚构数据混入真实台账。
- **逾期判定**：条件格式为公式规则，作用 A2:I500。可判定谓词：`截止日期早于今天（F<TODAY()）且状态已填写（G<>""）且不是「已完成」「已取消」→ 整行 A:I 标红`，否则不标红。状态为空的空白行不会被误标。完整公式原样如下：

```
AND($F2<>"",ISNUMBER($F2),$G2<>"",$F2<TODAY(),$G2<>"已完成",$G2<>"已取消")
```

命中时整行浅红填充（FFC7CE）+ 深红字体（9C0006）。日期列 F 是标准日期值，此处的比较对象是今天（TODAY()），不是数值 0。
- **Excel 列名前缀**：逾期公式里的 `$F2`、`$G2` 是 Excel 列字母引用，与需求字段名无关；字段名以跟踪表第 1 行为准。

## 对接点

本单不依赖其它工单接口。真实上线时只需替换两处数据来源：复盘数据包（由 SOP 工作台导出）与改进提案编号（来自议程第 5 环节表决记录），模板字段不变。

## 已知限制

- 条件格式与下拉只在本机用 openpyxl 回读断言与公式语义模拟验证，未在安装了 Microsoft Excel 或 WPS 的图形界面上做截图实测；打开后如显示异常，请按 `docs/usage-guide.md` 第 5 节 5 步自检。
- 跟踪表页未加工作表保护，字段可被手工改坏，依赖团队约定与「使用说明」页提示。
- 模板预设 500 行校验范围，超出后新行不再继承下拉，需手工扩展数据验证范围。