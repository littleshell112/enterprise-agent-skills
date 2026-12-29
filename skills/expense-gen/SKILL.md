---
name: expense-gen
description: 将 Excel 费用报销明细（.xlsx/.xlsm）整理并汇总为逐笔版与合并版 Markdown 报销说明。不用于财务审批、发票验真、通用 Excel 分析或项目预算编制。
---

# 费用报销明细整理

将用户提供的 Excel 费用明细整理为逐笔版和合并版说明。只负责转录、汇总和格式化，不判断费用真实性、业务用途、报销资格或审批结果。

## 运行条件

- 脚本：`scripts/generate_explanation.py`（相对于本技能目录）
- Python：统一使用 `uv run`（脚本已通过 PEP 723 内联声明 `openpyxl` 依赖，无需预装环境）。
- 输入支持 `.xlsx` 和 `.xlsm`。原始 Excel 只读。输出路径由用户指定；若目标文件已存在，先确认是否覆盖，再使用 `--force`。
- 可选环境变量（或工作区 `.env`）：`EXPENSE_DEFAULT_COMPANY`、`EXPENSE_DEFAULT_DEPT`；CLI 参数 `--company` / `--dept` 优先级最高。均未配置时输出占位符并给出提示。

## 执行流程

1. 确认输入文件和输出位置。报销人从表格读取或由用户指定；核对公司、部门是否已通过参数或环境变量配置；账期从日期识别，无法识别时由用户用 `--period` 确认。
2. 脚本只读取当前活动工作表，并在前五行、前 30 列查找日期、费用内容、费用类型和金额表头。明细在其他工作表时，先将其设为活动工作表；必要字段未识别时停止并报告缺失字段，不按固定列序猜测。
3. 执行脚本。示例：

```bash
uv run "skills/expense-gen/scripts/generate_explanation.py" --input "<输入文件路径>.xlsx"

uv run "skills/expense-gen/scripts/generate_explanation.py" --input "<输入文件路径>.xlsx" --company "<公司名称>" --dept "<部门名称>" --output "<输出路径>/YYYYMMDD费用报销说明_姓名.md" --period "2026年5月"
```

4. 输出前核对原表行数、明细内容、报销人、公司、部门、账期和合计金额。脚本仅做表格数据整理，不能替代发票核验、业务用途确认、财务制度审查或审批。
5. 生成文件不自动写入项目状态、记忆库或外部协作系统。

## 参数

- `--company`、`--dept`：指定或覆盖公司与部门（未传时读取 `EXPENSE_DEFAULT_COMPANY` / `EXPENSE_DEFAULT_DEPT`，再缺失则填占位符）。
- `--person`：指定报销人；若表格中出现多个报销人且未指定，输出待确认提示。
- `--period`：用户确认账期后可显式指定。存在未识别日期时，不推断当前年份。
- `--output`：指定 Markdown 输出位置。
- `--force`：仅在用户已确认覆盖现有输出文件后使用。

## 输出内容

- 同时提供逐笔明细和按“费用内容 + 费用类型”合并的版本。
- 日期缺失或无法识别时标明待补充；金额缺失或无法识别时停止生成，避免将错误金额当作零计入。
- 说明仅陈述金额合计、表格账期和明细整理结果。用途、费用归属、费用真实性及报销资格未在材料中确认时，不得写成已确认事实。
- Frontmatter 包含 `title`、`tags`、`status`、`created`、`updated`，以及识别到的申请人、公司、部门、账期和金额。
