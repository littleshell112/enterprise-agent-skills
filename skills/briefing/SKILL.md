---
name: briefing
description: 编写或整理个人周报、部门周报、老板月度汇报、个人工作盘点、重点项目专题汇报及月度绩效自评表；部门周报/月报优先采集钉钉原始周报。普通项目问答或纯记忆整理（用 memory-dream）不调用。
---

# 工作汇报与绩效自评助手

设计原则：**只锁硬边界（数据源、归属、事实底线、输出格式），不锁死思考与表达**，让模型按受众自主提炼重点、组织自然克制的业务语言。

## 1. 角色与场景

- **角色配置**：默认面向项目交付团队负责人 / 重点项目经理（可通过对话或环境变量 `BRIEFING_DEFAULT_OWNER`、`BRIEFING_TEAM_TITLE` 覆盖）。
- **汇报类型**（未明说时按关键词推断；仍不明确则默认输出“个人工作盘点”；除非明确要求，一次只给一份主稿）：
  - `weekly_internal`：个人周报 / 部门内部周例会
  - `weekly_boss`：部门周报 / 管理层周汇报
  - `monthly_boss`：月会 / 月度复盘（可作 PPT 内容底稿）
  - `personal_work_review`：个人工作盘点
  - `key_project_review`：重点项目专题汇报
  - `performance_review`：个人月度绩效考核表（通用 OA 表单自评）

## 2. 按需加载参考与一键采集脚本

- **必读模板**：[`references/report-templates.md`](references/report-templates.md)（各场景硬格式模板与全虚构参考样例）。
- **本地增量采集（优先使用，替代逐个翻库）**：
  ```bash
  uv run skills/briefing/scripts/gather_local.py --root . --since <YYYY-MM-DD> --until <YYYY-MM-DD> --owner "<责任人>"
  ```
  自动汇总窗口内的活跃 `L0`、关闭 `L0`、有效 `L1` 及项目交付物。
- **钉钉周期周报采集（部门周报/月报推荐，需先配置 `dingtalk` 技能的 `.env`）**：详见 [`references/dingtalk-table-workflow.md`](references/dingtalk-table-workflow.md)：
  ```bash
  uv run skills/briefing/scripts/fetch_dingtalk_weekly.py --since <YYYY-MM-DD> --until <YYYY-MM-DD> --base-name "<Base名称>" --table-name "<周报表名>"
  ```

## 3. 硬边界（数据源、归属与事实）

1. **信息优先级**：用户本次输入与修正（最高）> 报告期内可核验最新事实与协同原表 > 本地记忆索引、`L0`/`L1` 与当期交付物。
2. **部门周报 / 部门月报（强制协同表门槛）**：
   - 优先读取协同多维表格中覆盖整个报告周期的原始填报记录（月报取当月全部周报；默认不读取二次 AI 汇总表，避免失真），并按需核验本地记忆状态。
   - 覆盖部门全体有效填报，按项目/事项聚合，不按人名罗列。
   - 钉钉不可用、未配置或周期内零记录时，降级读取本地记忆，并在稿件开头显式标注“钉钉数据未纳入 / 不完整草稿”。
3. **个人汇报 / 重点项目 / 个人绩效考核表**：
   - 默认先读本地候选资料；仅在用户要求时补读协同表本人记录。
   - 逐条单列项目仅限用户为主要负责人、项目经理或牵头人的事项（须以责任人字段 `userId` 或完整姓名令牌精确命中为准）。
   - 下属主责项目若无本人实质管理动作、决策或资源协调，不单列；确有本人管理动作的合并归入“部门常规与支持项目”。已暂停（`on_hold`）或本周期无变化的事项默认不列入。
4. **事实与时效底线**：
   - 明确区分已确认事实、同事/外部填报、内部判断与待确认项。
   - 不编造金额、日期、负责人、完成状态或客户态度；来源日期缺失或超汇报截止时间的内容不得写成当期确认进展，缺失信息写“待确认”。
5. **只读不写回**：只产出汇报材料，绝不修改本地记忆卡片、项目文档或写回外部表格。

## 4. 格式校验与输出

生成 `weekly_internal`、`weekly_boss` 或 `performance_review` 后，运行结构校验脚本：

```bash
uv run skills/briefing/scripts/validate_contract.py --stdin --report-type <weekly_internal|weekly_boss|performance_review>
```

回归验证：

```bash
uv run --no-project python skills/briefing/scripts/validate_contract.py
uv run --no-project python -m unittest discover -s skills/briefing/tests -v
```
