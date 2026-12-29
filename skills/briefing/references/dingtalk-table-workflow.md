# 钉钉 AI 表格读取手册

仅在部门周报/月报，或用户明确要求纳入钉钉数据时加载本文件。使用前请先在工作区 `.env` 中配置 `dingtalk` 技能所需的 `DINGTALK_MCP_TABLE_URL`。

## 1. 周期周报一键采集（推荐主入口）

直接运行只读封装脚本，自动定位目标 Base、动态发现表与字段 ID、全量分页过滤日期窗口、按 `userId` 去重统计责任人覆盖与疑似漏填、检查空字段。**默认仅拉取原始手填字段，不拉取二次 AI 汇总表**：

```bash
# 部门周报 / 部门月报（通过参数或环境变量指定 Base 与表名）
uv run skills/briefing/scripts/fetch_dingtalk_weekly.py \
  --since <YYYY-MM-DD> --until <YYYY-MM-DD> \
  --base-name "<项目管理Base名>" \
  --table-name "<工作周报表名>"

# 个人汇报按需补读本人记录（用 --user-id 精确筛选）
uv run skills/briefing/scripts/fetch_dingtalk_weekly.py \
  --since <YYYY-MM-DD> --until <YYYY-MM-DD> \
  --user-id <userId>
```

- 月报必须传入整月区间（如 `--since 2026-11-01 --until 2026-11-30`），不得只取最近一周。
- 可在 `.env` 中预设 `DINGTALK_WEEKLY_BASE_NAME`、`DINGTALK_WEEKLY_TABLE_NAME` 和 `DINGTALK_AI_SUMMARY_TABLE_NAME`。
- 仅当明确需要交叉比对时才追加 `--include-ai-summary`。
- 如需结构化输出用于二次核对，可追加 `--format json`。

## 2. 按需核验项目台账 Base（底层 CLI）

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool search_bases --args '{"query":"项目管理"}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool get_tables --args '{"baseId":"<baseId>"}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool get_fields --args '{"baseId":"<baseId>","tableId":"<tableId>"}'
```

按责任人筛选时，`user` 类型字段必须使用 `query-user-records` 按 `userId` 精确匹配，不得用文本模糊搜索。

## 3. 不可用时的降级

当脚本报错、未配置环境变量或周期内零记录时：
1. 降级使用 `gather_local.py` 读取本地项目与记忆目录；
2. 在稿件开头显式说明“钉钉数据未纳入 / 不完整草稿”；
3. 在对应板块注明待补齐事项，不另起并列板块。
