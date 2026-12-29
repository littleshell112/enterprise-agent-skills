# 钉钉 AI 多维表格

服务名：`table`。用于 Base、数据表、字段、记录、视图、仪表盘、数据源和工作流。

## 建议读取顺序

1. 用户未提供明确 Base 时，用 `list_bases` 或 `search_bases` 定位。
2. 用 `get_base` 或 `get_tables` 获取表名、字段和视图结构。
3. 用 `query_records` 按条件、分页和最小字段范围读取记录；大表不要默认全量展开。
4. 需要聚合结果时优先使用 `query_records_stats` 或 `query_stats`。

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool list_bases --args '{}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool get_base --args '{"baseId":"<baseId>"}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server table --tool query_records --args '{"baseId":"<baseId>","tableId":"<tableId>"}'
```

复杂筛选、分页、字段结构或工作流参数先用 `describe-tool` 获取当前输入结构。

## 人员字段精确筛选

`user` 类型字段返回人员对象数组，不能按普通文本 `eq` 或姓名全文搜索判断责任归属。需要按人员筛选时，使用 `query-user-records`：首轮自动分页读取人员字段与关键字段，按 `userId` 精确匹配；对于文本责任字段，只按分隔后的完整姓名令牌匹配；命中后再读取详情字段。

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py query-user-records --base-id <baseId> --table-id <tableId> --user-id <userId> --person-name <姓名> --user-field <user字段ID> --text-field <文本责任字段ID> --key-field <项目名称字段ID> --detail-field <进展字段ID>
```

- `--user-field`、`--text-field`、`--key-field`、`--detail-field` 均可重复。
- 每条命中记录返回字段级 `matchEvidence`；没有证据的记录不得纳入责任范围。
- 输出中的 `unresolvedCount` 与 `unresolvedRecords` 汇总责任字段缺失或无法解析的记录；将其标记为待确认，不以全文关键词结果替代责任证据。

## 写入约束

- `create_records`、`update_records`、字段/表/视图/仪表盘/数据源/工作流变更均属于外部变更。
- 执行前展示 Base 与表名、匹配条件、预计记录数、拟修改字段及新旧值摘要，并取得确认。
- 更新后按记录或业务键回读验证；不要把计划、草稿或推断写成已发生事实。
- 删除类工具已被熔断禁用。
