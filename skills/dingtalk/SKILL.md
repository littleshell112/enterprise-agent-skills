---
name: dingtalk
description: 钉钉协同统一 CLI 入口：查询或操作钉钉在线文档/知识库、AI 多维表格（Base/数据表/记录）、组织通讯录与日历/会议室。编写周报/月报/绩效自评请搭配 briefing。
---

# dingtalk 协同办公套件

通过统一 CLI 调用钉钉文档、AI 多维表格、通讯录和日历 MCP 网关服务。本入口只负责路由与共用约束；按需读取对应模块说明。

## 配置（必填）

本技能**不内置任何默认网关地址或密钥**。使用前请在系统环境变量或工作区根目录 `.env` 中配置你自己的钉钉 MCP 网关地址（参考仓库根目录 `.env.example`）：

- `DINGTALK_MCP_TABLE_URL`
- `DINGTALK_MCP_CONTACTS_URL`
- `DINGTALK_MCP_CALENDAR_URL`
- `DINGTALK_MCP_DOCS_URL`

## 按需路由

- 文档、知识库、文件夹、在线文档内容或权限：读取 [references/docs.md](references/docs.md)。
- AI 多维表格、Base、数据表、字段、记录、视图或仪表盘：读取 [references/table.md](references/table.md)。
- 员工、部门、角色标签或组织架构：读取 [references/contacts.md](references/contacts.md)。
- 日程、参与人、忙闲状态或会议室：读取 [references/calendar.md](references/calendar.md)。

## 共用调用方式

客户端：`scripts/dingtalk_client.py`（仅依赖 Python 3.11+ 标准库）

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py list-tools --server <docs|table|contacts|calendar>
uv run skills/dingtalk/scripts/dingtalk_client.py describe-tool --server <服务> --tool <工具名>
uv run skills/dingtalk/scripts/dingtalk_client.py call --server <服务> --tool <工具名> --args '<JSON参数>'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server <服务> --tool <工具名> --args-file scratch/payload.json
uv run skills/dingtalk/scripts/dingtalk_client.py query-user-records --base-id <baseId> --table-id <tableId> --user-id <userId> --user-field <fieldId>
```

写入包含换行、引号或长段中文 Markdown 的内容时，优先将 JSON 载荷写入临时 UTF-8 文件并通过 `--args-file`（或 `--args-stdin`）传入，避免终端转义出错。

## 共用安全边界

- 查询操作可直接执行；只读取完成任务所需的最小范围。
- 创建日程、修改权限、批量新增或更新文档、批量写入多维表格、外部通知等变更，先向用户展示对象、字段、数量和影响摘要，取得确认后执行。
- 四路服务的 `delete_*`、`remove_org_*`、`remove_permission`、`remove_friend*`、`remove_label_members`、`transfer_owner` 与 `revert_doc_version` 已由客户端代码级熔断禁用，不得绕过。
- 返回结果时优先展示名称、可点击链接和必要摘要；除非用户明确需要排查或后续调用，不展开内部 ID、网关信息或个人敏感字段。

## 修改后验证

```bash
uv run --no-project python -m unittest discover -s skills/dingtalk/tests -v
```
