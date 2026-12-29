# 钉钉日历与会议室

服务名：`calendar`。用于查询日历、日程、参与人、忙闲状态、建议时间和会议室。

## 常用读取

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server calendar --tool list_calendars --args '{}'
uv run skills/dingtalk/scripts/dingtalk_client.py describe-tool --server calendar --tool list_calendar_events
uv run skills/dingtalk/scripts/dingtalk_client.py describe-tool --server calendar --tool query_available_meeting_room
```

日程和会议室接口的时间字段可能随服务端版本变化。调用前用 `describe-tool` 核对当前字段、格式和必填项；时间统一显式包含用户时区，结果中说明查询时间范围。

## 变更约束

创建或更新日程、增删参与人、预约或释放会议室、响应邀请、修改访问权限均属于外部变更。执行前展示标题、起止时间、时区、参与人、地点/会议室、提醒方式和通知影响，并取得确认。

`delete_calendar_event`、`delete_acl`、`delete_meeting_room` 等删除类工具已由客户端代码级熔断禁用，不得绕过。
