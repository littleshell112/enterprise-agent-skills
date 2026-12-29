# 钉钉组织通讯录

服务名：`contacts`。用于查询当前用户、员工、部门、角色标签和组织结构。

## 常用读取

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server contacts --tool get_current_user_profile --args '{}'
uv run skills/dingtalk/scripts/dingtalk_client.py search-user --keyword "<姓名或拼音>"
uv run skills/dingtalk/scripts/dingtalk_client.py describe-tool --server contacts --tool get_user_info_by_user_ids
```

人员核验通常先用 `search_user_by_key_word` 获取候选，再用 `get_user_info_by_user_ids` 查询所需的部门或岗位详情。重名时不得静默选人，应依据部门、职位等信息消歧。

## 隐私与变更

- 只返回任务所需的姓名、部门、岗位等字段；默认隐藏手机号、邮箱、用户 ID、企业 ID 等敏感或技术字段。
- 新增/修改员工、部门、角色标签、账号或个人资料均属于外部变更，执行前展示对象和影响并取得确认。
