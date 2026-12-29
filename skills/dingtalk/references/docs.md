# 钉钉文档与知识库

服务名：`docs`。用于文档、知识库节点、文件夹、在线文档内容、版本、导入导出和权限管理。

## 常用读取

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool get_recent_list --args '{}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool get_document_info --args '{"nodeId":"<文档URL或nodeId>"}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool list_nodes --args '{"folderId":"<folderId>"}'
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool get_document_content --args '{"nodeId":"<文档URL或nodeId>"}'
```

先读取文档信息确认节点类型和权限，再读取内容、子节点或版本。用户只给出关键词时，使用 `search_documents`；参数先通过 `describe-tool` 核对。

## 写入与目录管理

创建文件夹、文档、导入文件、更新正文、调整权限或转移所有权都属于外部变更。执行前展示目标位置、名称、内容范围、对象数量和权限影响，并取得用户确认。

```bash
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool create_folder --args '{"name":"<名称>","folderId":"<folderId>"}'
# 长正文/多行 Markdown 先写入 UTF-8 JSON 再用 --args-file 提交，避免转义问题
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool create_document --args-file scratch/doc_payload.json
uv run skills/dingtalk/scripts/dingtalk_client.py call --server docs --tool update_document --args-file scratch/doc_payload.json
```

更新现有文档前先读取当前内容或版本信息，避免覆盖并发修改。删除文档、删除文档块、移除权限、转移所有权与回退版本已被客户端熔断禁用。
