# 外置项目专用模板包说明（公私分离）

为了避免真实客户/业主名称、监理表单与项目资料进入公开仓库，建议将特定项目的受控 DOCX/XLSX 基准模板包放在**私有目录**中，并通过环境变量 `PM_PROFILES_DIR` 指向该目录（也可放入本地 git-ignored 的 `reference/project-profiles/`）。

## 推荐目录结构

```text
<PM_PROFILES_DIR>/
└── demo-smart-park/
    ├── README.md                  # 适用项目别名、签署依据与“不改写源模板”说明
    ├── template-map.json          # 模板分组映射（见下方样例）
    └── templates/
        ├── construction-log.docx
        └── acceptance-report.xlsx
```

## `template-map.json` 最小示例

```json
{
  "profile_id": "demo-smart-park",
  "project_name": "示例智慧园区项目",
  "aliases": ["示例园区", "智慧园区一期"],
  "template_count": 2,
  "required_templates": ["construction-log.docx", "acceptance-report.xlsx"],
  "template_groups": [
    {
      "group_id": "construction-logs",
      "title": "施工与过程记录",
      "primary_process_group": "executing",
      "artifact_level": "project-mandatory",
      "files": ["construction-log.docx"]
    },
    {
      "group_id": "acceptance-handover",
      "title": "验收与移交",
      "primary_process_group": "closing",
      "artifact_level": "project-mandatory",
      "files": ["acceptance-report.xlsx"]
    }
  ]
}
```
