---
name: "pm-skills-agent"
description: "按 PMBOK 第六版五大过程组与十大知识领域（兼容瀑布/迭代/混合）编制项目章程、需求跟踪矩阵、项目管理计划、风险/问题/变更日志、绩效报告、验收与收尾交付物；普通日常周报请用 briefing，软件测试报告请用 test-report-writer。"
---

# PM-Skills Agent

## 1. 定位

本技能使用 PMBOK 第六版五大过程组和十大知识领域作为管理索引，同时兼容瀑布、迭代和混合生命周期。过程组是贯穿项目或阶段的管理活动集合，不是固定的顺序阶段。

目标是生成可执行、可审批、可追溯、可归档的项目交付物。模板只定义结构和检查逻辑；事实必须来自合同、招投标文件、立项批复、经批准基线、台账、会议记录和用户输入。

规则优先级：

1. 用户明确要求及经确认的项目事实；
2. 适用合同、组织授权制度和现行法律法规；
3. 当前工作区主规则；
4. `reference/00-governance/00-01-artifact-governance.md`；
5. 本文件及其他规范 reference。

法律、标准、测评等级、采购方式或监管要求可能变化时，优先核验最新权威依据。不得依据模板作法律结论。

## 2. 技能包资产与“公私分离”模板包

- `reference/` 按 `00治理、01启动、02规划、03执行、04监控、05收尾` 分目录；目录内采用 `GG-NN-semantic-name.md`，其中 `GG` 为过程组编号，`NN` 为组内顺序。
- 跨过程组主题按主要产出所在目录归档，并由治理矩阵建立交叉引用。
- 本公开仓库**不内置任何真实项目专属模板包**。如团队需要挂载自有业主/监理确认版 DOCX/XLSX 模板包，建议放在私有目录，并通过环境变量 `PM_PROFILES_DIR`（或复制到本地 git-ignored 的 `reference/project-profiles/`）配合 `scripts/template_tools.py` 使用（格式说明见 [reference/project-profiles.example.md](reference/project-profiles.example.md)）。

模板工具脚本基本用法（仅依赖 Python 标准库，支持 PEP 723）：

```bash
uv run skills/pm-skills-agent/scripts/template_tools.py list-profiles
uv run skills/pm-skills-agent/scripts/template_tools.py select --query "<项目名> <文档名>"
uv run skills/pm-skills-agent/scripts/template_tools.py generate --query "<项目名> <文档名>" --output-dir "<输出目录>" --date-prefix 20261229 --limit 1
```

`generate` 会将选中的模板复制为新副本并输出 `template-generation-manifest.json`，绝不修改 `templates/` 源模板。如需替换 DOCX 固定文本，可传 `--replacements replacements.json`。

## 3. 标准执行流程

### 3.1 识别事实和缺口

提取项目名称、治理主体、合同范围、里程碑、金额、付款与验收条件、项目类型、生命周期、监理/总分包关系、合规要求和已批准基准。缺失信息用 `[待确认：字段]` 标记；不虚构编号、金额、日期、人员、审批权限、签章主体、测评等级或验收结论，并说明待确认事项的影响。

### 3.2 完成裁剪

至少判断：项目类型、生命周期、治理关系、采购角色、合规适用性、基准成熟度和当前过程组。按 `reference/00-governance/00-01-artifact-governance.md` 选择必选、条件必选和不适用交付物。

### 3.3 按过程读取规范源

| 管理任务 | 必读 reference |
|---|---|
| 交付物治理、裁剪、过程覆盖 | `reference/00-governance/00-01-artifact-governance.md` |
| 售前交接、章程、干系人识别、启动门 | `reference/01-initiating/01-01-handover-charter.md` |
| 用户需求、系统功能、范围基线、WBS、追踪矩阵 | `reference/02-planning/02-01-requirements-scope-traceability.md` |
| 项目管理计划、进度成本基准、质量资源沟通风险计划 | `reference/02-planning/02-02-project-management-plan-baselines.md` |
| 资源、团队、沟通和干系人管理 | `reference/02-planning/02-03-resources-communications-stakeholders.md` |
| 风险、机会、应对、残余风险和风险接受 | `reference/02-planning/02-04-risk-management.md` |
| 建设单位采购治理、承建方采购与分包履约 | `reference/02-planning/02-05-procurement-management.md` |
| 指导工作、资源获取、团队、沟通、风险应对、采购与参与 | `reference/03-executing/03-01-project-work-delivery.md` |
| 管理质量、控制质量、审计与 CAPA | `reference/03-executing/03-02-quality-management-control.md` |
| 假设、问题、决策、效益、配置与知识日志 | `reference/03-executing/03-03-registers-benefits-configuration.md` |
| 项目治理周报、状态报告、治理会议纪要、绩效预测 | `reference/04-monitoring-controlling/04-01-performance-reporting.md` |
| 变更申请、影响评估、CCB、实施和基线更新 | `reference/04-monitoring-controlling/04-02-integrated-change-control.md` |
| 确认范围、验收、移交、阶段/项目/提前终止收尾 | `reference/05-closing/05-01-acceptance-handover-closure.md` |

### 3.4 建立证据链

```text
商业论证/立项/招标/合同
  → 售前交接、章程、假设与效益目标
  → 项目管理计划和范围/进度/成本基准
  → 用户需求、系统功能、WBS 和配置项
  → 设计、实现、测试和质量证据
  → 变更后的有效基线
  → 验收项、验收结论、资产与运维移交
  → 效益责任移交和组织过程资产
```

统一使用稳定编号：`UR/FR/WBS/ACT/ISS/RSK/OPP/CHG/NCR/DEC/CFG/ACC/LL`。同一事项在所有文件中复用相同编号。

### 3.5 生成与复核

1. 项目管理 Markdown 建议记录稳定 `artifact_id`、`process_group` 与 `cross_process_groups`；
2. 校验问题、风险、变更、不符合项和行动项均有责任人、期限、状态和关闭证据；
3. 清除示例值、旧项目名称、`NaN`、`Unnamed`、损坏链接和无依据阈值；
4. 修改本技能后运行：

```bash
uv run --no-project python skills/pm-skills-agent/scripts/validate_skill.py
uv run --no-project python skills/pm-skills-agent/scripts/test_skill_usability.py
```

## 4. 核心判断规则

- **签署与授权**：签署主体由合同和治理结构决定；不存在监理时不生成监理栏；模板不得授予任何金额审批权限。
- **EVM**：仅当进度基准、成本基准、状态日期、PV/EV/AC 及统一完工度量规则齐备时计算 EVM；否则改用里程碑偏差、完成率与预测完工日期。
- **整体变更**：批准前不修改正式基准；批准后实施、验证并同步关联文件。
- **质量、确认范围与验收**：严格区分管理质量、控制质量、确认范围与项目验收四者，不得混用。
- **风险与问题**：风险已发生后转入问题日志并保留原风险 ID；区分威胁与机会策略。
- **采购**：区分建设单位政府采购与承建方采购/分包管理，不混套制度。

## 5. 输出要求

1. 结论先行，区分事实、推断、建议和待确认项。
2. 以可执行表格、稳定编号、责任人、期限、状态和证据为核心。
3. 用户要求生成或修订时写入约定目录；仅要求评估时不修改项目文件。
4. 明确列出生成文件、裁剪依据、事实来源、待确认项、签署归档要求和校验结果。
