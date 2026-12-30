# enterprise-agent-skills

[English](README.md) | 简体中文

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](https://www.python.org/downloads/)
[![Agent Skills: 14](https://img.shields.io/badge/Agent_Skills-14-green.svg)](#包含的-skills14-个)

面向政企售前、项目经理与交付团队的可复用 **Agent Skills 合集（14 个核心 Skill）**——覆盖“材料解析 → 申报方案 → 招投标 → 文档/演示/验收交付 → 客户协同与项目管理”全链路（MIT 协议，完全脱敏，无硬编码凭据）。

每个 Skill 遵循标准 `skills/<name>/SKILL.md` 结构，兼容 Claude Code、Codex、Cursor、Antigravity 等客户端及 `npx skills` CLI。

## 包含的 Skills（14 个）

| 阶段 | Skill | 一句话用途 | 依赖 | 状态 |
| :--- | :--- | :--- | :--- | :--- |
| **获取解析** | [`markitdown`](skills/markitdown/SKILL.md) | 离线批量将 Office、邮件、归档、电子书转为 Markdown（封装 Microsoft MarkItDown） | Python 3.11+、`markitdown[all]`（PEP 723） | 即用 |
| **申报方案** | [`grant-proposal-kit`](skills/grant-proposal-kit/SKILL.md) | 政府科技/财政专项、科研课题申报书编制审核、得分点拆解与只读字数核验 | Python 3.11+ 标准库 | 即用 |
| **申报方案** | [`gov-enterprise-scheme`](skills/gov-enterprise-scheme/SKILL.md) | 政企整体或单板块建设方案编制、深化、审核与只读结构/预算校验 | Python 3.11+ 标准库 | 即用 |
| **招投标** | [`bid-lifecycle`](skills/bid-lifecycle/SKILL.md) | 招投标全生命周期指南：采购需求编制与合规审核、投标编制与清标复核、Excel 三表联动巡检 | Python 3.11+、`openpyxl`（PEP 723，仅巡检脚本需要） | 即用 |
| **文档演示** | [`docx-pipeline`](skills/docx-pipeline/SKILL.md) | Markdown 转 Word、统一既有 DOCX 排版、H1-H8 自动编号/目录与机器验收 | Pandoc ≥3.0、`python-docx`（PEP 723）；自动目录需 Windows Word | 即用 |
| **文档演示** | [`ppt-page-draft`](skills/ppt-page-draft/SKILL.md) | 将方案/纪要编成“放映内容 + 演讲者备注”双分区 Markdown 页面稿 | 纯 Prompt | 即用 |
| **文档演示** | [`ppt-rules`](skills/ppt-rules/SKILL.md) | 将 Markdown 页面稿交给 `ppt-master` 制作时的排版与防折行质量门禁 | 需另装 [`ppt-master`](https://github.com/hugohe3/ppt-master) | 即用 |
| **交付验收** | [`test-report-writer`](skills/test-report-writer/SKILL.md) | 编写、填充或复核软件测试报告与安全检测报告（支持三模式，不编造数据） | 纯 Prompt | 即用 |
| **交付验收** | [`expense-gen`](skills/expense-gen/SKILL.md) | 将 Excel 报销明细（`.xlsx`/`.xlsm`）汇总为逐笔与合并版 Markdown 说明 | Python 3.11+、`openpyxl`（PEP 723） | 即用 |
| **项目管理** | [`pm-skills-agent`](skills/pm-skills-agent/SKILL.md) | PMBOK 第六版五大过程组治理、交付物规范、风险/变更日志与外置模板包工具 | Python 3.11+ 标准库 | 即用 |
| **协同沟通** | [`client-diplomat`](skills/client-diplomat/SKILL.md) | 起草或审阅政企 / B 端客户沟通稿，明确事实、责任与交付边界 | 纯 Prompt | 即用 |
| **协同沟通** | [`dingtalk`](skills/dingtalk/SKILL.md) | 钉钉文档、AI 多维表格、通讯录、日历统一 CLI（含删除类熔断） | Python 3.11+ 标准库 + 自备 `.env` | 需配置 |
| **协同沟通** | [`briefing`](skills/briefing/SKILL.md) | 个人/部门周报、老板月报底稿与月度绩效自评（采集 + 格式契约校验） | Python 3.11+ 标准库 | 需配置 |
| **记忆治理** | [`memory-dream`](skills/memory-dream/SKILL.md) | 本地 Markdown 记忆库与人脉库的只读健康体检、断链排查与离线整理 | Python 3.11+ 标准库（可选搭配 [`MemDock`](https://github.com/littleshell112/MemDock)） | 即用 |

## 外部前置依赖与配套仓库

- **[`littleshell112/MemDock`](https://github.com/littleshell112/MemDock)**：本地优先的 Markdown 记忆 MCP 服务，可与 `memory-dream` 搭配使用。
- **[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)**（MIT）：PPTX 生成引擎，本仓库不内嵌其源码或模板素材；使用 `ppt-rules` 前请先从上游安装。

> 注：`bid-lifecycle` 原先在 [`littleshell112/bid-lifecycle`](https://github.com/littleshell112/bid-lifecycle) 独立维护，现已脱敏内置于本合集 [`skills/bid-lifecycle/`](skills/bid-lifecycle/SKILL.md)。

## 快速安装

```bash
# 安装整个合集
npx skills add littleshell112/enterprise-agent-skills

# 按需安装单个 Skill
npx skills add littleshell112/enterprise-agent-skills --skill docx-pipeline
npx skills add littleshell112/enterprise-agent-skills --skill grant-proposal-kit
```

## 公私分离配置（推荐用法）

建议将本仓库保持为**干净的通用核心层**，把你自己的私有信息放在工作区外置配置或 `.env` 中：

1. 复制 [`.env.example`](.env.example) 为你工作区根目录的 `.env` 并填写自有参数（`DINGTALK_MCP_*_URL`、`EXPENSE_DEFAULT_COMPANY`、`BRIEFING_DEFAULT_OWNER`、`PM_PROFILES_DIR` 等）。
2. `pm-skills-agent` 特定项目的受控模板包通过 `PM_PROFILES_DIR` 挂载（参考 [`skills/pm-skills-agent/reference/project-profiles.example.md`](skills/pm-skills-agent/reference/project-profiles.example.md)）。
3. `gov-enterprise-scheme`、`memory-dream` 的项目 JSON 配置样例见 [`examples/configs/`](examples/configs/)。
4. 可选的 `mineru` 与 `drawio` MCP 最小配置参考见 [`examples/mcp-plugins/`](examples/mcp-plugins/)。

## 安全与校验

`scripts/check_repo.py` 同时检查文本文件及 Office ZIP 包（`.dotm`/`.docx`/`.xlsx`/`.pptx`）内部 XML 元数据：

```bash
uv run --no-project python scripts/check_repo.py
uv run --no-project python scripts/check_repo.py --denylist-file denylist.local.txt

uv run skills/bid-lifecycle/scripts/audit_tender_workbook.py --help
uv run --with openpyxl python -m unittest discover -s skills/bid-lifecycle/tests -v

uv run --no-project python -m unittest discover -s skills/dingtalk/tests
uv run --no-project python -m unittest discover -s skills/briefing/tests
uv run --no-project python -m unittest discover -s skills/memory-dream/tests
uv run --no-project python skills/briefing/scripts/validate_contract.py
uv run --no-project python skills/pm-skills-agent/scripts/validate_skill.py
uv run --no-project python skills/pm-skills-agent/scripts/test_skill_usability.py
```

## License

[MIT](LICENSE) © 2026 littleshell112
