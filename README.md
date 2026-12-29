# presales-agent-skills

面向政企售前、项目经理和 AI 职场效率用户的可复用 **Agent Skills 合集**（MIT 协议，完全脱敏，无硬编码凭据，零重型依赖）。

每个 Skill 遵循标准 `skills/<name>/SKILL.md` 结构，兼容支持 Agent Skills 规范的客户端（如 Claude Code、Codex、Cursor、Antigravity 等）以及 `npx skills` CLI。

## 包含的 Skills

| Skill | 一句话用途 | 依赖 | 状态 |
| :--- | :--- | :--- | :--- |
| [`client-diplomat`](skills/client-diplomat/SKILL.md) | 起草或审阅政企 / B 端客户沟通稿，明确事实、责任与交付边界 | 纯 Prompt | 即用 |
| [`expense-gen`](skills/expense-gen/SKILL.md) | 将 Excel 报销明细（`.xlsx`/`.xlsm`）汇总为逐笔与合并版 Markdown 说明 | Python 3.11+、`openpyxl`（PEP 723） | 即用 |
| [`ppt-page-draft`](skills/ppt-page-draft/SKILL.md) | 将方案/纪要编成“放映内容 + 演讲者备注”双分区 Markdown 页面稿 | 纯 Prompt | 即用 |
| [`ppt-rules`](skills/ppt-rules/SKILL.md) | 将 Markdown 页面稿交给 `ppt-master` 制作时的排版与防折行质量门禁 | 需另装 [`ppt-master`](https://github.com/hugohe3/ppt-master) | 即用 |
| [`gov-enterprise-scheme`](skills/gov-enterprise-scheme/SKILL.md) | 政企整体或单板块建设方案编制、深化、审核与只读结构/预算校验 | Python 3.11+ 标准库 | 即用 |
| [`memory-dream`](skills/memory-dream/SKILL.md) | 本地 Markdown 记忆库与人脉库的只读健康体检、断链排查与离线整理 | Python 3.11+ 标准库（可选搭配 [`MemDock`](https://github.com/littleshell112/MemDock)） | 即用 |
| [`dingtalk`](skills/dingtalk/SKILL.md) | 钉钉文档、AI 多维表格、通讯录、日历统一 CLI（含删除类熔断） | Python 3.11+ 标准库 + 自备 `.env` | 需配置 |
| [`briefing`](skills/briefing/SKILL.md) | 个人/部门周报、老板月报底稿与月度绩效自评（本地采集 + 钉钉拉取 + 格式契约校验） | Python 3.11+ 标准库 | 需配置 |

## 独立旗舰仓库与前置依赖（未打包在本仓内）

- **[`littleshell112/bid-lifecycle`](https://github.com/littleshell112/bid-lifecycle)**：招投标生命周期全案专家指南 Skill（政府采购需求编制、招标审核、投标编制与清标复核），保持独立仓维护。
- **[`littleshell112/MemDock`](https://github.com/littleshell112/MemDock)**：本地优先的 Markdown 记忆 MCP 服务，可与 `memory-dream` 搭配使用。
- **[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)**（MIT）：PPTX 生成引擎，本仓库不内嵌其源码或模板素材；使用 `ppt-rules` 前请先从上游安装。

## 快速安装

使用 `npx skills` 按需或全量安装（也可直接将 `skills/<name>/` 复制到你客户端的技能目录，如 `.agents/skills/` 或 `.claude/skills/`）：

```bash
# 安装整个合集
npx skills add littleshell112/presales-agent-skills

# 只安装单个 Skill
npx skills add littleshell112/presales-agent-skills --skill gov-enterprise-scheme
npx skills add littleshell112/presales-agent-skills --skill client-diplomat
```

## 公私分离配置（推荐用法）

建议将本仓库保持为**干净的通用核心层**，把你自己的私有信息放在工作区外置配置或 `.env` 中，不要直接改写通用模板：

1. 复制 [`.env.example`](.env.example) 为你工作区根目录的 `.env` 并填写自有参数（如 `DINGTALK_MCP_*_URL`、`EXPENSE_DEFAULT_COMPANY`、`BRIEFING_DEFAULT_OWNER` 等）。
2. 为 `gov-enterprise-scheme`、`memory-dream`、`briefing` 准备各自的项目 JSON 配置（参考 [`examples/configs/`](examples/configs/)）。
3. 品牌 PPT 模板放在你自己的本地目录，不提交到公开仓库。

## 可选参考

- [`examples/mcp-plugins/`](examples/mcp-plugins/)：提供脱敏后的 `mineru` 与 `drawio` 最小 MCP 插件配置参考（不含任何密钥）。
- [`examples/configs/`](examples/configs/)：展示 `gov-enterprise-scheme`、`memory-dream` 与 `briefing` 的外置配置样例。

## 安全与校验

```bash
# 仓库结构、frontmatter、密钥与通用隐私扫描
uv run --no-project python scripts/check_repo.py

# 跑全部离线单元测试与格式契约校验
uv run --no-project python -m unittest discover -s skills/dingtalk/tests
uv run --no-project python -m unittest discover -s skills/briefing/tests
uv run --no-project python -m unittest discover -s skills/memory-dream/tests
uv run --no-project python skills/briefing/scripts/validate_contract.py
```

如需在本地提交前拦截自定义敏感词（公司名、客户名、同事姓名等），可自建 git-ignored 的 `denylist.local.txt`（每行一个词）并执行：

```bash
uv run --no-project python scripts/check_repo.py --denylist-file denylist.local.txt
```

## License

[MIT](LICENSE) © 2026 littleshell112
