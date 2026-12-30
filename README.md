# 企业级政企售前与项目交付 Agent Skills 合集（14 个开箱即用）

![License](https://img.shields.io/badge/License-MIT-green.svg)
![Skills](https://img.shields.io/badge/Skills-14%20Included-blue.svg)
![Clients](https://img.shields.io/badge/Clients-WorkBuddy%20%7C%20Claude%20Code%20%7C%20Cursor%20%7C%20Codex-orange.svg)

**简体中文** · [English](./README.en.md)

面向国内**政企售前、招投标顾问、项目经理（PM）与交付团队**的 14 个脱敏、可复用的开源 Agent Skills 集合。

每个 Skill 均遵循标准 `skills/<name>/SKILL.md` 规范，**天然适配腾讯 WorkBuddy、Claude Code、Cursor、Codex 与 Antigravity IDE**——无需从零写提示词，装上就能直接接手写标书、查废标、排 Word 国标格式、写政企方案、出测试验收报告和管钉钉日常。

## 为什么做这套合集？

市面上的通用 AI 提示词往往“写文章还行，一到真实政企交付就翻车”：参数带品牌倾向、标书 Word 编号错乱、测试报告乱编数据、客户沟通边界不清。本仓库把真实项目中的工程规范、合规红线与检查脚本固化成了 **14 个独立技能包**：

- **零胡编数据**：招投标核验、字数预算统计、测试验收报告均内置只读校验或防编造约束。
- **开箱即用**：绝大部分 Skill 为纯提示词或仅依赖 Python 3.11+ 标准库，MIT 协议可自由二次定制。
- **即插即用**：支持按需只装 1 个 Skill，不必克隆整个仓库。

## 按国内职场高频场景选用（全部 14 个 Skills）

### 1. 政企售前与招投标（核心王牌）

| Skill（目录名） | 解决什么痛点 / 核心产出 | 运行依赖 | 状态 |
| :--- | :--- | :--- | :--- |
| **`bid-lifecycle`** | **招投标全生命周期**：采购需求与参数去品牌化改写、合规审查、防废标逐条核验、清标横评、Excel 三表联动核对 | Python 3.11+, `openpyxl`（仅审计脚本） | Ready |
| **`gov-enterprise-scheme`** | **政企建设方案**：从 0 到 1 起草、分章节深化、专家视角评审，附带只读结构与预算一致性检查 | Python 3.11+ 标准库 | Ready |
| **`grant-proposal-kit`** | **政府项目申报书**：财政/科技研发类申报书撰写与评审、评分标准逐条拆解、只读字数统计校验 | Python 3.11+ 标准库 | Ready |

### 2. 公文、标书与汇报材料交付（告别调格式）

| Skill（目录名） | 解决什么痛点 / 核心产出 | 运行依赖 | 状态 |
| :--- | :--- | :--- | :--- |
| **`docx-pipeline`** | **标书/公文 Word 标准化**：Markdown 一键转美观 Word、统一字体/行距/表格边框、H1–H8 八级自动编号、自动目录与视觉质检 | Pandoc ≥3.0, `python-docx`（自动目录需 Windows Word） | Ready |
| **`ppt-page-draft`** | **汇报 PPT 逐页脚本**：将方案文档或会议纪要转为「页面文案 + 演讲备注」双栏 Markdown 逐页稿 | 纯 Prompt（零依赖） | Ready |
| **`ppt-rules`** | **PPT 版式防折行质检**：配合 `ppt-master` 交付时的版式规范与防文字溢出校验门禁 | 需配合 `ppt-master` | Ready |
| **`markitdown`** | **多格式资料离线转 Markdown**：批量将 Office 文档、邮件、压缩包、电子书离线转为 Markdown（封装微软 MarkItDown） | Python 3.11+, `markitdown[all]` | Ready |

### 3. 项目管理、交付验收与报销

| Skill（目录名） | 解决什么痛点 / 核心产出 | 运行依赖 | 状态 |
| :--- | :--- | :--- | :--- |
| **`test-report-writer`** | **软件测试与安全评估报告**：支持起草、填报、审核 3 种模式，严禁编造测试数据 | 纯 Prompt（零依赖） | Ready |
| **`pm-skills-agent`** | **PMBOK 项目治理**：覆盖 PMBOK 第六版五大过程组交付物规范、风险/变更台账与外部模板包 | Python 3.11+ 标准库 | Ready |
| **`expense-gen`** | **报销单汇总**：自动解析 `.xlsx` / `.xlsm` 费用明细表，生成逐笔清单与汇总 Markdown 报销说明 | Python 3.11+, `openpyxl` | Ready |

### 4. 客户沟通、钉钉协同与记忆治理

| Skill（目录名） | 解决什么痛点 / 核心产出 | 运行依赖 | 状态 |
| :--- | :--- | :--- | :--- |
| **`client-diplomat`** | **B2B / 政企客户对外沟通**：起草或润色发给甲方的消息与邮件，明确事实依据、责任归属与交付边界 | 纯 Prompt（零依赖） | Ready |
| **`dingtalk`** | **钉钉统一 CLI**：读写钉钉文档、多维表/AI 表格、通讯录与日程（内置删除操作熔断保护） | Python 3.11+ 标准库 + `.env` | 需配置 |
| **`briefing`** | **周报与月度复盘**：个人/团队周报、高管月报草稿与月度自评（含素材收集与格式契约校验） | Python 3.11+ 标准库 | 需配置 |
| **`memory-dream`** | **本地记忆库离线巡检**：对本地 Markdown 记忆库与联系人库做只读健康审计、断链检测与整理 | Python 3.11+ 标准库（可配合 MemDock） | Ready |

## 快速安装（3 种方式，按门槛从低到高）

### 方式一：WorkBuddy 零命令行安装（最适合国内职场用户）

**方法 A（一句话让 WorkBuddy 自己装）**：直接在 WorkBuddy 对话框粘贴下面这句话（按需替换技能名）：

```text
请从 https://github.com/littleshell112/enterprise-agent-skills 安装 bid-lifecycle 和 docx-pipeline 这两个 Skill，并告诉我触发方式。
```

**方法 B（免 Git 手动拖入）**：
1. 点击页面右上角绿色 `Code` → `Download ZIP` 下载并解压。
2. 打开 `skills/` 目录，把你需要用的技能文件夹（例如 `bid-lifecycle`、`docx-pipeline`，确保里面包含 `SKILL.md`）复制到 WorkBuddy 的用户级或项目级技能目录。
3. 无需重启，在对话里直接提对应需求即可触发。

### 方式二：使用 `npx skills` 一键安装单个 Skill（开发者推荐）

无需克隆整个仓库，按需安装任意单个技能：

```bash
# 安装招投标全生命周期 Skill
npx skills add littleshell112/enterprise-agent-skills --skill bid-lifecycle

# 安装 Markdown 转标准 Word 排版 Skill
npx skills add littleshell112/enterprise-agent-skills --skill docx-pipeline

# 安装政企方案撰写 Skill
npx skills add littleshell112/enterprise-agent-skills --skill gov-enterprise-scheme
```

### 方式三：克隆全量仓库（Claude Code / Cursor / Codex / Antigravity）

```bash
git clone https://github.com/littleshell112/enterprise-agent-skills.git
```

将 `skills/<skill-name>` 软链或复制到对应客户端的 Skills 目录即可使用。

## 常见问题（FAQ）

- **国内下载慢或 `git clone` 超时怎么办？** 可直接点击页面右上角 `Code` → `Download ZIP` 下载压缩包，按需取出单个 Skill 文件夹即可，不影响使用。
- **安装后 AI 没有自动触发某个 Skill？** 在对话中显式提及技能名或核心场景词（例如「用 `bid-lifecycle` 帮我做招标参数去品牌化检查」），即可精准触发。
- **涉及敏感项目材料安全吗？** 本仓库所有 Skill 均为纯本地提示词与本地脚本（`dingtalk` 除外，仅连接你自己配置的钉钉应用），不包含任何第三方数据回传；建议涉及敏感政企文档时配合本地脱敏或 `MemDock` 的写前防泄露机制使用。

## 相关开源项目

这套 Skills 源自我的日常政企交付与 AI 工程实践，如果你也在使用 WorkBuddy / Claude Code / Cursor，推荐搭配另外两个开源项目一起使用：

- [**workbuddy-auto-checkin**](https://github.com/littleshell112/workbuddy-auto-checkin) — WorkBuddy 每日积分自动签到工具（Windows），基于本地命名管道 IPC 双向认证，免抓包不碰 Token、零第三方依赖、双击一键安装。
- [**MemDock**](https://github.com/littleshell112/MemDock) — 本地优先的 Markdown 跨工具记忆层（MCP），支持 WorkBuddy / Claude Code / Cursor / Codex / Antigravity，零 Docker、零 Git 污染、内置 11 条写前防密钥泄露拦截规则。
