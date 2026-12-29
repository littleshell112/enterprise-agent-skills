---
name: docx-pipeline
description: "Markdown 转 Word、套用模板、统一既有 DOCX 排版，或检查字体、段落、表格、封面、H1-H8 自动编号及目录，并进行格式与视觉验收。"
---

# DOCX Pipeline

统一处理 **Markdown 转 Word 生成** 与 **存量 Word 文档检查、标准化及验收**。本技能采用渐进式加载架构：`SKILL.md` 仅负任务路由、核心约束与命令分发；具体参数表、预设细节、多级标题规范与视觉验收标准拆分为独立参考文件，按当前任务按需读取。

## 核心原则与安全边界

1. **用户规则与模板最优先**：用户本次明确要求与提供的模板优先于任何内置预设。未指定法定标准时，将默认版式表述为"政企技术文档默认版式"，不冒充法定公文标准。
2. **关注点分离**：将"结构转换 (`md_to_docx.py`)"、"旧版兼容后处理 (`post_process_docx.py`)"与"规范化排版及校验 (`word_standardizer.py`)"解耦，不在多处重复维护视觉参数。
3. **非破坏性默认行为**：处理已有 DOCX 时默认输出新文件，不删除或覆盖原件；仅当用户明确授权覆盖时才使用 `--in-place` 或 `--force`。
4. **严禁捏造封面元数据**：启用 `--polished` 或 `--cover-layout` 时，必须具备标题、编制单位、编写人和日期。缺失任何一项时立即停止并向用户确认，绝不从文件名、正文或当前日期猜测补写。
5. **保护文档内容与状态**：不擅自改写正文、标题文字或表格数据；不移除批注、修订、书签、超链接或嵌入对象。遇到 `.doc`、`.wps`、加密或损坏文件时先提示转换或解除保护。

## 任务路由与渐进式加载指南

根据用户的输入文件类型与目标诉求，在以下 5 条任务路径中选择匹配的一条，**仅读取该路径要求加载的 `references/` 文档**并调用对应脚本：

| 任务路径 | 触发场景 | 按需加载参考文档 | 执行脚本与子命令 |
|---|---|---|---|
| **路径 A：Markdown 转美观标准 Word（推荐默认）** | 将 `.md` 转为带封面、H1-HN 多级编号、内置自动目录与验收报告的政企方案/报告 | `references/md-conversion-guide.md`<br>`references/visual-design.md` | `scripts/md_to_docx.py --polished` |
| **路径 B：Markdown 转传统中文标准或简易版式** | 将 `.md` 转为传统仿宋小四 (`--cn-std`)、简易合同 (`--simple-layout`) 或自定义 `.dotm` 模板文档 | `references/md-conversion-guide.md` | `scripts/md_to_docx.py --cn-std` 等 |
| **路径 C：已有 DOCX 只读格式体检** | 检查现有 `.docx` 的字体、字号、段落、页边距、表格与修订偏差，不修改原文件 | `references/format-presets.md` | `scripts/word_standardizer.py inspect` |
| **路径 D：已有 DOCX 版式标准化与目录重构** | 将现有 `.docx` 统一为预设或自定义格式、映射 `H1-H8` 八级编号、插入内置自动目录或排版封面 | `references/format-presets.md`<br>按需加读 `multilevel-headings.md` / `visual-design.md` / `formatting-rules.md` | `scripts/word_standardizer.py apply` |
| **路径 E：DOCX 机器验收与人工视觉复核** | 对生成或标准化后的 `.docx` 运行合规检验并出具合规报告 | `references/acceptance-checklist.md` | `scripts/word_standardizer.py validate` |

## 各任务路径执行步骤

### 路径 A：Markdown 转美观标准 Word (`--polished`)

适用于一般政企方案、项目报告及需要"既标准又好看"的 Markdown 转换任务（内部串联 Pandoc 转换、封面预处理、`word_standardizer.py` 的 `enterprise-polished` 预设及自动验证）：

1. 读取 [references/md-conversion-guide.md](references/md-conversion-guide.md) 与 [references/visual-design.md](references/visual-design.md)。
2. 核对封面四要素（标题、`organization/unit`、`compiler/author`、`date`），可通过 YAML frontmatter 或命令行参数传入。
3. 执行一键美观转换（以下示例使用本机 Python 环境，非本技能目录运行时请将 `scripts/...` 替换为完整路径）：

```powershell
# Markdown 含完整 YAML frontmatter
uv run scripts/md_to_docx.py input.md -o output.docx --polished

# AI 生成 Markdown（提取首个 # 为标题，## 上移为一级标题）+ 命令行传入封面信息
uv run scripts/md_to_docx.py input.md -o output.docx --polished --ai-md --organization "编制单位" --cover-author "编写人" --cover-date "2026年8月12日"
```

4. 检查生成的同名 `.format.json` 与 `.format.md` 报告，确认 `passed=true` 且 `violations=0`，并按 [references/acceptance-checklist.md](references/acceptance-checklist.md) 完成视觉复核。

### 路径 B：Markdown 转传统中文标准或简易合同 (`--cn-std` / `--simple-layout`)

适用于不需要 `enterprise-polished` 分级留白、需沿用旧版 `post_process_docx.py` 流水线、手写合同条款或套用自定义 `.dotm` 模板的场景：

1. 读取 [references/md-conversion-guide.md](references/md-conversion-guide.md) 查看完整参数表、模板继承优先级与故障排除；若涉及客户模板或招投标规范，加读 [references/formatting-rules.md](references/formatting-rules.md)。
2. 按场景选择转换命令：

```powershell
# AI 生成 Markdown + 传统政企标准后处理（仿宋小四、段前段后 0、首页分节、目录与页码）
uv run scripts/md_to_docx.py input.md -o output.docx --cn-std --ai-md

# 商务合同/简易公文（不生成封面与目录分节，剥离标题自动编号并添加全局页码）
uv run scripts/md_to_docx.py input.md -o output.docx --simple-layout --strip-heading-num

# 指定自定义模板转换
uv run scripts/md_to_docx.py input.md -o output.docx -t my-template.dotm --cn-std
```

### 路径 C：已有 DOCX 只读格式体检 (`inspect`)

当用户需要评估现有 Word 文档格式合规度，或在修改前先排查结构与修订状态时：

1. 读取 [references/format-presets.md](references/format-presets.md) 确定对标预设（默认使用 `enterprise-technical`）。
2. 运行只读检查命令（不修改输入文件）：

```powershell
uv run scripts/word_standardizer.py inspect input.docx --preset enterprise-technical --report output.inspect.json --report-md output.inspect.md
```

3. 根据报告向用户说明段落/表格/分节数量、字体与页边距偏差、是否存在批注/修订及需人工判断的版式。

### 路径 D：已有 DOCX 标准化、八级标题与内置目录 (`apply`)

当用户需要将现有 `.docx` 统一为标准版式、构建 `H1-H8` 自动编号体系或插入 Word 内置"自动目录 1"时：

1. 必读 [references/format-presets.md](references/format-presets.md) 选择预设（`enterprise-technical`、`enterprise-polished` 或 `simple-business`）或准备 `--config custom.json`。
2. 按子任务加读参考文档：

   - 涉及 `H1-H8` 样式映射、八级共享编号或 Word 内置自动目录：读取 [references/multilevel-headings.md](references/multilevel-headings.md)。
   - 涉及封面排版 (`--cover-layout`) 或视觉层次优化：读取 [references/visual-design.md](references/visual-design.md)。
   - 涉及客户模板、正式公文或投标响应文件：读取 [references/formatting-rules.md](references/formatting-rules.md)。
   - 仅需旧版轻量后处理（如标题统一降级 `--downgrade` 或剥离编号）：读取 [references/md-conversion-guide.md](references/md-conversion-guide.md) 中 `post_process_docx.py` 章节。
3. 先执行路径 C (`inspect`)，再执行标准化命令：

```powershell
# 标准政企技术版式（段前段后 0、仿宋小四、表格实线自适应）
uv run scripts/word_standardizer.py apply input.docx -o output.docx --preset enterprise-technical --report output.apply.json --report-md output.apply.md

# 兼顾规范与美观（含封面排版、6 级标题编号与 3 级内置自动目录）
uv run scripts/word_standardizer.py apply input.docx -o output.docx --preset enterprise-polished --cover-layout --heading-levels 6 --toc-levels 3 --report output.apply.json --report-md output.apply.md

# 创建完整八级标题体系 (H1-H8)、八级自动目录与一级标题前分页
uv run scripts/word_standardizer.py apply input.docx -o output.docx --preset enterprise-technical --heading-levels 8 --toc-levels 8 --h1-page-break
```

### 路径 E：机器验收与人工视觉复核 (`validate`)

在完成路径 A 或路径 D 后，或当用户单独要求验收某份 DOCX 时：

1. 读取 [references/acceptance-checklist.md](references/acceptance-checklist.md)。
2. 运行机器验收命令：

```powershell
uv run scripts/word_standardizer.py validate output.docx --preset enterprise-technical --require-heading-levels 8 --require-toc-levels 8 --report output.validate.json --report-md output.validate.md
```

3. 汇总交付物（原始文件未改动说明、新生成的 DOCX、JSON/Markdown 报告、机器校验结果及需人工在 Word 中复核的视觉项）。

## 运行环境与依赖痛点提示

- **Pandoc (>=3.0)**：路径 A 与路径 B 必需。脚本优先查找 `PATH`，并回退检查 `%LOCALAPPDATA%\Pandoc`、`%ProgramFiles%\Pandoc` 与 `%ProgramFiles%\Quarto\bin\tools`。未找到时立即报错停止，不静默产出残缺文档。
- **桌面版 Microsoft Word**：当 `--toc-levels > 0` 时，`word_standardizer.py` 会通过 `scripts/insert_word_auto_toc.ps1` 调用 Word 内置构件库插入并刷新"自动目录 1"内容控件。若环境中无桌面版 Word，应停止并明确说明，不降级为静态文本或裸域。
- **参数互斥约束**：`md_to_docx.py` 的 `--polished` 不能与 `--simple-layout`、`--strip-heading-num` 或 `--no-document-layout` 同时使用；与 `--cn-std` 同传时由美观模式接管最终版式。
