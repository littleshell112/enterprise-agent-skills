# Markdown 转 DOCX 与后处理参考指南

本文档仅在执行 **Markdown 转 Word (`scripts/md_to_docx.py`)** 或 **旧版独立后处理 (`scripts/post_process_docx.py`)** 任务时按需加载。

## 1. 两阶段流水线架构

```text
Markdown 文件
    │
    ▼
【阶段一】scripts/md_to_docx.py（Pandoc 引擎）
    ├─ 预处理A（--ai-md）：提取 # 文档标题到 YAML，## 上移为 Heading 1
    ├─ 预处理B：剥离标题手写编号前缀
    ├─ .dotm -> 临时 .docx（供 Pandoc reference-doc 使用）
    ├─ Pandoc 核心转换
    ├─ 如 --cn-std -> 调用【阶段二A】
    └─ 如 --polished -> 调用【阶段二B】
    │
    ▼
【阶段二A】scripts/post_process_docx.py（传统中文标准/兼容路径）
    ├─ 统一仿宋字体 + 小四字号（含 w:eastAsia 东亚字体属性注入）
    ├─ 段前 0 行 + 段后 0 行 + 1.5 倍行距（正文、标题、目录、页眉页脚与表格单元格）
    ├─ 表格实线全边框（0.5 磅黑色）+ 根据窗口自动调整宽度 (tblLayout=autofit, 100%)
    ├─ 全文所有节锁定标准 A4 纸张（210mm x 297mm），页边距设为 Word"中等"（上下 1 英寸，左右 0.75 英寸）
    ├─ 标题首页独立为第 1 节，无页眉、无页码
    ├─ 第 2 节取消链接到前一节，页脚底端居中页码从 1 开始
    ├─ 第 2 节开头插入自动目录，目录后普通分页（不再额外分节）
    ├─ 目录 1/2/3 级左对齐；每个一级目录项前增加段前空行
    ├─ 图表块归一化（在图片、加粗图题与斜体说明间插入分段空行，避免 Pandoc 粘连）
    ├─ 清理 VML 装饰线（由 Markdown --- 转换产生）
    └─ 可选：一级标题前插入分页符（--page-break）

【阶段二B】美观路径（--polished）
    ├─ scripts/post_process_docx.py：封面信息准备、封面/正文分节、正文页码、目录位置
    └─ scripts/word_standardizer.py：应用 enterprise-polished、H1-HN、Word 内置自动目录、生成 .format.json/.format.md 验收报告
```

## 2. 支持的 Markdown 元素与多级列表

| Markdown 元素 | 映射 Word 样式 |
|---|---|
| `# 标题1` .. `###### 标题6` | `Heading 1` .. `Heading 6` |
| 普通段落 | `Normal` |
| `- 无序列表`（支持 4 空格缩进多级） | `List Bullet` / `List Bullet 2-5` |
| `1. 有序列表`（支持 4 空格缩进多级） | `List Number` / `List Number 2-5` |
| `> 引用` | `Quote` |
| `` `代码块` `` | `Code` |
| `\| 表格 \|` | `Table Grid` |

### Markdown 编写与安全剥离规范

- **避免标题手写编号**：标题不要写如 `## 1.2 标题`，模板或 `word_standardizer.py` 会自动绑定多级编号。
- **智能剥离不误伤正文**：后处理脚本自动剥离标题样式段落的手写编号（如 `1.1 项目背景`、`一、合作背景`、`（一）` 及跨 run 匹配），但不会改动 `Normal` 正文、列表项或表格单元格中的 `1. `、`2. ` 正常罗列。
- **美观模式封面元数据**：`--polished` 必须提供标题、编制单位、编写人和日期（命令行参数优先于 YAML frontmatter）：

```yaml
---
title: 智慧文旅一体化平台总体技术实施方案
organization: 示例科技有限公司
author: 项目交付组
date: 2026年8月12日
---
```

## 3. CLI 参数说明

### 3.1 `scripts/md_to_docx.py` 参数表

| 参数 | 说明 |
|---|---|
| `input` | 输入的 Markdown 文件路径（支持多个文件或通配符，如 `"docs/*.md"`） |
| `-o, --output` | 输出的 Word 文档路径或目录（可选，默认输出到源文件同目录） |
| `-t, --template` | Word 模板文件路径（可选，默认 `assets/template.dotm`，支持 `.dotm`/`.dotx`/`.docx`） |
| `--polished` | 使用 `enterprise-polished` 一次生成美观封面、正文层次、内置自动目录和同名验收报告 |
| `--cn-std` | 开启传统中文标准排版优化（仿宋、小四、边框、首页分节、目录、页码、中等页边距、装饰线清理） |
| `--ai-md` | AI 生成模式：将首个 `#` 标题作为文档标题从正文移除，`##` 自动映射为 `Heading 1` |
| `--shift-heading` | 手动平移标题层级（`--ai-md` 已自动处理，一般无需同时使用） |
| `--no-document-layout` | 与 `--cn-std` 配合使用，关闭首页分节、目录、页码和中等页边距处理 |
| `--strip-heading-num` | 解耦多级列表：将标题样式转换为 `Normal` 并保留加粗和字号，避免模板自动多级编号 |
| `--add-page-number` | 独立添加页码：为所有页面底部中心添加普通数字页码（非 document-layout 模式下独立生效） |
| `--simple-layout` | 简易公文/合同模式：不生成封面与目录分节，但保留标准页边距并自动添加全局页码 |
| `--organization` | 封面编制单位，优先于 frontmatter 的 `organization/unit` |
| `--cover-author` | 封面编写人，优先于 frontmatter 的 `compiler/author` |
| `--cover-date` | 封面日期，优先于 frontmatter 的 `date` |
| `--heading-levels` | 美观模式创建 `H1-HN`，默认 6，范围 1-8 |
| `--toc-levels` | 美观模式目录深度，默认 3；`0` 表示不插入 |
| `--format-report` / `--format-report-md` | 自定义格式验收报告路径；默认与输出 DOCX 同名 |
| `-v, --verbose` | 显示详细调试日志 |

### 3.2 `scripts/post_process_docx.py` 参数表（独立后处理已有 DOCX）

| 参数 | 说明 |
|---|---|
| `input` | 输入的 DOCX 文件路径（必需） |
| `-o, --output` | 输出路径（可选，默认原地覆盖） |
| `--page-break` | 在每个一级标题前插入分页符（默认关闭） |
| `--downgrade` | 标题统一降级：`H1->H2`, `H2->H3`...（默认关闭） |
| `--no-document-layout` | 关闭首页分节、目录、页码和中等页边距处理，仅保留字体、段落、表格等基础后处理 |
| `--strip-heading-num` | 将标题样式强制转换为 `Normal` 并保留加粗，彻底剥离模板多级列表编号 |
| `--add-page-number` | 在未生成标准分节时，单独在所有页面底部添加居中页码 |
| `--simple-layout` | 简易排版模式：不进行首页和目录分节，但保留页面边距并自动注入全局页码 |
| `-v, --verbose` | 显示详细调试日志 |

## 4. 典型场景选型速查

| 场景 | 推荐命令 |
|---|---|
| 一般政企方案/报告（兼顾规范与美观） | `scripts/md_to_docx.py input.md -o out.docx --polished` |
| AI Markdown + 美观封面 | `scripts/md_to_docx.py input.md -o out.docx --polished --ai-md --organization "单位" --cover-author "编写人" --cover-date "2026年8月12日"` |
| AI 生成 Markdown（传统 `--cn-std`） | `scripts/md_to_docx.py input.md -o out.docx --cn-std --ai-md` |
| 政企函件/回复（单章，手写 `#` 即一级标题） | `scripts/md_to_docx.py input.md -o out.docx --cn-std` |
| 商务合同/简易公文（手写条款标题，无封面） | `scripts/md_to_docx.py input.md -o out.docx --simple-layout --strip-heading-num` |
| 对已有 DOCX 补做传统后处理或章节分页 | `scripts/post_process_docx.py input.docx -o out.docx --page-break` |

## 5. Python API 调用示例

```python
import sys
from pathlib import Path

# 将本技能的 scripts 目录加入模块搜索路径
sys.path.insert(0, str(Path("scripts").resolve()))

from md_to_docx import convert_single_file
from post_process_docx import process_document

# 方式一：美观模式转换
convert_single_file(
    input_path="input.md",
    output_path="polished.docx",
    polished=True,
    organization="编制单位",
    cover_author="编写人",
    cover_date="2026年8月12日",
    heading_levels=6,
    toc_levels=3,
)

# 方式二：传统中文标准转换
convert_single_file(
    input_path="input.md",
    output_path="output.docx",
    template_path="assets/template.dotm",
    cn_std=True,
    document_layout=True,
)
```

## 6. 常见故障排除

- **没有生成首页、目录或页码**：确认 AI 生成的 Markdown 已加 `--ai-md`（使首个 `#` 转为 Word `Title` 样式）；若只想保留基础清理，使用 `--no-document-layout`。
- **一级标题前出现意外空白页**：`post_process_docx.py` 默认关闭一级标题前分页；若误传了 `--page-break`，移除后重试。
- **多级列表编号或样式未生效**：检查 `assets/template.dotm` 或自定义模板中是否正确定义了 `Heading 1-6` 与 `List Number 1-5` 样式名称（区分大小写）。
