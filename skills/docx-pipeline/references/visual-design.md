# Word 视觉版式规则

## 1. 决策顺序

按以下顺序处理冲突：

1. 用户本次明确要求；
2. 用户模板、招标文件、客户规范或法定格式；
3. 项目级版式约定；
4. 本技能的合规预设；
5. 本文件的视觉优化建议。

美观不能改变正文、标题文字、数据、层级关系、签章位置或固定表单结构。硬性规范与视觉建议冲突时，保留硬性规范，并在交付说明中记录未应用的视觉项。

## 2. 推荐封面

`enterprise-polished` 的默认封面采用克制的政企报告风格：

| 元素 | Word 样式 | 默认版式 |
|---|---|---|
| 文档标题 | `Title` / `标题` | 首页横向居中，黑体 22 pt（二号），加粗，段前 210 pt、段后 30 pt |
| 编制单位 | `Author` / `作者` / `Cover Info` / `封面信息` | 居中，仿宋 16 pt（三号），段后 6 pt |
| 编写人 | 同上 | 居中，仿宋 16 pt（三号），段后 6 pt |
| 日期 | `Date` / `日期` / `Cover Date` / `封面日期` | 居中，仿宋 16 pt（三号），段后 6 pt |

标题位于首页视觉中部偏上，三项信息紧随标题形成一个信息块。封面不使用装饰横线、渐变、阴影或大面积色块，除非用户模板明确要求。标题过长时优先自然换成两行，不压缩到小于 18 pt；仍放不下时再降低字号或减少段前留白，并进行视觉复核。

`--cover-layout` 只排版已有字段，不从文件名、正文或旧文档推测单位、编写人和日期。推荐在 Markdown 中显式提供：

```yaml
---
title: 文档标题
author:
  - 编制单位：待填写
  - 编写人：待填写
date: 2026年8月12日
---
```

转换后应有 1 个 `Title` 段落和至少 3 个 `Author/Date/封面信息` 段落。若转换器把多名 author 合并到一个段落，先在 DOCX 中拆成三个封面信息段落或使用 Pandoc 自定义样式，再执行验收。

## 3. 正文视觉节奏

- 正文：仿宋 12 pt（小四），1.5 倍行距，两端对齐，首行缩进 2 个汉字；列表、代码、题注、表格单元格和居中说明不套正文首行缩进。
- H1：黑体 16 pt，段前 12 pt、段后 6 pt；需要章级分页时使用 `--h1-page-break`。
- H2：黑体 14 pt，段前 10 pt、段后 4 pt。
- H3：黑体 12 pt，段前 6 pt、段后 3 pt。
- H4-H8：黑体 12 pt，段前 3 pt、段后 0 pt；编号起点保持在正文左边界。
- 标题启用“与下段同页”和孤行控制，避免标题孤悬页末。
- 正文启用孤行控制；不通过插入多余空段落制造留白。
- 目录通常显示 3 级，文档内部仍可保留 6-8 级标题。只有规范条款或超大型方案才显示更深目录。

若项目明确要求所有标题段前段后为 0，使用 `enterprise-technical`，不要套用上述标题留白。

## 4. 表格、图片和题注

- 表格宽度适应窗口，使用 0.5 pt 黑色实线边框；美观型预设禁止单行跨页拆分。
- 表格单元格不做两字符首行缩进。表头加粗、重复表头、单元格内边距和列宽需要结合内容与模板人工检查；脚本不凭首行内容猜测表头。
- 图片默认保持原尺寸和环绕方式，避免标准化破坏版面。
- `Caption/题注/图注/表注` 使用宋体 10.5 pt（五号）、单倍行距、居中，图注与对象尽量同页。
- 复杂表格、浮动图片、文本框、公式和 SmartArt 必须渲染检查。

## 5. Markdown 到 Word 推荐流水线

先完成结构转换，再做统一排版：

推荐使用一键美观模式（内部自动串联封面准备、标准化与验收）：

```powershell
uv run scripts\md_to_docx.py input.md -o final.docx --polished --ai-md --organization "编制单位" --cover-author "编写人" --cover-date "2026年8月12日"
```

如需分步调试中间产物，也可依次调用同目录下的脚本：

```powershell
uv run scripts\md_to_docx.py input.md -o draft.docx --ai-md --cn-std --no-document-layout
uv run scripts\word_standardizer.py apply draft.docx -o final.docx --preset enterprise-polished --cover-layout --heading-levels 6 --toc-levels 3 --report final.apply.json --report-md final.apply.md
uv run scripts\word_standardizer.py validate final.docx --preset enterprise-polished --require-cover-layout --require-heading-levels 6 --require-toc-levels 3 --report final.validate.json --report-md final.validate.md
```

使用 `--no-document-layout` 是为了避免转换阶段先在 `Title` 后分节，导致单位、编写人和日期被拆出封面。目录、页码和分节若有客户模板要求，以模板为准；不要重复插入目录或分页。

## 6. 视觉验收

机器验收通过后，仍需渲染或用 Word 打开逐页检查：

- 首页标题是否在视觉中部偏上，长标题是否自然换行；
- 单位、编写人、日期是否完整、居中且与标题距离协调；
- 封面后是否恰好进入下一页，没有额外空白页；
- 目录是否过深、是否溢出、页码是否更新；
- 标题是否孤悬页末，正文是否出现明显孤行；
- 表格是否越界、断裂，图片和题注是否分离；
- 页面密度是否均衡，是否存在由空段落造成的异常留白。

不能渲染时，只能报告结构和格式字段已验证，不得声称视觉效果已确认。
