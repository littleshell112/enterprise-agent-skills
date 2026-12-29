#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "python-docx",
# ]
# ///
"""
DOCX 后处理脚本：字体统一、表格自适应、剥离标题手写编号。
"""
import argparse
import logging
import re
import sys
from copy import deepcopy
from pathlib import Path

try:
    from docx import Document
    from docx.text.paragraph import Paragraph
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import qn
    from docx.oxml.ns import nsdecls
    from docx.shared import Inches, Pt, Mm
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_BREAK, WD_ALIGN_PARAGRAPH
except ImportError:
    print("[ERROR] 请先安装 python-docx: pip install python-docx")
    sys.exit(1)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# 需剥离的标题前缀正则。仅由标题样式段落调用，避免误伤正文、列表、表格单元格。
STRIP_PATTERNS = [
    (re.compile(r'^(?:\d+(?:\.\d+)+(?:[\.、．])?|\d+[\.、．])\s*'), '点分数字编号'),
    (re.compile(r'^(?:第[一二三四五六七八九十百]+章|[一二三四五六七八九十百]+[、．.])\s*'), '中文序号'),
    (re.compile(r'^（[一二三四五六七八九十]+）\s*'), '括号中文序号'),
    (re.compile(r'^场景[一二三四五六七八九十\d]+[：:]\s*'), '场景序号'),
]

FONT_NAME = '仿宋'
TOC_HEADING = '目录'
TOC_STYLE_ALIASES = {
    1: ('TOC 1', '目录 1'),
    2: ('TOC 2', '目录 2'),
    3: ('TOC 3', '目录 3'),
}
COVER_INFO_STYLE = 'Cover Info'
COVER_SOURCE_STYLES = {
    'Subtitle', '副标题', 'Author', '作者', 'Date', '日期',
    COVER_INFO_STYLE, '封面信息', 'Cover Unit', '封面单位',
    'Cover Author', '封面编写人', 'Cover Date', '封面日期',
}

def set_run_font(run, font_name=FONT_NAME):
    """将 run 的字体设置为指定中文字体（同时设置西文与东亚字体）。"""
    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), font_name)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)

def is_heading_style(style_name):
    """判断段落是否为 Word 标题样式，兼容中英文样式名。"""
    return bool(re.match(r'^(Heading|标题)\s*\d+$', style_name or ''))

def apply_paragraph_spacing(paragraph):
    """统一段前 0、段后 0、1.5 倍行距。"""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.5

def strip_prefix_from_paragraph(paragraph):
    """
    从段落开头剥离手写编号前缀，支持前缀跨多个 run 的情况。
    返回是否发生了剥离。
    """
    text = paragraph.text
    if not text:
        return False

    for pattern, label in STRIP_PATTERNS:
        m = pattern.match(text)
        if m:
            prefix = m.group(0)
            chars_to_remove = len(prefix)
            for run in paragraph.runs:
                if not run.text:
                    continue
                if len(run.text) <= chars_to_remove:
                    chars_to_remove -= len(run.text)
                    run.text = ''
                else:
                    run.text = run.text[chars_to_remove:]
                    chars_to_remove = 0
                    break
            logger.debug(f"剥离{label}: '{prefix}' -> '{paragraph.text[:30]}...'")
            return True
    return False

def process_paragraph(paragraph, set_spacing=True, strip_heading_num=False, doc=None):
    """处理单个段落：统一字体 + 段落间距 + 剥离多余编号 + 标题/正文对齐。"""
    style_name = paragraph.style.name if paragraph.style else ''
    is_title = (style_name == 'Title')
    is_heading_original = is_heading_style(style_name)
    
    if strip_heading_num and is_heading_style(style_name) and doc:
        level = 1
        m = re.match(r'^(?:Heading|标题)\s*(\d)$', style_name)
        if m:
            level = int(m.group(1))
        
        try:
            paragraph.style = doc.styles['Normal']
        except KeyError:
            pass
            
        for run in paragraph.runs:
            run.bold = True
            if level == 1:
                run.font.size = Pt(14)
            else:
                run.font.size = Pt(12)
                
        style_name = 'Normal'
        is_title = False
    
    for run in paragraph.runs:
        set_run_font(run)
        if is_title:
            run.font.size = Pt(16)  # 三号字体
            
    # 仅针对标题样式的段落执行手写编号剥离，避免误伤正文、列表与表格内容
    if is_heading_original:
        strip_prefix_from_paragraph(paragraph)
    
    if set_spacing:
        apply_paragraph_spacing(paragraph)

    # 标题居中，正文（非标题类）两端对齐
    if is_title:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif not is_heading_style(style_name):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

def set_table_borders(table, sz='4', color='000000'):
    """设置表格所有边框为实线，并清除单元格级边框覆盖。"""
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else tbl.get_or_add_tblPr()

    # 设置表格级边框
    tblBorders = tblPr.first_child_found_in('w:tblBorders')
    if tblBorders is None:
        tblBorders = parse_xml(f'<w:tblBorders {nsdecls("w")}></w:tblBorders>')
        tblPr.append(tblBorders)

    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        element = tblBorders.find(qn(f'w:{border_name}'))
        if element is None:
            element = parse_xml(f'<w:{border_name} {nsdecls("w")}/>')
            tblBorders.append(element)
        element.set(qn('w:val'), 'single')
        element.set(qn('w:sz'), sz)
        element.set(qn('w:space'), '0')
        element.set(qn('w:color'), color)

    # 清除单元格级边框，避免覆盖表格级设置
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcBorders = tcPr.first_child_found_in('w:tcBorders')
            if tcBorders is not None:
                tcPr.remove(tcBorders)

def process_table(table, strip_heading_num=False, doc=None):
    """处理表格：根据窗口自动调整 + 实线全边框 + 单元格内段落字体与编号清理。"""
    # AutoFit to Window: preferred width = 100%, layout = autofit.
    table.autofit = True
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else tbl.get_or_add_tblPr()
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.insert(0, tblW)
    tblW.set(qn('w:type'), 'pct')
    tblW.set(qn('w:w'), '5000')

    tblLayout = tblPr.tblLayout
    if tblLayout is None:
        tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="autofit"/>')
        tblPr.append(tblLayout)
    else:
        tblLayout.set(qn('w:type'), 'autofit')

    # 设置实线全边框
    set_table_borders(table, sz='4', color='000000')

    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                process_paragraph(paragraph, strip_heading_num=strip_heading_num, doc=doc)

def set_medium_margins(section):
    """应用标准 A4 纸张（210mm x 297mm）与 Word“中等”页边距（上下 1 英寸，左右 0.75 英寸）。"""
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

def clear_header_footer_part(part):
    """清空页眉/页脚内容，保留容器本身。"""
    element = part._element
    for child in list(element):
        element.remove(child)
    part.add_paragraph()

def add_page_field(paragraph):
    """插入 Word PAGE 域，显示为普通数字页码。"""
    run = paragraph.add_run()

    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fld_begin)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' PAGE '
    run._r.append(instr)

    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fld_sep)

    text = OxmlElement('w:t')
    text.text = '1'
    run._r.append(text)

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_end)

    set_run_font(run)

def set_page_number_start(section, start=1):
    """设置当前节页码从指定数字开始。"""
    sectPr = section._sectPr
    pg_num_type = sectPr.find(qn('w:pgNumType'))
    if pg_num_type is None:
        pg_num_type = OxmlElement('w:pgNumType')
        sectPr.append(pg_num_type)
    pg_num_type.set(qn('w:start'), str(start))
    pg_num_type.set(qn('w:fmt'), 'decimal')

def remove_section_header_footer_refs(sectPr):
    """删除某节的页眉页脚引用，使该节不显示页眉页脚。"""
    for tag in ('w:headerReference', 'w:footerReference'):
        for ref in list(sectPr.findall(qn(tag))):
            sectPr.remove(ref)

def get_or_add_section_break_after(paragraph):
    """
    在段落末尾放置 nextPage 分节符。
    该段落成为第 1 节，后续段落成为第 2 节，并显式锁定为 A4 纸张。
    """
    pPr = paragraph._p.get_or_add_pPr()
    sectPr = pPr.find(qn('w:sectPr'))
    if sectPr is None:
        body_sectPr = paragraph.part.document._element.body.sectPr
        sectPr = deepcopy(body_sectPr) if body_sectPr is not None else OxmlElement('w:sectPr')
        pPr.append(sectPr)

    sect_type = sectPr.find(qn('w:type'))
    if sect_type is None:
        sect_type = OxmlElement('w:type')
        sectPr.insert(0, sect_type)
    sect_type.set(qn('w:val'), 'nextPage')

    pgSz = sectPr.find(qn('w:pgSz'))
    if pgSz is None:
        pgSz = OxmlElement('w:pgSz')
        sectPr.append(pgSz)
    pgSz.set(qn('w:w'), '11906')
    pgSz.set(qn('w:h'), '16838')

    remove_section_header_footer_refs(sectPr)
    return sectPr

def remove_paragraph(paragraph):
    """从文档中删除段落，不改动其余内容。"""
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None

def insert_paragraph_after(paragraph, text='', style=None):
    """在指定段落后插入新段落并返回 Paragraph 对象。"""
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    inserted = Paragraph(new_p, paragraph._parent)
    if text:
        inserted.add_run(text)
    if style is not None:
        inserted.style = style
    return inserted

def get_or_create_cover_info_style(doc):
    """获取供 word-standardizer 识别的封面信息样式。"""
    try:
        return doc.styles[COVER_INFO_STYLE]
    except KeyError:
        style = doc.styles.add_style(COVER_INFO_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        try:
            style.base_style = doc.styles['Normal']
        except KeyError:
            pass
        return style

def leading_cover_metadata_paragraphs(doc, title_paragraph):
    """返回标题后的 Pandoc Author/Date/封面信息段落。"""
    paragraphs = doc.paragraphs
    try:
        start = next(
            index for index, paragraph in enumerate(paragraphs)
            if paragraph._p is title_paragraph._p
        )
    except StopIteration:
        return []

    result = []
    for paragraph in paragraphs[start + 1:start + 12]:
        style_name = paragraph.style.name if paragraph.style else ''
        if style_name in COVER_SOURCE_STYLES:
            result.append(paragraph)
            continue
        if not paragraph.text.strip():
            continue
        break
    return result

def configure_cover_and_body_sections(doc, cover_anchor):
    """封面独立成节，正文节页码从 1 开始。"""
    get_or_add_section_break_after(cover_anchor)
    if len(doc.sections) < 2:
        raise RuntimeError('创建封面分节失败')

    title_section = doc.sections[0]
    body_section = doc.sections[1]
    remove_section_header_footer_refs(title_section._sectPr)
    body_section.header.is_linked_to_previous = False
    body_section.footer.is_linked_to_previous = False
    body_section.first_page_header.is_linked_to_previous = False
    body_section.first_page_footer.is_linked_to_previous = False
    body_section.different_first_page_header_footer = False
    clear_header_footer_part(body_section.header)
    clear_header_footer_part(body_section.footer)
    footer_paragraph = body_section.footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_paragraph_spacing(footer_paragraph)
    add_page_field(footer_paragraph)
    set_page_number_start(body_section, 1)
    enable_field_update_on_open(doc)

    for section in doc.sections:
        set_medium_margins(section)

def prepare_polished_document(
    doc_path,
    output_path=None,
    organization=None,
    author=None,
    document_date=None,
    toc_levels=3,
):
    """为 enterprise-polished 准备封面信息、分节、页码和目录占位符。"""
    doc_path = Path(doc_path).resolve()
    if not doc_path.exists():
        raise FileNotFoundError(doc_path)
    output_path = Path(output_path).resolve() if output_path else doc_path

    doc = Document(str(doc_path))
    title = find_title_paragraph(doc)
    if title is None:
        raise ValueError('未找到 Title 样式段落或文档标题，无法生成美观封面')

    existing_metadata = leading_cover_metadata_paragraphs(doc, title)
    existing_values = {}
    for paragraph in existing_metadata:
        style_name = paragraph.style.name if paragraph.style else ''
        text = paragraph.text.strip()
        if text and style_name in {'Author', '作者'} and 'author' not in existing_values:
            existing_values['author'] = text
        elif text and style_name in {'Date', '日期'} and 'date' not in existing_values:
            existing_values['date'] = text

    author = (author or existing_values.get('author') or '').strip()
    document_date = (document_date or existing_values.get('date') or '').strip()
    organization = (organization or '').strip()
    missing = [
        label for label, value in (
            ('编制单位', organization),
            ('编写人', author),
            ('日期', document_date),
        )
        if not value
    ]
    if missing:
        raise ValueError(
            '美观封面缺少必要信息: '
            + '、'.join(missing)
            + '。请在 frontmatter 或命令行中明确提供，脚本不会猜测。'
        )

    for paragraph in existing_metadata:
        remove_paragraph(paragraph)

    cover_style = get_or_create_cover_info_style(doc)
    anchor = title
    cover_items = []
    for label, value in (
        ('编制单位', organization),
        ('编写人', author),
        ('日期', document_date),
    ):
        if not value:
            continue
        anchor = insert_paragraph_after(anchor, f'{label}：{value}', cover_style)
        cover_items.append(label)

    configure_cover_and_body_sections(doc, anchor)

    if toc_levels:
        placeholder = insert_paragraph_after(anchor, '[[TOC]]')
        try:
            placeholder.style = doc.styles['Normal']
        except KeyError:
            pass
        body_break = insert_paragraph_after(placeholder)
        body_break.add_run().add_break(WD_BREAK.PAGE)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    logger.info(
        '[polished] 已准备封面与正文分节；封面信息=%s；目录层级=%s',
        len(cover_items),
        toc_levels,
    )
    return {
        'cover_items': cover_items,
        'missing_cover_items': [],
        'sections': len(doc.sections),
        'toc_levels': toc_levels,
        'output': str(output_path),
    }

def find_title_paragraph(doc):
    """优先使用 Pandoc/YAML 生成的 Title 段落作为首页标题。"""
    for paragraph in doc.paragraphs[:30]:
        if paragraph.text.strip() and paragraph.style and paragraph.style.name == 'Title':
            return paragraph

    core_title = (doc.core_properties.title or '').strip()
    if core_title and doc.paragraphs:
        title_paragraph = doc.paragraphs[0].insert_paragraph_before(core_title)
        try:
            title_paragraph.style = doc.styles['Title']
        except KeyError:
            pass
        return title_paragraph
    return None

def has_toc(doc):
    """检测文档中是否已存在 TOC 域，避免重复插入目录。"""
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            for instr in run._r.findall(qn('w:instrText')):
                if instr.text and 'TOC' in instr.text:
                    return True
    return False

def add_toc_field(paragraph):
    """插入 Word 自动目录域。"""
    run = paragraph.add_run()

    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fld_begin)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = r' TOC \o "1-3" \h \z \u '
    run._r.append(instr)

    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fld_sep)

    placeholder = OxmlElement('w:t')
    placeholder.text = '右键更新域以生成目录'
    run._r.append(placeholder)

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_end)

    set_run_font(run)

def find_style(doc, style_id, aliases=()):
    """按 styleId 或样式名查找样式，兼容中英文 Word 样式名。"""
    for style in doc.styles:
        if getattr(style, 'style_id', None) == style_id or style.name in aliases:
            return style
    return None

def get_or_create_toc_style(doc, level):
    """获取或创建 Word 自动目录使用的 TOC n 段落样式。"""
    style_id = f'TOC{level}'
    style = find_style(doc, style_id, TOC_STYLE_ALIASES[level])
    if style is not None:
        return style

    style = doc.styles.add_style(f'TOC {level}', WD_STYLE_TYPE.PARAGRAPH, builtin=True)
    try:
        style.style_id = style_id
    except Exception:
        style.element.set(qn('w:styleId'), style_id)

    try:
        style.base_style = doc.styles['Normal']
    except KeyError:
        pass
    return style

def configure_toc_styles(doc):
    """
    统一自动目录样式：
    - TOC 1/2/3 左对齐、无缩进；
    - 段前 0、段后 0、1.5 倍行距。
    """
    for level in (1, 2, 3):
        style = get_or_create_toc_style(doc, level)

        pf = style.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.left_indent = Pt(0)
        pf.first_line_indent = Pt(0)
        pf.right_indent = Pt(0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.5

def insert_toc_after_title(doc, title_paragraph):
    """在第 2 节开头插入自动目录，目录后使用普通分页符。"""
    if has_toc(doc):
        return

    paragraphs = doc.paragraphs
    title_idx = next(
        (idx for idx, paragraph in enumerate(paragraphs) if paragraph._p is title_paragraph._p),
        -1
    )

    insertion_target = None
    for paragraph in paragraphs[title_idx + 1:]:
        insertion_target = paragraph
        break

    if insertion_target is None:
        insertion_target = doc.add_paragraph()

    heading = insertion_target.insert_paragraph_before(TOC_HEADING)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_paragraph_spacing(heading)
    for run in heading.runs:
        set_run_font(run)
        run.font.size = Pt(16)

    toc = insertion_target.insert_paragraph_before()
    add_toc_field(toc)
    apply_paragraph_spacing(toc)

    page_break = insertion_target.insert_paragraph_before()
    page_break.add_run().add_break(WD_BREAK.PAGE)
    apply_paragraph_spacing(page_break)

def enable_field_update_on_open(doc):
    """让 Word 打开文档时自动更新目录、页码等域。"""
    settings = doc.settings.element
    update_fields = settings.find(qn('w:updateFields'))
    if update_fields is None:
        update_fields = OxmlElement('w:updateFields')
        settings.append(update_fields)
    update_fields.set(qn('w:val'), 'true')

def apply_page_numbers(doc):
    """向所有节的页脚插入普通数字页码。"""
    for section in doc.sections:
        clear_header_footer_part(section.footer)
        footer_paragraph = section.footer.paragraphs[0]
        footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        apply_paragraph_spacing(footer_paragraph)
        add_page_field(footer_paragraph)
        set_page_number_start(section, 1)
    enable_field_update_on_open(doc)

def apply_document_layout(doc):
    """
    应用正式文档结构：
    第 1 节为无页眉页脚的标题页；第 2 节从目录开始，页码从 1 开始。
    """
    title_paragraph = find_title_paragraph(doc)
    if title_paragraph is None:
        logger.warning("未找到 Title 样式段落或文档标题，跳过首页分节与目录插入")
    else:
        get_or_add_section_break_after(title_paragraph)
        insert_toc_after_title(doc, title_paragraph)

    configure_toc_styles(doc)

    for section in doc.sections:
        set_medium_margins(section)

    if len(doc.sections) < 2:
        return

    title_section = doc.sections[0]
    body_section = doc.sections[1]

    remove_section_header_footer_refs(title_section._sectPr)
    body_section.header.is_linked_to_previous = False
    body_section.footer.is_linked_to_previous = False
    body_section.first_page_header.is_linked_to_previous = False
    body_section.first_page_footer.is_linked_to_previous = False
    body_section.different_first_page_header_footer = False

    clear_header_footer_part(body_section.header)
    clear_header_footer_part(body_section.footer)

    footer_paragraph = body_section.footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    apply_paragraph_spacing(footer_paragraph)
    add_page_field(footer_paragraph)
    set_page_number_start(body_section, 1)
    enable_field_update_on_open(doc)

def process_document(doc_path, output_path=None, downgrade=False, page_break=False, document_layout=True, strip_heading_num=False, add_page_number=False, simple_layout=False):
    doc_path = Path(doc_path).resolve()
    if not doc_path.exists():
        logger.error(f"文件不存在: {doc_path}")
        return False

    output_path = Path(output_path).resolve() if output_path else doc_path

    logger.info(f"正在处理: {doc_path}")
    doc = Document(str(doc_path))

    # 全局样式字体强制设为仿宋（解决全选时字体框空白/混合字体问题）
    for style in doc.styles:
        if hasattr(style, 'font'):
            style.font.name = '仿宋'
            if hasattr(style.element, 'rPr') and style.element.rPr is not None:
                rFonts = style.element.rPr.get_or_add_rFonts()
                rFonts.set(qn('w:eastAsia'), '仿宋')
                rFonts.set(qn('w:ascii'), '仿宋')
                rFonts.set(qn('w:hAnsi'), '仿宋')
        if getattr(style, 'type', None) == WD_STYLE_TYPE.PARAGRAPH:
            pf = style.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.5

    # 处理所有段落
    para_count = len(doc.paragraphs)
    for idx, paragraph in enumerate(doc.paragraphs, 1):
        process_paragraph(paragraph, strip_heading_num=strip_heading_num, doc=doc)
        style_name = paragraph.style.name if paragraph.style else ''
        # 标题统一降级：Heading 1→2, 2→3, ..., 5→6
        if downgrade:
            m = re.match(r'^Heading (\d)$', style_name)
            if m:
                level = int(m.group(1))
                new_level = min(level + 1, 9)
                try:
                    paragraph.style = doc.styles[f'Heading {new_level}']
                    logger.debug(f"标题降级: Heading {level} -> Heading {new_level}: '{paragraph.text[:30]}...'")
                except KeyError:
                    logger.warning(f"目标样式 Heading {new_level} 不存在，跳过降级")
        # 一级标题前插入物理分页符（段落级，Word 中可直接删除）
        if page_break:
            new_style_name = paragraph.style.name if paragraph.style else ''
            if new_style_name == 'Heading 1':
                # 在该标题前插入一个仅含分页符的独立段落
                p_break = paragraph.insert_paragraph_before()
                run = p_break.add_run()
                run.add_break(WD_BREAK.PAGE)
        if idx % 200 == 0:
            logger.info(f"段落处理进度: {idx}/{para_count}")

    # 处理所有表格
    table_count = len(doc.tables)
    for idx, table in enumerate(doc.tables, 1):
        process_table(table, strip_heading_num=strip_heading_num, doc=doc)
        if idx % 50 == 0:
            logger.info(f"表格处理进度: {idx}/{table_count}")

    # 处理页眉页脚中的段落
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header:
                for paragraph in header.paragraphs:
                    process_paragraph(paragraph, strip_heading_num=strip_heading_num, doc=doc)
                for table in header.tables:
                    process_table(table, strip_heading_num=strip_heading_num, doc=doc)
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer:
                for paragraph in footer.paragraphs:
                    process_paragraph(paragraph, strip_heading_num=strip_heading_num, doc=doc)
                for table in footer.tables:
                    process_table(table, strip_heading_num=strip_heading_num, doc=doc)

    if simple_layout:
        document_layout = False
        add_page_number = True
        for section in doc.sections:
            set_medium_margins(section)

    if document_layout:
        apply_document_layout(doc)
    elif add_page_number:
        apply_page_numbers(doc)

    doc.save(str(output_path))
    logger.info(f"[OK] 已保存: {output_path}")
    return True

def main():
    parser = argparse.ArgumentParser(
        description='DOCX 后处理：统一仿宋字体、表格自适应、首页分节、目录、页码',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  python post_process_docx.py input.docx
  python post_process_docx.py input.docx -o output.docx
  python post_process_docx.py input.docx --downgrade
        '''
    )
    parser.add_argument('input', help='输入的 DOCX 文件路径')
    parser.add_argument('-o', '--output', help='输出的 DOCX 文件路径（可选，默认覆盖原文件）')
    parser.add_argument('-v', '--verbose', action='store_true', help='显示详细日志')
    parser.add_argument('--downgrade', action='store_true', help='启用标题统一降级（默认关闭）')
    parser.add_argument('--page-break', action='store_true', help='在每个一级标题前插入分页符（默认关闭）')
    parser.add_argument('--no-document-layout', action='store_true', help='关闭首页分节、目录、页码和中等页边距处理')
    parser.add_argument('--strip-heading-num', action='store_true', help='解耦多级列表：将标题降级为加粗字号增大的普通段落')
    parser.add_argument('--add-page-number', action='store_true', help='为所有页面独立添加页码（在非 document-layout 模式下使用）')
    parser.add_argument('--simple-layout', action='store_true', help='简易公文模式：无封面、无目录、保留边距与全局页码')
    args = parser.parse_args()

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    success = process_document(
        args.input,
        args.output,
        downgrade=args.downgrade,
        page_break=args.page_break,
        document_layout=not args.no_document_layout,
        strip_heading_num=args.strip_heading_num,
        add_page_number=args.add_page_number,
        simple_layout=args.simple_layout
    )
    sys.exit(0 if success else 1)

if __name__ == '__main__':
    main()
