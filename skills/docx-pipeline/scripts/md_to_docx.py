#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "python-docx",
# ]
# ///
"""
Markdown to DOCX Converter (Powered by Pandoc)
将 Markdown 文件转换为 Word 文档，利用 Pandoc 和指定的 Word 模板(.dotm/.docx)
"""

import argparse
import glob
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

# 动态导入同目录下的后处理模块
try:
    import importlib.util
    _spec = importlib.util.spec_from_file_location(
        'post_process_docx',
        Path(__file__).parent / 'post_process_docx.py'
    )
    _post_mod = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(_post_mod)
    process_document = _post_mod.process_document
    prepare_polished_document = _post_mod.prepare_polished_document
    HAS_POST = True
except Exception:
    HAS_POST = False
    process_document = None
    prepare_polished_document = None

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

POLISHED_PRESET = 'enterprise-polished'


def resolve_pandoc_executable():
    """定位 Pandoc，优先使用 PATH，其次使用常见 Windows 安装路径。"""
    discovered = shutil.which('pandoc')
    if discovered:
        return discovered
    candidates = [
        Path(os.environ.get('LOCALAPPDATA', '')) / 'Pandoc' / 'pandoc.exe',
        Path(os.environ.get('ProgramFiles', r'C:\Program Files')) / 'Pandoc' / 'pandoc.exe',
        Path(os.environ.get('ProgramFiles', r'C:\Program Files')) / 'Quarto' / 'bin' / 'tools' / 'pandoc.exe',
    ]
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    raise FileNotFoundError(
        '未找到 Pandoc。请将 pandoc 加入 PATH，或安装到 LocalAppData\\Pandoc / Program Files\\Pandoc。'
    )


def parse_simple_frontmatter(content):
    """读取美观封面需要的简单 YAML 标量；不解析或改写正文。"""
    metadata = {}
    lines = content.splitlines()
    if not lines or lines[0].strip() != '---':
        return metadata
    for line in lines[1:]:
        if line.strip() == '---':
            break
        match = re.match(r'^([A-Za-z_][A-Za-z0-9_-]*)\s*:\s*(.*?)\s*$', line)
        if not match:
            continue
        key, value = match.groups()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in {'"', "'"}:
            value = value[1:-1]
        metadata[key.lower()] = value
    return metadata


def resolve_word_standardizer(script_override=None):
    """定位同目录或相邻目录的 word_standardizer.py，不复制其版式实现。"""
    if script_override:
        candidate = Path(script_override).expanduser().resolve()
        if candidate.is_file():
            return candidate
        raise FileNotFoundError(f'未找到 word-standardizer 脚本: {candidate}')

    candidates = [
        Path(__file__).resolve().with_name('word_standardizer.py'),
        (
            Path(__file__).resolve().parents[2]
            / 'word-standardizer'
            / 'scripts'
            / 'word_standardizer.py'
        ),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(f'未找到 word-standardizer 脚本: {candidates[0]}')


def run_word_standardizer(
    docx_path,
    preset=POLISHED_PRESET,
    heading_levels=6,
    toc_levels=3,
    report_path=None,
    report_md_path=None,
    script_override=None,
):
    """对 Pandoc 输出应用统一的 Word 美观预设并完成内置验收。"""
    script = resolve_word_standardizer(script_override)
    command = [
        sys.executable,
        '-X',
        'utf8',
        str(script),
        'apply',
        str(Path(docx_path).resolve()),
        '--in-place',
        '--preset',
        preset,
        '--cover-layout',
        '--heading-levels',
        str(heading_levels),
        '--toc-levels',
        str(toc_levels),
        '--page-number',
        'keep',
    ]
    if report_path:
        command.extend(['--report', str(Path(report_path).resolve())])
    if report_md_path:
        command.extend(['--report-md', str(Path(report_md_path).resolve())])

    logger.debug('执行美观标准化: %s', subprocess.list2cmdline(command))
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding='utf-8',
        errors='replace',
        timeout=180,
        check=False,
    )
    if completed.stdout.strip():
        logger.info('%s', completed.stdout.strip())
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise RuntimeError(f'word-standardizer 美观处理失败（退出码 {completed.returncode}）: {detail}')
    return completed.stdout.strip()


def validate_polished_output(
    docx_path,
    preset=POLISHED_PRESET,
    heading_levels=6,
    toc_levels=3,
    report_path=None,
    report_md_path=None,
    script_override=None,
):
    """对最终路径执行验收，使报告引用实际交付文件。"""
    script = resolve_word_standardizer(script_override)
    command = [
        sys.executable, '-X', 'utf8', str(script), 'validate',
        str(Path(docx_path).resolve()), '--preset', preset,
        '--require-cover-layout',
        '--require-heading-levels', str(heading_levels),
        '--require-toc-levels', str(toc_levels),
    ]
    if report_path:
        command.extend(['--report', str(Path(report_path).resolve())])
    if report_md_path:
        command.extend(['--report-md', str(Path(report_md_path).resolve())])
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding='utf-8',
        errors='replace',
        timeout=120,
        check=False,
    )
    if completed.stdout.strip():
        logger.info('%s', completed.stdout.strip())
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise RuntimeError(f'最终 DOCX 格式验收失败（退出码 {completed.returncode}）: {detail}')
    return completed.stdout.strip()

def convert_template_to_docx(template_path, output_path=None):
    """
    将 .dotm 或 .dotx 模板转换为 .docx 格式
    因为 pandoc 的 --reference-doc 更期望标准的 .docx 文件。
    
    Args:
        template_path: 模板文件路径
        output_path: 输出路径，默认为临时文件
        
    Returns:
        str: 转换后的 .docx 文件路径
    """
    if not output_path:
        output_path = tempfile.NamedTemporaryFile(suffix='.docx', delete=False).name
    
    # .dotm 和 .dotx 都是 ZIP 格式，与 .docx 结构类似
    # 只需更改内容类型声明即可
    with tempfile.TemporaryDirectory() as tmpdir:
        # 解压模板
        with ZipFile(template_path, 'r') as zip_ref:
            zip_ref.extractall(tmpdir)
        
        # 修改 [Content_Types].xml 中的内容类型
        content_types_path = os.path.join(tmpdir, '[Content_Types].xml')
        if os.path.exists(content_types_path):
            with open(content_types_path, 'r', encoding='utf-8') as f:
                content = f.read()
            
            # 将模板内容类型替换为文档内容类型
            content = content.replace(
                'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
            )
            content = content.replace(
                'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
            )
            
            with open(content_types_path, 'w', encoding='utf-8') as f:
                f.write(content)
        
        # 重新打包为 .docx
        with ZipFile(output_path, 'w') as zipf:
            for root, dirs, files in os.walk(tmpdir):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, tmpdir)
                    zipf.write(file_path, arcname)
    
    return output_path

def strip_heading_numbers(content):
    """
    剥离 Markdown 标题中手写的编号前缀，避免与 Word 模板自动编号重复。
    """
    lines = content.split('\n')
    processed = []
    for line in lines:
        m = re.match(r'^(#{1,6})\s+(.+)$', line)
        if m:
            hashes = m.group(1)
            title = m.group(2)
            title = re.sub(r'^\d+(?:\.\d+)*[\.、．]?\s*', '', title)
            title = re.sub(r'^第[一二三四五六七八九十百]+章\s*', '', title)
            title = re.sub(r'^[一二三四五六七八九十百]+[、．.]\s*', '', title)
            title = re.sub(r'^（[一二三四五六七八九十]+）\s*', '', title)
            title = re.sub(r'^场景[一二三四五六七八九十\d]+[：:]\s*', '', title)
            processed.append(f'{hashes} {title}')
        else:
            processed.append(line)
    return '\n'.join(processed)


def normalize_figure_blocks(content):
    """
    智能归一化 Markdown 中的图片、图题与说明块：
    当连续书写 ![...](...)、**图...**、*注：...* 时，自动在它们之间及前后插入空行，
    防止 Pandoc 将图片与图题说明连缀合并为同一个段落。
    """
    lines = content.split('\n')
    result = []

    has_frontmatter = content.startswith('---')
    in_frontmatter = False
    fm_end = 0
    if has_frontmatter:
        in_frontmatter = True
        for i, line in enumerate(lines):
            if i > 0 and line.strip() == '---':
                fm_end = i
                in_frontmatter = False
                break

    for i, line in enumerate(lines):
        if has_frontmatter and i <= fm_end:
            result.append(line)
            continue

        stripped = line.strip()
        is_image = stripped.startswith('![') and '](' in stripped
        is_caption = (stripped.startswith('**图') or stripped.startswith('图')) and any(ch in stripped[:6] for ch in '0123456789')
        is_note = stripped.startswith('*注：') or stripped.startswith('注：') or stripped.startswith('*说明：') or stripped.startswith('说明：')

        if is_image or is_caption or is_note:
            if result and result[-1].strip():
                result.append('')
            result.append(line)
            result.append('')
        else:
            result.append(line)

    collapsed = []
    prev_blank = False
    for line in result:
        is_blank = not line.strip()
        if is_blank:
            if not prev_blank:
                collapsed.append('')
            prev_blank = True
        else:
            collapsed.append(line)
            prev_blank = False

    return '\n'.join(collapsed)


def preprocess_ai_markdown(content):
    """
    针对 AI 生成的 Markdown 进行预处理：
    - # 标题（文档标题）：提取为 YAML front matter title，从正文移除
    - ## 及以下：整体上移一级（## → #，### → ## ...）
    适用于 AI 输出惯例：# 是封面标题，## 是一级章节标题。
    """
    lines = content.split('\n')
    title = None
    result = []
    title_consumed = False

    # 跳过已有的 YAML front matter
    has_frontmatter = content.startswith('---')
    in_frontmatter = False
    fm_end = 0
    if has_frontmatter:
        in_frontmatter = True
        for i, line in enumerate(lines):
            if i > 0 and line.strip() == '---':
                fm_end = i
                in_frontmatter = False
                break

    for i, line in enumerate(lines):
        # 保留 front matter 原样
        if has_frontmatter and i <= fm_end:
            result.append(line)
            continue
        m = re.match(r'^(#{1,6})\s+(.+)$', line)
        if m:
            level = len(m.group(1))
            text = m.group(2)
            if level == 1 and not title_consumed:
                # 第一个 # 标题作为文档标题，移除出正文
                title = text
                title_consumed = True
                # 插入一个空行占位，避免后续段落合并
                result.append('')
            else:
                # 其余标题整体上移一级
                new_level = max(1, level - 1)
                result.append('#' * new_level + ' ' + text)
        else:
            result.append(line)

    # 若提取到标题且无 front matter，在头部注入 YAML
    if title and not has_frontmatter:
        yaml_header = f'---\ntitle: "{title}"\n---\n'
        return yaml_header + '\n'.join(result)
    elif title and has_frontmatter:
        # 已有 front matter：在 --- 结束行前插入 title 字段
        # （简单处理：直接拼接到 front matter 尾部）
        result_str = '\n'.join(result)
        result_str = result_str.replace('\n---\n', f'\ntitle: "{title}"\n---\n', 1)
        return result_str
    else:
        return '\n'.join(result)




def convert_single_file(
    input_path,
    output_path=None,
    template_path=None,
    cn_std=False,
    shift_heading=0,
    ai_md=False,
    document_layout=True,
    strip_heading_num=False,
    add_page_number=False,
    simple_layout=False,
    polished=False,
    organization=None,
    cover_author=None,
    cover_date=None,
    heading_levels=6,
    toc_levels=3,
    format_report=None,
    format_report_md=None,
    word_standardizer_script=None,
):
    """
    转换单个 Markdown 文件，调用 Pandoc 引擎
    
    Args:
        input_path: 输入 Markdown 文件路径
        output_path: 输出 DOCX 文件路径（可选）
        template_path: 模板文件路径（可选）
        cn_std: 开启中文标准后处理
        shift_heading: 标题层级平移量
        ai_md: AI 生成模式，自动将 # 作为文档标题，## 映射为 Heading 1
        document_layout: 生成首页分节、目录、页码和中等页边距
        strip_heading_num: 剥离多级列表绑定
        add_page_number: 独立添加页码
        simple_layout: 简易布局模式
        polished: 使用 word-standardizer 的 enterprise-polished 美观预设
        organization/cover_author/cover_date: 封面单位、编写人和日期
        heading_levels/toc_levels: 美观模式的标题与目录深度
    """
    input_path = os.path.abspath(input_path)
    
    if not os.path.exists(input_path):
        logger.error(f"输入文件不存在: {input_path}")
        return False

    if polished:
        if simple_layout or strip_heading_num or not document_layout:
            logger.error('--polished 不能与 --simple-layout、--strip-heading-num 或 --no-document-layout 同时使用')
            return False
        if not 1 <= int(heading_levels) <= 8:
            logger.error('--heading-levels 必须在 1 到 8 之间')
            return False
        if not 0 <= int(toc_levels) <= int(heading_levels):
            logger.error('--toc-levels 必须在 0 到 heading-levels 之间')
            return False

    # 确定输出路径（默认与输入文件同目录）
    if not output_path:
        input_path_obj = Path(input_path)
        output_path = str(input_path_obj.parent / (input_path_obj.stem + '.docx'))
    else:
        output_path = os.path.abspath(output_path)
        # 如果输出是目录，使用同名文件
        if os.path.isdir(output_path):
            filename = Path(input_path).stem + '.docx'
            output_path = os.path.join(output_path, filename)

    if polished:
        output_object = Path(output_path)
        format_report = format_report or str(output_object.with_suffix('.format.json'))
        format_report_md = format_report_md or str(output_object.with_suffix('.format.md'))

    # 在模板转换和 Pandoc 启动前完成输入与联动依赖预检，避免只暴露第一个后置错误。
    with open(input_path, 'r', encoding='utf-8') as f:
        raw_content = f.read()

    processed_content = raw_content
    if ai_md:
        processed_content = preprocess_ai_markdown(processed_content)
        logger.info("[ai-md] 已提取文档标题并将标题层级整体上移一级")
        shift_heading = 0  # ai_md 模式下不额外平移

    metadata = parse_simple_frontmatter(processed_content)
    organization = organization or metadata.get('organization') or metadata.get('unit')
    cover_author = cover_author or metadata.get('compiler') or metadata.get('author')
    cover_date = cover_date or metadata.get('date')

    if polished:
        missing = []
        if not metadata.get('title'):
            missing.append('title（frontmatter，或使用 --ai-md 提取首个 # 标题）')
        if not organization:
            missing.append('organization/unit（或 --organization）')
        if not cover_author:
            missing.append('compiler/author（或 --cover-author）')
        if not cover_date:
            missing.append('date（或 --cover-date）')
        if missing:
            logger.error('--polished 缺少封面字段: %s', '、'.join(missing))
            return False
        if not HAS_POST or prepare_polished_document is None:
            logger.error('post_process_docx 模块加载失败，无法准备美观封面')
            return False
        try:
            word_standardizer_script = resolve_word_standardizer(word_standardizer_script)
        except FileNotFoundError as exc:
            logger.error('%s', exc)
            return False

    # 确定模板路径
    if not template_path:
        script_dir = Path(__file__).parent.parent
        default_template = script_dir / 'assets' / 'template.dotm'
        if default_template.exists():
            template_path = str(default_template)

    # 如果有模板，检查是否为 dotm/dotx 格式，必要时转换为 docx 作为 reference-doc
    temp_files = []
    reference_opt = []
    if template_path and os.path.exists(template_path):
        if template_path.endswith('.dotm') or template_path.endswith('.dotx'):
            logger.debug(f"正在将模板 {template_path} 转制为 .docx...")
            try:
                temp_docx = convert_template_to_docx(template_path)
                temp_files.append(temp_docx)
                reference_doc = temp_docx
            except Exception as e:
                logger.warning(f"模板转换失败: {e}，将不使用参考模板")
                reference_doc = None
        else:
            reference_doc = template_path
            
        if reference_doc:
            reference_opt = ["--reference-doc=" + reference_doc]

    # 预处理：图表与图题说明独立分段归一化（防止 Pandoc 将连续图题合并为单个段落）
    normalized_content = normalize_figure_blocks(processed_content)
    if normalized_content != processed_content:
        processed_content = normalized_content
        logger.info("已完成图表与图题说明独立分段归一化")

    # 预处理：剥离标题中的手写编号前缀，避免与 Word 模板自动编号重复
    # 如果启用 ai_md 模式，则先执行 AI 预处理（提取文档标题 + 标题上移）
    has_template = bool(reference_opt)
    pandoc_input = input_path
    
    if has_template:
        stripped_content = strip_heading_numbers(processed_content)
        if stripped_content != processed_content:
            processed_content = stripped_content
            logger.info("已剥离标题手写编号前缀（由模板自动编号接管）")
    
    if processed_content != raw_content:
        preprocessed = tempfile.NamedTemporaryFile(
            suffix='.md', mode='w', encoding='utf-8', delete=False
        )
        preprocessed.write(processed_content)
        preprocessed.close()
        temp_files.append(preprocessed.name)
        pandoc_input = preprocessed.name
            
    # 组合 Pandoc 命令
    try:
        pandoc_executable = resolve_pandoc_executable()
    except FileNotFoundError as exc:
        logger.error('%s', exc)
        for tmp in temp_files:
            try:
                os.remove(tmp)
            except OSError:
                pass
        return False

    cmd = [
        pandoc_executable,
        pandoc_input,
        "-o", output_path,
        "-f", "markdown+gfm_auto_identifiers+pipe_tables",
        "--wrap=none" # 防止错误截断
    ] + reference_opt
    
    if shift_heading != 0:
        cmd.append(f"--shift-heading-level-by={shift_heading}")
    
    logger.debug(f"执行命令: {' '.join(cmd)}")
    
    try:
        # 执行 Pandoc，使用 utf-8 编码避免 Windows GBK 解码错误
        result = subprocess.run(cmd, capture_output=True, encoding='utf-8', errors='replace', check=True)
        logger.info(f"[OK] 文档已保存: {output_path}")
        
        # 美观模式：在临时副本中完成封面与标准化，成功后再替换 Pandoc 输出。
        if polished:
            working = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
            working.close()
            temp_files.append(working.name)
            prepare_polished_document(
                output_path,
                output_path=working.name,
                organization=organization,
                author=cover_author,
                document_date=cover_date,
                toc_levels=toc_levels,
            )
            run_word_standardizer(
                working.name,
                preset=POLISHED_PRESET,
                heading_levels=heading_levels,
                toc_levels=toc_levels,
                script_override=word_standardizer_script,
            )
            os.replace(working.name, output_path)
            temp_files.remove(working.name)
            validate_polished_output(
                output_path,
                preset=POLISHED_PRESET,
                heading_levels=heading_levels,
                toc_levels=toc_levels,
                report_path=format_report,
                report_md_path=format_report_md,
                script_override=word_standardizer_script,
            )

        # 旧版后处理路径保持兼容；美观模式不重复调用。
        elif cn_std or strip_heading_num or add_page_number or simple_layout:
            if HAS_POST:
                logger.info("正在执行后处理排版...")
                process_document(
                    output_path, 
                    page_break=False, 
                    document_layout=document_layout,
                    strip_heading_num=strip_heading_num,
                    add_page_number=add_page_number,
                    simple_layout=simple_layout
                )
            else:
                logger.warning("[WARN] post_process_docx 模块加载失败，跳过中文标准后处理")
            
    except subprocess.CalledProcessError as e:
        logger.error(f"Pandoc 转换失败: {e}\n{e.stderr}")
        return False
    except (OSError, ValueError, RuntimeError, json.JSONDecodeError) as e:
        logger.error('转换或美观处理失败: %s', e)
        return False
    finally:
        for tmp in temp_files:
            try:
                os.remove(tmp)
            except Exception as e:
                logger.debug(f"清理临时文件失败: {tmp}, {e}")
                
    return True

def main():
    parser = argparse.ArgumentParser(
        description='将 Markdown 文件转换为 Word 文档 (基于 Pandoc)',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  python md_to_docx.py input.md
  python md_to_docx.py input.md -o output.docx
  python md_to_docx.py input.md -o output.docx --polished
  python md_to_docx.py input.md -o output.docx --polished --ai-md --organization "单位" --cover-author "编写人" --cover-date "2026年8月12日"
  python md_to_docx.py "docs/*.md" -o output/
  python md_to_docx.py input.md -t template.dotm -v
        '''
    )
    parser.add_argument('input', nargs='+', help='输入的 Markdown 文件路径（支持多个文件或通配符）')
    parser.add_argument('-o', '--output', help='输出的 Word 文档路径或目录')
    parser.add_argument('-t', '--template', help='Word 模板文件路径(.dotm 或 .docx)')
    parser.add_argument('--cn-std', action='store_true', help='应用中文标准排版优化（仿宋、小四、表格、首页分节、目录、页码）')
    parser.add_argument('--ai-md', action='store_true', help='AI 生成模式：将 # 作为文档标题移出正文，## 映射为 Heading 1')
    parser.add_argument('--no-document-layout', action='store_true', help='关闭首页分节、目录、页码和中等页边距处理')
    parser.add_argument('--strip-heading-num', action='store_true', help='解耦多级列表：将标题降级为加粗字号增大的普通段落')
    parser.add_argument('--add-page-number', action='store_true', help='为所有页面独立添加页码（在非 document-layout 模式下使用）')
    parser.add_argument('--simple-layout', action='store_true', help='简易公文模式：无封面、无目录、保留边距与全局页码')
    parser.add_argument('--polished', action='store_true', help='应用 enterprise-polished：美观封面、正文层次、表格跨页与格式验收')
    parser.add_argument('--organization', help='封面编制单位；优先于 frontmatter 的 organization/unit')
    parser.add_argument('--cover-author', help='封面编写人；优先于 frontmatter 的 compiler/author')
    parser.add_argument('--cover-date', help='封面日期；优先于 frontmatter 的 date')
    parser.add_argument('--heading-levels', type=int, choices=range(1, 9), default=6, metavar='1-8', help='美观模式创建的 H1-HN 层级（默认 6）')
    parser.add_argument('--toc-levels', type=int, choices=range(0, 9), default=3, metavar='0-8', help='美观模式自动目录深度；0 表示不插入（默认 3）')
    parser.add_argument('--format-report', help='美观模式 JSON 格式验收报告路径；仅单文件输出时使用')
    parser.add_argument('--format-report-md', help='美观模式 Markdown 格式验收报告路径；仅单文件输出时使用')
    parser.add_argument('--word-standardizer-script', help=argparse.SUPPRESS)
    parser.add_argument('-v', '--verbose', action='store_true', help='显示详细日志')
    parser.add_argument('--shift-heading', type=int, default=0, help='平移标题层级 (例如 -1 表示将 ## 变为一级标题)')

    args = parser.parse_args()

    if len(args.input) > 1 and (args.format_report or args.format_report_md):
        parser.error('--format-report/--format-report-md 仅支持单个输入文件；批量模式使用自动同名报告')

    # 设置日志级别
    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)
        
    # 处理输入文件（支持通配符）
    input_files = []
    for pattern in args.input:
        if '*' in pattern or '?' in pattern:
            matched = glob.glob(pattern)
            input_files.extend(matched)
        else:
            input_files.append(pattern)
            
    if not input_files:
        logger.error("未找到匹配的文件")
        sys.exit(1)
    if len(input_files) > 1 and (args.format_report or args.format_report_md):
        parser.error('--format-report/--format-report-md 仅支持单个实际输入文件')
        
    logger.info(f"找到 {len(input_files)} 个文件待转换")
    
    success_count = 0
    for input_file in input_files:
        logger.info(f"正在转换: {input_file}")
        if convert_single_file(
            input_file,
            args.output,
            args.template,
            args.cn_std,
            args.shift_heading,
            args.ai_md,
            document_layout=not args.no_document_layout,
            strip_heading_num=args.strip_heading_num,
            add_page_number=args.add_page_number,
            simple_layout=args.simple_layout,
            polished=args.polished,
            organization=args.organization,
            cover_author=args.cover_author,
            cover_date=args.cover_date,
            heading_levels=args.heading_levels,
            toc_levels=args.toc_levels,
            format_report=args.format_report,
            format_report_md=args.format_report_md,
            word_standardizer_script=args.word_standardizer_script,
        ):
            success_count += 1

    logger.info(f"全部转换完成: {success_count}/{len(input_files)} 个文件成功")

    if success_count < len(input_files):
        sys.exit(1)

if __name__ == '__main__':
    main()
