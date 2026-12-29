#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Read-only Markdown checks; business feasibility remains a human review."""

from pathlib import Path
from decimal import Decimal, InvalidOperation
from urllib.parse import unquote, urlparse
import argparse
import json
import re
import sys


MODULE_LABELS = ('建设内容', '功能设计与实现', '应用场景与建设价值')
ALLOWED_CONFIG = {
    'forbidden_terms', 'forbidden_section_refs', 'required_modules',
    'no_mermaid', 'require_budget', 'expected_budget_min', 'expected_budget_max',
    'budget_min_header', 'budget_max_header', 'budget_total_label',
    'module_labels', 'expected_budget_total', 'budget_amount_header',
}


def plain(value):
    return re.sub(r'[*`]', '', value).strip()


def visible_lines(text):
    """Mask frontmatter and fenced code, preserving source line positions."""
    result = []
    frontmatter = text.startswith('---\n')
    fence = None
    for i, line in enumerate(text.splitlines()):
        if frontmatter:
            result.append('')
            if i > 0 and line.strip() == '---':
                frontmatter = False
            continue
        marker = re.match(r'^\s*(`{3,}|~{3,})(.*)$', line)
        if fence:
            result.append('')
            if marker and marker[1][0] == fence[0] and len(marker[1]) >= len(fence) and not marker[2].strip():
                fence = None
            continue
        if marker:
            fence = marker[1]
            result.append('')
        else:
            result.append(line)
    return result


def headings(lines):
    result = []
    for i, line in enumerate(lines):
        match = re.match(r'^(#{1,6})\s+(.+?)(?:\s+#+)?$', line)
        if match:
            result.append((i + 1, len(match[1]), match[2]))
    return result


def module_sections(lines, labels=MODULE_LABELS):
    result = []
    titles = headings(lines)
    for i, (number, _, title) in enumerate(titles):
        end = titles[i + 1][0] - 1 if i + 1 < len(titles) else len(lines)
        body = '\n'.join(lines[number:end])
        counts = {label: body.count('**' + label + '**') for label in labels}
        if any(counts.values()):
            result.append((number, title, counts))
    return result


def cells(line):
    content = line.strip()
    if content.startswith('|'):
        content = content[1:]
    if content.endswith('|'):
        content = content[:-1]
    return [cell.replace(r'\|', '|').strip() for cell in re.split(r'(?<!\\)\|', content)]


def tables(lines):
    result = []
    i = 0
    while i < len(lines):
        if not lines[i].lstrip().startswith('|'):
            i += 1
            continue
        start = i
        rows = []
        while i < len(lines) and lines[i].lstrip().startswith('|'):
            rows.append(cells(lines[i]))
            i += 1
        result.append((start + 1, rows))
    return result


def image_targets(text):
    result = []
    for match in re.finditer(r'!\[[^\]]*\]\((?:<([^>]+)>|([^\s)]+))(?:\s+["\'][^\n]*?["\'])?\)', text):
        result.append((text.count('\n', 0, match.start()) + 1, match[1] or match[2]))
    for match in re.finditer(r'!\[\[([^\]|]+)(?:\|[^\]]+)?\]\]', text):
        result.append((text.count('\n', 0, match.start()) + 1, match[1]))
    return result


def decimal_value(value):
    cleaned = plain(value).replace(',', '').replace('，', '').replace(' ', '')
    if not re.fullmatch(r'-?\d+(?:\.\d+)?', cleaned):
        raise InvalidOperation
    return Decimal(cleaned)


def budget_candidates(parsed_tables, config):
    minimum = config.get('budget_min_header', '规划下限（万元）')
    maximum = config.get('budget_max_header', '规划上限（万元）')
    amount = config.get('budget_amount_header', '预算金额（万元）')
    single = 'expected_budget_total' in config or 'budget_amount_header' in config
    interval = any(key in config for key in ('expected_budget_min', 'expected_budget_max', 'budget_min_header', 'budget_max_header'))
    result = []
    for line, rows in parsed_tables:
        header = [plain(v) for v in rows[0]]
        if not single and minimum in header and maximum in header:
            result.append((line, rows, 'interval', minimum, maximum))
        elif not interval and amount in header:
            result.append((line, rows, 'single', amount, amount))
    return result


def validate_config(config):
    if not isinstance(config, dict):
        raise ValueError('检查配置必须为JSON对象')
    unknown = set(config) - ALLOWED_CONFIG
    if unknown:
        raise ValueError('未知配置键：' + ', '.join(sorted(unknown)))
    for key in ('forbidden_terms', 'forbidden_section_refs', 'required_modules', 'module_labels'):
        if key in config and (not isinstance(config[key], list) or not all(isinstance(v, str) and v for v in config[key])):
            raise ValueError(key + ' 必须为非空字符串组成的数组')
    if 'module_labels' in config and (len(config['module_labels']) != 3 or len(set(config['module_labels'])) != 3):
        raise ValueError('module_labels 必须包含三个不同标签')
    for key in ('no_mermaid', 'require_budget'):
        if key in config and not isinstance(config[key], bool):
            raise ValueError(key + ' 必须为布尔值')
    for key in ('expected_budget_min', 'expected_budget_max', 'expected_budget_total'):
        if key in config and (isinstance(config[key], bool) or not isinstance(config[key], (str, int, float))):
            raise ValueError(key + ' 必须为数字')
        if key in config:
            try:
                decimal_value(str(config[key]))
            except InvalidOperation as exc:
                raise ValueError(key + ' 不是可计算的数字') from exc
    for key in ('budget_min_header', 'budget_max_header', 'budget_total_label', 'budget_amount_header'):
        if key in config and (not isinstance(config[key], str) or not config[key]):
            raise ValueError(key + ' 必须为非空字符串')
    single = 'expected_budget_total' in config or 'budget_amount_header' in config
    interval = any(key in config for key in ('expected_budget_min', 'expected_budget_max', 'budget_min_header', 'budget_max_header'))
    if single and interval:
        raise ValueError('单值与区间预算配置不能同时启用，请明确校核对象')


def analyze(document, config, baseline=None):
    validate_config(config)
    findings = []

    def add(level, code, message, line=None):
        findings.append({'level': level, 'code': code, 'line': line, 'message': message})

    raw = document.read_bytes()
    if raw.startswith(b'\xef\xbb\xbf'):
        add('ERROR', 'bom', '文件包含UTF-8 BOM')
    text = raw.decode('utf-8-sig')
    front = re.match(r'^---\r?\n(.*?)\r?\n---(?:\r?\n|$)', text, re.S)
    if not front:
        add('ERROR', 'frontmatter', '缺少可识别的Frontmatter')
    else:
        for key in ('title', 'tags', 'status', 'created', 'updated'):
            if not re.search(r'^' + key + r':\s*\S', front[1], re.M):
                add('ERROR', 'metadata', '缺少基础属性：' + key)
    lines = visible_lines(text.replace('\r\n', '\n'))
    body = '\n'.join(lines)
    titles = headings(lines)
    title_names = {plain(title) for _, _, title in titles}
    for line, _, title in titles:
        if re.match(r'^(?:\d+(?:\.\d+)*[.、)）]?\s+|[一二三四五六七八九十]+[、.]|工作包\s*\d+[:：])', title):
            add('ERROR', 'heading_number', '标题含手写序号：' + title, line)
    for name in config.get('required_modules', []):
        if name not in title_names:
            add('ERROR', 'missing_module', '缺少要求保留的模块：' + name)
    labels = config.get('module_labels', MODULE_LABELS)
    modules = module_sections(lines, labels)
    for line, title, counts in modules:
        if any(count != 1 for count in counts.values()):
            add('ERROR', 'module_parts', '模块三部分不完整或重复：' + title + ' ' + str(counts), line)
    for term in config.get('forbidden_terms', []):
        if term in text:
            add('ERROR', 'forbidden_term', '出现当前稿件禁用词：' + term)
    # Exclude link destinations and URLs, but keep visible prose and link labels.
    prose = re.sub(r'\]\([^)]*\)', ']', body)
    prose = re.sub(r'https?://\S+', '', prose)
    for ref in config.get('forbidden_section_refs', []):
        if re.search(r'(?<![\dA-Za-z_.])' + re.escape(ref) + r'(?:\.\d+)*(?![\d.])', prose):
            add('ERROR', 'section_reference', '正文或表格仍引用指定章节编号：' + ref)
    if config.get('no_mermaid') and re.search(r'^\s*(?:`{3,}|~{3,})mermaid\b', text, re.M | re.I):
        add('ERROR', 'mermaid', '当前任务禁止Mermaid')
    parsed_tables = tables(lines)
    for line, rows in parsed_tables:
        if len(rows) < 2 or not all(re.fullmatch(r':?-{3,}:?', v) for v in rows[1]):
            add('ERROR', 'table_separator', '表格缺少有效分隔行', line)
        if len({len(row) for row in rows}) > 1:
            add('ERROR', 'table_columns', '表格各行列数不同', line)
    images = image_targets(body)
    for line, target in images:
        if re.match(r'^(?:https?://|data:)', target, re.I):
            add('WARN', 'remote_image', '远程或内嵌图片未检查可达性及视觉：' + target[:100], line)
            continue
        decoded = unquote(target.split('#')[0])
        if decoded.startswith('file://'):
            decoded = unquote(urlparse(decoded).path).lstrip('/')
        path = Path(decoded)
        if not path.is_absolute():
            path = document.parent / path
        if not path.is_file():
            add('ERROR', 'missing_image', '图片文件不存在：' + target, line)
    for match in re.finditer(r'\[\[#([^\]|]+)(?:\|[^\]]*)?\]\]', body):
        if match[1] not in title_names:
            add('ERROR', 'heading_reference', '内部标题引用无法定位：' + match[1])
    slugs = set()
    occurrences = {}
    for _, _, title in titles:
        slug = re.sub(r'[^\w -]', '', plain(title).lower()).replace(' ', '-')
        count = occurrences.get(slug, 0)
        occurrences[slug] = count + 1
        slugs.add(slug + ('-' + str(count) if count else ''))
    for match in re.finditer(r'(?<!!)\[[^\]]+\]\(#([^\s)]+)\)', body):
        if unquote(match[1]).lower() not in slugs:
            add('ERROR', 'heading_reference', 'Markdown标题锚点无法定位：' + match[1])
    numbered = any(re.match(r'^(?:工作包\s*)?\d+(?:\.\d+)*[:：.、\s]', title) for _, _, title in titles)
    matches = [i + 1 for i, line in enumerate(lines) if '同编号说明' in line]
    if matches and not numbered:
        add('WARN', 'numbered_reference', f'共{len(matches)}处“同编号说明”，标题无对应编号，建议按同名工作包引用', matches[0])
    total_label = config.get('budget_total_label', '合计')
    budgets = budget_candidates(parsed_tables, config)
    budget_result = None
    budget_errors_start = len(findings)
    budget_status = '已复算'
    budget_line = None
    if not budgets:
        budget_status = '未执行'
        if config.get('require_budget') or any(key in config for key in ('expected_budget_min', 'expected_budget_max', 'expected_budget_total')):
            budget_status = '无法核验'
            add('ERROR', 'missing_budget', '未找到配置指定的预算金额表')
        else:
            add('INFO', 'budget_skipped', '无可识别预算金额表，金额校核未执行')
    elif len(budgets) > 1:
        budget_status = '无法核验'
        add('ERROR', 'ambiguous_budget', '存在多张匹配预算表，请用不同列名或配置明确对象')
    else:
        line, rows, mode, min_header, max_header = budgets[0]
        budget_line = line
        header = [plain(v) for v in rows[0]]
        low_i, high_i = header.index(min_header), header.index(max_header)
        sums = [Decimal(0), Decimal(0)]
        totals = []
        items = 0
        for offset, row in enumerate(rows[2:], 2):
            if len(row) != len(header):
                add('ERROR', 'budget_columns', '分项列数与预算表头不一致', line + offset)
                continue
            try:
                low, high = decimal_value(row[low_i]), decimal_value(row[high_i])
            except InvalidOperation:
                add('ERROR', 'budget_number', '预算金额不是可计算的数值', line + offset)
                continue
            if low < 0 or high < low:
                add('ERROR', 'budget_range', '预算存在负值或下限大于上限', line + offset)
            if total_label in [plain(v) for v in row]:
                totals.append((low, high))
                total_line = line + offset
            else:
                sums[0] += low
                sums[1] += high
                items += 1
        complete_rows = not any(f['code'] in {'budget_number', 'budget_columns'} for f in findings[budget_errors_start:])
        if items == 0 or len(totals) != 1:
            add('ERROR', 'budget_total_row', '预算须包含分项及唯一合计行', line)
        elif complete_rows and tuple(sums) != totals[0]:
            fields = [(min_header, sums[0], totals[0][0])]
            if mode == 'interval':
                fields.append((max_header, sums[1], totals[0][1]))
            for label, calculated, stated in fields:
                if calculated != stated:
                    add('ERROR', 'budget_sum', f'{label}：稿内 {stated}，复算 {calculated}，差额（复算减稿内）{calculated - stated}', total_line)
        expected = (('expected_budget_total', sums[0]),) if mode == 'single' else (('expected_budget_min', sums[0]), ('expected_budget_max', sums[1]))
        for key, value in expected:
            if complete_rows and key in config and value != decimal_value(str(config[key])):
                add('ERROR', 'budget_expected', key + ' 与分项合计不一致', line)
        if mode == 'single':
            budget_result = {'items': items, 'total': str(sums[0]), 'headers': [min_header]}
        else:
            budget_result = {'items': items, 'min': str(sums[0]), 'max': str(sums[1]), 'headers': [min_header, max_header]}
    budget_errors = {f['code'] for f in findings[budget_errors_start:] if f['level'] == 'ERROR'}
    if budget_errors & {'budget_columns', 'budget_number', 'budget_total_row'}:
        budget_status = '无法核验'
    elif budget_errors and budget_result is not None:
        budget_status = '发现差异'
    if baseline:
        previous = baseline.read_text(encoding='utf-8-sig')
        previous_lines = visible_lines(previous.replace('\r\n', '\n'))
        old_modules = {re.sub(r'^\d+(?:\.\d+)*\s+', '', title) for _, title, _ in module_sections(previous_lines, labels)}
        new_modules = {title for _, title, _ in modules}
        if old_modules - new_modules:
            add('WARN', 'baseline_modules', '修改前模块未找到同名标题：' + '、'.join(sorted(old_modules - new_modules)))
        if [v for _, v in image_targets('\n'.join(previous_lines))] != [v for _, v in images]:
            add('WARN', 'baseline_images', '图片引用较基线发生变化，需核对授权范围')
        old_budget = [rows for _, rows, _, _, _ in budget_candidates(tables(previous_lines), config)]
        if old_budget != [rows for _, rows, _, _, _ in budgets]:
            add('WARN', 'baseline_budget', '可识别预算表较基线发生变化，需复核')
    add('INFO', 'summary', f'{len(titles)}个标题，{len(modules)}个三部分模块，{len(parsed_tables)}张表，{len(images)}个图片引用；标准状态、造价合理性与视觉需另行审核')
    return {'document': str(document), 'budget': budget_result, 'budget_check': {'status': budget_status, 'table_line': budget_line}, 'findings': findings}


def main():
    parser = argparse.ArgumentParser(description='只读检查政企建设方案Markdown结构与数值一致性')
    parser.add_argument('document', type=Path)
    parser.add_argument('--config', type=Path)
    parser.add_argument('--require-budget', action='store_true', help='本次必须识别并复算 Markdown 预算表')
    parser.add_argument('--baseline', type=Path)
    parser.add_argument('--json-output', type=Path)
    parser.add_argument('--strict-warnings', action='store_true')
    args = parser.parse_args()
    try:
        config = json.loads(args.config.read_text(encoding='utf-8')) if args.config else {}
        if args.require_budget:
            validate_config(config)
            config['require_budget'] = True
        report = analyze(args.document.resolve(), config, args.baseline.resolve() if args.baseline else None)
        if args.json_output:
            destination = args.json_output.resolve()
            protected = {args.document.resolve()}
            protected.update(p.resolve() for p in (args.config, args.baseline) if p)
            if destination in protected:
                raise ValueError('JSON报告不能覆盖输入文件')
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8', newline='\n')
        check = report['budget_check']
        location = f"（表头 L{check['table_line']}）" if check['table_line'] else ''
        detail = ''
        if check['status'] in ('已复算', '发现差异'):
            budget = report['budget']
            values = [budget['total']] if 'total' in budget else [budget['min'], budget['max']]
            detail = '，' + '、'.join(f'{label} = {value}' for label, value in zip(budget['headers'], values))
        print(f"[INFO] Markdown 预算复算：{check['status']}{location}{detail}")
        for finding in report['findings']:
            location = ' L' + str(finding['line']) if finding['line'] else ''
            print(f"[{finding['level']}] {finding['code']}{location}: {finding['message']}")
        failed = any(f['level'] == 'ERROR' or (args.strict_warnings and f['level'] == 'WARN') for f in report['findings'])
        return 1 if failed else 0
    except (OSError, UnicodeError, ValueError, InvalidOperation) as exc:
        print('[ERROR] ' + str(exc), file=sys.stderr)
        return 2


if __name__ == '__main__':
    sys.exit(main())
