# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "openpyxl",
# ]
# ///

import argparse
import json
import logging
import os
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import openpyxl


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

logging.basicConfig(
    level=logging.INFO,
    format="[%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stderr)],
)
logger = logging.getLogger(__name__)

CENT = Decimal("0.01")
MISSING_COMPANY_PLACEHOLDER = "[公司名称待补充]"
MISSING_DEPT_PLACEHOLDER = "[申请部门待补充]"

COLUMN_KEYWORDS = {
    "index": ["序号", "编号", "no", "#"],
    "date": ["时间", "日期", "发生日期", "消费日期", "date"],
    "content": ["费用内容", "消费内容", "内容", "描述", "项目", "事项", "摘要", "出差事由"],
    "type": ["费用类型", "费用类别", "类别", "费用科目", "科目", "类型"],
    "amount": ["费用金额", "实际金额", "报销金额", "金额（元）", "金额", "amount"],
    "remark": ["备注", "附注", "remark"],
    "person": ["报销人", "申请人", "经办人", "员工姓名"],
}
REQUIRED_FIELDS = {"date", "content", "type", "amount"}
FIELD_LABELS = {
    "date": "日期",
    "content": "费用内容",
    "type": "费用类型",
    "amount": "金额",
    "index": "序号",
    "remark": "备注",
    "person": "报销人",
}
SUBTOTAL_LABELS = {"合计", "小计", "总计"}


def _find_workspace_root() -> Path:
    here = Path(__file__).resolve()
    for parent in here.parents:
        if (parent / ".agents").is_dir() or (parent / ".git").exists():
            return parent
    return Path.cwd()


def _load_dotenv(env_path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not env_path.is_file():
        return values
    for raw_line in env_path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k, v = k.strip(), v.strip()
        if len(v) >= 2 and v[0] == v[-1] and v[0] in ("'", '"'):
            v = v[1:-1]
        values[k] = v
    return values


def resolve_org_defaults(company: str | None, dept: str | None) -> tuple[str, str]:
    """Resolve company/dept: CLI args > process env > workspace .env > placeholder."""
    dotenv = _load_dotenv(_find_workspace_root() / ".env")
    resolved_company = (
        (company or "").strip()
        or os.environ.get("EXPENSE_DEFAULT_COMPANY", "").strip()
        or dotenv.get("EXPENSE_DEFAULT_COMPANY", "").strip()
    )
    resolved_dept = (
        (dept or "").strip()
        or os.environ.get("EXPENSE_DEFAULT_DEPT", "").strip()
        or dotenv.get("EXPENSE_DEFAULT_DEPT", "").strip()
    )
    if not resolved_company:
        resolved_company = MISSING_COMPANY_PLACEHOLDER
        logger.warning("未指定公司名称（可用 --company 或 EXPENSE_DEFAULT_COMPANY 配置），已写入占位符。")
    if not resolved_dept:
        resolved_dept = MISSING_DEPT_PLACEHOLDER
        logger.warning("未指定申请部门（可用 --dept 或 EXPENSE_DEFAULT_DEPT 配置），已写入占位符。")
    return resolved_company, resolved_dept


def parse_arguments():
    parser = argparse.ArgumentParser(description="费用报销明细整理工具")
    parser.add_argument("--input", required=True, help="输入的 .xlsx 或 .xlsm 明细文件")
    parser.add_argument("--output", help="输出 Markdown 文件路径；默认输出到控制台")
    parser.add_argument("--company", default=None, help="公司名称（缺省读取 EXPENSE_DEFAULT_COMPANY）")
    parser.add_argument("--dept", default=None, help="申请部门（缺省读取 EXPENSE_DEFAULT_DEPT）")
    parser.add_argument("--person", help="指定报销人；默认从表格读取")
    parser.add_argument("--period", help="用户确认的账期，例如 2026年5月")
    parser.add_argument("--force", action="store_true", help="覆盖已存在的输出文件")
    return parser.parse_args()


def clean_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return value


def parse_date(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if isinstance(value, str):
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y%m%d"):
            try:
                return datetime.strptime(value.strip(), fmt)
            except ValueError:
                continue
    return None


def format_date(value):
    parsed = parse_date(value)
    if parsed:
        return parsed.strftime("%Y-%m-%d")
    if value is None or (isinstance(value, str) and not value.strip()):
        return "[日期待补充]"
    return "[日期待核实]"


def extract_months_range(dates, has_unresolved_date=False):
    parsed = [parsed for value in dates if (parsed := parse_date(value))]
    if has_unresolved_date or not parsed:
        return "[账期待确认]"

    lo, hi = min(parsed), max(parsed)
    if lo.year == hi.year:
        if lo.month == hi.month:
            return f"{lo.year}年{lo.month:02d}月"
        return f"{lo.year}年{lo.month:02d}-{hi.month:02d}月"
    return f"{lo.strftime('%Y年%m月')}-{hi.strftime('%Y年%m月')}"


def match_column(header):
    normalized = str(header).strip().lower()
    for field, keywords in COLUMN_KEYWORDS.items():
        for keyword in keywords:
            if keyword.lower() in normalized:
                return field
    return None


def detect_headers(sheet):
    max_row = min(5, sheet.max_row)
    max_column = min(30, sheet.max_column)
    best_map = {}
    for row_number in range(1, max_row + 1):
        col_map = {}
        for column in range(1, max_column + 1):
            value = sheet.cell(row_number, column).value
            if value is None:
                continue
            field = match_column(value)
            if field and field not in col_map:
                col_map[field] = column
        if len(col_map) > len(best_map):
            best_map = col_map
        if REQUIRED_FIELDS.issubset(col_map):
            logger.info("检测到表头行：第 %s 行，字段映射：%s", row_number, col_map)
            return row_number, col_map
    return None, best_map


def parse_amount(value, row_number):
    if isinstance(value, bool) or value is None:
        raise ValueError(f"第 {row_number} 行金额为空或无效")
    text = str(value).strip()
    if not text:
        raise ValueError(f"第 {row_number} 行金额为空或无效")
    normalized = text.replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
    try:
        amount = Decimal(normalized)
    except InvalidOperation as exc:
        raise ValueError(f"第 {row_number} 行金额无法识别：{text}") from exc
    if not amount.is_finite():
        raise ValueError(f"第 {row_number} 行金额不是有限数值：{text}")
    return amount.quantize(CENT, rounding=ROUND_HALF_UP)


def format_amount(value):
    rounded = value.quantize(CENT, rounding=ROUND_HALF_UP)
    if rounded == rounded.to_integral_value():
        return f"{rounded:,.0f}"
    return f"{rounded:,.2f}"


def yaml_quote(value):
    return json.dumps(str(value), ensure_ascii=False)


def row_is_empty(values):
    return all(value is None or (isinstance(value, str) and not value.strip()) for value in values)


def generate_explanation(excel_path, company=None, dept=None, cli_person=None, period=None):
    input_path = Path(excel_path).expanduser()
    if not input_path.is_file():
        raise ValueError(f"找不到输入文件：{input_path}")

    logger.info("读取文件：%s", input_path)
    workbook = openpyxl.load_workbook(input_path, data_only=True)
    sheet = workbook.active
    logger.info("当前工作表：%s", sheet.title)

    header_row, col_map = detect_headers(sheet)
    if header_row is None:
        field_order = ("date", "content", "type", "amount")
        missing = [FIELD_LABELS[field] for field in field_order if field not in col_map]
        detected = [FIELD_LABELS[field] for field in col_map]
        missing_text = "、".join(missing) if missing else "必要字段"
        detected_text = "、".join(detected) if detected else "无"
        raise ValueError(
            f"前五行、前30列未识别到完整表头；缺少字段：{missing_text}；"
            f"已识别字段：{detected_text}；未生成说明。"
        )

    row_data = []
    dates = []
    unresolved_date = False
    applicants = set()
    total_amount = Decimal("0.00")

    for row_number in range(header_row + 1, sheet.max_row + 1):
        values = {
            field: sheet.cell(row_number, column).value
            for field, column in col_map.items()
        }
        required_values = [values.get(field) for field in REQUIRED_FIELDS]
        if row_is_empty(required_values):
            continue

        content_raw = clean_value(values.get("content"))
        index_raw = clean_value(values.get("index"))
        if content_raw in SUBTOTAL_LABELS or index_raw in SUBTOTAL_LABELS:
            continue

        date_raw = values.get("date")
        parsed_date = parse_date(date_raw)
        date_text = format_date(date_raw)
        dates.append(date_raw)
        if parsed_date is None:
            unresolved_date = True

        content = str(content_raw) if content_raw else "[费用内容待补充]"
        fee_type_raw = clean_value(values.get("type"))
        fee_type = str(fee_type_raw) if fee_type_raw else "[费用类型待补充]"
        remark_raw = clean_value(values.get("remark"))
        remark = str(remark_raw) if remark_raw else ""

        amount = parse_amount(values.get("amount"), row_number)
        total_amount += amount
        row_data.append({
            "date": date_text,
            "date_sort": parsed_date.strftime("%Y-%m-%d") if parsed_date else "9999-99-99",
            "content": content,
            "type": fee_type,
            "amount": amount,
            "remark": remark,
        })

        person_raw = clean_value(values.get("person"))
        if person_raw:
            applicants.add(str(person_raw))

    workbook.close()
    if not row_data:
        raise ValueError("没有读取到有效费用明细；请检查工作表和表头。")

    if cli_person and cli_person.strip():
        applicant = cli_person.strip()
    elif len(applicants) == 1:
        applicant = next(iter(applicants))
    elif len(applicants) > 1:
        applicant = "[报销人不唯一，待确认]"
        logger.warning("发现多个报销人，输出中已标记待确认。")
    else:
        applicant = "[报销人待补充]"
        logger.warning("未检测到报销人，输出中已标记待补充。")

    company, dept = resolve_org_defaults(company, dept)
    period_text = period.strip() if period and period.strip() else extract_months_range(dates, unresolved_date)
    generated_date = datetime.now().astimezone().date().isoformat()

    detail_lines = []
    for index, item in enumerate(row_data):
        remark_text = f"（备注：{item['remark']}）" if item["remark"] else ""
        ending = "。" if index == len(row_data) - 1 else "；"
        detail_lines.append(
            f"    {item['date']}，{item['content']}，{item['type']}{format_amount(item['amount'])}元{remark_text}{ending}"
        )

    groups = {}
    for item in row_data:
        key = (item["content"], item["type"])
        if key not in groups:
            groups[key] = {
                "amount": Decimal("0.00"),
                "remarks": [],
                "dates": set(),
                "sort_date": item["date_sort"],
            }
        group = groups[key]
        group["amount"] += item["amount"]
        group["dates"].add(item["date"])
        group["sort_date"] = min(group["sort_date"], item["date_sort"])
        if item["remark"] and item["remark"] not in group["remarks"]:
            group["remarks"].append(item["remark"])

    grouped_lines = []
    sorted_groups = sorted(groups.items(), key=lambda pair: pair[1]["sort_date"])
    for index, ((content, fee_type), group) in enumerate(sorted_groups):
        known_dates = sorted(value for value in group["dates"] if not value.startswith("["))
        if not known_dates:
            date_text = "[日期待补充]"
        elif len(known_dates) == 1:
            date_text = known_dates[0]
        else:
            date_text = f"{known_dates[0]}等日期"
        remark_text = f"（备注：{', '.join(group['remarks'])}）" if group["remarks"] else ""
        ending = "。" if index == len(sorted_groups) - 1 else "；"
        grouped_lines.append(
            f"    {date_text}，{content}，累计{fee_type}{format_amount(group['amount'])}元{remark_text}{ending}"
        )

    total_text = f"{total_amount:,.2f}"
    frontmatter = f"""---
title: {yaml_quote(f"费用报销说明 {period_text}")}
tags: [报销, 财务]
status: 工作稿
created: {generated_date}
updated: {generated_date}
applicant: {yaml_quote(applicant)}
company: {yaml_quote(company)}
dept: {yaml_quote(dept)}
period: {yaml_quote(period_text)}
total_amount: {yaml_quote(total_text)}
---"""

    disclosure = (
        f"本次报销明细合计¥{total_text}元，账期为{period_text}。以下内容根据提供的Excel明细整理；"
        "费用用途、费用归属、真实性及报销资格以申请人确认和公司审批材料为准。"
    )
    body = f"""# 费用报销说明 {period_text}

## 基础信息
| 字段 | 内容 |
|------|------|
| 公司名称 | {company} |
| 申请人 | {applicant} |
| 申请部门 | {dept} |
| 账期 | {period_text} |
| 明细合计 | ¥{total_text}元 |

## 逐笔明细
{disclosure}
{chr(10).join(detail_lines)}

## 合并同类项
{disclosure}
{chr(10).join(grouped_lines)}
"""
    return frontmatter + "\n\n" + body


def main():
    args = parse_arguments()
    try:
        output_text = generate_explanation(
            excel_path=args.input,
            company=args.company,
            dept=args.dept,
            cli_person=args.person,
            period=args.period,
        )
    except Exception as exc:
        logger.error("%s", exc)
        raise SystemExit(1) from exc

    if not args.output:
        print(output_text)
        return

    input_path = Path(args.input).expanduser().resolve()
    output_path = Path(args.output).expanduser()
    if output_path.resolve() == input_path:
        logger.error("输出路径与原始Excel相同，已停止以保护原件。")
        raise SystemExit(1)
    if output_path.exists() and not args.force:
        logger.error("输出文件已存在；确认可覆盖后再使用 --force。")
        raise SystemExit(1)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(output_text, encoding="utf-8", newline="\n")
    logger.info("说明已生成：%s", output_path.resolve())


if __name__ == "__main__":
    main()
