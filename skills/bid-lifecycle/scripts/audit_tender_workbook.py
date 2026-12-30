#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "openpyxl",
# ]
# ///
"""三表联动与脱敏/算术自动巡检脚本（招标技术参数 / 评分表 / ▲参数汇总）。

用法示例：
  uv run skills/bid-lifecycle/scripts/audit_tender_workbook.py "path/to/招标技术参数.xlsx" --forbid 示例业主 示例学校 示例品牌A 示例品牌B
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

import openpyxl


DEFAULT_FORBIDDEN_PATTERNS: list[tuple[str, str]] = [
    ("控标", "敏感/内部词：不得出现在对外招标材料中"),
    ("报价（元）", "乙方视角表头：采购人侧宜改为“预算金额（元）”"),
    ("总预算报价", "乙方视角表述：采购人侧宜改为“项目总预算”"),
    ("我方", "乙方视角词：采购人侧应改为“采购人”或“投标人/供应商”"),
    ("我司", "乙方视角词：采购人侧应改为“采购人”或“投标人/供应商”"),
    ("检查报告", "常见错别字：应为“检测报告”"),
    ("鲜章", "非规范表述：宜统一为“加盖投标人公章”"),
    ("•", "非规范项目符号：宜改为中文序号（如（1）（2）或1．2．）"),
]

# 仅在“报价（元）”未紧跟“投标”时触发，避免误报评分表中的正常“投标报价（元）”。
VENDOR_QUOTE_HEADER_RE = re.compile(r"(?<!投标)报价（元）")
SUBTOTAL_LABEL_RE = re.compile(r"(?:^小计(?:$|[（(：:\d])|小计$)")
ROW_REF_RE = re.compile(r"第\s*\d+\s*行")
TRIANGLE_ITEM_RE = re.compile(r"(?:^|\n)\s*(▲[^\n]+)")
SCORE_TRIANGLE_COUNT_RE = re.compile(r"▲[^。\n]{0,30}?共\s*(\d+)\s*项")
SCORE_TRIANGLE_DEDUCT_RE = re.compile(r"▲[^。\n]{0,40}?扣\s*(\d+(?:\.\d+)?)\s*分")

_LOG_TO_STDERR = False


@dataclass
class Issue:
    level: str  # ERROR | WARN
    category: str
    location: str
    message: str


@dataclass
class TriangleItem:
    row: int
    module: str
    text: str


@dataclass
class AuditReport:
    workbook: str
    sheets: list[str]
    param_sheet: str | None = None
    score_sheet: str | None = None
    summary_sheet: str | None = None
    param_triangle_count: int = 0
    summary_triangle_count: int | None = None
    score_stated_triangle_count: int | None = None
    score_triangle_deduct: float | None = None
    tech_param_max_score: float | None = None
    score_total_calc: float | None = None
    score_total_cell: Any = None
    budget_total_calc: float | None = None
    budget_total_cell: Any = None
    issues: list[Issue] = field(default_factory=list)


def _log_stream():
    return sys.stderr if _LOG_TO_STDERR else sys.stdout


def log_info(msg: str) -> None:
    print(f"[INFO] {msg}", file=_log_stream())


def log_warn(msg: str) -> None:
    print(f"[WARN] {msg}", file=_log_stream())


def log_error(msg: str) -> None:
    print(f"[ERROR] {msg}", file=_log_stream())


def detect_sheet(sheetnames: list[str], explicit: str | None, keywords: tuple[str, ...]) -> str | None:
    if explicit:
        return explicit if explicit in sheetnames else None
    for name in sheetnames:
        if any(k in name for k in keywords):
            return name
    return None


def to_number(val: Any) -> float | None:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", "").replace("，", "")
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def find_header_col(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    keywords: tuple[str, ...],
    max_scan_rows: int = 6,
) -> tuple[int | None, int | None]:
    """Return (header_row, col_index) 1-based by keyword priority, skipping single-cell title/prose rows."""
    candidate_rows: list[int] = []
    for r in range(1, min(max_scan_rows, ws.max_row) + 1):
        non_empty = [
            ws.cell(r, c).value
            for c in range(1, ws.max_column + 1)
            if ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip()
        ]
        if len(non_empty) >= 2:
            candidate_rows.append(r)
    for kw in keywords:
        for r in candidate_rows:
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str):
                    s = val.strip()
                    if len(s) <= 24 and kw in s:
                        return r, c
    return None, None


def is_total_row(ws: openpyxl.worksheet.worksheet.Worksheet, r: int) -> bool:
    for c in range(1, min(3, ws.max_column) + 1):
        val = ws.cell(r, c).value
        if isinstance(val, str):
            s = val.strip()
            if len(s) <= 12 and any(k in s for k in ("合计", "总计", "总预算", "总分")):
                return True
    return False


def is_subtotal_row(ws: openpyxl.worksheet.worksheet.Worksheet, r: int) -> bool:
    for c in range(1, min(3, ws.max_column) + 1):
        val = ws.cell(r, c).value
        if isinstance(val, str):
            s = val.strip()
            if len(s) <= 12 and SUBTOTAL_LABEL_RE.search(s):
                return True
    return False


def normalize_text(s: str) -> str:
    return re.sub(r"\s+", "", s).strip()


def extract_triangles_from_param_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    header_row: int,
    param_col: int,
    module_col: int | None,
) -> list[TriangleItem]:
    items: list[TriangleItem] = []
    for r in range(header_row + 1, ws.max_row + 1):
        val = ws.cell(r, param_col).value
        if not isinstance(val, str) or "▲" not in val:
            continue
        mod_val = ws.cell(r, module_col).value if module_col else ""
        module_name = str(mod_val).strip() if mod_val is not None else ""
        for match in TRIANGLE_ITEM_RE.finditer(val):
            items.append(TriangleItem(row=r, module=module_name, text=match.group(1).strip()))
    return items


def check_budget(
    ws_formula: openpyxl.worksheet.worksheet.Worksheet,
    ws_val: openpyxl.worksheet.worksheet.Worksheet,
    report: AuditReport,
) -> None:
    h_row, b_col = find_header_col(ws_val, ("预算", "报价", "金额"))
    if h_row is None or b_col is None:
        log_info("参数表未检测到预算/金额列，跳过预算闭合校验。")
        return

    merged_skip: set[tuple[int, int]] = set()
    for mrange in ws_val.merged_cells.ranges:
        for mr in range(mrange.min_row, mrange.max_row + 1):
            for mc in range(mrange.min_col, mrange.max_col + 1):
                if (mr, mc) != (mrange.min_row, mrange.min_col):
                    merged_skip.add((mr, mc))

    total_row: int | None = None
    for r in range(h_row + 1, ws_val.max_row + 1):
        if is_total_row(ws_val, r):
            total_row = r
            break

    last_data_row = (total_row - 1) if total_row else ws_val.max_row
    calc_sum = 0.0
    for r in range(h_row + 1, last_data_row + 1):
        if (r, b_col) in merged_skip or is_subtotal_row(ws_val, r):
            continue
        num = to_number(ws_val.cell(r, b_col).value)
        if num is not None:
            calc_sum += num

    report.budget_total_calc = round(calc_sum, 2)
    if total_row is not None:
        f_val = ws_formula.cell(total_row, b_col).value
        c_val = ws_val.cell(total_row, b_col).value
        report.budget_total_cell = c_val if c_val is not None else f_val
        num_total = to_number(c_val)
        if isinstance(f_val, str) and f_val.startswith("="):
            log_info(f"预算合计单元格 {ws_val.title}!R{total_row}C{b_col} 使用公式: {f_val}")
        else:
            report.issues.append(
                Issue("WARN", "预算公式", f"{ws_val.title}!R{total_row}C{b_col}", "预算合计行未使用 Excel 公式（建议使用 =SUM(...)）。")
            )
        if num_total is not None and abs(num_total - calc_sum) > 0.01:
            report.issues.append(
                Issue(
                    "ERROR",
                    "预算闭合",
                    f"{ws_val.title}!R{total_row}C{b_col}",
                    f"分项求和 {calc_sum:,.2f} 与合计单元格缓存值 {num_total:,.2f} 不一致。",
                )
            )
        elif num_total is None and isinstance(f_val, str) and f_val.startswith("="):
            report.issues.append(
                Issue(
                    "WARN",
                    "预算缓存",
                    f"{ws_val.title}!R{total_row}C{b_col}",
                    f"合计公式为 {f_val}，但缓存值为空（用 Excel 打开保存后将自动刷新；分项实算合计为 {calc_sum:,.2f}）。",
                )
            )


def check_score_sheet(
    ws_formula: openpyxl.worksheet.worksheet.Worksheet,
    ws_val: openpyxl.worksheet.worksheet.Worksheet,
    report: AuditReport,
) -> None:
    h_row, s_col = find_header_col(ws_val, ("分值", "满分", "权重"))
    if h_row is None or s_col is None:
        report.issues.append(Issue("WARN", "评分表结构", ws_val.title, "未识别到分值/权重列，跳过自动加总。"))
        return

    total_row: int | None = None
    for r in range(h_row + 1, ws_val.max_row + 1):
        if is_total_row(ws_val, r):
            total_row = r
            break

    last_data_row = (total_row - 1) if total_row else ws_val.max_row
    score_sum = 0.0
    for r in range(h_row + 1, last_data_row + 1):
        if is_subtotal_row(ws_val, r):
            continue
        num = to_number(ws_val.cell(r, s_col).value)
        if num is not None:
            score_sum += num
        row_text = " ".join(str(ws_val.cell(r, c).value or "") for c in range(1, ws_val.max_column + 1))
        if "▲" in row_text:
            m_cnt = SCORE_TRIANGLE_COUNT_RE.search(row_text)
            if m_cnt:
                report.score_stated_triangle_count = int(m_cnt.group(1))
            m_ded = SCORE_TRIANGLE_DEDUCT_RE.search(row_text)
            if m_ded:
                report.score_triangle_deduct = float(m_ded.group(1))
            if num is not None and report.tech_param_max_score is None:
                report.tech_param_max_score = num

    report.score_total_calc = round(score_sum, 2)
    if abs(score_sum - 100.0) > 0.01:
        report.issues.append(
            Issue("ERROR", "评分总分", ws_val.title, f"评分分项合计为 {score_sum:g} 分，不等于 100 分。")
        )

    if total_row is not None:
        f_val = ws_formula.cell(total_row, s_col).value
        c_val = ws_val.cell(total_row, s_col).value
        report.score_total_cell = c_val if c_val is not None else f_val
        num_total = to_number(c_val)
        if num_total is not None and abs(num_total - score_sum) > 0.01:
            report.issues.append(
                Issue(
                    "ERROR",
                    "评分合计",
                    f"{ws_val.title}!R{total_row}C{s_col}",
                    f"分项求和 {score_sum:g} 与合计单元格值 {num_total:g} 不一致。",
                )
            )


def check_triangle_alignment(
    triangles: list[TriangleItem],
    ws_summary: openpyxl.worksheet.worksheet.Worksheet | None,
    report: AuditReport,
) -> None:
    report.param_triangle_count = len(triangles)

    if report.score_stated_triangle_count is not None:
        if report.score_stated_triangle_count != len(triangles):
            report.issues.append(
                Issue(
                    "ERROR",
                    "三表▲数量对齐",
                    f"{report.score_sheet}",
                    f"评分表载明 ▲ 参数共 {report.score_stated_triangle_count} 项，但参数表实际提取到 {len(triangles)} 项。",
                )
            )

    if report.score_triangle_deduct is not None and report.tech_param_max_score is not None:
        max_deduct = len(triangles) * report.score_triangle_deduct
        if max_deduct > report.tech_param_max_score + 1e-6:
            report.issues.append(
                Issue(
                    "ERROR",
                    "▲扣分溢出",
                    f"{report.score_sheet}",
                    f"{len(triangles)} 项 ▲ × {report.score_triangle_deduct:g} 分 = {max_deduct:g} 分，已超过技术参数响应满分 {report.tech_param_max_score:g} 分。",
                )
            )
        elif (
            report.score_stated_triangle_count is not None
            and report.score_stated_triangle_count * report.score_triangle_deduct > report.tech_param_max_score + 1e-6
        ):
            stated_deduct = report.score_stated_triangle_count * report.score_triangle_deduct
            report.issues.append(
                Issue(
                    "ERROR",
                    "▲扣分溢出",
                    f"{report.score_sheet}",
                    f"评分表载明 {report.score_stated_triangle_count} 项 ▲ × {report.score_triangle_deduct:g} 分 = {stated_deduct:g} 分，已超过技术参数响应满分 {report.tech_param_max_score:g} 分。",
                )
            )

    if ws_summary is not None:
        h_row, text_col = find_header_col(ws_summary, ("参数原文", "原文", "技术参数", "条款"))
        h_row = h_row or 1
        summary_rows: list[tuple[int, str]] = []
        for r in range(h_row + 1, ws_summary.max_row + 1):
            row_vals = [str(ws_summary.cell(r, c).value or "").strip() for c in range(1, ws_summary.max_column + 1)]
            if not any(row_vals):
                continue
            cell_txt = str(ws_summary.cell(r, text_col).value or "").strip() if text_col else " ".join(row_vals)
            if "▲" in cell_txt or any("▲" in v for v in row_vals):
                summary_rows.append((r, cell_txt))
        report.summary_triangle_count = len(summary_rows)
        if len(summary_rows) != len(triangles):
            report.issues.append(
                Issue(
                    "ERROR",
                    "三表▲数量对齐",
                    ws_summary.title,
                    f"▲参数汇总表有 {len(summary_rows)} 项，但参数表实际有 {len(triangles)} 项。",
                )
            )
        else:
            for idx, (t_item, (s_row, s_txt)) in enumerate(zip(triangles, summary_rows), 1):
                nt = normalize_text(t_item.text)
                ns = normalize_text(s_txt)
                if nt not in ns and ns not in nt:
                    report.issues.append(
                        Issue(
                            "WARN",
                            "▲原文一致性",
                            f"{ws_summary.title}!R{s_row}",
                            f"第 {idx} 项 ▲ 汇总文本与参数表 R{t_item.row} 原文存在字面差异，请核对同步。",
                        )
                    )


def scan_forbidden_and_style(
    wb: openpyxl.Workbook,
    extra_forbid: list[str],
    report: AuditReport,
) -> None:
    patterns = list(DEFAULT_FORBIDDEN_PATTERNS) + [
        (word, "自定义脱敏/禁用词命中") for word in extra_forbid if word.strip()
    ]
    for sheetname in wb.sheetnames:
        ws = wb[sheetname]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if not isinstance(val, str) or not val.strip():
                    continue
                coord = f"{sheetname}!{openpyxl.utils.get_column_letter(c)}{r}"
                for kw, reason in patterns:
                    if kw == "报价（元）":
                        matched = bool(VENDOR_QUOTE_HEADER_RE.search(val))
                    else:
                        matched = kw in val
                    if matched:
                        report.issues.append(Issue("ERROR", "脱敏与规范词扫描", coord, f"命中“{kw}”——{reason}"))
                m_ref = ROW_REF_RE.search(val) if sheetname != report.summary_sheet else None
                if m_ref:
                    report.issues.append(
                        Issue(
                            "WARN",
                            "跨行硬编码引用",
                            coord,
                            f"正文出现行号引用（{m_ref.group(0)}），导入 Word 后行号可能漂移，建议改用模块名称引用。",
                        )
                    )


def render_markdown(report: AuditReport) -> str:
    errors = [i for i in report.issues if i.level == "ERROR"]
    warns = [i for i in report.issues if i.level == "WARN"]
    lines = [
        f"# 招标工作簿三表联动巡检报告",
        "",
        f"- **文件**：`{report.workbook}`",
        f"- **工作表**：{', '.join(report.sheets)}",
        f"- **识别映射**：参数表=`{report.param_sheet}` ｜ 评分表=`{report.score_sheet}` ｜ ▲汇总表=`{report.summary_sheet}`",
        f"- **▲ 参数统计**：参数表 `{report.param_triangle_count}` 项 ｜ 汇总表 `{report.summary_triangle_count}` 项 ｜ 评分表载明 `{report.score_stated_triangle_count}` 项（每项扣 `{report.score_triangle_deduct}` 分，技术参数满分 `{report.tech_param_max_score}` 分）",
        f"- **预算核算**：分项实算 `{report.budget_total_calc}` ｜ 合计单元格 `{report.budget_total_cell}`",
        f"- **评分核算**：分项实算 `{report.score_total_calc}` ｜ 合计单元格 `{report.score_total_cell}`",
        f"- **巡检结论**：`ERROR {len(errors)}` 项，`WARN {len(warns)}` 项",
        "",
    ]
    if not report.issues:
        lines.append("全部自动化巡检项通过，未发现算术、三表联动或禁用词问题。")
    else:
        lines.extend([
            "## 问题与提示清单",
            "",
            "| 级别 | 类别 | 位置 | 说明 |",
            "| :---: | :--- | :--- | :--- |",
        ])
        for item in report.issues:
            lines.append(f"| {item.level} | {item.category} | `{item.location}` | {item.message} |")
    return "\n".join(lines)


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except OSError:
                pass

    parser = argparse.ArgumentParser(description="招标技术参数、评分表与▲参数汇总三表联动巡检工具")
    parser.add_argument("workbook", type=Path, help="待巡检的 Excel 文件路径 (.xlsx)")
    parser.add_argument("--param-sheet", default=None, help="技术参数表名（留空自动识别）")
    parser.add_argument("--score-sheet", default=None, help="评分表名（留空自动识别）")
    parser.add_argument("--summary-sheet", default=None, help="▲参数汇总表名（留空自动识别）")
    parser.add_argument("--forbid", nargs="*", default=[], help="额外需要脱敏/禁用的关键词列表（如业主名、品牌名、已删模块词）")
    parser.add_argument("--json", action="store_true", dest="as_json", help="以 JSON 格式输出报告")
    parser.add_argument("--report", type=Path, default=None, help="将报告写入指定路径（UTF-8）")
    args = parser.parse_args()

    global _LOG_TO_STDERR
    prev_log_to_stderr = _LOG_TO_STDERR
    _LOG_TO_STDERR = bool(args.as_json and not args.report)
    try:
        if not args.workbook.exists():
            log_error(f"文件不存在: {args.workbook}")
            return 2

        log_info(f"开始巡检工作簿: {args.workbook}")
        wb_formula = openpyxl.load_workbook(args.workbook, data_only=False)
        wb_val = openpyxl.load_workbook(args.workbook, data_only=True)
        try:
            report = AuditReport(workbook=str(args.workbook), sheets=list(wb_val.sheetnames))
            report.param_sheet = detect_sheet(wb_val.sheetnames, args.param_sheet, ("技术参数", "货物清单", "参数"))
            report.score_sheet = detect_sheet(wb_val.sheetnames, args.score_sheet, ("评分", "评标"))
            report.summary_sheet = detect_sheet(wb_val.sheetnames, args.summary_sheet, ("▲", "汇总"))

            triangles: list[TriangleItem] = []
            if report.param_sheet:
                ws_pf = wb_formula[report.param_sheet]
                ws_pv = wb_val[report.param_sheet]
                h_row, p_col = find_header_col(ws_pv, ("技术参数", "参数要求", "服务要求"))
                _, m_col = find_header_col(ws_pv, ("功能模块", "模块", "品目", "标的"))
                if h_row and p_col:
                    triangles = extract_triangles_from_param_sheet(ws_pv, h_row, p_col, m_col)
                    log_info(f"从 [{report.param_sheet}] 提取到 {len(triangles)} 项 ▲ 参数。")
                else:
                    report.issues.append(Issue("WARN", "参数表结构", report.param_sheet, "未识别到技术参数正文列。"))
                check_budget(ws_pf, ws_pv, report)
            else:
                report.issues.append(Issue("ERROR", "工作表缺失", "Workbook", "未识别到技术参数工作表。"))

            if report.score_sheet:
                check_score_sheet(wb_formula[report.score_sheet], wb_val[report.score_sheet], report)
            else:
                log_warn("未识别到评分表，跳过评分校验。")

            ws_sum = wb_val[report.summary_sheet] if report.summary_sheet else None
            check_triangle_alignment(triangles, ws_sum, report)
            scan_forbidden_and_style(wb_val, args.forbid, report)
        finally:
            wb_formula.close()
            wb_val.close()

        output_text = json.dumps(asdict(report), ensure_ascii=False, indent=2) if args.as_json else render_markdown(report)
        if args.report:
            args.report.parent.mkdir(parents=True, exist_ok=True)
            args.report.write_text(output_text, encoding="utf-8")
            log_info(f"巡检报告已写入: {args.report}")
        elif args.as_json:
            print(output_text)
        else:
            print("\n" + output_text)

        err_count = sum(1 for i in report.issues if i.level == "ERROR")
        warn_count = sum(1 for i in report.issues if i.level == "WARN")
        if err_count:
            log_error(f"巡检发现 {err_count} 项 ERROR，{warn_count} 项 WARN。")
            return 1
        log_info(f"巡检通过（0 ERROR，{warn_count} WARN）。")
        return 0
    finally:
        _LOG_TO_STDERR = prev_log_to_stderr


if __name__ == "__main__":
    sys.exit(main())
