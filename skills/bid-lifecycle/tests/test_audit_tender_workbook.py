#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "openpyxl",
# ]
# ///
"""Regression tests for audit_tender_workbook.py using synthetic temp workbooks."""

from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None
SCRIPT_PATH = Path(__file__).resolve().parents[1] / "scripts" / "audit_tender_workbook.py"


@unittest.skipUnless(HAS_OPENPYXL, "openpyxl is required for audit_tender_workbook tests")
class AuditTenderWorkbookTests(unittest.TestCase):
    def setUp(self) -> None:
        import openpyxl

        self.openpyxl = openpyxl
        self.tmpdir = tempfile.TemporaryDirectory(prefix="bid-audit-test-")
        self.addCleanup(self.tmpdir.cleanup)
        self.root = Path(self.tmpdir.name)

    def _run_cli(self, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(SCRIPT_PATH), *args],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )

    def _build_base_workbook(self, path: Path) -> None:
        wb = self.openpyxl.Workbook()
        ws_p = wb.active
        ws_p.title = "招标技术参数"
        ws_p.append(["序号", "功能模块", "技术参数要求", "预算金额（元）"])
        ws_p.append([1, "核心服务", "▲ 支持批量导入与对账回滚\n一般参数：支持权限配置", 600000])
        ws_p.append([2, "协同服务", "▲ 支持多角色审批流程留痕\n一般参数：支持日志导出", 400000])
        ws_p.append(["合计", "", "", "=SUM(D2:D3)"])

        ws_s = wb.create_sheet("评分表")
        ws_s.append(["序号", "评审项", "评分标准", "分值"])
        ws_s.append([1, "技术参数响应", "▲项共2项，每负偏离一项扣5分，满分20分", 20])
        ws_s.append([2, "价格分", "投标报价（元）按低价优先法计算", 30])
        ws_s.append([3, "实施方案", "五档客观评分", 50])
        ws_s.append(["合计", "", "", 100])

        ws_t = wb.create_sheet("▲参数汇总")
        ws_t.append(["序号", "模块", "参数原文"])
        ws_t.append([1, "核心服务", "▲ 支持批量导入与对账回滚"])
        ws_t.append([2, "协同服务", "▲ 支持多角色审批流程留痕"])
        wb.save(path)
        wb.close()

    def test_valid_workbook_and_pure_json_stdout(self) -> None:
        xlsx = self.root / "valid.xlsx"
        self._build_base_workbook(xlsx)

        proc = self._run_cli(str(xlsx), "--forbid", "示例品牌A", "--json")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        data = json.loads(proc.stdout)
        self.assertIn("[INFO]", proc.stderr)
        self.assertEqual(data["param_triangle_count"], 2)
        self.assertEqual(data["summary_triangle_count"], 2)
        self.assertEqual(data["score_stated_triangle_count"], 2)
        self.assertEqual(data["budget_total_calc"], 1000000.0)
        self.assertEqual(data["score_total_calc"], 100.0)
        errors = [item for item in data["issues"] if item["level"] == "ERROR"]
        self.assertEqual(errors, [])

    def test_report_option_writes_pure_json_file(self) -> None:
        xlsx = self.root / "valid_report.xlsx"
        report_path = self.root / "report.json"
        self._build_base_workbook(xlsx)

        proc = self._run_cli(str(xlsx), "--json", "--report", str(report_path))
        self.assertEqual(proc.returncode, 0, proc.stderr)
        parsed = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(parsed["score_total_calc"], 100.0)

    def test_subtotal_rows_are_not_double_counted(self) -> None:
        xlsx = self.root / "subtotal.xlsx"
        wb = self.openpyxl.Workbook()
        ws_p = wb.active
        ws_p.title = "招标技术参数"
        ws_p.append(["序号", "功能模块", "技术参数要求", "预算金额（元）"])
        ws_p.append([1, "模块一", "▲ 支持标准接口", 40])
        ws_p.append(["小计（元）", "", "", 40])
        ws_p.append([2, "模块二", "一般参数：支持日志审计", 60])
        ws_p.append(["分项小计", "", "", 60])
        ws_p.append(["合计", "", "", 100])

        ws_s = wb.create_sheet("评分表")
        ws_s.append(["序号", "评审项", "评分标准", "分值"])
        ws_s.append([1, "价格分", "公式", 30])
        ws_s.append(["价格小计", "", "", 30])
        ws_s.append([2, "技术分", "▲项共1项，每负偏离一项扣5分", 70])
        ws_s.append(["小计", "", "", 70])
        ws_s.append(["总分", "", "", 100])
        wb.save(xlsx)
        wb.close()

        proc = self._run_cli(str(xlsx), "--json")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        data = json.loads(proc.stdout)
        self.assertEqual(data["budget_total_calc"], 100.0)
        self.assertEqual(data["score_total_calc"], 100.0)
        errors = [item for item in data["issues"] if item["level"] == "ERROR"]
        self.assertEqual(errors, [])

    def test_vendor_quote_header_vs_bid_quote_term(self) -> None:
        xlsx = self.root / "quote_terms.xlsx"
        wb = self.openpyxl.Workbook()
        ws_p = wb.active
        ws_p.title = "招标技术参数"
        ws_p.append(["功能模块", "技术参数", "报价（元）"])
        ws_p.append(["核心模块", "▲ 投标报价（元）须含税；另见明细报价（元）", 100])
        ws_p.append(["核心模块2", "我司投标报价（元）说明", 0])
        ws_p.append(["合计", "", 100])

        ws_s = wb.create_sheet("评分表")
        ws_s.append(["评审项", "评分标准", "分值"])
        ws_s.append(["技术", "▲项共1项，每负偏离一项扣5分", 20])
        ws_s.append(["价格", "投标报价（元）按低价优先法计算", 80])
        ws_s.append(["合计", "", 100])
        wb.save(xlsx)
        wb.close()

        proc = self._run_cli(str(xlsx), "--json")
        self.assertEqual(proc.returncode, 1)
        data = json.loads(proc.stdout)
        hits = [(i["location"], i["message"]) for i in data["issues"] if i["category"] == "脱敏与规范词扫描"]
        hit_locs = [loc for loc, _ in hits]
        # C1 ("报价（元）") and B2 (second standalone "报价（元）") must fire; B3 ("我司") fires only on "我司";
        # scoring sheet B3 ("投标报价（元）") must NOT fire.
        self.assertIn("招标技术参数!C1", hit_locs)
        self.assertIn("招标技术参数!B2", hit_locs)
        self.assertNotIn("评分表!B3", hit_locs)
        b3_msgs = [msg for loc, msg in hits if loc == "招标技术参数!B3"]
        self.assertEqual(len(b3_msgs), 1)
        self.assertIn("我司", b3_msgs[0])

    def test_triangle_overflow_mismatch_forbid_and_row_ref(self) -> None:
        xlsx = self.root / "issues.xlsx"
        self._build_base_workbook(xlsx)
        wb = self.openpyxl.load_workbook(xlsx)
        wb["招标技术参数"]["C2"] = "▲ 支持示例品牌A专用协议，详见第5行"
        wb["评分表"]["C2"] = "▲项共3项，每负偏离一项扣10分，满分20分"
        wb["评分表"]["D4"] = 40
        wb.save(xlsx)
        wb.close()

        proc = self._run_cli(str(xlsx), "--forbid", "示例品牌A", "--json")
        self.assertEqual(proc.returncode, 1)
        data = json.loads(proc.stdout)
        self.assertIn("[ERROR]", proc.stderr)
        cats = {item["category"] for item in data["issues"]}
        for expected in ("评分总分", "三表▲数量对齐", "▲扣分溢出", "▲原文一致性", "脱敏与规范词扫描", "跨行硬编码引用"):
            self.assertIn(expected, cats)

    def test_actual_param_triangle_deduct_overflow(self) -> None:
        xlsx = self.root / "actual_overflow.xlsx"
        self._build_base_workbook(xlsx)
        wb = self.openpyxl.load_workbook(xlsx)
        wb["评分表"]["C2"] = "▲项共2项，每负偏离一项扣15分，满分20分"
        wb.save(xlsx)
        wb.close()

        proc = self._run_cli(str(xlsx), "--json")
        self.assertEqual(proc.returncode, 1)
        data = json.loads(proc.stdout)
        overflow_msgs = [i["message"] for i in data["issues"] if i["category"] == "▲扣分溢出"]
        self.assertEqual(len(overflow_msgs), 1)
        self.assertIn("2 项 ▲ × 15 分 = 30 分", overflow_msgs[0])

    def test_missing_param_sheet_and_missing_file(self) -> None:
        no_param = self.root / "no_param.xlsx"
        wb = self.openpyxl.Workbook()
        wb.active.title = "Sheet1"
        wb.save(no_param)
        wb.close()

        p_no = self._run_cli(str(no_param), "--json")
        self.assertEqual(p_no.returncode, 1)
        data = json.loads(p_no.stdout)
        self.assertTrue(any(i["category"] == "工作表缺失" for i in data["issues"]))

        p_missing = self._run_cli(str(self.root / "does_not_exist.xlsx"), "--json")
        self.assertEqual(p_missing.returncode, 2)
        self.assertEqual(p_missing.stdout.strip(), "")
        self.assertIn("[ERROR]", p_missing.stderr)


if __name__ == "__main__":
    unittest.main()
