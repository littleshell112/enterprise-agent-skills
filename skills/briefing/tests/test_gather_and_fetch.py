#!/usr/bin/env python3
"""Offline unit tests for gather_local.py and fetch_dingtalk_weekly.py."""

from __future__ import annotations

import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import fetch_dingtalk_weekly as fdw  # noqa: E402
import gather_local as gl  # noqa: E402


class TestGatherLocal(unittest.TestCase):
    def test_gather_local_filters_window_owner_and_validity(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            l0_active = root / "02 Areas" / "Memory" / "L0_Active"
            l0_closed = root / "02 Areas" / "Memory" / "L0_Closed"
            l1_dir = root / "02 Areas" / "Memory" / "L1"
            proj_a = root / "01 Project" / "20260101测试项目A"
            proj_src = proj_a / "source"
            for d in (l0_active, l0_closed, l1_dir, proj_a, proj_src):
                d.mkdir(parents=True, exist_ok=True)

            (l0_active / "L0_A.md").write_text(
                "---\ntitle: 项目A状态\nowner: 张三\nlifecycle: active\nbusiness_fact_as_of: 2026-12-10\n---\n\n"
                "## 管理控制面\n- 阶段：推进中\n\n## 当前待办\n- [ ] 完成验收｜张三｜2026-12-15\n",
                encoding="utf-8",
            )
            (l0_active / "L0_B.md").write_text(
                "---\ntitle: 项目B状态\nowner: 同事甲\nlifecycle: active\nbusiness_fact_as_of: 2026-12-11\n---\n\n"
                "## 管理控制面\n- 阶段：张三统筹把关\n",
                encoding="utf-8",
            )
            (l0_active / "L0_Hold.md").write_text(
                "---\ntitle: 暂停项目\nowner: 张三\nlifecycle: on_hold\nbusiness_fact_as_of: 2026-12-10\n---\n",
                encoding="utf-8",
            )
            (l0_closed / "L0_Done.md").write_text(
                "---\ntitle: 已关项目\nclosed_at: 2026-12-09\n---\n",
                encoding="utf-8",
            )
            (l1_dir / "20261210_有效事实.md").write_text(
                "---\ntitle: 有效事实\nproject: 20260101测试项目A\nfact_status: confirmed\nvalidity: current\n---\n\n"
                "## 已确认核心事实\n1. 首付款到账。\n",
                encoding="utf-8",
            )
            (l1_dir / "20261210_作废事实.md").write_text(
                "---\ntitle: 作废事实\nvalidity: superseded\n---\n",
                encoding="utf-8",
            )
            (l1_dir / "20261101_过期事实.md").write_text(
                "---\ntitle: 过期事实\nvalidity: current\n---\n",
                encoding="utf-8",
            )
            (proj_a / "20261211方案终稿.docx").write_bytes(b"mock")
            (proj_src / "20261211外部原件.pdf").write_bytes(b"mock")

            since, until = dt.date(2026, 12, 7), dt.date(2026, 12, 13)
            active, skipped = gl.gather_l0_active(root, since, until, owner="张三", include_on_hold=False)
            self.assertEqual(len(active), 2)
            self.assertEqual(active[0]["title"], "项目A状态")
            self.assertEqual(active[0]["owner_match"], "frontmatter")
            self.assertEqual(active[0]["open_todos"], ["完成验收｜张三｜2026-12-15"])
            self.assertEqual(active[1]["owner_match"], "control_plane_mention")
            self.assertEqual(len(skipped), 1)
            self.assertEqual(skipped[0]["title"], "暂停项目")

            closed = gl.gather_l0_closed(root, since, until)
            self.assertEqual([c["title"] for c in closed], ["已关项目"])

            l1_cards = gl.gather_l1(root, since, until, max_items=10)
            self.assertEqual([c["title"] for c in l1_cards], ["有效事实"])

            delivs = gl.gather_project_deliverables(root, since, until, use_git=False)
            self.assertEqual([d["name"] for d in delivs], ["20261211方案终稿.docx"])


class TestFetchDingtalkWeeklyHelpers(unittest.TestCase):
    def test_parse_date_and_richtext_and_owner_header(self) -> None:
        self.assertEqual(fdw.parse_date_value("2026-12-11T00:00:00+08:00"), dt.date(2026, 12, 11))
        self.assertEqual(fdw.parse_date_value(1765411200000), dt.date(2025, 12, 11))
        self.assertIsNone(fdw.parse_date_value(None))

        self.assertEqual(fdw.extract_richtext({"markdown": "  完成联调  "}), "完成联调")
        self.assertEqual(fdw.extract_richtext(["a", {"text": "b"}]), "a\nb")

        summary = "【责任人】\n李四\n\n【本周工作】\n1、联调"
        self.assertEqual(fdw.extract_owner_name_from_summary(summary), "李四")

    def test_render_markdown_includes_gaps_and_missing_roster(self) -> None:
        pack = {
            "status": "success",
            "meta": {
                "baseName": "项目管理示例",
                "baseId": "b1",
                "since": "2026-12-07",
                "until": "2026-12-13",
                "filterUserId": None,
                "filterPersonName": None,
                "scannedWeeklyRecords": 10,
                "inWindowRecordCount": 1,
                "distinctOwnerCount": 1,
                "owners": [{"userId": "u1", "name": "李四"}],
                "knownRosterSize": 2,
                "missingRosterOwners": [{"userId": "u2", "name": "王五"}],
                "gaps": {
                    "missingDateRecordCount": 0,
                    "missingOwnerRecordIds": [],
                    "allEmptyRecords": [],
                    "partialEmptyWarnings": ["2026-12-11 李四 缺少下周计划"],
                },
            },
            "records": [{
                "recordId": "r1",
                "date": "2026-12-11",
                "ownerUserIds": ["u1"],
                "ownerNames": ["李四"],
                "thisWeek": "完成联调",
                "nextWeek": "",
                "coordination": "无",
            }],
            "aiSummaries": [],
        }
        md = fdw.render_markdown(pack)
        self.assertIn("王五", md)
        self.assertIn("缺少下周计划", md)
        self.assertIn("完成联调", md)
        self.assertNotIn("部门周报AI汇总", md)


if __name__ == "__main__":
    unittest.main()
