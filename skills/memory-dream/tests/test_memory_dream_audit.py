"""Unit tests for memory_dream_audit.py hard invariants and soft warnings."""

from __future__ import annotations

import contextlib
import io
import json
import pathlib
import sys
import tempfile
import unittest

SCRIPT_DIR = pathlib.Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPT_DIR))

import memory_dream_audit as mda  # noqa: E402


def _write(path: pathlib.Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def _build_minimal_vault(root: pathlib.Path) -> None:
    _write(
        root / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md",
        """---
title: 测试项目状态
tags: [L0]
status: active
layer: L0
project: 20260101测试项目
owner: 张三
lifecycle: active
updated: 2026-12-19
business_fact_as_of: 2026-12-19
---

# 测试项目状态

## 当前状态
- 推进正常。

## 当前待办
- [ ] 提交汇报｜张三｜2026-12-30

## 资料复核记录
- 2026-12-19：依据用户确认更新新进展。
""",
    )
    _write(
        root / "02 Areas/Memory/L0_Closed/L0_20250101已关闭_状态.md",
        """---
title: 已关闭项目状态
owner: 李四
lifecycle: closed
closed_at: 2025-12-01
closure_evidence: 验收单
support_trigger: 无
---

# 已关闭项目状态

## 当前待办
- [x] 已完成验收｜李四｜2025-12-01
""",
    )
    _write(
        root / "02 Areas/Memory/L1/20261219_测试项目_关键决策.md",
        """---
title: 关键决策
project: 20260101测试项目
layer: L1
fact_status: confirmed
evidence_status: verified
validity: current
created: 2026-12-19
---

正文
""",
    )
    _write(
        root / "02 Areas/Memory/L1_CATALOG.md",
        "- [[02 Areas/Memory/L1/20261219_测试项目_关键决策|关键决策]]\n",
    )
    _write(
        root / "02 Areas/Memory/MEMORY_INDEX.md",
        """# 记忆索引
- [[02 Areas/Memory/L0_Active/L0_20260101测试项目_状态|测试项目]]
- [[02 Areas/Memory/L0_Closed/L0_20250101已关闭_状态|已关闭]]
- L1 共 1 张：当前候选 1 张，历史/废弃 0 张。
""",
    )
    _write(
        root / "02 Areas/人脉关系/人物/张三.md",
        """---
title: 张三
tags: [人物]
status: 有效
created: 2026-01-01
updated: 2026-12-19
---

# 张三
""",
    )
    _write(
        root / "02 Areas/人脉关系/人脉关系索引.md",
        "| [[张三]] | — | 测试 |\n",
    )
    (root / "01 Project/20260101测试项目").mkdir(parents=True, exist_ok=True)
    (root / "04 Archives归档/20250101已关闭").mkdir(parents=True, exist_ok=True)


def test_minimal_valid_vault_passes_without_review_due(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    data = mda.run_probe(tmp_path, "2026-12-05", stale_days=30, overlap_threshold=3, skip_radar=True)
    assert mda.collect_guard_failures(data) == {}
    assert mda.collect_guard_warnings(data) == {}


def test_l0_active_missing_owner_fails(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    p.write_text(p.read_text(encoding="utf-8").replace("owner: 张三\n", ""), encoding="utf-8")
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    failures = mda.collect_guard_failures(data)
    assert "l0_active_issues" in failures
    assert failures["l0_active_issues"][0]["missing_frontmatter"] == ["owner"]


def test_l0_active_more_than_3_todos_fails(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    txt = p.read_text(encoding="utf-8").replace(
        "- [ ] 提交汇报｜张三｜2026-12-30",
        "\n".join(
            [
                "- [ ] 任务1｜张三｜2026-12-20",
                "- [ ] 任务2｜张三｜2026-12-21",
                "- [ ] 任务3｜张三｜2026-12-22",
                "- [ ] 任务4｜张三｜2026-12-23",
            ]
        ),
    )
    p.write_text(txt, encoding="utf-8")
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    failures = mda.collect_guard_failures(data)
    assert "l0_active_issues" in failures
    assert failures["l0_active_issues"][0]["open_todos_count"] == 4


def test_l0_closed_with_open_todo_fails(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Closed/L0_20250101已关闭_状态.md"
    p.write_text(p.read_text(encoding="utf-8").replace("- [x] ", "- [ ] "), encoding="utf-8")
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    failures = mda.collect_guard_failures(data)
    assert "l0_closed_issues" in failures
    assert failures["l0_closed_issues"][0]["has_open_todos"] is True


def test_duplicate_active_archive_dir_fails_hard(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    (tmp_path / "01 Project/20250101已关闭").mkdir(parents=True, exist_ok=True)
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    failures = mda.collect_guard_failures(data)
    assert failures["duplicate_active_archive_dirs"] == ["20250101已关闭"]
    assert mda.main(["--root", str(tmp_path), "--guard"]) == 2


def test_broken_wikilink_and_l1_enum_fail(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    idx = tmp_path / "02 Areas/Memory/MEMORY_INDEX.md"
    idx.write_text(idx.read_text(encoding="utf-8") + "- [[不存在的页面]]\n", encoding="utf-8")
    l1 = tmp_path / "02 Areas/Memory/L1/20261219_测试项目_关键决策.md"
    l1.write_text(l1.read_text(encoding="utf-8").replace("validity: current", "validity: bogus"), encoding="utf-8")
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    failures = mda.collect_guard_failures(data)
    assert "broken_wikilinks" in failures
    assert "l1_lint_issues" in failures


def test_oversized_l0_and_current_status_warn_without_failing(tmp_path: pathlib.Path, capsys) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    big_status = "甲" * 2000  # ~6000 UTF-8 bytes (> 5KB)
    p.write_text(p.read_text(encoding="utf-8").replace("推进正常。", big_status), encoding="utf-8")
    rc = mda.main(["--root", str(tmp_path), "--guard", "--json"])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["passed"] is True
    assert len(payload["warnings"]["oversized_l0_active"]) == 1
    assert payload["warnings"]["oversized_l0_active"][0]["current_status_bytes"] > mda.L0_CURRENT_STATUS_MAX_BYTES


def test_no_progress_same_day_fact_refresh_warns_without_failing(tmp_path: pathlib.Path, capsys) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    txt = p.read_text(encoding="utf-8").replace(
        "- 2026-12-19：依据用户确认更新新进展。",
        "- 2026-12-19：依据用户确认，无变动，继续维持暂停。",
    )
    p.write_text(txt, encoding="utf-8")
    rc = mda.main(["--root", str(tmp_path), "--guard", "--json"])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["passed"] is True
    assert len(payload["warnings"]["suspicious_fact_date_refresh"]) == 1
    assert payload["warnings"]["suspicious_fact_date_refresh"][0]["reason"] == "no_progress_marker_on_same_day"


def test_real_progress_same_day_does_not_trigger_refresh_warning(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    assert mda.collect_guard_warnings(data) == {}


def test_build_vault_index_skips_non_knowledge_top_dirs(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    _write(tmp_path / ".agents/skills/ppt-master/icons/icon1.svg", "<svg/>")
    _write(tmp_path / "scratch/temp_note.md", "# temp")
    _write(tmp_path / "projects/mural/slide.svg", "<svg/>")
    all_files, _ = mda.build_vault_index(tmp_path)
    assert not any(f.startswith((".agents/", "scratch/", "projects/")) for f in all_files)
    assert "02 Areas/Memory/MEMORY_INDEX.md" in all_files


def test_overdue_and_non_date_review_due_warn_without_failing(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    p.write_text(
        p.read_text(encoding="utf-8").replace("lifecycle: active\n", "lifecycle: active\nreview_due: 2020-01-01\n"),
        encoding="utf-8",
    )
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    assert mda.collect_guard_failures(data) == {}
    warns = mda.collect_guard_warnings(data)
    assert len(warns["overdue_review_due"]) == 1

    p.write_text(
        p.read_text(encoding="utf-8").replace("review_due: 2020-01-01", "review_due: 待确认"),
        encoding="utf-8",
    )
    data2 = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    warns2 = mda.collect_guard_warnings(data2)
    assert len(warns2["non_date_review_due"]) == 1


def test_missing_cloud_docx_warns_while_missing_md_still_fails(tmp_path: pathlib.Path) -> None:
    _build_minimal_vault(tmp_path)
    p = tmp_path / "02 Areas/Memory/L0_Active/L0_20260101测试项目_状态.md"
    p.write_text(
        p.read_text(encoding="utf-8") + "\n引用外部云盘成品 [[01 Project/20260101测试项目/合同.docx]]。\n",
        encoding="utf-8",
    )
    data = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    assert mda.collect_guard_failures(data) == {}
    warns = mda.collect_guard_warnings(data)
    assert len(warns["missing_external_binary_links"]) == 1

    # Missing .pdf (Git LFS managed) must still fail hard
    p.write_text(
        p.read_text(encoding="utf-8") + "\n引用原件 [[01 Project/20260101测试项目/原件.pdf]]。\n",
        encoding="utf-8",
    )
    data2 = mda.run_probe(tmp_path, "2026-12-05", 30, 3, skip_radar=True)
    assert "broken_wikilinks" in mda.collect_guard_failures(data2)




def test_custom_config_directories_pass_guard(tmp_path: pathlib.Path) -> None:
    cfg_path = tmp_path / "custom_cfg.json"
    cfg = {
        "l0_active_dir": "Memory/Active",
        "l0_closed_dir": "Memory/Closed",
        "l1_dir": "Memory/Facts",
        "l1_catalog": "Memory/FACTS_INDEX.md",
        "memory_index": "Memory/INDEX.md",
        "projects_dir": "Projects",
        "archives_dir": "Archives",
        "raw_dir": "Inbox",
        "contacts_dir": "Contacts",
        "contacts_index": "Contacts/INDEX.md",
        "person_dir": "Contacts/People",
    }
    _write(cfg_path, json.dumps(cfg, ensure_ascii=False))
    _write(
        tmp_path / "Memory/Active/L0_Alpha.md",
        "---\ntitle: Alpha\nowner: Alice\nlifecycle: active\nbusiness_fact_as_of: 2026-12-19\nupdated: 2026-12-19\n---\n\n## 当前状态\n- OK\n\n## 当前待办\n- [ ] Check｜Alice｜2026-12-30\n",
    )
    _write(tmp_path / "Memory/Facts/F1.md", "---\nproject: Alpha\nlayer: L1\nfact_status: confirmed\nevidence_status: verified\nvalidity: current\n---\n")
    _write(tmp_path / "Memory/FACTS_INDEX.md", "- [[Memory/Facts/F1|F1]]\n")
    _write(tmp_path / "Memory/INDEX.md", "- [[Memory/Active/L0_Alpha|Alpha]]\n- L1 共 1 张：当前候选 1 张，历史/废弃 0 张。\n")
    _write(tmp_path / "Contacts/People/Alice.md", "---\ntitle: Alice\ntags: [contact]\nstatus: active\ncreated: 2026-01-01\nupdated: 2026-12-19\n---\n")
    _write(tmp_path / "Contacts/INDEX.md", "| [[Alice]] |\n")
    (tmp_path / "Projects/Alpha").mkdir(parents=True, exist_ok=True)
    (tmp_path / "Archives").mkdir(parents=True, exist_ok=True)
    assert mda.main(["--root", str(tmp_path), "--config", str(cfg_path), "--guard"]) == 0


class _CaptureAdapter:
    def __init__(self, buf: io.StringIO) -> None:
        self._buf = buf

    def readouterr(self):
        class _Out:
            out = self._buf.getvalue()

        return _Out()


class MemoryDreamAuditUnitTests(unittest.TestCase):
    """Standard-library unittest runner wrapping all pytest-style test cases for offline execution."""

    def _run_tmp(self, fn, *, with_capsys: bool = False) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = pathlib.Path(tmp)
            if with_capsys:
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    fn(tmp_path, _CaptureAdapter(buf))
            else:
                fn(tmp_path)

    def test_minimal_valid_vault(self) -> None:
        self._run_tmp(test_minimal_valid_vault_passes_without_review_due)

    def test_missing_owner(self) -> None:
        self._run_tmp(test_l0_active_missing_owner_fails)

    def test_more_than_3_todos(self) -> None:
        self._run_tmp(test_l0_active_more_than_3_todos_fails)

    def test_closed_with_open_todo(self) -> None:
        self._run_tmp(test_l0_closed_with_open_todo_fails)

    def test_duplicate_active_archive(self) -> None:
        self._run_tmp(test_duplicate_active_archive_dir_fails_hard)

    def test_broken_wikilink_and_enum(self) -> None:
        self._run_tmp(test_broken_wikilink_and_l1_enum_fail)

    def test_oversized_l0_warning(self) -> None:
        self._run_tmp(test_oversized_l0_and_current_status_warn_without_failing, with_capsys=True)

    def test_no_progress_refresh_warning(self) -> None:
        self._run_tmp(test_no_progress_same_day_fact_refresh_warns_without_failing, with_capsys=True)

    def test_real_progress_no_warning(self) -> None:
        self._run_tmp(test_real_progress_same_day_does_not_trigger_refresh_warning)

    def test_skip_non_knowledge_dirs(self) -> None:
        self._run_tmp(test_build_vault_index_skips_non_knowledge_top_dirs)

    def test_overdue_and_non_date_review_due(self) -> None:
        self._run_tmp(test_overdue_and_non_date_review_due_warn_without_failing)

    def test_missing_cloud_docx_soft_warn(self) -> None:
        self._run_tmp(test_missing_cloud_docx_warns_while_missing_md_still_fails)

    def test_custom_config_dirs(self) -> None:
        self._run_tmp(test_custom_config_directories_pass_guard)


if __name__ == "__main__":
    unittest.main(verbosity=2)
