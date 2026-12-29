#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Static validation for pm-skills-agent canonical assets."""

from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
REF = ROOT / "reference"
PROJECT_PROFILES = (
    Path(os.environ["PM_PROFILES_DIR"])
    if os.environ.get("PM_PROFILES_DIR")
    else (REF / "project-profiles")
)
EXPECTED = {
    "00-governance/00-01-artifact-governance.md",
    "01-initiating/01-01-handover-charter.md",
    "02-planning/02-01-requirements-scope-traceability.md",
    "02-planning/02-02-project-management-plan-baselines.md",
    "02-planning/02-03-resources-communications-stakeholders.md",
    "02-planning/02-04-risk-management.md",
    "02-planning/02-05-procurement-management.md",
    "03-executing/03-01-project-work-delivery.md",
    "03-executing/03-02-quality-management-control.md",
    "03-executing/03-03-registers-benefits-configuration.md",
    "04-monitoring-controlling/04-01-performance-reporting.md",
    "04-monitoring-controlling/04-02-integrated-change-control.md",
    "05-closing/05-01-acceptance-handover-closure.md",
}
PROJECT_PROFILE_GROUP_FIELDS = {"group_id", "title", "primary_process_group", "artifact_level", "files"}
VALID_PROFILE_PROCESS_GROUPS = {"initiating", "planning", "executing", "monitoring_controlling", "closing"}
FRONTMATTER_FIELDS = ("title:", "tags:", "status:", "created:", "updated:")
FORBIDDEN = {
    "mandatory_evm": r"周报/月报必须包含EVM|周报必须包含SPI/CPI",
    "blanket_three_party_signature": r"经三方签字|三方签章要求",
    "hardcoded_change_authority": r"变更金额\s*\|\s*审批层级|<\s*1万元",
    "hardcoded_compliance": r"必须通过三级测评|系统上线前必须通过等保三级",
    "hardcoded_schedule_buffer": r"预留总工期10%",
    "hardcoded_cost_threshold": r"成本偏差阈值：?±5%",
    "hardcoded_quality_threshold": r"代码覆盖率\s*>\s*80%|响应时间\s*<\s*3秒",
    "charter_legal_claim": r"项目章程.*法定文件|正式授权项目的法定文件",
}
REQUIRED_CONTENT = {
    "00-governance/00-01-artifact-governance.md": ("制定项目章程", "实施采购", "监控项目工作", "结束项目或阶段", "项目根目录", "YYYYMMDD文档具体名称", "cross_process_groups"),
    "01-initiating/01-01-handover-charter.md": ("售前交接单", "项目章程", "启动门检查"),
    "02-planning/02-01-requirements-scope-traceability.md": ("用户需求基线", "系统功能基线", "需求跟踪矩阵"),
    "02-planning/02-02-project-management-plan-baselines.md": ("不得把五大过程组", "范围基准", "进度基准", "成本基准"),
    "02-planning/02-03-resources-communications-stakeholders.md": ("控制资源", "监督沟通", "最小必要原则"),
    "02-planning/02-04-risk-management.md": ("机会策略", "残余风险评价", "风险责任人"),
    "02-planning/02-05-procurement-management.md": ("建设单位政府采购", "承建方采购", "分包", "控制采购"),
    "03-executing/03-01-project-work-delivery.md": ("指导与管理项目工作", "获取、建设和管理团队", "实施风险应对", "管理干系人参与"),
    "03-executing/03-02-quality-management-control.md": ("管理质量", "控制质量", "确认范围", "不符合项和整改闭环"),
    "03-executing/03-03-registers-benefits-configuration.md": ("假设日志", "问题日志", "决策日志", "效益管理", "配置管理"),
    "04-monitoring-controlling/04-01-performance-reporting.md": ("不具备EVM数据条件", "EAC = AC + (BAC - EV)", "会议纪要"),
    "04-monitoring-controlling/04-02-integrated-change-control.md": ("综合影响评估", "模板不得预设金额审批阈值", "基线更新"),
    "05-closing/05-01-acceptance-handover-closure.md": ("阶段收尾", "提前终止", "效益与运营责任移交"),
}


def fail(errors: list[str], message: str) -> None:
    errors.append(message)


def validate_project_profile(profile_dir: Path, errors: list[str], texts: dict[Path, str]) -> None:
    readme = profile_dir / "README.md"
    template_map = profile_dir / "template-map.json"
    templates_dir = profile_dir / "templates"
    if not readme.exists():
        fail(errors, f"missing project profile README: {profile_dir.name}")
    if not template_map.exists():
        fail(errors, f"missing project profile template-map: {profile_dir.name}")
        return
    if not templates_dir.exists():
        fail(errors, f"missing project profile templates directory: {profile_dir.name}")

    try:
        data = json.loads(template_map.read_text(encoding="utf-8"))
    except Exception as exc:
        fail(errors, f"invalid project profile template-map JSON: {exc}")
        return

    profile_id = data.get("profile_id")
    if not profile_id or profile_id != profile_dir.name:
        fail(errors, f"project profile id mismatch: {profile_dir.name}")
    if not data.get("project_name") or not isinstance(data.get("aliases"), list) or not data.get("aliases"):
        fail(errors, f"project profile missing project_name or aliases: {profile_id}")

    groups = data.get("template_groups", [])
    if not groups:
        fail(errors, f"project profile has no template groups: {profile_id}")

    referenced: set[str] = set()
    for group in groups:
        missing_fields = PROJECT_PROFILE_GROUP_FIELDS - set(group)
        if missing_fields:
            fail(errors, f"incomplete project profile group {profile_id}/{group.get('group_id')}: {sorted(missing_fields)}")
        if group.get("primary_process_group") not in VALID_PROFILE_PROCESS_GROUPS:
            fail(errors, f"invalid project profile process group {profile_id}/{group.get('group_id')}")
        for item in group.get("files", []):
            referenced.add(item)
            if not (templates_dir / item).exists():
                fail(errors, f"project profile map references missing template {profile_id}: {item}")

    if templates_dir.exists():
        actual = {p.relative_to(templates_dir).as_posix() for p in templates_dir.rglob("*") if p.is_file()}
        expected_count = data.get("template_count")
        if isinstance(expected_count, int) and len(actual) != expected_count:
            fail(errors, f"project profile template count mismatch {profile_id}: {len(actual)} != {expected_count}")
        if actual - referenced:
            fail(errors, f"project profile templates missing from map {profile_id}: {sorted(actual - referenced)}")
        if referenced - actual:
            fail(errors, f"project profile map entries missing on disk {profile_id}: {sorted(referenced - actual)}")


def main() -> int:
    errors: list[str] = []
    canonical_paths = [
        p for p in REF.rglob("*.md")
        if "project-profiles" not in p.parts and p.name != "project-profiles.example.md"
    ]
    canonical = {p.relative_to(REF).as_posix() for p in canonical_paths}
    if canonical != EXPECTED:
        fail(errors, f"canonical reference set mismatch: missing={sorted(EXPECTED - canonical)}, extra={sorted(canonical - EXPECTED)}")

    texts: dict[Path, str] = {ROOT / "SKILL.md": (ROOT / "SKILL.md").read_text(encoding="utf-8")}
    for path in sorted(canonical_paths):
        text = path.read_text(encoding="utf-8")
        texts[path] = text
        relative = path.relative_to(REF).as_posix()
        if not re.fullmatch(r"\d{2}-[a-z-]+/\d{2}-\d{2}-[a-z0-9-]+\.md", relative):
            fail(errors, f"invalid canonical path: {relative}")
        if relative[:2] != path.name[:2]:
            fail(errors, f"process-group prefix mismatch: {relative}")
        head = "\n".join(text.splitlines()[:12])
        if not text.startswith("---\n") or any(field not in head for field in FRONTMATTER_FIELDS):
            fail(errors, f"incomplete frontmatter: {path.name}")
        for phrase in REQUIRED_CONTENT.get(relative, ()):
            if phrase not in text:
                fail(errors, f"required process content missing in {relative}: {phrase}")

    skill = texts[ROOT / "SKILL.md"]
    for target in re.findall(r"`reference/([0-9]{2}-[a-z-]+/[0-9]{2}-[0-9]{2}-[a-z0-9-]+\.md)`", skill):
        if not (REF / target).exists():
            fail(errors, f"broken SKILL reference: {target}")
    for phrase in ("PM_PROFILES_DIR", "scripts/template_tools.py", "artifact_id", "process_group", "cross_process_groups"):
        if phrase not in skill:
            fail(errors, f"required rule missing in SKILL.md: {phrase}")

    for script_name in ("template_tools.py", "test_skill_usability.py"):
        if not (ROOT / "scripts" / script_name).exists():
            fail(errors, f"{script_name} missing")

    profile_count = 0
    if PROJECT_PROFILES.is_dir():
        for profile_dir in sorted(p for p in PROJECT_PROFILES.iterdir() if p.is_dir()):
            profile_count += 1
            validate_project_profile(profile_dir, errors, texts)

    for path, text in texts.items():
        for name, pattern in FORBIDDEN.items():
            if re.search(pattern, text):
                fail(errors, f"forbidden rule {name} in {path.relative_to(ROOT)}")
        for link in re.findall(r"\[[^\]]+\]\(([^)]+\.md)\)", text):
            if not (path.parent / link).resolve().exists():
                fail(errors, f"broken markdown link in {path.relative_to(ROOT)}: {link}")

    eval_path = ROOT / "evals" / "evals.json"
    evals = json.loads(eval_path.read_text(encoding="utf-8")).get("evals", [])
    if len(evals) < 16:
        fail(errors, f"insufficient eval coverage: {len(evals)} < 16")
    groups = {item.get("process_group") for item in evals}
    required_groups = {"initiating", "planning", "executing", "monitoring_controlling", "closing"}
    if not required_groups.issubset(groups):
        fail(errors, f"missing process-group evals: {sorted(required_groups - groups)}")
    for item in evals:
        if not item.get("prompt") or not item.get("expected_output") or not item.get("assertions"):
            fail(errors, f"incomplete eval item: {item.get('id')}")
    non_trigger_evals = [item for item in evals if item.get("process_group") == "non_trigger"]
    if len(non_trigger_evals) < 6:
        fail(errors, "missing complete non-trigger eval coverage")

    if errors:
        print("[ERROR] FAILED")
        for error in errors:
            print(f"- {error}")
        return 1
    print(f"[INFO] PASS: {len(EXPECTED)} canonical references, {profile_count} external project profile(s), {len(evals)} evals")
    return 0


if __name__ == "__main__":
    sys.exit(main())
