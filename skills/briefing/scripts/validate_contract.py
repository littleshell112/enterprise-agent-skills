#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Validate briefing report-contract fixtures or a single Markdown report."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


LEGACY_HEADINGS = (
    "一、上周关键进展",
    "二、本周重点安排",
    "三、重点项目情况",
    "四、当前风险和卡点",
)
PERSONAL_LABELS = ("【本周工作】", "【下周计划】", "【需协调解决的问题】")
PERFORMANCE_LABELS = (
    "【工作结果】",
    "【工作效率】",
    "【工作态度】",
    "【团队协作与沟通】",
    "【个人成长】",
    "【加减分项】",
)
EMPTY_PLACEHOLDERS = {"无", "暂无", "无。", "暂无。"}
RETIRED_BOSS_HEADINGS = (
    "一、本周重点工作",
    "二、项目进展情况",
    "三、需协调解决的问题",
    "四、下周工作计划",
    "项目进展情况：",
    "项目进展情况",
)


def _positions(text: str, values: tuple[str, ...]) -> list[int]:
    return [text.find(value) for value in values]


def _validate_unique_sections(
    text: str,
    values: tuple[str, ...],
    section_name: str,
) -> list[str]:
    errors: list[str] = []
    for value in values:
        count = text.count(value)
        if count != 1:
            errors.append(f"{section_name} marker must appear exactly once: {value}; found {count}")
    return errors


def _validate_numbered_item_lines(text: str) -> list[str]:
    for match in re.finditer(r"\d+、", text):
        line_start = text.rfind("\n", 0, match.start()) + 1
        if text[line_start:match.start()].strip():
            return ["contains a numbered item that does not start on a new line"]
    return []


def _validate_nonempty_sections(text: str, values: tuple[str, ...]) -> list[str]:
    errors: list[str] = []
    positions = _positions(text, values)
    if any(position < 0 for position in positions):
        return errors
    for index, value in enumerate(values):
        start = positions[index] + len(value)
        end = positions[index + 1] if index + 1 < len(values) else len(text)
        if not text[start:end].strip():
            errors.append(f"section has no content: {value}")
    return errors


def validate_report(
    text: str,
    report_type: str,
    required_phrases: list[str] | None = None,
    team_title: str | None = None,
) -> list[str]:
    """Return contract violations for a report body."""
    errors: list[str] = []
    for heading in LEGACY_HEADINGS:
        if heading in text:
            errors.append(f"contains retired heading: {heading}")
    if re.search(r"(?m)^\s*\|", text):
        errors.append("contains a Markdown table")
    errors.extend(_validate_numbered_item_lines(text))

    if report_type == "weekly_internal":
        normalized = text.lstrip("\ufeff")
        if not normalized.startswith("个人周报格式：\n"):
            errors.append("missing personal report heading")
        if "【责任人】" in text:
            errors.append("contains retired personal owner label: 【责任人】")
        errors.extend(_validate_unique_sections(text, PERSONAL_LABELS, "personal-report"))
        positions = _positions(text, PERSONAL_LABELS)
        if any(position < 0 for position in positions):
            errors.append("missing one or more personal-report labels")
        elif positions != sorted(positions):
            errors.append("personal-report labels are out of order")
        heading_position = text.find("个人周报格式：")
        if heading_position >= 0:
            heading_end = heading_position + len("个人周报格式：")
            first_label = min((position for position in positions if position >= 0), default=-1)
            if first_label <= heading_end or not text[heading_end:first_label].strip():
                errors.append("missing separately listed owner name")
        errors.extend(_validate_nonempty_sections(text, PERSONAL_LABELS))
    elif report_type == "weekly_boss":
        normalized = text.lstrip("\ufeff").strip()
        first_line = normalized.splitlines()[0].strip() if normalized else ""
        allowed_titles = [re.escape(team_title.strip())] if team_title and team_title.strip() else ["团队汇报", "售前交付", "售前交付部", "项目交付", "项目交付部"]
        title_match = bool(re.match(r"^(?:#{1,6}\s*)?(?:" + "|".join(allowed_titles) + r")(?:本周工作汇总)?\s*$", first_line))
        if not title_match:
            errors.append("missing department weekly-report title (### 售前交付)")
        for heading in RETIRED_BOSS_HEADINGS:
            if heading in text:
                errors.append(f"contains retired boss-report heading: {heading}")

        if "当前状态：" in text:
            errors.append("report contains retired field: 当前状态：")

        last_week_match = re.search(r"(?m)^\s*(?:[\*\-]\s*)?\*{0,2}上周[：:]\*{0,2}\s*$", text)
        next_week_match = re.search(r"(?m)^\s*(?:[\*\-]\s*)?\*{0,2}本周(?:[/\\]月)?待办[：:]\*{0,2}\s*$", text)

        if not last_week_match:
            errors.append("missing '上周：' section")
        if not next_week_match:
            errors.append("missing '本周/月待办：' section")

        if last_week_match and next_week_match:
            pos_last = last_week_match.start()
            pos_next = next_week_match.start()
            if pos_last > pos_next:
                errors.append("'上周：' must appear before '本周/月待办：'")

            categories_last = re.findall(r"(?m)^\s{2,4}[\*\-]\s+\*\*[^\*\n]+[：:]\*\*\s*$", text[pos_last:pos_next])
            categories_next = re.findall(r"(?m)^\s{2,4}[\*\-]\s+\*\*[^\*\n]+[：:]\*\*\s*$", text[pos_next:])
            flat_items_next = re.findall(r"(?m)^\s{2,4}[\*\-]\s+\*\*[^\*\n]+\*\*[：:]\s*\S+", text[pos_next:])
            if len(categories_last) == 0:
                errors.append("'上周：' section missing categories (项目/工作分类)")
            if len(categories_next) == 0 and len(flat_items_next) == 0:
                errors.append("'本周/月待办：' section missing categories or bullet items (项目/工作分类或待办事项)")
    elif report_type == "performance_review":
        normalized = text.lstrip("\ufeff")
        if not normalized.startswith("个人绩效考核表：\n"):
            errors.append("missing performance review heading (个人绩效考核表：)")
        if not re.search(r"(?m)^考核月份[：:]\s*\S+", normalized):
            errors.append("missing performance review month (考核月份：)")
        score_match = re.search(r"(?m)^建议自评分数[：:]\s*([1-5])(?:\s*分)?\b", normalized)
        if not score_match:
            errors.append("missing valid suggested self-rating score (建议自评分数：1-5分)")
        errors.extend(_validate_unique_sections(text, PERFORMANCE_LABELS, "performance-review"))
        positions = _positions(text, PERFORMANCE_LABELS)
        if any(position < 0 for position in positions):
            errors.append("missing one or more performance-review labels")
        elif positions != sorted(positions):
            errors.append("performance-review labels are out of order")
        errors.extend(_validate_nonempty_sections(text, PERFORMANCE_LABELS))

        if score_match and all(position >= 0 for position in positions) and positions == sorted(positions):
            score = int(score_match.group(1))
            sections: dict[str, str] = {}
            for index, label in enumerate(PERFORMANCE_LABELS):
                start = positions[index] + len(label)
                end = positions[index + 1] if index + 1 < len(PERFORMANCE_LABELS) else len(text)
                sections[label] = text[start:end].strip()
            if score in (1, 5) and sections["【加减分项】"] in EMPTY_PLACEHOLDERS:
                errors.append("score 1 or 5 requires specific case examples in 【加减分项】")
            if score in (1, 2, 4, 5):
                core_nonempty = [
                    label for label in PERFORMANCE_LABELS[:5]
                    if sections[label] not in EMPTY_PLACEHOLDERS
                ]
                if len(core_nonempty) < 5:
                    errors.append("score 1, 2, 4, or 5 requires substantive commentary in all five core dimensions")
    else:
        errors.append(f"unsupported report type: {report_type}")

    for phrase in required_phrases or []:
        if phrase not in text:
            errors.append(f"missing required fallback phrase: {phrase}")
    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate briefing report-contract fixtures.")
    default_fixtures = Path(__file__).resolve().parents[1] / "tests" / "contract-fixtures.json"
    parser.add_argument("--fixtures", type=Path, default=default_fixtures)
    source_group = parser.add_mutually_exclusive_group()
    source_group.add_argument("--input", type=Path, help="Validate one UTF-8 report file instead of fixtures.")
    source_group.add_argument("--stdin", action="store_true", help="Validate UTF-8 report text from standard input.")
    parser.add_argument("--report-type", choices=("weekly_internal", "weekly_boss", "performance_review"))
    parser.add_argument("--team-title", default=None, help="Optional expected team heading for weekly_boss.")
    args = parser.parse_args()

    if args.input or args.stdin:
        if not args.report_type:
            parser.error("--report-type is required with --input or --stdin")
        text = args.input.read_text(encoding="utf-8") if args.input else sys.stdin.read()
        errors = validate_report(text, args.report_type, team_title=args.team_title)
        for error in errors:
            print(f"[ERROR] {error}")
        if errors:
            return 1
        print("[INFO] Report contract passed")
        return 0

    fixture_data = json.loads(args.fixtures.read_text(encoding="utf-8"))
    failures = 0
    for fixture in fixture_data["fixtures"]:
        errors = validate_report(
            fixture["text"],
            fixture["report_type"],
            fixture.get("required_phrases"),
        )
        passed = not errors
        expected = fixture["valid"]
        if passed == expected:
            print(f"[INFO] {fixture['id']}: passed")
        else:
            failures += 1
            detail = "; ".join(errors) if errors else "unexpectedly passed"
            print(f"[ERROR] {fixture['id']}: expected valid={expected}; {detail}")
    if failures:
        print(f"[ERROR] {failures} fixture(s) failed")
        return 1
    print("[INFO] All briefing contract fixtures passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
