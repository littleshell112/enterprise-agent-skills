#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Read-only local incremental context gatherer for the briefing skill.

Collects in-window updates from:
- 02 Areas/Memory/L0_Active/ (owner, lifecycle, business_fact_as_of, control plane & todos)
- 02 Areas/Memory/L0_Closed/ (items closed within window)
- 02 Areas/Memory/L1/ (valid L1 fact cards within window)
- 01 Project/ (date-prefixed deliverables & optional git-touched files within window)
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

DATE_PREFIX_RE = re.compile(r"^(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])")
ISO_DATE_RE = re.compile(r"(20\d{2})-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])")
INVALID_L1_VALIDITY = {"obsolete", "superseded", "archived", "invalid", "deprecated"}
DELIVERABLE_EXTS = {".md", ".docx", ".pptx", ".xlsx", ".pdf", ".html"}


def parse_date(value: str | None) -> dt.date | None:
    """Parse YYYY-MM-DD or YYYYMMDD date string."""
    if not value:
        return None
    text = value.strip()
    m = ISO_DATE_RE.search(text)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = DATE_PREFIX_RE.match(text)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def parse_frontmatter(text: str) -> tuple[dict[str, Any], str]:
    """Parse lightweight YAML frontmatter without third-party dependencies."""
    normalized = text.lstrip("\ufeff")
    if not normalized.startswith("---"):
        return {}, normalized
    lines = normalized.splitlines()
    if len(lines) < 3 or lines[0].strip() != "---":
        return {}, normalized
    end_idx = -1
    for i in range(1, len(lines)):
        if lines[i].strip() == "---":
            end_idx = i
            break
    if end_idx < 0:
        return {}, normalized

    meta: dict[str, Any] = {}
    for line in lines[1:end_idx]:
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or ":" not in stripped:
            continue
        key, raw_val = stripped.split(":", 1)
        key = key.strip()
        val = raw_val.strip()
        if val.startswith("[") and val.endswith("]"):
            inner = val[1:-1].strip()
            meta[key] = [
                item.strip().strip('"').strip("'")
                for item in inner.split(",")
                if item.strip()
            ]
        else:
            meta[key] = val.strip('"').strip("'")
    body = "\n".join(lines[end_idx + 1 :]).lstrip("\n")
    return meta, body


def extract_section(body: str, heading_keywords: tuple[str, ...], max_chars: int = 900) -> str:
    """Extract markdown section body matching any heading keyword."""
    lines = body.splitlines()
    capturing = False
    captured: list[str] = []
    for line in lines:
        if re.match(r"^##\s+", line):
            if capturing:
                break
            heading_text = line.lstrip("#").strip()
            if any(kw in heading_text for kw in heading_keywords):
                capturing = True
                continue
        elif capturing:
            captured.append(line)
    text = "\n".join(captured).strip()
    if len(text) > max_chars:
        text = text[: max_chars - 1].rstrip() + "…"
    return text


def extract_open_todos(body: str) -> list[str]:
    """Extract open checkbox items from ## 当前待办."""
    sec = extract_section(body, ("当前待办", "待办"), max_chars=2000)
    todos: list[str] = []
    for line in sec.splitlines():
        s = line.strip()
        if s.startswith("- [ ]") or s.startswith("* [ ]"):
            todos.append(s[5:].strip())
    return todos


def _rel(path: Path, root: Path) -> str:
    try:
        return path.relative_to(root).as_posix()
    except ValueError:
        return path.as_posix()


def gather_l0_active(
    root: Path,
    since: dt.date,
    until: dt.date,
    owner: str | None,
    include_on_hold: bool,
    max_excerpt: int = 500,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Scan 02 Areas/Memory/L0_Active/ and classify cards."""
    l0_dir = root / "02 Areas" / "Memory" / "L0_Active"
    if not l0_dir.is_dir():
        print(f"[WARN] L0_Active 目录不存在: {l0_dir}", file=sys.stderr)
        return [], []

    active_items: list[dict[str, Any]] = []
    skipped_on_hold: list[dict[str, Any]] = []

    for path in sorted(l0_dir.glob("*.md")):
        try:
            content = path.read_text(encoding="utf-8")
        except Exception as exc:
            print(f"[WARN] 读取 L0 失败 {path.name}: {exc}", file=sys.stderr)
            continue

        meta, body = parse_frontmatter(content)
        lifecycle = str(meta.get("lifecycle", "")).strip() or "unknown"
        fact_as_of_str = str(meta.get("business_fact_as_of", "")).strip()
        fact_date = parse_date(fact_as_of_str)
        updated_str = str(meta.get("updated", "")).strip()
        owner_str = str(meta.get("owner", "")).strip()
        title = str(meta.get("title", "")).strip() or path.stem
        project = str(meta.get("project", "")).strip() or path.stem

        if lifecycle == "on_hold" and not include_on_hold:
            skipped_on_hold.append({
                "title": title,
                "owner": owner_str,
                "business_fact_as_of": fact_as_of_str or None,
                "path": _rel(path, root),
            })
            continue

        control_plane = extract_section(body, ("管理控制面", "当前状态", "状态总览"), max_chars=max_excerpt)
        todos = extract_open_todos(body)

        owner_match = "none"
        if owner:
            if owner in owner_str:
                owner_match = "frontmatter"
            elif owner in control_plane or any(owner in t for t in todos):
                owner_match = "control_plane_mention"
            else:
                owner_match = "other"

        in_window = bool(fact_date and since <= fact_date <= until)
        active_items.append({
            "title": title,
            "project": project,
            "owner": owner_str or "待确认",
            "owner_match": owner_match,
            "lifecycle": lifecycle,
            "status": str(meta.get("status", "")).strip(),
            "business_fact_as_of": fact_as_of_str or None,
            "updated": updated_str or None,
            "review_due": str(meta.get("review_due", "")).strip() or None,
            "in_window": in_window,
            "path": _rel(path, root),
            "control_plane_excerpt": control_plane,
            "open_todos": todos,
        })

    # Sort: owner_match priority -> in_window -> business_fact_as_of desc
    match_rank = {"frontmatter": 0, "control_plane_mention": 1, "none": 2, "other": 3}
    active_items.sort(
        key=lambda x: (
            match_rank.get(x["owner_match"], 9),
            0 if x["in_window"] else 1,
            -(parse_date(x["business_fact_as_of"]).toordinal() if parse_date(x["business_fact_as_of"]) else 0),
        )
    )
    return active_items, skipped_on_hold


def gather_l0_closed(root: Path, since: dt.date, until: dt.date) -> list[dict[str, Any]]:
    """Collect L0_Closed cards whose closed_at falls inside [since, until]."""
    closed_dir = root / "02 Areas" / "Memory" / "L0_Closed"
    if not closed_dir.is_dir():
        return []
    results: list[dict[str, Any]] = []
    for path in sorted(closed_dir.glob("*.md")):
        try:
            content = path.read_text(encoding="utf-8")
        except Exception:
            continue
        meta, _ = parse_frontmatter(content)
        closed_at_str = str(meta.get("closed_at", "")).strip()
        closed_date = parse_date(closed_at_str) or parse_date(str(meta.get("updated", "")))
        if closed_date and since <= closed_date <= until:
            results.append({
                "title": str(meta.get("title", "")).strip() or path.stem,
                "project": str(meta.get("project", "")).strip() or path.stem,
                "closed_at": closed_at_str or str(meta.get("updated", "")),
                "closure_evidence": str(meta.get("closure_evidence", "")).strip() or None,
                "path": _rel(path, root),
            })
    return results


def gather_l1(root: Path, since: dt.date, until: dt.date, max_items: int) -> list[dict[str, Any]]:
    """Collect valid L1 fact cards within [since, until]."""
    l1_dir = root / "02 Areas" / "Memory" / "L1"
    if not l1_dir.is_dir():
        print(f"[WARN] L1 目录不存在: {l1_dir}", file=sys.stderr)
        return []

    cards: list[dict[str, Any]] = []
    for path in sorted(l1_dir.glob("*.md")):
        if path.name.startswith("L1_CATALOG") or path.name.startswith("_"):
            continue
        try:
            content = path.read_text(encoding="utf-8")
        except Exception as exc:
            print(f"[WARN] 读取 L1 失败 {path.name}: {exc}", file=sys.stderr)
            continue

        meta, body = parse_frontmatter(content)
        validity = str(meta.get("validity", "")).strip().lower()
        if validity in INVALID_L1_VALIDITY:
            continue

        fact_date = (
            parse_date(str(meta.get("business_fact_as_of", "")))
            or parse_date(path.stem)
            or parse_date(str(meta.get("created", "")))
        )
        if not fact_date or not (since <= fact_date <= until):
            continue

        summary = extract_section(body, ("已确认核心事实", "核心事实", "核心结论", "事实"), max_chars=280)
        if not summary:
            lines = [ln.strip() for ln in body.splitlines() if ln.strip() and not ln.startswith("#")]
            summary = " ".join(lines)[:280]

        cards.append({
            "date": fact_date.isoformat(),
            "title": str(meta.get("title", "")).strip() or path.stem,
            "project": str(meta.get("project", "")).strip() or str(meta.get("scope_id", "")).strip(),
            "fact_status": str(meta.get("fact_status", "")).strip() or "unknown",
            "validity": validity or "unknown",
            "path": _rel(path, root),
            "summary_excerpt": summary,
        })

    cards.sort(key=lambda x: x["date"], reverse=True)
    return cards[:max_items]


def gather_project_deliverables(
    root: Path,
    since: dt.date,
    until: dt.date,
    use_git: bool,
) -> list[dict[str, Any]]:
    """Collect date-prefixed deliverables in 01 Project/ within [since, until]."""
    proj_dir = root / "01 Project"
    if not proj_dir.is_dir():
        return []

    seen: dict[str, dict[str, Any]] = {}
    for path in proj_dir.rglob("*"):
        if not path.is_file():
            continue
        if path.suffix.lower() not in DELIVERABLE_EXTS:
            continue
        rel_parts = path.relative_to(proj_dir).parts
        if len(rel_parts) < 2:
            continue  # skip root dashboard file
        if any(part.lower() in {"source", "assets", ".git", "scratch"} for part in rel_parts):
            continue

        file_date = parse_date(path.name)
        if file_date and since <= file_date <= until:
            rel_str = _rel(path, root)
            seen[rel_str] = {
                "date": file_date.isoformat(),
                "project_dir": rel_parts[0],
                "name": path.name,
                "path": rel_str,
                "signal": "filename_date",
            }

    if use_git:
        try:
            cmd = [
                "git",
                "-C",
                str(root),
                "log",
                f"--since={since.isoformat()} 00:00:00",
                f"--until={until.isoformat()} 23:59:59",
                "--name-status",
                "--pretty=format:",
                "--",
                "01 Project",
            ]
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=15)
            if proc.returncode == 0:
                for line in proc.stdout.splitlines():
                    parts = line.strip().split("\t")
                    if len(parts) < 2:
                        continue
                    status_code = parts[0]
                    rel_path = parts[-1].strip('"')
                    if status_code.startswith("D"):
                        continue
                    p = Path(rel_path)
                    if p.suffix.lower() not in DELIVERABLE_EXTS or len(p.parts) < 3:
                        continue
                    if any(seg.lower() in {"source", "assets", "scratch"} for seg in p.parts):
                        continue
                    if rel_path not in seen and (root / rel_path).exists():
                        seen[rel_path] = {
                            "date": "git_in_window",
                            "project_dir": p.parts[1],
                            "name": p.name,
                            "path": rel_path,
                            "signal": f"git_{status_code}",
                        }
        except Exception as exc:
            print(f"[WARN] git log 扫描跳过: {exc}", file=sys.stderr)

    items = list(seen.values())
    items.sort(key=lambda x: (x["date"] == "git_in_window", x["project_dir"], x["name"]))
    return items


def render_markdown(bundle: dict[str, Any]) -> str:
    """Render compact, LLM-friendly Markdown fact bundle."""
    meta = bundle["meta"]
    lines: list[str] = [
        f"# 本地增量事实包（{meta['since']} ~ {meta['until']}）",
        "",
        f"- 统计范围：`{meta['since']}` 至 `{meta['until']}`"
        + (f" | 关注责任人：`{meta['owner']}`" if meta["owner"] else ""),
        f"- 活跃 L0：{meta['counts']['l0_active_in_window']} 张周期内有事实更新 / 共 {meta['counts']['l0_active_total']} 张（已排除 on_hold {meta['counts']['l0_on_hold_skipped']} 张）",
        f"- 周期内关闭 L0：{meta['counts']['l0_closed_in_window']} 张 | 有效 L1：{meta['counts']['l1_in_window']} 张 | 项目交付物：{meta['counts']['deliverables_in_window']} 份",
        "",
        "## 1. 活跃项目 L0 状态卡",
    ]

    for item in bundle["l0_active"]:
        tag_parts = [f"owner={item['owner']}", f"lifecycle={item['lifecycle']}"]
        if item["business_fact_as_of"]:
            tag_parts.append(f"fact_as_of={item['business_fact_as_of']}")
        else:
            tag_parts.append("fact_as_of=缺失")
        if item["in_window"]:
            tag_parts.append("本周期更新")
        if meta["owner"] and item["owner_match"] in ("frontmatter", "control_plane_mention"):
            tag_parts.append(f"匹配:{item['owner_match']}")
        lines.append(f"### {item['title']}（{' | '.join(tag_parts)}）")
        lines.append(f"- 路径：`{item['path']}`")
        if item["in_window"] or item["owner_match"] in ("frontmatter", "control_plane_mention"):
            if item["control_plane_excerpt"]:
                lines.append(f"- 管理控制面摘要：\n{item['control_plane_excerpt']}")
            if item["open_todos"]:
                lines.append("- 当前待办：")
                for td in item["open_todos"]:
                    lines.append(f"  - [ ] {td}")
        else:
            lines.append("- （本周期无事实更新且非主责关注，已折叠正文；需核验时按路径读取）")
        lines.append("")

    if bundle["l0_on_hold_skipped"]:
        skipped_names = "、".join(x["title"] for x in bundle["l0_on_hold_skipped"])
        lines.append(f"> 已自动跳过 `on_hold` 项目（{len(bundle['l0_on_hold_skipped'])} 项）：{skipped_names}")
        lines.append("")

    if bundle["l0_closed_in_window"]:
        lines.append("## 2. 周期内关闭项目（L0_Closed）")
        for c in bundle["l0_closed_in_window"]:
            lines.append(f"- **{c['title']}**（closed_at={c['closed_at']}，`{c['path']}`）")
        lines.append("")

    lines.append("## 3. 周期内有效 L1 事实卡")
    if not bundle["l1_in_window"]:
        lines.append("- 无")
    else:
        for card in bundle["l1_in_window"]:
            lines.append(
                f"- **{card['date']} | {card['title']}**（project={card['project']} | {card['fact_status']}/{card['validity']} | `{card['path']}`）"
            )
            if card["summary_excerpt"]:
                lines.append(f"  > {card['summary_excerpt'].replace(chr(10), ' ')}")
    lines.append("")

    lines.append("## 4. 周期内项目交付物与文档（01 Project/）")
    if not bundle["deliverables_in_window"]:
        lines.append("- 无")
    else:
        for d in bundle["deliverables_in_window"]:
            lines.append(f"- [{d['date']} | {d['signal']}] `{d['path']}`")
    lines.append("")
    return "\n".join(lines)


def main() -> int:
    today = dt.date.today()
    default_root = Path.cwd()

    parser = argparse.ArgumentParser(description="采集本地记忆系统与项目目录中的周期增量事实包（只读）")
    parser.add_argument("--since", help="起始日期 YYYY-MM-DD（默认截止日期前 6 天，即近 7 天）")
    parser.add_argument("--until", default=today.isoformat(), help="截止日期 YYYY-MM-DD（默认今日）")
    parser.add_argument("--owner", help="可选：重点关注责任人姓名（如 张三），用于排序与标注命中层级")
    parser.add_argument("--include-on-hold", action="store_true", help="是否展开 on_hold 项目正文")
    parser.add_argument("--max-l1", type=int, default=25, help="最多输出的 L1 事实卡数量（默认 25）")
    parser.add_argument("--max-excerpt", type=int, default=450, help="单张 L0 管理控制面摘录最大字符数（默认 450）")
    parser.add_argument("--no-git", action="store_true", help="跳过 git log 辅助扫描")
    parser.add_argument("--format", choices=("markdown", "json"), default="markdown", help="输出格式")
    parser.add_argument("--root", type=Path, default=default_root, help="工作区根目录")
    args = parser.parse_args()

    until_date = parse_date(args.until)
    if not until_date:
        print(f"[ERROR] 无效 --until 日期: {args.until}", file=sys.stderr)
        return 1
    since_date = parse_date(args.since) if args.since else (until_date - dt.timedelta(days=6))
    if not since_date:
        print(f"[ERROR] 无效 --since 日期: {args.since}", file=sys.stderr)
        return 1
    if since_date > until_date:
        print(f"[ERROR] --since ({since_date}) 不能晚于 --until ({until_date})", file=sys.stderr)
        return 1

    root = args.root.resolve()
    print(f"[INFO] 扫描工作区 {root}，周期 {since_date} ~ {until_date}", file=sys.stderr)

    l0_active, l0_on_hold = gather_l0_active(
        root, since_date, until_date, args.owner, args.include_on_hold, max_excerpt=args.max_excerpt
    )
    l0_closed = gather_l0_closed(root, since_date, until_date)
    l1_cards = gather_l1(root, since_date, until_date, args.max_l1)
    deliverables = gather_project_deliverables(root, since_date, until_date, use_git=not args.no_git)

    bundle = {
        "meta": {
            "since": since_date.isoformat(),
            "until": until_date.isoformat(),
            "owner": args.owner,
            "counts": {
                "l0_active_total": len(l0_active),
                "l0_active_in_window": sum(1 for x in l0_active if x["in_window"]),
                "l0_on_hold_skipped": len(l0_on_hold),
                "l0_closed_in_window": len(l0_closed),
                "l1_in_window": len(l1_cards),
                "deliverables_in_window": len(deliverables),
            },
        },
        "l0_active": l0_active,
        "l0_on_hold_skipped": l0_on_hold,
        "l0_closed_in_window": l0_closed,
        "l1_in_window": l1_cards,
        "deliverables_in_window": deliverables,
    }

    if args.format == "json":
        print(json.dumps(bundle, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(bundle))
    return 0


if __name__ == "__main__":
    sys.exit(main())
