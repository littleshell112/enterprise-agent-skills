#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Read-only health & change probe for local Markdown memory and contacts.

Design principles:
  1. Strictly READ-ONLY: never modifies, creates, or deletes any workspace file.
  2. Schema-only checks: zero hardcoded project names, team names, or prose regexes,
     so evolving table columns or index wording will not break this probe.
  3. Git-first change radar: uses `git log` + `git status` to locate truly changed
     files since `--since`, falling back to file mtime only if Git is unavailable.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import pathlib
import re
import subprocess
import sys
from collections import Counter, defaultdict
from typing import Any


IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".ico"}
# Binary deliverables intentionally ignored by Git and synced via external cloud drive (e.g. external cloud drive).
# Missing local copies produce soft warnings instead of hard cross-machine guard failures.
EXTERNAL_CLOUD_EXTS = {".docx", ".pptx", ".mp4", ".mp3"}
PERSON_EXPECTED_KEYS = {"title", "tags", "status", "created", "updated"}
L1_REQUIRED_KEYS = ("fact_status", "evidence_status", "validity", "layer")
L1_VALID_VALIDITY = {"current", "superseded", "historical", "deprecated"}
L0_ACTIVE_REQUIRED_KEYS = ("owner", "lifecycle")
L0_ACTIVE_FORBIDDEN_LIFECYCLES = {"closed", "archived"}
L0_CLOSED_REQUIRED_KEYS = ("closed_at", "closure_evidence", "support_trigger")
L0_ACTIVE_MAX_BYTES = 15 * 1024
L0_CURRENT_STATUS_MAX_BYTES = 5 * 1024
NO_PROGRESS_MARKER_RE = re.compile(r"无新进展|无变动|继续维持暂停|暂无新进展")
DEFAULT_CONFIG: dict[str, Any] = {
    "l0_active_dir": "02 Areas/Memory/L0_Active",
    "l0_closed_dir": "02 Areas/Memory/L0_Closed",
    "l1_dir": "02 Areas/Memory/L1",
    "l1_catalog": "02 Areas/Memory/L1_CATALOG.md",
    "memory_index": "02 Areas/Memory/MEMORY_INDEX.md",
    "projects_dir": "01 Project",
    "archives_dir": "04 Archives归档",
    "raw_dir": "05 Raw",
    "contacts_dir": "02 Areas/人脉关系",
    "contacts_index": "02 Areas/人脉关系/人脉关系索引.md",
    "person_dir": "02 Areas/人脉关系/人物",
    "external_cloud_exts": sorted(EXTERNAL_CLOUD_EXTS),
    "l0_active_max_bytes": L0_ACTIVE_MAX_BYTES,
    "l0_current_status_max_bytes": L0_CURRENT_STATUS_MAX_BYTES,
}
VAULT_SKIP_TOP_DIRS = frozenset(
    {
        ".git",
        ".agents",
        ".obsidian",
        ".vscode",
        ".idea",
        "scratch",
        "projects",
        "outputs",
    }
)


def load_config(config_path: pathlib.Path | None) -> dict[str, Any]:
    cfg = dict(DEFAULT_CONFIG)
    if config_path is None:
        return cfg
    user_cfg = json.loads(config_path.read_text(encoding="utf-8"))
    if not isinstance(user_cfg, dict):
        raise ValueError("config JSON must be an object")
    cfg.update(user_cfg)
    return cfg
VAULT_SKIP_ANY_DIRS = frozenset({".git", "__pycache__", "node_modules", ".venv"})


def log_info(msg: str) -> None:
    print(f"[INFO] {msg}", file=sys.stderr)


def log_warn(msg: str) -> None:
    print(f"[WARN] {msg}", file=sys.stderr)


def log_error(msg: str) -> None:
    print(f"[ERROR] {msg}", file=sys.stderr)


def parse_frontmatter(text: str) -> dict[str, str]:
    if not text.startswith("---"):
        return {}
    parts = text.split("---", 2)
    if len(parts) < 3:
        return {}
    fm: dict[str, str] = {}
    for line in parts[1].strip().splitlines():
        if ":" in line and not line.startswith((" ", "\t")):
            key, val = line.split(":", 1)
            fm[key.strip()] = val.strip()
    return fm


def _is_reparse_or_symlink(path: pathlib.Path) -> bool:
    try:
        if path.is_symlink():
            return True
        if hasattr(path, "is_junction") and path.is_junction():
            return True
        st = path.lstat()
        return bool(getattr(st, "st_file_attributes", 0) & 0x400)
    except OSError:
        return False


def build_vault_index(root: pathlib.Path) -> tuple[set[str], dict[str, list[str]]]:
    all_files_rel: set[str] = set()
    basename_map: dict[str, list[str]] = defaultdict(list)
    root_resolved = root.resolve()
    for dirpath, dirnames, filenames in os.walk(root_resolved, followlinks=False):
        cur = pathlib.Path(dirpath)
        is_root = cur == root_resolved
        pruned: list[str] = []
        for d in dirnames:
            if d in VAULT_SKIP_ANY_DIRS or (is_root and d in VAULT_SKIP_TOP_DIRS):
                continue
            if _is_reparse_or_symlink(cur / d):
                continue
            pruned.append(d)
        dirnames[:] = pruned
        for fname in filenames:
            path = cur / fname
            rel = path.relative_to(root_resolved).as_posix()
            all_files_rel.add(rel)
            basename_map[fname].append(rel)
            if path.suffix.lower() == ".md":
                basename_map[path.stem].append(rel)
    return all_files_rel, basename_map


def check_wikilinks(
    root: pathlib.Path,
    text: str,
    all_files_rel: set[str],
    basename_map: dict[str, list[str]],
) -> list[dict[str, Any]]:
    clean = re.sub(r"```.*?```", "", text, flags=re.S)
    broken: list[dict[str, Any]] = []
    seen: set[str] = set()
    for match in re.finditer(r"\[\[([^\]|#\n]+)", clean):
        target = match.group(1).strip().rstrip("\\")
        if not target or target in seen:
            continue
        if "/" in target:
            if (
                target in all_files_rel
                or f"{target}.md" in all_files_rel
                or (root / target).is_dir()
            ):
                continue
            leaf = pathlib.PurePosixPath(target).name
            stem = pathlib.PurePosixPath(target).stem
            candidates = basename_map.get(leaf) or basename_map.get(stem) or []
            broken.append({"target": target, "candidates": sorted(set(candidates))[:5]})
            seen.add(target)
        else:
            if target in basename_map or f"{target}.md" in basename_map:
                continue
            broken.append({"target": target, "candidates": []})
            seen.add(target)
    return broken


def collect_changed_files(root: pathlib.Path, since_date: str, cfg: dict[str, Any] | None = None) -> tuple[str, list[pathlib.Path]]:
    """Return (source_mode, list of existing changed non-image files under projects & raw dirs)."""
    c = cfg or DEFAULT_CONFIG
    proj_name, raw_name = c["projects_dir"], c["raw_dir"]
    changed_rels: set[str] = set()
    git_ok = False
    try:
        log_proc = subprocess.run(
            [
                "git",
                "-c",
                "core.quotepath=false",
                "log",
                f"--since={since_date}",
                "--name-only",
                "--pretty=format:",
                "--",
                proj_name,
                raw_name,
            ],
            cwd=root,
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=10,
            check=False,
        )
        status_proc = subprocess.run(
            [
                "git",
                "-c",
                "core.quotepath=false",
                "status",
                "--porcelain",
                "-uall",
                "--",
                proj_name,
                raw_name,
            ],
            cwd=root,
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=10,
            check=False,
        )
        if log_proc.returncode == 0 and status_proc.returncode == 0:
            git_ok = True
            for ln in log_proc.stdout.splitlines():
                rel = ln.strip().strip('"')
                if rel:
                    changed_rels.add(rel)
            for ln in status_proc.stdout.splitlines():
                if len(ln) > 3:
                    raw_path = ln[3:].strip()
                    if " -> " in raw_path:
                        raw_path = raw_path.split(" -> ", 1)[1].strip()
                    changed_rels.add(raw_path.strip('"'))
    except Exception as exc:  # noqa: BLE001
        log_warn(f"Git radar unavailable, falling back to mtime: {exc}")

    results: list[pathlib.Path] = []
    if git_ok:
        for rel in sorted(changed_rels):
            p = root / rel
            if p.is_file() and p.suffix.lower() not in IMAGE_EXTS:
                results.append(p)
        return "git", results

    cutoff = dt.datetime.strptime(since_date, "%Y-%m-%d")
    for folder_name in (proj_name, raw_name):
        base = root / folder_name
        if not base.exists():
            continue
        for p in base.rglob("*"):
            if p.is_file() and p.suffix.lower() not in IMAGE_EXTS:
                if dt.datetime.fromtimestamp(p.stat().st_mtime) >= cutoff:
                    results.append(p)
    return "mtime_fallback", results


def run_probe(
    root: pathlib.Path,
    since_date: str,
    stale_days: int,
    overlap_threshold: int,
    brain_dir: pathlib.Path | None = None,
    skip_radar: bool = False,
    config: dict[str, Any] | None = None,
) -> dict[str, Any]:
    cfg = config or DEFAULT_CONFIG
    ext_cloud_exts = set(cfg.get("external_cloud_exts", EXTERNAL_CLOUD_EXTS))
    l0_max_bytes = int(cfg.get("l0_active_max_bytes", L0_ACTIVE_MAX_BYTES))
    status_max_bytes = int(cfg.get("l0_current_status_max_bytes", L0_CURRENT_STATUS_MAX_BYTES))
    today_dt = dt.date.today()
    today = today_dt.isoformat()
    stale_cutoff = (today_dt - dt.timedelta(days=stale_days)).isoformat()

    log_info(f"Running read-only memory probe (root={root}, since={since_date})...")
    all_files_rel, basename_map = build_vault_index(root)

    # 1. Scan L0_Active
    l0_active_dir = root / cfg["l0_active_dir"]
    active_projects: dict[str, dict[str, str]] = {}
    l0_active_issues: list[dict[str, Any]] = []
    stale_l0_candidates: list[dict[str, str]] = []
    oversized_l0_active: list[dict[str, Any]] = []
    suspicious_fact_date_refresh: list[dict[str, str]] = []
    overdue_review_due: list[dict[str, str]] = []
    non_date_review_due: list[dict[str, str]] = []

    if l0_active_dir.exists():
        for path in sorted(l0_active_dir.glob("*.md")):
            raw_bytes = path.read_bytes()
            txt = raw_bytes.decode("utf-8")
            fm = parse_frontmatter(txt)
            proj = fm.get("project") or fm.get("scope_id") or path.stem
            info = {
                "file": path.name,
                "stem": path.stem,
                "lifecycle": fm.get("lifecycle", ""),
                "updated": fm.get("updated", ""),
                "business_fact_as_of": fm.get("business_fact_as_of", ""),
                "review_due": fm.get("review_due", ""),
            }
            active_projects[proj] = info

            missing_req = [k for k in L0_ACTIVE_REQUIRED_KEYS if not fm.get(k)]
            bad_lifecycle = info["lifecycle"] in L0_ACTIVE_FORBIDDEN_LIFECYCLES
            m_todo = re.search(r"^## 当前待办\s*$(.*?)(?=^## |\Z)", txt, flags=re.M | re.S)
            open_todos = re.findall(r"^- \[ \].+$", m_todo.group(1), flags=re.M) if m_todo else []
            bad_todo_format = [t for t in open_todos if t.count("｜") < 2 and t.count("|") < 2]

            if missing_req or len(open_todos) > 3 or bad_lifecycle or bad_todo_format:
                issue: dict[str, Any] = {
                    "file": path.name,
                    "missing_frontmatter": missing_req,
                    "open_todos_count": len(open_todos),
                }
                if bad_lifecycle:
                    issue["forbidden_lifecycle"] = info["lifecycle"]
                if bad_todo_format:
                    issue["malformed_todos"] = bad_todo_format
                l0_active_issues.append(issue)

            file_size = len(raw_bytes)
            m_status = re.search(r"^## 当前状态\s*$(.*?)(?=^## |\Z)", txt, flags=re.M | re.S)
            status_size = len(m_status.group(1).encode("utf-8")) if m_status else 0
            if file_size > l0_max_bytes or status_size > status_max_bytes:
                oversized_l0_active.append(
                    {
                        "file": path.name,
                        "file_bytes": file_size,
                        "current_status_bytes": status_size,
                    }
                )

            fact_val = info["business_fact_as_of"]
            upd_val = info["updated"]
            if fact_val and upd_val and fact_val == upd_val and re.match(r"^\d{4}-\d{2}-\d{2}$", fact_val):
                m_rev = re.search(r"^## 资料复核记录\s*$(.*?)(?=^## |\Z)", txt, flags=re.M | re.S)
                if m_rev:
                    same_day_lines = [
                        ln
                        for ln in m_rev.group(1).splitlines()
                        if re.match(rf"^-\s*{re.escape(fact_val)}\b", ln.strip())
                    ]
                    if any(NO_PROGRESS_MARKER_RE.search(ln) for ln in same_day_lines):
                        suspicious_fact_date_refresh.append(
                            {
                                "file": path.name,
                                "business_fact_as_of": fact_val,
                                "reason": "no_progress_marker_on_same_day",
                            }
                        )

            due_val = info["review_due"]
            if due_val:
                if re.match(r"^\d{4}-\d{2}-\d{2}$", due_val):
                    if due_val < today:
                        overdue_review_due.append(
                            {"file": path.name, "project": proj, "review_due": due_val}
                        )
                else:
                    non_date_review_due.append(
                        {"file": path.name, "project": proj, "review_due": due_val}
                    )

            fact_dt = info["business_fact_as_of"] or info["updated"]
            if (
                info["lifecycle"] == "active"
                and fm.get("scope_type", "project") == "project"
                and fact_dt
                and re.match(r"^\d{4}-\d{2}-\d{2}$", fact_dt)
                and fact_dt <= stale_cutoff
            ):
                stale_l0_candidates.append(
                    {
                        "file": path.name,
                        "project": proj,
                        "fact_as_of": fact_dt,
                        "review_due": info["review_due"],
                    }
                )

    # 2. Scan L0_Closed & 04 Archives归档 (to identify known closed/archived projects)
    known_closed_projects: set[str] = set()
    l0_closed_files: list[dict[str, str]] = []
    l0_closed_issues: list[dict[str, Any]] = []
    l0_closed_dir = root / cfg["l0_closed_dir"]
    if l0_closed_dir.exists():
        for path in sorted(l0_closed_dir.glob("*.md")):
            txt = path.read_text(encoding="utf-8")
            fm = parse_frontmatter(txt)
            proj = fm.get("project") or fm.get("scope_id") or path.stem
            known_closed_projects.add(proj)
            l0_closed_files.append({"file": path.name, "stem": path.stem})
            missing_req = [k for k in L0_CLOSED_REQUIRED_KEYS if not fm.get(k)]
            m_todo = re.search(r"^## 当前待办\s*$(.*?)(?=^## |\Z)", txt, flags=re.M | re.S)
            has_open = bool(m_todo and re.findall(r"^- \[ \].+$", m_todo.group(1), flags=re.M))
            if missing_req or has_open:
                l0_closed_issues.append(
                    {
                        "file": path.name,
                        "missing_frontmatter": missing_req,
                        "has_open_todos": has_open,
                    }
                )

    archives_dir = root / cfg["archives_dir"]
    archived_dir_names: set[str] = set()
    if archives_dir.exists():
        for path in sorted(archives_dir.iterdir()):
            if path.is_dir():
                known_closed_projects.add(path.name)
                archived_dir_names.add(path.name)

    projects_dir = root / cfg["projects_dir"]
    active_dir_names: set[str] = set()
    if projects_dir.exists():
        for path in sorted(projects_dir.iterdir()):
            if path.is_dir():
                active_dir_names.add(path.name)
    duplicate_active_archive_dirs = sorted(active_dir_names & archived_dir_names)

    # 3. Scan L1 cards
    l1_dir = root / cfg["l1_dir"]
    cat_path = root / cfg["l1_catalog"]
    cat_txt = cat_path.read_text(encoding="utf-8") if cat_path.exists() else None

    val_counter: Counter[str] = Counter()
    by_proj_current: dict[str, list[dict[str, str]]] = defaultdict(list)
    l1_lint_issues: list[dict[str, Any]] = []

    if l1_dir.exists():
        for path in sorted(l1_dir.glob("*.md")):
            txt = path.read_text(encoding="utf-8")
            fm = parse_frontmatter(txt)
            val = fm.get("validity", "MISSING")
            val_counter[val] += 1
            proj = fm.get("project") or fm.get("scope_id") or ""
            missing = [k for k in L1_REQUIRED_KEYS if not fm.get(k)]
            if not proj:
                missing.append("project/scope_id")
            invalid_fields: dict[str, str] = {}
            if fm.get("layer") and fm.get("layer") != "L1":
                invalid_fields["layer"] = fm["layer"]
            if val != "MISSING" and val not in L1_VALID_VALIDITY:
                invalid_fields["validity"] = val
            in_cat = True if cat_txt is None else (path.stem in cat_txt)
            if missing or not in_cat or invalid_fields:
                l1_issue: dict[str, Any] = {
                    "file": path.name,
                    "missing_frontmatter": missing,
                    "in_l1_catalog": in_cat,
                }
                if invalid_fields:
                    l1_issue["invalid_fields"] = invalid_fields
                l1_lint_issues.append(l1_issue)
            if val == "current" and proj:
                by_proj_current[proj].append(
                    {
                        "file": path.name,
                        "created": fm.get("created", ""),
                        "title": fm.get("title", path.stem),
                    }
                )

    closed_proj_current_l1s: list[dict[str, Any]] = []
    overlap_current_l1s: list[dict[str, Any]] = []
    for proj, cards in sorted(by_proj_current.items()):
        if proj in known_closed_projects and proj not in active_projects:
            closed_proj_current_l1s.append({"project": proj, "cards": cards})
        elif proj in active_projects and len(cards) >= overlap_threshold:
            overlap_current_l1s.append(
                {"project": proj, "current_count": len(cards), "cards": cards}
            )

    # 4. Check index link presence & L1 count consistency
    mem_idx_path = root / cfg["memory_index"]
    mem_idx_txt = mem_idx_path.read_text(encoding="utf-8") if mem_idx_path.exists() else ""
    unlinked_in_mem_index = [
        info["file"]
        for info in active_projects.values()
        if mem_idx_txt and info["stem"] not in mem_idx_txt
    ]
    unlinked_closed_in_mem_index = [
        info["file"]
        for info in l0_closed_files
        if mem_idx_txt and info["stem"] not in mem_idx_txt
    ]
    total_l1_actual = sum(val_counter.values())
    cur_l1_actual = val_counter["current"]
    non_cur_l1_actual = total_l1_actual - cur_l1_actual
    mem_idx_l1_count_mismatch: list[dict[str, Any]] = []
    m_cnt = re.search(r"L1 共 (\d+) 张：当前候选 (\d+) 张，历史/废弃 (\d+) 张", mem_idx_txt)
    if m_cnt:
        idx_total, idx_cur, idx_non_cur = (int(m_cnt.group(1)), int(m_cnt.group(2)), int(m_cnt.group(3)))
        if (idx_total, idx_cur, idx_non_cur) != (total_l1_actual, cur_l1_actual, non_cur_l1_actual):
            mem_idx_l1_count_mismatch.append(
                {
                    "indexed": {"total": idx_total, "current": idx_cur, "non_current": idx_non_cur},
                    "actual": {"total": total_l1_actual, "current": cur_l1_actual, "non_current": non_cur_l1_actual},
                }
            )

    # 5. Contacts check (format-agnostic: checks [[姓名]] presence & 5-key frontmatter)
    contacts_dir = root / cfg["contacts_dir"]
    contacts_idx_path = root / cfg["contacts_index"]
    contacts_idx_txt = (
        contacts_idx_path.read_text(encoding="utf-8") if contacts_idx_path.exists() else ""
    )
    person_dir = root / cfg["person_dir"]
    person_cards = (
        sorted(p for p in person_dir.glob("*.md") if p.stem != "__模板")
        if person_dir.exists()
        else []
    )
    missing_in_contacts_idx = [
        p.stem for p in person_cards if contacts_idx_txt and f"[[{p.stem}]]" not in contacts_idx_txt
    ]
    person_fm_issues: list[dict[str, Any]] = []
    for p in person_cards:
        fm_keys = set(parse_frontmatter(p.read_text(encoding="utf-8")).keys())
        if fm_keys != PERSON_EXPECTED_KEYS:
            person_fm_issues.append({"file": p.name, "keys": sorted(fm_keys)})

    # 6. Broken Wiki links across core entrypoints
    scan_targets: list[pathlib.Path] = []
    for rel_p in (
        cfg["memory_index"],
        cfg["l1_catalog"],
    ):
        cand = root / rel_p
        if cand.exists():
            scan_targets.append(cand)
    if l0_active_dir.exists():
        scan_targets.extend(sorted(l0_active_dir.glob("*.md")))
    if l0_closed_dir.exists():
        scan_targets.extend(sorted(l0_closed_dir.glob("*.md")))
    if contacts_dir.exists():
        scan_targets.extend(sorted(contacts_dir.rglob("*.md")))

    broken_links: list[dict[str, Any]] = []
    missing_external_links: list[dict[str, Any]] = []
    for target_file in scan_targets:
        b_list = check_wikilinks(
            root, target_file.read_text(encoding="utf-8"), all_files_rel, basename_map
        )
        if b_list:
            rel_src = target_file.relative_to(root).as_posix()
            hard_broken: list[dict[str, Any]] = []
            ext_missing: list[dict[str, Any]] = []
            for item in b_list:
                ext = pathlib.PurePosixPath(item["target"]).suffix.lower()
                if ext in ext_cloud_exts:
                    ext_missing.append(item)
                else:
                    hard_broken.append(item)
            if hard_broken:
                broken_links.append({"file": rel_src, "broken": hard_broken})
            if ext_missing:
                missing_external_links.append({"file": rel_src, "missing": ext_missing})

    project_broken_links: list[dict[str, Any]] = []
    if not skip_radar and projects_dir.exists():
        for proj_md in sorted(projects_dir.rglob("*.md")):
            rel_posix = proj_md.relative_to(root).as_posix()
            if "/source/" in rel_posix:
                continue
            b_list = check_wikilinks(
                root, proj_md.read_text(encoding="utf-8", errors="replace"), all_files_rel, basename_map
            )
            if b_list:
                project_broken_links.append({"file": rel_posix, "broken": b_list})

    # 7. Recent file radar (Git-first) + optional recent conversations
    if skip_radar:
        radar_mode, changed_paths = "skipped", []
    else:
        radar_mode, changed_paths = collect_changed_files(root, since_date, cfg)
    by_proj_changes: dict[str, list[dict[str, str]]] = defaultdict(list)
    raw_changes: list[dict[str, str]] = []
    for p in changed_paths:
        rel = p.relative_to(root)
        mtime_str = dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
        entry = {"mtime": mtime_str, "path": rel.as_posix()}
        if rel.parts[0] == cfg["projects_dir"] and len(rel.parts) > 2:
            by_proj_changes[rel.parts[1]].append(entry)
        elif rel.parts[0] == cfg["raw_dir"]:
            raw_changes.append(entry)

    project_radar: list[dict[str, Any]] = []
    for folder, items in sorted(by_proj_changes.items()):
        items_sorted = sorted(items, key=lambda x: x["mtime"], reverse=True)
        l0_info = active_projects.get(folder)
        project_radar.append(
            {
                "project_folder": folder,
                "changed_count": len(items_sorted),
                "latest_mtime": items_sorted[0]["mtime"][:10],
                "l0_file": l0_info["file"] if l0_info else None,
                "l0_updated": l0_info["updated"] if l0_info else None,
                "l0_fact_as_of": l0_info["business_fact_as_of"] if l0_info else None,
                "sample_files": items_sorted[:8],
            }
        )

    recent_conversations: list[dict[str, str]] = []
    if not skip_radar and brain_dir and brain_dir.exists():
        cutoff_dt = dt.datetime.strptime(since_date, "%Y-%m-%d")
        for conv_dir in brain_dir.iterdir():
            tr = conv_dir / ".system_generated/logs/transcript.jsonl"
            if tr.is_file():
                mt = dt.datetime.fromtimestamp(tr.stat().st_mtime)
                if mt >= cutoff_dt:
                    recent_conversations.append(
                        {
                            "conversation_id": conv_dir.name,
                            "mtime": mt.strftime("%Y-%m-%d %H:%M"),
                            "transcript": str(tr),
                        }
                    )
        recent_conversations.sort(key=lambda x: x["mtime"], reverse=True)

    total_l1 = sum(val_counter.values())
    cur_l1 = val_counter["current"]
    log_info("Read-only probe completed.")
    return {
        "probe_date": today,
        "since": since_date,
        "radar_mode": radar_mode,
        "recent_projects": project_radar,
        "recent_raw_files": sorted(raw_changes, key=lambda x: x["mtime"], reverse=True)[:15],
        "recent_conversations": recent_conversations[:15],
        "l1_stats": {
            "total": total_l1,
            "current": cur_l1,
            "non_current": total_l1 - cur_l1,
            "breakdown": dict(val_counter),
            "lint_issues": l1_lint_issues,
            "closed_project_current_l1s": closed_proj_current_l1s,
            "multi_current_projects": overlap_current_l1s,
        },
        "l0_stats": {
            "active_count": len(active_projects),
            "active_issues": l0_active_issues,
            "closed_issues": l0_closed_issues,
            "unlinked_in_memory_index": unlinked_in_mem_index,
            "unlinked_closed_in_memory_index": unlinked_closed_in_mem_index,
            "stale_active_candidates": stale_l0_candidates,
            "oversized_l0_active": oversized_l0_active,
            "suspicious_fact_date_refresh": suspicious_fact_date_refresh,
            "overdue_review_due": overdue_review_due,
            "non_date_review_due": non_date_review_due,
        },
        "directory_stats": {
            "duplicate_active_archive_dirs": duplicate_active_archive_dirs,
        },
        "index_stats": {
            "l1_count_mismatch": mem_idx_l1_count_mismatch,
        },
        "contacts_stats": {
            "person_cards_count": len(person_cards),
            "missing_in_index": missing_in_contacts_idx,
            "frontmatter_issues": person_fm_issues,
        },
        "broken_wikilinks": broken_links,
        "missing_external_binary_links": missing_external_links,
        "project_broken_wikilinks": project_broken_links,
    }


def render_markdown(data: dict[str, Any]) -> str:
    lines = [
        f"# Memory-Dream 只读体检探针（{data['probe_date']}｜基准 `{data['since']}`｜来源 `{data['radar_mode']}`）",
        "",
        "## 1. 近期变动雷达（供 AI 选读提炼）",
    ]
    if not data["recent_projects"]:
        lines.append("- 近期变动项目目录：无")
    else:
        for p in data["recent_projects"]:
            l0_desc = (
                f"L0 updated=`{p['l0_updated']}`, fact=`{p['l0_fact_as_of']}`"
                if p["l0_file"]
                else "无活跃 L0"
            )
            lines.append(
                f"- **{p['project_folder']}**（变动 {p['changed_count']} 份｜{l0_desc}）"
            )
            for sf in p["sample_files"][:5]:
                lines.append(f"  - `{sf['mtime']}` `{sf['path']}`")

    if data["recent_raw_files"]:
        lines.append("- `05 Raw/` 近期文件：")
        for rf in data["recent_raw_files"][:5]:
            lines.append(f"  - `{rf['mtime']}` `{rf['path']}`")

    if data["recent_conversations"]:
        lines.append("- 近期活跃会话 `transcript.jsonl`（供提取口头确认结论）：")
        for rc in data["recent_conversations"][:8]:
            lines.append(f"  - `{rc['mtime']}` `{rc['conversation_id']}` -> `{rc['transcript']}`")

    l1 = data["l1_stats"]
    lines.extend(
        [
            "",
            "## 2. L1 统计与降温候选",
            f"- 精确计数：共 **{l1['total']}** 张（`current` **{l1['current']}** 张，非 current **{l1['non_current']}** 张；明细 `{l1['breakdown']}`）",
            f"- 必填字段缺失或未入冷目录：{len(l1['lint_issues'])} 项",
        ]
    )
    for iss in l1["lint_issues"]:
        lines.append(
            f"  - `{iss['file']}`: missing={iss['missing_frontmatter']}, in_catalog={iss['in_l1_catalog']}"
        )
    if l1["closed_project_current_l1s"]:
        lines.append("- 已关闭/归档项目仍标为 `current` 的 L1：")
        for grp in l1["closed_project_current_l1s"]:
            lines.append(
                f"  - `{grp['project']}`：" + "、".join(f"`{c['file']}`" for c in grp["cards"])
            )
    if l1["multi_current_projects"]:
        lines.append("- 单项目多张 `current` L1（供 AI 语义排查新旧替代）：")
        for grp in l1["multi_current_projects"]:
            lines.append(f"  - `{grp['project']}`（{grp['current_count']} 张 `current`）")

    l0 = data["l0_stats"]
    cs = data["contacts_stats"]
    lines.extend(
        [
            "",
            "## 3. L0 与人脉结构检查",
            f"- 活跃 L0：{l0['active_count']} 张｜字段或待办超3条异常：{len(l0['active_issues'])} 项｜漏挂 `MEMORY_INDEX`：{len(l0['unlinked_in_memory_index'])} 项",
            f"- 关闭 L0 合规异常：{len(l0['closed_issues'])} 项",
            f"- 长期未更新业务事实的活跃项目：{len(l0['stale_active_candidates'])} 项",
            f"- 活跃/归档同名双轨目录：{len(data.get('directory_stats', {}).get('duplicate_active_archive_dirs', []))} 项",
            f"- 软告警：超大活跃 L0 `{len(l0.get('oversized_l0_active', []))}` 张｜疑似无进展却刷平事实日期 `{len(l0.get('suspicious_fact_date_refresh', []))}` 张｜逾期 `review_due` `{len(l0.get('overdue_review_due', []))}` 张｜非日期 `review_due` `{len(l0.get('non_date_review_due', []))}` 张",
            f"- 人脉人物卡：{cs['person_cards_count']} 张｜漏挂 `人脉关系索引`：{len(cs['missing_in_index'])} 张 {cs['missing_in_index'] or ''}｜属性异常：{len(cs['frontmatter_issues'])} 张",
            "",
            "## 4. 核心入口与项目区失效双链（Wiki Links）",
        ]
    )
    if not data["broken_wikilinks"]:
        lines.append("- 核心入口失效双链：0 项 ✅")
    else:
        for item in data["broken_wikilinks"]:
            lines.append(f"- `{item['file']}`：")
            for b in item["broken"]:
                cand = f"（同名候选：{b['candidates']}）" if b["candidates"] else ""
                lines.append(f"  - `[[{b['target']}]]`{cand}")
    proj_broken = data.get("project_broken_wikilinks", [])
    if proj_broken:
        lines.append(f"- 活跃项目区非 `source/` 失效双链：{len(proj_broken)} 份文档")
        for item in proj_broken[:15]:
            targets = "、".join(f"`[[{b['target']}]]`" for b in item["broken"][:5])
            lines.append(f"  - `{item['file']}`：{targets}")

    return "\n".join(lines) + "\n"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Read-only health and recent-change probe for Markdown memory & contacts."
    )
    parser.add_argument(
        "--root",
        type=pathlib.Path,
        default=pathlib.Path("."),
        help="Workspace root directory (default: current directory).",
    )
    default_since = (dt.date.today() - dt.timedelta(days=14)).isoformat()
    parser.add_argument(
        "--since",
        default=default_since,
        help=f"Scan Git/session changes since YYYY-MM-DD (default: {default_since}).",
    )
    parser.add_argument(
        "--stale-days",
        type=int,
        default=30,
        help="Flag active project L0s whose business_fact_as_of is older than N days (default: 30).",
    )
    parser.add_argument(
        "--overlap-threshold",
        type=int,
        default=3,
        help="List active projects with >= N current L1 cards for AI semantic review (default: 3).",
    )
    parser.add_argument(
        "--brain-dir",
        type=pathlib.Path,
        default=None,
        help="Optional conversation-log directory containing transcript.jsonl files.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Emit JSON to stdout instead of Markdown.",
    )
    parser.add_argument(
        "--config",
        type=pathlib.Path,
        default=None,
        help="Optional JSON config overriding directory names and size thresholds.",
    )
    parser.add_argument(
        "--guard",
        action="store_true",
        help="Fast deterministic guard mode: verify hard invariants only and exit 2 on failure.",
    )
    return parser


def collect_guard_failures(data: dict[str, Any]) -> dict[str, Any]:
    """Return a dict of hard-invariant violations (empty when all checks pass)."""
    l0 = data["l0_stats"]
    l1 = data["l1_stats"]
    ct = data["contacts_stats"]
    idx = data.get("index_stats", {})
    dirs = data.get("directory_stats", {})
    checks = {
        "l0_active_issues": l0["active_issues"],
        "l0_closed_issues": l0["closed_issues"],
        "l0_unlinked_in_memory_index": l0["unlinked_in_memory_index"],
        "l0_closed_unlinked_in_memory_index": l0.get("unlinked_closed_in_memory_index", []),
        "l1_lint_issues": l1["lint_issues"],
        "memory_index_l1_count_mismatch": idx.get("l1_count_mismatch", []),
        "contacts_missing_in_index": ct["missing_in_index"],
        "contacts_frontmatter_issues": ct["frontmatter_issues"],
        "broken_wikilinks": data["broken_wikilinks"],
        "duplicate_active_archive_dirs": dirs.get("duplicate_active_archive_dirs", []),
    }
    return {k: v for k, v in checks.items() if v}


def collect_guard_warnings(data: dict[str, Any]) -> dict[str, Any]:
    """Return heuristic soft warnings (non-blocking for --guard exit code)."""
    l0 = data["l0_stats"]
    checks = {
        "oversized_l0_active": l0.get("oversized_l0_active", []),
        "suspicious_fact_date_refresh": l0.get("suspicious_fact_date_refresh", []),
        "overdue_review_due": l0.get("overdue_review_due", []),
        "non_date_review_due": l0.get("non_date_review_due", []),
        "missing_external_binary_links": data.get("missing_external_binary_links", []),
    }
    return {k: v for k, v in checks.items() if v}


def render_guard_summary(
    data: dict[str, Any],
    failures: dict[str, Any],
    warnings: dict[str, Any] | None = None,
) -> str:
    l0 = data["l0_stats"]
    l1 = data["l1_stats"]
    ct = data["contacts_stats"]
    status = "GUARD FAIL" if failures else "GUARD PASS"
    lines = [
        f"[{status}] {data['probe_date']} | "
        f"L0_Active={l0['active_count']} | "
        f"L1={l1['total']} (current={l1['current']}) | "
        f"Contacts={ct['person_cards_count']} | "
        f"BrokenLinks={len(data['broken_wikilinks'])}",
    ]
    if not failures:
        lines.append(
            "All 10 hard invariants passed (fields, L1 enums, L0 lifecycle/todos<=3/format, closed-no-todos, indexes & counts, wikilinks, no duplicate active/archive dirs)."
        )
    else:
        for key, items in failures.items():
            lines.append(f"- {key} ({len(items)}):")
            for item in items[:20]:
                lines.append(f"  - {json.dumps(item, ensure_ascii=False)}")
    if warnings:
        for key, items in warnings.items():
            lines.append(f"[WARN] {key} ({len(items)}):")
            for item in items[:20]:
                lines.append(f"  - {json.dumps(item, ensure_ascii=False)}")
    return "\n".join(lines) + "\n"


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except OSError:
                pass
    args = build_parser().parse_args(argv)
    root = args.root.resolve()
    cfg = load_config(args.config)
    sentinel = root / cfg["l0_active_dir"]
    if not (root / "02 Areas").exists() and not sentinel.exists():
        log_error(f"Expected workspace structure not found under: {root} (checked 02 Areas and {cfg['l0_active_dir']})")
        return 1

    data = run_probe(
        root=root,
        since_date=args.since,
        stale_days=args.stale_days,
        overlap_threshold=args.overlap_threshold,
        brain_dir=args.brain_dir,
        skip_radar=args.guard,
        config=cfg,
    )
    if args.guard:
        failures = collect_guard_failures(data)
        warnings = collect_guard_warnings(data)
        if args.json:
            print(
                json.dumps(
                    {
                        "passed": not failures,
                        "failures": failures,
                        "warnings": warnings,
                    },
                    ensure_ascii=False,
                    indent=2,
                )
            )
        else:
            print(render_guard_summary(data, failures, warnings), end="")
        return 2 if failures else 0

    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(data), end="")
    return 0


if __name__ == "__main__":
    sys.exit(main())
