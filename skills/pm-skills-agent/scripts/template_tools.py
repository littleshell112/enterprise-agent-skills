#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Project profile template selection and generation helpers."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
PROFILES = Path(os.environ["PM_PROFILES_DIR"]) if os.environ.get("PM_PROFILES_DIR") else (ROOT / "reference" / "project-profiles")
DOCX_CONTENT_TYPES = "[Content_Types].xml"


@dataclass(frozen=True)
class TemplateHit:
    profile_id: str
    group_id: str
    group_title: str
    primary_process_group: str
    artifact_level: str
    template: str


def fail(message: str) -> None:
    raise SystemExit(message)


def read_json(path: Path) -> dict[str, Any]:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        fail(f"cannot read JSON {path}: {exc}")


def load_profiles() -> list[tuple[Path, dict[str, Any]]]:
    profiles: list[tuple[Path, dict[str, Any]]] = []
    if not PROFILES.exists():
        return profiles
    for map_path in sorted(PROFILES.glob("*/template-map.json")):
        profiles.append((map_path.parent, read_json(map_path)))
    return profiles


def normalize(value: str) -> str:
    return re.sub(r"\s+", "", value).lower()


def select_profile(query: str, explicit_profile: str | None = None) -> tuple[Path, dict[str, Any]]:
    profiles = load_profiles()
    if explicit_profile:
        for profile_dir, data in profiles:
            if data.get("profile_id") == explicit_profile or profile_dir.name == explicit_profile:
                return profile_dir, data
        fail(f"unknown project profile: {explicit_profile}")

    haystack = normalize(query)
    for profile_dir, data in profiles:
        aliases = [data.get("project_name", ""), *data.get("aliases", [])]
        if any(alias and normalize(alias) in haystack for alias in aliases):
            return profile_dir, data
    fail("no project profile matched the query; pass --profile explicitly if needed")


def iter_templates(profile_id: str, data: dict[str, Any]) -> list[TemplateHit]:
    hits: list[TemplateHit] = []
    for group in data.get("template_groups", []):
        for item in group.get("files", []):
            hits.append(
                TemplateHit(
                    profile_id=profile_id,
                    group_id=group["group_id"],
                    group_title=group["title"],
                    primary_process_group=group["primary_process_group"],
                    artifact_level=group["artifact_level"],
                    template=item,
                )
            )
    return hits


def score_template(hit: TemplateHit, query: str) -> int:
    haystack = normalize(query)
    path = normalize(hit.template)
    title = normalize(hit.group_title)
    score = 0
    for token in re.split(r"[\s,，;；、/]+", query):
        token = normalize(token)
        if len(token) < 2:
            continue
        if token in path:
            score += 8
        if token in title:
            score += 4
    filename = normalize(Path(hit.template).stem)
    if filename and filename in haystack:
        score += 20
    if normalize(hit.group_id) in haystack:
        score += 10
    return score


def select_templates(data: dict[str, Any], query: str, group_ids: list[str], limit: int) -> list[TemplateHit]:
    profile_id = data.get("profile_id", "")
    hits = iter_templates(profile_id, data)
    if group_ids:
        group_set = set(group_ids)
        hits = [hit for hit in hits if hit.group_id in group_set]
    scored = [(score_template(hit, query), hit) for hit in hits]
    selected = [hit for score, hit in sorted(scored, key=lambda item: (-item[0], item[1].template)) if score > 0]
    if not selected and group_ids:
        selected = sorted(hits, key=lambda hit: hit.template)
    if not selected:
        selected = [hit for _, hit in sorted(scored, key=lambda item: item[1].template)]
    return selected[:limit]


def safe_filename(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*\r\n\t]+', "", value).strip()
    return value or "项目资料"


def output_path_for(base_dir: Path, hit: TemplateHit, date_prefix: str | None) -> Path:
    filename = safe_filename(Path(hit.template).name)
    if date_prefix:
        stem = safe_filename(Path(filename).stem)
        filename = f"{date_prefix}{stem}{Path(filename).suffix}"
    return base_dir / filename


def replace_docx_text(source: Path, target: Path, replacements: dict[str, str]) -> None:
    if not replacements:
        shutil.copy2(source, target)
        return

    with zipfile.ZipFile(source, "r") as zin:
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    text = data.decode("utf-8", errors="ignore")
                    for old, new in replacements.items():
                        text = text.replace(old, new)
                    data = text.encode("utf-8")
                zout.writestr(item, data)


def copy_template(profile_dir: Path, hit: TemplateHit, target: Path, replacements: dict[str, str]) -> None:
    source = profile_dir / "templates" / hit.template
    if not source.exists():
        fail(f"template does not exist: {source}")
    target.parent.mkdir(parents=True, exist_ok=True)
    if source.suffix.lower() == ".docx":
        replace_docx_text(source, target, replacements)
    else:
        shutil.copy2(source, target)


def load_replacements(path: Path | None) -> dict[str, str]:
    if not path:
        return {}
    data = read_json(path)
    if not isinstance(data, dict):
        fail("--replacements must point to a JSON object")
    return {str(key): str(value) for key, value in data.items()}


def write_manifest(path: Path, entries: list[dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "generated_by": "pm-skills-agent/scripts/template_tools.py",
        "entries": entries,
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def command_list_profiles(_: argparse.Namespace) -> int:
    for profile_dir, data in load_profiles():
        print(f"{data.get('profile_id', profile_dir.name)}\t{data.get('project_name', '')}")
    return 0


def command_select(args: argparse.Namespace) -> int:
    profile_dir, data = select_profile(args.query, args.profile)
    selected = select_templates(data, args.query, args.group, args.limit)
    payload = {
        "profile_id": data.get("profile_id", profile_dir.name),
        "project_name": data.get("project_name", ""),
        "selected": [hit.__dict__ for hit in selected],
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def command_generate(args: argparse.Namespace) -> int:
    profile_dir, data = select_profile(args.query, args.profile)
    selected = select_templates(data, args.query, args.group, args.limit)
    out_dir = Path(args.output_dir).resolve()
    replacements = load_replacements(args.replacements)
    entries: list[dict[str, Any]] = []
    for hit in selected:
        target = output_path_for(out_dir, hit, args.date_prefix)
        copy_template(profile_dir, hit, target, replacements)
        entries.append(
            {
                **hit.__dict__,
                "source_template": str((profile_dir / "templates" / hit.template).resolve()),
                "output_file": str(target),
                "status": "copied",
            }
        )
    manifest = out_dir / "template-generation-manifest.json"
    write_manifest(manifest, entries)
    print(json.dumps({"output_dir": str(out_dir), "manifest": str(manifest), "count": len(entries)}, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Select and copy project profile templates.")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list-profiles")

    select = sub.add_parser("select")
    select.add_argument("--query", required=True, help="Project and artifact request text.")
    select.add_argument("--profile", help="Explicit profile_id or profile directory name.")
    select.add_argument("--group", action="append", default=[], help="Restrict to a template group_id. Repeat as needed.")
    select.add_argument("--limit", type=int, default=10)

    generate = sub.add_parser("generate")
    generate.add_argument("--query", required=True, help="Project and artifact request text.")
    generate.add_argument("--output-dir", required=True)
    generate.add_argument("--profile", help="Explicit profile_id or profile directory name.")
    generate.add_argument("--group", action="append", default=[], help="Restrict to a template group_id. Repeat as needed.")
    generate.add_argument("--limit", type=int, default=10)
    generate.add_argument("--date-prefix", help="Optional YYYYMMDD prefix for generated files.")
    generate.add_argument("--replacements", type=Path, help="Optional JSON object for literal DOCX XML text replacements.")

    return parser


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command == "list-profiles":
        return command_list_profiles(args)
    if args.command == "select":
        return command_select(args)
    if args.command == "generate":
        return command_generate(args)
    parser.error(f"unknown command: {args.command}")
    return 2


if __name__ == "__main__":
    sys.exit(main())
