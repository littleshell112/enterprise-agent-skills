#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Read-only repository hygiene, SKILL.md frontmatter, and secret/privacy checker.

Checks:
1. UTF-8 (no BOM) text integrity across repo files.
2. Every `skills/<name>/SKILL.md` has valid YAML frontmatter with `name` (matching folder)
   and non-empty `description`, and zero broken relative Markdown links inside `skills/`.
3. Generic secret / PII / local-path pattern scan (no real employer/personal words stored here).
4. Optional private denylist scan via `--denylist-file` (one term per line, `#` comments ignored).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from pathlib import Path
from urllib.parse import unquote

SKIP_DIRS = frozenset({".git", "__pycache__", ".pytest_cache", "node_modules", ".venv", "venv", "scratch"})
TEXT_EXTS = frozenset({".md", ".py", ".json", ".yaml", ".yml", ".toml", ".txt", ".sh", ".ps1", ".example"})
OFFICE_ZIP_EXTS = frozenset({".docx", ".dotm", ".dotx", ".xlsx", ".xlsm", ".pptx"})
SELF_PATH = Path(__file__).resolve()

SECRET_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("URL_KEY_PARAM", re.compile(r"https?://[^\s\"']+[?&](?:key|token|access_token|secret)=[A-Za-z0-9_\-]{12,}", re.I)),
    ("API_KEY_TOKEN", re.compile(r"(?:sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,}|gho_[A-Za-z0-9]{20,}|AKIA[0-9A-Z]{16}|Bearer\s+[A-Za-z0-9._\-]{20,})")),
    ("ASSIGNED_SECRET", re.compile(r"(?i)(?:app[_-]?secret|client[_-]?secret|api[_-]?key|access[_-]?token|bot[_-]?token)\s*[:=]\s*[\"'][A-Za-z0-9_\-\.]{12,}[\"']")),
    ("ABS_WINDOWS_USER_PATH", re.compile(r"[A-Za-z]:[\\/]+Users[\\/]+[^\\/\s\"'<>]+", re.I)),
    ("ABS_UNIX_HOME_PATH", re.compile(r"/(?:Users|home)/[A-Za-z0-9._\-]+/")),
    ("INTERNAL_IP_URL", re.compile(r"https?://(?:10\.\d+\.\d+\.\d+|192\.168\.\d+\.\d+|172\.(?:1[6-9]|2\d|3[01])\.\d+\.\d+)\b")),
    ("EMAIL_LITERAL", re.compile(r"\b[A-Za-z0-9._%+\-]+@(?!users\.noreply\.github\.com\b|example\.(?:com|org|net)\b)[A-Za-z0-9.\-]+\.(?:com|cn|net|org|io)\b", re.I)),
    ("PHONE_CN", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
]


def parse_frontmatter(text: str) -> dict[str, str]:
    if not text.startswith("---"):
        return {}
    parts = text.split("---", 2)
    if len(parts) < 3:
        return {}
    data: dict[str, str] = {}
    for line in parts[1].splitlines():
        if ":" in line and not line.startswith((" ", "\t", "#")):
            k, v = line.split(":", 1)
            data[k.strip()] = v.strip().strip('"').strip("'")
    return data


def strip_fenced_code(text: str) -> str:
    return re.sub(r"```.*?```", "", text, flags=re.S)


def iter_repo_files(root: Path) -> list[Path]:
    files: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if d not in SKIP_DIRS)
        cur = Path(dirpath)
        for name in sorted(filenames):
            if name in {".env", "denylist.local.txt"}:
                continue
            files.append(cur / name)
    return files


def check_skills(root: Path) -> list[str]:
    errors: list[str] = []
    skills_dir = root / "skills"
    if not skills_dir.is_dir():
        return ["[ERROR] missing skills/ directory"]

    skill_dirs = sorted(p for p in skills_dir.iterdir() if p.is_dir())
    if not skill_dirs:
        return ["[ERROR] no skills found under skills/"]

    for sdir in skill_dirs:
        skill_md = sdir / "SKILL.md"
        if not skill_md.is_file():
            errors.append(f"[ERROR] {sdir.relative_to(root)}: missing SKILL.md")
            continue
        text = skill_md.read_text(encoding="utf-8")
        fm = parse_frontmatter(text)
        if fm.get("name") != sdir.name:
            errors.append(
                f"[ERROR] {skill_md.relative_to(root)}: frontmatter name={fm.get('name')!r} != dir {sdir.name!r}"
            )
        if not fm.get("description"):
            errors.append(f"[ERROR] {skill_md.relative_to(root)}: missing frontmatter description")

        # Validate relative Markdown links inside every .md file of this skill.
        for md_file in sorted(sdir.rglob("*.md")):
            cleaned = strip_fenced_code(md_file.read_text(encoding="utf-8"))
            for m in re.finditer(r"\[[^\]]*\]\(([^)#\s]+)(?:#[^)]*)?\)", cleaned):
                target = unquote(m.group(1)).strip()
                if re.match(r"^(?:https?://|mailto:|data:)", target, re.I):
                    continue
                if target.startswith("<") or target.startswith("/"):
                    continue
                resolved = (md_file.parent / target).resolve()
                if not resolved.exists():
                    errors.append(
                        f"[ERROR] {md_file.relative_to(root)}: broken relative link -> {target}"
                    )
    return errors


def check_marketplaces(root: Path) -> list[str]:
    errors: list[str] = []
    skills_dir = root / "skills"
    actual = {p.name for p in skills_dir.iterdir() if p.is_dir()} if skills_dir.is_dir() else set()
    for rel in (".agents/plugins/marketplace.json", ".claude-plugin/marketplace.json"):
        mp = root / rel
        if not mp.is_file():
            errors.append(f"[WARN] missing {rel}")
            continue
        try:
            data = json.loads(mp.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            errors.append(f"[ERROR] {rel}: invalid JSON ({exc})")
            continue
        listed: set[str] = set()
        if "skills" in data and isinstance(data["skills"], list):
            listed = {Path(item["path"]).name for item in data["skills"] if isinstance(item, dict) and "path" in item}
        elif "plugins" in data and isinstance(data["plugins"], list):
            for plugin in data["plugins"]:
                for p in plugin.get("skills", []):
                    listed.add(Path(p).name)
        if listed != actual:
            errors.append(f"[ERROR] {rel}: skill list mismatch (listed={sorted(listed)}, actual={sorted(actual)})")
    return errors


def check_files(root: Path, denylist: list[str]) -> list[str]:
    errors: list[str] = []
    for path in iter_repo_files(root):
        rel = path.relative_to(root).as_posix()
        ext = path.suffix.lower()
        if ext in OFFICE_ZIP_EXTS:
            try:
                with zipfile.ZipFile(path, "r") as zf:
                    for member in zf.namelist():
                        if not member.endswith((".xml", ".rels")):
                            continue
                        xml_text = zf.read(member).decode("utf-8", errors="ignore")
                        for code, pattern in SECRET_PATTERNS:
                            if pattern.search(xml_text):
                                errors.append(f"[ERROR] {rel}!{member}: matched {code}")
                        for term in denylist:
                            if term in xml_text:
                                errors.append(f"[ERROR] {rel}!{member}: matched private denylist term")
            except zipfile.BadZipFile:
                errors.append(f"[ERROR] {rel}: invalid Office ZIP archive")
            continue

        if ext not in TEXT_EXTS and path.name not in {"LICENSE", ".gitignore", ".gitattributes", ".env.example"}:
            continue
        raw = path.read_bytes()
        if raw.startswith(b"\xef\xbb\xbf"):
            errors.append(f"[ERROR] {rel}: UTF-8 BOM detected")
        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError as exc:
            errors.append(f"[ERROR] {rel}: invalid UTF-8 ({exc})")
            continue

        if path.resolve() == SELF_PATH:
            continue

        for code, pattern in SECRET_PATTERNS:
            for match in pattern.finditer(text):
                line_no = text.count("\n", 0, match.start()) + 1
                errors.append(f"[ERROR] {rel}:L{line_no}: matched {code}")

        for term in denylist:
            if term in text:
                line_no = text.count("\n", 0, text.index(term)) + 1
                errors.append(f"[ERROR] {rel}:L{line_no}: matched private denylist term")
    return errors


def load_denylist(path: Path | None) -> list[str]:
    if not path:
        return []
    terms: list[str] = []
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        terms.append(line)
    return terms


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except OSError:
                pass

    parser = argparse.ArgumentParser(description="Validate repository skills, links, UTF-8, and secret hygiene.")
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--denylist-file", type=Path, default=None, help="Optional git-ignored file with private terms (one per line).")
    args = parser.parse_args()

    root = args.root.resolve()
    denylist = load_denylist(args.denylist_file)

    issues = []
    issues.extend(check_skills(root))
    issues.extend(check_marketplaces(root))
    issues.extend(check_files(root, denylist))

    hard_errors = [i for i in issues if i.startswith("[ERROR]")]
    for msg in issues:
        print(msg)

    if hard_errors:
        print(f"[ERROR] Repository check failed with {len(hard_errors)} error(s).", file=sys.stderr)
        return 1
    print(f"[INFO] Repository check passed (denylist_terms={len(denylist)}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
