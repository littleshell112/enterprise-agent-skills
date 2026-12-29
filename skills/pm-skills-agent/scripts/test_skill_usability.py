#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Offline smoke tests for pm-skills-agent validation and external profile tooling."""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path


SKILL_ROOT = Path(__file__).resolve().parents[1]


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _create_synthetic_docx(path: Path, text: str) -> None:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        zf.writestr("word/document.xml", f'<?xml version="1.0" encoding="UTF-8"?><doc>{text}</doc>')


def _run(args: list[str], env: dict[str, str] | None = None) -> subprocess.CompletedProcess[str]:
    merged = dict(os.environ)
    if env:
        merged.update(env)
    return subprocess.run(
        [sys.executable, *args],
        cwd=SKILL_ROOT,
        env=merged,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    results: list[dict[str, str]] = []
    failed = False

    def run_test(name: str, fn) -> None:
        nonlocal failed
        try:
            fn()
            results.append({"name": name, "status": "PASS"})
        except Exception as exc:
            failed = True
            results.append({"name": name, "status": "FAIL", "error": str(exc)})

    def test_static_validation() -> None:
        proc = _run(["scripts/validate_skill.py"])
        assert proc.returncode == 0, f"{proc.stdout}\n{proc.stderr}"
        assert "PASS:" in proc.stdout

    def test_external_profile_select_and_generate() -> None:
        with tempfile.TemporaryDirectory(prefix="pm-skills-test-") as tmp:
            tmp_path = Path(tmp)
            profiles_dir = tmp_path / "profiles"
            profile_dir = profiles_dir / "demo-smart-park"
            tpl_dir = profile_dir / "templates"
            out_dir = tmp_path / "out"
            tpl_dir.mkdir(parents=True)

            src_docx = tpl_dir / "施工日志模板.docx"
            _create_synthetic_docx(src_docx, "项目名称：{{PROJECT}}")
            before_hash = _sha256(src_docx)

            (profile_dir / "README.md").write_text("# 示例智慧园区项目\n", encoding="utf-8")
            (profile_dir / "template-map.json").write_text(
                json.dumps(
                    {
                        "profile_id": "demo-smart-park",
                        "project_name": "示例智慧园区项目",
                        "aliases": ["示例园区"],
                        "template_count": 1,
                        "required_templates": ["施工日志模板.docx"],
                        "template_groups": [
                            {
                                "group_id": "construction-logs",
                                "title": "施工日志",
                                "primary_process_group": "executing",
                                "artifact_level": "project-mandatory",
                                "files": ["施工日志模板.docx"],
                            }
                        ],
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
            repl_path = tmp_path / "repl.json"
            repl_path.write_text(json.dumps({"{{PROJECT}}": "示例园区一期"}, ensure_ascii=False), encoding="utf-8")

            env = {"PM_PROFILES_DIR": str(profiles_dir)}
            val_proc = _run(["scripts/validate_skill.py"], env=env)
            assert val_proc.returncode == 0, f"{val_proc.stdout}\n{val_proc.stderr}"

            sel_proc = _run(["scripts/template_tools.py", "select", "--query", "示例园区 施工日志", "--limit", "1"], env=env)
            assert sel_proc.returncode == 0, sel_proc.stderr
            sel_data = json.loads(sel_proc.stdout)
            assert sel_data["profile_id"] == "demo-smart-park"

            gen_proc = _run(
                [
                    "scripts/template_tools.py",
                    "generate",
                    "--query",
                    "示例园区 施工日志",
                    "--output-dir",
                    str(out_dir),
                    "--date-prefix",
                    "20261229",
                    "--replacements",
                    str(repl_path),
                    "--limit",
                    "1",
                ],
                env=env,
            )
            assert gen_proc.returncode == 0, gen_proc.stderr
            assert _sha256(src_docx) == before_hash, "source template must remain immutable"
            manifest = json.loads((out_dir / "template-generation-manifest.json").read_text(encoding="utf-8"))
            out_file = Path(manifest["entries"][0]["output_file"])
            assert out_file.name == "20261229施工日志模板.docx"
            with zipfile.ZipFile(out_file) as zf:
                assert "示例园区一期" in zf.read("word/document.xml").decode("utf-8")

    run_test("static_validation", test_static_validation)
    run_test("external_profile_select_and_generate", test_external_profile_select_and_generate)
    print(json.dumps({"results": results}, ensure_ascii=False, indent=2))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
