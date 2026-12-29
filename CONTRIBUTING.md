# Contributing

Thank you for contributing to `enterprise-agent-skills`!

## Guidelines

1. **Sanitized synthetic examples only**: Never include real employer names, internal OA/system names, real colleague/customer names, contract amounts, absolute local user paths, or credentials.
2. **Skill structure**: Place each skill at `skills/<skill-name>/SKILL.md` with YAML frontmatter containing at least `name` and `description`. Keep optional scripts in `scripts/`, detailed manuals in `references/`, tests in `tests/`, and evaluations in `evals/`.
3. **Python conventions**:
   - Require Python 3.11+ with explicit UTF-8 (no BOM) and LF line endings.
   - Prefer standard library dependencies; if a third-party package is needed, declare it with a PEP 723 `# /// script` header so `uv run` works without manual virtualenvs.
   - Use relative paths (`pathlib`), `argparse`, and `[INFO]` / `[WARN]` / `[ERROR]` logging.
4. **Keep third-party repos out**: Reference external skills/repos (such as `hugohe3/ppt-master` or `littleshell112/MemDock`) in documentation instead of vendoring them.

## Verification Checklist

```bash
uv run --no-project python scripts/check_repo.py
uv run --no-project python -m unittest discover -s skills/dingtalk/tests
uv run --no-project python -m unittest discover -s skills/briefing/tests
uv run --no-project python -m unittest discover -s skills/memory-dream/tests
uv run --no-project python skills/briefing/scripts/validate_contract.py
```
