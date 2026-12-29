# Security Policy

## Credential & Privacy Rules

This repository intentionally contains **zero** embedded API keys, gateway tokens, internal URLs, real customer names, employer brand assets, or personal local paths.

- All runtime credentials (such as DingTalk MCP Gateway URLs or MinerU API tokens) must be provided via environment variables or a git-ignored `.env` file.
- High-risk destructive operations in `skills/dingtalk/scripts/dingtalk_client.py` (such as `delete_*`, `remove_org_*`, `remove_permission`, `transfer_owner`, and `revert_doc_version`) are blocked by code-level safety guards.
- Scripts in `gov-enterprise-scheme`, `memory-dream`, and `briefing` are designed to run in read-only mode (never silently mutating source notes, tables, or Excel originals).

## Reporting Issues

If you discover a leaked secret, privacy issue, or safety bypass in this repository, please open a private security advisory on GitHub instead of posting details in a public issue.

## Local Secret & Privacy Gate

Before opening a Pull Request, run:

```bash
uv run --no-project python scripts/check_repo.py
```

You can optionally supply a private, git-ignored local denylist file (`--denylist-file denylist.local.txt`) to catch employer, project, or personal terms before publishing changes.
