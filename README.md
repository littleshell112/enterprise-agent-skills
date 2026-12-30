# enterprise-agent-skills

English | [简体中文](README.zh-CN.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](https://www.python.org/downloads/)
[![Agent Skills: 14](https://img.shields.io/badge/Agent_Skills-14-green.svg)](#included-skills-14)

A reusable collection of **14 core Agent Skills** built for enterprise presales, project managers, and delivery teams — covering the full workflow from document parsing, grant & solution proposals, bidding & tendering, and Word/PPT/acceptance deliverables to client communication and project governance (MIT-licensed, fully sanitized, zero hardcoded credentials).

Each skill follows the standard `skills/<name>/SKILL.md` layout and works with Claude Code, Codex, Cursor, Antigravity IDE, and the `npx skills` CLI.

## Included Skills (14)

| Stage | Skill | Summary | Requirements | Status |
| :--- | :--- | :--- | :--- | :--- |
| **Ingestion & Parsing** | [`markitdown`](skills/markitdown/SKILL.md) | Offline batch conversion of Office files, emails, archives, and ebooks to Markdown (wraps Microsoft MarkItDown) | Python 3.11+, `markitdown[all]` (PEP 723) | Ready |
| **Proposals & Grants** | [`grant-proposal-kit`](skills/grant-proposal-kit/SKILL.md) | Drafting and reviewing government R&D/fiscal grant proposals, scoring-rubric breakdown, and read-only word-count checks | Python 3.11+ stdlib | Ready |
| **Proposals & Grants** | [`gov-enterprise-scheme`](skills/gov-enterprise-scheme/SKILL.md) | End-to-end or modular government/enterprise solution drafting, deepening, review, and read-only structure/budget checks | Python 3.11+ stdlib | Ready |
| **Bidding & Tendering** | [`bid-lifecycle`](skills/bid-lifecycle/SKILL.md) | Full-lifecycle bidding guide: procurement requirement drafting & compliance review, bid preparation & evaluation, and Excel 3-sheet alignment checks | Python 3.11+, `openpyxl` (PEP 723, audit script only) | Ready |
| **Docs & Decks** | [`docx-pipeline`](skills/docx-pipeline/SKILL.md) | Markdown-to-Word conversion, DOCX formatting standardization, H1–H8 auto-numbering/TOC, and automated visual QA | Pandoc ≥3.0, `python-docx` (PEP 723); auto-TOC requires Windows Word | Ready |
| **Docs & Decks** | [`ppt-page-draft`](skills/ppt-page-draft/SKILL.md) | Converts proposals or meeting notes into dual-section Markdown slide scripts (on-slide copy + speaker notes) | Prompt only | Ready |
| **Docs & Decks** | [`ppt-rules`](skills/ppt-rules/SKILL.md) | Layout and anti-wrap quality gates when handing Markdown slide drafts to `ppt-master` | Requires [`ppt-master`](https://github.com/hugohe3/ppt-master) | Ready |
| **Delivery & QA** | [`test-report-writer`](skills/test-report-writer/SKILL.md) | Drafting, populating, or reviewing software test and security assessment reports (3 modes, zero fabricated data) | Prompt only | Ready |
| **Delivery & QA** | [`expense-gen`](skills/expense-gen/SKILL.md) | Summarizes Excel expense sheets (`.xlsx`/`.xlsm`) into itemized and consolidated Markdown reimbursement notes | Python 3.11+, `openpyxl` (PEP 723) | Ready |
| **Project Management** | [`pm-skills-agent`](skills/pm-skills-agent/SKILL.md) | PMBOK 6th Edition 5-process-group governance, deliverable specs, risk/change logs, and external template packs | Python 3.11+ stdlib | Ready |
| **Collaboration** | [`client-diplomat`](skills/client-diplomat/SKILL.md) | Drafts or reviews B2B and government client messages with clear facts, ownership, and delivery boundaries | Prompt only | Ready |
| **Collaboration** | [`dingtalk`](skills/dingtalk/SKILL.md) | Unified CLI for DingTalk Docs, AI Tables, Directory, and Calendar (with delete-action circuit breakers) | Python 3.11+ stdlib + `.env` | Config needed |
| **Collaboration** | [`briefing`](skills/briefing/SKILL.md) | Personal/team weekly reports, executive monthly drafts, and monthly self-reviews (collection + contract validation) | Python 3.11+ stdlib | Config needed |
| **Memory Governance** | [`memory-dream`](skills/memory-dream/SKILL.md) | Read-only health audits, broken-link checks, and offline curation for local Markdown memory & contact stores | Python 3.11+ stdlib (optional [`MemDock`](https://github.com/littleshell112/MemDock)) | Ready |

## External Prerequisites & Companion Repos

- **[`littleshell112/MemDock`](https://github.com/littleshell112/MemDock)**: Local-first Markdown memory MCP server; pairs cleanly with `memory-dream`.
- **[`hugohe3/ppt-master`](https://github.com/hugohe3/ppt-master)** (MIT): PPTX generation engine. Its source code and templates are not vendored here — install it upstream before using `ppt-rules`.

> Note: `bid-lifecycle` was previously maintained solely at [`littleshell112/bid-lifecycle`](https://github.com/littleshell112/bid-lifecycle) and is now also bundled in sanitized form at [`skills/bid-lifecycle/`](skills/bid-lifecycle/SKILL.md).

## Quick Install

```bash
# Install the entire collection
npx skills add littleshell112/enterprise-agent-skills

# Install individual skills on demand
npx skills add littleshell112/enterprise-agent-skills --skill docx-pipeline
npx skills add littleshell112/enterprise-agent-skills --skill grant-proposal-kit
```

## Public / Private Separation (Recommended)

Keep this repository as a **clean, generic core layer** and store organization-specific settings in external workspace configs or `.env`:

1. Copy [`.env.example`](.env.example) to `.env` in your workspace root and populate your values (`DINGTALK_MCP_*_URL`, `EXPENSE_DEFAULT_COMPANY`, `BRIEFING_DEFAULT_OWNER`, `PM_PROFILES_DIR`, etc.).
2. Mount project-specific controlled template packs for `pm-skills-agent` via `PM_PROFILES_DIR` (see [`skills/pm-skills-agent/reference/project-profiles.example.md`](skills/pm-skills-agent/reference/project-profiles.example.md)).
3. Sample project JSON configs for `gov-enterprise-scheme` and `memory-dream` are provided in [`examples/configs/`](examples/configs/).
4. Minimal optional MCP plugin configs for `mineru` and `drawio` are provided in [`examples/mcp-plugins/`](examples/mcp-plugins/).

## Security & Validation

`scripts/check_repo.py` scans both plain-text files and embedded XML metadata inside Office ZIP packages (`.dotm`/`.docx`/`.xlsx`/`.pptx`):

```bash
uv run --no-project python scripts/check_repo.py
uv run --no-project python scripts/check_repo.py --denylist-file denylist.local.txt

uv run skills/bid-lifecycle/scripts/audit_tender_workbook.py --help
uv run --with openpyxl python -m unittest discover -s skills/bid-lifecycle/tests -v

uv run --no-project python -m unittest discover -s skills/dingtalk/tests
uv run --no-project python -m unittest discover -s skills/briefing/tests
uv run --no-project python -m unittest discover -s skills/memory-dream/tests
uv run --no-project python skills/briefing/scripts/validate_contract.py
uv run --no-project python skills/pm-skills-agent/scripts/validate_skill.py
uv run --no-project python skills/pm-skills-agent/scripts/test_skill_usability.py
```

## License

[MIT](LICENSE) © 2026 littleshell112
