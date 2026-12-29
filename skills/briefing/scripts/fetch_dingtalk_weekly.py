#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Read-only DingTalk weekly report period fetcher for the briefing skill.

Dynamically discovers base/table/field IDs, paginates through all records in
`工作周报` (configurable via `--table-name` / `DINGTALK_WEEKLY_TABLE_NAME`), filters strictly to a date window, deduplicates owners by `userId`,
audits empty/missing fields, and emits a clean Markdown or JSON report pack built
strictly from raw user-submitted fields (avoiding secondary AI distortion).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

DEFAULT_DINGTALK_SCRIPTS = Path(__file__).resolve().parents[2] / "dingtalk" / "scripts"
DINGTALK_SCRIPTS = Path(os.environ.get("DINGTALK_CLIENT_DIR") or DEFAULT_DINGTALK_SCRIPTS)
if DINGTALK_SCRIPTS.is_dir() and str(DINGTALK_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(DINGTALK_SCRIPTS))

import dingtalk_client as dc  # noqa: E402

ISO_DATE_RE = re.compile(r"(20\d{2})-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])")
OWNER_HEADER_RE = re.compile(r"【责任人】\s*\r?\n\s*([^\r\n【]+)")


def parse_date_value(value: Any) -> dt.date | None:
    """Parse DingTalk date cell (ISO string or epoch ms/s) to dt.date."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        ts = float(value)
        if ts > 1e11:
            ts /= 1000.0
        try:
            tz = dt.timezone(dt.timedelta(hours=8))
            return dt.datetime.fromtimestamp(ts, tz=tz).date()
        except (OSError, OverflowError, ValueError):
            return None
    if isinstance(value, str):
        m = ISO_DATE_RE.search(value.strip())
        if m:
            try:
                return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
    return None


def extract_richtext(value: Any) -> str:
    """Extract clean text from DingTalk richText dict, string, or list."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, dict):
        for key in ("markdown", "text", "value"):
            if isinstance(value.get(key), str):
                return value[key].strip()
        return json.dumps(value, ensure_ascii=False).strip()
    if isinstance(value, list):
        parts = [extract_richtext(item) for item in value]
        return "\n".join(p for p in parts if p).strip()
    return str(value).strip()


def extract_owner_name_from_summary(summary_text: str) -> str | None:
    """Extract display name from `【责任人】\\n<name>` header in 个人汇总 if present."""
    if not summary_text:
        return None
    m = OWNER_HEADER_RE.search(summary_text)
    if m:
        name = m.group(1).strip()
        if name and len(name) <= 20:
            return name
    return None


def call_table_tool(tool_name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    res = dc.call_gateway("table", "tools/call", {"name": tool_name, "arguments": arguments})
    return dc._extract_tool_data(res)


def find_base(base_name: str) -> tuple[str, str]:
    data = call_table_tool("search_bases", {"query": base_name})
    bases = data.get("bases") or data.get("items") or []
    if not bases:
        raise RuntimeError(f"未找到名称匹配 '{base_name}' 的钉钉多维表格 Base")
    exact = next((b for b in bases if (b.get("baseName") or b.get("name")) == base_name), None)
    chosen = exact or bases[0]
    bid = chosen.get("baseId") or chosen.get("id")
    bname = chosen.get("baseName") or chosen.get("name") or base_name
    if not bid:
        raise RuntimeError(f"Base 响应缺少 baseId: {chosen}")
    return str(bid), str(bname)


def get_table_map(base_id: str) -> dict[str, str]:
    data = call_table_tool("get_tables", {"baseId": base_id})
    tables = data.get("tables") or data.get("items") or []
    mapping: dict[str, str] = {}
    for t in tables:
        tid = t.get("tableId") or t.get("id")
        tname = t.get("tableName") or t.get("name") or t.get("title")
        if tid and tname:
            mapping[str(tname)] = str(tid)
    return mapping


def get_field_map(base_id: str, table_id: str) -> dict[str, dict[str, str]]:
    data = call_table_tool("get_fields", {"baseId": base_id, "tableId": table_id})
    fields = data.get("fields") or data.get("items") or []
    mapping: dict[str, dict[str, str]] = {}
    for f in fields:
        fid = f.get("fieldId") or f.get("id")
        fname = f.get("fieldName") or f.get("name")
        ftype = f.get("type") or f.get("fieldType") or ""
        if fid and fname:
            mapping[str(fname)] = {"fieldId": str(fid), "type": str(ftype)}
    return mapping


def fetch_all_records(base_id: str, table_id: str, field_ids: list[str] | None = None, limit: int = 100) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    cursor: str | None = None
    seen_cursors: set[str] = set()
    while True:
        args: dict[str, Any] = {"baseId": base_id, "tableId": table_id, "limit": limit}
        if field_ids:
            args["fieldIds"] = field_ids
        if cursor:
            args["cursor"] = cursor
        data = call_table_tool("query_records", args)
        batch = data.get("records") or []
        records.extend(batch)
        next_cursor = data.get("nextCursor")
        if not next_cursor or next_cursor in seen_cursors:
            break
        seen_cursors.add(next_cursor)
        cursor = next_cursor
    return records


def pick_field_id(field_map: dict[str, dict[str, str]], candidates: tuple[str, ...]) -> str | None:
    for name in candidates:
        if name in field_map:
            return field_map[name]["fieldId"]
    for name in candidates:
        for fname, info in field_map.items():
            if name in fname:
                return info["fieldId"]
    return None


def build_weekly_pack(
    base_name: str,
    since: dt.date,
    until: dt.date,
    user_id: str | None,
    person_name: str | None,
    include_ai_summary: bool,
    table_name: str = "工作周报",
    ai_summary_table_name: str = "部门周报AI汇总",
) -> dict[str, Any]:
    base_id, resolved_base_name = find_base(base_name)
    tables = get_table_map(base_id)

    weekly_tid = tables.get(table_name)
    if not weekly_tid:
        raise RuntimeError(f"Base '{resolved_base_name}' 中未找到表 '{table_name}'，现有表: {list(tables.keys())}")

    w_fields = get_field_map(base_id, weekly_tid)
    f_date = pick_field_id(w_fields, ("日期",))
    f_owner = pick_field_id(w_fields, ("责任人", "填报人"))
    f_this = pick_field_id(w_fields, ("本周工作",))
    f_next = pick_field_id(w_fields, ("下周计划",))
    f_coord = pick_field_id(w_fields, ("需协调解决的问题", "需协调事项", "协调事项"))
    f_summary = pick_field_id(w_fields, ("个人汇总",))

    if not f_date or not f_owner:
        raise RuntimeError(f"'{table_name}' 缺少必需的日期或责任人字段，当前字段: {list(w_fields.keys())}")

    needed_fids = [fid for fid in (f_date, f_owner, f_this, f_next, f_coord, f_summary) if fid]
    all_raw = fetch_all_records(base_id, weekly_tid, field_ids=needed_fids)

    # First pass across all records to build userId -> display name lookup from 个人汇总 headers
    uid_to_name: dict[str, str] = {}
    for rec in all_raw:
        cells = rec.get("cells") or {}
        uids = sorted(dc.extract_user_ids(cells.get(f_owner)))
        if len(uids) == 1 and f_summary:
            summary_txt = extract_richtext(cells.get(f_summary))
            name = extract_owner_name_from_summary(summary_txt)
            if name and uids[0] not in uid_to_name:
                uid_to_name[uids[0]] = name

    in_window_records: list[dict[str, Any]] = []
    missing_date_ids: list[str] = []
    missing_owner_ids: list[str] = []
    empty_all_ids: list[str] = []
    partial_empty_warnings: list[str] = []
    distinct_owner_ids: dict[str, str] = {}

    for rec in all_raw:
        rec_id = str(rec.get("recordId") or "")
        cells = rec.get("cells") or {}
        rec_date = parse_date_value(cells.get(f_date))
        if rec_date is None:
            missing_date_ids.append(rec_id)
            continue
        if not (since <= rec_date <= until):
            continue

        uids = sorted(dc.extract_user_ids(cells.get(f_owner)))
        summary_name = extract_owner_name_from_summary(extract_richtext(cells.get(f_summary))) if f_summary else None
        resolved_names = [uid_to_name.get(u) or (summary_name if len(uids) == 1 else None) or u for u in uids]

        # Optional personal filter
        if user_id:
            if user_id not in uids:
                continue
        elif person_name:
            if person_name not in resolved_names:
                continue

        if not uids:
            missing_owner_ids.append(rec_id)
        else:
            for u, nm in zip(uids, resolved_names):
                distinct_owner_ids[u] = nm

        this_week = extract_richtext(cells.get(f_this)) if f_this else ""
        next_week = extract_richtext(cells.get(f_next)) if f_next else ""
        coord = extract_richtext(cells.get(f_coord)) if f_coord else ""

        owner_label = "、".join(resolved_names) if resolved_names else "责任人缺失"
        if not this_week and not next_week and not coord:
            empty_all_ids.append(f"{rec_date.isoformat()}/{owner_label}({rec_id})")
        elif not this_week or not next_week:
            missing_cols = [c for c, v in (("本周工作", this_week), ("下周计划", next_week)) if not v]
            partial_empty_warnings.append(f"{rec_date.isoformat()} {owner_label} 缺少{'/'.join(missing_cols)}")

        in_window_records.append({
            "recordId": rec_id,
            "date": rec_date.isoformat(),
            "ownerUserIds": uids,
            "ownerNames": resolved_names,
            "thisWeek": this_week,
            "nextWeek": next_week,
            "coordination": coord,
        })

    in_window_records.sort(key=lambda r: (r["date"], "、".join(r["ownerNames"])))

    ai_summaries: list[dict[str, Any]] = []
    if include_ai_summary and ai_summary_table_name in tables:
        ai_tid = tables[ai_summary_table_name]
        ai_fields = get_field_map(base_id, ai_tid)
        af_date = pick_field_id(ai_fields, ("日期",))
        af_body = pick_field_id(ai_fields, ("周报汇总", "汇总"))
        if af_date and af_body:
            ai_raw = fetch_all_records(base_id, ai_tid, field_ids=[af_date, af_body])
            for rec in ai_raw:
                cells = rec.get("cells") or {}
                d = parse_date_value(cells.get(af_date))
                if d and since <= d <= until:
                    ai_summaries.append({
                        "recordId": str(rec.get("recordId") or ""),
                        "date": d.isoformat(),
                        "summary": extract_richtext(cells.get(af_body)),
                    })
            ai_summaries.sort(key=lambda r: r["date"])

    return {
        "status": "success",
        "meta": {
            "baseName": resolved_base_name,
            "tableName": table_name,
            "baseId": base_id,
            "since": since.isoformat(),
            "until": until.isoformat(),
            "filterUserId": user_id,
            "filterPersonName": person_name,
            "scannedWeeklyRecords": len(all_raw),
            "inWindowRecordCount": len(in_window_records),
            "distinctOwnerCount": len(distinct_owner_ids),
            "owners": [{"userId": u, "name": nm} for u, nm in sorted(distinct_owner_ids.items(), key=lambda kv: kv[1])],
            "knownRosterSize": len(uid_to_name),
            "missingRosterOwners": [
                {"userId": u, "name": nm}
                for u, nm in sorted(uid_to_name.items(), key=lambda kv: kv[1])
                if u not in distinct_owner_ids
            ] if not user_id and not person_name else [],
            "gaps": {
                "missingDateRecordCount": len(missing_date_ids),
                "missingOwnerRecordIds": missing_owner_ids,
                "allEmptyRecords": empty_all_ids,
                "partialEmptyWarnings": partial_empty_warnings,
            },
        },
        "records": in_window_records,
        "aiSummaries": ai_summaries,
    }


def render_markdown(pack: dict[str, Any]) -> str:
    meta = pack["meta"]
    gaps = meta["gaps"]
    owner_names = "、".join(o["name"] for o in meta["owners"]) or "无"
    missing_names = "、".join(o["name"] for o in meta["missingRosterOwners"])

    lines: list[str] = [
        f"# 钉钉周报原始数据事实包（{meta['since']} ~ {meta['until']}）",
        "",
        f"- 来源：`{meta['baseName']}` / `工作周报` (configurable via `--table-name` / `DINGTALK_WEEKLY_TABLE_NAME`)（总扫描 {meta['scannedWeeklyRecords']} 条，周期内 **{meta['inWindowRecordCount']}** 条）",
        f"- 责任人覆盖（按 userId 去重）：**{meta['distinctOwnerCount']}** 人（{owner_names}）",
    ]
    if missing_names:
        lines.append(f"- 历史填报人中本周期未见记录（疑似未填报，供核对）：{missing_names}")

    gap_notes: list[str] = []
    if gaps["missingDateRecordCount"]:
        gap_notes.append(f"全表缺日期记录 {gaps['missingDateRecordCount']} 条")
    if gaps["missingOwnerRecordIds"]:
        gap_notes.append(f"缺责任人 {len(gaps['missingOwnerRecordIds'])} 条")
    if gaps["allEmptyRecords"]:
        gap_notes.append(f"三项正文全空：{', '.join(gaps['allEmptyRecords'])}")
    if gaps["partialEmptyWarnings"]:
        gap_notes.append("部分字段空：" + "；".join(gaps["partialEmptyWarnings"]))
    lines.append("- 数据完整度核验：" + ("；".join(gap_notes) if gap_notes else "无异常空字段"))
    lines.append("")

    lines.append("## 1. 原始周报记录（不含自动拼接个人汇总）")
    if not pack["records"]:
        lines.append("- 本周期内无匹配原始周报记录。")
    else:
        for idx, rec in enumerate(pack["records"], 1):
            owner_str = "、".join(rec["ownerNames"]) if rec["ownerNames"] else "责任人缺失"
            uid_str = ",".join(rec["ownerUserIds"]) if rec["ownerUserIds"] else "none"
            lines.append(f"### {idx}. {rec['date']} | {owner_str}（userId={uid_str}）")
            lines.append(f"- **本周工作**：\n{rec['thisWeek'] or '（空）'}")
            lines.append(f"- **下周计划**：\n{rec['nextWeek'] or '（空）'}")
            lines.append(f"- **需协调解决的问题**：\n{rec['coordination'] or '（空）'}")
            lines.append("")

    if pack["aiSummaries"]:
        lines.append("## 2. 部门周报AI汇总（仅作查漏与交叉核对，不直接成稿）")
        for item in pack["aiSummaries"]:
            lines.append(f"### {item['date']} AI 汇总")
            lines.append(item["summary"] or "（空）")
            lines.append("")

    return "\n".join(lines)


def main() -> int:
    today = dt.date.today()
    parser = argparse.ArgumentParser(description="按日期窗口一键拉取钉钉《售前交付周报》原始记录并统计覆盖率（只读）")
    parser.add_argument("--since", help="起始日期 YYYY-MM-DD（默认截止日前 6 天）")
    parser.add_argument("--until", default=today.isoformat(), help="截止日期 YYYY-MM-DD（默认今日）")
    parser.add_argument("--base-name", default=os.environ.get("DINGTALK_WEEKLY_BASE_NAME", "项目管理"), help="目标 Base 名称（可通过 DINGTALK_WEEKLY_BASE_NAME 配置）")
    parser.add_argument("--table-name", default=os.environ.get("DINGTALK_WEEKLY_TABLE_NAME", "工作周报"), help="目标周报表名（可通过 DINGTALK_WEEKLY_TABLE_NAME 配置）")
    parser.add_argument("--ai-summary-table", default=os.environ.get("DINGTALK_AI_SUMMARY_TABLE_NAME", "部门周报AI汇总"), help="可选 AI 汇总表名")
    parser.add_argument("--user-id", help="可选：按 userId 精确筛选个人记录")
    parser.add_argument("--person-name", help="可选：按解析出的责任人姓名精确筛选（建议优先 --user-id）")
    parser.add_argument("--include-ai-summary", action="store_true", help="可选：显式附带读取《部门周报AI汇总》（默认不读取，避免二次 AI 汇总失真）")
    parser.add_argument("--format", choices=("markdown", "json"), default="markdown", help="输出格式")
    args = parser.parse_args()

    until_date = parse_date_value(args.until)
    if not until_date:
        print(f"[ERROR] 无效 --until 日期: {args.until}", file=sys.stderr)
        return 1
    since_date = parse_date_value(args.since) if args.since else (until_date - dt.timedelta(days=6))
    if not since_date:
        print(f"[ERROR] 无效 --since 日期: {args.since}", file=sys.stderr)
        return 1
    if since_date > until_date:
        print(f"[ERROR] --since ({since_date}) 不能晚于 --until ({until_date})", file=sys.stderr)
        return 1

    print(f"[INFO] 正在拉取钉钉《{args.base_name}》周期 {since_date} ~ {until_date} 周报...", file=sys.stderr)
    try:
        pack = build_weekly_pack(
            base_name=args.base_name,
            since=since_date,
            until=until_date,
            user_id=args.user_id,
            person_name=args.person_name,
            include_ai_summary=args.include_ai_summary,
            table_name=args.table_name,
            ai_summary_table_name=args.ai_summary_table,
        )
    except Exception as exc:
        print(f"[ERROR] 钉钉周报拉取失败: {exc}", file=sys.stderr)
        return 1

    if args.format == "json":
        print(json.dumps(pack, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(pack))
    return 0


if __name__ == "__main__":
    sys.exit(main())
