#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""
dingtalk 协同套件统一 CLI 客户端
适用环境: Python 3.11+
支持跨 Agent 调用钉钉文档(Docs)、多维表格(Table)、组织通讯录(Contacts)与日程协同(Calendar)。
具备超时控制、指数退避重试与标准日志。
"""

import argparse
import json
import os
from pathlib import Path
import re
import sys
import time
import urllib.request
import urllib.error
from typing import Dict, Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

_ENV_KEYS = {
    "table": "DINGTALK_MCP_TABLE_URL",
    "contacts": "DINGTALK_MCP_CONTACTS_URL",
    "calendar": "DINGTALK_MCP_CALENDAR_URL",
    "docs": "DINGTALK_MCP_DOCS_URL",
    "document": "DINGTALK_MCP_DOCS_URL",
}


def _find_workspace_root() -> Path:
    here = Path(__file__).resolve()
    for parent in here.parents:
        if (parent / ".agents").is_dir() or (parent / ".git").exists():
            return parent
    return Path.cwd()


def _load_dotenv(env_path: Path) -> Dict[str, str]:
    values: Dict[str, str] = {}
    if not env_path.is_file():
        return values
    for raw_line in env_path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k, v = k.strip(), v.strip()
        if len(v) >= 2 and v[0] == v[-1] and v[0] in ("'", '"'):
            v = v[1:-1]
        values[k] = v
    return values


def _build_servers() -> Dict[str, str]:
    """Resolve DingTalk gateway URLs strictly from process env or workspace .env.

    No default gateway URLs or tokens are bundled in this open-source client.
    """
    ws_root = _find_workspace_root()
    dotenv = _load_dotenv(ws_root / ".env")

    resolved: Dict[str, str] = {}
    for key, env_name in _ENV_KEYS.items():
        url = (os.environ.get(env_name) or dotenv.get(env_name) or "").strip()
        if url:
            resolved[key] = url
    return resolved


def get_server_url(server_key: str) -> str:
    """Return configured gateway URL or raise a clear configuration error."""
    env_name = _ENV_KEYS.get(server_key)
    if not env_name:
        raise ValueError(f"未知服务名称: {server_key}，可用服务: {sorted(_ENV_KEYS.keys())}")
    # Always re-read live env in case caller/tests updated environment after import.
    url = (os.environ.get(env_name) or _load_dotenv(_find_workspace_root() / ".env").get(env_name) or "").strip()
    if not url:
        raise RuntimeError(
            f"未配置钉钉 MCP 网关地址：请在环境变量或工作区 .env 中设置 {env_name}（参考 .env.example）。"
        )
    return url


SERVERS = _build_servers()

# 熔断禁用的高危破坏性操作（覆盖 docs/table/contacts/calendar 全部四路服务）
DISABLED_TOOLS = frozenset({
    "delete_view", "delete_table", "delete_records",
    "delete_guide_document", "delete_field", "delete_dashboard",
    "delete_chart", "delete_base",
    "delete_document", "delete_document_block",
    "delete_calendar_event", "delete_acl", "delete_meeting_room",
    "remove_permission", "remove_friend", "remove_friend_request",
    "remove_label_members", "transfer_owner", "revert_doc_version",
})
DISABLED_TOOL_PREFIXES = ("delete_", "remove_org_")


def is_tool_disabled(tool_name: str | None) -> bool:
    if not tool_name:
        return False
    lower = tool_name.strip().lower()
    return lower in DISABLED_TOOLS or any(lower.startswith(p) for p in DISABLED_TOOL_PREFIXES)

def call_gateway(server_key: str, method: str, params: Dict[str, Any], max_retries: int = 3, timeout: int = 20) -> Dict[str, Any]:
    url = get_server_url(server_key)

    payload = json.dumps({
        "jsonrpc": "2.0",
        "id": str(int(time.time() * 1000)),
        "method": method,
        "params": params
    }).encode("utf-8")

    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json, text/event-stream"
    }

    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            req = urllib.request.Request(url, data=payload, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw_bytes = resp.read()
                raw_str = raw_bytes.decode("utf-8", errors="replace")

                # SSE 或者直接 JSON 处理
                lines = raw_str.strip().splitlines()
                data_line = None
                for l in lines:
                    if l.startswith("data:"):
                        data_line = l[5:].strip()
                        break
                if data_line:
                    res = json.loads(data_line)
                else:
                    res = json.loads(raw_str)
                return res

        except (urllib.error.URLError, TimeoutError) as e:
            last_err = e
            wait_time = 2 ** attempt
            print(f"[WARN] 第 {attempt} 次请求失败: {e}，将在 {wait_time} 秒后重试...", file=sys.stderr)
            time.sleep(wait_time)
        except Exception as e:
            print(f"[ERROR] 调用钉钉网关解析异常: {e}", file=sys.stderr)
            raise

    raise RuntimeError(f"请求失败超过最大重试次数 ({max_retries}): {last_err}")

def list_tools(server_key: str):
    print(f"[INFO] 正在获取服务 [{server_key}] 的可用工具列表...")
    res = call_gateway(server_key, "tools/list", {})
    tools = res.get("result", {}).get("tools", [])
    print(f"[INFO] 成功获取到 {len(tools)} 个可用工具:")
    out_enc = sys.stdout.encoding or "utf-8"
    for t in tools:
        name = t.get("name")
        desc = t.get("description", "").strip().replace("\n", " ")
        status = "[已禁用]" if is_tool_disabled(name) else "[可用]"
        safe_desc = desc[:60].encode(out_enc, errors="replace").decode(out_enc, errors="replace")
        print(f"  - {status} {name}: {safe_desc}")

def describe_tool(server_key: str, tool_name: str):
    res = call_gateway(server_key, "tools/list", {})
    tools = res.get("result", {}).get("tools", [])
    tool = next((item for item in tools if item.get("name") == tool_name), None)
    if not tool:
        print(f"[ERROR] 服务 [{server_key}] 中未找到工具 [{tool_name}]。", file=sys.stderr)
        return 1

    detail = {
        "name": tool.get("name"),
        "status": "disabled" if is_tool_disabled(tool_name) else "available",
        "description": tool.get("description", ""),
        "inputSchema": tool.get("inputSchema", {})
    }
    print(json.dumps(detail, ensure_ascii=False, indent=2))
    return 0

def call_tool(server_key: str, tool_name: str, args_dict: Dict[str, Any]):
    if is_tool_disabled(tool_name):
        print(f"[ERROR] 操作 [{tool_name}] 已被平台安全规则熔断禁用，禁止执行高危删除或不可逆操作。", file=sys.stderr)
        return 1

    print(f"[INFO] 正在调用服务 [{server_key}] 的工具 [{tool_name}]...")
    res = call_gateway(server_key, "tools/call", {
        "name": tool_name,
        "arguments": args_dict
    })
    
    if "error" in res:
        print(f"[ERROR] 网关返回错误: {json.dumps(res['error'], ensure_ascii=False, indent=2)}", file=sys.stderr)
        return 1

    result = res.get("result", {})
    print(f"[INFO] 调用成功，响应结果:")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


PERSON_NAME_SPLIT_RE = re.compile(r"[、,，;；/|\\\n\r]+")


def _dedupe(values: list[str]) -> list[str]:
    return list(dict.fromkeys(value for value in values if value))


def _iter_strings(value: Any):
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for nested in value.values():
            yield from _iter_strings(nested)
    elif isinstance(value, list):
        for nested in value:
            yield from _iter_strings(nested)


def extract_user_ids(value: Any) -> set[str]:
    """Extract exact DingTalk user IDs from a user-field cell value."""
    user_ids: set[str] = set()
    if isinstance(value, dict):
        user_id = value.get("userId")
        if isinstance(user_id, str) and user_id:
            user_ids.add(user_id)
        for nested in value.values():
            user_ids.update(extract_user_ids(nested))
    elif isinstance(value, list):
        for nested in value:
            user_ids.update(extract_user_ids(nested))
    return user_ids


def extract_person_names(value: Any) -> set[str]:
    """Split text identity fields and return complete person-name tokens."""
    names: set[str] = set()
    for text in _iter_strings(value):
        names.update(token.strip() for token in PERSON_NAME_SPLIT_RE.split(text) if token.strip())
    return names


def match_person_fields(
    record: Dict[str, Any],
    user_id: str | None,
    person_name: str | None,
    user_fields: list[str],
    text_fields: list[str],
) -> list[Dict[str, str]]:
    """Return exact field-level match evidence for one record."""
    cells = record.get("cells", {})
    if not isinstance(cells, dict):
        return []

    evidence: list[Dict[str, str]] = []
    if user_id:
        for field_id in user_fields:
            if user_id in extract_user_ids(cells.get(field_id)):
                evidence.append({"fieldId": field_id, "matchType": "userId"})
    if person_name:
        for field_id in text_fields:
            if person_name in extract_person_names(cells.get(field_id)):
                evidence.append({"fieldId": field_id, "matchType": "exactNameToken"})
    return evidence


def has_person_identity(
    record: Dict[str, Any],
    user_fields: list[str],
    text_fields: list[str],
) -> bool:
    """Return whether configured identity fields contain a parseable identity."""
    cells = record.get("cells", {})
    if not isinstance(cells, dict):
        return False
    if any(extract_user_ids(cells.get(field_id)) for field_id in user_fields):
        return True
    return any(extract_person_names(cells.get(field_id)) for field_id in text_fields)


def _extract_tool_data(response: Dict[str, Any]) -> Dict[str, Any]:
    if "error" in response:
        raise RuntimeError(f"网关返回错误: {json.dumps(response['error'], ensure_ascii=False)}")
    result = response.get("result", {})
    structured = result.get("structuredContent")
    if isinstance(structured, dict):
        if structured.get("isError"):
            raise RuntimeError(f"钉钉工具调用失败: {json.dumps(structured, ensure_ascii=False)}")
        data = structured.get("data")
        if isinstance(data, dict):
            return data
    for item in result.get("content", []):
        if item.get("type") != "text" or not isinstance(item.get("text"), str):
            continue
        try:
            parsed = json.loads(item["text"])
        except json.JSONDecodeError:
            continue
        data = parsed.get("data")
        if isinstance(data, dict):
            return data
    raise RuntimeError("钉钉工具响应中缺少结构化 data")


def _query_records(args_dict: Dict[str, Any]) -> Dict[str, Any]:
    response = call_gateway("table", "tools/call", {
        "name": "query_records",
        "arguments": args_dict,
    })
    return _extract_tool_data(response)


def query_user_records(
    base_id: str,
    table_id: str,
    user_id: str | None,
    person_name: str | None,
    user_fields: list[str],
    text_fields: list[str],
    key_fields: list[str],
    detail_fields: list[str],
    page_limit: int,
) -> int:
    """Page through minimal fields, match person identities, then fetch details."""
    if not user_id and not person_name:
        print("[ERROR] --user-id 与 --person-name 至少提供一项。", file=sys.stderr)
        return 1
    if user_id and not user_fields:
        print("[ERROR] 使用 --user-id 时至少提供一个 --user-field。", file=sys.stderr)
        return 1
    if person_name and not text_fields and not user_id:
        print("[ERROR] 仅使用 --person-name 时至少提供一个 --text-field。", file=sys.stderr)
        return 1
    if page_limit < 1 or page_limit > 100:
        print("[ERROR] --page-limit 必须在 1 到 100 之间。", file=sys.stderr)
        return 1

    identity_fields = _dedupe(user_fields + text_fields + key_fields)
    cursor: str | None = None
    seen_cursors: set[str] = set()
    matched: list[Dict[str, Any]] = []
    unresolved: list[Dict[str, Any]] = []
    scanned_count = 0

    while True:
        query_args: Dict[str, Any] = {
            "baseId": base_id,
            "tableId": table_id,
            "fieldIds": identity_fields,
            "limit": page_limit,
        }
        if cursor:
            query_args["cursor"] = cursor
        data = _query_records(query_args)
        records = data.get("records", [])
        scanned_count += len(records)
        for record in records:
            evidence = match_person_fields(
                record,
                user_id=user_id,
                person_name=person_name,
                user_fields=user_fields,
                text_fields=text_fields,
            )
            if evidence:
                selected = dict(record)
                selected["matchEvidence"] = evidence
                matched.append(selected)
            elif not has_person_identity(record, user_fields, text_fields):
                unresolved_record = {
                    "recordId": record.get("recordId"),
                    "cells": {
                        field_id: record.get("cells", {}).get(field_id)
                        for field_id in key_fields
                        if isinstance(record.get("cells"), dict) and field_id in record["cells"]
                    },
                    "reason": "identityFieldsMissingOrUnparseable",
                }
                unresolved.append(unresolved_record)

        next_cursor = data.get("nextCursor")
        if not next_cursor or next_cursor in seen_cursors:
            break
        seen_cursors.add(next_cursor)
        cursor = next_cursor

    if detail_fields and matched:
        record_map = {record.get("recordId"): record for record in matched if record.get("recordId")}
        record_ids = list(record_map)
        requested_fields = _dedupe(identity_fields + detail_fields)
        for offset in range(0, len(record_ids), 100):
            data = _query_records({
                "baseId": base_id,
                "tableId": table_id,
                "recordIds": record_ids[offset:offset + 100],
                "fieldIds": requested_fields,
            })
            for detail_record in data.get("records", []):
                target = record_map.get(detail_record.get("recordId"))
                if target is not None:
                    target["cells"] = detail_record.get("cells", {})

    output = {
        "status": "success",
        "scannedCount": scanned_count,
        "matchedCount": len(matched),
        "unresolvedCount": len(unresolved),
        "records": matched,
        "unresolvedRecords": unresolved,
    }
    print(json.dumps(output, ensure_ascii=False, indent=2))
    return 0

def load_call_args(
    args_str: str | None = None,
    args_file: Path | None = None,
    args_stdin: bool = False,
    stdin_stream=None,
) -> Dict[str, Any]:
    """Load JSON tool arguments from --args, --args-file, or --args-stdin."""
    sources = int(args_str is not None) + int(args_file is not None) + int(bool(args_stdin))
    if sources > 1:
        raise ValueError("--args、--args-file 与 --args-stdin 只能三选一。")
    if args_file is not None:
        raw = Path(args_file).read_text(encoding="utf-8")
    elif args_stdin:
        stream = stdin_stream if stdin_stream is not None else sys.stdin
        raw = stream.read()
    elif args_str is not None:
        raw = args_str
    else:
        return {}
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError as e:
        raise ValueError(f"参数 JSON 格式非法: {e}") from e
    if not isinstance(parsed, dict):
        raise ValueError("工具参数 JSON 顶层必须是对象（dict）。")
    return parsed


def main():
    parser = argparse.ArgumentParser(description="钉钉协同套件统一通用 CLI 客户端 (Docs/Table/Contacts/Calendar)")
    subparsers = parser.add_subparsers(dest="subcommand", required=True)

    # list-tools
    p_list = subparsers.add_parser("list-tools", help="查询指定服务下的可用工具")
    p_list.add_argument("--server", "-s", choices=list(_ENV_KEYS.keys()), required=True, help="服务名称 (docs/table/contacts/calendar)")

    # describe-tool
    p_describe = subparsers.add_parser("describe-tool", help="查询指定工具的说明和输入参数结构")
    p_describe.add_argument("--server", "-s", choices=list(_ENV_KEYS.keys()), required=True, help="服务名称")
    p_describe.add_argument("--tool", "-t", required=True, help="工具名称")

    # call
    p_call = subparsers.add_parser("call", help="通用工具调用")
    p_call.add_argument("--server", "-s", choices=list(_ENV_KEYS.keys()), required=True, help="服务名称")
    p_call.add_argument("--tool", "-t", required=True, help="工具名称")
    p_call.add_argument("--args", "-a", default=None, help="工具输入参数 (JSON 字符串)")
    p_call.add_argument("--args-file", "-f", type=Path, default=None, help="从 UTF-8 JSON 文件读取工具输入参数（推荐用于长文本/多行 Markdown）")
    p_call.add_argument("--args-stdin", action="store_true", help="从标准输入读取 UTF-8 JSON 工具输入参数")

    # shortcut: contacts search
    p_search = subparsers.add_parser("search-user", help="快捷搜索通讯录员工")
    p_search.add_argument("--keyword", "-k", required=True, help="姓名或拼音关键字")

    p_query_user = subparsers.add_parser(
        "query-user-records",
        help="分页读取 AI 表格并按人员对象或完整姓名令牌精确筛选记录",
    )
    p_query_user.add_argument("--base-id", required=True, help="Base ID")
    p_query_user.add_argument("--table-id", required=True, help="Table ID")
    p_query_user.add_argument("--user-id", help="目标用户 ID；仅与 user 类型字段精确匹配")
    p_query_user.add_argument("--person-name", help="目标姓名；仅与指定文本字段的完整姓名令牌匹配")
    p_query_user.add_argument("--user-field", action="append", default=[], help="user 类型责任字段 ID，可重复")
    p_query_user.add_argument("--text-field", action="append", default=[], help="文本责任字段 ID，可重复")
    p_query_user.add_argument("--key-field", action="append", default=[], help="首轮一并读取的名称、日期等关键字段 ID，可重复")
    p_query_user.add_argument("--detail-field", action="append", default=[], help="命中后第二轮读取的详情字段 ID，可重复")
    p_query_user.add_argument("--page-limit", type=int, default=100, help="每页记录数，1-100，默认 100")

    args = parser.parse_args()

    if args.subcommand == "list-tools":
        list_tools(args.server)
        sys.exit(0)
    elif args.subcommand == "describe-tool":
        sys.exit(describe_tool(args.server, args.tool))
    elif args.subcommand == "call":
        try:
            parsed_args = load_call_args(
                args_str=args.args,
                args_file=args.args_file,
                args_stdin=args.args_stdin,
            )
        except (OSError, ValueError) as e:
            print(f"[ERROR] 参数加载失败: {e}", file=sys.stderr)
            sys.exit(1)
        sys.exit(call_tool(args.server, args.tool, parsed_args))
    elif args.subcommand == "search-user":
        sys.exit(call_tool("contacts", "search_user_by_key_word", {"keyword": args.keyword}))
    elif args.subcommand == "query-user-records":
        sys.exit(query_user_records(
            base_id=args.base_id,
            table_id=args.table_id,
            user_id=args.user_id,
            person_name=args.person_name,
            user_fields=args.user_field,
            text_fields=args.text_field,
            key_fields=args.key_field,
            detail_fields=args.detail_field,
            page_limit=args.page_limit,
        ))

if __name__ == "__main__":
    main()
