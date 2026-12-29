#!/usr/bin/env python3
"""Unit tests for deterministic DingTalk person-field matching."""

from __future__ import annotations

import importlib.util
import io
import json
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock


CLIENT_PATH = Path(__file__).resolve().parents[1] / "scripts" / "dingtalk_client.py"
SPEC = importlib.util.spec_from_file_location("dingtalk_client", CLIENT_PATH)
assert SPEC and SPEC.loader
CLIENT = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(CLIENT)


class PersonFieldMatchingTests(unittest.TestCase):
    def test_exact_user_id_matches_multi_user_field(self):
        record = {
            "cells": {
                "owner": [
                    {"userId": "another-user"},
                    {"userId": "target-user"},
                ]
            }
        }
        evidence = CLIENT.match_person_fields(
            record,
            user_id="target-user",
            person_name=None,
            user_fields=["owner"],
            text_fields=[],
        )
        self.assertEqual(evidence, [{"fieldId": "owner", "matchType": "userId"}])

    def test_wrong_user_id_does_not_match(self):
        record = {"cells": {"owner": [{"userId": "another-user"}]}}
        evidence = CLIENT.match_person_fields(
            record,
            user_id="target-user",
            person_name=None,
            user_fields=["owner"],
            text_fields=[],
        )
        self.assertEqual(evidence, [])

    def test_text_name_uses_complete_tokens(self):
        record = {"cells": {"sales": "张三、李四/王五"}}
        evidence = CLIENT.match_person_fields(
            record,
            user_id=None,
            person_name="张三",
            user_fields=[],
            text_fields=["sales"],
        )
        self.assertEqual(evidence, [{"fieldId": "sales", "matchType": "exactNameToken"}])

    def test_text_name_rejects_substring(self):
        record = {"cells": {"sales": "张三丰、李四"}}
        evidence = CLIENT.match_person_fields(
            record,
            user_id=None,
            person_name="张三",
            user_fields=[],
            text_fields=["sales"],
        )
        self.assertEqual(evidence, [])

    def test_missing_or_malformed_cells_do_not_match(self):
        for record in ({}, {"cells": None}, {"cells": {"owner": None}}):
            with self.subTest(record=record):
                evidence = CLIENT.match_person_fields(
                    record,
                    user_id="target-user",
                    person_name="张三",
                    user_fields=["owner"],
                    text_fields=["sales"],
                )
                self.assertEqual(evidence, [])

    def test_query_user_records_follows_pagination(self):
        pages = [
            {
                "records": [
                    {"recordId": "one", "cells": {"owner": [{"userId": "target-user"}]}},
                    {"recordId": "two", "cells": {"owner": [{"userId": "other-user"}]}},
                ],
                "nextCursor": "cursor-2",
            },
            {
                "records": [
                    {"recordId": "three", "cells": {"owner": [{"userId": "target-user"}]}},
                ]
            },
        ]
        output = io.StringIO()
        with mock.patch.object(CLIENT, "_query_records", side_effect=pages) as query_mock:
            with redirect_stdout(output):
                exit_code = CLIENT.query_user_records(
                    base_id="base",
                    table_id="table",
                    user_id="target-user",
                    person_name=None,
                    user_fields=["owner"],
                    text_fields=[],
                    key_fields=[],
                    detail_fields=[],
                    page_limit=2,
                )
        result = json.loads(output.getvalue())
        self.assertEqual(exit_code, 0)
        self.assertEqual(result["scannedCount"], 3)
        self.assertEqual(result["matchedCount"], 2)
        self.assertEqual(query_mock.call_count, 2)
        self.assertEqual(query_mock.call_args_list[1].args[0]["cursor"], "cursor-2")


class SafetyAndArgsLoadingTests(unittest.TestCase):
    def test_disabled_tools_block_all_four_servers_destructive_ops(self):
        blocked = [
            "delete_document",
            "delete_document_block",
            "delete_records",
            "delete_calendar_event",
            "delete_acl",
            "delete_meeting_room",
            "delete_custom_future_item",
            "remove_permission",
            "remove_friend",
            "remove_org_apply",
            "remove_org_ext_attrs",
            "transfer_owner",
            "revert_doc_version",
        ]
        for tool in blocked:
            with self.subTest(tool=tool):
                self.assertTrue(CLIENT.is_tool_disabled(tool))
                self.assertEqual(CLIENT.call_tool("docs", tool, {}), 1)

    def test_safe_and_normal_tools_remain_allowed(self):
        allowed = [
            "get_document_content",
            "update_document",
            "insert_document_block",
            "query_records",
            "list_calendar_events",
            "create_calendar_event",
            "search_user_by_key_word",
            "get_sub_depts_by_dept_id",
        ]
        for tool in allowed:
            with self.subTest(tool=tool):
                self.assertFalse(CLIENT.is_tool_disabled(tool))

    def test_load_call_args_from_file_and_stdin(self):
        import tempfile

        payload = {"nodeId": "doc-1", "markdown": "# 本周周报\n\n- 完成\"验收\"与联调"}
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "args.json"
            p.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(CLIENT.load_call_args(args_file=p), payload)

        stdin_buf = io.StringIO(json.dumps(payload, ensure_ascii=False))
        self.assertEqual(CLIENT.load_call_args(args_stdin=True, stdin_stream=stdin_buf), payload)
        self.assertEqual(CLIENT.load_call_args(), {})

        with self.assertRaises(ValueError):
            CLIENT.load_call_args(args_str="{}", args_stdin=True)
        with self.assertRaises(ValueError):
            CLIENT.load_call_args(args_str="[1, 2, 3]")


    def test_missing_gateway_env_fails_closed(self):
        with mock.patch.dict("os.environ", {}, clear=True):
            with mock.patch.object(CLIENT, "_load_dotenv", return_value={}):
                with self.assertRaises(RuntimeError) as ctx:
                    CLIENT.get_server_url("table")
                self.assertIn("DINGTALK_MCP_TABLE_URL", str(ctx.exception))
                self.assertNotIn("?key=", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
