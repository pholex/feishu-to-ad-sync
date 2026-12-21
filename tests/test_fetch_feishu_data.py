import contextlib
import csv
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

with patch("dotenv.load_dotenv"):
    import fetch_feishu_data as fetch


def response(**data):
    return Mock(**{"json.return_value": {"code": 0, "data": data}})


def employee(oid, agent):
    return {"base_info": {"employee_id": oid, "is_agent": agent}}


class FetchTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(contextlib.redirect_stdout(io.StringIO()))
        self.human = {"user_id": "u", "open_id": "person", "is_agent": False}
        self.agent = {"user_id": "a", "open_id": "bot", "is_agent": True}
        self.identities = {"person": False, "bot": True}

    def test_no_agents_and_variable_hidden_agent_counts(self):
        for count in (0, 3, 17):
            identities = {"person": False, **{f"bot{i}": True for i in range(count)}}
            self.assertEqual(fetch.validate_users([self.human], identities, count + 1),
                             [self.human])

    def test_visible_agent_in_business_department_never_exported(self):
        users = [self.human, self.agent]
        self.assertEqual(fetch.validate_users(users, self.identities, 2), [self.human])
        with tempfile.TemporaryDirectory() as tmp, patch.object(fetch, "__file__", tmp + "/fetch.py"):
            fetch.export_to_csv(users, {})
            with (Path(tmp) / "output/feishu_users.csv").open(encoding="utf-8-sig") as stream:
                self.assertEqual([r["open_id"] for r in csv.DictReader(stream)], ["person"])

    def test_directory_filters_even_when_contact_has_no_flag(self):
        users = [self.human, {"user_id": "a", "open_id": "bot"}]
        self.assertEqual(fetch.validate_users(users, self.identities, 2), [self.human])

    def test_unexplained_gaps_and_identity_conflicts_stop_export(self):
        cases = [
            ([self.human], self.identities, 3),
            ([self.human], {**self.identities, "missing": False}, 3),
            ([self.human], {"different": False}, 1),
            ([self.human, self.human], self.identities, 2),
            ([self.human, dict(self.agent, is_agent=False)], self.identities, 2),
            ([self.agent], {"bot": True}, 1),
            ([{"user_id": "u"}], self.identities, 2),
        ]
        for users, identities, total in cases:
            with self.subTest(users=users, identities=identities), self.assertRaises(RuntimeError):
                fetch.validate_users(users, identities, total)

    @patch.object(fetch, "request_with_retry")
    def test_directory_batches_pages_and_deduplicates_across_departments(self, request):
        request.side_effect = [
            response(employees=[employee("person", False)],
                     page_response={"has_more": True, "page_token": "next"}),
            response(employees=[employee("person", False)], page_response={"has_more": False}),
            response(employees=[employee("bot", True)], page_response={"has_more": False}),
        ]
        ids = [f"d{i}" for i in range(49)] + ["builtin"]
        self.assertEqual(fetch.get_directory_identities("token", ids), self.identities)
        calls = request.call_args_list
        self.assertEqual(len(calls), 3)
        for call in calls:
            self.assertEqual(call.kwargs["params"]["with_agent"], "true")
            self.assertEqual(call.kwargs["params"]["employee_id_type"], "open_id")
        bodies = [c.kwargs["json"] for c in calls]
        self.assertEqual([b["page_request"]["page_token"] for b in bodies], ["", "next", ""])
        batches = [json.loads(b["filter"]["conditions"][1]["value"]) for b in bodies]
        self.assertEqual(batches, [["0", *ids[:49]], ["0", *ids[:49]], ["builtin"]])

    @patch.object(fetch, "request_with_retry")
    def test_agent_flag_is_required_and_consistent_in_directory(self, request):
        for rows in ([employee("bot", None)], [employee("bot", False), employee("bot", True)]):
            request.return_value = response(employees=rows, page_response={"has_more": False})
            with self.assertRaises(RuntimeError):
                fetch.get_directory_identities("token", ["d"])

    @patch.object(fetch, "request_with_retry")
    def test_department_paging_and_builtin_switch(self, request):
        parent = {"open_department_id": "p", "parent_department_id": "0", "name": "Parent"}
        child = {"open_department_id": "c", "parent_department_id": "p", "name": "Child"}
        builtin = {"open_department_id": "b", "parent_department_id": "0", "name": "Built-in"}
        request.side_effect = [
            response(items=[child], has_more=True, page_token="next"),
            response(items=[parent], has_more=False),
            response(items=[parent, child, builtin], has_more=False),
        ]
        visible, rows = fetch.get_department_info("token")
        self.assertEqual(visible, {"p": "Parent", "c": "Child"})
        self.assertEqual([r["level"] for r in rows], [0, 1])
        self.assertIn("b", fetch.list_departments("token", with_agents=True))
        params = [c.kwargs["params"] for c in request.call_args_list]
        self.assertEqual([p["with_agent_department"] for p in params], ["false", "false", "true"])
        self.assertEqual(params[1]["page_token"], "next")

    @patch.object(fetch, "request_with_retry")
    def test_api_failure_or_invalid_pagination_blocks_fetch(self, request):
        request.return_value = Mock(**{"json.return_value": {"code": 99991672}})
        for action in (fetch.get_total_user_count, fetch.get_department_info):
            with self.assertRaises(RuntimeError):
                action("token")
        with self.assertRaisesRegex(RuntimeError, "directory:employee:list"):
            fetch.get_directory_identities("token", ["d"])
        for cursor in ("", "repeated"):
            request.return_value = response(items=[], has_more=True, page_token=cursor)
            with self.assertRaisesRegex(RuntimeError, "分页"):
                fetch.get_users_by_department("token", "d")

    @patch.object(fetch, "get_users_by_department")
    def test_both_modes_deduplicate_and_propagate_department_failures(self, lookup):
        for sequential in (False, True):
            lookup.side_effect = None
            lookup.return_value = [self.human]
            self.assertEqual(fetch.get_all_users("token", ["d"], sequential), ([self.human], 2))
            lookup.side_effect = RuntimeError("unavailable")
            with self.assertRaisesRegex(RuntimeError, "获取部门"):
                fetch.get_all_users("token", ["d"], sequential)


if __name__ == "__main__":
    unittest.main()
