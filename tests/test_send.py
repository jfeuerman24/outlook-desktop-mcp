"""Unit tests for send_drafts, send_status and cancel_send. No Outlook needed: the COM bridge is faked."""
import asyncio
import json
import os
import pathlib
import tempfile
import unittest
from unittest import mock

from outlook_desktop_mcp import server
from outlook_desktop_mcp.utils import settings
from outlook_desktop_mcp.utils.addresses import plan_recipients


def _rows(n):
    return [{"entry_id": f"id{i}", "subject": f"Subject {i}", "to": f"p{i}@example.com", "cc": "", "bcc": "",
             "attachments": 0, "modified": f"2026-11-17T10:0{i}:00"} for i in range(n)]


class FakeBridge:
    """Stands in for the COM bridge: lists ``rows`` and records what is sent."""

    def __init__(self, rows, results=None, skipped=()):
        self.rows = rows
        self.skipped = list(skipped)
        self.results = results or {}
        self.sent: list[str] = []

    async def call(self, func, *args, **kwargs):
        if func is server._drafts_to_send:
            account, limit = args
            rows = self.rows[:limit] if limit else self.rows
            return {"account": "Test", "store_id": "store", "rows": list(rows), "skipped": self.skipped,
                    "held_back": len(self.rows) - len(rows)}
        if func is server._send_one:
            entry_id = args[0]
            result = self.results.get(entry_id, {"sent": True})
            if isinstance(result, Exception):
                raise result
            if result.get("sent"):
                self.sent.append(entry_id)
            return result
        raise AssertionError(f"unexpected bridge call {func}")


class SendTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        env = {"OUTLOOK_MCP_SETTINGS_FILE": str(pathlib.Path(self.tmp.name) / "settings.json"),
               "OUTLOOK_MCP_ALLOW_SEND": "true", "OUTLOOK_MCP_SEND_DELAY_MIN_S": "0",
               "OUTLOOK_MCP_SEND_DELAY_MAX_S": "0"}
        self.env = mock.patch.dict(os.environ, env, clear=False)
        self.env.start()
        server._SEND.update(preview=None, batch=None, task=None)

    def tearDown(self):
        self.env.stop()
        self.tmp.cleanup()
        server._SEND.update(preview=None, batch=None, task=None)

    def run_with(self, bridge, coro_fn):
        async def go():
            with mock.patch.object(server, "bridge", bridge):
                return await coro_fn()
        return asyncio.run(go())

    def test_off_by_default_and_nothing_is_listed(self):
        os.environ.pop("OUTLOOK_MCP_ALLOW_SEND")
        bridge = FakeBridge(_rows(2))
        out = json.loads(self.run_with(bridge, lambda: server.send_drafts()))
        self.assertIn("switched off", out["error"])
        self.assertFalse(out["sent"])
        self.assertIsNone(server._SEND["preview"])

    def test_first_call_only_lists(self):
        bridge = FakeBridge(_rows(3), skipped=[{"subject": "empty", "reason": "no recipient"}])
        out = json.loads(self.run_with(bridge, lambda: server.send_drafts()))
        self.assertEqual(out["status"], "preview")
        self.assertEqual(out["count"], 3)
        self.assertEqual([d["to"] for d in out["drafts"]], ["p0@example.com", "p1@example.com", "p2@example.com"])
        self.assertNotIn("entry_id", out["drafts"][0])
        self.assertEqual(out["skipped"], [{"subject": "empty", "reason": "no recipient"}])
        self.assertTrue(out["confirm_token"])
        self.assertEqual(bridge.sent, [])

    def test_a_wrong_token_sends_nothing(self):
        bridge = FakeBridge(_rows(2))

        async def go():
            await server.send_drafts()
            return await server.send_drafts(confirm_token="nope")
        out = json.loads(self.run_with(bridge, go))
        self.assertIn("does not match", out["error"])
        self.assertEqual(bridge.sent, [])

    def test_an_old_listing_is_refused(self):
        bridge = FakeBridge(_rows(1))

        async def go():
            token = json.loads(await server.send_drafts())["confirm_token"]
            server._SEND["preview"]["at"] -= server._PREVIEW_TTL_S + 1
            return await server.send_drafts(confirm_token=token)
        out = json.loads(self.run_with(bridge, go))
        self.assertIn("30 minutes", out["error"])
        self.assertEqual(bridge.sent, [])

    def test_the_token_sends_exactly_the_listed_drafts_in_order(self):
        bridge = FakeBridge(_rows(3), results={"id1": {"sent": False, "reason": "no longer in the Drafts folder"}})

        async def go():
            token = json.loads(await server.send_drafts(limit=3))["confirm_token"]
            bridge.rows.append(_rows(5)[4])  # a draft written after the listing must not go
            started = json.loads(await server.send_drafts(confirm_token=token))
            await server._SEND["task"]
            return started, json.loads(await server.send_status())
        started, status = self.run_with(bridge, go)
        self.assertEqual(started["status"], "sending_started")
        self.assertEqual(bridge.sent, ["id0", "id2"])
        self.assertEqual(status["state"], "finished")
        self.assertEqual((status["sent"], status["failed"], status["remaining"]), (2, 1, 0))
        self.assertEqual(status["failed_drafts"][0]["reason"], "no longer in the Drafts folder")

    def test_the_token_works_once(self):
        bridge = FakeBridge(_rows(1))

        async def go():
            token = json.loads(await server.send_drafts())["confirm_token"]
            await server.send_drafts(confirm_token=token)
            await server._SEND["task"]
            return await server.send_drafts(confirm_token=token)
        out = json.loads(self.run_with(bridge, go))
        self.assertIn("does not match", out["error"])
        self.assertEqual(bridge.sent, ["id0"])

    def test_cancel_leaves_the_rest_unsent(self):
        os.environ["OUTLOOK_MCP_SEND_DELAY_MIN_S"] = "30"
        os.environ["OUTLOOK_MCP_SEND_DELAY_MAX_S"] = "30"
        bridge = FakeBridge(_rows(3))

        async def go():
            token = json.loads(await server.send_drafts())["confirm_token"]
            await server.send_drafts(confirm_token=token)
            await asyncio.sleep(0.05)  # the first goes at once, then the pause starts
            running = json.loads(await server.send_status())
            again = json.loads(await server.send_drafts())
            cancelled = json.loads(await server.cancel_send())
            return running, again, cancelled
        running, again, cancelled = self.run_with(bridge, go)
        self.assertEqual(running["state"], "sending")
        self.assertGreater(running["next_send_in_s"], 20)
        self.assertIn("already running", again["error"])
        self.assertEqual(cancelled["status"], "cancelled")
        self.assertEqual(cancelled["remaining"], 2)
        self.assertEqual(bridge.sent, ["id0"])

    def test_outlook_not_answering_stops_the_batch(self):
        bridge = FakeBridge(_rows(3), results={"id1": TimeoutError("no answer")})

        async def go():
            token = json.loads(await server.send_drafts())["confirm_token"]
            await server.send_drafts(confirm_token=token)
            await server._SEND["task"]
            return json.loads(await server.send_status())
        status = self.run_with(bridge, go)
        self.assertEqual(status["state"], "stopped")
        self.assertEqual(bridge.sent, ["id0"])
        self.assertEqual(status["remaining"], 1)
        self.assertIn("outcome unknown", status["failed_drafts"][0]["reason"])
        self.assertIn("Sent Items", status["problem"])

    def test_nothing_to_send(self):
        out = json.loads(self.run_with(FakeBridge([]), lambda: server.send_drafts()))
        self.assertEqual(out["status"], "nothing_to_send")

    def test_delay_range(self):
        os.environ["OUTLOOK_MCP_SEND_DELAY_MIN_S"] = "50"
        os.environ["OUTLOOK_MCP_SEND_DELAY_MAX_S"] = "10"
        self.assertEqual(settings.send_delay_range(), (10.0, 50.0))
        os.environ["OUTLOOK_MCP_SEND_DELAY_MIN_S"] = "soon"
        os.environ["OUTLOOK_MCP_SEND_DELAY_MAX_S"] = "50"
        self.assertEqual(settings.send_delay_range(), (20.0, 50.0))  # unreadable -> the default


class AddRecipientsTests(unittest.TestCase):
    def test_adding_keeps_everyone_and_moves_a_named_to_recipient(self):
        existing = [{"name": "Philbin, Chris", "address": "cphilbin@mba2026.hbs.edu", "type": "to"},
                    {"name": "Prospect", "address": "owner@example.com", "type": "to"},
                    {"name": "Alex", "address": "alex@example.com", "type": "cc"}]
        retype, remove, add = plan_recipients(
            existing, {"cc": ["cphilbin@mba2026.hbs.edu"], "bcc": ["log@bcc.example.com"]}, replace=False)
        self.assertEqual(retype, {0: "cc"})
        self.assertEqual(remove, [])
        self.assertEqual(add, [("log@bcc.example.com", "bcc")])


if __name__ == "__main__":
    unittest.main()
