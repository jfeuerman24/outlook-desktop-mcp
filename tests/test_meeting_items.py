"""Unit tests for meeting items in the mail tools, event matching, and the confirm-then-send
tools respond_to_invite and cancel_meeting. No Outlook needed: items and the bridge are faked."""
import asyncio
import json
import os
import pathlib
import tempfile
import unittest
from datetime import datetime
from unittest import mock

from outlook_desktop_mcp import server
from outlook_desktop_mcp.utils import formatting


class FakeRecipient:
    def __init__(self, name, address, kind=1, response=0):
        self.Name, self.Address, self.Type, self.MeetingResponseStatus = name, address, kind, response


class FakeRecipients:
    def __init__(self, people):
        self._people = list(people)

    @property
    def Count(self):
        return len(self._people)

    def Item(self, i):
        return self._people[i - 1]


class FakeAttachments:
    Count = 0


class FakeAppointment:
    Class = 26

    def __init__(self, subject="Heartland QoE Kickoff", status=3, response=5, people=()):
        self.Subject = subject
        self.Start = datetime(2026, 12, 28, 11, 0)
        self.End = datetime(2026, 12, 28, 11, 30)
        self.Location = "Microsoft Teams Meeting"
        self.Organizer = "Jeremy L. Miller"
        self.RequiredAttendees = "Philbin, Chris; Feuerman, Jake"
        self.OptionalAttendees = "Joe Hellman"
        self.IsRecurring = False
        self.MeetingStatus = status
        self.ResponseStatus = response
        self.EntryID = "appt-1"
        self.Recipients = FakeRecipients(people)


class FakeMeetingRequest:
    Class = 53
    EntryID = "req-1"
    Subject = "Heartland QoE Kickoff"
    SenderEmailAddress = "jmiller@redpathcpas.com"
    SenderName = "Jeremy L. Miller"
    ReceivedTime = datetime(2026, 12, 10, 23, 38)
    UnRead = True
    FlagStatus = 0
    Attachments = FakeAttachments()
    ConversationID = "c1"
    ConversationIndex = None
    Categories = ""
    Body = "Join the Teams meeting."
    SentOn = datetime(2026, 12, 10, 23, 38)

    def __init__(self, appt=None):
        self._appt = appt
        self.Recipients = FakeRecipients([FakeRecipient("Feuerman, Jake", "jfeuerman@mba2026.hbs.edu")])

    def GetAssociatedAppointment(self, add):
        return self._appt


class MeetingItemSummaryTests(unittest.TestCase):
    def test_a_meeting_request_is_mail_like_and_carries_the_meeting(self):
        item = FakeMeetingRequest(FakeAppointment())
        self.assertTrue(formatting.is_mail_like(item))
        summary = formatting.format_email_summary(item)
        self.assertEqual(summary["item_type"], "meeting_request")
        self.assertEqual(summary["sender"], "jmiller@redpathcpas.com")
        self.assertTrue(summary["meeting"]["start"].startswith("2026-12-28T11:00"))
        self.assertEqual(summary["meeting"]["your_response"], "not_responded")
        self.assertEqual(summary["meeting"]["event_entry_id"], "appt-1")

    def test_an_invitation_with_no_calendar_entry_says_so(self):
        summary = formatting.format_email_summary(FakeMeetingRequest(None))
        self.assertEqual(summary["item_type"], "meeting_request")
        self.assertIn("no calendar entry", summary["meeting"]["note"])

    def test_other_classes(self):
        class Thing:
            Class = 48
        self.assertFalse(formatting.is_mail_like(Thing()))
        Thing.Class = 54
        self.assertTrue(formatting.is_mail_like(Thing()))
        Thing.Class = 43
        self.assertTrue(formatting.is_mail_like(Thing()))

    def test_the_full_form_builds_to_from_recipients_and_says_how_to_answer(self):
        full = formatting.format_email_full(FakeMeetingRequest(FakeAppointment()))
        self.assertEqual(full["to"], "Feuerman, Jake")
        self.assertIn("respond_to_invite", full["how_to_answer"])


class EventMatchTests(unittest.TestCase):
    def test_names_then_addresses(self):
        appt = FakeAppointment(people=[FakeRecipient("Jeremy L. Miller", "jmiller@redpathcpas.com")])
        self.assertTrue(server._event_matches(appt, "kickoff"))
        self.assertTrue(server._event_matches(appt, "jeremy"))
        self.assertTrue(server._event_matches(appt, "hellman"))
        self.assertTrue(server._event_matches(appt, "redpath"))  # only the address has it
        self.assertFalse(server._event_matches(appt, "plexus"))

    def test_a_plain_appointment_is_not_searched_for_addresses(self):
        appt = FakeAppointment(status=0, people=[FakeRecipient("Me", "me@redpathcpas.com")])
        self.assertFalse(server._event_matches(appt, "redpath"))


class FakeBridge:
    def __init__(self, result=None):
        self.calls: list[str] = []
        self.result = result or {}

    async def call(self, func, *args, **kwargs):
        self.calls.append(func.__name__)
        return self.result.get(func.__name__, {})


class ConfirmTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        env = {"OUTLOOK_MCP_SETTINGS_FILE": str(pathlib.Path(self.tmp.name) / "settings.json"),
               "OUTLOOK_MCP_ALLOW_SEND": "true"}
        self.env = mock.patch.dict(os.environ, env, clear=False)
        self.env.start()
        server._PENDING["action"] = None

    def tearDown(self):
        self.env.stop()
        self.tmp.cleanup()
        server._PENDING["action"] = None

    def run_with(self, bridge, coro_fn):
        async def go():
            with mock.patch.object(server, "bridge", bridge):
                return await coro_fn()
        return asyncio.run(go())

    def test_both_tools_are_off_without_allow_send(self):
        os.environ.pop("OUTLOOK_MCP_ALLOW_SEND")
        bridge = FakeBridge()
        for call in (lambda: server.respond_to_invite("e", "accept"), lambda: server.cancel_meeting("e")):
            out = json.loads(self.run_with(bridge, call))
            self.assertIn("switched off", out["error"])
        self.assertEqual(bridge.calls, [])

    def test_a_bad_response_word_is_refused(self):
        out = json.loads(self.run_with(FakeBridge(), lambda: server.respond_to_invite("e", "maybe")))
        self.assertIn("accept, tentative or decline", out["error"])

    def test_respond_previews_then_sends_only_with_the_token(self):
        bridge = FakeBridge({"_preview": {"meeting": {"subject": "Kickoff"}, "current_response": "not_responded"},
                             "_respond": {"status": "response_sent", "sent": True}})

        async def go():
            first = json.loads(await server.respond_to_invite("e1", "decline", note="Can we do the 14th?"))
            wrong = json.loads(await server.respond_to_invite("e1", "decline", note="Can we do the 14th?",
                                                              confirm_token="nope"))
            changed = json.loads(await server.respond_to_invite("e1", "accept", note="Can we do the 14th?",
                                                                confirm_token=first["confirm_token"]))
            done = json.loads(await server.respond_to_invite("e1", "decline", note="Can we do the 14th?",
                                                             confirm_token=first["confirm_token"]))
            again = json.loads(await server.respond_to_invite("e1", "decline", note="Can we do the 14th?",
                                                              confirm_token=first["confirm_token"]))
            return first, wrong, changed, done, again
        first, wrong, changed, done, again = self.run_with(bridge, go)
        self.assertEqual((first["status"], first["sent"], first["response"]), ("preview", False, "declined"))
        self.assertEqual(first["note_to_organizer"], "Can we do the 14th?")
        self.assertIn("does not match", wrong["error"])
        self.assertIn("changed since", changed["error"])
        self.assertEqual(done["status"], "response_sent")
        self.assertIn("does not match", again["error"])  # a token works once
        self.assertEqual(bridge.calls, ["_preview", "_respond"])

    def test_a_preview_error_issues_no_token(self):
        bridge = FakeBridge({"_preview": {"error": "The user organises this meeting"}})
        out = json.loads(self.run_with(bridge, lambda: server.respond_to_invite("e1", "accept")))
        self.assertIn("organises", out["error"])
        self.assertNotIn("confirm_token", out)
        self.assertIsNone(server._PENDING["action"])

    def test_cancel_previews_then_cancels_with_the_token(self):
        bridge = FakeBridge({"_preview": {"meeting": {"subject": "Weekly"}, "attendees": [{"name": "Chris"}],
                                          "will_send": True, "scope": "the meeting"},
                             "_cancel": {"status": "meeting_cancelled", "sent": True}})

        async def go():
            first = json.loads(await server.cancel_meeting("e1", note="Sorry"))
            respond_token = json.loads(await server.respond_to_invite("e1", "accept",
                                                                      confirm_token=first["confirm_token"]))
            scope = json.loads(await server.cancel_meeting("e1", note="Sorry", whole_series=True,
                                                           confirm_token=first["confirm_token"]))
            done = json.loads(await server.cancel_meeting("e1", note="Sorry", confirm_token=first["confirm_token"]))
            return first, respond_token, scope, done
        first, respond_token, scope, done = self.run_with(bridge, go)
        self.assertEqual((first["status"], first["will_send"]), ("preview", True))
        self.assertIn("does not match", respond_token["error"])  # a cancel token does not confirm a response
        self.assertIn("changed since", scope["error"])
        self.assertEqual(done["status"], "meeting_cancelled")
        self.assertEqual(bridge.calls, ["_preview", "_cancel"])

    def test_an_old_confirmation_is_refused(self):
        bridge = FakeBridge({"_preview": {"meeting": {}, "attendees": [], "will_send": False, "scope": "the meeting"}})

        async def go():
            first = json.loads(await server.cancel_meeting("e1"))
            server._PENDING["action"]["at"] -= server._PREVIEW_TTL_S + 1
            return json.loads(await server.cancel_meeting("e1", confirm_token=first["confirm_token"]))
        out = self.run_with(bridge, go)
        self.assertIn("30 minutes", out["error"])
        self.assertEqual(bridge.calls, ["_preview"])


if __name__ == "__main__":
    unittest.main()
