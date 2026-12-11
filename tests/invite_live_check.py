"""
Live check of meeting items in the mail tools, respond_to_invite and cancel_meeting, over stdio
against the running classic Outlook.

IT SENDS REAL MESSAGES, all between two of the user's own accounts: an invitation from the
organiser account to the attendee account's own address, the attendee's response, and the
organiser's cancellation. Every item carries a random tag in its subject; the check only writes
to items with that tag, and removes them at the end. Sending is switched on only for the server
process this script starts.

Run: .venv\\Scripts\\python tests\\invite_live_check.py "<organiser account>" "<attendee account>"
"""
import asyncio
import json
import os
import sys
import time
import uuid
from datetime import datetime, timedelta

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TAG = uuid.uuid4().hex[:8]
SUBJECT = f"[outlook-mcp invite check {TAG}]"
try:
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def log(msg):
    print(msg, file=sys.stderr, flush=True)


def check(cond, what):
    log(("  ok   " if cond else "  FAIL ") + what)
    if not cond:
        raise SystemExit(f"live check failed: {what}")


class Outlook:
    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self.ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

    def account(self, needle):
        for acc in self.ns.Accounts:
            if needle.lower() in str(acc.DeliveryStore.DisplayName).lower():
                return str(acc.DeliveryStore.DisplayName), str(acc.SmtpAddress), acc.DeliveryStore
        raise SystemExit(f"no account matches {needle!r}")

    def send_own_invitation(self, entry_id):
        item = self.ns.GetItemFromID(entry_id)
        if not (self.ns.CompareEntryIDs(str(item.EntryID), entry_id) and str(item.Subject) == SUBJECT):
            raise SystemExit("refusing to send an item that is not the check's own")
        item.Send()

    def cleanup(self, stores):
        """Delete every item carrying this run's tag from the calendars and mail folders."""
        removed = 0
        for store in stores:
            for folder_id in (9, 6, 5, 3, 16):  # calendar, inbox, sent, deleted, drafts
                try:
                    items = store.GetDefaultFolder(folder_id).Items
                    tagged = [items.Item(i) for i in range(1, items.Count + 1)][-400:] if folder_id != 9 else None
                    if folder_id == 9:
                        tagged = []
                        hit = items.Find(f"[Subject] = '{SUBJECT}'")
                        while hit is not None:
                            tagged.append(hit)
                            hit = items.FindNext()
                    for it in tagged:
                        try:
                            if TAG in str(it.Subject):
                                it.Delete()
                                removed += 1
                        except Exception:
                            continue
                except Exception:
                    continue
        return removed


async def run(organiser: str, attendee: str):
    from mcp.client.stdio import stdio_client, StdioServerParameters
    from mcp.client.session import ClientSession

    ol = Outlook()
    org_name, org_addr, org_store = ol.account(organiser)
    att_name, att_addr, att_store = ol.account(attendee)
    check(org_addr.lower() != att_addr.lower(), f"two accounts: {org_addr} invites {att_addr}")
    when = (datetime.now() + timedelta(days=200)).replace(hour=15, minute=0, second=0, microsecond=0)
    start, end = when.isoformat(timespec="minutes"), (when + timedelta(minutes=30)).isoformat(timespec="minutes")
    window = dict(start_date=(when - timedelta(days=2)).date().isoformat(),
                  end_date=(when + timedelta(days=2)).date().isoformat())

    env = {**os.environ, "PYTHONPATH": os.path.join(ROOT, "src"), "OUTLOOK_MCP_ALLOW_SEND": "true",
           "OUTLOOK_MCP_OPEN_IN_OUTLOOK": "none"}
    params = StdioServerParameters(command=sys.executable, args=["-m", "outlook_desktop_mcp"], cwd=ROOT, env=env)
    try:
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as session:
                await session.initialize()

                async def call(name, **args):
                    text = (await session.call_tool(name, args)).content[0].text
                    try:
                        return json.loads(text)
                    except ValueError:
                        return text

                log("\nan unsent invitation: cancelling it would tell nobody")
                r = await call("draft_meeting", subject=SUBJECT, start=start, end=end, required_attendees=att_addr,
                               body="Sent by the outlook-desktop-mcp invite check. Safe to delete.", account=org_name)
                check(isinstance(r, dict) and r.get("status") == "draft_saved", "meeting saved, unsent")
                org_event = r["entry_id"]
                r = await call("cancel_meeting", entry_id=org_event, account=org_name)
                check(r.get("status") == "preview" and r.get("will_send") is False, "preview: never sent, nothing to send")
                await call("cancel_meeting", entry_id="x", account=org_name)  # drops the pending token

                log("\nthe check sends its own invitation, then waits for it in the attendee's Inbox")
                ol.send_own_invitation(org_event)
                request = None
                since = (datetime.now() - timedelta(minutes=3)).isoformat(timespec="minutes")
                deadline = time.time() + 180
                while time.time() < deadline and request is None:
                    await asyncio.sleep(5)
                    r = await call("list_emails", folder="inbox", account=att_name, start_date=since, count=30)
                    rows = r.get("results", r) if isinstance(r, dict) else r
                    request = next((x for x in rows if isinstance(x, dict) and TAG in x.get("subject", "")), None)
                check(request is not None, "list_emails shows the invitation")
                check(request.get("item_type") == "meeting_request", "it is marked item_type meeting_request")
                check(str(request.get("meeting", {}).get("start", "")).startswith(start[:16]),
                      f"with the meeting's start ({request.get('meeting', {}).get('start')})")

                r = await call("search_emails", query=TAG, account=att_name, folder="inbox")
                rows = r.get("results", r) if isinstance(r, dict) else r
                check(any(x.get("item_type") == "meeting_request" for x in rows), "search_emails finds it by subject")
                r = await call("read_email", entry_id=request["entry_id"])
                check(isinstance(r, dict) and r.get("item_type") == "meeting_request" and "how_to_answer" in r,
                      "read_email opens it")
                r = await call("reply_context", entry_id=request["entry_id"])
                check(isinstance(r, dict) and org_addr.lower() in json.dumps(r).lower(), "reply_context addresses the organiser")
                domain = org_addr.split("@")[1].split(".")[0]
                r = await call("search_events", query=domain, account=att_name, count=50, **window)
                rows = r.get("results", r) if isinstance(r, dict) else r
                check(any(TAG in x.get("subject", "") for x in rows),
                      f"search_events finds it by the organiser's address ({domain!r})")

                log("\nrespond_to_invite: preview, then send")
                r = await call("respond_to_invite", entry_id=request["entry_id"], response="tentative",
                               note="Live check response.")
                check(r.get("status") == "preview" and r.get("sent") is False and TAG in r["meeting"]["subject"],
                      f"preview names the meeting; current response {r.get('current_response')}")
                bad = await call("respond_to_invite", entry_id=request["entry_id"], response="accept",
                                 note="Live check response.", confirm_token=r["confirm_token"])
                check("changed since" in bad.get("error", ""), "a different response with the same token is refused")
                r = await call("respond_to_invite", entry_id=request["entry_id"], response="tentative",
                               note="Live check response.")
                r = await call("respond_to_invite", entry_id=request["entry_id"], response="tentative",
                               note="Live check response.", confirm_token=r["confirm_token"])
                check(r.get("status") == "response_sent" and r.get("sent") is True, "response sent")
                r = await call("search_events", query=TAG, account=att_name, **window)
                rows = r.get("results", r) if isinstance(r, dict) else r
                check(len(rows) == 1 and rows[0].get("busy_status") == "tentative", "the attendee's calendar shows it as tentative")
                ev = await call("get_event", entry_id=rows[0]["entry_id"])
                check(ev.get("response_status") == "tentative", "response_status is tentative")

                log("\nreschedule_meeting: preview, then send the update")
                later = when + timedelta(days=1, hours=1)
                new_start = later.isoformat(timespec="minutes")
                r = await call("reschedule_meeting", entry_id=org_event, account=org_name, start=new_start)
                check(r.get("status") == "preview" and r.get("will_send") is True and r.get("new_start") == new_start,
                      f"preview: {r.get('meeting', {}).get('start')} -> {r.get('new_start')}")
                check(r.get("new_end") == (later + timedelta(minutes=30)).isoformat(timespec="minutes"),
                      "the meeting keeps its length")
                r = await call("reschedule_meeting", entry_id=org_event, account=org_name, start=new_start,
                               confirm_token=r["confirm_token"])
                check(r.get("status") == "meeting_rescheduled" and r.get("sent") is True, "moved and update sent")
                ev = await call("get_event", entry_id=org_event)
                check(str(ev.get("start", "")).startswith(new_start), f"the organiser's event is at {ev.get('start')}")
                # The attendee's calendar moves once Outlook has processed the update; until then
                # the update sits in the Inbox as a second meeting request carrying the new time.
                moved, seen = None, []
                deadline = time.time() + 180
                while time.time() < deadline and moved is None:
                    await asyncio.sleep(5)
                    r = await call("search_events", query=TAG, account=att_name, **window)
                    rows = r.get("results", r) if isinstance(r, dict) else r
                    moved = next(("calendar" for x in rows if str(x.get("start", "")).startswith(new_start)), None)
                    r = await call("list_emails", folder="inbox", account=att_name, start_date=since, count=30)
                    mail = r.get("results", r) if isinstance(r, dict) else r
                    seen = [(x.get("item_type"), (x.get("meeting") or {}).get("start")) for x in mail
                            if isinstance(x, dict) and TAG in x.get("subject", "")]
                    moved = moved or next(("inbox" for kind, at in seen
                                           if kind == "meeting_request" and str(at or "").startswith(new_start)), None)
                check(moved is not None, f"the attendee sees the new time (in the {moved}); inbox items: {seen}")

                log("\ncancel_meeting: preview lists the attendee, then sends")
                r = await call("cancel_meeting", entry_id=org_event, account=org_name, note="Live check cancellation.")
                check(r.get("status") == "preview" and r.get("will_send") is True, "preview: a cancellation would be sent")
                check(any(att_addr.lower() == a.get("address", "").lower() for a in r.get("attendees", [])),
                      "the attendee is listed")
                r = await call("cancel_meeting", entry_id=org_event, account=org_name, note="Live check cancellation.",
                               confirm_token=r["confirm_token"])
                check(r.get("status") == "meeting_cancelled" and r.get("sent") is True, "cancelled and sent")
                r = await call("search_events", query=TAG, account=org_name, **window)
                rows = r.get("results", r) if isinstance(r, dict) else r
                check(rows == [], "gone from the organiser's calendar")

                log("\nthe cancellation arrives as a meeting item too")
                found = None
                deadline = time.time() + 180
                while time.time() < deadline and found is None:
                    await asyncio.sleep(5)
                    r = await call("list_emails", folder="inbox", account=att_name, start_date=since, count=30)
                    rows = r.get("results", r) if isinstance(r, dict) else r
                    found = next((x for x in rows if isinstance(x, dict) and TAG in x.get("subject", "")
                                  and x.get("item_type") == "meeting_cancellation"), None)
                check(found is not None, "list_emails shows it with item_type meeting_cancellation")
    finally:
        await asyncio.sleep(3)
        log(f"\ncleanup: {ol.cleanup([org_store, att_store])} tagged item(s) deleted")
    log("\nOK")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    asyncio.run(run(sys.argv[1], sys.argv[2]))
