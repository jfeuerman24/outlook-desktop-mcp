"""
Live check of send_drafts / send_status / cancel_send, over stdio against the running classic Outlook.

IT SENDS REAL EMAIL: two short messages from the chosen account to that account's own address,
and nothing else. It refuses to run unless that account's Drafts folder is empty to begin with,
because send_drafts sends everything in the folder; and before confirming a send it checks that
every draft listed is one this script just created. Sending is switched on only for the server
process this script starts (an environment variable), never in the user's settings file.

Run: .venv\\Scripts\\python tests\\send_live_check.py "<account display name or substring>"
"""
import asyncio
import json
import os
import sys
import time
import uuid

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TAG = uuid.uuid4().hex[:8]
SUBJECT = f"[outlook-mcp send check {TAG}]"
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


def outlook_side(account: str):
    """(namespace, store display name, own SMTP address, number of items in its Drafts)."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    for acc in ns.Accounts:
        store = acc.DeliveryStore
        if account.lower() in str(store.DisplayName).lower():
            return ns, str(store.DisplayName), str(acc.SmtpAddress), int(store.GetDefaultFolder(16).Items.Count)
    raise SystemExit(f"no account matches {account!r}")


async def run(account: str):
    from mcp.client.stdio import stdio_client, StdioServerParameters
    from mcp.client.session import ClientSession

    ns, store_name, own_address, in_drafts = outlook_side(account)
    log(f"account {store_name}, sending only to {own_address}")
    if in_drafts:
        raise SystemExit(f"{store_name} has {in_drafts} item(s) in Drafts; send_drafts would send them. Not running.")

    base = {**os.environ, "PYTHONPATH": os.path.join(ROOT, "src")}
    base.pop("OUTLOOK_MCP_ALLOW_SEND", None)
    created: list[str] = []

    def params(env):
        return StdioServerParameters(command=sys.executable, args=["-m", "outlook_desktop_mcp"], cwd=ROOT, env=env)

    async def session_for(env, body):
        async with stdio_client(params(env)) as (read, write):
            async with ClientSession(read, write) as session:
                await session.initialize()

                async def call(name, **args):
                    text = (await session.call_tool(name, args)).content[0].text
                    try:
                        return json.loads(text)
                    except ValueError:
                        return text
                await body(call)

    try:
        async def gate(call):
            log("\nsending is off unless allow_send is on")
            r = await call("send_drafts", account=store_name)
            check(isinstance(r, dict) and "switched off" in r.get("error", ""), "send_drafts refuses")
        await session_for({**base, "OUTLOOK_MCP_SETTINGS_FILE": os.path.join(ROOT, "no-such-settings.json")}, gate)

        async def send(call):
            log("\nthree drafts to the account's own address")
            for n in (1, 2, 3):
                r = await call("draft_email", to=own_address, subject=f"{SUBJECT} {n}", account=store_name,
                               body="Sent by the outlook-desktop-mcp send check. Safe to delete.")
                check(isinstance(r, dict) and r.get("status") == "draft_saved", f"draft {n} saved")
                created.append(r["entry_id"])

            log("\nthe first call lists and sends nothing")
            r = await call("send_drafts", account=store_name)
            check(r.get("status") == "preview" and r.get("count") == 3, f"three drafts listed ({r.get('count')})")
            check(all(d["subject"].startswith(SUBJECT) for d in r["drafts"]), "every listed draft is the check's own")
            r2 = await call("send_drafts", account=store_name, confirm_token="wrong")
            check("does not match" in r2.get("error", ""), "a wrong token is refused")

            log("\nconfirm, then cancel after the first email")
            r = await call("send_drafts", account=store_name)
            check(r.get("count") == 3 and all(d["subject"].startswith(SUBJECT) for d in r["drafts"]),
                  "listed again: still only the check's own drafts")
            r = await call("send_drafts", account=store_name, confirm_token=r["confirm_token"])
            check(r.get("status") == "sending_started" and r.get("total") == 3, "sending started")
            deadline = time.time() + 60
            while time.time() < deadline:
                st = await call("send_status")
                if st.get("sent", 0) >= 1 or st.get("state") != "sending":
                    break
                await asyncio.sleep(0.5)
            check(st.get("state") == "sending" and st.get("sent") == 1 and st.get("next_send_in_s", 0) > 0,
                  f"one sent, the next waits {st.get('next_send_in_s')}s")
            r = await call("cancel_send")
            check(r.get("status") == "cancelled" and r.get("remaining") == 2 and r.get("sent") == 1,
                  "cancelled: two left unsent")

            log("\nlimit=1 sends one of the two that are left")
            r = await call("send_drafts", account=store_name, limit=1)
            check(r.get("count") == 1 and r.get("left_in_drafts_by_limit") == 1
                  and r["drafts"][0]["subject"].startswith(SUBJECT), "one listed, one held back")
            r = await call("send_drafts", account=store_name, confirm_token=r["confirm_token"])
            deadline = time.time() + 60
            while time.time() < deadline:
                st = await call("send_status")
                if st.get("state") != "sending":
                    break
                await asyncio.sleep(0.5)
            check(st.get("state") == "finished" and st.get("sent") == 1 and st.get("failed") == 0, "finished: one sent")
            r = await call("send_drafts", account=store_name)
            check(r.get("count") == 1 and r["drafts"][0]["subject"].startswith(SUBJECT),
                  "exactly one of the check's drafts is still in Drafts")
            await call("cancel_send")  # drops the listing
        await session_for({**base, "OUTLOOK_MCP_ALLOW_SEND": "true", "OUTLOOK_MCP_SEND_DELAY_MIN_S": "8",
                           "OUTLOOK_MCP_SEND_DELAY_MAX_S": "10"}, send)
    finally:
        removed = 0
        for entry_id in created:
            try:
                it = ns.GetItemFromID(entry_id)
                if (ns.CompareEntryIDs(str(it.EntryID), entry_id) and str(it.Subject).startswith(SUBJECT)
                        and not it.Sent and "Drafts" in str(it.Parent.FolderPath)):
                    it.Delete()
                    removed += 1
            except Exception:
                continue  # sent: the draft no longer exists under this id
        log(f"\ncleanup: {removed} unsent draft(s) of the check deleted")
    log("\nOK")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    asyncio.run(run(sys.argv[1]))
