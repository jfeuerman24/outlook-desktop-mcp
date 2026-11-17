"""Resolve Exchange addresses to SMTP.

Inside an Exchange organisation ``SenderEmailAddress`` is a directory name such as
``/o=ExchangeLabs/ou=.../cn=...`` rather than an email address. MAPI stores the real
address in ``PR_SMTP_ADDRESS``; ``GetExchangeUser()`` is the slower fallback. Every
lookup is wrapped: an unreadable address yields "" rather than an exception.
"""
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"  # on an AddressEntry
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"  # on a message
PR_SENT_REPRESENTING_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"  # on a message

RECIPIENT_TYPES = {1: "to", 2: "cc", 3: "bcc"}


def _is_dn(address: str) -> bool:
    return address.lower().startswith("/o=")  # Exchange returns /O= or /o=


def get_smtp(item) -> str:
    """The sender's SMTP address, trying the cheapest sources first.

    Messages from inside the user's own Exchange organisation carry the sender as a
    directory name; Outlook still stores the real address on the message itself
    (``PR_SENDER_SMTP_ADDRESS``), then on the sender's address entry, and as a last
    resort the directory can be asked (needs a connection).
    """
    for prop in (PR_SENDER_SMTP_ADDRESS, PR_SENT_REPRESENTING_SMTP_ADDRESS, PR_SMTP_ADDRESS):
        try:
            addr = item.PropertyAccessor.GetProperty(prop)
            if addr and "@" in str(addr):
                return str(addr).lower()
        except Exception:
            continue
    try:
        addr = str(item.SenderEmailAddress or "")
        if addr and not _is_dn(addr):
            return addr.lower()
    except Exception:
        pass
    try:
        addr = item.Sender.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if addr and "@" in str(addr):
            return str(addr).lower()
    except Exception:
        pass
    try:
        return str(item.Sender.GetExchangeUser().PrimarySmtpAddress).lower()
    except Exception:
        return ""


def recipient_address(recipient) -> str:
    try:
        addr = str(recipient.Address or "")
        if "@" in addr and not _is_dn(addr):
            return addr.lower()
    except Exception:
        pass
    try:
        addr = recipient.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if addr:
            return str(addr).lower()
    except Exception:
        pass
    try:
        return str(recipient.AddressEntry.GetExchangeUser().PrimarySmtpAddress).lower()
    except Exception:
        return ""


def format_recipients(item) -> list[dict]:
    """``[{"name", "address", "type"}]`` for To/CC/BCC, addresses resolved to SMTP."""
    out: list[dict] = []
    try:
        recipients = item.Recipients
        for i in range(recipients.Count):
            recipient = recipients.Item(i + 1)
            try:
                out.append({
                    "name": str(recipient.Name or ""),
                    "address": recipient_address(recipient),
                    "type": RECIPIENT_TYPES.get(int(recipient.Type), "to"),
                })
            except Exception:
                continue
    except Exception:
        pass
    return out


def split_addresses(text: str) -> list[str]:
    """The entries of a semicolon-separated recipient list, blanks dropped."""
    return [p.strip() for p in (text or "").split(";") if p.strip()]


def _address_key(entry: str) -> str:
    """What identifies a recipient entry: the address inside ``Name <address>``, else the
    entry itself, lower-cased and without surrounding quotes."""
    entry = (entry or "").strip()
    if entry.endswith(">") and "<" in entry:
        entry = entry[entry.rindex("<") + 1:-1]
    return entry.strip().strip("'\"").strip().lower()


def plan_recipients(existing: list[dict], wanted: dict[str, list[str]], replace: bool = True):
    """How to turn a draft's recipients into the ``wanted`` lists while keeping the
    recipients Outlook has already resolved.

    ``existing`` is ``format_recipients`` output, in collection order. ``wanted`` maps
    "to"/"cc"/"bcc" to the new entries for that field; a field that is absent is left alone.

    A wanted entry that matches a recipient already on the draft (by SMTP address, or by
    display name) reuses that recipient, moved to the wanted field if need be: someone in
    the user's own Exchange organisation stays the directory entry Outlook resolved
    ("Philbin, Chris") instead of becoming a bare address typed in again. Other recipients
    of a replaced field are removed, and entries not on the draft are added as given.
    With ``replace`` false nothing is removed: the wanted entries are added to what is there.

    Returns ``(retype, remove, add)``: ``retype`` maps a 0-based position in ``existing``
    to its new field, ``remove`` lists positions highest first, ``add`` is
    ``[(entry, field)]`` in the order given.
    """
    claimed: set[int] = set()
    retype: dict[int, str] = {}
    add: list[tuple[str, str]] = []
    for field in ("to", "cc", "bcc"):
        for entry in wanted.get(field) or []:
            key = _address_key(entry)
            if not key:
                continue
            match = None
            for attr in ("address", "name"):
                for pos, rec in enumerate(existing):
                    if pos not in claimed and _address_key(rec.get(attr) or "") == key:
                        match = pos
                        break
                if match is not None:
                    break
            if match is None:
                add.append((entry, field))
                continue
            claimed.add(match)
            if existing[match].get("type") != field:
                retype[match] = field
    remove = [pos for pos, rec in enumerate(existing)
              if replace and pos not in claimed and rec.get("type") in wanted]
    return retype, sorted(remove, reverse=True), add


def classify_direction(sender: str, sender_name: str, needle: str, own_addresses) -> str:
    """Which way a message involving ``needle`` went, from its sender alone.

    "sent" when the sender is one of the user's own addresses, "received" when the
    sender is the person (address or name contains the needle), otherwise "copied":
    someone else wrote to the person and the user was on the message.
    """
    sender_lower = (sender or "").strip().lower()
    needle_lower = (needle or "").strip().lower()
    if sender_lower and sender_lower in {str(a).strip().lower() for a in own_addresses}:
        return "sent"
    if needle_lower and (needle_lower in sender_lower or needle_lower in (sender_name or "").lower()):
        return "received"
    return "copied"


def sender_matches(item, needle: str, smtp: str | None = None) -> bool:
    """Case-insensitive substring match of ``needle`` against the sender's address or name."""
    needle = needle.lower().strip()
    if not needle:
        return True
    address = smtp if smtp is not None else get_smtp(item)
    if needle in address:
        return True
    try:
        return needle in str(item.SenderName or "").lower()
    except Exception:
        return False
