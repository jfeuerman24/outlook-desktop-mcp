"""Helpers for extracting and formatting Outlook item data.

Dates are ISO 8601 with the local UTC offset (``utils.dates``), sender addresses are
resolved to SMTP (``utils.addresses``), and full bodies have their quoted history removed
before the length cap (``utils.text``) unless the caller asks for it.
"""
import re

from outlook_desktop_mcp.tools._folder_constants import (
    BUSY_STATUS_NAMES,
    MEETING_STATUS_NAMES,
    RESPONSE_NAMES,
    TASK_STATUS_NAMES,
    IMPORTANCE_NAMES,
)
from outlook_desktop_mcp.tools import recurrence
from outlook_desktop_mcp.tools.conversation import thread_depth
from outlook_desktop_mcp.utils.addresses import format_recipients, get_smtp, recipient_address
from outlook_desktop_mcp.utils.dates import iso, iso_date
from outlook_desktop_mcp.utils.text import DEFAULT_BODY_CHARS, clean_body


def truncate(text: str, max_length: int = 2000) -> str:
    if len(text) <= max_length:
        return text
    return text[:max_length] + "\n... [truncated]"


def strip_html(html: str) -> str:
    text = re.sub(r"<[^>]+>", "", html)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _folder_path(item) -> str:
    try:
        raw = str(item.Parent.FolderPath).lstrip("\\")
        parts = [p for p in raw.split("\\") if p]
        return "/".join(parts[1:]) if len(parts) > 1 else (parts[0] if parts else "")
    except Exception:
        return ""


def _safe(getter, default=""):
    try:
        value = getter()
        return default if value is None else value
    except Exception:
        return default


def _flag(item) -> dict:
    """``flagged`` (a follow-up flag that is not complete) and, when it is, ``flag_due``
    (the flag's date, or None for a flag without one)."""
    status = int(_safe(lambda: item.FlagStatus, 0) or 0)
    out = {"flagged": status == 2}
    if status == 2:
        due = _safe(lambda: item.TaskDueDate, None)
        out["flag_due"] = iso_date(due) if due is not None and getattr(due, "year", 4501) < 4000 else None
    return out


# Items that sit in mail folders beside emails: invitations and the messages about them.
MEETING_ITEM_TYPES = {
    53: "meeting_request",
    54: "meeting_cancellation",
    55: "meeting_declined",       # someone's response to a meeting the user organises
    56: "meeting_accepted",
    57: "meeting_tentative",
    181: "meeting_forward_notification",
}
MAIL_CLASS = 43


def is_mail_like(item) -> bool:
    """True for an email and for the meeting items that arrive like one."""
    try:
        kind = int(item.Class)
    except Exception:
        return False
    return kind == MAIL_CLASS or kind in MEETING_ITEM_TYPES


def meeting_details(item) -> dict:
    """The meeting a meeting item is about: when, where, who organises it and how the user
    has answered. Read from the calendar entry Outlook ties to the item, without adding
    one (``GetAssociatedAppointment(False)``)."""
    try:
        appt = item.GetAssociatedAppointment(False)
    except Exception:
        appt = None
    if appt is None:
        return {"note": "Outlook has no calendar entry for this item (the meeting was deleted, or this "
                        "message is out of date)."}
    return {
        "start": iso(_safe(lambda: appt.Start, None)),
        "end": iso(_safe(lambda: appt.End, None)),
        "location": str(_safe(lambda: appt.Location) or ""),
        "organizer": str(_safe(lambda: appt.Organizer) or ""),
        "is_recurring": bool(_safe(lambda: appt.IsRecurring, False)),
        "your_response": RESPONSE_NAMES.get(int(_safe(lambda: appt.ResponseStatus, 0) or 0), "unknown"),
        "event_entry_id": str(_safe(lambda: appt.EntryID) or ""),
    }


def format_email_summary(item) -> dict:
    """Extract key fields from an Outlook MailItem, or a meeting item in a mail folder,
    into a dict. A meeting item also carries ``item_type`` and ``meeting``."""
    summary = _mail_summary(item)
    kind = MEETING_ITEM_TYPES.get(int(_safe(lambda: item.Class, MAIL_CLASS) or MAIL_CLASS))
    if kind:
        summary["item_type"] = kind
        summary["meeting"] = meeting_details(item)
    return summary


def _mail_summary(item) -> dict:
    return {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "sender": get_smtp(item) or str(_safe(lambda: item.SenderEmailAddress, "unknown")),
        "sender_name": str(_safe(lambda: item.SenderName, "unknown")),
        "received_time": iso(_safe(lambda: item.ReceivedTime, None)),
        "folder": _folder_path(item),
        "unread": bool(item.UnRead),
        **_flag(item),
        "has_attachments": bool(item.Attachments.Count > 0),
        "attachment_count": item.Attachments.Count,
        "conversation_id": str(_safe(lambda: item.ConversationID)),
        "thread_depth": thread_depth(_safe(lambda: item.ConversationIndex, None)),
        "categories": str(_safe(lambda: item.Categories)),
    }


def format_email_full(item, body_max_length: int = DEFAULT_BODY_CHARS, trim_history: bool = True) -> dict:
    """Extract full email details including body.

    ``trim_history=True`` (default) removes the quoted earlier messages under a reply
    before applying the length cap; ``body_trimmed`` says whether anything was removed.
    Long links are shortened first (``links_shortened``); ``body_max_length`` 0 = no cap.
    """
    result = format_email_summary(item)
    result["sent_time"] = iso(_safe(lambda: item.SentOn, None))
    result["recipients"] = format_recipients(item)
    # A meeting item has no To/CC strings of its own; build them from its recipients.
    for field in ("to", "cc"):
        names = "; ".join(r["name"] for r in result["recipients"] if r["type"] == field)
        result[field] = str(_safe(lambda: getattr(item, field.upper() if field == "cc" else "To")) or names)
    if result.get("item_type") == "meeting_request":
        result["how_to_answer"] = ("respond_to_invite accepts, tentatively accepts or declines this invitation "
                                   "(it sends, so it needs allow_send and the user's yes); draft_reply writes "
                                   "an email back to the organiser.")
    result.update(clean_body(item.Body or "", trim_history=trim_history, max_length=body_max_length))
    return result


# --- Calendar formatting ---


def format_event_summary(item, calendar: str = "") -> dict:
    """Extract key fields from an Outlook AppointmentItem."""
    summary = {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "start": iso(item.Start),
        "end": iso(item.End),
        "duration": item.Duration,
        "location": item.Location or "",
        "organizer": item.Organizer or "",
        "is_recurring": bool(item.IsRecurring),
        "all_day": bool(item.AllDayEvent),
        "busy_status": BUSY_STATUS_NAMES.get(item.BusyStatus, "unknown"),
        "meeting_status": MEETING_STATUS_NAMES.get(item.MeetingStatus, "unknown"),
        "required_attendees": item.RequiredAttendees or "",
        "optional_attendees": item.OptionalAttendees or "",
        "categories": str(_safe(lambda: item.Categories)),
    }
    if calendar:
        summary["calendar"] = calendar
    return summary


ATTENDEE_ROLES = {1: "required", 2: "optional", 3: "resource"}
_RESPONSE_BUCKET = {"accepted": "accepted", "tentative": "tentative", "declined": "declined"}


def attendee_responses(item) -> tuple[list[dict], dict]:
    """Every attendee of a meeting with their response, and the names grouped by
    response (accepted, tentative, declined, no_response). The organiser is listed but
    not grouped. Outlook tracks responses only for meetings the user organises; on a
    received meeting the other attendees show as "none"."""
    attendees: list[dict] = []
    groups: dict = {"accepted": [], "tentative": [], "declined": [], "no_response": []}
    try:
        recipients = item.Recipients
        for i in range(recipients.Count):
            recipient = recipients.Item(i + 1)
            try:
                status = RESPONSE_NAMES.get(int(_safe(lambda: recipient.MeetingResponseStatus, 0) or 0), "unknown")
                name = str(recipient.Name or "")
                attendees.append({
                    "name": name,
                    "address": recipient_address(recipient),
                    "role": ATTENDEE_ROLES.get(int(_safe(lambda: recipient.Type, 1) or 1), "required"),
                    "response": status,
                })
                if status != "organized":
                    groups[_RESPONSE_BUCKET.get(status, "no_response")].append(name)
            except Exception:
                continue
    except Exception:
        pass
    return attendees, groups


def recurrence_info(item) -> dict:
    """``recurrence_state`` and, for a recurring item, ``recurrence`` (the pattern as
    plain data) and ``recurrence_summary`` (one line)."""
    out = {"recurrence_state": recurrence.STATE_NAMES.get(int(_safe(lambda: item.RecurrenceState, 0) or 0), "unknown")}
    if bool(_safe(lambda: item.IsRecurring, False)):
        try:
            desc = recurrence.describe(item.GetRecurrencePattern())
            out["recurrence"] = desc
            out["recurrence_summary"] = recurrence.summary(desc)
        except Exception as e:
            out["recurrence"] = {"error": str(e)}
    return out


def format_event_full(item, body_max_length: int = 5000, calendar: str = "") -> dict:
    """Full event details including body, attendees with their responses, and the
    recurrence pattern when there is one."""
    result = format_event_summary(item, calendar)
    result["body"] = truncate(item.Body or "", body_max_length)
    result["reminder_set"] = bool(item.ReminderSet)
    result["reminder_minutes"] = (
        item.ReminderMinutesBeforeStart if item.ReminderSet else None
    )
    result["categories"] = item.Categories or ""
    result["response_status"] = RESPONSE_NAMES.get(item.ResponseStatus, "unknown")
    attendees, groups = attendee_responses(item)
    if attendees:
        result["attendees"] = attendees
        result["responses"] = groups
        result["responses_tracked"] = int(_safe(lambda: item.MeetingStatus, 0) or 0) == 1  # olMeeting: the user organises it
        if not result["responses_tracked"]:
            result["responses_note"] = ("Outlook tracks attendee responses only for the organiser; this meeting was "
                                        "received, so only the user's own response_status is known here.")
    result.update(recurrence_info(item))
    return result


# --- Task formatting ---


def format_task_summary(item) -> dict:
    """Extract key fields from an Outlook TaskItem."""
    return {
        "entry_id": item.EntryID,
        "subject": item.Subject or "(no subject)",
        "status": TASK_STATUS_NAMES.get(item.Status, "unknown"),
        "percent_complete": item.PercentComplete,
        "due_date": iso_date(_safe(lambda: item.DueDate, None)),
        "start_date": iso_date(_safe(lambda: item.StartDate, None)),
        "importance": IMPORTANCE_NAMES.get(item.Importance, "normal"),
        "complete": bool(item.Complete),
        "categories": item.Categories or "",
        "owner": item.Owner or "",
    }


def format_task_full(item, body_max_length: int = 5000) -> dict:
    """Full task details including body."""
    result = format_task_summary(item)
    result["body"] = truncate(item.Body or "", body_max_length)
    result["reminder_set"] = bool(item.ReminderSet)
    result["date_completed"] = (
        iso(_safe(lambda: item.DateCompleted, None)) if item.Complete else None
    )
    return result
