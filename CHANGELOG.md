# Changelog

All notable changes to this fork. The version is in `pyproject.toml` and
`outlook_desktop_mcp.__version__`; `outlook-desktop-mcp.exe --version` and `health_check` report it.

## 0.14.1 - 2026-12-11

### Added
- **`reschedule_meeting`**: move a meeting the user organises to a new start (and end and
  location) and send the update to the attendees. Same `allow_send` switch and two calls as
  `cancel_meeting`: the first returns the current time, the new time and the attendees with a
  `confirm_token`; the second saves and sends. Without `end` the meeting keeps its length.
  The invitation's text, Teams link included, is not touched. A never-sent invitation is
  changed without sending. One occurrence of a recurring series can be moved; a whole
  series cannot. `update_event` still changes a meeting without telling anyone.

## 0.14.0 - 2026-12-11

### Fixed
- **Meeting invitations in the Inbox were invisible.** `list_emails` and `search_emails`
  dropped everything that was not a plain email, so an invitation that arrived an hour after
  a thread's last message could not be found by subject, sender or date, and Claude reported
  that nothing had come. Meeting requests, cancellations and attendees' responses are now
  returned beside emails, each with `item_type` (`meeting_request`, `meeting_cancellation`,
  `meeting_accepted`, `meeting_tentative`, `meeting_declined`) and a `meeting` block: start,
  end, location, organizer, `your_response` and the calendar event's id. `read_email`,
  `reply_context`, `draft_reply`, `move_email` and mark read/unread accept them too, so a
  reply can go on the invitation itself.
- **`search_events` matched the subject only.** An invitation from jmiller@redpathcpas.com
  titled "Heartland QoE Kickoff" was not found by "Redpath". It now matches location,
  organiser and attendee names, and attendees' email addresses when the names miss.

### Added
- **`respond_to_invite`**: accept, tentatively accept or decline an invitation, with an
  optional note to the organiser. It sends, so it is refused unless `allow_send` is on and
  takes two calls like `send_drafts`: the first returns the meeting and the response for
  the user to see, with a `confirm_token`; the second sends, and only if the meeting,
  response and note are the ones that were shown. A declined meeting is removed from the
  calendar, as Outlook's own button does. "Propose New Time" is not available to programs.
- **`cancel_meeting`**: cancel a meeting the user organises and tell the attendees, with the
  same switch and two calls; the first lists the attendees. An invitation that was never
  sent is deleted and nobody is told. A recurring series needs `occurrence_date` or
  `whole_series`.
- The server's instructions say that an empty search does not outweigh the user saying an
  item is in their inbox: list the period without a query first.
- `tests/invite_live_check.py`: an invitation, a response and a cancellation between two of
  the user's own accounts.

## 0.13.0 - 2026-11-17

### Added
- **Sending, off by default.** `send_drafts` sends the unsent emails in one account's Drafts
  folder, all of them or the oldest `limit`, one at a time with a random pause between
  (`send_delay_min_s` to `send_delay_max_s`, 20 to 45 seconds), as the Double Tap scripts
  did. Three things stand between a request and an email going out:
  - the `allow_send` setting, which is off until the user asks for sending;
  - a listing call: without a `confirm_token` the tool sends nothing and returns the drafts
    that would go, for Claude to show and ask about;
  - the token: the second call sends exactly the drafts that were listed, so one written
    after the listing does not go. A token works once and for 30 minutes.

  The batch runs in the background, so the call returns at once and a long batch is not cut
  off by the tool time limit. `send_status` reports progress and `cancel_send` stops the
  emails not sent yet. A draft that has left Drafts, has no recipient or has one Outlook
  cannot resolve is skipped and reported. A draft selected in Outlook's reading pane, which
  Outlook will not send, goes as a copy and the original is removed. If Outlook stops
  answering mid-send the batch stops and says to check Sent Items. Closing Claude or Outlook
  ends the batch; unsent drafts stay in Drafts. Meeting invitations are still never sent.
- **`draft_reply` takes `cc` and `bcc`**, added to the recipients Outlook's reply already
  has; someone the reply put in To who is named there moves to that line, keeping their
  directory entry.
- `tests/send_live_check.py`: sends two emails to the account's own address and refuses to
  run if that account's Drafts folder is not empty.

### Changed
- The server's instructions, README, SETUP and CLAUDE.md no longer say that nothing can be
  sent: the draft tools never send, and sending is one opt-in tool.

## 0.12.0 - 2026-11-17

### Added
- **`remove_attachment`** takes a file off a draft by `attachment_index`, by `filename`
  (every copy under that name) or with `all_files`. A stale NDA could only be joined by
  the new one; both then had to be deleted by hand in Outlook. Pictures in the body (a
  signature logo, a pasted image) are attachments too and are never removed: asking for one
  by index is refused, and `all_files` leaves them. Drafts only; a sent or received message
  is refused.
- **`add_attachment` with `replace=true`** removes the copy already on the draft under the
  same filename once the new one is attached. A draft keeps its own copy of a file from the
  moment it was attached, so this is how a file regenerated on disk gets into the draft.
- `list_attachments` marks each attachment `inline` (true for a picture in the body).

### Changed
- **`update_draft` moves a recipient instead of typing them in again.** Given
  `cc="cphilbin@…"` for someone already in To, it used to clear the list and write the
  address back as text, discarding the directory entry Outlook had resolved for a colleague
  in the same Exchange organisation. Now a recipient already on the draft (matched by email
  address or name) is kept and only moved between To, CC and BCC, so "Philbin, Chris" stays
  "Philbin, Chris"; other recipients of a replaced list are removed and new ones added.
  Moved recipients keep their place in the draft, so a new address lands after them.
- **Every draft tool reports the recipients Outlook stored**, not the ones it was asked
  for: `to`, `cc`, `bcc`, and `recipients` with name, SMTP address and field for each. A
  recipient that shows as an Exchange directory path (`/o=ExchangeLabs/…`) raises
  `recipient_warning`. The report behind this change had a CC line reading
  `Philbin, Chris </o=ExchangeLabs/…>` after `update_draft`; that display could not be
  reproduced (addresses written as text came back as plain addresses every time, in the
  draft and in its window), so the fix removes the retyping it followed and makes a repeat
  visible in the result.

## 0.11.6 - 2026-11-13

### Fixed
- **`search_emails` with a date could not see the newest mail.** Its filter is in Outlook's
  DASL dialect, whose date literals are UTC, and the server wrote local time into it. In
  New York that moved the whole window five hours back: a reply that arrived at 12:39 was
  invisible to five searches in a row, and so was everything else from the last five
  hours, the mail most often asked about. Dates in those filters are now converted to UTC.
  The same filter is behind `list_emails` with `flagged_only` and `contact_history`.
- **A start time early in the morning matched nothing.** Outlook's other filter dialect
  returns no items for a 24-hour literal such as "07:00" (it works from about 09:00), so
  `list_emails` or `list_events` from 1 to 8 a.m. came back empty. Times are now written
  with AM/PM, which Outlook reads correctly at every hour.
- **An end date with no time left out the day it names.** `end_date="2026-11-12"` meant
  midnight at the start of the 12th. It now means through the end of that day, for mail
  and for events.
- With a `start_date` and no `end_date`, nothing caps the range at "now": the cap was cut
  to the minute and dropped mail that arrived in the current minute.
- A date carrying a UTC offset ("…T12:00:00-05:00") is converted to local time instead of
  having its offset ignored.

## 0.11.5 - 2026-11-13

### Added
- **Two blank lines above the sign-off, on every draft.** Whatever the text has between its
  last paragraph and the closing line ("Best," and the name), the draft gets exactly
  `signoff_blank_lines` empty lines there: 2 by default, and `1` leaves drafts as written.
  A closing counts only when it stands alone on its line above at most two short lines, so
  "Thanks again for all your help so far." is still a sentence. `signoff_phrases` lists the
  closings recognised. It applies to `draft_email`, `draft_reply`, `draft_forward`,
  `draft_forward_event`, `update_draft` and the body of a meeting, and to `html_body` when
  the sign-off is its last `<p>`; the signature, the quoted thread and inline answers are
  not touched.

### Changed
- Several blank lines in a row in a `body` are that many empty lines in the email. They
  used to collapse into one.

## 0.11.4 - 2026-11-13

### Changed
- **Inline answers line up with the text they answer.** Word writes a numbered item as a
  paragraph with a left indent and the number hanging to its left; an answer placed under
  it sat at the margin, under the number. It now takes the item's left indent (from the
  paragraph's own style, or the rule for its class), with no hanging indent and no number,
  so it reads as belonging to the item. Nested items work the same way. Seven answers had
  to be indented by hand through the Paragraph dialog.
- **One blank line follows each inline answer**, unless the message already has one there.
  A blank line typed inside an answer is kept.

### Fixed
- **Blank lines the server wrote had a character on them.** They were paragraphs holding a
  non-breaking space, which Word keeps: click the line and the cursor sits after a space.
  They are now written the way Word writes an empty paragraph, which stores nothing, in the
  top note and in inline answers alike. Office's namespace is declared on the message when
  it is missing, since Word needs it to read that form.
- **Gaps are empty paragraphs, never spacing.** 0.11.3 put a bottom margin under a numbered
  item that was followed by a blank line. Each such item is now its own list starting at
  the number typed, with a real empty line between, and Outlook still counts 1, 2, 3.

## 0.11.3 - 2026-11-11

### Fixed
- **A numbered list with blank lines between its items came out as "1. 1. 1."** The
  plain-text `body` of every draft tool was turned into HTML one paragraph at a time, so
  each item separated by a blank line became a list of its own, and Outlook numbers every
  list from 1; a reply went out that way. Consecutive items are now one list whether or not
  blank lines separate them (the blank line becomes space under the item), bullets
  likewise. A list also starts at the number typed (`3.` then `4.` stays 3 and 4), so a
  list that resumes after a paragraph keeps its numbering; a number that goes back to `1.`
  starts a new list. Inline answers use the same code and get the same fix.

## 0.11.2 - 2026-10-30

### Changed
- **Errors say what Outlook said.** pywin32 reports every exception Outlook raises as
  `COM Error (0x80020009): Exception occurred.`, and that was all the tools passed on;
  Outlook's own sentence and error code were dropped. They now lead the message, for example
  `This method can't be used with an inline response mail item. (Outlook error 0x80004005)`.
  A failure with no detail says so and names the common causes. A morning of attachment and
  move failures that all read the same was diagnosed by guesswork; this settles such cases
  in one call.
- **A file Outlook cannot read in place is attached as a copy.** `add_attachment` and the
  `attachments` argument of `draft_email`, `draft_reply` and `draft_forward` retry with an
  identical copy under the same name when `Attachments.Add` fails on the original (a workbook
  open in Excel in a OneDrive folder was the case seen), and the result says so. The copy
  lives in a temp folder only until the draft is saved.
- **Draft tools no longer fail whole over one attachment.** The draft is saved and the file
  is listed in `files_failed` with Outlook's reason, so Claude fixes the cause and uses
  `add_attachment` instead of retrying and leaving duplicates. A path that does not exist is
  still refused up front, before any draft is created. `add_attachment` attaches what it can
  and reports the rest (`status: partial`).
- **`move_email` returns the new entry_id** as JSON (`status: moved`), since the old one
  stops working the moment the email moves. It refuses, in plain words, to move an email that
  is open in an Outlook window: the move would leave that window attached to nothing. When
  Outlook refuses to move a draft that is selected in the Drafts list (the reading pane is
  showing its editor; Outlook calls it an "inline response"), the error says to click a
  different message and try again. A selected email in the Inbox moves as before.

### Fixed
- `update_draft` on a draft the user had open in an Outlook window closed that window when it
  finished, and with `inline_replies` whose anchors were not found it discarded the window's
  unsaved edits. The draft's open window or reading pane is now detected and left alone, and
  the result carries `open_in_outlook`.

## 0.11.1 - 2026-10-29

### Changed
- **Long emails no longer lose their content to tracking links.** A flight confirmation was
  cut off before the flights: the body cap was 5,000 characters and the message was 57,693, of
  which 51,049 were URLs (Outlook renders every HTML link as `text <https://...>`). In the
  mailboxes measured, URLs were 85 to 99 per cent of every long email. Bodies now have each
  URL over 60 characters shortened to `[link: domain]`, links to image files dropped, and
  repeats collapsed, before the cap; the same confirmation comes out at 7,600 characters with
  the itinerary intact, and newsletters shrink by 80 to 98 per cent. Short URLs are kept as
  they are. Results carry `links_shortened`.
- The cap is 8,000 characters (was 5,000) now that links do not fill it. `read_email` takes
  `max_chars` to raise it for a long message, and a truncated body reports
  `body_total_chars` so Claude can ask for the rest instead of saying it was cut off.
  `get_conversation`'s `max_body_chars` can raise the cap as well as lower it; the newest
  message always gets at least the default.

## 0.11.0 - 2026-10-29

### Added
- **`set_flag`**: flag an email for follow-up (no date, today, tomorrow, this week, next
  week, or a date), mark the flag complete, or clear it. Outlook refuses to flag drafts.
- **Inline notes on forwards.** `draft_forward` takes `inline_notes`, the same
  `{"after", "text"}` list as `draft_reply`'s `inline_replies`, for "forward this to Chris
  with my comments under each point". `update_draft` revises them.
- **Attendee responses.** `get_event` lists every attendee with their response and groups
  them (`responses`: accepted, tentative, declined, no_response). Outlook tracks responses
  only for the organiser; `responses_tracked` says whether they mean anything here.
- **Recurring events.** `create_event` and `draft_meeting` take `recurrence`: `daily`,
  `weekly`, `weekdays`, `monthly`, `yearly`, or JSON with `interval`, `days`, `until` or
  `count`. `get_event` describes a series (`recurrence`, `recurrence_summary`). `update_event`
  changes one occurrence with `occurrence_date` and otherwise the whole series (the result
  says which). `delete_event` on a series now refuses unless told `occurrence_date` or
  `whole_series`; before, an occurrence's entry_id deleted the whole series without a word.
- **Find mail by attachment name.** `search_emails` takes `attachment_name`. Outlook cannot
  filter on it, so the search narrows to messages with attachments and reads each one's
  file names (up to 1,500 per folder, within the time limit); matches list their
  `attachments`. Pair it with a sender or a date range.

### Fixed
- Real attachments from Exchange Online senders were taken for inline pictures. Exchange
  stamps a Content-ID on every attachment, and the inline test treated any Content-ID as
  "embedded picture", so `draft_forward` with `include_thread_attachments` silently skipped a
  law firm's .docx and .pdf files and the new name search could not see them. The hidden
  property and the body-reference flag now decide; a Content-ID alone counts only for
  picture files.
- `create_event`, `draft_meeting` and `update_event` accept ISO 8601 with a "T" separator,
  as their descriptions always claimed; Outlook rejected it. Dates now reach Outlook as
  strings it parses itself: pywin32 converts a naive `datetime` from local time to UTC on
  the way into COM, and Outlook reads the result as wall time, so a 09:00 appointment
  landed at 16:00. (`GetOccurrence` needs a datetime, so it gets the wall time labelled
  UTC, which makes that conversion a no-op.)

## 0.10.0 - 2026-10-29

### Added
- **Inline answers.** `draft_reply` takes `inline_replies`, a list of `{"after": <phrase from
  the original>, "text": <answer>}`: each answer is written inside the quoted message, right
  under the paragraph or list item that contains the phrase, in the new `inline_color` setting
  (dark red by default), the way people answer a numbered list point by point in Outlook.
  Anchors are matched on the text a reader sees, so Word's tags, entities and curly quotes in
  between do not matter, and a phrase that repeats ("Confirm ok.") resolves in document order.
  An anchor that is not found saves nothing and is named in the result. `update_draft` takes
  the same parameter and rewrites the set. Until now the only way to answer inline was an HTML
  file pasted by hand.
- **Flagged mail.** Every email summary carries `flagged` (a follow-up flag not yet complete)
  and, when flagged, `flag_due`. `list_emails` and `search_emails` take `flagged_only`; it may
  stand alone in `search_emails` for "my flagged emails". Outlook stores a modern flag as a task
  on the message, which `[FlagStatus]` filters do not see, so the filter uses the task's
  complete property.

### Fixed
- Drafts the server saved showed in Outlook's reading pane without the editor (a bare header
  with "None" in it, no From or Send) until the user opened and closed them once. The hidden
  inspector `GetInspector` creates to fill the reply was never closed, and the draft was saved
  unread where Outlook's own are read. `_save_draft` now marks the draft read and closes the
  inspector after saving.

## 0.9.2 - 2026-10-27

### Changed
- `health_check` no longer reads like a warning about body-text search. `body_search_index`
  is now a plain status ("indexed" or "not indexed", with the probe word) rather than a
  sentence about slow scans, and the tool description says it and `legacy_mode` are
  diagnostics to mention only when the user asks about search speed. A version question got
  a lecture about search indexing; it should not.

## 0.9.1 - 2026-10-27

### Changed
- Wording only. `read_email` and `get_conversation` now say to call `reply_context` as well
  when the user wants to reply or forward: those are the tools Claude loads to read a thread,
  so they were the only descriptions in front of it while it drafted, and neither mentioned
  it. The server instructions, `reply_context`, `draft_reply` and `draft_forward` now say to
  skip the Context block when the thread has already been summarised in the conversation, so
  the block appears once per thread rather than above every draft; the To/CC from
  `reply_context` are still to be used every time.

## 0.9.0 - 2026-10-27

### Added
- **`draft_forward_event`**: forward a calendar event without sending. For a meeting the user
  organises, the recipients are added as attendees and the meeting is saved for the user to
  press Send Update (Outlook offers to send it only to them). For a received meeting or a
  plain appointment, an email with the event attached as .ics, saved to Drafts. Outlook's
  automation has no true "forward invitation" for appointments; the result says which form
  was used.
- **`move_event`**: move an event to another calendar in the same mailbox or in another
  account, one call per event. The result says when the destination will not pop reminders
  (secondary calendars) and when a meeting moved across accounts has become a plain copy that
  the organiser's updates will not reach.
- **Categories per account.** `list_categories` now reads the chosen account's own list (each
  mailbox keeps one; the old code read the profile-wide list whatever account was asked for)
  and names each colour. `create_event`, `draft_meeting` and `update_event` take
  `categories`; `set_category` and all three report `unknown_categories` when a name is not on
  that account's list (Outlook applies it uncoloured). Event and email summaries carry
  `categories`.

### Fixed
- `create_event` without an account went to Outlook's own default mailbox, ignoring the
  `default_account` setting. It now uses the default account like every other tool.

### Changed
- `create_event` and `draft_meeting` say plainly that the server cannot add a Teams link and
  how the user adds one (the Teams Meeting button in the window that opens, or Outlook's "Add
  online meeting to all meetings" option). README and CLAUDE.md say the same.

## 0.8.2 - 2026-10-27

### Fixed
- `contact_history` reported `sent_scan_capped` whenever an account's Sent Items walk examined
  its 100 messages without reaching the requested count, even when every relevant message had
  been found or the window held no more messages. It is now reported only when the walk
  stopped with messages still unread, and `sent_scan_partial` names each such account with how
  many of its sent messages were checked and why it stopped.

## 0.8.1 - 2026-10-27

### Changed
- `reply_context` now counts the messages that come after the one being answered
  (`newer_messages`, `newest_entry_id`) and, when there are any, says in its note to reply
  to the newest unless the user means this one and to tell the user. Before, the result only
  carried `requested_is_newest: false` and left it to the model to notice.

## 0.8.0 - 2026-10-27

Prompted by a Claude Desktop session that took two minutes to find one thread with a company:
nine calls in four rounds, four of them `contact_history` sweeps that found nothing. Replaying
those nine calls read-only: 60.5 s of server time before, 43.8 s after, and the first call now
returns the thread on its own. The one-call form the instructions now steer to,
`search_emails(query="Earl Gray", folder="all", account="all")`, takes 1.2 s.

### Fixed
- **`contact_history` missed mail where the person was only a recipient.** The Inbox tree was
  matched on the sender alone, so a colleague writing to the person with the user copied, and
  the user's own replies filed outside Sent Items, were invisible; a search for the company's
  domain returned nothing although the thread was addressed to it. The To/CC/BCC display
  strings are now matched too, and each hit is tagged `received`, `sent` or `copied` from its
  sender and the account's own addresses (`copied_count` is new).
- **`contact_history` spent 30 s confirming "nothing" in Sent Items.** The Python fallback that
  resolves every recipient when an address-like needle finds nothing natively is now skipped
  when the Inbox tree already showed the address raw, and otherwise capped at 100 messages and
  3 s per account, 6 s per call, reported as `sent_scan_capped`. Legacy mode keeps the old walk.

### Added
- **`search_emails` `match="any"`** (default): the query is looked for in the subject, the
  sender and the recipients in one native filter; `match="subject"` is the old behaviour.
  **`folder="all"`** on `search_emails` and `list_emails` covers the Inbox tree, Sent Items and
  Archive in one call. "My history with company X" is now one call instead of two or more.
- **`contact_history` falls back to subject matches.** When nothing matches a person, the
  result carries `subject_matches` from one cheap subject pass, so a company, deal or project
  name given to the wrong tool still finds its thread.
- **Timing.** `contact_history` and `get_conversation` always report `elapsed_s`; a
  `search_emails`, `list_emails` or `search_events` result that took more than two seconds
  comes back as an object with `elapsed_s`; and the server logs one line per call with the
  tool's name and duration, so a slow session can be explained from Claude's MCP log instead
  of guessed at.
- `tests/perf_check.py` replays the company-name case (`--company`, `--domain`).

### Changed
- Server instructions: a company, deal or project name is a subject search, never
  `contact_history`; start in the default account; use one spelling and widen rather than
  trying variants; at most one confirming call once the answer is in hand.
- Docs checked against the running server: README badges no longer point at upstream's PyPI
  package; the register-from-source command matches SETUP.md; CLAUDE.md and SETUP.md say the
  installer adds Git when missing; CONTRIBUTING.md describes the workflows that actually run.

## 0.7.0 - 2026-10-27

### Added
- **`reply_context`**: before a reply or forward draft is shown in the chat, one call returns
  the recipients Outlook's own Reply or Reply All would address, who is on the thread, a digest
  of the earlier messages and the message being answered in full. Nothing is created or saved.
  The server instructions and the draft tools now ask for a short Context block above every
  reply preview, because the user often has not opened the email in Outlook.
- **`thread_depth`** on every email record: 0 for the first message of a thread, 1 for a reply
  to it, and so on, read from Outlook's ConversationIndex at no cost.
- **`open_in_outlook`** tool: opens any item (email, draft, unsent meeting, appointment, task)
  in an Outlook window when the user asks. Changes nothing.
- `install.ps1` looks for Git and installs it with winget when missing, so the folder can be
  updated with `git pull` later. CLAUDE.md has an "update it" procedure; the README says how to
  update with or without Claude.

### Changed
- **Meetings open, emails do not.** The `open_drafts` boolean is replaced by `open_in_outlook`
  with `none`, `meetings` (default) or `all`. An unsent meeting opens in an Outlook window so it
  is not lost on the calendar; an email draft waits in Drafts. `open_drafts` still works as the
  older name until `open_in_outlook` is set. The per-call `open_in_outlook` argument is gone
  from the draft tools (Claude kept setting it); the tool of the same name covers "open it for me".
- README: what you need (classic Outlook with your accounts added; the Claude desktop app, with
  a paid plan for the guided setup), how to add mailboxes to Outlook first, a path without
  Claude, and how to update. SETUP.md no longer claims free plans lack local servers.
  CONTRIBUTING.md describes this fork rather than upstream's release flow.
- The server instructions and the mail, calendar and task entry-point tools now say this is
  the user's primary mailbox and calendar, so Claude Desktop reaches for Outlook rather than a
  Gmail or Google Calendar connector when the request does not name a service.

## 0.6.0 - 2026-10-27

Searching is now fast. Measured on a profile with five accounts, one of them an 11,000-message
inbox: the nine calls behind two real sessions took 250 s with three timeouts before, 26 s
with none after.

### Changed
- **Outlook filters, Python no longer walks.** The `sender` filter on `list_emails` and
  `search_emails` is a native filter on the sender's name, directory address and SMTP
  address (1 s on 11,000 messages, and complete: the old scan only looked at the newest
  1,000 messages per folder and silently missed older mail from that sender).
- **`search_emails` matches subjects by default.** `include_body=true` also scans message
  text, which opens every message and is slow on big folders; use it last and with a date
  range. Where Windows Search has indexed Outlook bodies, the server detects it once per
  session and body search is fast too (`health_check` reports which).
- **`contact_history`** skips plain appointments before reading anything, reads three
  fields per meeting instead of formatting every occurrence, lets Outlook match recipients
  by the names the person is known by (found from the received side, so an address or
  domain works too), skips Birthdays and holiday calendars, and caches each account's
  calendar list for ten minutes.
- **Shared mailboxes that are not cached locally are skipped by `account="all"`** and
  listed under `accounts_skipped`; every folder listing in such a mailbox is a server round
  trip (18 to 30 s just to find its calendars). Name the mailbox to search it, or set
  `include_shared_in_all`. `list_accounts` and `health_check` flag them.
- **Time limits return results instead of errors.** Long searches stop a few seconds
  before the limit (`call_timeout_s`, default 60) and return what they found with
  `"partial": true`. A call queued behind an overrunning call fails at once with a clear
  message instead of also timing out; a queued call whose caller has given up is skipped.
- Tool descriptions and the server instructions steer Claude to sender and subject
  searches in the default account first, and to `contact_history` only for one known
  person.
- Draft tool descriptions no longer claim drafts open in a window by default (they have
  not since 0.5.0).

### Added
- Settings `include_shared_in_all`, `call_timeout_s` and `legacy_mode`. Legacy mode runs
  the pre-0.6 search paths unchanged, as a runtime fallback; it needs no restart.
- `tests/perf_check.py`: read-only timing of the searches above, for before/after numbers.
- Unit tests for the filter builders, deadlines, the bridge's request bookkeeping and the
  calendar cache.

### Fixed
- `read_attachment` on an Excel file left the workbook open when the requested sheet did
  not exist (or reading raised), so on Windows the temporary copy could not be deleted. The
  workbook is now closed on every path. This is what failed the unit tests in CI for 0.5.0.
- Package metadata pointed at the upstream repository.

## 0.5.0 - 2026-10-27

### Added
- **Settings by conversation.** `get_settings` and `set_setting` tools; settings live in
  `%LOCALAPPDATA%\outlook-desktop-mcp\settings.json`, apply immediately, and survive restarts
  and `git pull`. Environment variables still override.
  - `default_account`: the mailbox tools use when a request does not name one.
  - `hide_accounts`: mailboxes left out of `list_accounts` and `account="all"`.
  - `open_drafts`, `font_family`, `font_size_pt`, `font_color`, `plain_text` moved here.
- **`read_attachment`**: text of PDF, Word, Excel, PowerPoint, CSV, text, HTML and attached
  `.msg` files without saving or opening them, with page/sheet selection and a size cap.
  New libraries: pypdf, python-docx, openpyxl, python-pptx (all pure Python; `install.ps1`
  adds them to an existing install).
- **`contact_history`**: one person across every account, both directions, plus last and
  next meeting with them.
- **`update_draft`**: change the note, subject or recipients of an existing draft. The note
  the server writes is now wrapped in a marker so it can be replaced without touching the
  signature or quoted thread.
- **`add_attachment`** and an `attachments` argument on `draft_email`, `draft_reply` and
  `draft_forward` to attach files from this PC.
- **`draft_forward`**: Outlook's own Forward() with the note above; can forward the newest
  message of the thread and pull attachments from earlier messages.
- **`health_check`**: version, Outlook reachable, accounts, settings, and a timed probe that
  reports when Outlook's "A program is trying to access…" prompt is blocking.
- `account="all"` on `list_emails` and `search_emails`; results carry their account.
- `max_body_chars` on `get_conversation` for a cheap look at long threads.
- `--version` on the server executable.
- Offline unit tests for settings, extraction and draft note markers.

### Changed
- Draft tools no longer open a window by default; they save to Drafts (or the calendar) and
  say where. `open_drafts` turns the window back on.
- Draft text is single-spaced with one blank line between blocks, and plain-text drafts
  render numbered/bulleted lists, `> ` indented lines and `**bold**`.
- The draft tools' descriptions tell Claude to show the full draft in the chat and ask
  before putting it in Outlook.
- `list_accounts` marks the account tools use by default and leaves hidden accounts out.

### Fixed
- Senders inside the user's own Exchange organisation came back as
  `/O=EXCHANGELABS/…`; the message's own SMTP address property is now read first.

## 0.4.0

Fork of Aanerud/outlook-desktop-mcp: drafts only (no tool can send), Windows only, every
calendar, conversation reconstruction, sender/subfolder filters, SMTP address resolution,
ISO dates, trimmed quoted history, Aptos draft styling, Claude-guided installer
(`CLAUDE.md`, `install.ps1`, `install.cmd`, `scripts/configure_claude_desktop.py`).
