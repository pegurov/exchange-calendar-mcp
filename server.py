"""MCP server for on-premise Microsoft Exchange calendars (EWS, self-signed SSL supported)."""

import os
import subprocess
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

from exchangelib import (
    Account,
    CalendarItem,
    Configuration,
    Credentials,
    DELEGATE,
    EWSDate,
    EWSDateTime,
    EWSTimeZone,
    Attendee,
    Mailbox,
)
from exchangelib.properties import Email
from exchangelib.protocol import BaseProtocol, NoVerifyHTTPAdapter
from exchangelib.recurrence import Recurrence, DailyPattern, WeeklyPattern
from mcp.server.fastmcp import FastMCP

# Allow self-signed certs if needed
if os.environ.get("EXCHANGE_NO_VERIFY_SSL"):
    BaseProtocol.HTTP_ADAPTER_CLS = NoVerifyHTTPAdapter

mcp = FastMCP("exchange-calendar")


def _get_local_tz() -> ZoneInfo:
    """Get system timezone as a proper IANA ZoneInfo (e.g. Europe/Moscow, Asia/Bangkok)."""
    try:
        link = os.readlink("/etc/localtime")
        iana_name = link.split("zoneinfo/")[-1]
        return ZoneInfo(iana_name)
    except Exception:
        return ZoneInfo("UTC")


LOCAL_TZ = _get_local_tz()
EWS_TZ = EWSTimeZone.from_timezone(LOCAL_TZ)


def _get_keychain_password(service: str, account: str) -> str:
    result = subprocess.run(
        ["security", "find-generic-password", "-s", service, "-a", account, "-w"],
        capture_output=True, text=True, check=True,
    )
    return result.stdout.strip()


_account_cache = None


def get_account() -> Account:
    global _account_cache
    if _account_cache is not None:
        return _account_cache

    server = os.environ.get("EXCHANGE_SERVER")
    if not server:
        raise RuntimeError(
            "EXCHANGE_SERVER env var is required "
            "(set it to your Exchange host, e.g. mail.example.com)"
        )
    email = os.environ.get("EXCHANGE_EMAIL")
    if not email:
        raise RuntimeError(
            "EXCHANGE_EMAIL env var is required "
            "(set it to your corporate email in the MCP client config)"
        )
    username = os.environ.get("EXCHANGE_USERNAME", email)
    password = _get_keychain_password("exchange-calendar-mcp", email)

    creds = Credentials(username=username, password=password)
    config = Configuration(server=server, credentials=creds)
    _account_cache = Account(
        primary_smtp_address=email,
        config=config,
        autodiscover=False,
        access_type=DELEGATE,
    )
    return _account_cache


def _ensure_ews_datetime(dt):
    """Convert EWSDate (all-day) to EWSDateTime at midnight for consistent comparisons."""
    if isinstance(dt, EWSDateTime):
        return dt
    if isinstance(dt, EWSDate):
        return EWSDateTime(dt.year, dt.month, dt.day, 0, 0, 0, tzinfo=EWS_TZ)
    return dt


def to_local(dt):
    dt = _ensure_ews_datetime(dt)
    if hasattr(dt, "astimezone"):
        return dt.astimezone(LOCAL_TZ)
    return dt


def to_ews_dt(date_str: str, hour: int = 0, minute: int = 0) -> EWSDateTime:
    d = datetime.strptime(date_str, "%Y-%m-%d")
    return EWSDateTime(d.year, d.month, d.day, hour, minute, 0, tzinfo=EWS_TZ)


def parse_datetime(s: str) -> EWSDateTime:
    """Parse 'YYYY-MM-DD HH:MM' into EWSDateTime."""
    dt = datetime.strptime(s, "%Y-%m-%d %H:%M")
    return EWSDateTime(dt.year, dt.month, dt.day, dt.hour, dt.minute, 0, tzinfo=EWS_TZ)


def format_event(item) -> dict:
    attendees = []
    for attr in ("required_attendees", "optional_attendees"):
        for a in getattr(item, attr, None) or []:
            attendees.append({
                "name": a.mailbox.name or "",
                "email": a.mailbox.email_address or "",
                "response": a.response_type or "unknown",
                "required": attr == "required_attendees",
            })

    return {
        "id": item.id,
        "change_key": item.changekey,
        "subject": item.subject or "(no subject)",
        "start": str(to_local(item.start)),
        "end": str(to_local(item.end)),
        "location": item.location or "",
        "organizer": item.organizer.email_address if item.organizer else "",
        "body_preview": (item.text_body or "")[:500],
        "is_all_day": item.is_all_day,
        "is_recurring": item.is_recurring,
        "my_response": item.my_response_type or "unknown",
        "attendees": attendees,
        "categories": list(item.categories or []),
        "sensitivity": item.sensitivity or "normal",
    }


# ─── Read ────────────────────────────────────────────────────────────────────

@mcp.tool()
def list_events(date: str = "", days: int = 1) -> list[dict]:
    """List calendar events for a date range.

    Args:
        date: Start date YYYY-MM-DD. Defaults to today.
        days: Number of days (default 1, max 14).
    """
    account = get_account()
    if date:
        start = to_ews_dt(date)
    else:
        now = datetime.now(LOCAL_TZ)
        start = EWSDateTime(now.year, now.month, now.day, 0, 0, 0, tzinfo=EWS_TZ)

    end = start + timedelta(days=min(days, 14))
    events = account.calendar.view(start=start, end=end)
    return [format_event(e) for e in sorted(events, key=lambda e: _ensure_ews_datetime(e.start))]


@mcp.tool()
def get_event(event_id: str, change_key: str) -> dict:
    """Get full details of a calendar event including full body text.

    Args:
        event_id: The event ID from list_events.
        change_key: The change_key from list_events.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    result = format_event(item)
    result["body_full"] = (item.text_body or "")[:5000]
    return result


@mcp.tool()
def list_events_week() -> list[dict]:
    """List all calendar events for the current work week (Mon-Fri)."""
    today = datetime.now(LOCAL_TZ)
    monday = today - timedelta(days=today.weekday())
    return list_events(date=monday.strftime("%Y-%m-%d"), days=5)


@mcp.tool()
def tomorrow_agenda() -> list[dict]:
    """Get tomorrow's calendar agenda."""
    tomorrow = datetime.now(LOCAL_TZ) + timedelta(days=1)
    return list_events(date=tomorrow.strftime("%Y-%m-%d"), days=1)


# ─── Free/Busy ───────────────────────────────────────────────────────────────

@mcp.tool()
def free_busy(date: str = "", days: int = 1) -> list[dict]:
    """Show free/busy slots for your calendar.

    Args:
        date: Start date YYYY-MM-DD. Defaults to today.
        days: Number of days (default 1, max 7).
    """
    events = list_events(date=date, days=min(days, 7))
    return [
        {
            "subject": e["subject"],
            "start": e["start"],
            "end": e["end"],
            "is_all_day": e["is_all_day"],
        }
        for e in events
    ]


@mcp.tool()
def check_availability(emails: list[str], date: str, days: int = 1) -> dict:
    """Check free/busy status for multiple people. Useful for finding meeting slots.

    Args:
        emails: List of email addresses (e.g. ["alice@example.com", "bob@example.com"]).
        date: Start date YYYY-MM-DD.
        days: Number of days to check (default 1, max 7).
    """
    account = get_account()
    start = to_ews_dt(date)
    end = start + timedelta(days=min(days, 7))

    accounts = [
        (Email(email_address=email), "Required", False) for email in emails
    ]

    result = {}

    # Try to read each calendar directly — if we have delegate/reviewer
    # permissions this gives us subject + location. Fallback to freebusy-only
    # for mailboxes where we don't have access.
    freebusy_fallback = []
    for email in emails:
        try:
            other = Account(
                primary_smtp_address=email,
                config=account.protocol.config,
                autodiscover=False,
                access_type=DELEGATE,
            )
            events = []
            qs = other.calendar.view(start=start, end=end).only(
                "start", "end", "subject", "location",
                "legacy_free_busy_status", "is_recurring",
            )
            for item in qs:
                subj = item.subject
                if isinstance(subj, list):
                    subj = subj[0] if subj else None
                loc = item.location
                if isinstance(loc, list):
                    loc = loc[0] if loc else None
                ev = {
                    "start": str(to_local(item.start)),
                    "end": str(to_local(item.end)),
                    "status": item.legacy_free_busy_status or "Busy",
                }
                if subj:
                    ev["subject"] = subj
                if loc:
                    ev["location"] = loc
                if item.is_recurring is not None:
                    ev["is_recurring"] = item.is_recurring
                events.append(ev)
            result[email] = events
        except Exception:
            freebusy_fallback.append(email)

    if freebusy_fallback:
        fb_accounts = [
            (Email(email_address=e), "Required", False) for e in freebusy_fallback
        ]
        infos = account.protocol.get_free_busy_info(
            accounts=fb_accounts, start=start, end=end,
        )
        for email, info in zip(freebusy_fallback, infos):
            events = []
            if hasattr(info, "calendar_events"):
                for ev in (info.calendar_events or []):
                    events.append({
                        "start": str(to_local(ev.start)),
                        "end": str(to_local(ev.end)),
                        "status": ev.busy_type,
                    })
            result[email] = events

    return result


@mcp.tool()
def find_free_slots(
    emails: list[str],
    date: str,
    days: int = 5,
    duration_minutes: int = 30,
    work_start_hour: int = 10,
    work_end_hour: int = 19,
    include_tentative: bool = False,
) -> list[dict]:
    """Find common free time slots for a group of people.

    Args:
        emails: Email addresses of all participants (including yourself if needed).
        date: Start date YYYY-MM-DD to search from.
        days: Number of days to search (default 5, max 14).
        duration_minutes: Required meeting duration in minutes (default 30).
        work_start_hour: Earliest meeting start hour (default 10).
        work_end_hour: Latest meeting end hour (default 19).
        include_tentative: If True, count Tentative as busy (default False — Tentative slots stay available).
    """
    availability = check_availability(emails, date, min(days, 14))

    busy_statuses = {"Busy", "OOF"}
    if include_tentative:
        busy_statuses.add("Tentative")

    # Collect all busy intervals per day
    busy_intervals = []
    for email, events in availability.items():
        for ev in events:
            if ev["status"] in busy_statuses:
                s = datetime.fromisoformat(ev["start"])
                e = datetime.fromisoformat(ev["end"])
                busy_intervals.append((s, e))

    busy_intervals.sort()
    start_date = datetime.strptime(date, "%Y-%m-%d").replace(tzinfo=LOCAL_TZ)
    slots = []

    for day_offset in range(min(days, 14)):
        day = start_date + timedelta(days=day_offset)
        if day.weekday() >= 5:  # skip weekends
            continue

        day_start = day.replace(hour=work_start_hour, minute=0, second=0)
        day_end = day.replace(hour=work_end_hour, minute=0, second=0)

        # Get busy periods for this day
        day_busy = []
        for bs, be in busy_intervals:
            if be > day_start and bs < day_end:
                day_busy.append((max(bs, day_start), min(be, day_end)))

        # Merge overlapping intervals
        merged = []
        for bs, be in sorted(day_busy):
            if merged and bs <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], be))
            else:
                merged.append((bs, be))

        # Find gaps
        cursor = day_start
        for bs, be in merged:
            if (bs - cursor).total_seconds() >= duration_minutes * 60:
                slots.append({
                    "date": day.strftime("%Y-%m-%d"),
                    "start": cursor.strftime("%H:%M"),
                    "end": bs.strftime("%H:%M"),
                    "duration_minutes": int((bs - cursor).total_seconds() / 60),
                })
            cursor = max(cursor, be)

        if (day_end - cursor).total_seconds() >= duration_minutes * 60:
            slots.append({
                "date": day.strftime("%Y-%m-%d"),
                "start": cursor.strftime("%H:%M"),
                "end": day_end.strftime("%H:%M"),
                "duration_minutes": int((day_end - cursor).total_seconds() / 60),
            })

    return slots


# ─── Contacts / Name resolution ──────────────────────────────────────────────

@mcp.tool()
def resolve_names(query: str, limit: int = 10) -> list[dict]:
    """Find corporate users by partial name, login or email prefix via Exchange GAL.

    Useful when the user says "Роман Гаев" or "rsgaevoy" and you need their email
    before calling check_availability / find_free_slots / create_event.

    Args:
        query: Partial name ('Роман Гаев'), corporate login ('rsgaevoy') or email prefix.
        limit: Max results (default 10).
    """
    account = get_account()
    # Warm up the protocol — without this, resolve_names can fail with
    # "'NoneType' object has no attribute 'api_version'" on the first call.
    _ = account.root

    try:
        results = list(account.protocol.resolve_names(
            [query],
            return_full_contact_data=True,
            search_scope="ActiveDirectory",
        ))
    except TypeError:
        # Older exchangelib signatures don't accept search_scope.
        results = list(account.protocol.resolve_names(
            [query], return_full_contact_data=True,
        ))

    out = []
    for r in results[:limit]:
        if isinstance(r, Exception):
            continue
        if isinstance(r, tuple):
            mb, contact = r
        else:
            mb, contact = r, None

        email = getattr(mb, "email_address", None) or ""
        name = (getattr(contact, "display_name", None) if contact else None) \
            or getattr(mb, "name", None) or ""
        out.append({
            "name": name,
            "email": email,
            "title": (getattr(contact, "job_title", None) if contact else "") or "",
            "department": (getattr(contact, "department", None) if contact else "") or "",
        })
    return out


@mcp.tool()
def search_contacts(query: str, limit: int = 10) -> list[dict]:
    """Search your personal Contacts folder by name or email substring.

    Args:
        query: Substring to match against contact display name, given/surname, or email.
        limit: Max results (default 10).
    """
    account = get_account()
    q = query.lower()
    hits = []
    for c in account.contacts.all()[:500]:
        blob = " ".join(
            x for x in [
                getattr(c, "display_name", None),
                getattr(c, "given_name", None),
                getattr(c, "surname", None),
            ] if x
        ).lower()
        emails = [e.email for e in (getattr(c, "email_addresses", None) or []) if getattr(e, "email", None)]
        if q in blob or any(q in (em or "").lower() for em in emails):
            hits.append({
                "name": getattr(c, "display_name", "") or "",
                "emails": emails,
                "company": getattr(c, "company_name", "") or "",
            })
            if len(hits) >= limit:
                break
    return hits


# ─── Create / Modify ─────────────────────────────────────────────────────────

def _build_recurrence(
    pattern_type: str,
    interval: int,
    weekdays: list[str],
    end_date: str,
    count: int,
    start_dt,
) -> Recurrence | None:
    """Build an exchangelib Recurrence from simplified params. Returns None if pattern_type is empty."""
    if not pattern_type:
        return None

    pt = pattern_type.lower()
    if pt == "weekly":
        if not weekdays:
            raise ValueError("recurrence_weekdays is required for weekly pattern (e.g. ['Wednesday'])")
        pattern = WeeklyPattern(interval=interval, weekdays=weekdays)
    elif pt == "daily":
        pattern = DailyPattern(interval=interval)
    else:
        raise ValueError(f"Unsupported recurrence_pattern: {pattern_type!r}. Use 'weekly' or 'daily'.")

    start_date = start_dt.date() if hasattr(start_dt, "date") else start_dt
    kwargs = {
        "pattern": pattern,
        "start": EWSDate(start_date.year, start_date.month, start_date.day),
    }
    if end_date:
        ed = datetime.strptime(end_date, "%Y-%m-%d").date()
        kwargs["end"] = EWSDate(ed.year, ed.month, ed.day)
    elif count > 0:
        kwargs["number"] = count
    return Recurrence(**kwargs)


@mcp.tool()
def create_event(
    subject: str,
    start: str,
    end: str,
    attendees: list[str] = [],
    location: str = "",
    body: str = "",
    is_all_day: bool = False,
    recurrence_pattern: str = "",
    recurrence_interval: int = 1,
    recurrence_weekdays: list[str] = [],
    recurrence_end_date: str = "",
    recurrence_count: int = 0,
) -> dict:
    """Create a new calendar event / meeting.

    Args:
        subject: Event title.
        start: Start time as 'YYYY-MM-DD HH:MM' (e.g. '2026-04-08 10:00').
        end: End time as 'YYYY-MM-DD HH:MM'.
        attendees: List of attendee email addresses (sends invites).
        location: Meeting location or room.
        body: Event description / agenda.
        is_all_day: Whether this is an all-day event.
        recurrence_pattern: '' for one-off, or 'weekly' / 'daily' for recurring series.
        recurrence_interval: Repeat every N weeks/days (default 1).
        recurrence_weekdays: For weekly pattern — list of weekday names, e.g. ['Wednesday'].
        recurrence_end_date: Last date of the series as 'YYYY-MM-DD' (empty = no end / use count).
        recurrence_count: Alternative to end_date — number of occurrences (0 = not used).
    """
    account = get_account()

    required_attendees = [
        Attendee(mailbox=Mailbox(email_address=email), response_type="Accept")
        for email in attendees
    ] if attendees else None

    start_dt = parse_datetime(start)
    recurrence = _build_recurrence(
        recurrence_pattern, recurrence_interval, recurrence_weekdays,
        recurrence_end_date, recurrence_count, start_dt,
    )

    item = CalendarItem(
        account=account,
        folder=account.calendar,
        subject=subject,
        start=start_dt,
        end=parse_datetime(end),
        body=body,
        location=location,
        required_attendees=required_attendees,
        is_all_day=is_all_day,
        recurrence=recurrence,
    )
    item.save(send_meeting_invitations="SendToAllAndSaveCopy" if attendees else "SendToNone")
    return format_event(item)


@mcp.tool()
def update_event(
    event_id: str,
    change_key: str,
    subject: str = "",
    start: str = "",
    end: str = "",
    location: str = "",
    body: str = "",
    recurrence_pattern: str = "",
    recurrence_interval: int = 1,
    recurrence_weekdays: list[str] = [],
    recurrence_end_date: str = "",
    recurrence_count: int = 0,
    scope: str = "auto",
) -> dict:
    """Update an existing calendar event. Only provided fields will be changed.

    For recurring events the id returned by list_events / search_events typically
    refers to a single occurrence. By default this tool edits that occurrence
    only (it becomes an Exception); the master series is left intact. To change
    the whole series — its time, subject, or recurrence range — pass
    scope='series', or simply pass any recurrence_* parameter (which forces
    series scope, since recurrence lives on the master).

    Args:
        event_id: Event ID from list_events.
        change_key: Change key from list_events.
        subject: New subject (empty = don't change).
        start: New start time 'YYYY-MM-DD HH:MM' (empty = don't change).
        end: New end time 'YYYY-MM-DD HH:MM' (empty = don't change).
        location: New location (empty = don't change).
        body: New body text (empty = don't change).
        recurrence_pattern: '' to keep existing, or 'weekly' / 'daily' to set a new series.
        recurrence_interval: Repeat every N weeks/days (default 1).
        recurrence_weekdays: For weekly pattern — list of weekday names, e.g. ['Wednesday'].
        recurrence_end_date: Last date of the series as 'YYYY-MM-DD'.
        recurrence_count: Alternative to end_date — number of occurrences.
        scope: 'auto' (default) — series for recurrence_* changes, occurrence otherwise;
               'occurrence' — only this instance (becomes Exception);
               'series' — the whole master series (all future occurrences).
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)

    if scope not in ("auto", "occurrence", "series"):
        raise ValueError(f"Invalid scope: {scope!r}. Use 'auto', 'occurrence', or 'series'.")
    changing_recurrence = bool(recurrence_pattern) or bool(recurrence_end_date) or recurrence_count > 0
    effective_scope = "series" if (scope == "series" or (scope == "auto" and changing_recurrence)) else "occurrence"

    if effective_scope == "series" and getattr(item, "type", None) in ("Occurrence", "Exception"):
        master = item.recurring_master()
        master.refresh()
        item = master

    update_fields = []
    if subject:
        item.subject = subject
        update_fields.append("subject")
    if start:
        item.start = parse_datetime(start)
        update_fields.append("start")
    if end:
        item.end = parse_datetime(end)
        update_fields.append("end")
    if location:
        item.location = location
        update_fields.append("location")
    if body:
        item.body = body
        update_fields.append("body")
    if recurrence_pattern:
        item.recurrence = _build_recurrence(
            recurrence_pattern, recurrence_interval, recurrence_weekdays,
            recurrence_end_date, recurrence_count, item.start,
        )
        update_fields.append("recurrence")
    elif recurrence_end_date or recurrence_count > 0:
        if item.recurrence is None:
            raise ValueError("Event is not recurring; cannot set recurrence range without pattern")
        new_kwargs = {
            "pattern": item.recurrence.pattern,
            "start": item.recurrence.boundary.start,
        }
        if recurrence_end_date:
            ed = datetime.strptime(recurrence_end_date, "%Y-%m-%d").date()
            new_kwargs["end"] = EWSDate(ed.year, ed.month, ed.day)
        else:
            new_kwargs["number"] = recurrence_count
        item.recurrence = Recurrence(**new_kwargs)
        update_fields.append("recurrence")

    if not update_fields:
        return format_event(item)

    # Exclude timezone fields — Exchange rejects them on recurring event occurrences
    tz_fields = {f.name for f in type(item).FIELDS if hasattr(f, 'field_uri') and 'TimeZone' in getattr(f, 'field_uri', '')}
    update_fields = [f for f in update_fields if f not in tz_fields]

    item.save(update_fields=update_fields, send_meeting_invitations="SendToAllAndSaveCopy")
    return format_event(item)


@mcp.tool()
def cancel_event(event_id: str, change_key: str, message: str = "") -> str:
    """Cancel a meeting you organized (sends cancellation to attendees).

    Args:
        event_id: Event ID.
        change_key: Change key.
        message: Optional cancellation message (written into the event body before cancellation).
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    if message:
        item.body = message
        item.save(update_fields=["body"], send_meeting_invitations="SendToNone")
        item = account.calendar.get(id=item.id, changekey=item.changekey)
    item.cancel()
    return f"Cancelled: {item.subject}"


# ─── Respond ─────────────────────────────────────────────────────────────────

@mcp.tool()
def accept_event(event_id: str, change_key: str, message: str = "") -> str:
    """Accept a meeting invitation.

    Args:
        event_id: Event ID.
        change_key: Change key.
        message: Optional response message.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    item.accept(body=message if message else None)
    return f"Accepted: {item.subject}"


@mcp.tool()
def decline_event(event_id: str, change_key: str, message: str = "") -> str:
    """Decline a meeting invitation.

    Args:
        event_id: Event ID.
        change_key: Change key.
        message: Optional decline reason.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    item.decline(body=message if message else None)
    return f"Declined: {item.subject}"


@mcp.tool()
def tentatively_accept_event(event_id: str, change_key: str, message: str = "") -> str:
    """Tentatively accept a meeting invitation.

    Args:
        event_id: Event ID.
        change_key: Change key.
        message: Optional response message.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    item.tentatively_accept(body=message if message else None)
    return f"Tentatively accepted: {item.subject}"


@mcp.tool()
def propose_new_time(event_id: str, change_key: str, start: str, end: str, message: str = "") -> str:
    """Propose a new time for a meeting you were invited to. Sends a tentative accept with proposed times.

    Args:
        event_id: Event ID.
        change_key: Change key.
        start: Proposed new start time 'YYYY-MM-DD HH:MM'.
        end: Proposed new end time 'YYYY-MM-DD HH:MM'.
        message: Optional message to the organizer.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    kwargs = {
        "proposed_start": parse_datetime(start),
        "proposed_end": parse_datetime(end),
    }
    if message:
        kwargs["body"] = message
    item.tentatively_accept(**kwargs)
    return f"Proposed new time for: {item.subject} ({start} - {end})"


# ─── Forward ─────────────────────────────────────────────────────────────────

@mcp.tool()
def forward_event(event_id: str, change_key: str, to_emails: list[str], body: str = "") -> str:
    """Forward a calendar event to other people.

    Args:
        event_id: Event ID.
        change_key: Change key.
        to_emails: List of email addresses to forward to.
        body: Optional message to include.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    to_recipients = [Mailbox(email_address=e) for e in to_emails]
    item.forward(subject=f"FW: {item.subject}", body=body, to_recipients=to_recipients)
    return f"Forwarded '{item.subject}' to {', '.join(to_emails)}"


# ─── Delete ──────────────────────────────────────────────────────────────────

@mcp.tool()
def delete_event(event_id: str, change_key: str) -> str:
    """Delete a calendar event (moves to trash).

    Args:
        event_id: Event ID.
        change_key: Change key.
    """
    account = get_account()
    item = account.calendar.get(id=event_id, changekey=change_key)
    subject = item.subject
    item.move_to_trash()
    return f"Moved to trash: {subject}"


# ─── Search ──────────────────────────────────────────────────────────────────

@mcp.tool()
def search_events(query: str, days_back: int = 30, days_forward: int = 30) -> list[dict]:
    """Search calendar events by subject text.

    Args:
        query: Text to search for in event subjects.
        days_back: How many days back to search (default 30).
        days_forward: How many days forward to search (default 30).
    """
    account = get_account()
    now = datetime.now(LOCAL_TZ)
    start = EWSDateTime.from_datetime((now - timedelta(days=days_back)).replace(
        hour=0, minute=0, second=0, microsecond=0, tzinfo=LOCAL_TZ
    ))
    end = EWSDateTime.from_datetime((now + timedelta(days=days_forward)).replace(
        hour=23, minute=59, second=59, microsecond=0, tzinfo=LOCAL_TZ
    ))

    events = account.calendar.view(start=start, end=end)
    query_lower = query.lower()
    results = [
        format_event(e) for e in events
        if query_lower in (e.subject or "").lower()
    ]
    return sorted(results, key=lambda e: e["start"])


if __name__ == "__main__":
    mcp.run()
