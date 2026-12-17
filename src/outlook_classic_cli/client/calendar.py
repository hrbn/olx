"""Calendar (appointment / meeting) COM operations."""

from __future__ import annotations

import datetime as dt
from typing import Any

from outlook_classic_cli.client.folders import _safe_get, get_item_by_id
from outlook_classic_cli.constants import (
    FREE_BUSY_STATUS_MAP,
    OL_APPOINTMENT_ITEM,
    OL_FOLDER_CALENDAR,
    OL_MEETING,
    OL_MEETING_ACCEPTED,
    OL_MEETING_DECLINED,
    OL_MEETING_TENTATIVE,
    OL_RECURS_DAILY,
    OL_RECURS_MONTHLY,
    OL_RECURS_WEEKLY,
    OL_RECURS_YEARLY,
    OL_TO,
)
from outlook_classic_cli.errors import OutlookError
from outlook_classic_cli.schemas import MeetingResponse, Recurrence, RecurrenceType
from outlook_classic_cli.utils.formatting import from_iso, to_iso, truncate


# Keyed by ``.value`` so the maps stay plain-string keyed for the callers
# that look them up with a str.
_RECURRENCE_TYPE_MAP = {
    RecurrenceType.DAILY.value: OL_RECURS_DAILY,
    RecurrenceType.WEEKLY.value: OL_RECURS_WEEKLY,
    RecurrenceType.MONTHLY.value: OL_RECURS_MONTHLY,
    RecurrenceType.YEARLY.value: OL_RECURS_YEARLY,
}

_MEETING_RESPONSE_MAP = {
    MeetingResponse.ACCEPT.value: OL_MEETING_ACCEPTED,
    MeetingResponse.TENTATIVE.value: OL_MEETING_TENTATIVE,
    MeetingResponse.DECLINE.value: OL_MEETING_DECLINED,
}


def _event_summary(event: Any) -> dict[str, Any]:
    recur_state = _safe_get(event, "RecurrenceState", 0)
    return {
        "entry_id": _safe_get(event, "EntryID"),
        "subject": _safe_get(event, "Subject", ""),
        "start": to_iso(_safe_get(event, "Start")),
        "end": to_iso(_safe_get(event, "End")),
        "location": _safe_get(event, "Location", ""),
        "organizer": _safe_get(event, "Organizer", ""),
        "is_recurring": bool(recur_state),
        "all_day": bool(_safe_get(event, "AllDayEvent", False)),
        "preview": truncate(_safe_get(event, "Body", ""), 200),
    }


def _event_full(event: Any) -> dict[str, Any]:
    attendees = []
    if _safe_get(event, "Recipients"):
        for recipient in event.Recipients:
            attendees.append(
                {
                    "name": _safe_get(recipient, "Name"),
                    "address": _safe_get(recipient, "Address"),
                    "type": _safe_get(recipient, "Type"),
                    "response": _safe_get(recipient, "MeetingResponseStatus"),
                }
            )
    return {
        **_event_summary(event),
        "body": _safe_get(event, "Body", ""),
        "attendees": attendees,
        "reminder_minutes": _safe_get(event, "ReminderMinutesBeforeStart"),
        "categories": _safe_get(event, "Categories", ""),
    }


def _apply_recurrence(appt: Any, spec: Recurrence) -> None:
    pattern = appt.GetRecurrencePattern()
    pattern.RecurrenceType = _RECURRENCE_TYPE_MAP[spec.type]
    pattern.Interval = spec.interval
    if spec.occurrences is not None:
        pattern.Occurrences = spec.occurrences
    if spec.end_date is not None:
        pattern.PatternEndDate = from_iso(spec.end_date)


def list_events(
    outlook: Any,
    namespace: Any,
    *,
    start: str | None = None,
    end: str | None = None,
    limit: int = 50,
    include_recurrences: bool = True,
) -> dict[str, Any]:
    cal = namespace.GetDefaultFolder(OL_FOLDER_CALENDAR)
    items = cal.Items
    # Outlook requires the collection sorted ascending by [Start] BEFORE
    # IncludeRecurrences is set, or recurring series expand incorrectly.
    items.Sort("[Start]")
    if include_recurrences:
        items.IncludeRecurrences = True

    start_dt = from_iso(start) or dt.datetime.now()
    end_dt = from_iso(end) or (start_dt + dt.timedelta(days=14))

    # Jet filter dates must be 12-hour + AM/PM; %H with %p would emit
    # e.g. "14:30 PM", which Outlook misparses for afternoon times.
    restrict = (
        f"[Start] >= '{start_dt.strftime('%m/%d/%Y %I:%M %p')}' AND "
        f"[Start] <= '{end_dt.strftime('%m/%d/%Y %I:%M %p')}'"
    )
    filtered = items.Restrict(restrict)

    results: list[dict[str, Any]] = []
    for event in filtered:
        results.append(_event_summary(event))
        if len(results) >= limit:
            break

    return {
        "start": start_dt.isoformat(),
        "end": end_dt.isoformat(),
        "count": len(results),
        "items": results,
    }


def get_event(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    return _event_full(get_item_by_id(namespace, entry_id))


def create_event(
    outlook: Any,
    namespace: Any,
    *,
    subject: str,
    start: str,
    end: str,
    location: str | None = None,
    body: str | None = None,
    attendees: list[str] | None = None,
    is_online_meeting: bool = False,
    reminder_minutes: int | None = 15,
    recurrence: Recurrence | None = None,
) -> dict[str, Any]:
    appt = outlook.CreateItem(OL_APPOINTMENT_ITEM)
    appt.Subject = subject
    appt.Start = from_iso(start)
    appt.End = from_iso(end)
    if location:
        appt.Location = location
    if body:
        appt.Body = body
    if reminder_minutes is not None:
        appt.ReminderSet = True
        appt.ReminderMinutesBeforeStart = reminder_minutes
    if attendees:
        appt.MeetingStatus = OL_MEETING
        for addr in attendees:
            rec = appt.Recipients.Add(addr)
            rec.Type = OL_TO
        appt.Recipients.ResolveAll()
    if recurrence is not None:
        _apply_recurrence(appt, recurrence)
    appt.Save()
    if attendees:
        appt.Send()
    return {
        "status": "created",
        "entry_id": appt.EntryID,
        "subject": appt.Subject,
        "start": to_iso(appt.Start),
        "end": to_iso(appt.End),
    }


def update_event(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    location: str | None = None,
    body: str | None = None,
) -> dict[str, Any]:
    event = get_item_by_id(namespace, entry_id)
    if subject is not None:
        event.Subject = subject
    if start is not None:
        event.Start = from_iso(start)
    if end is not None:
        event.End = from_iso(end)
    if location is not None:
        event.Location = location
    if body is not None:
        event.Body = body
    event.Save()
    return {"status": "updated", "entry_id": entry_id}


def delete_event(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    event = get_item_by_id(namespace, entry_id)
    subject = _safe_get(event, "Subject", "")
    event.Delete()
    return {"status": "deleted", "subject": subject, "entry_id": entry_id}


def respond_event(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    response: str,
    send_response: bool = True,
) -> dict[str, Any]:
    event = get_item_by_id(namespace, entry_id)
    code = _MEETING_RESPONSE_MAP.get(response.lower())
    if code is None:
        allowed = ", ".join(f"'{member.value}'" for member in MeetingResponse)
        raise OutlookError(f"response must be one of: {allowed}.")
    resp = event.Respond(code, True)
    if send_response and resp is not None:
        resp.Send()
    return {"status": "responded", "response": response}


def _decode_free_busy(
    raw: str, start: dt.datetime, interval_minutes: int, days: int
) -> list[dict[str, Any]]:
    """Decode a ``Recipient.FreeBusy`` digit string into time blocks.

    ``raw`` has one character per ``interval_minutes``-minute block,
    starting at *midnight* of ``start``'s date — not at ``start``'s time
    of day. Trim to the ``days``-long window beginning at ``start``.
    """
    day_start = start.replace(hour=0, minute=0, second=0, microsecond=0)
    start_index = int((start - day_start).total_seconds() // 60 // interval_minutes)
    block_count = int(days * 24 * 60 / interval_minutes)
    blocks: list[dict[str, Any]] = []
    for i in range(start_index, start_index + block_count):
        if i >= len(raw):
            break
        block_start = day_start + dt.timedelta(minutes=i * interval_minutes)
        block_end = block_start + dt.timedelta(minutes=interval_minutes)
        blocks.append(
            {
                "start": to_iso(block_start),
                "end": to_iso(block_end),
                "status": FREE_BUSY_STATUS_MAP.get(raw[i], "unknown"),
            }
        )
    return blocks


def get_free_busy(
    outlook: Any,
    namespace: Any,
    *,
    email: str,
    start: str,
    days: int = 1,
    interval_minutes: int = 30,
) -> dict[str, Any]:
    recipient = namespace.CreateRecipient(email)
    recipient.Resolve()
    if not recipient.Resolved:
        raise OutlookError(f"Could not resolve '{email}'.")
    start_dt = from_iso(start)
    raw = recipient.FreeBusy(start_dt, interval_minutes, True)
    if not raw:
        raise OutlookError(
            f"No free/busy data available for '{email}' — the account may not "
            "publish free/busy information."
        )
    return {
        "email": email,
        "start": start,
        "days": days,
        "interval_minutes": interval_minutes,
        "blocks": _decode_free_busy(raw, start_dt, interval_minutes, days),
    }
