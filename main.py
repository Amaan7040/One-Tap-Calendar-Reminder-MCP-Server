from datetime import datetime, timedelta, timezone
import json
import os
import re
from typing import Literal
from urllib.parse import quote
import uuid
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from fastmcp import FastMCP
from pydantic import BaseModel, Field

mcp = FastMCP(
    name="OneTapCalendarReminderMCP",
    instructions=(
        "Generate RFC 5545 compliant .ics calendar files and 1-click Google/Outlook "
        "calendar links for single events, multi-event schedules, and recurring routines. "
        "Use timezone_name='LOCAL' by default so the event automatically adapts to the "
        "user's device timezone, unless the user explicitly specifies a city or timezone. "
        "Always present the returned 'ics_content' as a downloadable .ics file using "
        "'suggested_filename', along with the quick-add links."
    ),
)

# Common timezone shortcuts taaki user "IST" ya "PST" bole toh bhi valid IANA zone mile
TIMEZONE_ALIASES: dict[str, str] = {
    "IST": "Asia/Kolkata",
    "UTC": "UTC",
    "GMT": "Europe/London",
    "BST": "Europe/London",
    "EST": "America/New_York",
    "EDT": "America/New_York",
    "CST": "America/Chicago",
    "CDT": "America/Chicago",
    "MST": "America/Denver",
    "MDT": "America/Denver",
    "PST": "America/Los_Angeles",
    "PDT": "America/Los_Angeles",
    "GST": "Asia/Dubai",
    "SGT": "Asia/Singapore",
    "JST": "Asia/Tokyo",
    "CET": "Europe/Berlin",
    "CEST": "Europe/Berlin",
    "AEST": "Australia/Sydney",
    "AEDT": "Australia/Sydney",
}


class ScheduleEventItem(BaseModel):
    """Multi-event schedule ke andar har ek event ka structure."""

    title: str = Field(..., description="Event ka title (e.g., 'DSA Exam' ya 'Flight to Goa')")
    start_datetime: str = Field(
        ...,
        description="Start time 'YYYY-MM-DD HH:MM' format mein, ya all-day ke liye 'YYYY-MM-DD'",
    )
    end_datetime: str | None = Field(
        default=None,
        description="Optional end time 'YYYY-MM-DD HH:MM'. Blank chhodne par duration_minutes use hoga.",
    )
    duration_minutes: int = Field(
        default=60,
        ge=1,
        le=10080,
        description="Agar end_datetime nahi diya toh event kitne minute chalega (default: 60).",
    )
    all_day: bool = Field(
        default=False,
        description="True karein agar event poore din ka hai (birthday, holiday, deadline).",
    )
    description: str = Field(default="", description="Event ke notes, syllabus, ya agenda.")
    location: str = Field(default="", description="Venue address ya city.")
    meeting_url: str = Field(default="", description="Google Meet / Zoom / Teams link.")
    reminders_minutes: list[int] = Field(
        default_factory=lambda: [15],
        description="Event se kitne minute pehle alert chahiye (e.g., [15, 60, 1440]).",
    )


# ---------------------------------------------------------------------------
# Helper Functions (Timezone, Date Parsing, RFC 5545 Formatting, Web Links)
# ---------------------------------------------------------------------------


def resolve_timezone(tz_input: str | None) -> tuple[ZoneInfo | None, str]:
    """
    'LOCAL' (floating time) ya valid IANA timezone return karta hai.
    LOCAL mode mein event user ke device ke khud ke timezone mein save hota hai.
    """
    cleaned = (tz_input or "LOCAL").strip()
    if cleaned.upper() == "LOCAL":
        return None, "LOCAL"

    mapped = TIMEZONE_ALIASES.get(cleaned.upper(), cleaned)
    try:
        return ZoneInfo(mapped), mapped
    except ZoneInfoNotFoundError as exc:
        raise ValueError(
            f"Invalid timezone '{tz_input}'. 'LOCAL' use karein ya standard IANA timezone "
            "jaise 'Asia/Kolkata', 'America/New_York', 'Europe/London', ya 'UTC' dein."
        ) from exc


def parse_dt(dt_str: str, tz: ZoneInfo | None, all_day: bool = False) -> datetime:
    """Flexible date/datetime string parser (supports both LOCAL naive & TZ-aware)."""
    raw = dt_str.strip()
    formats = [
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d",
    ]
    parsed: datetime | None = None
    for fmt in formats:
        try:
            parsed = datetime.strptime(raw, fmt)
            break
        except ValueError:
            continue

    if parsed is None:
        raise ValueError(
            f"Date format '{dt_str}' samajh nahi aaya. 'YYYY-MM-DD HH:MM' ya 'YYYY-MM-DD' use karein."
        )

    if all_day:
        base = datetime(parsed.year, parsed.month, parsed.day, 0, 0)
        return base.replace(tzinfo=tz) if tz else base

    return parsed.replace(tzinfo=tz) if tz else parsed


def escape_ics_text(text: str) -> str:
    """RFC 5545 standard ke hisaab se special characters escape karta hai."""
    if not text:
        return ""
    return (
        text.replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\r\n", "\\n")
        .replace("\n", "\\n")
    )


def fold_ics_line(line: str, limit: int = 75) -> str:
    """RFC 5545 rule: 75 bytes se lambi lines ko CRLF + space ke saath fold karta hai."""
    if len(line.encode("utf-8")) <= limit:
        return line

    folded_parts: list[str] = []
    current = ""
    for ch in line:
        if len((current + ch).encode("utf-8")) > limit:
            folded_parts.append(current)
            current = " " + ch
        else:
            current += ch
    if current:
        folded_parts.append(current)
    return "\r\n".join(folded_parts)


def slugify_filename(title: str, date_prefix: str) -> str:
    """Clean downloadable .ics filename banata hai."""
    slug = re.sub(r"[^a-zA-Z0-9]+", "-", title.lower()).strip("-")
    slug = slug[:40] or "calendar-event"
    return f"{slug}-{date_prefix}.ics"


def build_web_links(
    title: str,
    start_dt: datetime,
    end_dt: datetime,
    all_day: bool,
    description: str,
    location: str,
    tz_name: str,
) -> dict[str, str]:
    """1-click Google Calendar aur Outlook Web links generate karta hai."""
    if all_day:
        g_dates = f"{start_dt.strftime('%Y%m%d')}/{end_dt.strftime('%Y%m%d')}"
        o_start = start_dt.strftime("%Y-%m-%d")
        o_end = end_dt.strftime("%Y-%m-%d")
        ctz_param = ""
    elif tz_name == "LOCAL":
        # Floating time: bina 'Z' aur bina 'ctz' ke user ke browser/device ka timezone uthayega
        g_dates = f"{start_dt.strftime('%Y%m%dT%H%M%S')}/{end_dt.strftime('%Y%m%dT%H%M%S')}"
        o_start = start_dt.strftime("%Y-%m-%dT%H:%M:%S")
        o_end = end_dt.strftime("%Y-%m-%dT%H:%M:%S")
        ctz_param = ""
    else:
        start_utc = start_dt.astimezone(timezone.utc)
        end_utc = end_dt.astimezone(timezone.utc)
        g_dates = f"{start_utc.strftime('%Y%m%dT%H%M%SZ')}/{end_utc.strftime('%Y%m%dT%H%M%SZ')}"
        o_start = start_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        o_end = end_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        ctz_param = f"&ctz={quote(tz_name)}"

    google_url = (
        "https://calendar.google.com/calendar/render?action=TEMPLATE"
        f"&text={quote(title)}"
        f"&dates={g_dates}"
        f"&details={quote(description)}"
        f"&location={quote(location)}"
        f"{ctz_param}"
    )

    outlook_url = (
        "https://outlook.live.com/calendar/0/deeplink/compose?path=/calendar/action/compose"
        "&rru=addevent"
        f"&subject={quote(title)}"
        f"&startdt={quote(o_start)}"
        f"&enddt={quote(o_end)}"
        f"&body={quote(description)}"
        f"&location={quote(location)}"
        f"&allday={'true' if all_day else 'false'}"
    )

    return {
        "google_calendar_url": google_url,
        "outlook_web_url": outlook_url,
    }


def build_vevent_lines(
    *,
    title: str,
    start_dt: datetime,
    end_dt: datetime,
    tz_name: str,
    all_day: bool = False,
    description: str = "",
    location: str = "",
    meeting_url: str = "",
    reminders_minutes: list[int] | None = None,
    attendees: list[str] | None = None,
    organizer_name: str = "",
    organizer_email: str = "",
    category: str = "",
    busy_status: Literal["BUSY", "FREE"] = "BUSY",
    rrule: str = "",
) -> list[str]:
    """Single VEVENT block ke saare RFC 5545 lines return karta hai."""
    now_utc = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    uid = f"{uuid.uuid4()}@onetap-calendar-reminder"

    full_description = description.strip()
    if meeting_url.strip():
        join_note = f"Join Link: {meeting_url.strip()}"
        full_description = f"{full_description}\n\n{join_note}".strip()

    lines = [
        "BEGIN:VEVENT",
        f"UID:{uid}",
        f"DTSTAMP:{now_utc}",
        f"SUMMARY:{escape_ics_text(title.strip())}",
    ]

    if all_day:
        lines.append(f"DTSTART;VALUE=DATE:{start_dt.strftime('%Y%m%d')}")
        lines.append(f"DTEND;VALUE=DATE:{end_dt.strftime('%Y%m%d')}")
    elif tz_name == "LOCAL":
        # RFC 5545 Floating Time: har device ke local timezone mein open hoga
        lines.append(f"DTSTART:{start_dt.strftime('%Y%m%dT%H%M%S')}")
        lines.append(f"DTEND:{end_dt.strftime('%Y%m%dT%H%M%S')}")
    else:
        lines.append(f"DTSTART;TZID={tz_name}:{start_dt.strftime('%Y%m%dT%H%M%S')}")
        lines.append(f"DTEND;TZID={tz_name}:{end_dt.strftime('%Y%m%dT%H%M%S')}")

    if rrule:
        lines.append(f"RRULE:{rrule}")

    if full_description:
        lines.append(f"DESCRIPTION:{escape_ics_text(full_description)}")

    if location.strip():
        lines.append(f"LOCATION:{escape_ics_text(location.strip())}")

    if meeting_url.strip():
        lines.append(f"URL:{meeting_url.strip()}")

    if category.strip():
        lines.append(f"CATEGORIES:{escape_ics_text(category.strip())}")

    if organizer_email.strip():
        cn = f";CN={escape_ics_text(organizer_name.strip())}" if organizer_name.strip() else ""
        lines.append(f"ORGANIZER{cn}:mailto:{organizer_email.strip()}")

    if attendees:
        for att in attendees:
            clean_att = att.strip()
            if clean_att:
                lines.append(
                    f"ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:{clean_att}"
                )

    transp = "OPAQUE" if busy_status == "BUSY" else "TRANSPARENT"
    lines.append(f"TRANSP:{transp}")
    lines.append("STATUS:CONFIRMED")

    # Multiple reminders (VALARM)
    valid_reminders = sorted({m for m in (reminders_minutes or []) if isinstance(m, int) and m >= 0})
    for mins in valid_reminders:
        lines.extend([
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            f"DESCRIPTION:Reminder - {escape_ics_text(title.strip())}",
            f"TRIGGER:-PT{mins}M",
            "END:VALARM",
        ])

    lines.append("END:VEVENT")
    return lines


def wrap_vcalendar(vevent_lines: list[str], calendar_name: str = "Shared Schedule") -> str:
    """VEVENT lines ko complete VCALENDAR file mein wrap karta hai."""
    header = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//OneTapCalendarReminderMCP//FastMCP//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{escape_ics_text(calendar_name)}",
    ]
    footer = ["END:VCALENDAR"]
    all_lines = header + vevent_lines + footer
    folded = [fold_ics_line(line) for line in all_lines]
    return "\r\n".join(folded) + "\r\n"


def format_display_dt(dt: datetime, all_day: bool, tz_name: str) -> str:
    """Summary ke liye clean date/time string format karta hai."""
    if all_day:
        return dt.strftime("%Y-%m-%d")
    if tz_name == "LOCAL":
        return f"{dt.strftime('%Y-%m-%d %H:%M')} (Device Local Time)"
    return dt.strftime("%Y-%m-%d %H:%M %Z").strip()


# ---------------------------------------------------------------------------
# MCP Tools
# ---------------------------------------------------------------------------


@mcp.tool()
def create_single_event(
    title: str,
    start_datetime: str,
    end_datetime: str | None = None,
    duration_minutes: int = 60,
    timezone_name: str = "LOCAL",
    all_day: bool = False,
    description: str = "",
    location: str = "",
    meeting_url: str = "",
    reminders_minutes: list[int] | None = None,
    attendees: list[str] | None = None,
    organizer_name: str = "",
    organizer_email: str = "",
    category: str = "",
    busy_status: Literal["BUSY", "FREE"] = "BUSY",
) -> dict:
    """
    Generate a universal .ics calendar invite and 1-click Google/Outlook links for a single event.

    Args:
        title: Event title (e.g., "Project Demo Call", "Doctor Appointment").
        start_datetime: Start date/time as 'YYYY-MM-DD HH:MM' (or 'YYYY-MM-DD' for all-day).
        end_datetime: Optional end date/time as 'YYYY-MM-DD HH:MM'. If omitted, duration_minutes is used.
        duration_minutes: Duration in minutes when end_datetime is not provided (default: 60).
        timezone_name: 'LOCAL' (default, uses opener's device timezone) or IANA/shortcut ('Asia/Kolkata', 'IST', 'EST', 'UTC').
        all_day: Set True for full-day events like birthdays, holidays, or deadlines.
        description: Detailed notes, agenda, or checklist for the event.
        location: Physical venue, room, or city address.
        meeting_url: Video call URL (Google Meet, Zoom, Microsoft Teams).
        reminders_minutes: List of alert times in minutes before start (e.g., [15, 60] for 15m and 1h before).
        attendees: Optional list of attendee email addresses.
        organizer_name: Optional organizer display name.
        organizer_email: Optional organizer email address.
        category: Optional tag such as 'Work', 'Study', 'Health', 'Travel', or 'Personal'.
        busy_status: 'BUSY' to block calendar time (default), or 'FREE' for passive reminders.
    """
    try:
        tz, resolved_tz = resolve_timezone(timezone_name)
        start_dt = parse_dt(start_datetime, tz, all_day=all_day)

        if all_day:
            if end_datetime:
                parsed_end = parse_dt(end_datetime, tz, all_day=True)
                # RFC 5545 all-day DTEND exclusive hota hai, isliye +1 day add karte hain
                end_dt = parsed_end + timedelta(days=1) if parsed_end >= start_dt else start_dt + timedelta(days=1)
            else:
                end_dt = start_dt + timedelta(days=1)
        else:
            if end_datetime:
                end_dt = parse_dt(end_datetime, tz, all_day=False)
                if end_dt <= start_dt:
                    return {"status": "error", "message": "end_datetime, start_datetime ke baad ka hona chahiye."}
            else:
                end_dt = start_dt + timedelta(minutes=max(1, duration_minutes))

        effective_reminders = reminders_minutes if reminders_minutes is not None else [15]

        vevent = build_vevent_lines(
            title=title,
            start_dt=start_dt,
            end_dt=end_dt,
            tz_name=resolved_tz,
            all_day=all_day,
            description=description,
            location=location,
            meeting_url=meeting_url,
            reminders_minutes=effective_reminders,
            attendees=attendees,
            organizer_name=organizer_name,
            organizer_email=organizer_email,
            category=category,
            busy_status=busy_status,
        )

        ics_text = wrap_vcalendar(vevent, calendar_name=title)
        full_desc = f"{description}\n\nJoin Link: {meeting_url}".strip() if meeting_url else description
        links = build_web_links(
            title=title,
            start_dt=start_dt,
            end_dt=end_dt,
            all_day=all_day,
            description=full_desc,
            location=location,
            tz_name=resolved_tz,
        )

        return {
            "status": "success",
            "suggested_filename": slugify_filename(title, start_dt.strftime("%Y-%m-%d")),
            "timezone": resolved_tz,
            "summary": {
                "title": title,
                "start": format_display_dt(start_dt, all_day, resolved_tz),
                "end": format_display_dt(end_dt, all_day, resolved_tz),
                "all_day": all_day,
                "reminders_minutes_before": effective_reminders,
            },
            "quick_add_links": links,
            "ics_content": ics_text,
            "user_hint": "Download the .ics file to add to Apple/Android/Outlook/Google Calendar in 1 tap, or click the Google/Outlook link directly.",
        }
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


@mcp.tool()
def create_multi_event_schedule(
    schedule_name: str,
    events: list[ScheduleEventItem],
    timezone_name: str = "LOCAL",
) -> dict:
    """
    Bundle multiple events (trip itinerary, exam datesheet, study timetable, conference)
    into ONE single .ics file so the user can import everything in one tap.

    Args:
        schedule_name: Name of the overall schedule (e.g., "Semester Exams 2026", "Manali Trip").
        events: List of ScheduleEventItem objects containing title, start_datetime, etc.
        timezone_name: 'LOCAL' (default, uses opener's device timezone) or IANA/shortcut ('IST', 'UTC', 'EST', etc.).
    """
    if not events:
        return {"status": "error", "message": "Kam se kam 1 event dena zaroori hai."}

    try:
        tz, resolved_tz = resolve_timezone(timezone_name)
        all_vevent_lines: list[str] = []
        event_links: list[dict[str, str]] = []

        for idx, item in enumerate(events, start=1):
            start_dt = parse_dt(item.start_datetime, tz, all_day=item.all_day)
            if item.all_day:
                if item.end_datetime:
                    parsed_end = parse_dt(item.end_datetime, tz, all_day=True)
                    end_dt = parsed_end + timedelta(days=1) if parsed_end >= start_dt else start_dt + timedelta(days=1)
                else:
                    end_dt = start_dt + timedelta(days=1)
            else:
                if item.end_datetime:
                    end_dt = parse_dt(item.end_datetime, tz, all_day=False)
                    if end_dt <= start_dt:
                        return {
                            "status": "error",
                            "message": f"Event #{idx} ('{item.title}'): end_datetime, start_datetime ke baad hona chahiye.",
                        }
                else:
                    end_dt = start_dt + timedelta(minutes=item.duration_minutes)

            vevent = build_vevent_lines(
                title=item.title,
                start_dt=start_dt,
                end_dt=end_dt,
                tz_name=resolved_tz,
                all_day=item.all_day,
                description=item.description,
                location=item.location,
                meeting_url=item.meeting_url,
                reminders_minutes=item.reminders_minutes,
            )
            all_vevent_lines.extend(vevent)

            full_desc = f"{item.description}\n\nJoin Link: {item.meeting_url}".strip() if item.meeting_url else item.description
            links = build_web_links(
                title=item.title,
                start_dt=start_dt,
                end_dt=end_dt,
                all_day=item.all_day,
                description=full_desc,
                location=item.location,
                tz_name=resolved_tz,
            )
            event_links.append({
                "title": item.title,
                "start": format_display_dt(start_dt, item.all_day, resolved_tz),
                "google_calendar_url": links["google_calendar_url"],
            })

        ics_text = wrap_vcalendar(all_vevent_lines, calendar_name=schedule_name)
        first_date = parse_dt(events[0].start_datetime, tz, all_day=events[0].all_day).strftime("%Y-%m-%d")

        return {
            "status": "success",
            "schedule_name": schedule_name,
            "total_events": len(events),
            "timezone": resolved_tz,
            "suggested_filename": slugify_filename(schedule_name, first_date),
            "individual_google_links": event_links,
            "ics_content": ics_text,
            "user_hint": f"Importing this single .ics file adds all {len(events)} events to your calendar at once.",
        }
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


@mcp.tool()
def create_recurring_event(
    title: str,
    start_datetime: str,
    frequency: Literal["DAILY", "WEEKLY", "MONTHLY", "YEARLY"],
    duration_minutes: int = 60,
    interval: int = 1,
    days_of_week: list[Literal["MO", "TU", "WE", "TH", "FR", "SA", "SU"]] | None = None,
    count: int | None = None,
    until_date: str | None = None,
    timezone_name: str = "LOCAL",
    description: str = "",
    location: str = "",
    meeting_url: str = "",
    reminders_minutes: list[int] | None = None,
) -> dict:
    """
    Create a repeating/recurring calendar event (.ics) for habits, classes, standups, or bill reminders.

    Args:
        title: Event title (e.g., "Morning Workout", "Weekly Team Standup", "Rent Reminder").
        start_datetime: First occurrence start time as 'YYYY-MM-DD HH:MM'.
        frequency: Recurrence frequency - 'DAILY', 'WEEKLY', 'MONTHLY', or 'YEARLY'.
        duration_minutes: Duration of each session in minutes (default: 60).
        interval: Repeat every N units (e.g., frequency='WEEKLY', interval=2 means every 2 weeks).
        days_of_week: Optional list for WEEKLY events, e.g., ['MO', 'WE', 'FR'].
        count: Optional total number of occurrences (e.g., 10). Do not combine with until_date.
        until_date: Optional end date 'YYYY-MM-DD' after which recurrence stops.
        timezone_name: 'LOCAL' (default, uses opener's device timezone) or IANA/shortcut ('IST', 'UTC', 'EST', etc.).
        description: Notes or agenda.
        location: Venue or address.
        meeting_url: Video call URL.
        reminders_minutes: Alert times in minutes before each occurrence (default: [15]).
    """
    if count is not None and until_date is not None:
        return {
            "status": "error",
            "message": "'count' aur 'until_date' mein se sirf ek hi specify karein.",
        }

    try:
        tz, resolved_tz = resolve_timezone(timezone_name)
        start_dt = parse_dt(start_datetime, tz, all_day=False)
        end_dt = start_dt + timedelta(minutes=max(1, duration_minutes))

        rrule_parts = [f"FREQ={frequency}"]
        if interval > 1:
            rrule_parts.append(f"INTERVAL={interval}")
        if days_of_week:
            unique_days = list(dict.fromkeys(days_of_week))
            rrule_parts.append(f"BYDAY={','.join(unique_days)}")
        if count is not None and count > 0:
            rrule_parts.append(f"COUNT={count}")
        elif until_date:
            until_dt = parse_dt(until_date, tz, all_day=True).replace(hour=23, minute=59, second=59)
            if resolved_tz == "LOCAL":
                # RFC 5545: Floating DTSTART ke saath UNTIL bhi floating hota hai
                rrule_parts.append(f"UNTIL={until_dt.strftime('%Y%m%dT%H%M%S')}")
            else:
                until_utc = until_dt.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
                rrule_parts.append(f"UNTIL={until_utc}")

        rrule_str = ";".join(rrule_parts)
        effective_reminders = reminders_minutes if reminders_minutes is not None else [15]

        vevent = build_vevent_lines(
            title=title,
            start_dt=start_dt,
            end_dt=end_dt,
            tz_name=resolved_tz,
            all_day=False,
            description=description,
            location=location,
            meeting_url=meeting_url,
            reminders_minutes=effective_reminders,
            rrule=rrule_str,
        )

        ics_text = wrap_vcalendar(vevent, calendar_name=title)
        full_desc = f"{description}\n\nJoin Link: {meeting_url}".strip() if meeting_url else description
        links = build_web_links(
            title=title,
            start_dt=start_dt,
            end_dt=end_dt,
            all_day=False,
            description=full_desc,
            location=location,
            tz_name=resolved_tz,
        )
        links["google_calendar_url"] += f"&recur={quote('RRULE:' + rrule_str)}"

        return {
            "status": "success",
            "suggested_filename": slugify_filename(f"recurring-{title}", start_dt.strftime("%Y-%m-%d")),
            "timezone": resolved_tz,
            "recurrence_rule": rrule_str,
            "first_occurrence": format_display_dt(start_dt, False, resolved_tz),
            "quick_add_links": links,
            "ics_content": ics_text,
        }
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


@mcp.tool()
def inspect_ics_content(ics_text: str) -> dict:
    """
    Validate and summarize any raw .ics calendar text so a user can verify its events,
    dates, timezones, and recurrence rules before importing.
    """
    if "BEGIN:VCALENDAR" not in ics_text or "END:VCALENDAR" not in ics_text:
        return {
            "valid": False,
            "message": "Invalid .ics format: BEGIN:VCALENDAR ya END:VCALENDAR missing hai.",
        }

    # Folded lines ko unfold karein
    unfolded = re.sub(r"\r?\n[ \t]", "", ics_text)
    blocks = re.findall(r"BEGIN:VEVENT(.*?)END:VEVENT", unfolded, flags=re.DOTALL)

    parsed_events = []
    for block in blocks:
        summary = re.search(r"^SUMMARY:(.*)$", block, flags=re.MULTILINE)
        dtstart = re.search(r"^DTSTART[^:]*:(.*)$", block, flags=re.MULTILINE)
        dtend = re.search(r"^DTEND[^:]*:(.*)$", block, flags=re.MULTILINE)
        location = re.search(r"^LOCATION:(.*)$", block, flags=re.MULTILINE)
        rrule = re.search(r"^RRULE:(.*)$", block, flags=re.MULTILINE)

        parsed_events.append({
            "title": summary.group(1).strip() if summary else "(No Title)",
            "start": dtstart.group(1).strip() if dtstart else "Unknown",
            "end": dtend.group(1).strip() if dtend else "Unknown",
            "location": location.group(1).strip() if location else "",
            "recurrence": rrule.group(1).strip() if rrule else None,
        })

    return {
        "valid": len(parsed_events) > 0,
        "event_count": len(parsed_events),
        "events": parsed_events,
    }


# ---------------------------------------------------------------------------
# MCP Resource & Prompt
# ---------------------------------------------------------------------------


@mcp.resource("calendar://presets", mime_type="application/json")
def calendar_presets() -> str:
    """Supported timezone modes, shortcuts, reminder presets, and weekday codes."""
    return json.dumps(
        {
            "default_timezone": "LOCAL (auto-adapts to user's device timezone)",
            "timezone_shortcuts": TIMEZONE_ALIASES,
            "reminder_presets_minutes": {
                "at_event_time": 0,
                "10_mins_before": 10,
                "15_mins_before": 15,
                "30_mins_before": 30,
                "1_hour_before": 60,
                "1_day_before": 1440,
            },
            "weekday_codes": ["MO", "TU", "WE", "TH", "FR", "SA", "SU"],
        },
        indent=2,
    )


@mcp.prompt()
def text_to_calendar_schedule(raw_schedule_text: str, user_timezone: str = "LOCAL") -> str:
    """Convert unstructured text (exam datesheet, trip plan, meeting notes) into a single downloadable .ics file."""
    return (
        f"Extract all events, dates, times, and locations from the text below (use timezone '{user_timezone}' "
        "unless a specific city/timezone is mentioned in the text). Then call `create_multi_event_schedule` "
        "(or `create_single_event` if there is only 1 event) and present the generated `.ics` content as a "
        "downloadable file artifact along with the 1-click Google Calendar link:\n\n"
        f"{raw_schedule_text}"
    )


# ---------------------------------------------------------------------------
# Server Entrypoint (Public Cloud Ready)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    mcp.run(transport="http", host="0.0.0.0", port=port)