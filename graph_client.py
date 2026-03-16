"""Microsoft Graph API client for calendar operations."""

import requests
from datetime import datetime, timedelta


GRAPH_API = "https://graph.microsoft.com/v1.0"


def get_headers(token: str) -> dict:
    return {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }


def search_users(token: str, query: str) -> list[dict]:
    """Search for users in the organization by name or email."""
    headers = get_headers(token)
    url = (
        f"{GRAPH_API}/users"
        f"?$filter=startswith(displayName,'{query}') or startswith(mail,'{query}')"
        f"&$select=id,displayName,mail,userPrincipalName"
        f"&$top=20"
    )
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.json().get("value", [])


def list_users(token: str, top: int = 50) -> list[dict]:
    """List users in the organization."""
    headers = get_headers(token)
    url = (
        f"{GRAPH_API}/users"
        f"?$select=id,displayName,mail,userPrincipalName"
        f"&$top={top}"
        f"&$orderby=displayName"
    )
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.json().get("value", [])


def get_schedule(
    token: str,
    emails: list[str],
    start_time: str,
    end_time: str,
    timezone: str = "Eastern Standard Time",
) -> list[dict]:
    """
    Get free/busy schedule for multiple users using the getSchedule endpoint.

    Args:
        token: Access token
        emails: List of user email addresses
        start_time: ISO 8601 start datetime
        end_time: ISO 8601 end datetime
        timezone: IANA or Windows timezone name
    """
    headers = get_headers(token)
    url = f"{GRAPH_API}/me/calendar/getSchedule"
    body = {
        "schedules": emails,
        "startTime": {"dateTime": start_time, "timeZone": timezone},
        "endTime": {"dateTime": end_time, "timeZone": timezone},
        "availabilityViewInterval": 15,
    }
    resp = requests.post(url, headers=headers, json=body)
    resp.raise_for_status()
    return resp.json().get("value", [])


def find_available_slots(
    schedules: list[dict],
    start_date: str,
    end_date: str,
    duration_minutes: int,
    work_start_hour: int = 9,
    work_end_hour: int = 17,
) -> dict[str, list[dict]]:
    """
    Analyze schedules and find common available time slots.

    Args:
        schedules: Raw schedule data from getSchedule API
        start_date: Start date (YYYY-MM-DD)
        end_date: End date (YYYY-MM-DD)
        duration_minutes: Required meeting duration in minutes
        work_start_hour: Start of working hours (24h)
        work_end_hour: End of working hours (24h)

    Returns:
        Dict mapping date strings to lists of available slot dicts
    """
    busy_intervals_by_email = {}

    for schedule_entry in schedules:
        email = schedule_entry.get("scheduleId", "unknown")
        items = schedule_entry.get("scheduleItems", [])
        busy_list = []
        for item in items:
            status = item.get("status", "")
            if status in ("busy", "tentative", "oof", "workingElsewhere"):
                s = item["start"]["dateTime"]
                e = item["end"]["dateTime"]
                busy_list.append((
                    datetime.fromisoformat(s.replace("Z", "+00:00") if "Z" in s else s),
                    datetime.fromisoformat(e.replace("Z", "+00:00") if "Z" in e else e),
                ))
        busy_intervals_by_email[email] = busy_list

    current = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    available_by_date: dict[str, list[dict]] = {}

    while current <= end:
        if current.weekday() >= 5:
            current += timedelta(days=1)
            continue

        day_str = current.strftime("%Y-%m-%d")
        day_name = current.strftime("%A")
        formatted_date = current.strftime("%B %d, %Y")

        day_start = current.replace(hour=work_start_hour, minute=0, second=0, microsecond=0)
        day_end = current.replace(hour=work_end_hour, minute=0, second=0, microsecond=0)

        slots = []
        slot_start = day_start
        while slot_start + timedelta(minutes=duration_minutes) <= day_end:
            slot_end = slot_start + timedelta(minutes=duration_minutes)

            all_free = True
            for email, busy_list in busy_intervals_by_email.items():
                for busy_start, busy_end in busy_list:
                    b_start = busy_start.replace(tzinfo=None)
                    b_end = busy_end.replace(tzinfo=None)
                    if slot_start < b_end and slot_end > b_start:
                        all_free = False
                        break
                if not all_free:
                    break

            if all_free:
                slots.append({
                    "start": slot_start.strftime("%-I:%M %p"),
                    "end": slot_end.strftime("%-I:%M %p"),
                    "start_24": slot_start.strftime("%H:%M"),
                    "end_24": slot_end.strftime("%H:%M"),
                })

            slot_start += timedelta(minutes=15)

        if slots:
            available_by_date[day_str] = {
                "day_name": day_name,
                "formatted_date": formatted_date,
                "slots": slots,
            }

        current += timedelta(days=1)

    return available_by_date


def format_slots_for_copy(available_by_date: dict) -> str:
    """Format available slots as a copy-paste friendly text output."""
    lines = []
    for date_key in sorted(available_by_date.keys()):
        day_data = available_by_date[date_key]
        day_name = day_data["day_name"]
        formatted_date = day_data["formatted_date"]
        slots = day_data["slots"]

        lines.append(f"{day_name}, {formatted_date}")

        merged = _merge_consecutive_slots(slots)
        for slot in merged:
            lines.append(f"  {slot['start']} - {slot['end']}")

        lines.append("")

    return "\n".join(lines).strip()


def _merge_consecutive_slots(slots: list[dict]) -> list[dict]:
    """Merge overlapping or adjacent slots into larger continuous blocks."""
    if not slots:
        return []

    merged = [{"start": slots[0]["start"], "end": slots[0]["end"],
               "start_24": slots[0]["start_24"], "end_24": slots[0]["end_24"]}]

    for slot in slots[1:]:
        if slot["start_24"] <= merged[-1]["end_24"]:
            if slot["end_24"] > merged[-1]["end_24"]:
                merged[-1]["end"] = slot["end"]
                merged[-1]["end_24"] = slot["end_24"]
        else:
            merged.append({
                "start": slot["start"],
                "end": slot["end"],
                "start_24": slot["start_24"],
                "end_24": slot["end_24"],
            })

    return merged
