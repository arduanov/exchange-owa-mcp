import base64
import os
from pathlib import Path
from datetime import datetime, timedelta, timezone
from typing import Literal
from zoneinfo import ZoneInfo
import httpx
from httpx_ntlm import HttpNtlmAuth
from mcp.server.mcpserver import MCPServer

mcp = MCPServer("exchange-owa-v2")

OWA_URL = os.environ["EXCHANGE_OWA_URL"].rstrip("/")  # например, https://company.ru
USERNAME = os.environ["EXCHANGE_USERNAME"]            # DOMAIN\user
PASSWORD = os.environ["EXCHANGE_PASSWORD"]
DEFAULT_TIMEZONE = os.environ.get("EXCHANGE_TIMEZONE", "Asia/Yekaterinburg")

client = httpx.Client(
    base_url=f"{OWA_URL}/api/v2.0",
    auth=HttpNtlmAuth(USERNAME, PASSWORD),
    headers={
        "Accept": "application/json",
        "Prefer": f'outlook.body-content-type="text", outlook.timezone="{DEFAULT_TIMEZONE}"',
    },
    verify=False,
    timeout=30.0,
)

# --- ПОЧТА ---

@mcp.tool()
def get_unread_count(folder: str = "inbox") -> dict:
    """Get unread and total message counts for a mail folder (default 'inbox')."""
    resp = client.get(
        f"/me/mailfolders/{folder}",
        params={"$select": "Id,DisplayName,UnreadItemCount,TotalItemCount"},
    )
    resp.raise_for_status()
    return resp.json()

@mcp.tool()
def list_folders(top: int = 50) -> list[dict]:
    """List mail folders with unread and total item counts."""
    resp = client.get(
        "/me/mailfolders",
        params={"$top": top, "$select": "Id,DisplayName,UnreadItemCount,TotalItemCount"},
    )
    resp.raise_for_status()
    return resp.json().get("value", [])


@mcp.tool()
def list_messages(
    top: int = 10,
    search: str | None = None,
    is_read: bool | None = None,
    folder: str = "inbox",
) -> list[dict]:
    """List messages from folder (ID or well-known name like 'inbox', 'sentitems')."""
    params: dict = {
        "$top": top * 3 if (search and is_read is not None) else top,
        "$select": "Id,Subject,From,ReceivedDateTime,BodyPreview,HasAttachments,IsRead",
    }
    if search:
        params["$search"] = f'"{search}"'
    else:
        if is_read is not None:
            params["$filter"] = f"IsRead eq {str(is_read).lower()}"
        params["$orderby"] = "ReceivedDateTime DESC"

    resp = client.get(f"/me/mailfolders/{folder}/messages", params=params)
    resp.raise_for_status()
    items = resp.json().get("value", [])

    if search and is_read is not None:
        items = [m for m in items if m.get("IsRead") is is_read][:top]
    return items


@mcp.tool()
def get_message(message_id: str, as_html: bool = False) -> dict:
    """Get full message body and metadata by ID."""
    headers = {}
    if as_html:
        headers["Prefer"] = (
            f'outlook.body-content-type="html", outlook.timezone="{DEFAULT_TIMEZONE}"'
        )

    resp = client.get(
        f"/me/messages/{message_id}",
        params={
            "$select": "Id,Subject,From,ToRecipients,CcRecipients,ReceivedDateTime,HasAttachments,IsRead,Body"
        },
        headers=headers,
    )
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def mark_as_read(message_id: str, is_read: bool = True) -> dict:
    """Mark a message as read or unread."""
    resp = client.patch(f"/me/messages/{message_id}", json={"IsRead": is_read})
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def move_message(message_id: str, destination_folder_id: str) -> dict:
    """Move message to another folder (by folder ID or well-known name like 'archive', 'deleteditems')."""
    resp = client.post(
        f"/me/messages/{message_id}/move",
        json={"DestinationId": destination_folder_id},
    )
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def send_mail(
    to: str,
    subject: str,
    body: str,
    cc: str | None = None,
    attachment_paths: list[str] | None = None,
) -> str:
    """Send an email (comma-separated recipients) with optional local file attachments."""
    attachments = []
    for raw_path in attachment_paths or []:
        path = Path(raw_path).expanduser().resolve()
        if not path.is_file():
            raise FileNotFoundError(f"File not found: {path}")
        attachments.append(
            {
                "@odata.type": "#Microsoft.OutlookServices.FileAttachment",
                "Name": path.name,
                "ContentBytes": base64.b64encode(path.read_bytes()).decode("ascii"),
            }
        )

    message: dict = {
        "Subject": subject,
        "Body": {"ContentType": "Text", "Content": body},
        "ToRecipients": [{"EmailAddress": {"Address": e.strip()}} for e in to.split(",") if e.strip()],
    }
    if cc:
        message["CcRecipients"] = [{"EmailAddress": {"Address": e.strip()}} for e in cc.split(",") if e.strip()]
    if attachments:
        message["Attachments"] = attachments

    resp = client.post("/me/sendmail", json={"Message": message, "SaveToSentItems": True})
    resp.raise_for_status()
    return "Sent"


@mcp.tool()
def reply_to_message(message_id: str, comment: str, reply_all: bool = False) -> str:
    """Reply or reply-all to an existing message."""
    endpoint = "replyall" if reply_all else "reply"
    resp = client.post(f"/me/messages/{message_id}/{endpoint}", json={"Comment": comment})
    resp.raise_for_status()
    return "Replied"


@mcp.tool()
def forward_message(message_id: str, to: str, comment: str = "") -> str:
    """Forward a message to comma-separated recipients with an optional comment."""
    recipients = [{"EmailAddress": {"Address": e.strip()}} for e in to.split(",") if e.strip()]
    resp = client.post(
        f"/me/messages/{message_id}/forward",
        json={"Comment": comment, "ToRecipients": recipients},
    )
    resp.raise_for_status()
    return "Forwarded"


@mcp.tool()
def list_attachments(message_id: str) -> list[dict]:
    """List attachments metadata (ID, name, size, content type) for a message."""
    resp = client.get(
        f"/me/messages/{message_id}/attachments",
        params={"$select": "Id,Name,ContentType,Size,IsInline"},
    )
    resp.raise_for_status()
    return resp.json().get("value", [])


@mcp.tool()
def download_attachment(message_id: str, attachment_id: str, save_dir: str = "./downloads") -> str:
    """Download a file attachment to disk and return the saved file path."""
    resp = client.get(f"/me/messages/{message_id}/attachments/{attachment_id}")
    resp.raise_for_status()
    data = resp.json()

    if data.get("@odata.type") != "#Microsoft.OutlookServices.FileAttachment":
        return f"Skipped non-file attachment: {data.get('@odata.type')}"

    content_bytes = base64.b64decode(data["ContentBytes"])
    target_dir = Path(save_dir).expanduser().resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    safe_name = Path(data["Name"]).name
    file_path = target_dir / safe_name
    file_path.write_bytes(content_bytes)
    return str(file_path)


@mcp.tool()
def find_person(query: str, top: int = 10) -> list[dict]:
    """Search colleagues and contacts by name or email via /me/people (fallback to /me/contacts)."""
    resp = client.get(
        "/me/people",
        params={
            "$search": f'"{query}"',
            "$top": top,
            "$select": "Id,DisplayName,EmailAddresses,JobTitle,Department",
        },
    )
    if resp.status_code == 200:
        return resp.json().get("value", [])

    # Fallback if /me/people is disabled on older Exchange builds
    resp = client.get(
        "/me/contacts",
        params={
            "$filter": f"contains(DisplayName,'{query}')",
            "$top": top,
            "$select": "Id,DisplayName,EmailAddresses,JobTitle,Department",
        },
    )
    resp.raise_for_status()
    return resp.json().get("value", [])


# --- КАЛЕНДАРЬ ---

def _now_iso() -> str:
    try:
        tz = ZoneInfo(DEFAULT_TIMEZONE)
    except Exception:
        tz = timezone.utc
    return datetime.now(tz).isoformat()


@mcp.tool()
def list_calendars() -> list[dict]:
    """List all accessible calendars (personal, shared, team, room calendars)."""
    resp = client.get("/me/calendars", params={"$select": "Id,Name,Color,CanEdit,Owner"})
    resp.raise_for_status()
    return resp.json().get("value", [])


@mcp.tool()
def list_events(
    start_iso: str,
    end_iso: str,
    top: int = 50,
    calendar_id: str | None = None,
) -> list[dict]:
    """List calendar events (including recurring) in ISO 8601 range. Optional calendar_id for shared calendars."""
    params = {
        "startDateTime": start_iso,
        "endDateTime": end_iso,
        "$top": top,
        "$select": "Id,Subject,Start,End,Location,Organizer,Attendees,IsCancelled,ResponseStatus",
        "$orderby": "Start/DateTime ASC",
    }
    endpoint = f"/me/calendars/{calendar_id}/calendarview" if calendar_id else "/me/calendarview"
    resp = client.get(endpoint, params=params)
    resp.raise_for_status()
    return resp.json().get("value", [])


@mcp.tool()
def get_current_and_next(lookahead_hours: int = 24) -> dict:
    """Get ongoing meeting(s) and the next upcoming meeting."""
    now = datetime.now(timezone.utc)
    start_iso = (now - timedelta(hours=12)).isoformat()
    end_iso = (now + timedelta(hours=lookahead_hours)).isoformat()

    events = list_events(start_iso=start_iso, end_iso=end_iso, top=50)
    now_local_str = _now_iso()[:19]

    current_events = []
    upcoming_events = []

    for ev in events:
        if ev.get("IsCancelled"):
            continue
        ev_start = ev["Start"]["DateTime"][:19]
        ev_end = ev["End"]["DateTime"][:19]
        if ev_start <= now_local_str < ev_end:
            current_events.append(ev)
        elif ev_start >= now_local_str:
            upcoming_events.append(ev)

    return {
        "server_time": now_local_str,
        "timezone": DEFAULT_TIMEZONE,
        "current": current_events,
        "next": upcoming_events[0] if upcoming_events else None,
    }


@mcp.tool()
def find_events_with_person(
    person: str,
    start_iso: str | None = None,
    end_iso: str | None = None,
    top: int = 25,
) -> list[dict]:
    """Find events involving a person (by email or name substring). Defaults to -7d..+30d."""
    now = datetime.now(timezone.utc)
    start_dt = start_iso or (now - timedelta(days=7)).isoformat()
    end_dt = end_iso or (now + timedelta(days=30)).isoformat()

    events = list_events(start_iso=start_dt, end_iso=end_dt, top=200)
    needle = person.strip().lower()
    matched = []

    for ev in events:
        org = ev.get("Organizer", {}).get("EmailAddress", {})
        if needle in org.get("Address", "").lower() or needle in org.get("Name", "").lower():
            matched.append(ev)
            continue

        for att in ev.get("Attendees", []):
            email_obj = att.get("EmailAddress", {})
            if needle in email_obj.get("Address", "").lower() or needle in email_obj.get("Name", "").lower():
                matched.append(ev)
                break

        if len(matched) >= top:
            break

    return matched


@mcp.tool()
def get_event_details(event_id: str, as_html: bool = False) -> dict:
    """Get full event details (body, attendees, response statuses, online meeting URL)."""
    headers = {}
    if as_html:
        headers["Prefer"] = (
            f'outlook.body-content-type="html", outlook.timezone="{DEFAULT_TIMEZONE}"'
        )

    resp = client.get(
        f"/me/events/{event_id}",
        params={
            "$select": (
                "Id,Subject,Body,Start,End,Location,Organizer,Attendees,"
                "IsAllDay,IsCancelled,Recurrence,ResponseStatus,OnlineMeetingUrl"
            )
        },
        headers=headers,
    )
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def find_free_slots(
    attendees: list[str],
    start_iso: str,
    end_iso: str,
    duration_minutes: int = 30,
    max_candidates: int = 10,
) -> dict:
    """Find free meeting slots for attendees within local ISO range (no 'Z' suffix)."""
    payload = {
        "Attendees": [
            {
                "Type": "Required",
                "EmailAddress": {"Address": email.strip()},
            }
            for email in attendees
        ],
        "TimeConstraint": {
            "ActivityDomain": "Work",
            "TimeSlots": [
                {
                    "Start": {"DateTime": start_iso, "TimeZone": DEFAULT_TIMEZONE},
                    "End": {"DateTime": end_iso, "TimeZone": DEFAULT_TIMEZONE},
                }
            ],
        },
        "MeetingDuration": f"PT{duration_minutes}M",
        "MaxCandidates": max_candidates,
        "IsOrganizerOptional": False,
        "ReturnSuggestionReasons": True,
    }
    resp = client.post("/me/findmeetingtimes", json=payload)
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def create_meeting(
    subject: str,
    start_iso: str,
    end_iso: str,
    attendees: list[str] | None = None,
    location: str | None = None,
    body: str = "",
    time_zone: str | None = None,
) -> dict:
    """Create a calendar event and invite attendees. Use local ISO datetimes without 'Z'."""
    tz = time_zone or DEFAULT_TIMEZONE
    payload: dict = {
        "Subject": subject,
        "Body": {"ContentType": "Text", "Content": body},
        "Start": {"DateTime": start_iso, "TimeZone": tz},
        "End": {"DateTime": end_iso, "TimeZone": tz},
    }
    if location:
        payload["Location"] = {"DisplayName": location}
    if attendees:
        payload["Attendees"] = [
            {
                "EmailAddress": {"Address": email.strip()},
                "Type": "Required",
            }
            for email in attendees
        ]

    resp = client.post("/me/events", json=payload)
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def respond_to_meeting(
    event_id: str,
    response: Literal["accept", "tentativelyaccept", "decline"],
    comment: str = "",
    send_response: bool = True,
) -> str:
    """Respond to a meeting invite: 'accept', 'tentativelyaccept', or 'decline'."""
    resp = client.post(
        f"/me/events/{event_id}/{response}",
        json={"Comment": comment, "SendResponse": send_response},
    )
    resp.raise_for_status()
    return f"Responded: {response}"


@mcp.tool()
def cancel_meeting(event_id: str, comment: str = "") -> str:
    """Cancel event (deletes if organizer, declines if attendee)."""
    ev = get_event_details(event_id)
    is_organizer = ev.get("ResponseStatus", {}).get("Response") == "Organizer"

    if is_organizer:
        resp = client.delete(f"/me/events/{event_id}")
        resp.raise_for_status()
        return "Meeting cancelled and deleted"
    else:
        resp = client.post(
            f"/me/events/{event_id}/decline",
            json={"Comment": comment, "SendResponse": True},
        )
        resp.raise_for_status()
        return "Meeting declined"


@mcp.tool()
def reschedule_meeting(
    event_id: str,
    new_start_iso: str,
    new_end_iso: str,
    time_zone: str | None = None,
) -> dict:
    """Move event to new local ISO datetimes (without 'Z')."""
    tz = time_zone or DEFAULT_TIMEZONE
    payload = {
        "Start": {"DateTime": new_start_iso, "TimeZone": tz},
        "End": {"DateTime": new_end_iso, "TimeZone": tz},
    }
    resp = client.patch(f"/me/events/{event_id}", json=payload)
    resp.raise_for_status()
    return resp.json()


@mcp.tool()
def update_meeting(
    event_id: str,
    subject: str | None = None,
    location: str | None = None,
    body: str | None = None,
    attendees: list[str] | None = None,
) -> dict:
    """Update subject, location, body, or full attendees list of an existing event."""
    payload: dict = {}
    if subject is not None:
        payload["Subject"] = subject
    if location is not None:
        payload["Location"] = {"DisplayName": location}
    if body is not None:
        payload["Body"] = {"ContentType": "Text", "Content": body}
    if attendees is not None:
        payload["Attendees"] = [
            {
                "EmailAddress": {"Address": email.strip()},
                "Type": "Required",
            }
            for email in attendees
        ]

    if not payload:
        raise ValueError("No fields provided to update.")

    resp = client.patch(f"/me/events/{event_id}", json=payload)
    resp.raise_for_status()
    return resp.json()


if __name__ == "__main__":
    mcp.run()
