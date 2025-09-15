"""
Microsoft Graph API Client — Calendar and room management.

Uses MSAL (Microsoft Authentication Library) for Azure AD authentication
with client_credentials flow (application permissions), then queries the
Graph API for room mailbox calendar events.

Required Azure AD App permissions (Application):
    - Calendars.Read          — Read calendar events for all room mailboxes
    - User.Read.All           — Resolve attendee names and emails
    - Place.Read.All          — List meeting room resources (optional)

Graph API endpoints used:
    GET /users/{room_email}/calendarView?startDateTime=...&endDateTime=...
    GET /users/{room_email}/calendar/events/{event_id}
"""

import logging
import os
from datetime import datetime, timedelta, timezone
from typing import Optional

import msal
import requests

logger = logging.getLogger("graph-client")


class GraphClient:
    """Microsoft Graph API client for room calendar operations."""

    GRAPH_BASE = "https://graph.microsoft.com/v1.0"

    def __init__(self):
        self.tenant_id = os.getenv("AZURE_TENANT_ID", "")
        self.client_id = os.getenv("AZURE_CLIENT_ID", "")
        self.client_secret = os.getenv("AZURE_CLIENT_SECRET", "")
        self.room_emails = self._parse_rooms()
        self._token_cache: Optional[str] = None
        self._token_expiry: Optional[datetime] = None

    def _parse_rooms(self) -> list[dict]:
        """
        Parse room configuration from environment.

        Format: ROOM_1_EMAIL=salle.reunion1@domain.com
                ROOM_1_NAME=Salle Réunion 1
                ROOM_1_AEOS_ENTRANCE=Entrance Hall 1
                ROOM_2_EMAIL=...
        """
        rooms = []
        i = 1
        while True:
            email = os.getenv(f"ROOM_{i}_EMAIL")
            if not email:
                break
            rooms.append({
                "email": email,
                "name": os.getenv(f"ROOM_{i}_NAME", email),
                "aeos_entrance": os.getenv(f"ROOM_{i}_AEOS_ENTRANCE", ""),
                "aeos_template": os.getenv(f"ROOM_{i}_AEOS_TEMPLATE", "Visitor Standard"),
            })
            i += 1
        return rooms

    def _get_token(self) -> str:
        """
        Acquire an Azure AD access token using MSAL client_credentials flow.

        Caches the token until it expires.
        """
        now = datetime.now(timezone.utc)
        if self._token_cache and self._token_expiry and now < self._token_expiry:
            return self._token_cache

        authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        msal_app = msal.ConfidentialClientApplication(
            self.client_id,
            authority=authority,
            client_credential=self.client_secret,
        )

        result = msal_app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )

        if "access_token" not in result:
            error = result.get("error_description", result.get("error", "Unknown"))
            raise RuntimeError(f"MSAL token acquisition failed: {error}")

        self._token_cache = result["access_token"]
        self._token_expiry = now + timedelta(seconds=result.get("expires_in", 3600) - 60)
        logger.info("Azure AD token acquired (expires in %ds)", result.get("expires_in", 0))
        return self._token_cache

    def _headers(self) -> dict:
        """Return authorization headers for Graph API calls."""
        return {
            "Authorization": f"Bearer {self._get_token()}",
            "Content-Type": "application/json",
            "Prefer": 'outlook.timezone="Europe/Paris"',
        }

    def test_connection(self) -> bool:
        """Test Graph API connectivity."""
        try:
            self._get_token()
            return True
        except Exception as exc:
            logger.error("Graph connection test failed: %s", exc)
            return False

    def get_rooms(self) -> list[dict]:
        """Return configured room list."""
        return self.room_emails

    def get_calendar_events(
        self,
        room_email: str,
        start: datetime = None,
        end: datetime = None,
    ) -> list[dict]:
        """
        Fetch calendar events for a room mailbox.

        Uses Graph calendarView endpoint which expands recurring events.

        Args:
            room_email: The room's email address (UPN).
            start: Start of the time window (default: now).
            end: End of the time window (default: now + 24h).

        Returns:
            List of event dicts with: id, subject, start, end, organizer, attendees.
        """
        now = datetime.now(timezone.utc)
        start = start or now
        end = end or (now + timedelta(hours=24))

        url = (
            f"{self.GRAPH_BASE}/users/{room_email}/calendarView"
            f"?startDateTime={start.isoformat()}"
            f"&endDateTime={end.isoformat()}"
            f"&$select=id,subject,start,end,organizer,attendees,isCancelled"
            f"&$orderby=start/dateTime"
            f"&$top=50"
        )

        resp = requests.get(url, headers=self._headers(), timeout=15)
        resp.raise_for_status()
        data = resp.json()

        events = []
        for item in data.get("value", []):
            if item.get("isCancelled"):
                continue

            events.append({
                "id": item["id"],
                "subject": item.get("subject", ""),
                "start": item["start"]["dateTime"],
                "end": item["end"]["dateTime"],
                "start_tz": item["start"].get("timeZone", "UTC"),
                "end_tz": item["end"].get("timeZone", "UTC"),
                "organizer": {
                    "name": item.get("organizer", {}).get("emailAddress", {}).get("name", ""),
                    "email": item.get("organizer", {}).get("emailAddress", {}).get("address", ""),
                },
                "attendees": [
                    {
                        "name": att.get("emailAddress", {}).get("name", ""),
                        "email": att.get("emailAddress", {}).get("address", ""),
                        "response": att.get("status", {}).get("response", "none"),
                    }
                    for att in item.get("attendees", [])
                    if att.get("type") != "resource"  # Exclude room attendees
                ],
            })

        return events

    def get_active_events(self, room_email: str) -> list[dict]:
        """Return events happening right now for a room."""
        now = datetime.now(timezone.utc)
        events = self.get_calendar_events(
            room_email,
            start=now - timedelta(minutes=5),
            end=now + timedelta(minutes=5),
        )
        return [
            e for e in events
            if self._parse_dt(e["start"]) <= now <= self._parse_dt(e["end"])
        ]

    @staticmethod
    def _parse_dt(dt_str: str) -> datetime:
        """Parse a datetime string from Graph API."""
        try:
            return datetime.fromisoformat(dt_str.replace("Z", "+00:00"))
        except ValueError:
            return datetime.fromisoformat(dt_str)
