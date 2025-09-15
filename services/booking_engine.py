"""
Booking Engine — Core logic bridging Outlook calendars and AEOS access.

Sync cycle:
1. For each configured room, fetch calendarView from Microsoft Graph
2. For active meetings (now): ensure all attendees have AEOS visitor access
3. For ended meetings: revoke AEOS visitor access (block carrier)
4. Track state in an in-memory dict to avoid duplicate SOAP calls

State tracking:
    _active_grants = {
        "event_id::attendee_email": {
            "aeos_carrier_id": 12345,
            "event_end": datetime,
            "room": "Salle Reunion 1",
            "attendee_name": "Jean Dupont",
        }
    }
"""

import logging
from datetime import datetime, timedelta, timezone
from typing import Optional

logger = logging.getLogger("booking-engine")


class BookingEngine:
    """Orchestrates calendar polling and AEOS access provisioning."""

    def __init__(self, graph_client, aeos_client):
        self.graph = graph_client
        self.aeos = aeos_client
        self._active_grants: dict[str, dict] = {}

    def get_rooms(self) -> list[dict]:
        """Return configured meeting rooms."""
        return self.graph.get_rooms()

    def get_active_bookings(self) -> list[dict]:
        """Return currently active bookings with AEOS grant status."""
        results = []
        for grant_key, info in self._active_grants.items():
            results.append({
                "grant_key": grant_key,
                "room": info.get("room", ""),
                "attendee_name": info.get("attendee_name", ""),
                "attendee_email": info.get("attendee_email", ""),
                "aeos_carrier_id": info.get("aeos_carrier_id"),
                "event_end": info.get("event_end").isoformat() if info.get("event_end") else None,
                "status": "active",
            })
        return results

    def get_upcoming_bookings(self, hours: int = 24) -> list[dict]:
        """Return upcoming bookings from all rooms."""
        now = datetime.now(timezone.utc)
        upcoming = []
        for room in self.graph.get_rooms():
            events = self.graph.get_calendar_events(
                room["email"],
                start=now,
                end=now + timedelta(hours=hours),
            )
            for evt in events:
                upcoming.append({
                    "room": room["name"],
                    "subject": evt["subject"],
                    "start": evt["start"],
                    "end": evt["end"],
                    "organizer": evt["organizer"]["name"],
                    "attendees": [a["name"] for a in evt["attendees"]],
                    "attendee_count": len(evt["attendees"]),
                })
        return sorted(upcoming, key=lambda x: x["start"])

    def get_booking_history(self, days: int = 7) -> list[dict]:
        """Return past bookings from all rooms."""
        now = datetime.now(timezone.utc)
        history = []
        for room in self.graph.get_rooms():
            events = self.graph.get_calendar_events(
                room["email"],
                start=now - timedelta(days=days),
                end=now,
            )
            for evt in events:
                history.append({
                    "room": room["name"],
                    "subject": evt["subject"],
                    "start": evt["start"],
                    "end": evt["end"],
                    "organizer": evt["organizer"]["name"],
                    "attendee_count": len(evt["attendees"]),
                })
        return sorted(history, key=lambda x: x["start"], reverse=True)

    def sync_cycle(self) -> dict:
        """
        Execute one synchronization cycle:

        1. Fetch active events for each room from Graph API
        2. Grant AEOS access (VisitorAdd) for new attendees
        3. Revoke AEOS access (CarrierIdBlock) for ended meetings
        4. Return summary of changes

        Returns:
            Dict with keys: granted, revoked, errors, changes (bool).
        """
        now = datetime.now(timezone.utc)
        granted_count = 0
        revoked_count = 0
        errors = []

        # --- Phase 1: Grant access for active meetings ---
        for room in self.graph.get_rooms():
            try:
                events = self.graph.get_calendar_events(
                    room["email"],
                    start=now - timedelta(minutes=10),
                    end=now + timedelta(minutes=15),
                )
            except Exception as exc:
                errors.append(f"Graph error for {room['name']}: {exc}")
                continue

            for evt in events:
                evt_start = self._parse_dt(evt["start"])
                evt_end = self._parse_dt(evt["end"])

                # Only process events that are currently active or about to start
                if not (evt_start - timedelta(minutes=10) <= now <= evt_end):
                    continue

                for attendee in evt["attendees"]:
                    grant_key = f"{evt['id']}::{attendee['email']}"

                    # Skip if already granted
                    if grant_key in self._active_grants:
                        continue

                    # Create AEOS visitor for this attendee
                    carrier_id = self.aeos.add_visitor(
                        last_name=self._extract_last_name(attendee["name"]),
                        first_name=self._extract_first_name(attendee["name"]),
                        email=attendee["email"],
                        company=f"Meeting: {evt['subject']}",
                        arrival=evt_start,
                        leave=evt_end,
                    )

                    if carrier_id:
                        self._active_grants[grant_key] = {
                            "aeos_carrier_id": carrier_id,
                            "event_end": evt_end,
                            "room": room["name"],
                            "attendee_name": attendee["name"],
                            "attendee_email": attendee["email"],
                            "event_subject": evt["subject"],
                        }
                        granted_count += 1
                        logger.info(
                            "ACCESS GRANTED: %s → %s (CarrierId=%d, until %s)",
                            attendee["name"], room["name"], carrier_id, evt_end.isoformat(),
                        )
                    else:
                        errors.append(f"Failed to grant {attendee['email']} for {room['name']}")

        # --- Phase 2: Revoke access for ended meetings ---
        to_revoke = []
        for grant_key, info in self._active_grants.items():
            if info["event_end"] and now > info["event_end"] + timedelta(minutes=5):
                to_revoke.append(grant_key)

        for grant_key in to_revoke:
            info = self._active_grants.pop(grant_key)
            carrier_id = info.get("aeos_carrier_id")
            if carrier_id:
                success = self.aeos.block_carrier(carrier_id)
                if success:
                    revoked_count += 1
                    logger.info(
                        "ACCESS REVOKED: %s — %s (CarrierId=%d, meeting ended %s)",
                        info["attendee_name"], info["room"], carrier_id,
                        info["event_end"].isoformat(),
                    )
                else:
                    errors.append(f"Failed to revoke CarrierId={carrier_id} for {info['attendee_name']}")

        return {
            "timestamp": now.isoformat(),
            "granted": granted_count,
            "revoked": revoked_count,
            "active_grants": len(self._active_grants),
            "errors": errors,
            "changes": granted_count > 0 or revoked_count > 0,
        }

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _parse_dt(dt_str: str) -> datetime:
        """Parse datetime string from Graph API to UTC datetime."""
        try:
            dt = datetime.fromisoformat(dt_str.replace("Z", "+00:00"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return dt
        except (ValueError, TypeError):
            return datetime.now(timezone.utc)

    @staticmethod
    def _extract_first_name(full_name: str) -> str:
        """Extract first name from 'First Last' or 'Last, First' format."""
        if not full_name:
            return ""
        if "," in full_name:
            parts = full_name.split(",", 1)
            return parts[1].strip() if len(parts) > 1 else ""
        parts = full_name.strip().split()
        return parts[0] if parts else ""

    @staticmethod
    def _extract_last_name(full_name: str) -> str:
        """Extract last name from 'First Last' or 'Last, First' format."""
        if not full_name:
            return ""
        if "," in full_name:
            return full_name.split(",", 1)[0].strip()
        parts = full_name.strip().split()
        return " ".join(parts[1:]) if len(parts) > 1 else parts[0] if parts else ""
