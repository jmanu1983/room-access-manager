"""
Room Access Manager — Microsoft Graph + AEOS Integration

Automatically manages physical access based on Outlook calendar events:
1. Polls Microsoft Graph API for meeting room calendar events
2. When a meeting starts → grants AEOS access to attendees via SOAP VisitorAdd
3. When a meeting ends → revokes AEOS access via SOAP CarrierIdBlock
4. Provides a web dashboard showing upcoming/active/past bookings

Architecture:
    Microsoft 365 (Outlook Calendars)
        │
        ▼  Microsoft Graph API (MSAL + REST)
    Room Access Manager (Flask)
        │
        ▼  AEOS SOAP Web Services (Zeep)
    Nedap AEOS (Physical Access Control)

AEOS Web Service operations used:
    - findVisitor / VisitorAdd / VisitorChange  — manage temporary visitors
    - findTemplate                              — discover authorisation templates
    - findEntrance                              — discover entrances
    - CarrierIdBlock / CarrierIdUnBlock         — block/unblock carriers
    - findEvent                                 — verify access events

Microsoft Graph API endpoints used:
    - GET /users/{room}/calendarView            — fetch room calendar events
    - GET /users/{room}/calendar/events/{id}    — get event details
"""

import json
import logging
import os
from datetime import datetime, timedelta, timezone

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request
from flask_socketio import SocketIO, emit

from services.graph_client import GraphClient
from services.aeos_client import AeosClient
from services.booking_engine import BookingEngine

load_dotenv()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

SECRET_KEY = os.getenv("SECRET_KEY", "change-me-in-production")
POLL_INTERVAL = int(os.getenv("POLL_INTERVAL_SECONDS", "60"))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("room-access-manager")

# ---------------------------------------------------------------------------
# Flask + SocketIO
# ---------------------------------------------------------------------------

app = Flask(__name__)
app.config["SECRET_KEY"] = SECRET_KEY
socketio = SocketIO(app, cors_allowed_origins="*", async_mode="threading")


# ---------------------------------------------------------------------------
# Service instances
# ---------------------------------------------------------------------------

graph = GraphClient()
aeos = AeosClient()
engine = BookingEngine(graph, aeos)


# ---------------------------------------------------------------------------
# REST API endpoints
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    """Render the main dashboard."""
    return render_template("dashboard.html")


@app.route("/api/health")
def health():
    """Health check — test Graph and AEOS connections."""
    graph_ok = graph.test_connection()
    aeos_ok = aeos.test_connection()
    return jsonify({
        "status": "ok" if (graph_ok and aeos_ok) else "degraded",
        "graph_api": "connected" if graph_ok else "error",
        "aeos_soap": "connected" if aeos_ok else "error",
        "timestamp": datetime.now(timezone.utc).isoformat(),
    })


@app.route("/api/rooms")
def api_rooms():
    """List configured meeting rooms."""
    return jsonify({"rooms": engine.get_rooms()})


@app.route("/api/bookings/active")
def api_active_bookings():
    """Return currently active bookings with access status."""
    return jsonify({"bookings": engine.get_active_bookings()})


@app.route("/api/bookings/upcoming")
def api_upcoming_bookings():
    """Return upcoming bookings (next 24h)."""
    hours = int(request.args.get("hours", 24))
    return jsonify({"bookings": engine.get_upcoming_bookings(hours=hours)})


@app.route("/api/bookings/history")
def api_booking_history():
    """Return past bookings with access history."""
    days = int(request.args.get("days", 7))
    return jsonify({"bookings": engine.get_booking_history(days=days)})


@app.route("/api/sync", methods=["POST"])
def api_force_sync():
    """Force an immediate sync cycle."""
    result = engine.sync_cycle()
    return jsonify(result)


# ---------------------------------------------------------------------------
# WebSocket
# ---------------------------------------------------------------------------

@socketio.on("connect")
def handle_connect():
    logger.info("Client connected: %s", request.sid)
    emit("status", {"message": "Connecté au Room Access Manager"})


@socketio.on("disconnect")
def handle_disconnect():
    logger.info("Client disconnected: %s", request.sid)


# ---------------------------------------------------------------------------
# Background sync loop
# ---------------------------------------------------------------------------

def background_sync():
    """Periodically sync calendar events with AEOS access."""
    while True:
        socketio.sleep(POLL_INTERVAL)
        try:
            result = engine.sync_cycle()
            if result.get("changes"):
                socketio.emit("sync_update", result, namespace="/")
                logger.info("Sync: %d grants, %d revokes",
                            result.get("granted", 0), result.get("revoked", 0))
        except Exception as exc:
            logger.error("Sync cycle failed: %s", exc)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    socketio.start_background_task(background_sync)
    socketio.run(
        app,
        host=os.getenv("HOST", "0.0.0.0"),
        port=int(os.getenv("PORT", "5001")),
        debug=os.getenv("FLASK_DEBUG", "false").lower() == "true",
    )
