/**
 * Room Access Manager — Client-side logic
 *
 * Connects to the Flask backend via WebSocket and REST API.
 * Displays active AEOS grants, upcoming Outlook bookings, and sync logs.
 */

const socket = io();

socket.on("connect", () => {
    document.getElementById("ws-status").classList.replace("offline", "online");
    document.getElementById("ws-label").textContent = "Live";
});

socket.on("disconnect", () => {
    document.getElementById("ws-status").classList.replace("online", "offline");
    document.getElementById("ws-label").textContent = "Déconnecté";
});

socket.on("sync_update", (data) => {
    addSyncLog(data);
    refreshAll();
});

// ---------------------------------------------------------------------------
// REST helpers
// ---------------------------------------------------------------------------

async function fetchJSON(url) {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
}

function formatTime(iso) {
    if (!iso) return "--";
    const d = new Date(iso);
    return d.toLocaleTimeString("fr-CH", { hour: "2-digit", minute: "2-digit" });
}

function formatDateTime(iso) {
    if (!iso) return "--";
    const d = new Date(iso);
    return d.toLocaleDateString("fr-CH") + " " +
        d.toLocaleTimeString("fr-CH", { hour: "2-digit", minute: "2-digit" });
}

// ---------------------------------------------------------------------------
// Active grants
// ---------------------------------------------------------------------------

async function loadActiveGrants() {
    try {
        const data = await fetchJSON("/api/bookings/active");
        const tbody = document.getElementById("active-body");
        tbody.innerHTML = "";
        data.bookings.forEach((b) => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td>${b.attendee_name || b.attendee_email}</td>
                <td>${b.room}</td>
                <td><span class="badge granted">CarrierId ${b.aeos_carrier_id}</span></td>
                <td>${formatTime(b.event_end)}</td>
            `;
            tbody.appendChild(tr);
        });
        document.getElementById("kpi-active").textContent = data.bookings.length;
    } catch (e) {
        console.warn("Failed to load active grants:", e);
    }
}

// ---------------------------------------------------------------------------
// Upcoming bookings
// ---------------------------------------------------------------------------

async function loadUpcoming() {
    try {
        const data = await fetchJSON("/api/bookings/upcoming?hours=24");
        const tbody = document.getElementById("upcoming-body");
        tbody.innerHTML = "";
        data.bookings.forEach((b) => {
            const tr = document.createElement("tr");
            tr.innerHTML = `
                <td>${formatTime(b.start)} – ${formatTime(b.end)}</td>
                <td>${b.subject}</td>
                <td>${b.room}</td>
                <td>${b.organizer}</td>
                <td><span class="badge info">${b.attendee_count}</span></td>
            `;
            tbody.appendChild(tr);
        });
        document.getElementById("kpi-upcoming").textContent = data.bookings.length;
    } catch (e) {
        console.warn("Failed to load upcoming:", e);
    }
}

// ---------------------------------------------------------------------------
// Rooms
// ---------------------------------------------------------------------------

async function loadRooms() {
    try {
        const data = await fetchJSON("/api/rooms");
        const grid = document.getElementById("room-grid");
        grid.innerHTML = "";
        data.rooms.forEach((room) => {
            const tile = document.createElement("div");
            tile.className = "door-tile";
            tile.innerHTML = `
                <span class="dot online"></span>
                <div>
                    <div class="door-name">${room.name}</div>
                    <div class="door-state">${room.email}</div>
                    <div class="door-state">AEOS: ${room.aeos_entrance || "—"} | Template: ${room.aeos_template || "—"}</div>
                </div>
            `;
            grid.appendChild(tile);
        });
        document.getElementById("kpi-rooms").textContent = data.rooms.length;
    } catch (e) {
        console.warn("Failed to load rooms:", e);
    }
}

// ---------------------------------------------------------------------------
// Health
// ---------------------------------------------------------------------------

async function loadHealth() {
    try {
        const data = await fetchJSON("/api/health");
        const status = data.graph_api === "connected" && data.aeos_soap === "connected"
            ? "OK" : "Dégradé";
        document.getElementById("kpi-status").textContent = status;
    } catch (e) {
        document.getElementById("kpi-status").textContent = "Erreur";
    }
}

// ---------------------------------------------------------------------------
// Sync log
// ---------------------------------------------------------------------------

function addSyncLog(data) {
    const tbody = document.getElementById("sync-log-body");
    const tr = document.createElement("tr");
    const time = formatDateTime(data.timestamp || new Date().toISOString());
    let action = "";
    if (data.granted > 0) action += `<span class="badge granted">${data.granted} accès accordé(s)</span> `;
    if (data.revoked > 0) action += `<span class="badge revoked">${data.revoked} accès révoqué(s)</span> `;
    if (!action) action = '<span class="badge info">Aucun changement</span>';

    tr.innerHTML = `
        <td>${time}</td>
        <td>${action}</td>
        <td>${data.active_grants || 0} actifs — ${(data.errors || []).length} erreurs</td>
    `;
    tbody.insertBefore(tr, tbody.firstChild);
    while (tbody.children.length > 50) tbody.removeChild(tbody.lastChild);
}

async function forceSync() {
    const btn = document.getElementById("btn-sync");
    btn.disabled = true;
    btn.textContent = "Synchronisation en cours…";
    try {
        const res = await fetch("/api/sync", { method: "POST" });
        const data = await res.json();
        addSyncLog(data);
        await refreshAll();
    } catch (e) {
        console.warn("Sync failed:", e);
    } finally {
        btn.disabled = false;
        btn.textContent = "Synchroniser maintenant";
    }
}

// ---------------------------------------------------------------------------
// Init
// ---------------------------------------------------------------------------

async function refreshAll() {
    await Promise.all([
        loadActiveGrants(),
        loadUpcoming(),
        loadRooms(),
        loadHealth(),
    ]);
}

refreshAll();
setInterval(refreshAll, 30000);
