# Room Access Manager — Outlook + AEOS

![Python](https://img.shields.io/badge/Python-3.10+-blue?logo=python&logoColor=white)
![Flask](https://img.shields.io/badge/Flask-3.0+-green?logo=flask)
![Microsoft Graph](https://img.shields.io/badge/Microsoft_Graph-API-0078D4?logo=microsoftoutlook&logoColor=white)
![AEOS](https://img.shields.io/badge/Nedap_AEOS-SOAP-orange)
![WebSocket](https://img.shields.io/badge/WebSocket-SocketIO-black?logo=socketdotio)
![License](https://img.shields.io/badge/License-MIT-yellow)

**Gestionnaire d'accès automatisé pour salles de réunion** qui fait le pont entre les calendriers Outlook (Microsoft Graph API) et le contrôle d'accès physique Nedap AEOS (SOAP Web Services).

Quand une réunion commence → accès physique accordé aux participants via AEOS.
Quand une réunion se termine → accès physique révoqué automatiquement.

## Architecture

```
┌──────────────────────┐                    ┌──────────────────────┐
│  Microsoft 365       │                    │  Nedap AEOS          │
│                      │                    │                      │
│  ┌────────────────┐  │   Graph API        │  ┌────────────────┐  │
│  │ Outlook        │  │   (MSAL + REST)    │  │ aeosws WSDL    │  │
│  │ Calendriers    │──┼───────────────┐    │  │ VisitorAdd     │  │
│  │ Salles         │  │               │    │  │ CarrierIdBlock │  │
│  └────────────────┘  │               │    │  │ findTemplate   │  │
└──────────────────────┘               │    │  └────────┬───────┘  │
                                       ▼    │           │          │
                              ┌─────────────┴──┐        │          │
                              │ Room Access    │  SOAP   │          │
                              │ Manager        │──(Zeep)─┘          │
                              │ (Flask)        │                    │
                              └───────┬────────┘                    │
                                      │                             │
                            WebSocket │ REST API                    │
                                      │                             │
                             ┌────────▼─────────┐                   │
                             │  Dashboard Web   │                   │
                             │  Temps réel      │                   │
                             └──────────────────┘                   │
                                                                    │
                                               ┌────────────────────┘
                                               ▼
                                    Lecteurs / Portes physiques
```

## Fonctionnement

### Cycle de synchronisation (toutes les 60s)

1. **Interrogation Graph API** — `GET /users/{room}/calendarView` pour chaque salle configurée
2. **Réunion active détectée** — Pour chaque participant :
   - Recherche dans AEOS via `findVisitor` (par email)
   - Si absent : `VisitorAdd` avec `LastName`, `FirstName`, `Email`, `ArrivalDateTime`, `LeaveDateTime`
   - Attribution du template d'autorisation AEOS
3. **Réunion terminée** — Pour chaque participant :
   - `CarrierIdBlock` → révocation immédiate de l'accès physique
4. **Push WebSocket** — Notification temps réel au dashboard

### Opérations AEOS SOAP utilisées

| Opération | Usage |
|-----------|-------|
| `VisitorAdd` | Créer un visiteur temporaire (WSDL `VisitorInfo`) |
| `VisitorChange` | Mettre à jour les dates de validité |
| `findVisitor` | Rechercher un visiteur existant par email |
| `CarrierIdBlock` | Bloquer un porteur (révoquer l'accès) |
| `CarrierIdUnBlock` | Débloquer un porteur (restaurer l'accès) |
| `findTemplate` | Découvrir les templates d'autorisation |
| `findEntrance` | Découvrir les entrées/portes |

### Données AEOS VisitorInfo (WSDL)

| Champ | Type | Utilisation |
|-------|------|-------------|
| `LastName` | string | Nom du participant |
| `FirstName` | string | Prénom du participant |
| `Email` | string | Email du participant (identifiant unique) |
| `Company` | string | Sujet de la réunion |
| `ArrivalDateTime` | dateTime | Heure de début de la réunion |
| `LeaveDateTime` | dateTime | Heure de fin de la réunion |
| `ContactPersonId` | long | ID du contact/organisateur dans AEOS |

### API Microsoft Graph utilisée

| Endpoint | Méthode | Description |
|----------|---------|-------------|
| `/users/{room}/calendarView` | GET | Événements du calendrier de la salle |
| `/users/{room}/calendar/events/{id}` | GET | Détails d'un événement |

## Stack technique

| Composant | Technologie |
|-----------|------------|
| Backend | Python 3.10+, Flask 3, Flask-SocketIO |
| Auth Azure AD | MSAL (client_credentials flow) |
| Graph API | requests + Bearer token |
| AEOS SOAP | Zeep (VisitorAdd, CarrierIdBlock, findVisitor…) |
| Frontend | Vanilla JS, Socket.IO client |
| Style | CSS personnalisé (thème sombre) |

## Installation

```bash
git clone https://github.com/jmanu1983/room-access-manager.git
cd room-access-manager

python -m venv .venv
.venv\Scripts\activate   # Windows

pip install -r requirements.txt
```

## Configuration

### 1. Azure AD App Registration

Créer une application dans Azure AD avec les permissions **Application** :
- `Calendars.Read` — Lire les calendriers des salles
- `User.Read.All` — Résoudre les noms des participants

### 2. Variables d'environnement

```bash
cp .env.example .env
```

```ini
# Azure AD
AZURE_TENANT_ID=votre-tenant-id
AZURE_CLIENT_ID=votre-client-id
AZURE_CLIENT_SECRET=votre-client-secret

# AEOS
AEOS_WSDL_URL=https://votre-serveur-aeos:8443/aeosws?wsdl
AEOS_WS_USER=votre_utilisateur
AEOS_WS_PASSWORD=votre_mot_de_passe

# Salles (ajouter ROOM_2_, ROOM_3_, etc.)
ROOM_1_EMAIL=salle.reunion1@votre-domaine.com
ROOM_1_NAME=Salle de Réunion 1
ROOM_1_AEOS_ENTRANCE=Entrance Hall 1er Étage
ROOM_1_AEOS_TEMPLATE=Visitor Standard
```

## Utilisation

```bash
python app.py
```

Ouvrir http://localhost:5001 dans votre navigateur.

### API REST

| Endpoint | Méthode | Description |
|----------|---------|-------------|
| `/api/health` | GET | État des connexions Graph + AEOS |
| `/api/rooms` | GET | Salles configurées |
| `/api/bookings/active` | GET | Accès AEOS actuellement actifs |
| `/api/bookings/upcoming?hours=24` | GET | Réunions à venir |
| `/api/bookings/history?days=7` | GET | Historique des réunions |
| `/api/sync` | POST | Forcer une synchronisation immédiate |

### WebSocket

| Événement | Direction | Description |
|-----------|-----------|-------------|
| `sync_update` | Serveur → Client | Résultat de chaque cycle de sync |
| `status` | Serveur → Client | Confirmation de connexion |

## Cas d'usage

- **Bâtiment d'entreprise** — Les visiteurs externes reçoivent automatiquement un accès temporaire aux zones de réunion
- **Coworking / Flex office** — L'accès aux salles est géré dynamiquement selon les réservations
- **Campus multi-sites** — Chaque salle peut avoir son propre template AEOS et entrée physique
- **Conformité** — Traçabilité complète : qui a eu accès, quand, pour quelle réunion

## Structure du projet

```
room-access-manager/
├── app.py                      # Serveur Flask + SocketIO + boucle sync
├── services/
│   ├── graph_client.py         # Client Microsoft Graph API (MSAL + REST)
│   ├── aeos_client.py          # Client AEOS SOAP (Zeep — VisitorAdd, Block…)
│   └── booking_engine.py       # Moteur de sync calendrier → accès physique
├── templates/
│   └── dashboard.html          # Interface web
├── static/
│   ├── style.css               # Thème sombre
│   └── app.js                  # Logique client
├── .env.example                # Modèle de configuration
├── requirements.txt            # Dépendances Python
└── README.md
```

## Licence

Ce projet est sous licence MIT.
