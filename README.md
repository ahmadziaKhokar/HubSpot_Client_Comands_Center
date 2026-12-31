# HubSpot Client Commands Center

A local-first web dashboard for managing HubSpot client workspaces, tasks, emails, CMS bulk edits, client documents, and live system health — built with **Node.js + Express** and vanilla HTML/CSS/JavaScript.

Works immediately out of the box in **local storage mode** with zero API keys required, and optionally connects to **Gemini AI**, **Firebase Auth**, **Google Workspace (Gmail / Calendar / Sheets)**, and **HubSpot CMS Private App APIs**.

---

## Key Features

- **Isolated Client Workspaces & Cockpit** — Dedicated single-client hub with **Rename** and **Delete** controls (hover actions in the sidebar and header buttons in the Client Cockpit). Renaming migrates all linked tasks, emails, rules, docs, assets, commands, and tools automatically with Undo support. Deleting archives or moves the client bundle to the **Trash & Archive Vault** (30-day retention, fully restorable).
- **Multiple Board Layouts & Themes** — Switch between **Monday.com** (horizontal grouped tables with inline expandable subitems directly under each task), **Classic**, **Plum Editorial**, and **Nordic Ocean** — all supporting Light and Dark modes.
- **Theme-Level Custom Styling Studio** — Edit every theme variable (brand, hover neon, surfaces, chrome, borders, typography, status colors, and Bootstrap alert styles) per light/dark mode, save named presets, copy CSS variables, or import/export theme JSON.
- **Fast On-Demand Lists & Smart Accordions** — Long lists render **10 items max** with **Show 10 more / Show all / Show first 10** controls across Overview, Kanban & Monday.com boards (including subitems), List, Table, Email Activity, Updates, AI Reports, AI Audit Log, Critical Tasks, Docs, Tools, Vault, and CMS Bulk Editor. Collapsible sections feature clickable titles, borderless chevrons, a small green **`Expandable`** / **`Expanded`** badge, and a hover/focus preview popover.
- **Simplified 3-Step HubSpot CMS Bulk Editor** — Pick Pages → Choose Action (SEO, Find & Replace, Clone, Create, Modules) → Review & Approve (draft-only human check with rollback snapshot export). Supports offline sample pages for safe testing.
- **Live Flowchart Analyzer** — Visual system map showing live health status per service (**green** running, **orange** warning, **red** error) via `/api/system/health`.
- **Hardened SQLite Client Docs (`docs-db.js`)** — Stores client documents locally in SQLite with optional **AES-256-GCM encryption at rest** via `DOCS_DB_ENCRYPTION_KEY`.
- **Alerts, Accessibility & Onboarding** — Critical/urgent/blocked tasks highlight with Bootstrap 5 alert styling; resting surfaces avoid RGB glow and use a single green neon hover accent. Includes a **First-Start Demo & Quick Tour** modal for new users.
- **AI Transparency & Safety Gates** — Human vs. AI badges on activity entries, automatic status-change Markdown reports in **AI Audit Log**, and Undo/Vault safety across destructive actions.

---

## Local Setup

### Prerequisites
- **Node.js 20.6+** (recommended for built-in `--env-file` support)

### 1. Clone & install
```bash
git clone <your-repo-url>
cd <repo-folder>
npm install
```

### 2. Configure environment variables (optional)
Copy the template file and fill in only the integrations you want to use:

```bash
cp .env.example .env
```

> **Note:** The app runs completely in browser local storage mode even if every variable in `.env` is left blank.

### 3. Start the server
Because `server.js` reads `process.env` directly without `dotenv`, load `.env` with Node's built-in flag:

```bash
node --env-file=.env server.js
```

Or without a `.env` file (local storage mode):

```bash
npm start
```

Open **http://localhost:3000** in your browser.

### One-click Auto-Start & Auto-Stop (optional)
Because a web browser cannot launch a stopped Node.js server by itself, use the included launcher scripts on your computer to start the server, open the dashboard automatically, and **shut down the server a few seconds after you close the browser tab**:

- **macOS / Linux:** run `./start-hub.sh` (or double-click it)
- **Windows:** double-click `start-hub.bat`
- **npm:** `npm run start:auto`

Auto-shutdown only activates when `AUTO_SHUTDOWN=1` is set on localhost — hosted deployments and normal `npm start` stay running as usual. Page refreshes (`F5` / `Ctrl+R`) won't stop the server thanks to an 8-second grace period.

---

## Environment Variables

All secrets live exclusively in your local `.env` (or host environment variables) and are read **server-side only**. See `.env.example` for full comments.

| Variable | Required | Purpose |
| --- | --- | --- |
| `PORT` | No | Server port (defaults to `3000`) |
| `GEMINI_API_KEY` | No | Server-side Gemini API key for email summaries |
| `DOCS_DB_ENCRYPTION_KEY` | No | AES-256-GCM key to encrypt local SQLite client documents at rest |
| `APP_LOCK_PASSWORD` | No | Optional server-enforced app lock password |
| `APP_LOCK_RECOVERY_KEY` | No | Recovery key for resetting `APP_LOCK_PASSWORD` |
| `HUBSPOT_TOKEN_<CLIENT_SLUG>` | No | Per-client HubSpot Private App token for CMS Bulk Editor (e.g., `HUBSPOT_TOKEN_ACME_SOLAR`) |
| `HUBSPOT_WORKSPACE` | No | Optional legacy workspace path override |
| `FIREBASE_PROJECT_ID` | No | Optional Firebase Web Auth config (alternative to local config file) |
| `FIREBASE_APP_ID` | No | Optional Firebase App ID |
| `FIREBASE_API_KEY` | No | Optional Firebase Web API key |
| `FIREBASE_AUTH_DOMAIN` | No | Optional Firebase Auth domain |
| `FIREBASE_STORAGE_BUCKET` | No | Optional Firebase Storage bucket |
| `FIREBASE_MESSAGING_SENDER_ID` | No | Optional Firebase Messaging Sender ID |

---

## Project Structure

```text
.
├── server.js                           # Express server, API routes, health checks & static hosting
├── docs-db.js                          # Hardened local SQLite store for client documents
├── public/                             # Frontend web app (HTML, CSS, JS, assets)
├── data/                               # Runtime SQLite database files (git-ignored)
├── .env.example                        # Safe template for environment variables (no secrets)
├── firebase-applet-config.example.json # Example Firebase config template
├── metadata.json                       # App metadata
├── package.json                        # Scripts & dependencies
└── .gitignore                          # Blocks secrets, keys, client data & local DB files
```

---

## Security & Git Safety

`.gitignore` is configured to prevent committing sensitive or local-only files, including:

- `.env`, `.env.*`, `*.env`, `.secrets/`, `client-secrets/`
- `firebase-applet-config.json` (and variants — keep only `firebase-applet-config.example.json` in Git)
- `hubspot.config.yml`, `.hscli/`, `.hsaccount`
- `*.pem`, `*.key`, `*.p12`, `*.pfx`, `credentials*.json`, `service-account*.json`, `*secret*.json`, `token*.json`
- `data/*.sqlite`, `data/*.sqlite-wal`, `data/*.sqlite-shm`

**Never commit real API keys, HubSpot tokens, or client databases to GitHub.** Rotate any key immediately if it is ever exposed.

---

## Scripts

```bash
npm start      # Run server on port 3000
npm run dev    # Same as start (node server.js)
npm run build  # Syntax-check server.js
npm run lint   # Syntax-check server.js
```
