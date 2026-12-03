# Setup and Configuration

## 1. Requirements

| Item | Version / note |
|---|---|
| Node.js | 20 LTS or later |
| OS | macOS or Linux (Windows via WSL) |
| Fonts | Arial if installed; Liberation Sans (bundled, SIL OFL) is the fallback |
| UI tests | Playwright with Chromium (`npx playwright install chromium`) |

## 2. Install and run

```bash
git clone https://github.com/raj2124/ElectroReports.git
cd ElectroReports
npm install
cp .env.example .env
npm start            # serves http://127.0.0.1:3011
```

The SQLite database is created under `data/` on first start. `data/`, `.env`, generated PDFs, scans and screenshots are git-ignored.

### Offline / demo mode

Every integration has a mock. With these values the app runs with no external account:

```bash
ZOHO_USE_MOCK=true
GRAPH_USE_MOCK=true
GEMINI_ENABLED=false
AUTH_MODE=dev
AUTH_DEV_USERS=you@example.com:admin:Your Name:Engineer
```

`AUTH_MODE=dev` shows a user picker, is never the default, and refuses to start on a non-loopback host. If no auth mode is configured, the API stays closed.

---

## 3. Environment variables

Never commit real values. `.env` is git-ignored; `.env.example` documents every variable.

### Server

| Variable | Default | Purpose |
|---|---|---|
| `ELECTROREPORTS_HOST` | `127.0.0.1` | Bind address |
| `ELECTROREPORTS_PORT` | `3011` | Port |
| `APP_BASE_URL` | — | Public URL once hosted; used in calendar links (`/?project=<id>`) |

### Sign-in

| Variable | Purpose |
|---|---|
| `AUTH_MODE` | `zoho` (production) or `dev` (local and tests only) |
| `AUTH_ZOHO_CLIENT_ID`, `AUTH_ZOHO_CLIENT_SECRET` | Server-based client registered in the Zoho API console |
| `AUTH_ZOHO_REDIRECT_URI` | Must match the registered URI exactly (`127.0.0.1` ≠ `localhost`) |
| `AUTH_ZOHO_ACCOUNTS_URL` | Zoho data centre, e.g. `https://accounts.zoho.in` |
| `AUTH_ALLOWED_DOMAIN` | Only this e-mail domain may sign in |
| `AUTH_SESSION_IDLE_HOURS` | Sliding idle timeout (default 12) |
| `AUTH_SESSION_SECRET` | Random secret, e.g. `openssl rand -hex 32` |
| `AUTH_SEED_ADMINS` | Comma-separated e-mails given the admin role on first sign-in |

### Zoho Projects and People

| Variable | Purpose |
|---|---|
| `ZOHO_USE_MOCK` | `true` uses the built-in mock portal |
| `ZOHO_BASE_URL`, `ZOHO_ACCOUNTS_BASE_URL`, `ZOHO_PORTAL_ID` | Projects API, accounts host, portal |
| `ZOHO_CLIENT_ID`, `ZOHO_CLIENT_SECRET`, `ZOHO_REFRESH_TOKEN` | Self Client credentials; one refresh token carries Projects and People scopes |
| `ZOHO_PEOPLE_BASE_URL` | People API host |
| `ZOHO_PEOPLE_WORKLOG_FORM` | Link name of the Site Work Log form (default `site_work_log`) |
| `ZOHO_PEOPLE_WORKLOG_FIELDS` | Optional JSON override of field API names |
| `ZOHO_TASK_FIELD_ESHA_TEST`, `ZOHO_TASK_FIELD_PLANNED_QTY`, `ZOHO_TASK_FIELD_CATEGORY` | Optional task custom-field API names (otherwise discovered from the task payload) |
| `ZOHO_POLL_MINUTES`, `ZOHO_NOTIFY_STATUSES` | New-project detection interval and project statuses that get a notice |
| `SCHEDULE_REFRESH_MINUTES`, `SCHEDULE_MANUAL_REFRESH_SECONDS`, `SCHEDULE_HIDDEN_STATUSES`, `SCHEDULE_WORKING_DAYS` | Schedule cache and working-day rules |

**Zoho scopes** (one Self Client grant):

```
ZohoProjects.portals.READ, ZohoProjects.projects.ALL, ZohoProjects.users.READ,
ZohoProjects.tasks.READ, ZohoProjects.clients.READ, ZohoProjects.tasklists.READ,
ZOHOPEOPLE.forms.ALL, ZOHOPEOPLE.employee.READ, ZOHOPEOPLE.leave.READ
```

**Zoho configuration the app expects:**
- Task custom fields in the task layout: **ESHA Test** (single pick list, the nine test names) and **Planned Quantity** (single-line text). The existing **Work Location** field marks onsite tasks.
- A Zoho People custom service **Site Work** with the form **Site Work Log** (fields listed in [ARCHITECTURE.md](ARCHITECTURE.md#5-integrations) and `.env.example`), record permissions view-only "My Data" for site engineers.

### AI providers (optional)

| Variable | Purpose |
|---|---|
| `ANTHROPIC_API_KEY`, `ANTHROPIC_MODEL`, `ANTHROPIC_EFFORT` | Final-report narrative |
| `OPENAI_API_KEY`, `OPENAI_OBSERVATION_MODEL`, `OPENAI_SANITY_MODEL` | Wording suggestions, narrative sanity check |
| `GEMINI_ENABLED`, `GEMINI_API_KEY`, `GEMINI_MODEL`, `GEMINI_ESCALATION_MODEL`, `GEMINI_MAX_UPLOAD_BYTES` | Scanned-sheet transcription |

Without keys the app uses template text and manual entry; nothing is blocked. A circuit breaker pauses a provider after repeated failures or quota errors.

### Microsoft Graph (optional)

| Variable | Purpose |
|---|---|
| `GRAPH_USE_MOCK` | `true` runs calendar sync and the knowledge base on an in-memory Graph |
| `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID` | Entra app registration |
| `GRAPH_CERT_PATH`, `GRAPH_CERT_THUMBPRINT_SHA256` | Certificate credential (private key kept outside the repo) |
| `GRAPH_CALENDAR_TIMEZONE` | Time zone for all-day site events |
| `GRAPH_KB_SITES` | JSON list of SharePoint sites: `name`, `url`, `folders`, `scope` (`client` or `general`) |
| `GRAPH_KB_REFRESH_MINUTES`, `GRAPH_KB_MAX_MB` | Index refresh interval and file-size limit |

Tenant setup — app registration, certificate, `Sites.Selected` consent, Exchange RBAC for calendars and per-site read grants — is a step-by-step checklist in [graph-setup.md](graph-setup.md). It needs a Global Administrator for consent and site grants, and an Exchange Administrator for the calendar restriction.

---

## 4. Deployment notes

The current release runs on a single machine at `127.0.0.1`. For engineers to sign in and enter readings from site:

1. Host on an always-on server with **HTTPS** (Zoho sign-in requires HTTPS for any non-loopback redirect).
2. Register a second redirect URI `https://<host>/auth/callback` on the Zoho sign-in client and set `AUTH_ZOHO_REDIRECT_URI` and `APP_BASE_URL`.
3. Move `data/` (SQLite database and scans) with the app, and schedule nightly backups of it.
4. Keep `.env` and the Graph private key outside the deployed source tree.

## 5. Maintenance

| Task | Where |
|---|---|
| Change a limit or add a client profile | `config/ET-D03-REG-002_Standards_Acceptance_List.json` — controlled change: revision, date and approver recorded |
| Instrument range and accuracy | Instrument catalogue in `src/config.js` — take values from calibration certificates or datasheets |
| Assign roles | Admin → Users |
| KPI sync queue, backfill | Admin → Site Work Log |
| Calendar sync (off and dry-run by default) | Admin → Calendar sync |
| Scan retention | Admin → purge by date range (audited) |
