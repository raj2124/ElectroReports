# Architecture

## 1. Overview

ElectroReports is a single Node.js / Express server that serves a vanilla-JavaScript single-page app and a REST API, stores its data in SQLite, and renders PDFs on the server with pdfkit. External systems (Zoho, Microsoft 365, AI providers) are reached through thin client modules, each with a mock mode so the whole app can run and be tested offline.

```mermaid
flowchart TB
    subgraph Client["Client — public/"]
        APP["app.js — shell, routing, project step"]
        SH["sheets.js — 9 entry screens"]
        WS["workspace.js — project workspace"]
        RV["review.js — review & approval"]
        SC["scan.js — scan review"]
        SCH["schedule.js — team calendar"]
        KBU["kb.js — document search"]
        AU["auth.js — sign-in, profile, admin"]
    end

    subgraph Core["Domain core — src/"]
        SD["sheetDefinitions.js<br/>single definition of every sheet"]
        RM["reportModel.js<br/>calculation core"]
        AC["acceptance.js<br/>standards register"]
        AS["assessmentService.js<br/>server-side verdicts"]
        RC["reportCollectionModel.js<br/>multi-day stitching"]
        FR["finalReport/<br/>data · pdf · dailyPdf · narrative"]
        SP["sheetPrint/<br/>printable sheets, QR IDs"]
        SN["scan/<br/>split · qr · reader · apply"]
    end

    subgraph Platform["Platform — src/"]
        SV["server.js — routes"]
        AUTH["auth.js · permissions.js"]
        ST["reportStore.js — SQLite"]
        RVW["review.js — workflow rules"]
    end

    subgraph Integrations["Integrations — src/"]
        ZC["zohoClient · zohoTasks · projectWatch"]
        ZPP["zohoPeople · peopleSync · schedule*"]
        GR["graphClient · calendarSync · knowledgeBase"]
        AI["aiService · aiChecks · aiGuard · scan/geminiProvider"]
    end

    Client -- "JSON over HTTPS, session cookie" --> SV
    SV --> AUTH
    SV --> AS --> RM --> AC
    SD --> SH
    SD --> SP
    SD --> SN
    SV --> FR --> RM
    FR --> RC
    SV --> RVW --> ST
    SV --> ZC
    SV --> ZPP
    SV --> GR
    FR --> AI
    SN --> AI
```

### Design rules

| Rule | How it is enforced |
|---|---|
| One source of truth for verdicts | Statuses are computed on the server (`assessmentService.js`); the browser fetches them via `POST /api/assessments` and never computes its own |
| One definition per sheet | `sheetDefinitions.js` drives the entry screens, the printed sheets, the OCR schema and validation |
| Limits only from the register | `acceptance.js` resolves the project's profile; `reportModel.js` cites criteria by ID |
| No hand-typed counts | `finalReport/data.js` builds every table and summary from per-point records, then `checkConsistency()` compares them |
| AI never sets values | `aiGuard.js` rejects AI text containing figures not in the input; scan transcription is reviewed cell by cell before acceptance |
| Read-only towards SharePoint | `graphClient.js` refuses any non-GET SharePoint request before sending it |

---

## 2. Data model (simplified)

SQLite in WAL mode (`better-sqlite3`), one database file under `data/` (git-ignored). The knowledge-base index lives in a separate, rebuildable `data/knowledge.db`.

```mermaid
erDiagram
    projects ||--o{ reports : "has daily and final"
    reports ||--o{ report_transitions : "review history"
    reports ||--o{ scans : "accepted into"
    projects ||--o{ issued_sheets : "printed for"
    issued_sheets ||--o{ scans : "matched by QR"
    users ||--o{ sessions : "signs in"
    users ||--o{ report_transitions : "acts"
    users ||--o{ notices : "receives"
    projects ||--o{ notices : "about"
    reports ||--o{ people_sync : "KPI records"
    projects ||--o{ calendar_sync : "site events"
    users ||--o{ audit_log : "every change"

    projects {
        text id PK
        text zohoProjectId
        json plannedQuantities
        json siteAccess
    }
    reports {
        text id PK
        text kind "daily | final | standalone"
        text projectId FK
        text collectionDate
        text status "draft | in_review | approved"
        int revision
        json payload "sheets, rows, headers"
    }
    report_transitions {
        int id PK
        text reportId FK
        text action "submit | check | approve | return"
        text userId
        text nameSnapshot
        text note
    }
    issued_sheets {
        text sheetId PK "ER-XXXX-XXXXX + check char"
        text sheetType
        int page
        int rowOffset
        json preprinted
    }
    people_sync {
        text recordKey PK "projectId|date|email|test"
        text state
        json values
    }
```

Other tables: `client_logos`, `assembly_provenance`, `schedule_cache`, `schedule_settings`, `kb_files`, `kb_state`, `ai_usage`.

### Multi-day model

A **project** (one per Zoho project) holds one **daily** report per work date and one or more **final** reports. Assembling a final stitches the dailies by the point identity rule (the same pit tag or point on two days is one point; the later reading supersedes the earlier one and is counted as superseded), lists the included dates, and flags any day not yet approved.

---

## 3. Key sequences

### 3.1 Scanned sheet → report

```mermaid
sequenceDiagram
    actor E as Engineer
    participant UI as Browser
    participant S as Server (scan/)
    participant G as Gemini
    participant DB as SQLite

    E->>UI: Upload photo / PDF
    UI->>S: POST /api/scans
    S->>S: Split PDF pages (mupdf)
    S->>S: Read QR → issued_sheets lookup
    alt QR unreadable
        S->>G: Read printed sheet ID (check character validated)
        S-->>UI: else ask engineer for project / date / sheet
    end
    S->>G: Transcribe cells (schema from sheetDefinitions)
    G-->>S: value + confidence per cell
    opt low confidence or illegible
        S->>G: Re-read with escalation model
        S->>S: Flag cells where reads disagree
    end
    S->>DB: Save scan (raw read, flags)
    UI->>E: Scan left, parsed rows right, flags highlighted
    E->>UI: Correct cells, Accept
    UI->>S: POST /api/scans/:id/accept
    S->>S: Validate via normalizeReportInput
    S->>DB: Write rows by sheetRow (create the daily if needed),<br/>keep previous values in the scan record
```

### 3.2 Approval → KPI in Zoho People

```mermaid
sequenceDiagram
    actor A as Approver
    participant S as Server
    participant DB as SQLite
    participant Q as people_sync queue
    participant ZP as Zoho People

    A->>S: POST /api/reports/:id/review/approve
    S->>S: Gates: checked, consistent, not preparer,<br/>acknowledgements present
    S->>DB: Transition → approved (user id + name snapshot)
    S->>Q: Enqueue one record per engineer × date × test
    Note over S,A: Approval returns immediately — never waits for Zoho
    loop worker (every 5 min, backoff)
        Q->>ZP: Find by Record Key
        alt found
            Q->>ZP: updateRecord
        else not found
            Q->>ZP: insertRecord
        end
        Q->>DB: Mark done / failed + audit entry
    end
```

### 3.3 Sign-in

```mermaid
sequenceDiagram
    actor U as User
    participant S as Server
    participant ZA as Zoho Accounts
    participant ZPJ as Zoho Projects

    U->>S: GET /auth/login
    S->>ZA: Redirect (OpenID Connect, state cookie)
    ZA-->>S: GET /auth/callback?code=…
    S->>ZA: Exchange code → id_token
    S->>S: E-mail domain allowed?
    S->>ZPJ: Active user in our portal? (cached 10 min)
    S->>S: Create session row, httpOnly cookie, 12 h idle timeout
    S-->>U: Home
```

---

## 4. Roles and permissions

Roles: **engineer**, **reviewer**, **approver**, **admin** (one person may hold several; admin implies all). Every write route has an explicit rule in [`src/permissions.js`](../src/permissions.js); a route without a rule is admin-only, and a test scans `server.js` to make sure none is missed.

| Action | Allowed |
|---|---|
| Read reports, export PDFs | Any signed-in user |
| Create / edit a daily | Engineer (own reports), admin |
| Submit | Report creator, admin |
| Mark as checked | Reviewer, admin — never the preparer |
| Approve, return, re-issue | Approver, admin — never the preparer |
| Admin override of a block | Admin, with a typed reason (≥ 10 characters), audited |
| Users, roles, audit log, sync settings | Admin |

Checker and approver may be the same person (warning only).

---

## 5. Integrations

| System | Purpose | Direction | Auth |
|---|---|---|---|
| Zoho Projects | Projects, tasks, tasklists, owners, planned quantities, new-project detection | Read | OAuth refresh token (Self Client) |
| Zoho People | Leave, holidays, employees; Site Work Log KPI form | Read; write to one form | Same token, People scopes |
| Zoho Accounts | User sign-in | OpenID Connect | Separate server-based client |
| Microsoft Graph — Outlook | Site-visit events in engineers' calendars | Write (own tagged events only) | App certificate; Exchange RBAC scoped to one group |
| Microsoft Graph — SharePoint | Knowledge-base indexing of project folders and the technical hub | **Read only** | `Sites.Selected`, read grant per site |
| Anthropic Claude | Final-report narrative | Call | API key |
| OpenAI | Wording suggestions, narrative sanity check | Call | API key |
| Google Gemini | Scanned-sheet transcription | Call | API key |

Custom Zoho task fields are discovered at runtime from the task payload (no hard-coded API names); environment overrides exist for each.

---

## 6. Security

- **Sessions** are database rows; the cookie is a random ID, httpOnly, SameSite=Lax, Secure over HTTPS, 12-hour sliding idle timeout. A deactivated Zoho user loses access within an hour.
- **Secrets** live only in `.env` (git-ignored). The Graph private key is kept outside the repository. Logs and errors never contain tokens.
- **Audit log** records sign-ins (including rejected ones), every API change, overrides, role changes and sync writes. It has no edit or delete route.
- **Least privilege** for Microsoft 365: no tenant-wide calendar consent; calendar access restricted to the site-engineers group; SharePoint read-only per site.
- **Client data**: knowledge-base search is filtered in SQL by role and project involvement; a report can only cite documents from its own client's projects or general sources.
- **Generated PDFs and scan images** are served only through authenticated routes.

---

## 7. Technology

| Layer | Choice |
|---|---|
| Runtime | Node.js, Express 4 |
| Storage | SQLite via better-sqlite3 (WAL), FTS5 for search |
| PDF output | pdfkit; Arial with bundled Liberation Sans fallback |
| PDF / image input | mupdf (WASM), jsQR, fflate (DOCX/XLSX text) |
| QR | qrcode (generate), jsQR (read) |
| Front end | Vanilla JavaScript, CSS custom properties, no build step |
| Testing | Node test scripts, Playwright, axe-core |
