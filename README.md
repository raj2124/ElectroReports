# ElectroReports

**Earthing System Health Assessment (ESHA) — field measurement, standards-based assessment and report generation.**

ElectroReports is the internal application Elegrow Technology Pvt. Ltd. (ETPL) uses to plan, record, assess and report earthing and electrical-safety surveys. Engineers record site measurements on printed sheets or directly in the app. The app checks every reading against the governing standard, builds daily progress reports and the final client report, and runs them through review and approval.

> **Release:** `v1.0-rc1` (release candidate, local deployment) · **Stack:** Node.js / Express, vanilla-JS single-page app, SQLite, pdfkit · **Status:** feature-complete; live cloud hosting and some third-party connections are pending (see [Status](#status)).

---

## Contents

- [What it does](#what-it-does)
- [End-to-end workflow](#end-to-end-workflow)
- [System architecture](#system-architecture)
- [Report review and approval](#report-review-and-approval)
- [Engineering principles](#engineering-principles)
- [Tests covered](#tests-covered)
- [Quick start](#quick-start)
- [Repository layout](#repository-layout)
- [Testing](#testing)
- [Documentation](#documentation)
- [Status](#status)

---

## What it does

| Area | Capability |
|---|---|
| **Planning** | Reads Zoho Projects tasks, tasklists and planned quantities; detects new survey projects and asks the engineer about site conditions; team schedule with leave and holidays from Zoho People; clash warnings |
| **Before site** | Prints the nine standard measurement sheets (MS-01 to MS-09), pre-filled with project details and point tags from earlier days, each page carrying a QR sheet ID |
| **On site** | Phone/tablet entry screens built from the same sheet definitions, with instant status per reading |
| **After site** | Upload photos or PDFs of filled sheets; QR identifies the sheet; AI transcription (never calculation) with confidence flags; engineer reviews and accepts each cell |
| **Assessment** | Every limit, formula and classification resolved from a controlled standards register (IS 3043:2018, IEEE 80/81, IS/IEC 60364), with client-specific overrides |
| **Reporting** | Daily progress report per site day; final report assembled from all days, with Basis of Assessment, results, corrective action plan (CAP) and annexures; consistency check blocks release if any count disagrees |
| **Review** | Draft → in review → checked → approved, role-based, with self-approval block, typed acknowledgements, re-issue as R1/R2… and a full audit log |
| **People & KPI** | Each approved day writes a per-engineer, per-test work record (quantity and quality) to a Zoho People form |
| **Microsoft 365** | Site visits pushed to engineers' Outlook/Teams calendars; read-only knowledge-base search over SharePoint project folders; reviewer-picked references in the final report |

---

## End-to-end workflow

```mermaid
flowchart TD
    A([New survey project in Zoho Projects]) --> B[App detects project<br/>and notifies the engineer]
    B --> C{Phones and mobile<br/>data allowed on site?}
    C -- Yes --> D[On-site entry<br/>phone / tablet]
    C -- No --> E[Print pre-filled sheets<br/>MS-01 … MS-09 with QR IDs]
    E --> F[Engineer fills sheets on site]
    F --> G[Scan or photograph sheets]
    G --> H[QR identifies project, date, sheet, page]
    H --> I[AI transcribes cells only<br/>low-confidence cells flagged]
    I --> J[Engineer reviews and accepts]
    D --> K[(Daily report record)]
    J --> K
    K --> L[Assessment engine<br/>limits from standards register]
    L --> M[Daily Progress Report PDF<br/>sent to client each evening]
    M --> N{More site days?}
    N -- Yes, next day --> C
    N -- No --> O[Assemble final report<br/>from all approved days]
    O --> P[Consistency check<br/>summary = tables = CAP]
    P --> Q[Review: check → approve]
    Q --> R([Final report issued R0])
    Q --> S[KPI record per engineer<br/>to Zoho People]
    R -. client comments .-> T[Re-issue R1, R2 …]
```

---

## System architecture

```mermaid
flowchart TB
    UI["Browser — single-page app<br/>phone · tablet · laptop"]

    subgraph Server["Node.js / Express server"]
        direction TB
        AUTH["Sign-in, sessions, roles<br/>auth.js · permissions.js"]
        API["REST API — server.js"]
        subgraph Domain["Domain core"]
            direction LR
            SHEETS["Sheet printer<br/>sheetPrint/"]
            SCAN["Scan pipeline<br/>scan/"]
            ENGINE["Assessment engine<br/>reportModel.js · acceptance.js"]
            REPORT["Report builder<br/>finalReport/"]
            REVIEW["Review workflow<br/>review.js"]
        end
        INT["Integration clients<br/>zoho* · peopleSync · graph* · ai*"]
    end

    subgraph Store["Local storage"]
        direction LR
        REG[["Standards register<br/>ET-D03-REG-002"]]
        DB[("SQLite — reports, projects,<br/>transitions, audit")]
        KB[("knowledge.db — FTS5")]
    end

    subgraph Ext["External services"]
        direction LR
        Z["Zoho Projects · People · Accounts"]
        M["Microsoft Graph<br/>Outlook · SharePoint (read-only)"]
        A["AI — Claude · OpenAI · Gemini"]
    end

    UI --> AUTH --> API --> Domain
    API --> INT
    ENGINE --> REG
    Domain --> DB
    INT --> DB
    INT --> KB
    INT --> Z
    INT --> M
    INT --> A
```

**Hard rule:** AI never produces a number, limit, status or priority. All values come from code. AI is limited to transcribing handwriting (Gemini), drafting wording around computed results (Claude, OpenAI) and checking the narrative for contradictions (OpenAI). Every AI path has a deterministic fallback, so a provider outage never blocks a report.

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for components, data model, integrations and security.

---

## Report review and approval

```mermaid
stateDiagram-v2
    [*] --> Draft: engineer creates day / final assembled
    Draft --> InReview: Submit (preparer)
    InReview --> Checked: Mark as checked (reviewer ≠ preparer)
    InReview --> Draft: Return with note
    Checked --> Approved: Approve (approver ≠ preparer)
    Checked --> Draft: Return with note
    Approved --> Draft: Re-issue as R1, R2 …
    Approved --> [*]

    note right of Checked
        Approval is blocked until:
        • counts are consistent
        • no instruments → hard block (final)
        • expired calibration, missing P1 photo,
          sanity issues → typed acknowledgement
    end note
```

Cover initials (Prepared / Checked / Approved) come from the recorded transitions, never from typed text.

---

## Engineering principles

1. **One source of truth.** Every number in a report is computed from the same per-point records. No count or summary sentence is typed by hand.
2. **Every limit is shown with its basis.** The Basis of Assessment table is generated from the resolved standards profile, so the printed clause always matches the value used.
3. **Correct citations.** IS 3043 references use the **2018** clause numbers. Values that are ETPL acceptance criteria (not stated in the standard) are labelled as such.
4. **Assumptions are declared.** An assumed soil resistivity or missing nameplate value is printed as an assumption or a data gap, never hidden.
5. **Calculations by code, wording by AI.**
6. **Raw data is evidence.** Signed sheets, scans, photos and calibration certificates are annexed.

Full method: [docs/METHODOLOGY.md](docs/METHODOLOGY.md) · Field standard: [docs/standard/](docs/standard/ETPL_ESHA_Reporting_Standard_v0.4_DRAFT.md)

---

## Tests covered

| Sheet | Doc. no. | Test | Basis | Result type |
|---|---|---|---|---|
| MS-01 | ET-D03-FRM-001 | Soil resistivity (Wenner 4-probe) | IS 3043:2018 Cl. 40, Table 4 | Corrosivity class (no pass/fail) |
| MS-02 | ET-D03-FRM-002 | Earth electrode (pit) resistance | IS 3043:2018 Cl. 14.2, 41 | Healthy / Warning / Above limit + **P1/P2/P3** |
| MS-03 | ET-D03-FRM-003 | Earth continuity & bonding | ETPL criterion | Healthy / Above limit |
| MS-04 | ET-D03-FRM-004 | Earth fault loop impedance (Zs) | ETPL criterion; IS/IEC 60364-4-41 | Panel healthy only if all 3 phases pass |
| MS-05 | ET-D03-FRM-005 | Prospective fault / short-circuit current | IS/IEC 60364-4-43 Cl. 434.5.1 | Healthy / Above limit / Not Assessable |
| MS-06 | ET-D03-FRM-006 | Riser integrity | ETPL criterion; IEEE 81-2012 Cl. 10 | Healthy / Above limit |
| MS-07 | ET-D03-FRM-007 | Ground (grid) resistance | IS 3043:2018 Cl. 14.2 | Healthy / Above limit |
| MS-08 | ET-D03-FRM-008 | Step & touch voltage | IS 3043:2018 Cl. 10.3; IEEE 81-2012 Cl. 9 | Measured (scaled by If/It) vs tolerable |
| MS-09 | ET-D03-FRM-009 | Tower footing impedance | ETPL criterion; utility Zsat | Healthy / Marginal / Not acceptable |

---

## Quick start

**Requirements:** Node.js 20 or later, macOS or Linux. Playwright's Chromium only for the UI test suites.

```bash
git clone https://github.com/raj2124/ElectroReports.git
cd ElectroReports
npm install
cp .env.example .env          # then edit .env — see docs/SETUP.md
npm start                     # http://127.0.0.1:3011
```

To try the app without any external accounts, keep the mock switches on in `.env`:

```bash
ZOHO_USE_MOCK=true
GRAPH_USE_MOCK=true
AUTH_MODE=dev                 # local user picker; refuses to start on a non-loopback host
AUTH_DEV_USERS=you@example.com:admin:Your Name:Engineer
```

Full configuration, integrations and deployment: [docs/SETUP.md](docs/SETUP.md).

---

## Repository layout

```
ElectroReports/
├── src/                      Server
│   ├── server.js             Express app and REST routes
│   ├── reportModel.js        Calculation core (limits, statuses, priorities)
│   ├── acceptance.js         Standards register resolver (profiles, overrides)
│   ├── assessmentService.js  Server-side assessment, single source of verdicts
│   ├── sheetDefinitions.js   The nine measurement sheets (drives entry screens and printing)
│   ├── reportStore.js        SQLite store, multi-day model, review transitions
│   ├── finalReport/          Final and daily report data, PDF layout, narrative
│   ├── sheetPrint/           Printable sheets with QR sheet IDs and pre-printed tags
│   ├── scan/                 Scan upload, QR read, AI transcription, review/accept
│   ├── auth.js, permissions.js   Zoho sign-in, sessions, roles, route rules
│   ├── zoho*.js, projectWatch.js, schedule*.js, peopleSync.js
│   ├── graph*.js, calendarSync.js, knowledgeBase.js, kbExtract.js
│   └── ai*.js                AI wording, sanity check, guards
├── public/                   Single-page app (vanilla JS, CSS)
├── config/                   ET-D03-REG-002 Standards Acceptance List (JSON)
├── docs/                     Standard, architecture, method, setup, API, testing
├── reference/                Approved sample PDFs and the original generators
├── scripts/                  Test suites, fixtures, audit and sample scripts
└── assets/fonts/             Liberation Sans fallback font (SIL OFL)
```

---

## Testing

Fifteen test suites cover the calculation rules, golden data, report PDFs, review workflow, permissions, integrations (against mocks) and the UI in a real browser.

```bash
npm run test:esha        # calculation rules and golden-data results
npm run test:report      # final/daily report data, PDF, review gates
npm run test:auth        # sign-in, roles, self-approval block, audit
# … see docs/TESTING.md for all suites
```

Details: [docs/TESTING.md](docs/TESTING.md).

---

## Documentation

| Document | Contents |
|---|---|
| [docs/METHODOLOGY.md](docs/METHODOLOGY.md) | Formulas, limits, classifications, priority rules, condition codes, overall status |
| [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) | Components, data model, sequences (scan, approval, KPI), integrations, security |
| [docs/WORKFLOW.md](docs/WORKFLOW.md) | How each role uses the app, from planning to issue |
| [docs/SETUP.md](docs/SETUP.md) | Installation, environment variables, integrations, deployment notes |
| [docs/API.md](docs/API.md) | REST API reference by area |
| [docs/TESTING.md](docs/TESTING.md) | Test suites and what each one proves |
| [docs/graph-setup.md](docs/graph-setup.md) | Step-by-step Microsoft Entra / Exchange / SharePoint setup |
| [docs/standard/](docs/standard/ETPL_ESHA_Reporting_Standard_v0.4_DRAFT.md) | ETPL ESHA Reporting & Field Standard (draft v0.4) |
| [docs/ui-audit/FINDINGS.md](docs/ui-audit/FINDINGS.md) | Accessibility and responsive UI audit results |
| [CHANGELOG.md](CHANGELOG.md) | Release history by development session |

---

## Status

| Item | State |
|---|---|
| Core assessment, sheets, daily and final reports, review, workspace | ✅ Built and tested |
| Zoho Projects integration, Zoho sign-in, roles, audit | ✅ Live-verified |
| Schedule with Zoho People leave and holidays | ✅ Live-verified |
| KPI work log to Zoho People | ✅ Live-verified |
| Microsoft Graph (calendar, SharePoint knowledge base) | ✅ Built against mocks · ⏳ tenant setup pending ([guide](docs/graph-setup.md)) |
| Scanned-sheet OCR and AI checks | ✅ Built against mocks · ⏳ live provider tests pending |
| Hosting for field access (HTTPS, second sign-in redirect) | ⏳ Planned |
| Standard v0.4 | ⏳ Awaiting director approval |

---

© Elegrow Technology Pvt. Ltd., Surat, India. Internal application. All rights reserved unless a licence file states otherwise.
