# Changelog

Development is organised in numbered sessions. Each entry lists what changed and the commit(s) that carry it.

## v1.0-rc1 — 2026-10-26 · Release candidate (local)

All 15 test suites pass; UI audit across 324 screen/role/width runs shows 0 accessibility violations, 0 console errors and 0 failed requests.

### Session 6J / 6J.2 — UI audit and polish (`4a95478`, `1fa7710`, `6da26f3`)
- UI audit harness with axe-core across every role and four widths (`scripts/ui-audit.js`).
- Phone layout fixes (print button, admin tabs, schedule header, builder stepper).
- Contrast ≥ 4.5:1 for status pills, schedule labels and gradient backgrounds.
- Tap targets ≥ 24 px everywhere and ≥ 44 px for all sheet-entry controls on phones; soil and tower tables scroll inside their container instead of squeezing inputs.
- Labels, one `<h1>` per screen, keyboard-reachable tables, dialog roles.

### Session 6I — Scanned sheets and AI checks (`c494c85`, mock-verified)
- Upload photos or PDFs of filled sheets; QR identifies project, date, sheet and page, with printed-ID and manual fallbacks.
- Gemini transcription only (never calculation), escalation re-read and disagreement flags; review screen with scan beside parsed rows; nothing reaches a report until accepted.
- Rows placed by sheet row; daily created on accept if needed; previous values kept.
- OpenAI wording suggestions (digit and verdict filter) and narrative sanity check feeding the review checklist; circuit breaker and usage log.

### Session 6H — Microsoft 365 (`725bde8`, mock-verified)
- Site visits as all-day "working elsewhere" events in engineers' Outlook calendars; only the app's own tagged events are touched; off and dry-run by default.
- Read-only SharePoint knowledge base (delta sync, SQLite FTS5), role- and project-filtered search.
- Reviewer-picked references in the final report; project deep links.
- Tenant setup checklist `docs/graph-setup.md` and live check `scripts/graph-check.js`.

### Session 6G — KPI to Zoho People (`70ca9fb`)
- One Site Work Log record per engineer, work date and test, written on approval only and updated by Record Key on later revisions.
- Quantity from first-enterer credit; quality from returns, data gaps, on-time submission and first-time approval.
- Queue with retry and backfill; admin totals screen. Live-verified.

### Session 6F — Team schedule (`224a57d`)
- Week and month calendar from Zoho onsite tasks, with Zoho People leave and holidays.
- Warnings for clashes, leave overlap, missing owner or dates, and unrealistic planned quantities.

### Session 6E — Sign-in and permissions (`d3f7134`)
- Sign in with Zoho (OpenID Connect), domain and portal-membership checks, database sessions.
- Roles: engineer, reviewer, approver, admin; server-side rules for every write route.
- Preparer can never check or approve own report; admin override with typed reason; append-only audit log.

### Session 6D — Zoho step 1 (`f2bc986`)
- Tasks and tasklists in step 1; planned quantities from the ESHA Test and Planned Quantity task fields.
- Work Order made optional; new D03 project detection with site-access questions.

### Session 6C — Reports and review (`eb3bb77`, `4ec8253`, `7986a4e`, `5add2c5`, `c4baf27`)
- Final-report data layer, corrective action plan builder and consistency check.
- Final and daily report PDFs to the approved template; AI or template narrative.
- Review workflow draft → in review → checked → approved, re-issue R1/R2, client logos.
- Review fixes against the standards; project workspace with start-day and assemble-final.

### Session 6B — Measurement sheets (`ec2ed43`, `3a58742`, `70e99f5`, `cdfc707`, `32b057b`)
- Sheet-driven entry screens MS-01 to MS-09 with validation and no pre-filled defaults.
- Printable sheets with QR sheet IDs and pre-printed point tags.
- AI model configuration update.

### Session 6A — Standards engine (`6615c2a`, `8038b9c`)
- ESHA calculation rules and the Standards Acceptance List engine (ET-D03-REG-002).
- Server-side assessments as the single source of verdicts; live remarks.

### Session 5 and earlier
- `9621bf1` ESHA standard v0.4, acceptance list and reference generators added.
- `0433f0a` Multi-day data model (projects, daily and final reports, transitions).
- `8f332ad` Storage moved from flat-file JSON to SQLite (WAL).
- July 2026: Zoho autofill fixes, client-user and task routes, narrative sanity-check retune.
- February–April 2026: first versions of the measurement app, OCR prototype, AI report assistant and Outlook/Zoho integrations.
