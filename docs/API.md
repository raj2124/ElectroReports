# REST API Reference

All routes except `/api/health` and the `/auth/*` sign-in routes require a signed-in session (`er_session` cookie). Write routes are additionally checked against the role rules in [`src/permissions.js`](../src/permissions.js); a write route without an explicit rule is admin-only. Responses are JSON unless noted.

## Authentication

| Method | Path | Purpose |
|---|---|---|
| GET | `/auth/login` | Start Zoho OpenID Connect sign-in |
| GET | `/auth/callback` | OAuth callback; creates the session |
| GET | `/auth/logout` | End the session |
| GET | `/api/health` | Liveness check (open) |

## Catalogue and assessment

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/catalog` | Test types, fields and options |
| GET | `/api/sheets` | Measurement sheet definitions (MS-01 … MS-09) |
| GET | `/api/acceptance/profiles` | Standards register profiles |
| POST | `/api/assessments` | Server-side statuses and remarks for submitted readings (single source of truth) |

## Projects and workspace

| Method | Path | Purpose |
|---|---|---|
| GET / POST | `/api/projects` | List active projects / find-or-create a workspace from a Zoho project |
| GET / PUT | `/api/projects/:id` | Workspace payload (days, progress, finals) / update project details |
| GET | `/api/projects/lookup/:id` | Resolve a workspace or Zoho project ID (deep links) |
| POST | `/api/projects/:id/days` | Start or reopen the daily report for a work date |
| POST | `/api/projects/:id/final/assemble` | Assemble a final report from the dailies |
| POST | `/api/projects/:id/zoho-refresh` | Refresh planned quantities from Zoho |

## Reports and review

| Method | Path | Purpose |
|---|---|---|
| GET / POST | `/api/reports` | List / create reports |
| GET / PUT / DELETE | `/api/reports/:id` | Read / update / delete a report |
| POST | `/api/reports/:id/pdf` | Render the daily or final PDF |
| GET | `/api/reports/:id/review` | Checklist, review items, transitions |
| PUT | `/api/reports/:id/review/ticks` | Save reviewer checklist ticks |
| POST | `/api/reports/:id/review/:action` | `submit`, `check`, `approve`, `return` |
| POST | `/api/reports/:id/reissue` | Copy an approved report as the next revision |
| PUT | `/api/reports/:id/references` | Reviewer-picked knowledge-base references |
| GET | `/api/reports/:id/kb-search` | Reference search limited to the report's client |
| PUT | `/api/reports/:id/client-logo` | Report-level client logo override |
| POST | `/api/reports/:id/ai/generate` | Generate narrative (template fallback) |
| POST | `/api/reports/:id/ai/sanity` | Narrative sanity check |
| GET / PUT / DELETE | `/api/client-logo` | Client logo store (PNG/JPG ≤ 1 MB) |

## Printed sheets and scans

| Method | Path | Purpose |
|---|---|---|
| POST | `/api/sheets/print` | Printable sheet PDF with QR sheet IDs and pre-printed tags |
| GET | `/api/sheets/issued`, `/api/sheets/issued/:id` | Issued sheet records |
| GET / POST | `/api/scans` | List / upload scans (images or PDF) |
| GET / PUT | `/api/scans/:id` | Parsed result / save cell edits |
| GET | `/api/scans/:id/image` | Scan image (authenticated) |
| POST | `/api/scans/:id/assign` | Manually assign project, date and sheet when no QR |
| POST | `/api/scans/:id/retry` | Re-run transcription |
| POST | `/api/scans/:id/accept` | Write accepted rows into the daily report |
| POST | `/api/scans/:id/discard` | Discard a scan |
| POST | `/api/observations/suggest` | AI wording suggestion for a flagged point |

## Zoho, schedule and notices

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/zoho/projects`, `/api/zoho/users` | Zoho projects and users |
| GET | `/api/zoho/projects/:id/tasks`, `/plan`, `/users`, `/client-users` | Tasks, planned quantities, users |
| POST | `/api/zoho/poll` | Run the new-project check now |
| GET | `/api/notices` | Notices for the signed-in user |
| POST | `/api/notices/:id/answer`, `/dismiss` | Answer site-access questions / dismiss |
| GET | `/api/schedule` | Team schedule (cached, with age) |
| POST | `/api/schedule/refresh` | Refresh from Zoho (rate-limited) |

## Knowledge base

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/kb/search?q=` | Search indexed documents (role and project filtered) |

## Administration (admin role)

| Method | Path | Purpose |
|---|---|---|
| GET | `/api/admin/people-sync`, `/totals` | KPI sync queue and per-engineer totals |
| POST | `/api/admin/people-sync/backfill`, `/retry` | Backfill a date range / retry failed writes |
| GET / PUT | `/api/admin/calendar-sync` | Calendar sync status / toggle |
| POST | `/api/admin/calendar-sync/preview`, `/run` | Dry-run / run sync |
| GET | `/api/admin/kb` · POST `/api/admin/kb/refresh` | Index status / refresh |
| PUT | `/api/admin/schedule-settings` | Working days and rates |
| POST | `/api/admin/scans/purge` | Purge scans by date range |
| GET | `/api/admin/ai-usage` | AI call and page counts |
| GET | `/api/ai/status`, `/api/ocr/status` | Provider configuration status |

User, role, profile and audit-log routes are registered in [`src/auth.js`](../src/auth.js).

Legacy `/api/ocr/*/preview` routes from the pre-v3 sheets remain for compatibility and are not used by the current scan pipeline.
