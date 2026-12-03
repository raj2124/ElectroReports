# Testing

Fifteen suites, all runnable offline: integrations use built-in mocks, and UI suites drive the real app in Chromium through Playwright.

| Command | What it proves |
|---|---|
| `npm run test:esha` | Calculation rules and golden-data results: electrode limits (rod, strip, plate), soil classification and units, P1/P2/P3, sheet definitions, rules and printed widths, live remarks |
| `npm run test:electroreports` | End-to-end verification of the original report model |
| `npm run test:multiday` | Multi-day model: one daily per date, stitching, superseded readings, unapproved-day flags |
| `npm run test:report` | Final and daily report data, PDF content (sections, counts, statuses), consistency check refusing mismatched reports, narrative fallback, review gates and routes |
| `npm run test:review-ui` | Review and approval screen in a browser across three users |
| `npm run test:auth` | Zoho sign-in flow (against a fake accounts server), sessions and expiry, rejected accounts, role enforcement on every route, self-approval block, admin override, audit log |
| `npm run test:zoho` | Task parsing, planned-quantity rules ("170 pits", "approx 30", duplicates), new-project notices, step-1 UI |
| `npm run test:workspace` | Project workspace routes and UI |
| `npm run test:schedule` | Clash and leave detection, working days and holidays, rate warnings, cache and refresh limit, calendar UI |
| `npm run test:people` | KPI records: aggregation per engineer/date/test, no duplicates by Record Key, approval-only writes, revision updates, queue and retry |
| `npm run test:graph` | Calendar sync (own tagged events only, dry-run), SharePoint read-only guard, knowledge-base index and permission filter, references |
| `npm run test:scan` | QR reading and fallbacks, PDF splitting, row mapping on rendered sheets, flags, accept/overwrite rules, scan review UI |
| `npm run test:ai-checks` | Wording and sanity-check guards, digit/verdict filter, circuit breaker |
| `npm run test:layout` | Responsive layout at phone, tablet and desktop widths |
| `npm run test:sheets` | Printable sheets: layout against the approved reference, row counts, fonts, QR scanning, pre-printed tags and continuation pages |

## Golden data

`scripts/fixtures/golden-esha.js` and `scripts/fixtures/golden-all-tests.js` hold a complete survey with known answers (for example site ρ 25.68 Ω·m, rod limit 6.83 Ω, strip limit 4.21 Ω, three P1 and two P2 pits). The report and rules suites assert these numbers end to end, so a change to a calculation fails loudly.

## UI audit

`scripts/ui-audit.js` (not part of the regular suites) walks every screen for every role at 360, 768, 1280 and 1920 px, runs axe-core plus layout, contrast, focus and tap-target checks, and writes results to `reference/ui-audit/` (git-ignored). Latest findings: [ui-audit/FINDINGS.md](ui-audit/FINDINGS.md).

## Live checks

The suites never call real providers. Live verification is run separately, by hand:

| Check | How |
|---|---|
| Microsoft tenant setup | `node scripts/graph-check.js` — calendar scope (including the negative 403 test) and per-site read access |
| Zoho Projects / People | Verified against the live portal during development (task fields, leave, holidays, Site Work Log write and update) |
| Gemini OCR, OpenAI checks | Pending: run with real photographed sheets once provider billing and quota are active |

Live checks print counts and statuses only — never tokens or personal data.
