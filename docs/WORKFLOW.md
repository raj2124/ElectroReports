# User Workflow

How each role uses ElectroReports, from a new project to an issued final report.

```mermaid
flowchart LR
    subgraph Plan["1 · Plan"]
        P1[Zoho project & tasks<br/>ESHA Test + Planned Quantity]
        P2[New-project notice<br/>site access questions]
        P3[Team schedule<br/>leave & clashes]
    end
    subgraph Prepare["2 · Before site"]
        B1[Open project workspace]
        B2[Print sheets for site]
    end
    subgraph Record["3 · On site"]
        R1[Enter readings on phone]
        R2[or fill printed sheets]
    end
    subgraph Daily["4 · End of day"]
        D1[Scan sheets → review → accept]
        D2[Daily progress report]
        D3[Submit → check → approve]
    end
    subgraph Final["5 · Final report"]
        F1[Assemble from all days]
        F2[Pick references]
        F3[Check → approve → issue]
    end
    Plan --> Prepare --> Record --> Daily --> Final
    Daily -. next day .-> Record
```

---

## 1. Planning (project coordinator / planner)

1. In **Zoho Projects**, create the D03 project with one onsite task per test. On each onsite test task set:
   - **ESHA Test** — one of the nine test names,
   - **Planned Quantity** — for example `170` or `170 pits`,
   - **Work Location** = Onsite, the owner (engineer) and start / end dates.
2. Within about 15 minutes the app detects the new project and notifies the task owners, asking whether phones / tablets are allowed on site and whether mobile data is available. The answers set the default data-collection mode (on-site entry or printed sheets).
3. The **Schedule** screen shows every onsite task by engineer, with Zoho People leave (pending dimmed) and holidays, and warns about double bookings, overlap with leave, missing owners or dates, and planned quantities that do not fit the available days.

## 2. Before site (engineer)

1. Open the project's **workspace** from Home. Planned quantities arrive from Zoho, marked "from Zoho" and editable.
2. **Print sheets for site** — choose the work date and tests. Each page is pre-filled with project details and with point tags recorded on earlier days, and carries a QR sheet ID.
3. Check instruments and calibration dates; they are recorded on each sheet.

## 3. On site (engineer)

- **Phone / tablet:** "Start today's report" opens the day (one per date) and the nine entry screens. Each reading shows its status immediately, with the limit and clause.
- **Paper:** fill the printed sheets, tick condition codes, note photo references for defects.
- Record P1 defects with a photo — approval of a final report asks for a photo or a typed acknowledgement for every P1 point.

## 4. End of day

1. **Scan** (paper days): upload photos or a PDF. Review the parsed rows beside the scan, correct flagged cells, then **Accept**.
2. Open the **daily progress report**: progress against planned quantities, notable observations, preliminary statuses, plan for next day.
3. **Submit**. A reviewer marks it **checked**, an approver **approves** it, and it goes to the client.
4. On approval, each engineer's work for the day is written to the **Site Work Log** in Zoho People.

## 5. Final report

1. In the workspace, **Assemble final report**. The confirmation lists the dates included and flags any day not yet approved.
2. The final report opens in review. The reviewer works through the checklist (counts consistent, P1 photos, assumptions declared, readings far from last year explained, no text about another unit).
3. Optional: **References** — pick supporting documents from the SharePoint knowledge base (title, location and date only).
4. **Check** and **Approve**. Approval is blocked if instruments are missing, and needs typed acknowledgements for expired calibration, missing P1 photos, or narrative sanity-check issues.
5. Client comments → **Re-issue** creates R1 (then R2 …) as a new draft; the cover keeps the revision history.

---

## Roles at a glance

| Role | Typical person | Main screens |
|---|---|---|
| Engineer | Site engineer | Workspace, entry sheets, print, scans, daily report |
| Reviewer | Senior engineer | Review checklist, Mark as checked, return |
| Approver | Director / head | Approve, return, re-issue, client logos |
| Admin | IT / development | Users & roles, audit log, KPI sync, calendar sync, schedule settings |
