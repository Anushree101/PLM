# Berrylush PLM

A Product Lifecycle Management tool for Berrylush that tracks every style from idea to live in one place. It shows each team what is happening with each style and flags stuck styles, pending decisions, cost overruns and launches at risk.

**Live tool:** https://sites.google.com/view/berrylush-plm/home

**Dashboard:** https://datastudio.google.com/reporting/d4ef188b-b631-4155-ae89-6a161ac46a0e/page/page_12345/edit

**Database (view only):** https://docs.google.com/spreadsheets/d/1U4jTORY_00qSWyqzb5J2F9Zj9prqBpc9deZdtP8VVBI/edit?gid=1722169714#gid=1722169714

**PRD:** https://docs.google.com/document/d/1w4_Spb182HPQPPyogXKuz6MoaM8nHqRUIBT_vi3HWLQ/edit?tab=t.0

## Test logins

| Role | Email | Password |
|---|---|---|
| Designer | designer@berrylush.test | Berry@Design1 |
| Head of Design | hod@berrylush.test | Berry@Head2 |
| Production | production@berrylush.test | Berry@Prod3 |
| Finance | finance@berrylush.test | Berry@Fin4 |
| Founder | founder@berrylush.test | Berry@Found5 |
| Growth | growth@berrylush.test | Berry@Grow6 |

## What it does

- **Workflow:** Idea, Design brief, Brief approval, Sampling, Sample approval, Costing, Costing approval, PO, In production, QC, Ready to launch, Live. Styles can also be put On hold or Rejected, with a reason, and revived later.
- **Approvals:** Brief (Head of Design, or Founder for Hero styles), Sample (Head of Design) and Costing (Finance, or Founder if COGS is more than 10% over target). Every decision is recorded with who, when and why. QC is a Pass/Fail gate.
- **Trend input:** Google Trends, competitor new arrivals and Pinterest mood-board links are captured at the idea stage. A hit-rate view shows which source produces winning styles (30-day sell-through of 60% or more).
- **Logs:** stage history, approvals and an append-only activity log for every style.
- **Role-based views:** Designers get a board, Head of Design and Finance get a decisions list, Production and Finance get alerts, the Founder gets decisions and launches at risk, and Growth gets the launch pipeline.
- **Automations:**
  - Event-triggered: approval requested, cost overrun above 10%, approval decision.
  - Scheduled: daily 9:00 IST founder digest and a Monday 9:00 IST pipeline for Growth.

## Computed numbers

Days in stage, COGS vs target, stuck and launch-at-risk are calculated from the data, not typed in. The same rules drive the app, the emails, the Looker dashboard and the `Styles_View` tab, so they reconcile.

## Tech stack

Google Sheets (database), Google Apps Script (backend and web app), HTML/JS (frontend), Looker Studio (dashboard), Google Sites (landing page).

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Stages, rules, login, computed numbers and workflow |
| `Automations.gs` | Email notifications, digests and triggers |
| `Setup.gs` | Creates the tabs and loads 28 sample styles |
| `Index.html` | The web interface |
| `appsscript.json` | Project settings |

## How to set it up

1. Create a Google Sheet and open Extensions, then Apps Script.
2. Add the files above, with `appsscript.json` set in Project Settings.
3. Run `setup()` once. It creates the tabs, users and sample data.
4. Run `installTriggers()` once to schedule the digests.
5. Deploy as a Web app (Execute as: Me, Access: Anyone).
6. Optional: set Script Properties `APP_URL`, `MAIL_TO`, `TG_TOKEN` and `TG_CHAT`.

## Security

- Passwords are stored as salted SHA-256 hashes in Script Properties, not in the shared sheet.
- Every server call checks the session and the user's role, and writes are locked to avoid clashes.
- Costs and vendor are hidden from Designer and Growth in the app.
- This is a prototype. The view-only sheet link exposes cost data, so for production I would move to Postgres with row-level security.

## Not included yet

Cost breakup, PO value and dates, production dates, launch channels and SKUs, drag-and-drop board, live Google Trends data, and stuck-style alerts for Production and Finance.
