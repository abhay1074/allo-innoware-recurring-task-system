# Setup, Go-Live & Submission Guide (≈15 minutes)

You need: a Google account (Gmail is fine), this folder, and a second inbox you can check (or just use your own).

---

## Step 1 — Put the workbook into Google Sheets
1. Open https://drive.google.com → **New → File upload** → choose `Allo_Innoware_Recurring_Task_System.xlsx`.
2. Double-click it → **File → Save as Google Sheets**. A new Google Sheet opens (this is the one you submit).
3. Rename it: `Allo Innoware — Recurring Task Tracker (Prototype)`. You can delete the uploaded `.xlsx` from Drive.

## Step 2 — Add the Apps Script
1. In the Google Sheet: **Extensions → Apps Script**.
2. In `Code.gs`, select everything and delete it. Open `apps-script/ALL_IN_ONE_Code.gs` from this folder, copy **all** of it, paste, **Ctrl+S**.
3. Click **+ (next to Files) → HTML**, name it exactly `AckPage`, replace its content with `apps-script/AckPage.html`, **Ctrl+S**.
4. **Project Settings (gear)** → tick *Show "appsscript.json" manifest file* → back in Editor open `appsscript.json` and replace it with `apps-script/appsscript.json` → **Ctrl+S**. (Sets IST timezone + permissions.)
5. Go back to the Sheet tab and **reload the page**. A menu **⚙️ Allo Task Ops** appears (takes ~5 s).

## Step 3 — Run the 8 assignment tests (offline, no emails)
1. **⚙️ Allo Task Ops → 🧪 Run All 8 Verification Tests**.
2. First time only: Google asks for permission → choose your account → *Advanced* → *Go to (project) (unsafe)* → **Allow**. (Normal for your own unpublished scripts.) Then click the menu item again.
3. You should see **8 / 8 PASSED**. Look at `Test_Cases`, `Task_Tracker`, `Completion_Log`, `Alert_Log`, `Manager_Review`, `Manager_Dashboard`.

> These tests use a simulated clock (`Config → SIMULATION_NOW`) so all 8 scenarios run in seconds. Emails are only *logged* in `Alert_Log` (`DRY_RUN_EMAIL = TRUE`).

## Step 4 — Go live with real emails
1. **⚙️ Allo Task Ops → 🚀 Go Live Setup**.
2. Answer the 3 prompts:
   - **Manager email** — your own email is fine for the demo.
   - **Leadership email** — your own or a second email.
   - **Test inbox (override)** — type your own email. *Every* email (employee, manager, leadership) then goes there, since the demo employee addresses are fake.
3. Answer **YES** to *Fresh start* → all 4 tasks get Cycle 1 due **today**.
4. The wizard switches to the real IST clock, turns real email on, installs the 15-minute trigger, and sends you a **test email**. Check your inbox (and Spam the first time).

What you will receive (all deduplicated — never twice):

| Email | To | When |
|---|---|---|
| Morning digest | each employee | once per working day after 09:30 |
| Pre-due reminder | employee | 1 h before due time |
| **L1 manager alert** (with 1-click Acknowledge) | manager | 1 working hour after due time, same day |
| Overdue nudge | employee | same moment as L1 |
| **L2 leadership escalation** | leadership | unresolved past SLA, or manager didn't acknowledge in time |
| Resolution notice | manager (+ leadership if escalated) | after the late task is completed |
| End-of-day scorecard | manager | once per working day after 18:00 |
| Weekly scorecard | leadership | first working day of the week |

> Tip: if you run Go Live **after 11:00**, the daily task is already overdue, so the first sweep (≤15 min, or **⚡ Run Automation & Escalation Sweep Now**) sends the L1 alert right away — handy for a quick demo.

## Step 5 — Turn on the 1-click "Acknowledge" button in manager emails (recommended)
1. Apps Script editor → **Deploy → New deployment** → gear → **Web app**.
2. *Execute as:* **Me** · *Who has access:* **Anyone** → **Deploy** → authorize → copy the **Web app URL** (`https://script.google.com/macros/s/.../exec`).
3. Paste it into the Sheet: `Config → WEB_APP_URL`.
4. New L1 emails now have a green **Acknowledge** button that records the manager's review in the sheet.

## Step 6 — Quick live check (5 min)
1. `My_Pending_Tasks` → in the **Portal Task A** row type a Ticket ID like `PORTAL-1234` in column J → toast says *Completed* and a new Cycle 2 appears 7 days later.
2. In the **Daily Operations Update** row tick **Mark Done** (column K) → Proof ID `DLY-…` is generated.
3. **⚡ Run Automation & Escalation Sweep Now** → see new rows in `Alert_Log` and the emails in your inbox.
4. Run it again → nothing new is sent (Test 8, live).

## Step 7 — Decide what state to leave for the evaluator
Pick one:
- **Live (recommended):** leave it as after Step 4–6. Evaluators see real alerts flowing. Before sharing, put **their** address in `OVERRIDE_RECIPIENT_EMAIL` or clear it and set real emails in `Task_Master`.
- **Demo:** menu → **🧪 Run All 8 Verification Tests** again so `Test_Cases` shows 8/8 PASS (this switches back to simulated clock + dry-run).

The trigger keeps running from your account either way. Evaluators can re-run everything from the menu (they will see the same one-time Google permission prompt).

## Step 8 — Share
1. Sheet → **Share** → add reviewers as **Editor** so they can run the menu and automation.
2. Source, tests (`node tests/simulate_apps_script.js` → 19/19 PASS) and docs live in this repository.

## Troubleshooting
| Problem | Fix |
|---|---|
| No **⚙️ Allo Task Ops** menu | Reload the sheet; check the script saved without red errors. |
| "Authorization required" | Run any menu item once and click **Allow** (Advanced → Go to project). |
| Emails not arriving | `Config → DRY_RUN_EMAIL` must be `FALSE`; `SIMULATION_NOW` blank; check Spam; run **📧 Send Test Email to Me**. |
| Clock looks wrong | **ℹ️ Show System Status** — must say *Live Clock*; `appsscript.json` timezone must be `Asia/Kolkata`. |
| Too many emails while testing | Set `OVERRIDE_RECIPIENT_EMAIL` to one inbox, or `DRY_RUN_EMAIL = TRUE`. |
| Gmail quota | Free Gmail accounts can send ~100 emails/day via Apps Script; the system batches alerts into digests. |
