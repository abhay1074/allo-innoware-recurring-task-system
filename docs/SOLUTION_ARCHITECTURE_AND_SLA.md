# Solution Architecture, Daily Task Design & SLA Rationale

## 1. Core Architectural Principle: Zero `#REF!` Single-Point Operating Sheets

A common mistake in Google Sheets prototypes is using `FILTER()` or `QUERY()` formulas to display pending tasks and asking employees to type Ticket IDs next to them. That causes row misalignment, `#REF!` spill crashes, and lost edits whenever a row disappears.

**This system solves it cleanly:**
- **`Task_Master`** (source of truth): Defines recurrence cadence, proof type, owner, working-day rules, and SLA hours.
- **`Task_Tracker`** (ledger): Stores every cycle (`Cycle_Key = {Task_ID}|C{0004}|{YYYY-MM-DD}`), ensuring **at most one open cycle per task**.
- **`My_Pending_Tasks`** (employee operating view): Real, Apps Script–synced data rows (no fragile spill formulas). Employees **edit directly in this single sheet** (Col J Ticket ID or Col K Daily checkbox). One edit closes the cycle, logs `Completion_Log`, updates `Task_Master`, and auto-queues the next cycle.
- **`Manager_Review`** (manager action queue): Mirrors overdue/alerted/escalated cycles with inline `Acknowledge` checkbox **plus** optional 1-click Gmail Web App link.
- **`Manager_Dashboard`** (read-only formula view): Uses universal `COUNTIFS` / `SUM` / `IFERROR` / direct cell links — 100% compatible with both Excel and Google Sheets.

## 2. Proposed Daily Task Completion Method (No Ticket ID — Test 3)

For tasks like *"Share daily operations update in WhatsApp group"*, there is no natural Ticket ID. Asking employees to upload screenshots to Drive or copy-paste logs into multiple tabs creates friction and low adoption.

We propose a **3-tier progressive method** (built & ready in the prototype):

| Tier | User Action | Effort | Audit Trail Captured | Status in Prototype |
|---|---|---|---|---|
| **Tier 1 (Default)** | Share update in WA group → check **`Mark Done`** (Col K) in `My_Pending_Tasks` (optionally paste WA message link in Col J). | 1 click (~3 sec) | Auto-generated Proof ID (`DLY-YYYYMMDD-TSK001-C0001`), actor email/name, exact IST timestamp, on-time flag, optional WA link/note. | **Fully built & tested** |
| **Tier 2 (Mobile Zero-Sheet)** | Tap pinned **2-tap Google Form** link in WhatsApp group description. | 2 taps (~5 sec) | Same `Completion_Log` entry + `Source_Channel = GOOGLE_FORM`, closes today's open cycle automatically. | **Builder included** (`createDailyCheckInForm()`) |
| **Tier 3 (Full Automation)** | Reply `#DONE` via WhatsApp Business API / Zapier / n8n / Make webhook. | 0 extra steps | Hits `doPost(e)` webhook with shared secret, matches employee email & open daily cycle, closes automatically (`WEBHOOK_WHATSAPP`). | **Working webhook endpoint included** |

**Why this wins operationally:** Zero friction for daily compliance while keeping a verifiable timestamped record (never just "trust me") and an easy upgrade path as volume grows.

## 3. Recurrence Logic (Test 1)

- **Daily (`Freq_Days = 1`, `Work_Days_Only = TRUE`)**: Advances to the next working day strictly after `max(currentDueDate, completedDate)`. Skips Sundays (under `MON–SAT` ops week) and configured holidays in `Config!E:F`.
- **Periodic (`7 / 15 / 30 days`)**: Supports two configurable `Anchor_Mode` values per task:
  - **`SCHEDULE` (default)**: `Next_Due = Current_Due_Date + Freq_Days` (prevents schedule drift on recurring SLAs; rolls forward past `completedDate` if caught up very late so no phantom past-due cycles spawn).
  - **`COMPLETION`**: `Next_Due = Completed_Date + Freq_Days` (useful for maintenance tasks where spacing must follow actual completion).
- If `Work_Days_Only = TRUE`, a due date landing on a Sunday or holiday rolls forward to the next working day.

## 4. Escalation Timing & Working-Hour SLA Logic (Test 7)

All SLA timers run in **IST business hours (`MON–SAT, 09:30–18:30`, configurable in `Config`)** — skipping overnight hours, Sundays, and holidays so a missed 5 PM Friday/Saturday task never fires unfair 2 AM or Sunday escalations.

| Cadence | Due Time (IST) | Pre-Due Reminder | L1 Same-Day Mgr Alert | Manager Ack SLA | L2 Leadership Escalation |
|---|---|---|---|---|---|
| **Daily (`TSK-001`)** | 11:00 | 10:00 (-1h) | **12:00** (+1h same day) | **2 working hrs** (14:00) | **+3 working hrs** (15:00) OR no-ack > 2h |
| **7-Day (`TSK-002`)** | 17:00 | 16:00 (-1h) | **18:00** (+1h same day) | **2 working hrs** (next day 11:30) | **+8 working hrs** OR no-ack > 2h |
| **15-Day (`TSK-003`)** | 17:00 | 16:00 (-1h) | **18:00** (+1h same day) | **4 working hrs** (next working day) | **+10 working hrs** OR no-ack > 4h |
| **30-Day (`TSK-004`)** | 17:00 | 16:00 (-1h) | **18:00** (+1h same day) | **4 working hrs** (next working day) | **+18 working hrs** OR no-ack > 4h |

**Why two L2 triggers (`UNRESOLVED_OVERDUE` AND `MANAGER_NO_ACK`)?**
- If the manager **acknowledges** L1 on time (`TEST-5`), they own follow-up — leadership is NOT disturbed unless the task remains unresolved past its resolution window (`TEST-6`).
- If the manager **ignores** L1 past the Ack SLA (`TEST-7`), leadership is notified automatically with `MANAGER_NO_ACK` — eliminating single-point-of-failure silence.

## 5. Anti-Spam & Idempotency Guarantees (Test 8)

1. **`LockService.getScriptLock()`**: Prevents concurrent triggers or edits from racing.
2. **One Open Cycle per `Task_ID`**: `ensureOpenCycles_()` and `completeCycle_()` check existing open rows before creating any cycle.
3. **Deduplicated `Completion_Log`**: Checked by `Cycle_Key` before appending; re-submitting a closed cycle returns `duplicate: true` cleanly.
4. **Deduplicated `Alert_Log`**: Every alert is keyed by `Dedup_Key = {Cycle_Key}|{Alert_Stage}`. Re-running the sweep 100 times sends **0** duplicate emails. The same holds for digest/nudge/resolution/EOD/weekly emails (`DIGEST|email|date`, `{Cycle_Key}|RESOLUTION_NOTICE`, `MGR_EOD|date`, `WEEKLY|date`).
5. **Digest Email Batching**: `EMAIL_DELIVERY_MODE = DIGEST` merges multiple simultaneous alerts into **1 email per recipient per sweep**.
6. **`L2_REPEAT_REMINDER_HOURS = 0`**: Leadership receives **one** escalation email per breached cycle (configurable if daily follow-up digests are ever wanted).

## 6. Notification Layer — Closing Every Loop by Email

The escalation engine answers *"who must be told when something goes wrong"*. The notification layer (`Notifications.gs`) answers *"how do we prevent things going wrong, and how does everyone know when they are fixed"*. Every email below is keyed in `Alert_Log`, so re-running the 15-minute trigger never repeats one.

| Email | Recipient | Trigger | Why it matters |
|---|---|---|---|
| **Morning digest** | Each employee | First sweep after `WORK_START_HOUR` on a working day; tasks due within `DIGEST_LOOKAHEAD_DAYS` | Employees never have to open the sheet to know what's due. **Prevention > escalation.** |
| **Pre-due reminder** | Employee | 1 h before due | Last nudge before the SLA clock starts. |
| **Overdue nudge** | Employee | Same moment the manager gets L1 | Transparency: nobody is surprised by their manager or by an escalation. |
| **Resolution notice** | Manager (+ leadership if L2 fired) | First sweep after an alerted cycle is completed | Answers Test 5's *"was the underlying task subsequently completed?"*: who, when, Ticket ID, lateness in **working hours**. Leadership is never left wondering whether an escalation was resolved. |
| **End-of-day scorecard** | Manager | Once per working day after `EOD_SUMMARY_TIME` (18:00) | One email replaces checking each employee: open / overdue / done today / on-time % per person. |
| **Weekly scorecard** | Leadership | First working day of the week | The only routine email leadership gets: on-time %, L1 count, manager ack rate, L2 count. |

Operational helpers: **🚀 Go Live Setup** (one wizard: emails → real clock → live email → 15-min trigger → test email, optional fresh start with all cycles due today) and **📧 Send Test Email to Me** (proves Gmail permission and shows remaining daily quota).

## 7. Real-World Extensibility for Allo Innoware Operations

Because the engine is 100% configuration-driven from `Task_Master`, adding real Allo Innoware workflows requires **zero code changes**:
- **Customer Satisfaction (CSAT) Pipeline** (e.g., Daily NPS/negative-CSAT follow-up check-in, Weekly escalations ticket review)
- **Returns & Reverse Pickup Queue** (e.g., Daily courier pickup reconciliation, 7-day refund portal audit)
- **Redelivery & NDR Management** (e.g., Daily NDR reattempt update in WA, 15-day failed-delivery root-cause ticket)

Simply add rows to `Task_Master` and run **`Ensure Open Cycles`**!
