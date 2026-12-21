# Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System

Working prototype built for the **AI Operations / Founder's Office Assignment Test**, using **Google Sheets** as the primary operating interface and **Google Apps Script** for cycle automation, single-point completion, daily WhatsApp task tracking, working-hour SLA alerts, manager acknowledgement, and leadership escalation.

## Quick Contents

| Path | Purpose |
|---|---|
| `Allo_Innoware_Recurring_Task_System.xlsx` | Ready-to-upload 10-tab Google Sheet (styled, formulas, validations, conditional formatting, Section 3 demo data). |
| `apps-script/ALL_IN_ONE_Code.gs` | Single-file bundled Google Apps Script for 1-minute copy-paste deployment. |
| `apps-script/*.gs` | Clean modular source (`Config.gs`, `Utils.gs`, `CoreEngine.gs`, `EscalationEngine.gs`, `TriggersAndUI.gs`, `Notifications.gs`, `ScenarioPresets.gs`, `TestSuite.gs`). |
| `apps-script/AckPage.html` | Branded confirmation UI for the optional 1-click Email Manager Acknowledgement Web App link. |
| `apps-script/appsscript.json` | Apps Script manifest (`Asia/Kolkata` timezone, V8 runtime, scopes, Web App config). |
| `tests/simulate_apps_script.js` | Local Node.js verification harness testing the exact `.gs` files against all 8 assignment tests + 11 edge cases incl. the notification layer (**19 / 19 PASS**). |
| `scripts/build_workbook.py` | Reproducible Python generator for the Excel workbook and bundled Apps Script file. |
| `docs/SETUP_AND_DEPLOYMENT.md` | 5-minute Google Sheets import, Apps Script setup, trigger install & live email testing guide. |
| `docs/SOLUTION_ARCHITECTURE_AND_SLA.md` | Complete rationale for single-point editing, Daily WhatsApp task method, SLA timing, deduplication & extensibility. |

## Email Notifications

| Email | To | When |
|---|---|---|
| Morning digest | each employee | once per working day |
| Pre-due reminder | employee | 1 h before due |
| L1 manager alert (1-click Acknowledge) | manager | 1 working hour after due, same day |
| Overdue nudge | employee | with L1 |
| L2 leadership escalation | leadership | unresolved past SLA / no manager ack |
| Resolution notice | manager (+ leadership if escalated) | when the late task is completed |
| End-of-day scorecard | manager | daily after 18:00 |
| Weekly scorecard | leadership | first working day of week |

All deduplicated via `Alert_Log`. Menu **🚀 Go Live Setup** configures and starts everything in one go.

## Minimum Scenario Included (Section 3 of PDF)

- **TSK-001** — `Daily Operations Update` | `Employee A` | Daily (Working Days, skips Sundays & holidays) | Proof: 1-Click Checkbox / WA Link
- **TSK-002** — `Portal Task A` | `Employee B` | Every 7 days | Proof: Ticket ID
- **TSK-003** — `Portal Task B` | `Employee C` | Every 15 days | Proof: Ticket ID
- **TSK-004** — `Portal Task C` | `Employee D` | Every 30 days | Proof: Ticket ID

> **Extensible by design:** Adding real Allo Innoware operations (Customer Satisfaction pipeline, Returns, Redelivery, etc.) requires **zero code changes** — just add rows in `Task_Master`.

## Verify Locally

```bash
python scripts/build_workbook.py     # Rebuild .xlsx + ALL_IN_ONE_Code.gs
node tests/simulate_apps_script.js   # Run all 8 assignment tests + 11 edge cases
```
