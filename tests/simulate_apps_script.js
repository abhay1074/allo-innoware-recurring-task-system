/**
 * Node.js verification harness for Allo Innoware's EXACT Google Apps Script files.
 * Loads apps-script/*.gs directly into a VM sandbox with faithful SpreadsheetApp /
 * MailApp / LockService / Session / HtmlService mocks, runs ALL 8 assignment tests,
 * plus tests extra edge cases (bad Ticket ID rejection, onEdit triggers, doGet ack,
 * doPost WhatsApp webhook, live Gmail digest mode, 15d & 30d recurrence, holiday roll).
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const assert = require('assert');

const ROOT = path.resolve(__dirname, '..');
const GS_DIR = path.join(ROOT, 'apps-script');

// ---- Faithful In-Memory Google Sheets Mock ----
class MockRange {
  constructor(sheet, r, c, nr, nc) {
    this.sheet = sheet;
    this.r = r;
    this.c = c;
    this.nr = nr;
    this.nc = nc;
  }
  getSheet() { return this.sheet; }
  getRow() { return this.r; }
  getColumn() { return this.c; }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = [];
      for (let j = 0; j < this.nc; j++) {
        row.push(this.sheet._get(this.r + i, this.c + j));
      }
      out.push(row);
    }
    return out;
  }
  getValue() {
    return this.sheet._get(this.r, this.c);
  }
  setValues(vals) {
    for (let i = 0; i < vals.length; i++) {
      for (let j = 0; j < vals[i].length; j++) {
        this.sheet._write(this.r + i, this.c + j, vals[i][j]);
      }
    }
    return this;
  }
  setValue(val) {
    this.sheet._write(this.r, this.c, val);
    return this;
  }
  setNumberFormat(fmt) {
    for (let i = 0; i < this.nr; i++) {
      for (let j = 0; j < this.nc; j++) {
        this.sheet.formats[`${this.r + i}:${this.c + j}`] = fmt;
      }
    }
    return this;
  }
  clearContent() {
    for (let i = 0; i < this.nr; i++) {
      for (let j = 0; j < this.nc; j++) {
        this.sheet._set(this.r + i, this.c + j, '');
      }
    }
    return this;
  }
  clearDataValidations() { return this; }
  setDataValidation() { return this; }
}

class MockSheet {
  constructor(name) {
    this.name = name;
    this.grid = [];
    this.formats = {};
    this.autoConvert = false; // enabled after seeding, like a real sheet receiving script writes
  }
  getName() { return this.name; }
  getMaxRows() { return 1000; }
  getMaxColumns() { return 30; }
  // Mimics Google Sheets: a script-written string that looks like a date/time becomes a Date
  // unless the cell is formatted as plain text ('@'). Time-only values land on 1899-12-30.
  _write(r, c, val) {
    if (this.autoConvert && typeof val === 'string' && this.formats[`${r}:${c}`] !== '@') {
      let m = val.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{1,2}):(\d{2}))?$/);
      if (m) {
        val = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0))); // spreadsheet TZ = GMT (common after .xlsx import)
      } else if ((m = val.match(/^(\d{1,2}):(\d{2})$/))) {
        val = new Date(Date.UTC(1899, 11, 30, +m[1], +m[2]));
      }
    }
    this._set(r, c, val);
  }
  _get(r, c) {
    const row = this.grid[r - 1];
    if (!row) return '';
    const v = row[c - 1];
    return v === undefined || v === null ? '' : v;
  }
  _set(r, c, val) {
    while (this.grid.length < r) this.grid.push([]);
    const row = this.grid[r - 1];
    while (row.length < c) row.push('');
    row[c - 1] = val;
  }
  getLastRow() {
    for (let i = this.grid.length - 1; i >= 0; i--) {
      if (this.grid[i] && this.grid[i].some((v) => v !== '' && v !== null && v !== undefined)) {
        return i + 1;
      }
    }
    return 0;
  }
  getRange(a1OrRow, c, nr, nc) {
    if (typeof a1OrRow === 'string') {
      const m = a1OrRow.match(/^([A-Z]+)(\d+)$/i);
      if (!m) throw new Error('Unsupported A1: ' + a1OrRow);
      const col = m[1].toUpperCase().split('').reduce((acc, ch) => acc * 26 + ch.charCodeAt(0) - 64, 0);
      return new MockRange(this, Number(m[2]), col, 1, 1);
    }
    return new MockRange(this, a1OrRow, c, nr || 1, nc || 1);
  }
  appendRow(arr) {
    const nextR = this.getLastRow() + 1;
    for (let j = 0; j < arr.length; j++) {
      this._write(nextR, j + 1, arr[j]);
    }
  }
}

class MockSpreadsheet {
  constructor() {
    this.sheets = {};
    this.toasts = [];
    const names = [
      'Start_Here', 'My_Pending_Tasks', 'Manager_Dashboard', 'Manager_Review',
      'Task_Master', 'Task_Tracker', 'Completion_Log', 'Alert_Log', 'Config', 'Test_Cases',
    ];
    names.forEach((n) => { this.sheets[n] = new MockSheet(n); });

    // Seed headers & defaults matching build_workbook.py
    this.sheets.My_Pending_Tasks.getRange('B4').setValue('ALL');
    this.sheets.My_Pending_Tasks.getRange('D4').setValue('OPEN_ONLY');
    this.sheets.My_Pending_Tasks.getRange(6, 1, 1, 13).setValues([[
      'Cycle_Key', 'Task_ID', 'Task_Name', 'Assigned_To', 'Frequency', 'Due_Date', 'Due_Time',
      'Status', 'Proof_Required', 'Ticket_ID_Or_Proof', 'Mark_Done', 'Notes', 'Feedback',
    ]]);
    this.sheets.Manager_Review.getRange(4, 1, 1, 13).setValues([[
      'Cycle_Key', 'Task_ID', 'Task_Name', 'Assigned_To', 'Due_DateTime', 'Task_Status',
      'L1_Alert_Sent_At', 'Ack_SLA_Due_At', 'Ack_Status', 'Acknowledge', 'Manager_Note',
      'Ack_By_And_At', 'L2_Escalation_Status',
    ]]);
    this.sheets.Task_Master.getRange(1, 1, 1, 20).setValues([[
      'Task_ID', 'Task_Name', 'Category', 'Assigned_To', 'Employee_Email', 'Manager_Name',
      'Manager_Email', 'Freq_Days', 'Work_Days_Only', 'Anchor_Mode', 'Due_Time', 'Proof_Type',
      'L1_Delay_Hrs', 'Ack_SLA_Hrs', 'L2_After_L1_Hrs', 'Active', 'Cycle_No', 'Last_Completed_At',
      'Next_Due_Date', 'Portal_Or_Channel_Ref',
    ]]);
    this.sheets.Task_Tracker.getRange(1, 1, 1, 24).setValues([[
      'Cycle_Key', 'Task_ID', 'Cycle_No', 'Task_Name', 'Assigned_To', 'Employee_Email', 'Freq_Days',
      'Due_Date', 'Due_Time', 'Status', 'Proof_Type', 'Ticket_ID_Or_Proof', 'Completed_By',
      'Completed_At', 'On_Time', 'Completion_Notes', 'L1_Alert_Sent_At', 'Mgr_Ack_Status',
      'Mgr_Ack_By', 'Mgr_Ack_At', 'L2_Escalated_At', 'Escalation_Reason', 'Next_Cycle_Key', 'Created_At',
    ]]);
    this.sheets.Completion_Log.getRange(1, 1, 1, 12).setValues([[
      'Log_ID', 'Cycle_Key', 'Task_ID', 'Cycle_No', 'Task_Name', 'Completed_By', 'Completed_At',
      'Proof_Type', 'Ticket_ID_Or_Proof', 'Source_Channel', 'On_Time', 'Notes',
    ]]);
    this.sheets.Alert_Log.getRange(1, 1, 1, 13).setValues([[
      'Dedup_Key', 'Cycle_Key', 'Task_ID', 'Task_Name', 'Assigned_To', 'Alert_Stage',
      'Recipient_Email', 'Sent_At', 'Delivery_Mode', 'Subject', 'Escalation_Reason',
      'Ack_Token', 'Message_Summary',
    ]]);
    this.sheets.Test_Cases.getRange(4, 1, 1, 8).setValues([[
      'Test_ID', 'Requirement_Name', 'Scenario_Tested', 'Expected_Outcome',
      'Actual_Result', 'Evidence_Keys', 'Status', 'Last_Run_At',
    ]]);
    this.sheets.Config.getRange(1, 1, 1, 6).setValues([['Setting_Key', 'Value', 'Description', '', 'Holiday_Date', 'Holiday_Name']]);
    const cfgRows = [
      ['TIMEZONE', 'Asia/Kolkata', '', '', '2026-12-25', 'Christmas Day'],
      ['COMPANY_NAME', 'Allo Innoware', '', '', '2027-01-01', 'New Year'],
      ['SYSTEM_MANAGER_NAME', 'Operations Manager', '', '', '', ''],
      ['SYSTEM_MANAGER_EMAIL', 'manager.demo@allo-example.com', '', '', '', ''],
      ['LEADERSHIP_EMAIL', 'leadership.demo@allo-example.com', '', '', '', ''],
      ['WORK_DAYS', 'MON,TUE,WED,THU,FRI,SAT', '', '', '', ''],
      ['WORK_START_HOUR', '09:30', '', '', '', ''],
      ['WORK_END_HOUR', '18:30', '', '', '', ''],
      ['PRE_DUE_REMINDER_ENABLED', 'TRUE', '', '', '', ''],
      ['PRE_DUE_REMINDER_HOURS', '1', '', '', '', ''],
      ['EMAIL_DELIVERY_MODE', 'DIGEST', '', '', '', ''],
      ['DRY_RUN_EMAIL', 'TRUE', '', '', '', ''],
      ['OVERRIDE_RECIPIENT_EMAIL', '', '', '', '', ''],
      ['SIMULATION_NOW', '2026-12-19 09:45', '', '', '', ''],
      ['TICKET_ID_REGEX', '^[A-Za-z0-9][A-Za-z0-9-_/#]{2,31}$', '', '', '', ''],
      ['L2_REPEAT_REMINDER_HOURS', '0', '', '', '', ''],
      ['WEB_APP_URL', 'https://script.google.com/macros/s/DEMO/exec', '', '', '', ''],
      ['AUTO_SYNC_WORKSPACE', 'TRUE', '', '', '', ''],
      ['KEEP_RECENT_COMPLETED_DAYS', '2', '', '', '', ''],
      ['WHATSAPP_WEBHOOK_SECRET', 'test-secret-123', '', '', '', ''],
    ];
    this.sheets.Config.getRange(2, 1, cfgRows.length, 6).setValues(cfgRows);
    Object.values(this.sheets).forEach((sh) => { sh.autoConvert = true; });
  }
  getSheetByName(n) { return this.sheets[n] || null; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/MOCK_ID/edit'; }
  toast(msg, title) { this.toasts.push({ title, msg }); }
}

function loadAppsScriptSandbox(ss) {
  const sentEmails = [];
  let lockDepth = 0;

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    RegExp,
    Number,
    String,
    Object,
    Array,
    Set,
    Error,
    encodeURIComponent,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      newDataValidation: () => ({ requireCheckbox: () => ({ build: () => ({}) }) }),
      getUi: () => ({ alert: () => {} }),
    },
    MailApp: {
      sendEmail: (obj) => { sentEmails.push(obj); },
      getRemainingDailyQuota: () => 100,
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => { lockDepth++; return true; },
        releaseLock: () => { lockDepth = Math.max(0, lockDepth - 1); },
      }),
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => 'evaluator@allo-example.com' }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      computeDigest: (_alg, str) => {
        const buf = crypto.createHash('sha256').update(str).digest();
        return Array.from(buf).map((b) => (b > 127 ? b - 256 : b));
      },
      // Fixed IST formatting matching Apps Script Utilities.formatDate
      formatDate: (date, _tz, _fmt) => {
        const shifted = new Date(date.getTime() + 330 * 60 * 1000);
        const pad = (n) => String(n).padStart(2, '0');
        return `${shifted.getUTCFullYear()}-${pad(shifted.getUTCMonth() + 1)}-${pad(shifted.getUTCDate())} ${pad(shifted.getUTCHours())}:${pad(shifted.getUTCMinutes())}:${pad(shifted.getUTCSeconds())}`;
      },
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
      createTemplateFromFile: () => {
        const tmpl = {
          evaluate: () => ({
            rendered: { ...tmpl },
            setTitle() { return this; },
            setXFrameOptionsMode() { return this; },
          }),
        };
        return tmpl;
      },
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({
        text: txt,
        setMimeType() { return this; },
      }),
    },
  };

  vm.createContext(sandbox);
  const files = [
    'Config.gs', 'Utils.gs', 'CoreEngine.gs', 'EscalationEngine.gs',
    'TriggersAndUI.gs', 'Notifications.gs', 'ScenarioPresets.gs', 'TestSuite.gs',
  ];
  files.forEach((f) => {
    const code = fs.readFileSync(path.join(GS_DIR, f), 'utf8');
    vm.runInContext(code, sandbox, { filename: f });
  });

  return { sandbox, sentEmails, getLockDepth: () => lockDepth };
}

function main() {
  console.log('=== Allo Innoware Apps Script Automated Verification ===\n');
  const ss = new MockSpreadsheet();
  const { sandbox, sentEmails, getLockDepth } = loadAppsScriptSandbox(ss);

  // 1. Run ALL 8 built-in assignment tests
  const suite = sandbox.runAllAssignmentTests_(ss);
  console.log(`Core Assignment Test Suite: ${suite.passed} / ${suite.total} PASSED`);
  suite.results.forEach((r) => {
    console.log(`  [${r.status}] ${r.id} — ${r.req}`);
    console.log(`         Actual: ${r.actual}`);
    console.log(`         Evidence: ${r.evidence}`);
  });
  assert.strictEqual(suite.passed, 8, 'All 8 assignment tests must PASS');
  assert.strictEqual(getLockDepth(), 0, 'Script lock must be cleanly released');

  // 2. Extra Edge-Case Tests
  console.log('\nExtra Edge-Case & Integration Tests:');

  // 2a. Invalid Ticket ID rejected + valid onEdit accepted
  sandbox.resetToMinimumScenario_(ss, '2026-12-19');
  const mpt = ss.getSheetByName('My_Pending_Tasks');
  const rowTSK2 = mpt.getRange(7, 1, 4, 1).getValues().findIndex((r) => String(r[0]).startsWith('TSK-002')) + 7;
  mpt.getRange(rowTSK2, 10).setValue('ok'); // invalid (<3 chars)
  sandbox.onEdit({
    source: ss,
    range: mpt.getRange(rowTSK2, 10),
    value: 'ok',
  });
  const feedbackBad = String(mpt.getRange(rowTSK2, 13).getValue());
  assert(feedbackBad.includes('Invalid Ticket ID'), 'Should reject weak Ticket ID "ok", got: ' + feedbackBad);
  console.log('  [PASS] Edge-1: Invalid Ticket ID ("ok") rejected cleanly with inline feedback.');

  // Valid Ticket ID via onEdit
  mpt.getRange(rowTSK2, 10).setValue('PORTAL-8842');
  sandbox.onEdit({
    source: ss,
    range: mpt.getRange(rowTSK2, 10),
    value: 'PORTAL-8842',
  });
  const trackerAfterEdit = sandbox.loadTrackerRows_(ss, 'Asia/Kolkata');
  const c1 = trackerAfterEdit.find((r) => r.cycleKey === 'TSK-002|C0001|2026-12-21');
  const c2 = trackerAfterEdit.find((r) => r.taskId === 'TSK-002' && r.status !== 'COMPLETED');
  assert.strictEqual(c1.status, 'COMPLETED');
  assert.strictEqual(c1.ticketOrProof, 'PORTAL-8842');
  assert.strictEqual(c2.dueDate, '2026-12-28');
  console.log('  [PASS] Edge-2: onEdit single-point valid Ticket ID ("PORTAL-8842") closes C0001 & spawns C0002 (2026-12-28).');

  // 2b. Holiday rolling check: TSK-003 (15-day) due 2026-12-28 + 15d = 2027-01-12;
  //     TSK-004 (30-day) due 2027-01-12 + 30d = 2027-02-11
  //     Daily task completing Thu 2026-12-24 skips Christmas Holiday (2026-12-25)!
  const cfg = sandbox.loadConfig(ss);
  const nextAfterXmasEve = sandbox.calculateNextDueDate_(
    { freqDays: 1, workingDaysOnly: true, anchorMode: 'SCHEDULE' },
    '2026-12-24', '2026-12-24', cfg
  );
  assert.strictEqual(nextAfterXmasEve, '2026-12-26', 'Daily task must skip Dec 25 holiday');
  const next30d = sandbox.calculateNextDueDate_(
    { freqDays: 30, workingDaysOnly: true, anchorMode: 'SCHEDULE' },
    '2027-01-12', '2027-01-12', cfg
  );
  assert.strictEqual(next30d, '2027-02-11', '30-day task must advance cleanly');
  console.log('  [PASS] Edge-3: Holiday skip (2026-12-24 -> 2026-12-26) & 30-day recurrence (2027-01-12 -> 2027-02-11) verified.');

  // 2c. Live email mode + Digest batching + 1-click doGet Ack endpoint
  sandbox.resetToMinimumScenario_(ss, '2026-12-19');
  sandbox.setConfigValue_(ss, 'DRY_RUN_EMAIL', 'FALSE');
  const liveCfg = sandbox.loadConfig(ss);
  const sweepLive = sandbox.runEscalationSweep_(ss, { cfg: liveCfg, now: sandbox.parseLocalDateTime_('2026-12-19 12:15', 'Asia/Kolkata') });
  assert.strictEqual(sweepLive.l1Sent, 1);
  assert.strictEqual(sentEmails.length, 1, 'Exactly 1 live Gmail email should be dispatched');
  assert(sentEmails[0].htmlBody.includes('action=ack&amp;token='), 'L1 email must include 1-click Ack button');

  // Extract Ack token from Alert_Log and invoke doGet()
  const al = ss.getSheetByName('Alert_Log');
  const token = al.getRange(2, 12).getValue();
  assert(token, 'Alert_Log must store Ack_Token');
  const ackPage = sandbox.doGet({ parameter: { action: 'ack', token } });
  assert.strictEqual(ackPage.rendered.statusLabel, 'ACKNOWLEDGED');
  // Re-clicking same email link must be idempotent
  const ackPageDup = sandbox.doGet({ parameter: { action: 'ack', token } });
  assert.strictEqual(ackPageDup.rendered.statusLabel, 'ALREADY ACKNOWLEDGED');
  console.log('  [PASS] Edge-4: Live Gmail digest email sent + 1-click doGet Ack verified + duplicate link click safe.');

  // 2d. doPost WhatsApp Webhook auto-closing Daily Task
  const postRes = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        secret: 'test-secret-123',
        employeeEmail: 'employee.a@allo-example.com',
        proof: 'https://chat.whatsapp.com/ops-msg-123',
        notes: 'Sent morning update via WA bot',
      }),
    },
  });
  const parsedPost = JSON.parse(postRes.text);
  assert.strictEqual(parsedPost.ok, true);
  assert.strictEqual(parsedPost.proofStored, 'https://chat.whatsapp.com/ops-msg-123');
  console.log('  [PASS] Edge-5: WhatsApp webhook doPost() closed Daily task with WA message link.');

  // 2e. Verify Manager_Review inline acknowledgement checkbox via onEdit
  const mr = ss.getSheetByName('Manager_Review');
  // Advance another cycle to get an unacked L1 alert in Manager_Review
  sandbox.runEscalationSweep_(ss, { cfg: liveCfg, now: sandbox.parseLocalDateTime_('2026-12-21 12:15', 'Asia/Kolkata') });
  const mrLast = mr.getLastRow();
  let unackedRow = -1;
  for (let r = 5; r <= mrLast; r++) {
    if (mr.getRange(r, 9).getValue() === 'PENDING_ACK') {
      unackedRow = r;
      break;
    }
  }
  assert(unackedRow >= 5, 'Should find a PENDING_ACK row in Manager_Review');
  mr.getRange(unackedRow, 11).setValue('Spoke with Employee A');
  mr.getRange(unackedRow, 10).setValue(true);
  sandbox.onEdit({ source: ss, range: mr.getRange(unackedRow, 10), value: 'TRUE' });
  assert.strictEqual(mr.getRange(unackedRow, 9).getValue(), 'ACKNOWLEDGED');
  console.log('  [PASS] Edge-6: Manager_Review inline checkbox onEdit() sets ACKNOWLEDGED + stamps actor/time.');

  // 2f. Notification layer: morning digest, overdue nudge, resolution notice, EOD summary, weekly scorecard
  sandbox.resetToMinimumScenario_(ss, '2026-12-19');
  sandbox.setConfigValue_(ss, 'DRY_RUN_EMAIL', 'FALSE');
  const nCfg = sandbox.loadConfig(ss);
  const at = (s) => sandbox.parseLocalDateTime_(s, 'Asia/Kolkata');
  const mailsBefore = sentEmails.length;

  sandbox.runEscalationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 12:15') }); // L1 for TSK-001
  const n1 = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 12:15') });
  assert.strictEqual(n1.morningDigests, 2, 'Employees A (due today) & B (due in 2 days) get a morning digest');
  assert.strictEqual(n1.overdueNudges, 1, 'Employee A is told the manager was alerted');
  assert.strictEqual(n1.resolutionNotices + n1.eodSummaries + n1.weeklyReports, 0);
  const nudgeMail = sentEmails.slice(mailsBefore).find((m) => m.subject.includes('Overdue: Daily Operations Update'));
  assert(nudgeMail && nudgeMail.to === 'employee.a@allo-example.com', 'Nudge goes to the employee');
  const n1b = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 12:45') });
  assert.strictEqual(n1b.emailsDispatched, 0, 'Re-run must not resend digest or nudge');
  console.log('  [PASS] Edge-7: Morning digest (2 employees) + employee overdue nudge sent once; re-run sends 0.');

  sandbox.runEscalationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 15:30') }); // L2 for TSK-001
  const daily = sandbox.loadTrackerRows_(ss, 'Asia/Kolkata').find((r) => r.taskId === 'TSK-001' && r.status !== 'COMPLETED');
  assert.strictEqual(daily.status, 'ESCALATED');
  sandbox.completeCycle_(ss, daily.cycleKey, '', { markDoneChecked: true, now: at('2026-12-19 15:45'), cfg: nCfg, completedBy: 'Employee A' });
  const n2 = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 15:50') });
  assert.strictEqual(n2.resolutionNotices, 1);
  const resolvedMail = sentEmails.find((m) => m.subject.includes('Resolved: Daily Operations Update'));
  assert(resolvedMail.to.includes('manager.demo@allo-example.com') && resolvedMail.to.includes('leadership.demo@allo-example.com'),
    'Escalated task resolution goes to manager AND leadership, got: ' + resolvedMail.to);
  assert(resolvedMail.htmlBody.includes('4.8 working hour'), 'Resolution notice states lateness (11:00 -> 15:45 = 4.75 working hrs)');
  assert.strictEqual(sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 16:00') }).resolutionNotices, 0);
  console.log('  [PASS] Edge-8: Closed-loop resolution notice → manager + leadership (was escalated), with lateness; sent once.');

  const n3 = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 18:05') });
  assert.strictEqual(n3.eodSummaries, 1);
  assert.strictEqual(sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-19 18:20') }).eodSummaries, 0);
  const eodMail = sentEmails.find((m) => m.subject.includes('End-of-day team summary'));
  assert(eodMail.htmlBody.includes('Employee A') && eodMail.htmlBody.includes('On-time'));
  console.log('  [PASS] Edge-9: Manager end-of-day scorecard sent once after 18:00 (re-run sends 0).');

  const n4 = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-21 10:00') }); // Monday
  assert.strictEqual(n4.weeklyReports, 1, 'Weekly leadership scorecard on first working day of week');
  const weeklyMail = sentEmails.find((m) => m.subject.includes('Weekly recurring-task scorecard'));
  assert.strictEqual(weeklyMail.to, 'leadership.demo@allo-example.com');
  const n4b = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-22 10:00') }); // Tuesday
  assert.strictEqual(n4b.weeklyReports, 0, 'No weekly report on Tuesday');
  const n4c = sandbox.runNotificationSweep_(ss, { cfg: nCfg, now: at('2026-12-20 10:00') }); // Sunday (non-working)
  assert.strictEqual(n4c.emailsDispatched, 0, 'Nothing sent on a non-working Sunday');
  console.log('  [PASS] Edge-10: Weekly leadership scorecard on Monday only; nothing sent on Sunday.');

  // 2g. Verify ALL_IN_ONE_Code.gs parses cleanly with zero syntax errors
  const bundleCode = fs.readFileSync(path.join(GS_DIR, 'ALL_IN_ONE_Code.gs'), 'utf8');
  new vm.Script(bundleCode, { filename: 'ALL_IN_ONE_Code.gs' });
  assert(bundleCode.includes('function runNotificationSweep_'), 'Bundle must include Notifications.gs');
  console.log('  [PASS] Edge-11: ALL_IN_ONE_Code.gs syntax check passed (includes Notifications.gs).');

  console.log('\n🎉 ALL 8 ASSIGNMENT TESTS + 11 EDGE-CASE TESTS PASSED (19 / 19)!');
}

main();
