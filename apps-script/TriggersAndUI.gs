/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * TriggersAndUI.gs — Custom Menu, single-point onEdit handler, 1-click Web App ack endpoint,
 * optional WhatsApp webhook receiver, Google Form daily check-in builder, and trigger installer.
 */

function onOpen() {
  try { ensurePlainTextColumns_(SpreadsheetApp.getActiveSpreadsheet()); } catch (e) { /* formatting is best-effort */ }
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Allo Task Ops')
    .addItem('🔄 Sync Employee & Manager Views', 'menuSyncViews')
    .addItem('⚡ Run Automation & Escalation Sweep Now', 'menuRunSweepNow')
    .addItem('➕ Ensure Open Cycles (No Duplicates)', 'menuEnsureCycles')
    .addSeparator()
    .addItem('🧪 Run All 8 Verification Tests (Updates Test_Cases)', 'menuRunAllTests')
    .addItem('🔁 Reset Minimum Demo Scenario (Section 3)', 'menuResetDemoScenario')
    .addSeparator()
    .addItem('🚀 Go Live Setup (emails, real clock, trigger)', 'menuGoLiveSetup')
    .addItem('⏱ Install Automatic Trigger (Every 15 min)', 'installProjectTriggers')
    .addItem('📧 Send Test Email to Me', 'menuSendTestEmail')
    .addItem('📨 Run Notification Emails Now (digest / nudge / resolved / EOD / weekly)', 'menuRunNotificationsNow')
    .addItem('📝 Create Daily Check-In Google Form (Optional)', 'createDailyCheckInForm')
    .addItem('ℹ️ Show System Status / Clock', 'menuShowStatus')
    .addToUi();
}

/**
 * Installable onEdit trigger (recommended) OR simple onEdit handler.
 * Handles single-point edits in:
 *   1. My_Pending_Tasks (filter change, Ticket ID entry, Mark Done checkbox)
 *   2. Manager_Review (Acknowledge checkbox)
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const sheetName = sh.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();
  const ss = e.source || SpreadsheetApp.getActiveSpreadsheet();

  // ---- 1. Employee Operating Sheet: My_Pending_Tasks ----
  if (sheetName === SHEETS.MY_PENDING_TASKS) {
    // Filter controls changed (B4 or D4)
    if (row === 4 && (col === 2 || col === 4)) {
      syncMyPendingTasks_(ss);
      return;
    }

    if (row < COLS.MPT.START_ROW) return;
    if (col !== COLS.MPT.TICKET_OR_PROOF && col !== COLS.MPT.MARK_DONE && col !== COLS.MPT.NOTES) return;

    const cfg = loadConfig(ss);
    const rowVals = sh.getRange(row, 1, 1, COLS.MPT.TOTAL).getValues()[0];
    const cycleKey = String(rowVals[COLS.MPT.CYCLE_KEY - 1] || '').trim();
    if (!cycleKey) return;

    const proofVal = String(rowVals[COLS.MPT.TICKET_OR_PROOF - 1] || '').trim();
    const markDone = toBool_(rowVals[COLS.MPT.MARK_DONE - 1]);
    const notes = String(rowVals[COLS.MPT.NOTES - 1] || '').trim();

    // If user only typed a note without proof/checkbox, do not try to close yet
    if (col === COLS.MPT.NOTES && !proofVal && !markDone) return;
    if (!proofVal && !markDone) return;

    const res = completeCycle_(ss, cycleKey, proofVal, {
      markDoneChecked: markDone,
      notes: notes,
      completedBy: getActiveActorEmail_(String(rowVals[COLS.MPT.ASSIGNED_TO - 1] || '')),
      sourceChannel: 'SHEET_INLINE',
      cfg: cfg,
    });

    if (!res.ok) {
      sh.getRange(row, COLS.MPT.FEEDBACK).setValue('⚠️ ' + res.error);
      if (col === COLS.MPT.MARK_DONE && markDone) {
        sh.getRange(row, COLS.MPT.MARK_DONE).setValue(false);
      }
      if (ss.toast) ss.toast(res.error, 'Validation Required', 6);
    } else {
      if (ss.toast) ss.toast(res.message, 'Cycle Updated', 5);
    }
    return;
  }

  // ---- 2. Manager Acknowledgement Queue: Manager_Review ----
  if (sheetName === SHEETS.MANAGER_REVIEW) {
    if (row < COLS.MR.START_ROW) return;
    if (col !== COLS.MR.ACKNOWLEDGE) return;

    const checked = e.value !== undefined ? toBool_(e.value) : toBool_(e.range.getValue());
    if (!checked) return;

    const rowVals = sh.getRange(row, 1, 1, COLS.MR.TOTAL).getValues()[0];
    const cycleKey = String(rowVals[COLS.MR.CYCLE_KEY - 1] || '').trim();
    const note = String(rowVals[COLS.MR.MANAGER_NOTE - 1] || '').trim();
    if (!cycleKey) return;

    const cfg = loadConfig(ss);
    const res = acknowledgeCycle_(ss, cycleKey, getActiveActorEmail_(cfg.SYSTEM_MANAGER_NAME), note, 'SHEET_INLINE', { cfg: cfg });
    if (ss.toast) ss.toast(res.ok ? res.message : ('Error: ' + res.error), 'Manager Review', 5);
  }
}

/**
 * Web App GET endpoint — powers 1-click "Acknowledge" button inside Manager Alert emails!
 * URL: <WEB_APP_URL>?action=ack&token=<Ack_Token>
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || '').toLowerCase();
  const token = String(params.token || '').trim();

  if (action !== 'ack' || !token) {
    return renderAckPage_('info', 'READY', 'Manager Ack Endpoint Online', 'Use the Acknowledge link inside an L1 Manager Alert email to record your review.', []);
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const alertRec = findAlertByAckToken_(ss, token);
    if (!alertRec) {
      return renderAckPage_('err', 'INVALID TOKEN', 'Link Not Recognized', 'This acknowledgement token was not found in Alert_Log.', []);
    }

    const res = acknowledgeCycle_(ss, alertRec.cycleKey, alertRec.recipientEmail || 'manager-email-link', 'Acknowledged via 1-click email link', 'EMAIL_1CLICK_LINK');
    const details = [
      { label: 'Task', value: alertRec.taskName },
      { label: 'Owner', value: alertRec.assignedTo },
      { label: 'Cycle Key', value: alertRec.cycleKey },
      { label: 'Acknowledged By', value: res.ackBy || '' },
      { label: 'Timestamp (IST)', value: res.ackAt || '' },
    ];
    return renderAckPage_(
      'ok',
      res.duplicate ? 'ALREADY ACKNOWLEDGED' : 'ACKNOWLEDGED',
      res.duplicate ? 'Already Recorded' : 'Manager Review Recorded',
      res.duplicate ? 'No duplicate action taken — this review was already logged.' : 'Thank you. Your acknowledgement is now recorded in Google Sheets and suppresses no-ack escalation.',
      details
    );
  } catch (err) {
    return renderAckPage_('err', 'ERROR', 'Could Not Record Acknowledgement', String(err), []);
  }
}

function renderAckPage_(badgeClass, statusLabel, headline, message, details) {
  const t = HtmlService.createTemplateFromFile('AckPage');
  t.badgeClass = badgeClass;
  t.statusLabel = statusLabel;
  t.headline = headline;
  t.message = message;
  t.details = details || [];
  return t.evaluate().setTitle('Allo Innoware — Manager Acknowledgement').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Optional Webhook POST endpoint for WhatsApp Business API / Slack / Zapier / n8n / Make.
 * Lets Employee A reply "#DONE" in WhatsApp to auto-close today's Daily task with ZERO sheet visits!
 *
 * Expected JSON payload:
 * { "secret": "...", "employeeEmail": "emp.a@allo-example.com", "proof": "https://wa.me/...", "notes": "Sent EOD update" }
 */
function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadConfig(ss);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (cfg.WHATSAPP_WEBHOOK_SECRET && cfg.WHATSAPP_WEBHOOK_SECRET !== 'CHANGE_ME_SECRET' && body.secret !== cfg.WHATSAPP_WEBHOOK_SECRET) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unauthorized secret' })).setMimeType(ContentService.MimeType.JSON);
    }

    const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
    const empEmail = String(body.employeeEmail || '').trim().toLowerCase();
    const empName = String(body.employeeName || '').trim().toLowerCase();
    const openDaily = tracker.find(function (r) {
      if (r.status === STATUS.COMPLETED) return false;
      if (body.cycleKey) return r.cycleKey === body.cycleKey;
      const ownerMatch = (empEmail && r.employeeEmail.toLowerCase() === empEmail) || (empName && r.assignedTo.toLowerCase() === empName);
      return ownerMatch && r.proofType === PROOF_TYPE.CHECKBOX_OR_LINK;
    });

    if (!openDaily) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'No matching open daily task found.' })).setMimeType(ContentService.MimeType.JSON);
    }

    const res = completeCycle_(ss, openDaily.cycleKey, body.proof || 'WHATSAPP_WEBHOOK_CONFIRMED', {
      markDoneChecked: true,
      notes: body.notes || 'Auto-logged from WhatsApp webhook',
      completedBy: body.employeeEmail || openDaily.assignedTo,
      sourceChannel: 'WEBHOOK_WHATSAPP',
      cfg: cfg,
    });
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Optional Zero-Sheet-Visit Method for Daily Tasks (Test 3 Upgrade):
 * Creates a mobile-friendly Google Form whose submission directly closes today's open cycle!
 */
function createDailyCheckInForm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig(ss);
  const form = FormApp.create(cfg.COMPANY_NAME + ' — Daily Operations Check-In');
  form.setDescription('Quick 2-tap confirmation after sharing your daily update in the WhatsApp Operations Group. Auto-updates the Google Sheet tracker.');

  form.addListItem()
    .setTitle('Task')
    .setChoiceValues(['Daily Operations Update (TSK-001)'])
    .setRequired(true);
  form.addMultipleChoiceItem()
    .setTitle('Did you share today\'s update in the WhatsApp group?')
    .setChoiceValues(['Yes — Shared on WhatsApp'])
    .setRequired(true);
  form.addTextItem()
    .setTitle('WhatsApp Message Link or Short Summary (Optional)')
    .setRequired(false);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  ScriptApp.newTrigger('onDailyFormSubmit')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  SpreadsheetApp.getUi().alert(
    'Daily Check-In Form Created!\n\n' +
    'Pin this link in your WhatsApp Ops Group description:\n' + form.getPublishedUrl() + '\n\n' +
    'Edit Form URL:\n' + form.getEditUrl()
  );
}

function onDailyFormSubmit(e) {
  if (!e || !e.values) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig(ss);
  const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
  const proofNote = String(e.values[3] || '').trim() || 'GOOGLE_FORM_WA_CONFIRMED';

  const openDaily = tracker.find(function (r) {
    return r.taskId === 'TSK-001' && r.status !== STATUS.COMPLETED;
  });
  if (!openDaily) return;

  completeCycle_(ss, openDaily.cycleKey, proofNote, {
    markDoneChecked: true,
    notes: 'Submitted via 2-tap Daily Google Form',
    completedBy: getActiveActorEmail_(openDaily.assignedTo),
    sourceChannel: 'GOOGLE_FORM',
    cfg: cfg,
  });
}

/**
 * Installs time-driven trigger (every 30 mins) idempotently (clears old duplicates first).
 */
function installProjectTriggers() {
  installTriggersSilently_();
  SpreadsheetApp.getUi().alert('✅ Trigger installed: scheduledEscalationSweep runs every 15 minutes (escalations + notification emails; idempotent, no duplicates).');
}

/** Removes any old sweep triggers and installs exactly one 15-minute trigger. */
function installTriggersSilently_() {
  ensurePlainTextColumns_(SpreadsheetApp.getActiveSpreadsheet());
  const existing = ScriptApp.getProjectTriggers();
  for (let i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === 'scheduledEscalationSweep') {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }
  ScriptApp.newTrigger('scheduledEscalationSweep')
    .timeBased()
    .everyMinutes(15)
    .create();
}

function scheduledEscalationSweep() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const esc = runEscalationSweep_(ss);
  const notif = runNotificationSweep_(ss);
  return { escalation: esc, notifications: notif };
}

// ---- Menu Action Wrappers ----
function menuSyncViews() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig(ss);
  const r1 = syncMyPendingTasks_(ss, cfg);
  const r2 = syncManagerReview_(ss, cfg);
  ss.toast('Synced ' + r1.rowsDisplayed + ' employee rows & ' + r2.reviewRows + ' manager review rows.', 'Views Updated', 4);
}

function menuEnsureCycles() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = ensureOpenCycles_(ss);
  syncMyPendingTasks_(ss);
  ss.toast('Created ' + res.created + ' new open cycle(s). (Existing open cycles untouched.)', 'Cycles Checked', 4);
}

function menuRunSweepNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = runEscalationSweep_(ss);
  const n = runNotificationSweep_(ss);
  ss.toast(
    'Now: ' + res.now + ' | L1: ' + res.l1Sent + ' | L2: ' + res.l2Sent +
    ' | Dup Skipped: ' + res.skippedDuplicates +
    ' | Notices: ' + (n.morningDigests + n.overdueNudges + n.resolutionNotices + n.eodSummaries + n.weeklyReports) +
    (res.dryRun ? ' (DRY RUN)' : ''),
    'Escalation Sweep Done',
    6
  );
}

function menuShowStatus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig(ss);
  const nowStr = formatDateTimeValue_(getEffectiveNow_(cfg), cfg.TIMEZONE);
  SpreadsheetApp.getUi().alert(
    'Allo Innoware Task Ops Status\n\n' +
    'Effective Clock (IST): ' + nowStr + '\n' +
    'Simulation Mode: ' + (cfg.SIMULATION_NOW ? 'ON (' + cfg.SIMULATION_NOW + ')' : 'OFF (Live Clock)') + '\n' +
    'Dry-Run Email: ' + (cfg.dryRun ? 'TRUE (Logging only)' : 'FALSE (Live Gmail)') + '\n' +
    'Email Delivery Mode: ' + cfg.EMAIL_DELIVERY_MODE + '\n' +
    'Override Recipient: ' + (cfg.OVERRIDE_RECIPIENT_EMAIL || '(none)') + '\n' +
    'Work Days: ' + cfg.WORK_DAYS + ' (' + cfg.WORK_START_HOUR + '–' + cfg.WORK_END_HOUR + ' IST)'
  );
}
