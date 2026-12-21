/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * Notifications.gs — Extra email layer on top of the L1/L2 escalation engine:
 *
 *   1. EMPLOYEE_MORNING_DIGEST  — each working morning, every employee gets ONE email listing
 *                                 what is due today / overdue / coming up (with a link to the sheet).
 *   2. EMPLOYEE_OVERDUE_NUDGE   — when the manager is alerted (L1), the employee is told too,
 *                                 so nobody is surprised by an escalation.
 *   3. RESOLUTION_NOTICE        — closed loop: once an alerted/escalated task is completed, the
 *                                 manager (and leadership, if L2 fired) get a "resolved" email
 *                                 with who/when/ticket and how late it was.
 *   4. MANAGER_EOD_SUMMARY      — end of each working day: team scorecard for the manager.
 *   5. LEADERSHIP_WEEKLY        — first working day of the week: on-time %, escalations, ack rate.
 *
 * Every email is keyed in Alert_Log (Dedup_Key) so re-running the sweep never re-sends anything.
 * Runs from the same time-driven trigger as the escalation sweep (scheduledEscalationSweep).
 */

const NOTIFY_STAGE = {
  MORNING_DIGEST: 'EMPLOYEE_MORNING_DIGEST',
  OVERDUE_NUDGE: 'EMPLOYEE_OVERDUE_NUDGE',
  RESOLVED: 'RESOLUTION_NOTICE',
  MGR_EOD: 'MANAGER_EOD_SUMMARY',
  WEEKLY: 'LEADERSHIP_WEEKLY',
  TEST: 'TEST_EMAIL',
};

/**
 * Main notification sweep. Safe to run any number of times (fully deduplicated).
 * @return {Object} summary counts per notification type
 */
function runNotificationSweep_(ss, options) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  options = options || {};

  return withScriptLock_(function () {
    const cfg = options.cfg || loadConfig(ss);
    const now = options.now || getEffectiveNow_(cfg);
    const nowStr = formatDateTimeValue_(now, cfg.TIMEZONE);
    const todayStr = formatDateStr_(now, cfg.TIMEZONE);
    const nowParts = getDateParts_(now, cfg.TIMEZONE);
    const nowMins = nowParts.hh * 60 + nowParts.mm;
    const isWorkDay = isWorkingDateStr_(todayStr, cfg);

    const tm = loadTaskMasterMap_(ss);
    const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
    const alSheet = getSheetOrThrow_(ss, SHEETS.ALERT_LOG);
    const sent = getExistingAlertKeys_(ss);
    const sheetUrl = (ss.getUrl && ss.getUrl()) || '';
    const summary = { now: nowStr, morningDigests: 0, overdueNudges: 0, resolutionNotices: 0, eodSummaries: 0, weeklyReports: 0, emailsDispatched: 0, dryRun: cfg.dryRun };

    function send(to, subject, htmlInner, headerColor) {
      const html = wrapEmailHtml_(subject, htmlInner, headerColor, sheetUrl, nowStr, cfg);
      const text = htmlToText_(htmlInner) + (sheetUrl ? '\n\nOpen tracker: ' + sheetUrl : '');
      if (!cfg.dryRun && to && typeof MailApp !== 'undefined' && MailApp.sendEmail) {
        MailApp.sendEmail({ to: to, subject: subject, body: text, htmlBody: html });
      }
      summary.emailsDispatched++;
    }

    function log(dedupKey, r, stage, to, subject, summaryLine) {
      alSheet.appendRow([
        dedupKey, r ? r.cycleKey : '', r ? r.taskId : '', r ? r.taskName : '', r ? r.assignedTo : '',
        stage, to, nowStr, cfg.dryRun ? 'DRY_RUN_LOGGED' : 'SENT', subject, '', '', summaryLine,
      ]);
      sent.add(dedupKey);
    }

    const company = cfg.COMPANY_NAME || 'Allo Innoware';

    // ---- 1. Employee morning digest (once per employee per working day, after WORK_START) ----
    if (toBool_(cfg.MORNING_DIGEST_ENABLED) && isWorkDay && nowMins >= cfg.workStartMinutes) {
      const byEmp = {};
      tracker.forEach(function (r) {
        if (r.status === STATUS.COMPLETED) return;
        const email = r.employeeEmail || (tm.map[r.taskId] && tm.map[r.taskId].employeeEmail) || '';
        if (!email) return;
        const lookahead = addCalendarDays_(todayStr, Number(cfg.DIGEST_LOOKAHEAD_DAYS || 2), cfg.TIMEZONE);
        if (r.dueDate > lookahead) return;
        if (!byEmp[email]) byEmp[email] = { name: r.assignedTo, rows: [] };
        byEmp[email].rows.push(r);
      });
      Object.keys(byEmp).forEach(function (email) {
        const key = 'DIGEST|' + email.toLowerCase() + '|' + todayStr;
        if (sent.has(key)) return;
        const g = byEmp[email];
        g.rows.sort(function (a, b) { return (a.dueDate + a.dueTime).localeCompare(b.dueDate + b.dueTime); });
        const overdue = g.rows.filter(function (r) { return r.dueDate < todayStr || r.status === STATUS.OVERDUE || r.status === STATUS.ESCALATED; }).length;
        const subject = '[' + company + '] Good morning ' + g.name + ' — ' + g.rows.length + ' task(s) need you' + (overdue ? ' (' + overdue + ' overdue)' : '');
        const inner =
          '<p>Here is your recurring-task list for <b>' + escapeHtml_(todayStr) + '</b>. Update each one <b>once</b> in the <b>My_Pending_Tasks</b> tab (Ticket ID or Mark Done) — everything else updates automatically.</p>' +
          taskTableHtml_(g.rows, ['Task', 'Due (IST)', 'Status', 'What to enter']);
        const to = resolveRecipient_(email, cfg);
        send(to, subject, inner, '#1d4ed8');
        log(key, null, NOTIFY_STAGE.MORNING_DIGEST, to, subject, g.name + ': ' + g.rows.length + ' open, ' + overdue + ' overdue');
        summary.morningDigests++;
      });
    }

    // ---- 2. Employee overdue nudge (same moment the manager gets L1) ----
    tracker.forEach(function (r) {
      if (r.status === STATUS.COMPLETED || !r.l1SentAt) return;
      const key = buildDedupKey_(r.cycleKey, NOTIFY_STAGE.OVERDUE_NUDGE);
      if (sent.has(key)) return;
      const email = r.employeeEmail || (tm.map[r.taskId] && tm.map[r.taskId].employeeEmail) || '';
      if (!email) return;
      const subject = '[' + company + '] Overdue: ' + r.taskName + ' (due ' + r.dueDate + ' ' + r.dueTime + ') — your manager has been notified';
      const inner =
        '<p>Hi ' + escapeHtml_(r.assignedTo) + ', the task below passed its due time and your manager has been alerted. ' +
        'Please complete it and enter the <b>' + escapeHtml_(formatProofRequirement_(r.proofType)) + '</b> in <b>My_Pending_Tasks</b>. ' +
        'If it stays open, it will be escalated to leadership automatically.</p>' +
        taskTableHtml_([r], ['Task', 'Due (IST)', 'Status', 'What to enter']);
      const to = resolveRecipient_(email, cfg);
      send(to, subject, inner, '#b45309');
      log(key, r, NOTIFY_STAGE.OVERDUE_NUDGE, to, subject, 'Employee told: manager alerted at ' + r.l1SentAt);
      summary.overdueNudges++;
    });

    // ---- 3. Resolution notice (closed loop for every alerted cycle that got completed) ----
    tracker.forEach(function (r) {
      if (r.status !== STATUS.COMPLETED || !r.l1SentAt) return;
      const key = buildDedupKey_(r.cycleKey, NOTIFY_STAGE.RESOLVED);
      if (sent.has(key)) return;
      const task = tm.map[r.taskId];
      const mgrEmail = (task && task.managerEmail) || cfg.SYSTEM_MANAGER_EMAIL;
      const dueDt = combineDateAndTime_(r.dueDate, r.dueTime, cfg.TIMEZONE);
      const doneDt = parseLocalDateTime_(r.completedAt, cfg.TIMEZONE);
      const lateHrs = doneDt ? workingHoursBetween_(dueDt, doneDt, cfg) : 0;
      const escalated = !!r.l2EscalatedAt;
      const subject = '[' + company + '] Resolved: ' + r.taskName + ' (' + r.assignedTo + ')' + (escalated ? ' — previously escalated' : '');
      const inner =
        '<p>The task below, which had triggered ' + (escalated ? 'a <b>leadership escalation</b>' : 'a <b>manager alert</b>') + ', is now <b style="color:#166534;">COMPLETED</b>. No further action needed.</p>' +
        kvTableHtml_([
          ['Task / Cycle', r.taskName + ' · ' + r.cycleKey],
          ['Completed by', r.completedBy],
          ['Completed at (IST)', r.completedAt],
          ['Ticket ID / Proof', r.ticketOrProof],
          ['Was due', r.dueDate + ' ' + r.dueTime],
          ['Late by', lateHrs.toFixed(1) + ' working hour(s)'],
          ['Manager acknowledgement', r.mgrAckStatus + (r.mgrAckBy ? ' by ' + r.mgrAckBy + ' at ' + r.mgrAckAt : '')],
          ['Escalation', escalated ? (r.escalationReason + ' at ' + r.l2EscalatedAt) : 'Not escalated'],
        ]);
      const recipients = [resolveRecipient_(mgrEmail, cfg)];
      if (escalated) recipients.push(resolveRecipient_(cfg.LEADERSHIP_EMAIL, cfg));
      const to = dedupeList_(recipients).join(',');
      send(to, subject, inner, '#166534');
      log(key, r, NOTIFY_STAGE.RESOLVED, to, subject, 'Closed by ' + r.completedBy + ' · ' + r.ticketOrProof + ' · late ' + lateHrs.toFixed(1) + 'h');
      summary.resolutionNotices++;
    });

    // ---- 4. Manager end-of-day summary (once per working day, from EOD_SUMMARY_TIME) ----
    const eodMins = parseHHMMToMinutes_(cfg.EOD_SUMMARY_TIME, cfg.workEndMinutes - 30);
    if (toBool_(cfg.EOD_SUMMARY_ENABLED) && isWorkDay && nowMins >= eodMins) {
      const key = 'MGR_EOD|' + todayStr;
      if (!sent.has(key)) {
        const stats = computeTeamStats_(tracker, todayStr, todayStr, now, cfg);
        const subject = '[' + company + '] End-of-day team summary — ' + todayStr + ' · ' + stats.totals.openOverdue + ' overdue, ' + stats.totals.escalated + ' escalated';
        const inner =
          '<p>Daily snapshot of recurring-task compliance. Anything still open below rolls into tomorrow; escalation timers keep running in working hours only.</p>' +
          scorecardHtml_(stats, 'Done today') +
          (stats.openRows.length ? '<h3 style="font-size:14px;margin:18px 0 6px;">Still open</h3>' + taskTableHtml_(stats.openRows, ['Task', 'Owner', 'Due (IST)', 'Status']) : '<p style="color:#166534;"><b>Nothing open — clean day.</b></p>');
        const to = resolveRecipient_(cfg.SYSTEM_MANAGER_EMAIL, cfg);
        send(to, subject, inner, '#1b365d');
        log(key, null, NOTIFY_STAGE.MGR_EOD, to, subject, 'Open ' + stats.totals.open + ' · Overdue ' + stats.totals.openOverdue + ' · Done today ' + stats.totals.done);
        summary.eodSummaries++;
      }
    }

    // ---- 5. Leadership weekly scorecard (first working day of the ISO week) ----
    if (toBool_(cfg.WEEKLY_REPORT_ENABLED) && isWorkDay && nowMins >= cfg.workStartMinutes && isFirstWorkingDayOfWeek_(todayStr, cfg)) {
      const key = 'WEEKLY|' + todayStr;
      if (!sent.has(key)) {
        const fromStr = addCalendarDays_(todayStr, -7, cfg.TIMEZONE);
        const toStr = addCalendarDays_(todayStr, -1, cfg.TIMEZONE);
        const stats = computeTeamStats_(tracker, fromStr, toStr, now, cfg);
        const subject = '[' + company + '] Weekly recurring-task scorecard (' + fromStr + ' → ' + toStr + ') · On-time ' + stats.totals.onTimePct + '%';
        const inner =
          '<p>Last 7 days of recurring operations. This is the only routine email leadership receives — everything else reaches you only via L2 escalation.</p>' +
          scorecardHtml_(stats, 'Done (7d)') +
          kvTableHtml_([
            ['Manager alerts (L1) in period', String(stats.totals.l1)],
            ['Acknowledged by manager', stats.totals.acked + ' / ' + stats.totals.l1 + (stats.totals.l1 ? ' (' + Math.round(100 * stats.totals.acked / stats.totals.l1) + '%)' : '')],
            ['Leadership escalations (L2)', String(stats.totals.l2)],
          ]);
        const to = resolveRecipient_(cfg.LEADERSHIP_EMAIL, cfg);
        send(to, subject, inner, '#4c1d95');
        log(key, null, NOTIFY_STAGE.WEEKLY, to, subject, 'On-time ' + stats.totals.onTimePct + '% · L1 ' + stats.totals.l1 + ' · L2 ' + stats.totals.l2);
        summary.weeklyReports++;
      }
    }

    return summary;
  });
}

// ---------------------------------------------------------------------------------------------
// Stats helpers
// ---------------------------------------------------------------------------------------------

/**
 * Per-employee scorecard for cycles DUE (or completed) in [fromStr, toStr], plus current open items.
 */
function computeTeamStats_(tracker, fromStr, toStr, now, cfg) {
  const people = {};
  const openRows = [];
  const totals = { open: 0, openOverdue: 0, escalated: 0, done: 0, onTime: 0, late: 0, l1: 0, acked: 0, l2: 0, onTimePct: 100 };

  function p(name) {
    if (!people[name]) people[name] = { name: name, open: 0, overdue: 0, done: 0, onTime: 0, late: 0 };
    return people[name];
  }

  tracker.forEach(function (r) {
    const who = p(r.assignedTo || 'Unassigned');
    if (r.status !== STATUS.COMPLETED) {
      who.open++;
      totals.open++;
      if (r.status === STATUS.OVERDUE || r.status === STATUS.ESCALATED) { who.overdue++; totals.openOverdue++; }
      if (r.status === STATUS.ESCALATED) totals.escalated++;
      openRows.push(r);
    } else {
      const doneDate = String(r.completedAt || '').slice(0, 10);
      if (doneDate >= fromStr && doneDate <= toStr) {
        who.done++;
        totals.done++;
        if (r.onTime === 'YES') { who.onTime++; totals.onTime++; } else { who.late++; totals.late++; }
      }
    }
    const l1Date = String(r.l1SentAt || '').slice(0, 10);
    if (l1Date && l1Date >= fromStr && l1Date <= toStr) {
      totals.l1++;
      if (r.mgrAckStatus === ACK_STATUS.ACKNOWLEDGED) totals.acked++;
    }
    const l2Date = String(r.l2EscalatedAt || '').slice(0, 10);
    if (l2Date && l2Date >= fromStr && l2Date <= toStr) totals.l2++;
  });

  totals.onTimePct = totals.done ? Math.round(100 * totals.onTime / totals.done) : 100;
  openRows.sort(function (a, b) { return (a.dueDate + a.dueTime).localeCompare(b.dueDate + b.dueTime); });
  const list = Object.keys(people).sort().map(function (k) {
    const x = people[k];
    x.onTimePct = x.done ? Math.round(100 * x.onTime / x.done) : null;
    return x;
  });
  return { people: list, totals: totals, openRows: openRows };
}

/** Exact working hours elapsed between two instants (0 if end <= start), per Config work window. */
function workingHoursBetween_(start, end, cfg) {
  if (!start || !end || end.getTime() <= start.getTime()) return 0;
  const s = getDateParts_(start, cfg.TIMEZONE);
  const e = getDateParts_(end, cfg.TIMEZONE);
  const startDay = s.y + '-' + pad2_(s.m) + '-' + pad2_(s.d);
  const endDay = e.y + '-' + pad2_(e.m) + '-' + pad2_(e.d);
  let total = 0;
  let cur = startDay;
  for (let guard = 0; guard < 400 && cur <= endDay; guard++) {
    if (isWorkingDateStr_(cur, cfg)) {
      const from = Math.max(cfg.workStartMinutes, cur === startDay ? s.hh * 60 + s.mm : 0);
      const to = Math.min(cfg.workEndMinutes, cur === endDay ? e.hh * 60 + e.mm : 24 * 60);
      if (to > from) total += to - from;
    }
    cur = addCalendarDays_(cur, 1, cfg.TIMEZONE);
  }
  return Math.round(total / 15) / 4;
}

function isFirstWorkingDayOfWeek_(dateStr, cfg) {
  // Walk back to Monday of this week; the first working date from Monday onwards must equal dateStr.
  const d = parseLocalDateTime_(dateStr + ' 12:00', cfg.TIMEZONE);
  const dow = getDateParts_(d, cfg.TIMEZONE).dow; // 0=Sun
  const back = dow === 0 ? 6 : dow - 1;
  let cur = addCalendarDays_(dateStr, -back, cfg.TIMEZONE);
  for (let i = 0; i < 7; i++) {
    if (isWorkingDateStr_(cur, cfg)) return cur === dateStr;
    cur = addCalendarDays_(cur, 1, cfg.TIMEZONE);
  }
  return false;
}

function dedupeList_(arr) {
  const seen = {};
  return arr.filter(function (x) {
    const k = String(x || '').toLowerCase();
    if (!k || seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

// ---------------------------------------------------------------------------------------------
// HTML helpers
// ---------------------------------------------------------------------------------------------

function wrapEmailHtml_(title, innerHtml, headerColor, sheetUrl, nowStr, cfg) {
  return '<div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
    '<div style="background:' + (headerColor || '#1b365d') + ';color:#fff;padding:16px 20px;">' +
    '<h2 style="margin:0;font-size:16px;">' + escapeHtml_(title) + '</h2>' +
    '<p style="margin:4px 0 0;font-size:12px;opacity:0.9;">' + escapeHtml_(cfg.COMPANY_NAME || 'Allo Innoware') + ' · Recurring Task Ops · ' + escapeHtml_(nowStr) + ' IST</p>' +
    '</div><div style="padding:18px 20px;color:#1e293b;font-size:13px;">' + innerHtml +
    (sheetUrl ? '<p style="margin:16px 0 0;"><a href="' + escapeHtml_(sheetUrl) + '" style="color:#1d4ed8;font-weight:bold;">Open Google Sheet Tracker →</a></p>' : '') +
    '</div></div>';
}

function statusChip_(status) {
  const colors = { OVERDUE: '#b45309', ESCALATED: '#991b1b', DUE_TODAY: '#1d4ed8', PENDING: '#475569', COMPLETED: '#166534' };
  return '<span style="display:inline-block;padding:2px 8px;border-radius:10px;font-size:11px;color:#fff;background:' + (colors[status] || '#475569') + ';">' + escapeHtml_(status) + '</span>';
}

function taskTableHtml_(rows, columns) {
  const th = 'style="padding:8px;border-bottom:2px solid #cbd5e1;text-align:left;"';
  const td = 'style="padding:8px;border-bottom:1px solid #e2e8f0;"';
  const cell = {
    'Task': function (r) { return '<b>' + escapeHtml_(r.taskName) + '</b><br><span style="font-size:11px;color:#64748b;">' + escapeHtml_(r.cycleKey) + '</span>'; },
    'Owner': function (r) { return escapeHtml_(r.assignedTo); },
    'Due (IST)': function (r) { return escapeHtml_(r.dueDate + ' ' + r.dueTime); },
    'Status': function (r) { return statusChip_(r.status); },
    'What to enter': function (r) { return escapeHtml_(formatProofRequirement_(r.proofType)); },
  };
  return '<table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="background:#f8fafc;">' +
    columns.map(function (c) { return '<th ' + th + '>' + c + '</th>'; }).join('') + '</tr></thead><tbody>' +
    rows.map(function (r) { return '<tr>' + columns.map(function (c) { return '<td ' + td + '>' + cell[c](r) + '</td>'; }).join('') + '</tr>'; }).join('') +
    '</tbody></table>';
}

function kvTableHtml_(pairs) {
  return '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-top:8px;">' +
    pairs.map(function (p) {
      return '<tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#64748b;width:40%;">' + escapeHtml_(p[0]) + '</td>' +
        '<td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;"><b>' + escapeHtml_(p[1]) + '</b></td></tr>';
    }).join('') + '</table>';
}

function scorecardHtml_(stats, doneLabel) {
  const th = 'style="padding:8px;border-bottom:2px solid #cbd5e1;text-align:left;"';
  const td = 'style="padding:8px;border-bottom:1px solid #e2e8f0;"';
  const rows = stats.people.map(function (x) {
    const pct = x.onTimePct === null ? '—' : x.onTimePct + '%';
    const pctColor = x.onTimePct === null ? '#475569' : (x.onTimePct >= 90 ? '#166534' : (x.onTimePct >= 70 ? '#b45309' : '#991b1b'));
    return '<tr><td ' + td + '><b>' + escapeHtml_(x.name) + '</b></td><td ' + td + '>' + x.open + '</td>' +
      '<td ' + td + '>' + (x.overdue ? '<b style="color:#991b1b;">' + x.overdue + '</b>' : '0') + '</td>' +
      '<td ' + td + '>' + x.done + '</td><td ' + td + '><b style="color:' + pctColor + ';">' + pct + '</b></td></tr>';
  }).join('');
  return '<table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="background:#f8fafc;">' +
    '<th ' + th + '>Employee</th><th ' + th + '>Open</th><th ' + th + '>Overdue</th><th ' + th + '>' + escapeHtml_(doneLabel) + '</th><th ' + th + '>On-time</th>' +
    '</tr></thead><tbody>' + rows + '</tbody></table>';
}

function htmlToText_(html) {
  return String(html || '')
    .replace(/<\/(p|tr|h3)>/g, '\n')
    .replace(/<br\s*\/?>/g, '\n')
    .replace(/<\/td>/g, ' | ')
    .replace(/<[^>]+>/g, '')
    .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// ---------------------------------------------------------------------------------------------
// Menu actions
// ---------------------------------------------------------------------------------------------

/** Sends ONE real email to the person running it — proves Gmail permissions work. Ignores DRY_RUN. */
function menuSendTestEmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig(ss);
  const me = getActiveActorEmail_('');
  const to = cfg.OVERRIDE_RECIPIENT_EMAIL || me || cfg.SYSTEM_MANAGER_EMAIL;
  const nowStr = formatDateTimeValue_(new Date(), cfg.TIMEZONE);
  const subject = '[' + (cfg.COMPANY_NAME || 'Allo Innoware') + '] Test email — notifications are working';
  const inner = '<p>If you can read this, the tracker can send email from this Google account.</p>' +
    kvTableHtml_([
      ['DRY_RUN_EMAIL', cfg.dryRun ? 'TRUE (alerts are only logged — set FALSE to send)' : 'FALSE (live alerts ON)'],
      ['Manager email', cfg.SYSTEM_MANAGER_EMAIL],
      ['Leadership email', cfg.LEADERSHIP_EMAIL],
      ['Override recipient', cfg.OVERRIDE_RECIPIENT_EMAIL || '(none)'],
      ['Clock', cfg.SIMULATION_NOW ? 'SIMULATED ' + cfg.SIMULATION_NOW : 'Live IST'],
      ['Daily email quota left', String(MailApp.getRemainingDailyQuota())],
    ]);
  MailApp.sendEmail({ to: to, subject: subject, body: htmlToText_(inner), htmlBody: wrapEmailHtml_(subject, inner, '#166534', ss.getUrl(), nowStr, cfg) });
  getSheetOrThrow_(ss, SHEETS.ALERT_LOG).appendRow(['TEST|' + nowStr, '', '', '', '', NOTIFY_STAGE.TEST, to, nowStr, 'SENT', subject, '', '', 'Manual test email']);
  SpreadsheetApp.getUi().alert('✅ Test email sent to ' + to + '.\nCheck the inbox (and Spam the first time).');
}

function menuRunNotificationsNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = runNotificationSweep_(ss);
  ss.toast(
    'Digests ' + res.morningDigests + ' · Nudges ' + res.overdueNudges + ' · Resolved ' + res.resolutionNotices +
    ' · EOD ' + res.eodSummaries + ' · Weekly ' + res.weeklyReports + (res.dryRun ? ' (DRY RUN)' : ''),
    'Notifications Sweep Done', 6
  );
}

/**
 * One-click "Go Live" wizard: asks for manager / leadership / test-inbox emails, switches to the real
 * clock, turns on real email, installs the trigger and sends a test email.
 */
function menuGoLiveSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const cfg = loadConfig(ss);

  function ask(title, prompt, current) {
    const r = ui.prompt(title, prompt + '\n\nCurrent: ' + (current || '(blank)') + '\nLeave empty to keep current.', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) throw new Error('CANCELLED');
    const v = String(r.getResponseText() || '').trim();
    return v || current;
  }

  try {
    const mgr = ask('Go Live 1/3', 'Manager email (receives L1 alerts, EOD summary):', cfg.SYSTEM_MANAGER_EMAIL);
    const lead = ask('Go Live 2/3', 'Leadership email (receives L2 escalations, weekly scorecard):', cfg.LEADERSHIP_EMAIL);
    const ovr = ask('Go Live 3/3', 'OPTIONAL test inbox: send EVERY email here instead (recommended while demoing). Type NONE to clear.', cfg.OVERRIDE_RECIPIENT_EMAIL);

    setConfigValue_(ss, 'SYSTEM_MANAGER_EMAIL', mgr);
    setConfigValue_(ss, 'LEADERSHIP_EMAIL', lead);
    setConfigValue_(ss, 'OVERRIDE_RECIPIENT_EMAIL', String(ovr || '').toUpperCase() === 'NONE' ? '' : ovr);
    setConfigValue_(ss, 'SIMULATION_NOW', '');
    setConfigValue_(ss, 'DRY_RUN_EMAIL', 'FALSE');

    // Point every Task_Master row at the new manager so per-task routing matches.
    const tmSheet = getSheetOrThrow_(ss, SHEETS.TASK_MASTER);
    const n = tmSheet.getLastRow() - COLS.TM.START_ROW + 1;
    if (n > 0) {
      const rng = tmSheet.getRange(COLS.TM.START_ROW, COLS.TM.MANAGER_EMAIL, n, 1);
      rng.setValues(rng.getValues().map(function (row) { return [row[0] ? mgr : row[0]]; }));
    }

    let freshNote = '• Existing tasks/logs kept';
    const fresh = ui.alert('Fresh start?', 'Clear the demo data and start all 4 Section-3 tasks with Cycle 1 due TODAY?\n(Recommended: you will see real reminders, manager alerts and summaries arrive today.)', ui.ButtonSet.YES_NO);
    if (fresh === ui.Button.YES) {
      freshNote = '• Fresh cycles created, all due ' + startLiveScenarioToday_(ss);
    }

    installTriggersSilently_();
    menuSendTestEmail();
    ui.alert('🚀 Live mode ON\n\n• Real IST clock\n• Real Gmail alerts\n• Sweep runs every 15 minutes\n' + freshNote + '\n\nTo go back to the offline demo: menu → Reset Minimum Demo Scenario.');
  } catch (err) {
    if (String(err && err.message) === 'CANCELLED') { ss.toast('Go-Live setup cancelled. Nothing changed.', 'Cancelled', 4); return; }
    throw err;
  }
}
