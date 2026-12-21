/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * EscalationEngine.gs — SLA evaluation, pre-due reminders, L1 same-day manager alerts,
 * L2 leadership escalations, digest emailer, and strict deduplication via Alert_Log.
 */

function getExistingAlertKeys_(ss) {
  const sh = getSheetOrThrow_(ss, SHEETS.ALERT_LOG);
  const keys = new Set();
  if (sh.getLastRow() < COLS.AL.START_ROW) return keys;
  const numRows = sh.getLastRow() - COLS.AL.START_ROW + 1;
  const vals = sh.getRange(COLS.AL.START_ROW, COLS.AL.DEDUP_KEY, numRows, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const k = String(vals[i][0] || '').trim();
    if (k) keys.add(k);
  }
  return keys;
}

/**
 * Finds the alert entry in Alert_Log matching an opaque Ack_Token (used by 1-click Web App link).
 */
function findAlertByAckToken_(ss, token) {
  const sh = getSheetOrThrow_(ss, SHEETS.ALERT_LOG);
  if (!token || sh.getLastRow() < COLS.AL.START_ROW) return null;
  const numRows = sh.getLastRow() - COLS.AL.START_ROW + 1;
  const vals = sh.getRange(COLS.AL.START_ROW, 1, numRows, COLS.AL.TOTAL).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][COLS.AL.ACK_TOKEN - 1] || '').trim() === token) {
      return {
        dedupKey: String(vals[i][COLS.AL.DEDUP_KEY - 1] || ''),
        cycleKey: String(vals[i][COLS.AL.CYCLE_KEY - 1] || ''),
        taskId: String(vals[i][COLS.AL.TASK_ID - 1] || ''),
        taskName: String(vals[i][COLS.AL.TASK_NAME - 1] || ''),
        assignedTo: String(vals[i][COLS.AL.ASSIGNED_TO - 1] || ''),
        recipientEmail: String(vals[i][COLS.AL.RECIPIENT_EMAIL - 1] || ''),
      };
    }
  }
  return null;
}

/**
 * Resolves the destination email (honors OVERRIDE_RECIPIENT_EMAIL for safe evaluator testing).
 */
function resolveRecipient_(email, cfg) {
  if (cfg && cfg.OVERRIDE_RECIPIENT_EMAIL) return cfg.OVERRIDE_RECIPIENT_EMAIL;
  return email || (cfg && cfg.SYSTEM_MANAGER_EMAIL) || '';
}

/**
 * Main automated sweep — safe to run every 15–30 minutes via Time-Driven trigger!
 * Guarantees:
 *   1. Every active task has exactly 1 open cycle (no duplicates).
 *   2. Statuses reflect current clock / SIMULATION_NOW accurately.
 *   3. Each alert stage (PRE_DUE, L1_MANAGER, L2_LEADERSHIP) fires AT MOST ONCE per cycle.
 *   4. Digest mode collapses multiple simultaneous alerts into 1 clean email per recipient.
 */
function runEscalationSweep_(ss, options) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  options = options || {};

  return withScriptLock_(function () {
    const cfg = options.cfg || loadConfig(ss);
    const now = options.now || getEffectiveNow_(cfg);
    const nowStr = formatDateTimeValue_(now, cfg.TIMEZONE);

    // 1. Ensure active tasks have open cycles
    const cycleCheck = ensureOpenCycles_(ss, cfg);

    // 2. Load fresh state
    const tm = loadTaskMasterMap_(ss);
    const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
    const ttSheet = getSheetOrThrow_(ss, SHEETS.TASK_TRACKER);
    const alSheet = getSheetOrThrow_(ss, SHEETS.ALERT_LOG);
    const existingAlerts = getExistingAlertKeys_(ss);
    const sheetUrl = (ss.getUrl && ss.getUrl()) || '';

    const pendingPreDue = [];
    const pendingL1 = [];
    const pendingL2 = [];
    const summary = {
      now: nowStr,
      cyclesCreated: cycleCheck.created,
      statusUpdates: 0,
      preDueSent: 0,
      l1Sent: 0,
      l2Sent: 0,
      skippedDuplicates: 0,
      dryRun: cfg.dryRun,
      emailsDispatched: 0,
    };

    for (let i = 0; i < tracker.length; i++) {
      const r = tracker[i];
      if (r.status === STATUS.COMPLETED) continue;

      const task = tm.map[r.taskId];
      const dueDt = combineDateAndTime_(r.dueDate, r.dueTime, cfg.TIMEZONE);
      const l1DelayHrs = task ? task.l1DelayHours : 1;
      const ackSlaHrs = task ? task.ackSlaHours : 2;
      const l2AfterL1Hrs = task ? task.l2AfterL1Hours : 8;
      const mgrEmail = (task && task.managerEmail) || cfg.SYSTEM_MANAGER_EMAIL;
      const mgrName = (task && task.managerName) || cfg.SYSTEM_MANAGER_NAME;
      const empEmail = r.employeeEmail || (task && task.employeeEmail) || '';

      let rowDirty = false;

      // Update dynamic status
      const computedStatus = computeCycleStatus_(r.dueDate, r.dueTime, now, r.status, r.l2EscalatedAt, cfg);
      if (computedStatus !== r.status) {
        r.status = computedStatus;
        rowDirty = true;
        summary.statusUpdates++;
      }

      // ---- STAGE 0: Optional Pre-Due Soft Reminder ----
      if (cfg.preDueEnabled && empEmail && now.getTime() < dueDt.getTime()) {
        const preDueTrigger = new Date(dueDt.getTime() - cfg.preDueHours * 3600 * 1000);
        if (now.getTime() >= preDueTrigger.getTime()) {
          const dedupPre = buildDedupKey_(r.cycleKey, ALERT_STAGE.PRE_DUE);
          if (!existingAlerts.has(dedupPre)) {
            pendingPreDue.push({
              row: r,
              dedupKey: dedupPre,
              recipient: resolveRecipient_(empEmail, cfg),
              dueDt: dueDt,
            });
            existingAlerts.add(dedupPre);
          } else {
            summary.skippedDuplicates++;
          }
        }
      }

      // ---- STAGE 1: Same-Day Manager Alert (L1) ----
      const l1Trigger = addWorkingHours_(dueDt, l1DelayHrs, cfg);
      if (now.getTime() >= l1Trigger.getTime()) {
        const dedupL1 = buildDedupKey_(r.cycleKey, ALERT_STAGE.L1_MANAGER);
        if (!existingAlerts.has(dedupL1) && !r.l1SentAt) {
          const ackToken = generateAckToken_(dedupL1);
          const ackUrl = cfg.WEB_APP_URL
            ? (cfg.WEB_APP_URL + (cfg.WEB_APP_URL.indexOf('?') === -1 ? '?' : '&') + 'action=ack&token=' + encodeURIComponent(ackToken))
            : '';
          const ackDueDt = addWorkingHours_(now, ackSlaHrs, cfg);

          pendingL1.push({
            row: r,
            task: task,
            dedupKey: dedupL1,
            ackToken: ackToken,
            ackUrl: ackUrl,
            ackDueStr: formatDateTimeValue_(ackDueDt, cfg.TIMEZONE),
            recipient: resolveRecipient_(mgrEmail, cfg),
            mgrName: mgrName,
          });

          r.l1SentAt = nowStr;
          if (r.mgrAckStatus === ACK_STATUS.NONE || !r.mgrAckStatus) {
            r.mgrAckStatus = ACK_STATUS.PENDING_ACK;
          }
          rowDirty = true;
          existingAlerts.add(dedupL1);
        } else if (existingAlerts.has(dedupL1)) {
          summary.skippedDuplicates++;
        }
      }

      // ---- STAGE 2: Leadership Escalation (L2) ----
      // Triggers if L1 was sent AND either:
      //   (a) task remains unresolved past L2_AFTER_L1_HOURS (working hrs), OR
      //   (b) manager has NOT acknowledged within ACK_SLA_HOURS (working hrs).
      if (r.l1SentAt) {
        const l1Dt = parseLocalDateTime_(r.l1SentAt, cfg.TIMEZONE);
        if (l1Dt) {
          const ackDeadline = addWorkingHours_(l1Dt, ackSlaHrs, cfg);
          const resolveDeadline = addWorkingHours_(l1Dt, l2AfterL1Hrs, cfg);
          const missingAck = r.mgrAckStatus !== ACK_STATUS.ACKNOWLEDGED && now.getTime() >= ackDeadline.getTime();
          const stillUnresolved = now.getTime() >= resolveDeadline.getTime();

          if (missingAck || stillUnresolved) {
            const reason = missingAck && stillUnresolved
              ? 'UNRESOLVED_AND_NO_ACK'
              : (missingAck ? 'MANAGER_NO_ACK' : 'UNRESOLVED_OVERDUE');
            const dedupL2 = buildDedupKey_(r.cycleKey, ALERT_STAGE.L2_LEADERSHIP);
            if (!existingAlerts.has(dedupL2) && !r.l2EscalatedAt) {
              pendingL2.push({
                row: r,
                task: task,
                dedupKey: dedupL2,
                reason: reason,
                recipient: resolveRecipient_(cfg.LEADERSHIP_EMAIL, cfg),
                mgrEmail: mgrEmail,
                mgrName: mgrName,
              });
              r.l2EscalatedAt = nowStr;
              r.escalationReason = reason;
              r.status = STATUS.ESCALATED;
              rowDirty = true;
              existingAlerts.add(dedupL2);
            } else if (existingAlerts.has(dedupL2)) {
              summary.skippedDuplicates++;
            }
          }
        }
      }

      if (rowDirty) {
        ttSheet.getRange(r.rowIndex, 1, 1, COLS.TT.TOTAL).setValues([trackerRowToArray_(r)]);
      }
    }

    // 3. Dispatch emails (DIGEST or PER_EVENT) & log strictly into Alert_Log
    summary.preDueSent = dispatchAlertBatch_(alSheet, pendingPreDue, ALERT_STAGE.PRE_DUE, nowStr, sheetUrl, cfg, summary);
    summary.l1Sent = dispatchAlertBatch_(alSheet, pendingL1, ALERT_STAGE.L1_MANAGER, nowStr, sheetUrl, cfg, summary);
    summary.l2Sent = dispatchAlertBatch_(alSheet, pendingL2, ALERT_STAGE.L2_LEADERSHIP, nowStr, sheetUrl, cfg, summary);

    // 4. Sync Employee & Manager views
    if (cfg.autoSyncWorkspace && options.skipSync !== true) {
      syncMyPendingTasks_(ss, cfg, now);
      syncManagerReview_(ss, cfg, now);
    }

    return summary;
  });
}

function dispatchAlertBatch_(alSheet, items, stage, nowStr, sheetUrl, cfg, summary) {
  if (!items || items.length === 0) return 0;
  const deliveryModeLabel = cfg.dryRun ? 'DRY_RUN_LOGGED' : 'SENT';

  // Group by recipient for DIGEST mode
  const groups = {};
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const key = cfg.EMAIL_DELIVERY_MODE === 'PER_EVENT' ? (it.recipient + '::' + i) : it.recipient;
    if (!groups[key]) groups[key] = { recipient: it.recipient, items: [] };
    groups[key].items.push(it);
  }

  Object.keys(groups).forEach(function (gKey) {
    const g = groups[gKey];
    const built = buildDigestEmail_(stage, g.items, sheetUrl, cfg, nowStr);

    if (!cfg.dryRun && g.recipient && typeof MailApp !== 'undefined' && MailApp.sendEmail) {
      MailApp.sendEmail({
        to: g.recipient,
        subject: built.subject,
        body: built.textBody,
        htmlBody: built.htmlBody,
      });
    }
    summary.emailsDispatched++;

    // Write one Alert_Log row per (Cycle_Key, Alert_Stage) so dedup is exact!
    for (let j = 0; j < g.items.length; j++) {
      const it = g.items[j];
      alSheet.appendRow([
        it.dedupKey,
        it.row.cycleKey,
        it.row.taskId,
        it.row.taskName,
        it.row.assignedTo,
        stage,
        g.recipient,
        nowStr,
        deliveryModeLabel,
        built.subject,
        it.reason || '',
        it.ackToken || '',
        buildSummaryLine_(stage, it),
      ]);
    }
  });

  return items.length;
}

function buildSummaryLine_(stage, it) {
  if (stage === ALERT_STAGE.PRE_DUE) {
    return 'Due soon at ' + it.row.dueDate + ' ' + it.row.dueTime + ' (' + formatProofRequirement_(it.row.proofType) + ')';
  }
  if (stage === ALERT_STAGE.L1_MANAGER) {
    return 'Pending past due time (' + it.row.dueDate + ' ' + it.row.dueTime + '). Ack SLA: ' + it.ackDueStr;
  }
  return 'Escalated to Leadership (' + it.reason + '). Mgr Ack: ' + it.row.mgrAckStatus;
}

function buildDigestEmail_(stage, items, sheetUrl, cfg, nowStr) {
  const company = cfg.COMPANY_NAME || 'Allo Innoware';
  const count = items.length;
  let subject = '';
  let intro = '';
  let headerBg = '#1b365d';

  if (stage === ALERT_STAGE.PRE_DUE) {
    subject = '[' + company + '] Reminder: ' + count + ' Task(s) Due Soon';
    intro = 'Friendly reminder — the following recurring task(s) are due shortly. Please update completion once in My_Pending_Tasks.';
    headerBg = '#1d4ed8';
  } else if (stage === ALERT_STAGE.L1_MANAGER) {
    subject = '[' + company + '] Action Required: ' + count + ' Pending/Overdue Task(s) — Manager Alert (L1)';
    intro = 'The following task(s) missed their scheduled due time. Please follow up with the owner and acknowledge your review using the link or Manager_Review tab.';
    headerBg = '#b45309';
  } else {
    subject = '[ESCALATION - L2] ' + company + ': ' + count + ' Unresolved / Unacknowledged Task(s)';
    intro = 'Leadership escalation triggered because task(s) exceeded resolution SLA and/or required manager acknowledgement was not completed in time.';
    headerBg = '#991b1b';
  }

  const textLines = [intro, 'Timestamp (IST): ' + nowStr, ''];
  const rowsHtml = [];

  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const r = it.row;
    const dueLabel = r.dueDate + ' ' + r.dueTime;
    const proofReq = formatProofRequirement_(r.proofType);
    let extraText = '';
    let extraHtml = '';

    if (stage === ALERT_STAGE.L1_MANAGER) {
      extraText = ' | Ack SLA: ' + it.ackDueStr + (it.ackUrl ? ' | Ack: ' + it.ackUrl : '');
      extraHtml = it.ackUrl
        ? '<a href="' + escapeHtml_(it.ackUrl) + '" style="display:inline-block;padding:6px 10px;background:#166534;color:#fff;text-decoration:none;border-radius:4px;font-size:12px;">Acknowledge</a>'
        : '<span style="font-size:12px;color:#475569;">Ack in Manager_Review</span>';
    } else if (stage === ALERT_STAGE.L2_LEADERSHIP) {
      extraText = ' | Reason: ' + it.reason + ' | Mgr Ack: ' + r.mgrAckStatus;
      extraHtml = '<strong>' + escapeHtml_(it.reason) + '</strong><br><span style="font-size:11px;color:#64748b;">Mgr Ack: ' + escapeHtml_(r.mgrAckStatus) + '</span>';
    } else {
      extraHtml = escapeHtml_(proofReq);
    }

    textLines.push('- ' + r.taskName + ' | Owner: ' + r.assignedTo + ' | Due: ' + dueLabel + ' | Cycle: ' + r.cycleKey + extraText);
    rowsHtml.push(
      '<tr>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;"><strong>' + escapeHtml_(r.taskName) + '</strong><br><span style="font-size:11px;color:#64748b;">' + escapeHtml_(r.cycleKey) + '</span></td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;">' + escapeHtml_(r.assignedTo) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;">' + escapeHtml_(dueLabel) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;">' + extraHtml + '</td>' +
      '</tr>'
    );
  }

  if (sheetUrl) {
    textLines.push('', 'Open Tracker Sheet: ' + sheetUrl);
  }

  const col4Header = stage === ALERT_STAGE.L1_MANAGER ? 'Action' : (stage === ALERT_STAGE.L2_LEADERSHIP ? 'Reason / Ack' : 'Proof Required');
  const htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">' +
    '<div style="background:' + headerBg + ';color:#fff;padding:16px 20px;">' +
    '<h2 style="margin:0;font-size:16px;">' + escapeHtml_(subject) + '</h2>' +
    '<p style="margin:4px 0 0;font-size:12px;opacity:0.9;">Generated at ' + escapeHtml_(nowStr) + ' IST · Digest Mode (' + escapeHtml_(cfg.EMAIL_DELIVERY_MODE) + ')</p>' +
    '</div>' +
    '<div style="padding:18px 20px;color:#1e293b;font-size:13px;">' +
    '<p style="margin:0 0 14px;">' + escapeHtml_(intro) + '</p>' +
    '<table style="width:100%;border-collapse:collapse;font-size:12px;">' +
    '<thead><tr style="background:#f8fafc;text-align:left;">' +
    '<th style="padding:8px;border-bottom:2px solid #cbd5e1;">Task / Cycle</th>' +
    '<th style="padding:8px;border-bottom:2px solid #cbd5e1;">Owner</th>' +
    '<th style="padding:8px;border-bottom:2px solid #cbd5e1;">Due (IST)</th>' +
    '<th style="padding:8px;border-bottom:2px solid #cbd5e1;">' + col4Header + '</th>' +
    '</tr></thead><tbody>' + rowsHtml.join('') + '</tbody></table>' +
    (sheetUrl ? '<p style="margin:16px 0 0;"><a href="' + escapeHtml_(sheetUrl) + '" style="color:#1d4ed8;font-weight:bold;">Open Google Sheet Tracker →</a></p>' : '') +
    '</div></div>';

  return {
    subject: subject,
    textBody: textLines.join('\n'),
    htmlBody: htmlBody,
  };
}
