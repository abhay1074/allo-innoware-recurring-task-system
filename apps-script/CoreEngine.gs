/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * CoreEngine.gs — Task loading, cycle lifecycle, completion processing, workspace sync & manager ack.
 */

function loadTaskMasterMap_(ss) {
  const sh = getSheetOrThrow_(ss, SHEETS.TASK_MASTER);
  const map = {};
  const list = [];
  if (sh.getLastRow() < COLS.TM.START_ROW) return { map: map, list: list };

  const numRows = sh.getLastRow() - COLS.TM.START_ROW + 1;
  const rows = sh.getRange(COLS.TM.START_ROW, 1, numRows, COLS.TM.TOTAL).getValues();
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const taskId = String(r[COLS.TM.TASK_ID - 1] || '').trim();
    if (!taskId) continue;
    const obj = {
      rowIndex: COLS.TM.START_ROW + i,
      taskId: taskId,
      taskName: String(r[COLS.TM.TASK_NAME - 1] || '').trim(),
      category: String(r[COLS.TM.CATEGORY - 1] || '').trim(),
      assignedTo: String(r[COLS.TM.ASSIGNED_TO - 1] || '').trim(),
      employeeEmail: String(r[COLS.TM.EMPLOYEE_EMAIL - 1] || '').trim(),
      managerName: String(r[COLS.TM.MANAGER_NAME - 1] || '').trim(),
      managerEmail: String(r[COLS.TM.MANAGER_EMAIL - 1] || '').trim(),
      freqDays: Number(r[COLS.TM.FREQ_DAYS - 1] || 1),
      workingDaysOnly: toBool_(r[COLS.TM.WORKING_DAYS_ONLY - 1]),
      anchorMode: String(r[COLS.TM.ANCHOR_MODE - 1] || 'SCHEDULE').trim().toUpperCase(),
      dueTime: normalizeTimeStr_(r[COLS.TM.DUE_TIME - 1]),
      proofType: String(r[COLS.TM.PROOF_TYPE - 1] || PROOF_TYPE.TICKET_ID).trim().toUpperCase(),
      l1DelayHours: Number(r[COLS.TM.L1_DELAY_HOURS - 1] !== '' ? r[COLS.TM.L1_DELAY_HOURS - 1] : 1),
      ackSlaHours: Number(r[COLS.TM.ACK_SLA_HOURS - 1] !== '' ? r[COLS.TM.ACK_SLA_HOURS - 1] : 2),
      l2AfterL1Hours: Number(r[COLS.TM.L2_AFTER_L1_HOURS - 1] !== '' ? r[COLS.TM.L2_AFTER_L1_HOURS - 1] : 8),
      active: toBool_(r[COLS.TM.ACTIVE - 1]),
      currentCycleNo: Number(r[COLS.TM.CURRENT_CYCLE_NO - 1] || 0),
      lastCompletedAt: r[COLS.TM.LAST_COMPLETED_AT - 1] ? String(r[COLS.TM.LAST_COMPLETED_AT - 1]) : '',
      nextDueDate: r[COLS.TM.NEXT_DUE_DATE - 1] ? normalizeDateStr_(r[COLS.TM.NEXT_DUE_DATE - 1]) : '',
      channelRef: String(r[COLS.TM.CHANNEL_REF - 1] || '').trim(),
    };
    map[taskId] = obj;
    list.push(obj);
  }
  return { map: map, list: list };
}

function loadTrackerRows_(ss, tz) {
  const sh = getSheetOrThrow_(ss, SHEETS.TASK_TRACKER);
  const rows = [];
  if (sh.getLastRow() < COLS.TT.START_ROW) return rows;

  const numRows = sh.getLastRow() - COLS.TT.START_ROW + 1;
  const vals = sh.getRange(COLS.TT.START_ROW, 1, numRows, COLS.TT.TOTAL).getValues();
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const cycleKey = String(r[COLS.TT.CYCLE_KEY - 1] || '').trim();
    if (!cycleKey) continue;
    rows.push({
      rowIndex: COLS.TT.START_ROW + i,
      cycleKey: cycleKey,
      taskId: String(r[COLS.TT.TASK_ID - 1] || '').trim(),
      cycleNo: Number(r[COLS.TT.CYCLE_NO - 1] || 1),
      taskName: String(r[COLS.TT.TASK_NAME - 1] || '').trim(),
      assignedTo: String(r[COLS.TT.ASSIGNED_TO - 1] || '').trim(),
      employeeEmail: String(r[COLS.TT.EMPLOYEE_EMAIL - 1] || '').trim(),
      freqDays: Number(r[COLS.TT.FREQ_DAYS - 1] || 1),
      dueDate: normalizeDateStr_(r[COLS.TT.DUE_DATE - 1], tz),
      dueTime: normalizeTimeStr_(r[COLS.TT.DUE_TIME - 1]),
      status: String(r[COLS.TT.STATUS - 1] || STATUS.PENDING).trim().toUpperCase(),
      proofType: String(r[COLS.TT.PROOF_TYPE - 1] || PROOF_TYPE.TICKET_ID).trim().toUpperCase(),
      ticketOrProof: String(r[COLS.TT.TICKET_OR_PROOF - 1] || '').trim(),
      completedBy: String(r[COLS.TT.COMPLETED_BY - 1] || '').trim(),
      completedAt: r[COLS.TT.COMPLETED_AT - 1] ? (r[COLS.TT.COMPLETED_AT - 1] instanceof Date ? formatDateTimeValue_(r[COLS.TT.COMPLETED_AT - 1], tz) : String(r[COLS.TT.COMPLETED_AT - 1]).trim()) : '',
      onTime: String(r[COLS.TT.ON_TIME - 1] || '').trim().toUpperCase(),
      completionNotes: String(r[COLS.TT.COMPLETION_NOTES - 1] || '').trim(),
      l1SentAt: r[COLS.TT.L1_SENT_AT - 1] ? (r[COLS.TT.L1_SENT_AT - 1] instanceof Date ? formatDateTimeValue_(r[COLS.TT.L1_SENT_AT - 1], tz) : String(r[COLS.TT.L1_SENT_AT - 1]).trim()) : '',
      mgrAckStatus: String(r[COLS.TT.MGR_ACK_STATUS - 1] || ACK_STATUS.NONE).trim().toUpperCase(),
      mgrAckBy: String(r[COLS.TT.MGR_ACK_BY - 1] || '').trim(),
      mgrAckAt: r[COLS.TT.MGR_ACK_AT - 1] ? (r[COLS.TT.MGR_ACK_AT - 1] instanceof Date ? formatDateTimeValue_(r[COLS.TT.MGR_ACK_AT - 1], tz) : String(r[COLS.TT.MGR_ACK_AT - 1]).trim()) : '',
      l2EscalatedAt: r[COLS.TT.L2_ESCALATED_AT - 1] ? (r[COLS.TT.L2_ESCALATED_AT - 1] instanceof Date ? formatDateTimeValue_(r[COLS.TT.L2_ESCALATED_AT - 1], tz) : String(r[COLS.TT.L2_ESCALATED_AT - 1]).trim()) : '',
      escalationReason: String(r[COLS.TT.ESCALATION_REASON - 1] || '').trim(),
      nextCycleKey: String(r[COLS.TT.NEXT_CYCLE_KEY - 1] || '').trim(),
      createdAt: r[COLS.TT.CREATED_AT - 1] ? (r[COLS.TT.CREATED_AT - 1] instanceof Date ? formatDateTimeValue_(r[COLS.TT.CREATED_AT - 1], tz) : String(r[COLS.TT.CREATED_AT - 1]).trim()) : '',
    });
  }
  return rows;
}

function trackerRowToArray_(obj) {
  return [
    obj.cycleKey,
    obj.taskId,
    obj.cycleNo,
    obj.taskName,
    obj.assignedTo,
    obj.employeeEmail,
    obj.freqDays,
    obj.dueDate,
    obj.dueTime,
    obj.status,
    obj.proofType,
    obj.ticketOrProof || '',
    obj.completedBy || '',
    obj.completedAt || '',
    obj.onTime || '',
    obj.completionNotes || '',
    obj.l1SentAt || '',
    obj.mgrAckStatus || ACK_STATUS.NONE,
    obj.mgrAckBy || '',
    obj.mgrAckAt || '',
    obj.l2EscalatedAt || '',
    obj.escalationReason || '',
    obj.nextCycleKey || '',
    obj.createdAt || '',
  ];
}

function computeCycleStatus_(dueDateStr, dueTimeStr, nowDate, existingStatus, l2EscalatedAt, cfg) {
  if (existingStatus === STATUS.COMPLETED) return STATUS.COMPLETED;
  if (l2EscalatedAt) return STATUS.ESCALATED;
  const dueDt = combineDateAndTime_(dueDateStr, dueTimeStr, cfg.TIMEZONE);
  const todayStr = formatDateStr_(nowDate, cfg.TIMEZONE);
  if (nowDate.getTime() > dueDt.getTime()) return STATUS.OVERDUE;
  if (dueDateStr <= todayStr) return STATUS.DUE_TODAY;
  return STATUS.PENDING;
}

/**
 * Ensures every ACTIVE task in Task_Master has EXACTLY ONE open cycle in Task_Tracker.
 * Idempotent: running this 10 times produces 0 duplicates.
 */
function ensureOpenCycles_(ss, cfg) {
  cfg = cfg || loadConfig(ss);
  const now = getEffectiveNow_(cfg);
  const nowStr = formatDateTimeValue_(now, cfg.TIMEZONE);
  const todayStr = formatDateStr_(now, cfg.TIMEZONE);

  const tm = loadTaskMasterMap_(ss);
  const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
  const ttSheet = getSheetOrThrow_(ss, SHEETS.TASK_TRACKER);
  const tmSheet = getSheetOrThrow_(ss, SHEETS.TASK_MASTER);

  const openByTask = {};
  const maxCycleByTask = {};
  const allCycleKeys = new Set();

  for (let i = 0; i < tracker.length; i++) {
    const r = tracker[i];
    allCycleKeys.add(r.cycleKey);
    if (!maxCycleByTask[r.taskId] || r.cycleNo > maxCycleByTask[r.taskId]) {
      maxCycleByTask[r.taskId] = r.cycleNo;
    }
    if (r.status !== STATUS.COMPLETED) {
      openByTask[r.taskId] = r;
    }
  }

  let created = 0;
  for (let i = 0; i < tm.list.length; i++) {
    const task = tm.list[i];
    if (!task.active) continue;
    if (openByTask[task.taskId]) continue; // Already has an open cycle — never duplicate!

    const nextCycleNo = Math.max(task.currentCycleNo || 0, maxCycleByTask[task.taskId] || 0) + 1;
    let dueDateStr = task.nextDueDate || (task.workingDaysOnly ? rollToWorkingDay_(todayStr, cfg) : todayStr);
    const cycleKey = buildCycleKey_(task.taskId, nextCycleNo, dueDateStr);
    if (allCycleKeys.has(cycleKey)) continue;

    const status = computeCycleStatus_(dueDateStr, task.dueTime, now, '', '', cfg);
    const newRow = {
      cycleKey: cycleKey,
      taskId: task.taskId,
      cycleNo: nextCycleNo,
      taskName: task.taskName,
      assignedTo: task.assignedTo,
      employeeEmail: task.employeeEmail,
      freqDays: task.freqDays,
      dueDate: dueDateStr,
      dueTime: task.dueTime,
      status: status,
      proofType: task.proofType,
      mgrAckStatus: ACK_STATUS.NONE,
      createdAt: nowStr,
    };
    ttSheet.appendRow(trackerRowToArray_(newRow));
    allCycleKeys.add(cycleKey);

    tmSheet.getRange(task.rowIndex, COLS.TM.CURRENT_CYCLE_NO).setValue(nextCycleNo);
    tmSheet.getRange(task.rowIndex, COLS.TM.NEXT_DUE_DATE).setValue(dueDateStr);
    created++;
  }

  return { created: created };
}

/**
 * Checks whether Completion_Log already contains a row for cycleKey (deduplication guard).
 */
function hasCompletionLog_(ss, cycleKey) {
  const clSheet = getSheetOrThrow_(ss, SHEETS.COMPLETION_LOG);
  if (clSheet.getLastRow() < COLS.CL.START_ROW) return false;
  const numRows = clSheet.getLastRow() - COLS.CL.START_ROW + 1;
  const keys = clSheet.getRange(COLS.CL.START_ROW, COLS.CL.CYCLE_KEY, numRows, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === cycleKey) return true;
  }
  return false;
}

/**
 * Completes an open cycle, writes immutable Completion_Log row, updates Task_Master,
 * and automatically spawns the NEXT recurring cycle — all from a single call!
 */
function completeCycle_(ss, cycleKey, proofValue, options) {
  options = options || {};
  return withScriptLock_(function () {
    const cfg = options.cfg || loadConfig(ss);
    const now = options.now || getEffectiveNow_(cfg);
    const nowStr = formatDateTimeValue_(now, cfg.TIMEZONE);
    const todayStr = formatDateStr_(now, cfg.TIMEZONE);

    const tm = loadTaskMasterMap_(ss);
    const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
    const ttSheet = getSheetOrThrow_(ss, SHEETS.TASK_TRACKER);
    const tmSheet = getSheetOrThrow_(ss, SHEETS.TASK_MASTER);
    const clSheet = getSheetOrThrow_(ss, SHEETS.COMPLETION_LOG);

    let target = null;
    for (let i = 0; i < tracker.length; i++) {
      if (tracker[i].cycleKey === cycleKey) {
        target = tracker[i];
        break;
      }
    }
    if (!target) {
      return { ok: false, error: 'Cycle not found: ' + cycleKey };
    }

    // Idempotency guard: already closed
    if (target.status === STATUS.COMPLETED) {
      return {
        ok: true,
        duplicate: true,
        cycleKey: cycleKey,
        nextCycleKey: target.nextCycleKey,
        message: 'Already completed on ' + target.completedAt + ' (duplicate ignored).',
      };
    }

    const task = tm.map[target.taskId];
    const proofType = task ? task.proofType : target.proofType;
    const validation = validateProof_(proofType, proofValue, !!options.markDoneChecked, cfg);
    if (!validation.ok) {
      return { ok: false, error: validation.error };
    }

    let finalProof = validation.normalizedProof;
    if (proofType === PROOF_TYPE.CHECKBOX_OR_LINK && finalProof === 'DAILY_CHECKIN_CONFIRMED') {
      finalProof = generateDailyProofId_(target.taskId, target.dueDate, target.cycleNo);
    }

    const completedBy = options.completedBy || target.assignedTo || getActiveActorEmail_('employee');
    const sourceChannel = options.sourceChannel || 'SHEET_INLINE';
    const notes = String(options.notes || target.completionNotes || '').trim();
    const dueDt = combineDateAndTime_(target.dueDate, target.dueTime, cfg.TIMEZONE);
    const onTime = now.getTime() <= dueDt.getTime() ? 'YES' : 'LATE';

    // Determine next recurring cycle
    let nextDueDateStr = '';
    let nextCycleKey = '';
    let nextCycleNo = target.cycleNo + 1;

    if (task && task.active) {
      nextDueDateStr = calculateNextDueDate_(task, target.dueDate, todayStr, cfg);
      nextCycleKey = buildCycleKey_(task.taskId, nextCycleNo, nextDueDateStr);
    }

    // Close current cycle in Task_Tracker
    target.status = STATUS.COMPLETED;
    target.ticketOrProof = finalProof;
    target.completedBy = completedBy;
    target.completedAt = nowStr;
    target.onTime = onTime;
    target.completionNotes = notes;
    target.nextCycleKey = nextCycleKey;
    ttSheet.getRange(target.rowIndex, 1, 1, COLS.TT.TOTAL).setValues([trackerRowToArray_(target)]);

    // Append immutable row to Completion_Log (strictly deduplicated by Cycle_Key)
    let logId = '';
    if (!hasCompletionLog_(ss, cycleKey)) {
      const nextLogSeq = Math.max(1, clSheet.getLastRow()); // header=1 => first data seq=1
      logId = 'LOG-' + pad5_(nextLogSeq);
      clSheet.appendRow([
        logId,
        cycleKey,
        target.taskId,
        target.cycleNo,
        target.taskName,
        completedBy,
        nowStr,
        proofType,
        finalProof,
        sourceChannel,
        onTime,
        notes,
      ]);
    }

    // Spawn next cycle if task is active and no open cycle already exists
    let nextCycleCreated = false;
    if (task && task.active && nextCycleKey) {
      const existingOpenForTask = tracker.some(function (r) {
        return r.taskId === task.taskId && r.cycleKey !== cycleKey && r.status !== STATUS.COMPLETED;
      });
      const existingSameKey = tracker.some(function (r) {
        return r.cycleKey === nextCycleKey;
      });
      if (!existingOpenForTask && !existingSameKey) {
        const nextStatus = computeCycleStatus_(nextDueDateStr, task.dueTime, now, '', '', cfg);
        const nextRow = {
          cycleKey: nextCycleKey,
          taskId: task.taskId,
          cycleNo: nextCycleNo,
          taskName: task.taskName,
          assignedTo: task.assignedTo,
          employeeEmail: task.employeeEmail,
          freqDays: task.freqDays,
          dueDate: nextDueDateStr,
          dueTime: task.dueTime,
          status: nextStatus,
          proofType: task.proofType,
          mgrAckStatus: ACK_STATUS.NONE,
          createdAt: nowStr,
        };
        ttSheet.appendRow(trackerRowToArray_(nextRow));
        nextCycleCreated = true;
      }

      tmSheet.getRange(task.rowIndex, COLS.TM.CURRENT_CYCLE_NO).setValue(nextCycleNo);
      tmSheet.getRange(task.rowIndex, COLS.TM.LAST_COMPLETED_AT).setValue(nowStr);
      tmSheet.getRange(task.rowIndex, COLS.TM.NEXT_DUE_DATE).setValue(nextDueDateStr);
    }

    if (cfg.autoSyncWorkspace && options.skipSync !== true) {
      syncMyPendingTasks_(ss, cfg, now);
      syncManagerReview_(ss, cfg, now);
    }

    return {
      ok: true,
      duplicate: false,
      cycleKey: cycleKey,
      logId: logId,
      proofStored: finalProof,
      onTime: onTime,
      completedAt: nowStr,
      completedBy: completedBy,
      nextCycleKey: nextCycleKey,
      nextDueDate: nextDueDateStr,
      nextCycleCreated: nextCycleCreated,
      message: '✅ Completed (' + onTime + ') · Proof: ' + finalProof + (nextDueDateStr ? ' · Next due: ' + nextDueDateStr : ''),
    };
  });
}

/**
 * Records Manager Acknowledgement for an alerted/escalated cycle.
 */
function acknowledgeCycle_(ss, cycleKey, ackBy, note, sourceChannel, options) {
  options = options || {};
  return withScriptLock_(function () {
    const cfg = options.cfg || loadConfig(ss);
    const now = options.now || getEffectiveNow_(cfg);
    const nowStr = formatDateTimeValue_(now, cfg.TIMEZONE);

    const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);
    const ttSheet = getSheetOrThrow_(ss, SHEETS.TASK_TRACKER);
    let target = null;
    for (let i = 0; i < tracker.length; i++) {
      if (tracker[i].cycleKey === cycleKey) {
        target = tracker[i];
        break;
      }
    }
    if (!target) {
      return { ok: false, error: 'Cycle not found: ' + cycleKey };
    }
    if (target.mgrAckStatus === ACK_STATUS.ACKNOWLEDGED) {
      return {
        ok: true,
        duplicate: true,
        cycleKey: cycleKey,
        ackBy: target.mgrAckBy,
        ackAt: target.mgrAckAt,
        message: 'Already acknowledged by ' + target.mgrAckBy + ' at ' + target.mgrAckAt,
      };
    }

    const actor = ackBy || cfg.SYSTEM_MANAGER_NAME || getActiveActorEmail_('manager');
    target.mgrAckStatus = ACK_STATUS.ACKNOWLEDGED;
    target.mgrAckBy = actor;
    target.mgrAckAt = nowStr;
    if (note) {
      target.completionNotes = target.completionNotes
        ? target.completionNotes + ' | [Mgr] ' + note
        : '[Mgr] ' + note;
    }
    ttSheet.getRange(target.rowIndex, 1, 1, COLS.TT.TOTAL).setValues([trackerRowToArray_(target)]);

    // Log audit event in Alert_Log (deduped)
    const alSheet = getSheetOrThrow_(ss, SHEETS.ALERT_LOG);
    const dedupKey = buildDedupKey_(cycleKey, ALERT_STAGE.MANAGER_ACK_EVENT);
    if (!getExistingAlertKeys_(ss).has(dedupKey)) {
      alSheet.appendRow([
        dedupKey,
        cycleKey,
        target.taskId,
        target.taskName,
        target.assignedTo,
        ALERT_STAGE.MANAGER_ACK_EVENT,
        actor,
        nowStr,
        sourceChannel || 'SHEET_INLINE',
        'Manager Acknowledged: ' + target.taskName,
        '',
        '',
        note || 'Reviewed and acknowledged',
      ]);
    }

    if (cfg.autoSyncWorkspace && options.skipSync !== true) {
      syncManagerReview_(ss, cfg, now);
    }

    return {
      ok: true,
      duplicate: false,
      cycleKey: cycleKey,
      taskName: target.taskName,
      assignedTo: target.assignedTo,
      ackBy: actor,
      ackAt: nowStr,
      message: '✅ Acknowledged by ' + actor + ' at ' + nowStr,
    };
  });
}

/**
 * Rebuilds My_Pending_Tasks (single-point employee operating sheet) cleanly from Task_Tracker.
 * Keeps real editable cells (NOT spill formulas!) so employees can type Ticket IDs safely.
 */
function syncMyPendingTasks_(ss, cfg, now) {
  cfg = cfg || loadConfig(ss);
  now = now || getEffectiveNow_(cfg);
  const sh = getSheetOrThrow_(ss, SHEETS.MY_PENDING_TASKS);
  const tm = loadTaskMasterMap_(ss);
  const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);

  const empFilter = String(sh.getRange(COLS.MPT.FILTER_EMPLOYEE_CELL).getValue() || 'ALL').trim();
  const viewMode = String(sh.getRange(COLS.MPT.FILTER_VIEW_CELL).getValue() || 'OPEN_ONLY').trim().toUpperCase();

  const statusOrder = { ESCALATED: 0, OVERDUE: 1, DUE_TODAY: 2, PENDING: 3, COMPLETED: 4 };
  const rows = [];

  for (let i = 0; i < tracker.length; i++) {
    const r = tracker[i];
    if (empFilter && empFilter.toUpperCase() !== 'ALL' && r.assignedTo !== empFilter) continue;

    if (r.status === STATUS.COMPLETED) {
      if (viewMode === 'OPEN_ONLY') continue;
      // Show recent completed items when INCLUDE_RECENT_DONE
      const compDt = parseLocalDateTime_(r.completedAt, cfg.TIMEZONE);
      if (compDt) {
        const ageDays = (now.getTime() - compDt.getTime()) / (86400 * 1000);
        if (ageDays > Math.max(1, cfg.keepRecentCompletedDays)) continue;
      }
    }

    const task = tm.map[r.taskId];
    const workingOnly = task ? task.workingDaysOnly : (r.freqDays === 1);
    const freqLabel = formatFrequencyLabel_(r.freqDays, workingOnly);
    const proofReq = formatProofRequirement_(r.proofType);
    const isDone = r.status === STATUS.COMPLETED;
    const feedback = isDone
      ? ('✅ Completed ' + r.completedAt + ' (' + r.onTime + ')' + (r.nextCycleKey ? ' · Next queued' : ''))
      : (r.proofType === PROOF_TYPE.TICKET_ID
        ? 'Enter Ticket ID in Col J'
        : 'After WA update, check Col K (or paste link in J)');

    rows.push({
      order: statusOrder[r.status] !== undefined ? statusOrder[r.status] : 9,
      dueKey: r.dueDate + ' ' + r.dueTime,
      values: [
        r.cycleKey,
        r.taskId,
        r.taskName,
        r.assignedTo,
        freqLabel,
        r.dueDate,
        r.dueTime,
        r.status,
        proofReq,
        isDone ? r.ticketOrProof : '',
        isDone,
        r.completionNotes || '',
        feedback,
      ],
    });
  }

  rows.sort(function (a, b) {
    if (a.order !== b.order) return a.order - b.order;
    return a.dueKey.localeCompare(b.dueKey);
  });

  // Clear existing data area
  const maxClearRows = Math.max(sh.getLastRow() - COLS.MPT.START_ROW + 1, 25);
  const clearRange = sh.getRange(COLS.MPT.START_ROW, 1, maxClearRows, COLS.MPT.TOTAL);
  clearRange.clearContent();
  clearRange.clearDataValidations();

  if (rows.length > 0) {
    const out = rows.map(function (x) { return x.values; });
    sh.getRange(COLS.MPT.START_ROW, 1, out.length, COLS.MPT.TOTAL).setValues(out);

    // Apply checkboxes to Mark_Done column (Col K)
    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
      const cbRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      sh.getRange(COLS.MPT.START_ROW, COLS.MPT.MARK_DONE, out.length, 1).setDataValidation(cbRule);
    }
  }

  return { rowsDisplayed: rows.length };
}

/**
 * Rebuilds Manager_Review (single-point manager acknowledgement queue) from Task_Tracker.
 */
function syncManagerReview_(ss, cfg, now) {
  cfg = cfg || loadConfig(ss);
  now = now || getEffectiveNow_(cfg);
  const sh = getSheetOrThrow_(ss, SHEETS.MANAGER_REVIEW);
  const tm = loadTaskMasterMap_(ss);
  const tracker = loadTrackerRows_(ss, cfg.TIMEZONE);

  const items = [];
  for (let i = 0; i < tracker.length; i++) {
    const r = tracker[i];
    // Include any item that has been L1-alerted, is OVERDUE, ESCALATED, or awaiting/has ack
    const needsReview =
      r.l1SentAt ||
      r.status === STATUS.OVERDUE ||
      r.status === STATUS.ESCALATED ||
      r.mgrAckStatus === ACK_STATUS.PENDING_ACK ||
      r.mgrAckStatus === ACK_STATUS.ACKNOWLEDGED;
    if (!needsReview) continue;

    // Hide long-ago completed+acknowledged items (> keepRecentCompletedDays)
    if (r.status === STATUS.COMPLETED && r.mgrAckStatus !== ACK_STATUS.PENDING_ACK) {
      const compDt = parseLocalDateTime_(r.completedAt, cfg.TIMEZONE);
      if (compDt && (now.getTime() - compDt.getTime()) / (86400 * 1000) > Math.max(1, cfg.keepRecentCompletedDays)) {
        continue;
      }
    }

    const task = tm.map[r.taskId];
    let ackSlaDue = '';
    if (r.l1SentAt) {
      const l1Dt = parseLocalDateTime_(r.l1SentAt, cfg.TIMEZONE);
      if (l1Dt) {
        const slaHrs = task ? task.ackSlaHours : 2;
        ackSlaDue = formatDateTimeValue_(addWorkingHours_(l1Dt, slaHrs, cfg), cfg.TIMEZONE);
      }
    }

    const isAcked = r.mgrAckStatus === ACK_STATUS.ACKNOWLEDGED;
    const l2Label = r.l2EscalatedAt
      ? ('ESCALATED: ' + (r.escalationReason || 'OVERDUE'))
      : 'NONE';

    items.push({
      sortRank: r.status === STATUS.ESCALATED ? 0 : (r.mgrAckStatus === ACK_STATUS.PENDING_ACK ? 1 : (r.status === STATUS.OVERDUE ? 2 : 3)),
      dueKey: r.dueDate + ' ' + r.dueTime,
      values: [
        r.cycleKey,
        r.taskId,
        r.taskName,
        r.assignedTo,
        r.dueDate + ' ' + r.dueTime,
        r.status,
        r.l1SentAt || '',
        ackSlaDue,
        r.mgrAckStatus || ACK_STATUS.NONE,
        isAcked,
        r.completionNotes || '',
        isAcked ? (r.mgrAckBy + ' @ ' + r.mgrAckAt) : '',
        l2Label,
      ],
    });
  }

  items.sort(function (a, b) {
    if (a.sortRank !== b.sortRank) return a.sortRank - b.sortRank;
    return a.dueKey.localeCompare(b.dueKey);
  });

  const maxClearRows = Math.max(sh.getLastRow() - COLS.MR.START_ROW + 1, 20);
  const clearRange = sh.getRange(COLS.MR.START_ROW, 1, maxClearRows, COLS.MR.TOTAL);
  clearRange.clearContent();
  clearRange.clearDataValidations();

  if (items.length > 0) {
    const out = items.map(function (x) { return x.values; });
    sh.getRange(COLS.MR.START_ROW, 1, out.length, COLS.MR.TOTAL).setValues(out);

    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
      const cbRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      sh.getRange(COLS.MR.START_ROW, COLS.MR.ACKNOWLEDGE, out.length, 1).setDataValidation(cbRule);
    }
  }

  return { reviewRows: items.length };
}
