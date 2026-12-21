/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * ScenarioPresets.gs — Seeds the exact minimum assignment scenario (Section 3 of PDF).
 * (Additional Allo Innoware ops presets — CSAT, Returns, Redelivery — can be added here later.)
 */

function getMinimumScenarioTasks_() {
  return [
    [
      'TSK-001', 'Daily Operations Update', 'Daily Ops',
      'Employee A', 'employee.a@allo-example.com',
      'Operations Manager', 'manager.demo@allo-example.com',
      1, true, 'SCHEDULE', '11:00', 'CHECKBOX_OR_LINK',
      1, 2, 3, true, 0, '', '2026-12-19', 'WhatsApp Ops Group',
    ],
    [
      'TSK-002', 'Portal Task A', 'Portal Ops',
      'Employee B', 'employee.b@allo-example.com',
      'Operations Manager', 'manager.demo@allo-example.com',
      7, true, 'SCHEDULE', '17:00', 'TICKET_ID',
      1, 2, 8, true, 0, '', '2026-12-21', 'Internal / External Portal',
    ],
    [
      'TSK-003', 'Portal Task B', 'Portal Ops',
      'Employee C', 'employee.c@allo-example.com',
      'Operations Manager', 'manager.demo@allo-example.com',
      15, true, 'SCHEDULE', '17:00', 'TICKET_ID',
      1, 4, 10, true, 0, '', '2026-12-28', 'Internal / External Portal',
    ],
    [
      'TSK-004', 'Portal Task C', 'Portal Ops',
      'Employee D', 'employee.d@allo-example.com',
      'Operations Manager', 'manager.demo@allo-example.com',
      30, true, 'SCHEDULE', '17:00', 'TICKET_ID',
      1, 4, 18, true, 0, '', '2027-01-12', 'Internal / External Portal',
    ],
  ];
}

function resetDataSheet_(ss, sheetName, startRow, totalCols) {
  const sh = getSheetOrThrow_(ss, sheetName);
  const last = sh.getLastRow();
  if (last >= startRow) {
    sh.getRange(startRow, 1, last - startRow + 1, totalCols).clearContent();
  }
  return sh;
}

/**
 * Resets the workbook to the clean Minimum Assignment Scenario (4 tasks, 4 open cycles,
 * 0 completions, 0 alerts). Ideal before live demos or re-running the 8 automated tests.
 */
function resetToMinimumScenario_(ss, baseDateStr) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  baseDateStr = baseDateStr || '2026-12-19';
  ensurePlainTextColumns_(ss);

  setConfigValue_(ss, 'SIMULATION_NOW', baseDateStr + ' 09:45');
  setConfigValue_(ss, 'DRY_RUN_EMAIL', 'TRUE');

  const cfg = loadConfig(ss);
  const tmSheet = resetDataSheet_(ss, SHEETS.TASK_MASTER, COLS.TM.START_ROW, COLS.TM.TOTAL);
  resetDataSheet_(ss, SHEETS.TASK_TRACKER, COLS.TT.START_ROW, COLS.TT.TOTAL);
  resetDataSheet_(ss, SHEETS.COMPLETION_LOG, COLS.CL.START_ROW, COLS.CL.TOTAL);
  resetDataSheet_(ss, SHEETS.ALERT_LOG, COLS.AL.START_ROW, COLS.AL.TOTAL);

  const tasks = getMinimumScenarioTasks_();
  tmSheet.getRange(COLS.TM.START_ROW, 1, tasks.length, COLS.TM.TOTAL).setValues(tasks);

  ensureOpenCycles_(ss, cfg);
  syncMyPendingTasks_(ss, cfg, getEffectiveNow_(cfg));
  syncManagerReview_(ss, cfg, getEffectiveNow_(cfg));
}

function menuResetDemoScenario() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  resetToMinimumScenario_(ss, '2026-12-19');
  ss.toast('Reset to Section 3 Minimum Scenario (TSK-001..004, Cycle 1 open).', 'Demo Reset Complete', 5);
}

/**
 * Live-demo reset: same 4 Section-3 tasks, but every first cycle is due TODAY (real IST clock),
 * so an evaluator sees the pre-due reminder, same-day L1 alert, employee nudge and EOD summary
 * arrive in a real inbox on the same day. Clears demo logs. Does NOT touch email settings.
 */
function startLiveScenarioToday_(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  ensurePlainTextColumns_(ss);
  setConfigValue_(ss, 'SIMULATION_NOW', '');
  const cfg = loadConfig(ss);
  const todayStr = rollToWorkingDay_(formatDateStr_(new Date(), cfg.TIMEZONE), cfg);

  const tmSheet = resetDataSheet_(ss, SHEETS.TASK_MASTER, COLS.TM.START_ROW, COLS.TM.TOTAL);
  resetDataSheet_(ss, SHEETS.TASK_TRACKER, COLS.TT.START_ROW, COLS.TT.TOTAL);
  resetDataSheet_(ss, SHEETS.COMPLETION_LOG, COLS.CL.START_ROW, COLS.CL.TOTAL);
  resetDataSheet_(ss, SHEETS.ALERT_LOG, COLS.AL.START_ROW, COLS.AL.TOTAL);

  const tasks = getMinimumScenarioTasks_().map(function (row) {
    const copy = row.slice();
    copy[COLS.TM.MANAGER_EMAIL - 1] = cfg.SYSTEM_MANAGER_EMAIL || copy[COLS.TM.MANAGER_EMAIL - 1];
    copy[COLS.TM.NEXT_DUE_DATE - 1] = todayStr;
    return copy;
  });
  tmSheet.getRange(COLS.TM.START_ROW, 1, tasks.length, COLS.TM.TOTAL).setValues(tasks);

  ensureOpenCycles_(ss, cfg);
  syncMyPendingTasks_(ss, cfg, new Date());
  syncManagerReview_(ss, cfg, new Date());
  return todayStr;
}
