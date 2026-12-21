/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * Config.gs — Central schema definitions, sheet names, column indices (1-based), and config loader.
 *
 * IMPORTANT: Every column index below matches Allo_Innoware_Recurring_Task_System.xlsx 1-for-1.
 */

const SHEETS = {
  START_HERE: 'Start_Here',
  MY_PENDING_TASKS: 'My_Pending_Tasks',
  MANAGER_DASHBOARD: 'Manager_Dashboard',
  MANAGER_REVIEW: 'Manager_Review',
  TASK_MASTER: 'Task_Master',
  TASK_TRACKER: 'Task_Tracker',
  COMPLETION_LOG: 'Completion_Log',
  ALERT_LOG: 'Alert_Log',
  CONFIG: 'Config',
  TEST_CASES: 'Test_Cases',
};

const STATUS = {
  PENDING: 'PENDING',
  DUE_TODAY: 'DUE_TODAY',
  OVERDUE: 'OVERDUE',
  ESCALATED: 'ESCALATED',
  COMPLETED: 'COMPLETED',
};

const ACK_STATUS = {
  NONE: 'NONE',
  PENDING_ACK: 'PENDING_ACK',
  ACKNOWLEDGED: 'ACKNOWLEDGED',
  NOT_REQUIRED: 'NOT_REQUIRED',
};

const ALERT_STAGE = {
  PRE_DUE: 'REMINDER_PRE_DUE',
  L1_MANAGER: 'MANAGER_ALERT_L1',
  L2_LEADERSHIP: 'LEADERSHIP_ESC_L2',
  MANAGER_ACK_EVENT: 'MANAGER_ACK_EVENT',
};

const PROOF_TYPE = {
  TICKET_ID: 'TICKET_ID',
  CHECKBOX_OR_LINK: 'CHECKBOX_OR_LINK',
  TEXT_OR_LINK: 'TEXT_OR_LINK',
};

const COLS = {
  // My_Pending_Tasks (Header row 6, data starts row 7)
  MPT: {
    HEADER_ROW: 6,
    START_ROW: 7,
    FILTER_EMPLOYEE_CELL: 'B4',
    FILTER_VIEW_CELL: 'D4',
    CYCLE_KEY: 1,       // A
    TASK_ID: 2,         // B
    TASK_NAME: 3,       // C
    ASSIGNED_TO: 4,     // D
    FREQ_LABEL: 5,      // E
    DUE_DATE: 6,        // F
    DUE_TIME: 7,        // G
    STATUS: 8,          // H
    PROOF_REQUIRED: 9,  // I
    TICKET_OR_PROOF: 10,// J (Editable)
    MARK_DONE: 11,      // K (Editable Checkbox)
    NOTES: 12,          // L (Editable)
    FEEDBACK: 13,       // M (Auto)
    TOTAL: 13,
  },

  // Manager_Review (Header row 4, data starts row 5)
  MR: {
    HEADER_ROW: 4,
    START_ROW: 5,
    CYCLE_KEY: 1,       // A
    TASK_ID: 2,         // B
    TASK_NAME: 3,       // C
    ASSIGNED_TO: 4,     // D
    DUE_DATETIME: 5,    // E
    TASK_STATUS: 6,     // F
    L1_SENT_AT: 7,      // G
    ACK_SLA_DUE_AT: 8,  // H
    ACK_STATUS: 9,      // I
    ACKNOWLEDGE: 10,    // J (Editable Checkbox)
    MANAGER_NOTE: 11,   // K (Editable)
    ACK_BY_AND_AT: 12,  // L (Auto)
    L2_STATUS: 13,      // M (Auto)
    TOTAL: 13,
  },

  // Task_Master (Header row 1, data starts row 2)
  TM: {
    HEADER_ROW: 1,
    START_ROW: 2,
    TASK_ID: 1,            // A
    TASK_NAME: 2,          // B
    CATEGORY: 3,           // C
    ASSIGNED_TO: 4,        // D
    EMPLOYEE_EMAIL: 5,     // E
    MANAGER_NAME: 6,       // F
    MANAGER_EMAIL: 7,      // G
    FREQ_DAYS: 8,          // H
    WORKING_DAYS_ONLY: 9,  // I
    ANCHOR_MODE: 10,       // J (SCHEDULE | COMPLETION)
    DUE_TIME: 11,          // K (HH:MM)
    PROOF_TYPE: 12,        // L (TICKET_ID | CHECKBOX_OR_LINK | TEXT_OR_LINK)
    L1_DELAY_HOURS: 13,    // M
    ACK_SLA_HOURS: 14,     // N
    L2_AFTER_L1_HOURS: 15, // O
    ACTIVE: 16,            // P
    CURRENT_CYCLE_NO: 17,  // Q
    LAST_COMPLETED_AT: 18, // R
    NEXT_DUE_DATE: 19,     // S
    CHANNEL_REF: 20,       // T
    TOTAL: 20,
  },

  // Task_Tracker (Header row 1, data starts row 2)
  TT: {
    HEADER_ROW: 1,
    START_ROW: 2,
    CYCLE_KEY: 1,          // A
    TASK_ID: 2,            // B
    CYCLE_NO: 3,           // C
    TASK_NAME: 4,          // D
    ASSIGNED_TO: 5,        // E
    EMPLOYEE_EMAIL: 6,     // F
    FREQ_DAYS: 7,          // G
    DUE_DATE: 8,           // H
    DUE_TIME: 9,           // I
    STATUS: 10,            // J
    PROOF_TYPE: 11,        // K
    TICKET_OR_PROOF: 12,   // L
    COMPLETED_BY: 13,      // M
    COMPLETED_AT: 14,      // N
    ON_TIME: 15,           // O
    COMPLETION_NOTES: 16,  // P
    L1_SENT_AT: 17,        // Q
    MGR_ACK_STATUS: 18,    // R
    MGR_ACK_BY: 19,        // S
    MGR_ACK_AT: 20,        // T
    L2_ESCALATED_AT: 21,   // U
    ESCALATION_REASON: 22, // V
    NEXT_CYCLE_KEY: 23,    // W
    CREATED_AT: 24,        // X
    TOTAL: 24,
  },

  // Completion_Log (Header row 1, data starts row 2)
  CL: {
    HEADER_ROW: 1,
    START_ROW: 2,
    LOG_ID: 1,          // A
    CYCLE_KEY: 2,       // B
    TASK_ID: 3,         // C
    CYCLE_NO: 4,        // D
    TASK_NAME: 5,       // E
    COMPLETED_BY: 6,    // F
    COMPLETED_AT: 7,    // G
    PROOF_TYPE: 8,      // H
    TICKET_OR_PROOF: 9, // I
    SOURCE_CHANNEL: 10, // J
    ON_TIME: 11,        // K
    NOTES: 12,          // L
    TOTAL: 12,
  },

  // Alert_Log (Header row 1, data starts row 2)
  AL: {
    HEADER_ROW: 1,
    START_ROW: 2,
    DEDUP_KEY: 1,         // A
    CYCLE_KEY: 2,         // B
    TASK_ID: 3,           // C
    TASK_NAME: 4,         // D
    ASSIGNED_TO: 5,       // E
    ALERT_STAGE: 6,       // F
    RECIPIENT_EMAIL: 7,   // G
    SENT_AT: 8,           // H
    DELIVERY_MODE: 9,     // I
    SUBJECT: 10,          // J
    ESCALATION_REASON: 11,// K
    ACK_TOKEN: 12,        // L
    MESSAGE_SUMMARY: 13,  // M
    TOTAL: 13,
  },

  // Config (Key/Value in A:C starting row 2; Holidays in E:F starting row 2)
  CFG: {
    START_ROW: 2,
    KEY: 1,
    VALUE: 2,
    HOLIDAY_DATE: 5,
    HOLIDAY_NAME: 6,
  },

  // Test_Cases (Header row 4, data starts row 5)
  TC: {
    HEADER_ROW: 4,
    START_ROW: 5,
    TEST_ID: 1,
    REQUIREMENT: 2,
    SCENARIO: 3,
    EXPECTED: 4,
    ACTUAL: 5,
    EVIDENCE: 6,
    STATUS: 7,
    LAST_RUN: 8,
    TOTAL: 8,
  },
};

/**
 * Loads configuration key-values and holiday dates from the Config sheet.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ss]
 * @return {Object} config map + holidays Set
 */
function loadConfig(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  const defaults = {
    TIMEZONE: 'Asia/Kolkata',
    COMPANY_NAME: 'Allo Innoware',
    SYSTEM_MANAGER_NAME: 'Operations Manager',
    SYSTEM_MANAGER_EMAIL: 'manager.demo@allo-example.com',
    LEADERSHIP_EMAIL: 'leadership.demo@allo-example.com',
    WORK_DAYS: 'MON,TUE,WED,THU,FRI,SAT',
    WORK_START_HOUR: '09:30',
    WORK_END_HOUR: '18:30',
    PRE_DUE_REMINDER_ENABLED: 'TRUE',
    PRE_DUE_REMINDER_HOURS: '1',
    EMAIL_DELIVERY_MODE: 'DIGEST',
    DRY_RUN_EMAIL: 'TRUE',
    OVERRIDE_RECIPIENT_EMAIL: '',
    SIMULATION_NOW: '',
    TICKET_ID_REGEX: '^[A-Za-z0-9][A-Za-z0-9-_/#]{2,31}$',
    L2_REPEAT_REMINDER_HOURS: '0',
    WEB_APP_URL: '',
    AUTO_SYNC_WORKSPACE: 'TRUE',
    KEEP_RECENT_COMPLETED_DAYS: '2',
    WHATSAPP_WEBHOOK_SECRET: 'CHANGE_ME_SECRET',
    MORNING_DIGEST_ENABLED: 'TRUE',
    DIGEST_LOOKAHEAD_DAYS: '2',
    EOD_SUMMARY_ENABLED: 'TRUE',
    EOD_SUMMARY_TIME: '18:00',
    WEEKLY_REPORT_ENABLED: 'TRUE',
  };

  const cfg = Object.assign({}, defaults);
  const holidays = new Set();

  if (sheet && sheet.getLastRow() >= COLS.CFG.START_ROW) {
    const numRows = sheet.getLastRow() - COLS.CFG.START_ROW + 1;
    const cfgRange = sheet.getRange(COLS.CFG.START_ROW, 1, numRows, 6);
    const values = cfgRange.getValues();
    const display = cfgRange.getDisplayValues ? cfgRange.getDisplayValues() : values;
    for (let i = 0; i < values.length; i++) {
      const k = String(values[i][0] || '').trim();
      const v = values[i][1];
      if (k) {
        if (v instanceof Date && v.getFullYear() < 1901) {
          cfg[k] = String(display[i][1] || '').trim(); // time-only cell, e.g. "9:30:00"
        } else if (v instanceof Date) {
          cfg[k] = formatDateTimeValue_(v, cfg.TIMEZONE);
        } else {
          cfg[k] = v === null || v === undefined ? '' : String(v).trim();
        }
      }
      const hDate = values[i][4];
      if (hDate) {
        holidays.add(normalizeDateStr_(hDate, cfg.TIMEZONE));
      }
    }
  }

  cfg.workDayNumbers = parseWorkDays_(cfg.WORK_DAYS);
  cfg.holidays = holidays;
  cfg.dryRun = toBool_(cfg.DRY_RUN_EMAIL);
  cfg.preDueEnabled = toBool_(cfg.PRE_DUE_REMINDER_ENABLED);
  cfg.preDueHours = Number(cfg.PRE_DUE_REMINDER_HOURS || 1);
  cfg.l2RepeatHours = Number(cfg.L2_REPEAT_REMINDER_HOURS || 0);
  cfg.keepRecentCompletedDays = Number(cfg.KEEP_RECENT_COMPLETED_DAYS || 2);
  cfg.autoSyncWorkspace = toBool_(cfg.AUTO_SYNC_WORKSPACE);
  cfg.workStartMinutes = parseHHMMToMinutes_(cfg.WORK_START_HOUR, 9 * 60 + 30);
  cfg.workEndMinutes = parseHHMMToMinutes_(cfg.WORK_END_HOUR, 18 * 60 + 30);
  return cfg;
}

/**
 * Updates a single key in the Config sheet.
 */
function setConfigValue_(ss, key, value) {
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow >= COLS.CFG.START_ROW) {
    const keys = sheet.getRange(COLS.CFG.START_ROW, 1, lastRow - COLS.CFG.START_ROW + 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        sheet.getRange(COLS.CFG.START_ROW + i, 2).setValue(value);
        return;
      }
    }
  }
  sheet.appendRow([key, value, 'Auto-added by script']);
}

function getSheetOrThrow_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Missing required sheet: ' + name);
  return sh;
}
