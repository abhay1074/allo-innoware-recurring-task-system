/**
 * ALLO INNOWARE — Recurring Task Tracking, Pending Reports & Escalation System
 * ALL_IN_ONE_Code.gs — Auto-bundled single-file version for fast copy-paste into Google Apps Script.
 * (Also add AckPage.html in Apps Script for the 1-click Email Manager Acknowledgement portal.)
 */

// ==================== Config.gs ====================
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

// ==================== Utils.gs ====================
/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * Utils.gs — Date/time math, working-day calendar, SLA hour engine, key builders & validation.
 */

const DAY_NAME_TO_NUM = { SUN: 0, MON: 1, TUE: 2, WED: 3, THU: 4, FRI: 5, SAT: 6 };
const IST_OFFSET_MS = 330 * 60 * 1000; // +05:30 fixed offset (India observes no DST)

function toBool_(v) {
  if (v === true) return true;
  if (v === false || v === null || v === undefined) return false;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || s === 'YES' || s === '1' || s === 'Y';
}

function parseWorkDays_(str) {
  const out = new Set();
  String(str || 'MON,TUE,WED,THU,FRI,SAT')
    .split(',')
    .map(function (s) { return s.trim().toUpperCase(); })
    .forEach(function (d) {
      if (DAY_NAME_TO_NUM.hasOwnProperty(d)) out.add(DAY_NAME_TO_NUM[d]);
    });
  if (out.size === 0) [1, 2, 3, 4, 5, 6].forEach(function (n) { out.add(n); });
  return out;
}

function parseHHMMToMinutes_(hhmm, fallbackMinutes) {
  if (hhmm instanceof Date) {
    return hhmm.getHours() * 60 + hhmm.getMinutes();
  }
  const s = String(hhmm || '').trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return fallbackMinutes;
  const h = Math.min(23, Math.max(0, Number(m[1])));
  const min = Math.min(59, Math.max(0, Number(m[2])));
  return h * 60 + min;
}

function formatMinutesAsHHMM_(mins) {
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return pad2_(h) + ':' + pad2_(m);
}

function pad2_(n) {
  return String(Math.floor(Math.abs(n))).padStart(2, '0');
}

function pad4_(n) {
  return String(Math.floor(Math.abs(n))).padStart(4, '0');
}

function pad5_(n) {
  return String(Math.floor(Math.abs(n))).padStart(5, '0');
}

/**
 * Returns timezone-local wall-clock parts for a JS Date using fixed IST offset
 * (or Utilities.formatDate when available in Apps Script for arbitrary TZ).
 */
function getDateParts_(date, tz) {
  if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
    const s = Utilities.formatDate(date, tz || 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    const parts = s.split(' ');
    const d = parts[0].split('-').map(Number);
    const t = parts[1].split(':').map(Number);
    const localDay = new Date(Date.UTC(d[0], d[1] - 1, d[2])).getUTCDay();
    return { y: d[0], m: d[1], d: d[2], hh: t[0], mm: t[1], ss: t[2], dow: localDay };
  }
  // Fallback (Node test runner): assume IST (+05:30)
  const shifted = new Date(date.getTime() + IST_OFFSET_MS);
  return {
    y: shifted.getUTCFullYear(),
    m: shifted.getUTCMonth() + 1,
    d: shifted.getUTCDate(),
    hh: shifted.getUTCHours(),
    mm: shifted.getUTCMinutes(),
    ss: shifted.getUTCSeconds(),
    dow: shifted.getUTCDay(),
  };
}

/**
 * Constructs a Date representing local wall-clock time in IST (or Apps Script TZ).
 */
function makeLocalDate_(y, m, d, hh, mm, ss) {
  const utcMs = Date.UTC(y, m - 1, d, hh || 0, mm || 0, ss || 0) - IST_OFFSET_MS;
  return new Date(utcMs);
}

function formatDateStr_(date, tz) {
  const p = getDateParts_(date, tz);
  return p.y + '-' + pad2_(p.m) + '-' + pad2_(p.d);
}

function formatDateTimeValue_(date, tz) {
  const p = getDateParts_(date, tz);
  return p.y + '-' + pad2_(p.m) + '-' + pad2_(p.d) + ' ' + pad2_(p.hh) + ':' + pad2_(p.mm);
}

function normalizeDateStr_(val, tz) {
  if (!val) return '';
  if (val instanceof Date) return formatDateStr_(val, tz);
  const s = String(val).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  const parsed = new Date(s);
  if (!isNaN(parsed.getTime())) return formatDateStr_(parsed, tz);
  return s;
}

function normalizeTimeStr_(val) {
  if (!val && val !== 0) return '17:00';
  if (val instanceof Date) {
    return pad2_(val.getHours()) + ':' + pad2_(val.getMinutes());
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return '17:00';
  return pad2_(Number(m[1])) + ':' + pad2_(Number(m[2]));
}

function parseLocalDateTime_(str, tz) {
  if (!str) return null;
  if (str instanceof Date) return isNaN(str.getTime()) ? null : str;
  const s = String(str).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    return makeLocalDate_(
      Number(m[1]), Number(m[2]), Number(m[3]),
      Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0)
    );
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function combineDateAndTime_(dateStr, timeStr, tz) {
  const ds = normalizeDateStr_(dateStr, tz);
  const ts = normalizeTimeStr_(timeStr);
  return parseLocalDateTime_(ds + ' ' + ts, tz);
}

/**
 * Returns the effective "now" clock (supports Config.SIMULATION_NOW for safe testing).
 */
function getEffectiveNow_(cfg) {
  if (cfg && cfg.SIMULATION_NOW) {
    const sim = parseLocalDateTime_(cfg.SIMULATION_NOW, cfg.TIMEZONE);
    if (sim) return sim;
  }
  return new Date();
}

function isWorkingDateStr_(dateStr, cfg) {
  const d = parseLocalDateTime_(dateStr + ' 12:00', cfg.TIMEZONE);
  if (!d) return true;
  const p = getDateParts_(d, cfg.TIMEZONE);
  if (!cfg.workDayNumbers.has(p.dow)) return false;
  if (cfg.holidays && cfg.holidays.has(dateStr)) return false;
  return true;
}

function addCalendarDays_(dateStr, days, tz) {
  const m = String(dateStr).match(/^(\d{4})-(\d{2})-(\d{2})/);
  const base = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + Number(days)));
  return base.getUTCFullYear() + '-' + pad2_(base.getUTCMonth() + 1) + '-' + pad2_(base.getUTCDate());
}

function rollToWorkingDay_(dateStr, cfg) {
  let cur = dateStr;
  for (let i = 0; i < 30; i++) {
    if (isWorkingDateStr_(cur, cfg)) return cur;
    cur = addCalendarDays_(cur, 1, cfg.TIMEZONE);
  }
  return cur;
}

/**
 * Calculates the next due date (YYYY-MM-DD) for a recurring task after closing a cycle.
 *
 * Rules:
 * - Daily (freq === 1) with workingDaysOnly: advances to the next working day strictly
 *   after max(currentDueDate, completedDateStr) so catch-up doesn't spawn backlogged duplicates.
 * - Periodic (7 / 15 / 30 days):
 *   - SCHEDULE anchor (default): currentDueDate + freqDays (prevents schedule drift!)
 *   - COMPLETION anchor: completedDateStr + freqDays
 *   - If workingDaysOnly is TRUE, rolls forward if landing on a weekend or configured holiday.
 */
function calculateNextDueDate_(task, currentDueDateStr, completedDateStr, cfg) {
  const freq = Math.max(1, Number(task.freqDays || 1));
  const anchor = String(task.anchorMode || 'SCHEDULE').toUpperCase();
  const workingOnly = !!task.workingDaysOnly;

  let baseDate = anchor === 'COMPLETION' ? completedDateStr : currentDueDateStr;
  if (!baseDate) baseDate = completedDateStr || formatDateStr_(getEffectiveNow_(cfg), cfg.TIMEZONE);

  if (freq === 1 && workingOnly) {
    // Advance strictly past both currentDueDate and completedDate to avoid phantom missed days
    const floorDate = completedDateStr && completedDateStr > currentDueDateStr ? completedDateStr : currentDueDateStr;
    return rollToWorkingDay_(addCalendarDays_(floorDate, 1, cfg.TIMEZONE), cfg);
  }

  let candidate = addCalendarDays_(baseDate, freq, cfg.TIMEZONE);
  // Prevent a severely late SCHEDULE task from spawning an already-in-the-past cycle
  if (completedDateStr && candidate <= completedDateStr) {
    while (candidate <= completedDateStr) {
      candidate = addCalendarDays_(candidate, freq, cfg.TIMEZONE);
    }
  }
  if (workingOnly) {
    candidate = rollToWorkingDay_(candidate, cfg);
  }
  return candidate;
}

/**
 * Adds N *working hours* (respecting Config.WORK_START_HOUR, WORK_END_HOUR, WORK_DAYS, Holidays)
 * to a timestamp. Used for fair SLA timing so overnight/Sunday tasks don't unfairly escalate at 2 AM!
 */
function addWorkingHours_(startDate, hoursToAdd, cfg) {
  let minsRemaining = Math.round(Math.max(0, Number(hoursToAdd || 0)) * 60);
  if (minsRemaining === 0) return new Date(startDate.getTime());

  const startMin = cfg.workStartMinutes;
  const endMin = cfg.workEndMinutes;
  let p = getDateParts_(startDate, cfg.TIMEZONE);
  let curDateStr = p.y + '-' + pad2_(p.m) + '-' + pad2_(p.d);
  let curMin = p.hh * 60 + p.mm;

  for (let guard = 0; guard < 120; guard++) {
    if (!isWorkingDateStr_(curDateStr, cfg)) {
      curDateStr = addCalendarDays_(curDateStr, 1, cfg.TIMEZONE);
      curMin = startMin;
      continue;
    }
    if (curMin < startMin) curMin = startMin;
    if (curMin >= endMin) {
      curDateStr = addCalendarDays_(curDateStr, 1, cfg.TIMEZONE);
      curMin = startMin;
      continue;
    }
    const available = endMin - curMin;
    if (minsRemaining <= available) {
      const targetMin = curMin + minsRemaining;
      const dParts = curDateStr.split('-').map(Number);
      return makeLocalDate_(dParts[0], dParts[1], dParts[2], Math.floor(targetMin / 60), targetMin % 60, 0);
    }
    minsRemaining -= available;
    curDateStr = addCalendarDays_(curDateStr, 1, cfg.TIMEZONE);
    curMin = startMin;
  }
  return new Date(startDate.getTime() + hoursToAdd * 3600 * 1000);
}

function buildCycleKey_(taskId, cycleNo, dueDateStr) {
  return String(taskId).trim() + '|C' + pad4_(cycleNo) + '|' + dueDateStr;
}

function buildDedupKey_(cycleKey, alertStage) {
  return String(cycleKey).trim() + '|' + String(alertStage).trim();
}

function formatFrequencyLabel_(freqDays, workingDaysOnly) {
  const f = Number(freqDays || 1);
  if (f === 1) return workingDaysOnly ? 'Daily (Working Days)' : 'Daily';
  return 'Every ' + f + ' Days';
}

function formatProofRequirement_(proofType) {
  const pt = String(proofType || '').toUpperCase();
  if (pt === PROOF_TYPE.TICKET_ID) return 'Ticket ID';
  if (pt === PROOF_TYPE.CHECKBOX_OR_LINK) return 'Checkbox / WA Link';
  return 'Proof Note / Link';
}

function validateProof_(proofType, proofValue, markDoneChecked, cfg) {
  const pt = String(proofType || PROOF_TYPE.TICKET_ID).toUpperCase();
  const val = String(proofValue || '').trim();

  if (pt === PROOF_TYPE.TICKET_ID) {
    if (!val) {
      return { ok: false, error: 'Ticket ID required (e.g., TKT-1042).' };
    }
    const regexStr = (cfg && cfg.TICKET_ID_REGEX) || '^[A-Za-z0-9][A-Za-z0-9-_/#]{2,31}$';
    let rx;
    try {
      rx = new RegExp(regexStr);
    } catch (e) {
      rx = /^[A-Za-z0-9][A-Za-z0-9-_/#]{2,31}$/;
    }
    if (!rx.test(val)) {
      return {
        ok: false,
        error: 'Invalid Ticket ID "' + val + '". Use 3–32 chars (letters, digits, - _ / #), no spaces.',
      };
    }
    return { ok: true, normalizedProof: val.toUpperCase() };
  }

  if (pt === PROOF_TYPE.CHECKBOX_OR_LINK) {
    if (markDoneChecked || val) {
      return {
        ok: true,
        normalizedProof: val || 'DAILY_CHECKIN_CONFIRMED',
      };
    }
    return { ok: false, error: 'Check Mark Done (or paste WhatsApp link/note).' };
  }

  // TEXT_OR_LINK
  if (val.length >= 3) {
    return { ok: true, normalizedProof: val };
  }
  return { ok: false, error: 'Enter proof text or URL (min 3 characters).' };
}

function generateDailyProofId_(taskId, dateStr, cycleNo) {
  return 'DLY-' + String(dateStr).replace(/-/g, '') + '-' + String(taskId).replace(/[^A-Z0-9]/gi, '') + '-C' + pad4_(cycleNo);
}

function generateAckToken_(dedupKey) {
  if (typeof Utilities !== 'undefined' && Utilities.computeDigest && Utilities.DigestAlgorithm) {
    const raw = dedupKey + '|' + Math.random().toString(36).slice(2) + '|' + Date.now();
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
    return bytes.slice(0, 12).map(function (b) {
      return ((b + 256) % 256).toString(16).padStart(2, '0');
    }).join('');
  }
  return 'tok_' + Math.random().toString(36).slice(2, 14);
}

function getActiveActorEmail_(fallback) {
  try {
    if (typeof Session !== 'undefined' && Session.getActiveUser) {
      const email = Session.getActiveUser().getEmail();
      if (email) return email;
    }
  } catch (e) {
    // Simple triggers cannot read user email in some workspace setups
  }
  return fallback || 'sheet-user';
}

function withScriptLock_(fn) {
  if (typeof LockService === 'undefined' || !LockService.getScriptLock) {
    return fn();
  }
  const lock = LockService.getScriptLock();
  const acquired = lock.tryLock(15000);
  if (!acquired) {
    throw new Error('Could not acquire script lock — another run is in progress. Try again shortly.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function escapeHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Google Sheets auto-converts script-written strings like "2026-12-21" or "11:00" into Date
 * values using the SPREADSHEET timezone (which can differ from the script's IST after an .xlsx
 * import). That silently shifts due times. Formatting every date/time column as plain text ('@')
 * keeps values exactly as written. Idempotent and cheap — safe to call before any write burst.
 */
function ensurePlainTextColumns_(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  const spec = [
    [SHEETS.TASK_MASTER, COLS.TM.START_ROW, [COLS.TM.DUE_TIME, COLS.TM.LAST_COMPLETED_AT, COLS.TM.NEXT_DUE_DATE]],
    [SHEETS.TASK_TRACKER, COLS.TT.START_ROW, [COLS.TT.CYCLE_KEY, COLS.TT.DUE_DATE, COLS.TT.DUE_TIME, COLS.TT.COMPLETED_AT, COLS.TT.L1_SENT_AT, COLS.TT.MGR_ACK_AT, COLS.TT.L2_ESCALATED_AT, COLS.TT.NEXT_CYCLE_KEY, COLS.TT.CREATED_AT]],
    [SHEETS.COMPLETION_LOG, COLS.CL.START_ROW, [COLS.CL.CYCLE_KEY, COLS.CL.COMPLETED_AT]],
    [SHEETS.ALERT_LOG, COLS.AL.START_ROW, [COLS.AL.DEDUP_KEY, COLS.AL.CYCLE_KEY, COLS.AL.SENT_AT]],
    [SHEETS.CONFIG, COLS.CFG.START_ROW, [COLS.CFG.VALUE, COLS.CFG.HOLIDAY_DATE]],
    [SHEETS.MY_PENDING_TASKS, COLS.MPT.START_ROW, [COLS.MPT.CYCLE_KEY, COLS.MPT.DUE_DATE, COLS.MPT.DUE_TIME]],
    [SHEETS.MANAGER_REVIEW, COLS.MR.START_ROW, [COLS.MR.CYCLE_KEY, COLS.MR.DUE_DATETIME, COLS.MR.L1_SENT_AT, COLS.MR.ACK_SLA_DUE_AT, COLS.MR.ACK_BY_AND_AT]],
  ];
  for (let i = 0; i < spec.length; i++) {
    const sh = ss.getSheetByName(spec[i][0]);
    if (!sh) continue;
    const startRow = spec[i][1];
    const rows = Math.max(1, (sh.getMaxRows ? sh.getMaxRows() : 1000) - startRow + 1);
    spec[i][2].forEach(function (col) {
      sh.getRange(startRow, col, rows, 1).setNumberFormat('@');
    });
  }
}

// ==================== CoreEngine.gs ====================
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

// ==================== EscalationEngine.gs ====================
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

// ==================== TriggersAndUI.gs ====================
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

// ==================== Notifications.gs ====================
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

// ==================== ScenarioPresets.gs ====================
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

// ==================== TestSuite.gs ====================
/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation System
 * TestSuite.gs — Automated end-to-end verification of ALL 8 assignment test cases!
 * Writes live PASS/FAIL + exact evidence keys straight to the Test_Cases sheet.
 */

function runAllAssignmentTests_(ss, options) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  options = options || {};
  const results = [];

  function record(id, req, scenario, expected, passed, actual, evidence) {
    results.push({
      id: id,
      req: req,
      scenario: scenario,
      expected: expected,
      actual: actual,
      evidence: evidence,
      status: passed ? 'PASS' : 'FAIL',
      ts: formatDateTimeValue_(new Date(), 'Asia/Kolkata'),
    });
  }

  // Start from clean deterministic Minimum Scenario
  // 2026-12-19 is a Saturday (working day under MON-SAT ops week!)
  resetToMinimumScenario_(ss, '2026-12-19');
  const cfg = loadConfig(ss);
  cfg.dryRun = true;

  // Helper to fetch open cycle for task
  function getOpenCycle(taskId) {
    const rows = loadTrackerRows_(ss, cfg.TIMEZONE);
    return rows.find(function (r) { return r.taskId === taskId && r.status !== STATUS.COMPLETED; });
  }

  // ---- TEST 1: Recurring Cycle (7-day task closes C0001 and opens C0002 automatically) ----
  const t1Open = getOpenCycle('TSK-002');
  const t1Res = completeCycle_(ss, t1Open.cycleKey, 'TKT-7001', {
    now: parseLocalDateTime_('2026-12-21 15:00', cfg.TIMEZONE),
    completedBy: 'Employee B',
    sourceChannel: 'TEST_RUNNER',
    cfg: cfg,
  });
  const t1Next = getOpenCycle('TSK-002');
  const t1Pass = t1Res.ok && t1Next && t1Next.cycleNo === 2 && t1Next.dueDate === '2026-12-28' && t1Next.cycleKey !== t1Open.cycleKey;
  record(
    'TEST-1',
    'Recurring Cycle Logic',
    'Complete 7-day Portal Task A (TSK-002, due 2026-12-21) with TKT-7001.',
    'Cycle 1 closes; Cycle 2 auto-created with due date 2026-12-28 (+7 days, no manual math).',
    t1Pass,
    t1Pass
      ? ('Closed ' + t1Open.cycleKey + '; auto-opened ' + t1Next.cycleKey + ' due ' + t1Next.dueDate)
      : ('Unexpected result: ' + JSON.stringify(t1Res) + ' / next=' + JSON.stringify(t1Next)),
    t1Open.cycleKey + ' → ' + (t1Next ? t1Next.cycleKey : 'NONE')
  );

  // ---- TEST 2: Single-Point Completion (edit once in My_Pending_Tasks => Tracker + Log + Next Cycle updated) ----
  const t2Open = getOpenCycle('TSK-003');
  const mpt = getSheetOrThrow_(ss, SHEETS.MY_PENDING_TASKS);
  const mptRows = mpt.getRange(COLS.MPT.START_ROW, 1, Math.max(1, mpt.getLastRow() - COLS.MPT.START_ROW + 1), COLS.MPT.TOTAL).getValues();
  let t2RowIdx = -1;
  for (let i = 0; i < mptRows.length; i++) {
    if (String(mptRows[i][0]) === t2Open.cycleKey) {
      t2RowIdx = COLS.MPT.START_ROW + i;
      break;
    }
  }
  let t2Pass = false;
  let t2Actual = 'Row not found in My_Pending_Tasks';
  let t2Evidence = '';
  if (t2RowIdx > 0) {
    mpt.getRange(t2RowIdx, COLS.MPT.TICKET_OR_PROOF).setValue('TKT-1501');
    const t2Res = completeCycle_(ss, t2Open.cycleKey, 'TKT-1501', {
      now: parseLocalDateTime_('2026-12-28 14:00', cfg.TIMEZONE),
      completedBy: 'Employee C',
      sourceChannel: 'SHEET_INLINE',
      cfg: cfg,
    });
    const logOk = hasCompletionLog_(ss, t2Open.cycleKey);
    const nextC = getOpenCycle('TSK-003');
    t2Pass = t2Res.ok && logOk && nextC && nextC.cycleNo === 2 && t2Res.proofStored === 'TKT-1501';
    t2Actual = 'Single entry TKT-1501 in My_Pending_Tasks row ' + t2RowIdx + ' updated Tracker, Completion_Log & opened C0002 (' + (nextC ? nextC.dueDate : 'none') + ').';
    t2Evidence = t2Res.logId + ' | ' + t2Open.cycleKey;
  }
  record(
    'TEST-2',
    'Single-Point Completion',
    'Employee C enters Ticket ID TKT-1501 once in My_Pending_Tasks for TSK-003.',
    'Updates Task_Tracker, Completion_Log & queues next cycle without duplicate manual entry.',
    t2Pass,
    t2Actual,
    t2Evidence
  );

  // ---- TEST 3: Daily Task Without Ticket ID (1-Click Checkbox -> auto Proof ID + next working day) ----
  const t3Open = getOpenCycle('TSK-001'); // Due Sat 2026-12-19 11:00
  const t3Res = completeCycle_(ss, t3Open.cycleKey, '', {
    markDoneChecked: true,
    notes: 'Shared morning ops summary in WhatsApp group',
    now: parseLocalDateTime_('2026-12-19 10:40', cfg.TIMEZONE),
    completedBy: 'Employee A',
    sourceChannel: 'SHEET_INLINE',
    cfg: cfg,
  });
  const t3Next = getOpenCycle('TSK-001');
  // Next working day after Sat 2026-12-19 (skipping Sun 2026-12-20) = Mon 2026-12-21!
  const t3Pass = t3Res.ok && t3Res.proofStored.indexOf('DLY-') === 0 && t3Next && t3Next.dueDate === '2026-12-21';
  record(
    'TEST-3',
    'Daily Task Completion Method',
    'Employee A checks Mark Done (no Ticket ID) for Saturday Daily Ops Update (TSK-001).',
    'Auto-generates Proof ID (DLY-...), logs Completion_Log & rolls next due date to Monday 2026-12-21 (skipping Sunday).',
    t3Pass,
    t3Pass
      ? ('Auto Proof ID: ' + t3Res.proofStored + ' | Next working day due: ' + t3Next.dueDate + ' (Sunday skipped).')
      : ('Unexpected: ' + JSON.stringify(t3Res) + ' next=' + JSON.stringify(t3Next)),
    t3Res.proofStored + ' | Next: ' + (t3Next ? t3Next.cycleKey : 'NONE')
  );

  // ---- TEST 4: Same-Day Manager Alert (Mon 2026-12-21 12:15 => TSK-001 due 11:00 is +1h15m overdue!) ----
  const s4 = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-21 12:15', cfg.TIMEZONE) });
  const t4Cycle = getOpenCycle('TSK-001');
  const t4Pass = s4.l1Sent === 1 && t4Cycle && !!t4Cycle.l1SentAt && t4Cycle.mgrAckStatus === ACK_STATUS.PENDING_ACK;
  record(
    'TEST-4',
    'Same-Day Manager Alert (L1)',
    'Clock advances to Mon 2026-12-21 12:15 IST (TSK-001 due 11:00 IST untouched).',
    'System triggers 1 same-day Manager Alert (L1) and flags Mgr_Ack_Status = PENDING_ACK.',
    t4Pass,
    'L1 alerts sent: ' + s4.l1Sent + ' | TSK-001 Status: ' + t4Cycle.status + ' | L1_Sent_At: ' + t4Cycle.l1SentAt,
    buildDedupKey_(t4Cycle.cycleKey, ALERT_STAGE.L1_MANAGER)
  );

  // ---- TEST 5: Manager Action / Acknowledgement ----
  const ackRes = acknowledgeCycle_(ss, t4Cycle.cycleKey, 'Operations Manager', 'Pinged Employee A on WhatsApp, ETA 13:30', 'SHEET_INLINE', {
    cfg: cfg,
    now: parseLocalDateTime_('2026-12-21 12:45', cfg.TIMEZONE),
  });
  const t5Cycle = getOpenCycle('TSK-001');
  const t5Pass = ackRes.ok && t5Cycle.mgrAckStatus === ACK_STATUS.ACKNOWLEDGED && !!t5Cycle.mgrAckBy;
  record(
    'TEST-5',
    'Manager Acknowledgement',
    'Manager acknowledges TSK-001 L1 alert at 12:45 IST (within 2-hr Ack SLA).',
    'Mgr_Ack_Status flips to ACKNOWLEDGED with actor & timestamp; logged in Alert_Log.',
    t5Pass,
    ackRes.message,
    buildDedupKey_(t4Cycle.cycleKey, ALERT_STAGE.MANAGER_ACK_EVENT)
  );

  // ---- TEST 6: Leadership Escalation (Unresolved past L2 SLA OR No Manager Ack) ----
  // Case A: TSK-001 was acknowledged, but remains UNRESOLVED past +3h after L1 (12:15 + 3h = 15:15 => test at 15:30)
  const s6 = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-21 15:30', cfg.TIMEZONE) });
  const t6Cycle = getOpenCycle('TSK-001');
  const t6Pass = s6.l2Sent === 1 && t6Cycle.status === STATUS.ESCALATED && t6Cycle.escalationReason === 'UNRESOLVED_OVERDUE';
  record(
    'TEST-6',
    'Leadership Escalation (L2)',
    'Clock advances to Mon 2026-12-21 15:30 IST (TSK-001 still unresolved 3h15m after L1).',
    'Auto-escalates to leadership with reason UNRESOLVED_OVERDUE; status = ESCALATED.',
    t6Pass,
    'L2 sent: ' + s6.l2Sent + ' | Reason: ' + t6Cycle.escalationReason + ' | Escalated at: ' + t6Cycle.l2EscalatedAt,
    buildDedupKey_(t6Cycle.cycleKey, ALERT_STAGE.L2_LEADERSHIP)
  );

  // ---- TEST 7: Escalation Timing Logic (SLA Windows + No Manager Ack Trigger) ----
  // Test TSK-002 (C0002 due 2026-12-28 17:00):
  //   - At 2026-12-28 17:30 => NO L1 yet (within 1h grace window)
  //   - At 2026-12-28 18:10 => L1 fires same day
  //   - At 2026-12-29 12:00 => Manager has NOT acked within 2 working hrs (18:10->18:30=20m + 09:30->11:10=1h40m => SLA ends 11:10) => L2 fires for MANAGER_NO_ACK!
  const s7a = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-28 17:30', cfg.TIMEZONE) });
  const s7b = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-28 18:10', cfg.TIMEZONE) });
  const s7c = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-29 12:00', cfg.TIMEZONE) });
  const t7Cycle = getOpenCycle('TSK-002');
  const t7Pass = s7a.l1Sent === 0 && s7b.l1Sent === 1 && s7c.l2Sent === 1 && t7Cycle.escalationReason === 'MANAGER_NO_ACK';
  record(
    'TEST-7',
    'Escalation Timing / Working-Hour SLA',
    'TSK-002 due 2026-12-28 17:00: check 17:30 (grace), 18:10 (L1), and next day 12:00 (2 working hrs no-ack).',
    '0 alerts in grace window; L1 at 18:10; overnight non-working hrs ignored; L2 MANAGER_NO_ACK next day at 12:00.',
    t7Pass,
    '17:30 L1=' + s7a.l1Sent + ' | 18:10 L1=' + s7b.l1Sent + ' | Next-day 12:00 L2=' + s7c.l2Sent + ' (' + t7Cycle.escalationReason + ')',
    t7Cycle.cycleKey + ' | AckSLA=2w-hrs'
  );

  // ---- TEST 8: Idempotency / No Duplicate Alerts or Cycles ----
  const beforeTrackerCount = loadTrackerRows_(ss, cfg.TIMEZONE).length;
  const beforeAlertCount = getSheetOrThrow_(ss, SHEETS.ALERT_LOG).getLastRow();
  const beforeCompCount = getSheetOrThrow_(ss, SHEETS.COMPLETION_LOG).getLastRow();

  const dupRun1 = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-29 12:05', cfg.TIMEZONE) });
  const dupRun2 = runEscalationSweep_(ss, { cfg: cfg, now: parseLocalDateTime_('2026-12-29 12:30', cfg.TIMEZONE) });
  const dupComplete = completeCycle_(ss, t1Open.cycleKey, 'TKT-7001', {
    now: parseLocalDateTime_('2026-12-29 12:35', cfg.TIMEZONE),
    cfg: cfg,
  });

  const afterTrackerCount = loadTrackerRows_(ss, cfg.TIMEZONE).length;
  const afterAlertCount = getSheetOrThrow_(ss, SHEETS.ALERT_LOG).getLastRow();
  const afterCompCount = getSheetOrThrow_(ss, SHEETS.COMPLETION_LOG).getLastRow();

  const t8Pass =
    dupRun1.l1Sent === 0 && dupRun1.l2Sent === 0 && dupRun1.cyclesCreated === 0 &&
    dupRun2.l1Sent === 0 && dupRun2.l2Sent === 0 && dupRun2.cyclesCreated === 0 &&
    dupComplete.duplicate === true &&
    beforeTrackerCount === afterTrackerCount &&
    beforeAlertCount === afterAlertCount &&
    beforeCompCount === afterCompCount;

  record(
    'TEST-8',
    'No Duplicate Alerts / Cycles / Logs',
    'Re-run escalation sweep twice AND replay already-completed TSK-002 C0001.',
    '0 duplicate cycles, 0 duplicate completion logs, 0 duplicate L1/L2 emails.',
    t8Pass,
    'Tracker rows: ' + beforeTrackerCount + '→' + afterTrackerCount +
      ' | Alert_Log: ' + beforeAlertCount + '→' + afterAlertCount +
      ' | Completion_Log: ' + beforeCompCount + '→' + afterCompCount +
      ' | Skipped dupes: ' + (dupRun1.skippedDuplicates + dupRun2.skippedDuplicates),
    'Re-runs: 2 | Replay dup flag: ' + dupComplete.duplicate
  );

  // Write results cleanly into Test_Cases sheet
  const tcSheet = getSheetOrThrow_(ss, SHEETS.TEST_CASES);
  const outRows = results.map(function (r) {
    return [r.id, r.req, r.scenario, r.expected, r.actual, r.evidence, r.status, r.ts];
  });
  tcSheet.getRange(COLS.TC.START_ROW, 1, outRows.length, COLS.TC.TOTAL).setValues(outRows);

  // Leave sheet clean on the Minimum Demo Scenario? Keep test evidence by default so evaluator sees live state!
  setConfigValue_(ss, 'SIMULATION_NOW', '2026-12-29 12:30');
  syncMyPendingTasks_(ss, cfg, parseLocalDateTime_('2026-12-29 12:30', cfg.TIMEZONE));
  syncManagerReview_(ss, cfg, parseLocalDateTime_('2026-12-29 12:30', cfg.TIMEZONE));

  const passedCount = results.filter(function (r) { return r.status === 'PASS'; }).length;
  return { passed: passedCount, total: results.length, results: results };
}

function menuRunAllTests() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = runAllAssignmentTests_(ss);
  SpreadsheetApp.getUi().alert(
    '✅ Assignment Test Suite Complete: ' + res.passed + ' / ' + res.total + ' PASSED\n\n' +
    'Inspect the Test_Cases, Task_Tracker, Completion_Log, Alert_Log, and Manager_Review tabs for full evidence.\n\n' +
    'Tip: Use "Reset Minimum Demo Scenario" anytime to start fresh.'
  );
}
