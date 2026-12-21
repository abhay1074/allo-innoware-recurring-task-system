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
