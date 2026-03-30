function getActiveSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function normalizeText_(value) {
  return String(value == null ? '' : value).trim();
}

function normalizePersonName_(value) {
  return normalizeText_(value).replace(/\s+/g, '');
}

function normalizeSlackId_(value) {
  return normalizeText_(value).replace(/[<@>]/g, '');
}

function extractSpreadsheetId_(urlOrId) {
  const raw = normalizeText_(urlOrId);
  if (!raw) return '';
  if (/^[a-zA-Z0-9-_]+$/.test(raw)) return raw;
  const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return match ? match[1] : '';
}

function isSpreadsheetErrorText_(value) {
  return /^#(?:REF!|N\/A|VALUE!|ERROR!|DIV\/0!|NAME\?|NUM!|NULL!)$/i.test(normalizeText_(value));
}

function columnLetterToNumber_(letter) {
  const text = normalizeText_(letter).toUpperCase();
  if (!/^[A-Z]+$/.test(text)) return NaN;
  let result = 0;
  for (let i = 0; i < text.length; i++) {
    result = result * 26 + (text.charCodeAt(i) - 64);
  }
  return result;
}

function numberToColumnLetter_(number) {
  let current = Number(number);
  if (!current || current < 1) return '';
  let result = '';
  while (current > 0) {
    const remainder = (current - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    current = Math.floor((current - 1) / 26);
  }
  return result;
}

function isTaskSourceSheetName_(name) {
  const normalized = normalizeText_(name);
  if (!normalized) return false;
  return [
    APP_CONFIG.SETTINGS_SHEET_NAME,
    APP_CONFIG.TEMPLATE_SHEET_NAME,
    APP_CONFIG.STATE_SHEET_NAME
  ].indexOf(normalized) === -1;
}

function isValidDateObject_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function formatYmd_(date) {
  return Utilities.formatDate(date, APP_CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function formatTimestamp_(date) {
  return Utilities.formatDate(date, APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function extractYmdFromTimestamp_(value) {
  const text = normalizeText_(value);
  const match = text.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : '';
}

function formatReadableDeadline_(date) {
  if (!isValidDateObject_(date)) return '-';
  const weekdayMap = ['月', '火', '水', '木', '金', '土', '日'];
  const weekdayIndex = Number(Utilities.formatDate(date, APP_CONFIG.TIMEZONE, 'u')) - 1;
  return Utilities.formatDate(date, APP_CONFIG.TIMEZONE, 'M/d') + '(' + weekdayMap[weekdayIndex] + ')';
}

function parseScheduledTime_(value) {
  if (isValidDateObject_(value)) {
    return parseScheduledTime_(Utilities.formatDate(value, APP_CONFIG.TIMEZONE, 'HH:mm'));
  }

  if (typeof value === 'number' && isFinite(value)) {
    const totalMinutes = Math.round((((value % 1) + 1) % 1) * 24 * 60);
    return buildScheduledTimeParts_(Math.floor(totalMinutes / 60) % 24, totalMinutes % 60);
  }

  const text = normalizeText_(value);
  const match = text.match(/^([01]?\d|2[0-3]):([0-5]\d)$/);
  if (!match) return null;

  return buildScheduledTimeParts_(Number(match[1]), Number(match[2]));
}

function buildScheduledTimeParts_(hour, minute) {
  if ([0, 15, 30, 45].indexOf(minute) === -1) return null;
  return {
    hour: Number(hour),
    minute: Number(minute),
    normalized: ('0' + hour).slice(-2) + ':' + ('0' + minute).slice(-2)
  };
}

function isFridayJst_(date) {
  return Utilities.formatDate(date || new Date(), APP_CONFIG.TIMEZONE, 'u') === '5';
}

function parseYmdAsUtcDate_(ymd) {
  const text = normalizeText_(ymd);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) return null;
  return new Date(text + 'T00:00:00Z');
}

function diffDaysBetweenYmd_(fromYmd, toYmd) {
  const fromDate = parseYmdAsUtcDate_(fromYmd);
  const toDate = parseYmdAsUtcDate_(toYmd);
  if (!fromDate || !toDate) return NaN;
  return Math.round((toDate.getTime() - fromDate.getTime()) / 86400000);
}

function buildStateKey_(sheetName, taskCol) {
  return `${normalizeText_(sheetName)}|${Number(taskCol)}`;
}

function buildSnapshotHash_(sheetName, taskCol, taskName, deadlineYmd, fileUrl) {
  const raw = [
    normalizeText_(sheetName),
    String(Number(taskCol)),
    normalizeText_(taskName),
    normalizeText_(deadlineYmd),
    normalizeText_(fileUrl)
  ].join('|');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw);
  return digest.map(function(byte) {
    const normalized = (byte + 256) % 256;
    return ('0' + normalized.toString(16)).slice(-2);
  }).join('');
}

function estimateTextBytes_(text) {
  const normalized = normalizeText_(text);
  return encodeURIComponent(normalized).replace(/%[0-9A-F]{2}/gi, 'x').length;
}

function ensureSheetHeaders_(sheet, headers) {
  const width = headers.length;
  const existing = sheet.getLastColumn() >= width
    ? sheet.getRange(1, 1, 1, width).getDisplayValues()[0]
    : [];
  const changed = headers.some(function(header, index) {
    return normalizeText_(existing[index]) !== header;
  });
  if (changed) {
    sheet.getRange(1, 1, 1, width).setValues([headers]);
  }
}

function buildHeaderMap_(headers) {
  const map = new Map();
  headers.forEach(function(header, index) {
    map.set(String(header), index);
  });
  return map;
}

function showInfoAlert_(title, message) {
  SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
}

function toast_(message, title) {
  getActiveSpreadsheet_().toast(message, title || APP_CONFIG.MENU_NAME, 5);
}

function createPerformanceTracker_(label) {
  const startedAt = Date.now();
  return {
    label: label,
    startedAt: startedAt,
    lastAt: startedAt
  };
}

function logPerformanceStep_(tracker, step, meta) {
  if (!tracker) return;
  const now = Date.now();
  const deltaMs = now - tracker.lastAt;
  const totalMs = now - tracker.startedAt;
  Logger.log(
    '[perf] ' + tracker.label +
    ' | ' + step +
    ' | +' + deltaMs + 'ms' +
    ' | total=' + totalMs + 'ms' +
    formatPerformanceMeta_(meta)
  );
  tracker.lastAt = now;
}

function finishPerformanceTracker_(tracker, meta) {
  if (!tracker) return 0;
  const now = Date.now();
  const totalMs = now - tracker.startedAt;
  Logger.log(
    '[perf] ' + tracker.label +
    ' | finished' +
    ' | total=' + totalMs + 'ms' +
    formatPerformanceMeta_(meta)
  );
  tracker.lastAt = now;
  return totalMs;
}

function formatPerformanceMeta_(meta) {
  if (!meta) return '';
  const parts = Object.keys(meta).filter(function(key) {
    return meta[key] != null && meta[key] !== '';
  }).map(function(key) {
    return key + '=' + meta[key];
  });
  return parts.length ? ' | ' + parts.join(' ') : '';
}

function withDocumentLock_(label, callback) {
  if (typeof LockService === 'undefined' || !LockService || typeof LockService.getDocumentLock !== 'function') {
    return callback();
  }

  let lock = null;
  const waitStartedAt = Date.now();
  let acquiredAt = 0;
  try {
    lock = LockService.getDocumentLock();
    if (!lock || typeof lock.tryLock !== 'function' || !lock.tryLock(APP_CONFIG.LOCK_TIMEOUT_MS)) {
      Logger.log((label || '処理') + ' のロック取得に失敗しました。');
      return null;
    }
    acquiredAt = Date.now();
    Logger.log('[perf] ' + (label || '処理') + ' | lock-acquired | wait=' + (acquiredAt - waitStartedAt) + 'ms');
  } catch (error) {
    Logger.log((label || '処理') + ' のロック取得エラー: ' + error.message);
    return null;
  }

  try {
    return callback();
  } finally {
    try {
      if (lock && typeof lock.releaseLock === 'function') {
        lock.releaseLock();
        Logger.log('[perf] ' + (label || '処理') + ' | lock-released | held=' + (Date.now() - acquiredAt) + 'ms');
      }
    } catch (_error) {}
  }
}
