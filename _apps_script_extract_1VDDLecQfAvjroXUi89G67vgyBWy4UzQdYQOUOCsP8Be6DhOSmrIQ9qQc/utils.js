function getActiveSpreadsheet_() {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSpreadsheet) {
    rememberBoundSpreadsheetId_(activeSpreadsheet);
    return activeSpreadsheet;
  }

  const properties = getScriptProperties_();
  const spreadsheetId = properties && typeof properties.getProperty === 'function'
    ? normalizeText_(properties.getProperty(APP_CONFIG.BOUND_SPREADSHEET_ID_PROPERTY_KEY))
    : '';

  if (spreadsheetId && typeof SpreadsheetApp.openById === 'function') {
    return SpreadsheetApp.openById(spreadsheetId);
  }

  throw new Error('対象スプレッドシートを取得できません。シートを一度開いてから再実行してください。');
}

function rememberBoundSpreadsheetId_(spreadsheet) {
  const spreadsheetId = getSpreadsheetId_(spreadsheet);
  if (!spreadsheetId) return;
  const properties = getScriptProperties_();
  if (!properties || typeof properties.setProperty !== 'function') return;
  properties.setProperty(APP_CONFIG.BOUND_SPREADSHEET_ID_PROPERTY_KEY, spreadsheetId);
}

function getSpreadsheetId_(spreadsheet) {
  if (!spreadsheet) return '';
  if (typeof spreadsheet.getId === 'function') {
    return normalizeText_(spreadsheet.getId());
  }
  if (typeof spreadsheet.getUrl === 'function') {
    return extractSpreadsheetId_(spreadsheet.getUrl());
  }
  return '';
}

function getScriptProperties_() {
  if (PropertiesService && typeof PropertiesService.getScriptProperties === 'function') {
    return PropertiesService.getScriptProperties();
  }
  return PropertiesService.getDocumentProperties();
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
    APP_CONFIG.LEGACY_STATE_SHEET_NAME
  ].indexOf(normalized) === -1;
}

function isValidDateObject_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function formatYmd_(date) {
  return Utilities.formatDate(date, APP_CONFIG.TIMEZONE, 'yyyy-MM-dd');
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

function buildTaskSlotKey_(sheetName, taskCol) {
  return normalizeText_(sheetName) + '|' + Number(taskCol);
}

function buildTaskSignature_(taskName, deadlineYmd, fileUrl) {
  return [
    normalizeText_(taskName),
    normalizeText_(deadlineYmd),
    normalizeText_(fileUrl)
  ].join('|');
}

function digestText_(text) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, normalizeText_(text));
  return digest.map(function(byte) {
    const normalized = (byte + 256) % 256;
    return ('0' + normalized.toString(16)).slice(-2);
  }).join('');
}

function buildKnownPropertyKey_(sheetName, taskCol) {
  return APP_CONFIG.KNOWN_PREFIX + buildTaskSlotKey_(sheetName, taskCol);
}

function buildSentPropertyKey_(task, notifyType, todayYmd) {
  let key = APP_CONFIG.SENT_PREFIX +
    normalizeText_(task.sheetName) + '|' +
    Number(task.taskCol) + '|' +
    task.signatureDigest + '|' +
    notifyType;

  if (notifyType === NOTIFY_TYPES.OVERDUE) {
    key += '|' + todayYmd;
  }
  return key;
}

function isKnownPropertyKey_(key) {
  return normalizeText_(key).indexOf(APP_CONFIG.KNOWN_PREFIX) === 0;
}

function isSentPropertyKey_(key) {
  return normalizeText_(key).indexOf(APP_CONFIG.SENT_PREFIX) === 0;
}

function parseSlotKeyFromKnownPropertyKey_(key) {
  return normalizeText_(key).slice(APP_CONFIG.KNOWN_PREFIX.length);
}

function parseSentPropertyKey_(key) {
  const parts = normalizeText_(key).split('|');
  if (parts.length < 5 || parts[0] !== 'sent') return null;
  return {
    slotKey: parts[1] + '|' + parts[2],
    signatureDigest: parts[3]
  };
}

function loadNotificationState_() {
  const properties = getScriptProperties_();
  const rawProperties = typeof properties.getProperties === 'function'
    ? properties.getProperties()
    : {};
  const knownBySlot = new Map();
  const sentKeys = new Set();

  Object.keys(rawProperties).forEach(function(key) {
    if (key === APP_CONFIG.KNOWN_INITIALIZED_PROPERTY_KEY) return;
    if (isKnownPropertyKey_(key)) {
      knownBySlot.set(parseSlotKeyFromKnownPropertyKey_(key), normalizeText_(rawProperties[key]));
      return;
    }
    if (isSentPropertyKey_(key)) {
      sentKeys.add(key);
    }
  });

  return {
    properties: properties,
    rawProperties: rawProperties,
    initialized: normalizeText_(rawProperties[APP_CONFIG.KNOWN_INITIALIZED_PROPERTY_KEY]) === '1',
    knownBySlot: knownBySlot,
    sentKeys: sentKeys
  };
}

function persistNotificationState_(state, tasks, sentKeys) {
  const properties = state.properties || getScriptProperties_();
  const rawProperties = state.rawProperties || {};
  const currentTaskMap = new Map();
  tasks.forEach(function(task) {
    currentTaskMap.set(task.slotKey, task);
  });

  Object.keys(rawProperties).forEach(function(key) {
    if (isKnownPropertyKey_(key)) {
      const slotKey = parseSlotKeyFromKnownPropertyKey_(key);
      if (!currentTaskMap.has(slotKey) && typeof properties.deleteProperty === 'function') {
        properties.deleteProperty(key);
      }
      return;
    }

    if (isSentPropertyKey_(key)) {
      const parsed = parseSentPropertyKey_(key);
      if (!parsed) return;
      const currentTask = currentTaskMap.get(parsed.slotKey);
      if ((!currentTask || currentTask.signatureDigest !== parsed.signatureDigest) &&
          typeof properties.deleteProperty === 'function') {
        properties.deleteProperty(key);
      }
    }
  });

  currentTaskMap.forEach(function(task) {
    properties.setProperty(buildKnownPropertyKey_(task.sheetName, task.taskCol), task.signature);
  });

  sentKeys.forEach(function(key) {
    properties.setProperty(key, '1');
  });

  properties.setProperty(APP_CONFIG.KNOWN_INITIALIZED_PROPERTY_KEY, '1');
}

function ensureSheetSize_(sheet, requiredRows, requiredColumns) {
  if (sheet.getMaxRows() < requiredRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < requiredColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), requiredColumns - sheet.getMaxColumns());
  }
}

function showInfoAlert_(title, message) {
  SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
}

function toast_(message, title) {
  getActiveSpreadsheet_().toast(message, title || APP_CONFIG.MENU_NAME, 5);
}

function withDocumentLock_(label, callback) {
  if (typeof LockService === 'undefined' || !LockService || typeof LockService.getDocumentLock !== 'function') {
    return callback();
  }

  let lock = null;
  try {
    lock = LockService.getDocumentLock();
    if (!lock || typeof lock.tryLock !== 'function' || !lock.tryLock(APP_CONFIG.LOCK_TIMEOUT_MS)) {
      Logger.log((label || '処理') + ' のロック取得に失敗しました。');
      return null;
    }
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
      }
    } catch (_error) {}
  }
}

function loadMemberMap_(settings) {
  const memberMap = new Map();
  try {
    const spreadsheet = SpreadsheetApp.openById(settings.memberSpreadsheetId);
    const sheet = spreadsheet.getSheetByName(settings.memberSheetName);
    if (!sheet) return memberMap;

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return memberMap;

    const rowCount = lastRow - 1;
    const nameValues = sheet.getRange(2, settings.memberNameColumn, rowCount, 1).getDisplayValues();
    const slackValues = sheet.getRange(2, settings.memberSlackIdColumn, rowCount, 1).getDisplayValues();

    for (let index = 0; index < rowCount; index++) {
      const normalizedName = normalizePersonName_(nameValues[index][0]);
      const slackId = normalizeSlackId_(slackValues[index][0]);
      if (!normalizedName || !slackId) continue;
      memberMap.set(normalizedName, slackId);
    }
  } catch (error) {
    Logger.log('名簿シートの読み込みに失敗しました: ' + error.message);
  }

  return memberMap;
}

function resolveMentionLabel_(name, memberMap) {
  const slackId = memberMap.get(normalizePersonName_(name));
  return slackId ? '<@' + slackId + '>' : name;
}

function sendSlackMessage_(webhookUrl, payload) {
  const response = UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const statusCode = response.getResponseCode();
  return {
    ok: statusCode >= 200 && statusCode < 300,
    statusCode: statusCode,
    body: typeof response.getContentText === 'function' ? response.getContentText() : ''
  };
}
