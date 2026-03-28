// 共通ユーティリティCode

/** 共通ユーティリティ群 **/

function getActive_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function shouldShowDedupedErrorAlert_(key, ttlSec) {
  const dedupeKey = String(key || '').trim();
  if (!dedupeKey) return true;
  const ttl = Number(ttlSec || 0);
  if (!isFinite(ttl) || ttl <= 0) return true;

  const cache = getCacheServiceSafe_();
  if (!cache || typeof cache.get !== 'function' || typeof cache.put !== 'function') return true;

  const cacheKey = `notify:error_alert:${dedupeKey}`;
  try {
    if (cache.get(cacheKey)) return false;
    cache.put(cacheKey, '1', Math.max(1, Math.floor(ttl)));
    return true;
  } catch (_) {
    return true;
  }
}

function shouldShowErrorAlert_(message, options) {
  const opts = options || {};
  if (opts.modal === true) return true;
  if (opts.modal === false) return false;

  const mode = String(APP_CONFIG.ERROR_ALERT_MODE || 'NONE').trim().toUpperCase();
  if (mode === 'ALWAYS') return true;
  if (mode !== 'DEDUPED') return false;

  const dedupeKey = String(opts.dedupeKey || message || '').trim();
  const dedupeSec = Number(opts.dedupeSec || APP_CONFIG.ERROR_ALERT_DEDUP_SEC || 0);
  return shouldShowDedupedErrorAlert_(dedupeKey, dedupeSec);
}

function notifyUser_(message, level, options) {
  const type = String(level || 'INFO').toUpperCase();
  const opts = options || {};
  const toastSecRaw = Number(opts.toastSec);
  const toastSec = (isFinite(toastSecRaw) && toastSecRaw > 0) ? Math.floor(toastSecRaw) : 5;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && typeof ss.toast === 'function') ss.toast(message, type, toastSec);
  } catch (e) {}

  if (type === 'ERROR' && shouldShowErrorAlert_(message, opts)) {
    try {
      SpreadsheetApp.getUi().alert(message);
    } catch (e) {}
  }
  try { Logger.log(`[${type}] ${message}`); } catch (e) {}
  if (typeof console !== 'undefined') {
    const logFn = (type === 'ERROR' && console.error) ? console.error : console.log;
    if (logFn) logFn(`[${type}] ${message}`);
  }
}

function getDocumentPropertiesSafe_() {
  try {
    if (typeof PropertiesService !== 'undefined' &&
      PropertiesService &&
      typeof PropertiesService.getDocumentProperties === 'function') {
      return PropertiesService.getDocumentProperties();
    }
  } catch (_) {}
  return null;
}

function getCacheServiceSafe_() {
  try {
    if (typeof CacheService === 'undefined' || !CacheService) return null;
    if (typeof CacheService.getDocumentCache === 'function') {
      return CacheService.getDocumentCache();
    }
    if (typeof CacheService.getScriptCache === 'function') {
      return CacheService.getScriptCache();
    }
  } catch (_) {}
  return null;
}

function getRuntimeCacheTtlSec_() {
  const ttl = Number(APP_CONFIG.PERF_RUNTIME_CACHE_TTL_SEC || 0);
  if (!isFinite(ttl) || ttl <= 0) return 0;
  return Math.floor(ttl);
}

function getCachedJson_(key) {
  const cache = getCacheServiceSafe_();
  if (!cache || typeof cache.get !== 'function') return null;
  try {
    const raw = cache.get(String(key || ''));
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (_) {
    return null;
  }
}

function setCachedJson_(key, value, ttlSec) {
  const cache = getCacheServiceSafe_();
  if (!cache || typeof cache.put !== 'function') return false;
  try {
    const ttl = Number(ttlSec || getRuntimeCacheTtlSec_());
    if (!isFinite(ttl) || ttl <= 0) return false;
    cache.put(String(key || ''), JSON.stringify(value), Math.floor(ttl));
    return true;
  } catch (_) {
    return false;
  }
}

function removeCachedValue_(key) {
  const cache = getCacheServiceSafe_();
  if (!cache || typeof cache.remove !== 'function') return false;
  try {
    cache.remove(String(key || ''));
    return true;
  } catch (_) {
    return false;
  }
}

function getMembersCacheVersion_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return '1';
  try {
    return String(props.getProperty('runtime_cache:members_version') || '1');
  } catch (_) {
    return '1';
  }
}

function bumpMembersCacheVersion_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.setProperty !== 'function') return;
  try {
    const current = Number(getMembersCacheVersion_() || '1');
    const next = isFinite(current) ? current + 1 : 1;
    props.setProperty('runtime_cache:members_version', String(next));
  } catch (_) {}
}

function clearRuntimeCache_() {
  removeCachedValue_('runtime_cache:cfg_load_all');
  removeCachedValue_('runtime_cache:active_rules');
  bumpMembersCacheVersion_();
}

function normalizeEnumByAlias_(value, aliasMap, defaultValue) {
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return defaultValue == null ? '' : defaultValue;
  const lower = raw.toLowerCase();
  for (const canonical in aliasMap) {
    if (!Object.prototype.hasOwnProperty.call(aliasMap, canonical)) continue;
    const aliases = aliasMap[canonical] || [];
    for (const alias of aliases) {
      const aliasText = String(alias == null ? '' : alias).trim();
      if (!aliasText) continue;
      if (raw === aliasText) return canonical;
      if (lower === aliasText.toLowerCase()) return canonical;
    }
  }
  return raw;
}

function normalizeConfigMode_(value) {
  return normalizeEnumByAlias_(value, {
    [CONFIG_OPTIONS.MODE.CENTRAL]: [CONFIG_OPTIONS.MODE.CENTRAL, 'central'],
    [CONFIG_OPTIONS.MODE.LOCAL]: [CONFIG_OPTIONS.MODE.LOCAL, 'local'],
    [CONFIG_OPTIONS.MODE.NONE]: [CONFIG_OPTIONS.MODE.NONE, 'none']
  }, CONFIG_OPTIONS.MODE.CENTRAL);
}

function normalizeNotifyTiming_(value) {
  return normalizeEnumByAlias_(value, {
    [CONFIG_OPTIONS.NOTIFY_TIMING.IMMEDIATE]: [CONFIG_OPTIONS.NOTIFY_TIMING.IMMEDIATE, 'immediate'],
    [CONFIG_OPTIONS.NOTIFY_TIMING.MORNING]: [CONFIG_OPTIONS.NOTIFY_TIMING.MORNING, 'morning'],
    [CONFIG_OPTIONS.NOTIFY_TIMING.BOTH]: [CONFIG_OPTIONS.NOTIFY_TIMING.BOTH, 'both']
  }, CONFIG_OPTIONS.NOTIFY_TIMING.MORNING);
}

function normalizeRuleSourceType_(value) {
  return normalizeEnumByAlias_(value, {
    [RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX]: [RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX, 'tasks_matrix'],
    [RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS]: [RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS, 'manual_events']
  }, '');
}

function normalizeRuleTriggerType_(value) {
  return normalizeEnumByAlias_(value, {
    [RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT]: [RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT, 'immediate_on_edit'],
    [RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN]: [RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN, 'scheduled_scan']
  }, '');
}

function normalizeRuleConditionType_(value) {
  return normalizeEnumByAlias_(value, {
    [RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE]: [RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE, 'checkbox_toggle'],
    [RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET]: [RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET, 'due_offset'],
    [RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY]: [RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY, 'overdue_weekly']
  }, '');
}

function normalizeTemplateId_(value) {
  return normalizeEnumByAlias_(value, {
    [RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC]: [RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC, 'immediate_basic'],
    [RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER]: [RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER, 'deadline_reminder'],
    [RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY]: [RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY, 'overdue_weekly']
  }, '');
}

function normalizeDigestTarget_(value) {
  return normalizeEnumByAlias_(value, {
    [RULE_OPTIONS.DIGEST_TARGET.NONE]: [RULE_OPTIONS.DIGEST_TARGET.NONE, 'none'],
    [RULE_OPTIONS.DIGEST_TARGET.MORNING]: [RULE_OPTIONS.DIGEST_TARGET.MORNING, 'morning'],
    [RULE_OPTIONS.DIGEST_TARGET.EVENING]: [RULE_OPTIONS.DIGEST_TARGET.EVENING, 'evening'],
    [RULE_OPTIONS.DIGEST_TARGET.BOTH]: [RULE_OPTIONS.DIGEST_TARGET.BOTH, 'both']
  }, RULE_OPTIONS.DIGEST_TARGET.NONE);
}

function normalizeQueueStatus_(value) {
  return normalizeEnumByAlias_(value, {
    [QUEUE_OPTIONS.STATUS.PENDING]: [QUEUE_OPTIONS.STATUS.PENDING, 'PENDING'],
    [QUEUE_OPTIONS.STATUS.RETRY_PENDING]: [QUEUE_OPTIONS.STATUS.RETRY_PENDING, 'RETRY_PENDING'],
    [QUEUE_OPTIONS.STATUS.SENT]: [QUEUE_OPTIONS.STATUS.SENT, 'SENT'],
    [QUEUE_OPTIONS.STATUS.FAILED]: [QUEUE_OPTIONS.STATUS.FAILED, 'FAILED'],
    [QUEUE_OPTIONS.STATUS.SKIP]: [QUEUE_OPTIONS.STATUS.SKIP, 'SKIP']
  }, '');
}

function normalizeQueueReason_(value) {
  return normalizeEnumByAlias_(value, {
    [QUEUE_OPTIONS.REASON.DUE_IN_7D]: [QUEUE_OPTIONS.REASON.DUE_IN_7D, 'due_in_7d'],
    [QUEUE_OPTIONS.REASON.DUE_IN_1D]: [QUEUE_OPTIONS.REASON.DUE_IN_1D, 'due_in_1d'],
    [QUEUE_OPTIONS.REASON.DUE_TODAY]: [QUEUE_OPTIONS.REASON.DUE_TODAY, 'due_today'],
    [QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY]: [QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY, 'overdue_weekly', 'overdue_or_today']
  }, '');
}

function isErrorStatus_(value) {
  const text = String(value == null ? '' : value).trim();
  return text.indexOf('ERROR:') === 0 || text.indexOf('エラー:') === 0;
}

function isSkipStatus_(value) {
  const text = String(value == null ? '' : value).trim();
  return text.indexOf('SKIP:') === 0 || text.indexOf('スキップ:') === 0;
}

function buildOkStatus_() {
  return '正常（通知対象）';
}

function buildErrorStatus_(message, actionHint) {
  const reason = String(message || '');
  const action = String(actionHint || '').trim();
  if (action) return `ERROR: ${reason}（対処: ${action}）`;
  return `ERROR: ${reason}`;
}

function buildSkipStatus_(message) {
  return `SKIP: ${String(message || '')}`;
}

function normalizePriority_(value) {
  return normalizeEnumByAlias_(value, {
    high: ['high', 'HIGH', 'H', '高', '高優先'],
    medium: ['medium', 'MEDIUM', 'M', '中', '中優先', 'normal', 'NORMAL'],
    low: ['low', 'LOW', 'L', '低', '低優先']
  }, '').toLowerCase();
}

function parseTagList_(value) {
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return [];
  const parts = raw.split(',').map(v => String(v || '').trim()).filter(Boolean);
  const uniq = [];
  const seen = new Set();
  parts.forEach(tag => {
    const key = tag.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    uniq.push(tag);
  });
  return uniq;
}

function parseEscalationSteps_(value) {
  const raw = String(value || '').trim();
  if (!raw) return [];
  const steps = [];
  raw.split(',').forEach(token => {
    const t = String(token || '').trim();
    if (!t) return;
    const m = t.match(/^(\d+)\s*:\s*(owner|leader|channel)$/i);
    if (!m) return;
    const hours = Number(m[1]);
    const targetType = String(m[2] || '').toLowerCase();
    if (!isFinite(hours) || hours <= 0) return;
    steps.push({ hours, targetType });
  });
  steps.sort((a, b) => a.hours - b.hours);
  return steps;
}

function getScriptPropertiesSafe_() {
  try {
    if (typeof PropertiesService !== 'undefined' &&
      PropertiesService &&
      typeof PropertiesService.getScriptProperties === 'function') {
      return PropertiesService.getScriptProperties();
    }
  } catch (_) {}
  return null;
}

function getSecretProperty_(key, fallback) {
  const name = String(key || '').trim();
  if (!name) return String(fallback || '');
  const scriptProps = getScriptPropertiesSafe_();
  if (scriptProps && typeof scriptProps.getProperty === 'function') {
    try {
      const val = String(scriptProps.getProperty(name) || '').trim();
      if (val) return val;
    } catch (_) {}
  }
  const docProps = getDocumentPropertiesSafe_();
  if (docProps && typeof docProps.getProperty === 'function') {
    try {
      const val = String(docProps.getProperty(name) || '').trim();
      if (val) return val;
    } catch (_) {}
  }
  return String(fallback || '');
}

function withScriptLock_(lockKey, timeoutMs, fn) {
  const handler = (typeof fn === 'function') ? fn : function() {};
  const lockTimeout = Math.max(0, Number(timeoutMs || 0));
  try {
    if (typeof LockService !== 'undefined' && LockService && typeof LockService.getScriptLock === 'function') {
      const lock = LockService.getScriptLock();
      if (lock && typeof lock.tryLock === 'function') {
        const ok = lock.tryLock(lockTimeout);
        if (!ok) throw new Error(`LOCK_TIMEOUT:${String(lockKey || 'script_lock')}`);
        try {
          return handler();
        } finally {
          if (typeof lock.releaseLock === 'function') lock.releaseLock();
        }
      }
    }
  } catch (e) {
    throw e;
  }
  return handler();
}

function normalizeUiViewMode_(value) {
  const mode = String(value || '').trim().toUpperCase();
  if (mode === UI_VIEW_MODE.ADVANCED) return UI_VIEW_MODE.ADVANCED;
  return UI_VIEW_MODE.BASIC;
}

function getUiViewMode_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return UI_VIEW_MODE_DEFAULT;
  try {
    const raw = props.getProperty(UI_VIEW_MODE_PROPERTY_KEY);
    return normalizeUiViewMode_(raw || UI_VIEW_MODE_DEFAULT);
  } catch (_) {
    return UI_VIEW_MODE_DEFAULT;
  }
}

function setUiViewMode_(mode) {
  const normalized = normalizeUiViewMode_(mode || UI_VIEW_MODE_DEFAULT);
  const props = getDocumentPropertiesSafe_();
  if (props && typeof props.setProperty === 'function') {
    try {
      props.setProperty(UI_VIEW_MODE_PROPERTY_KEY, normalized);
    } catch (_) {}
  }
  return normalized;
}

function findSheetByNames_(ss, names) {
  if (!ss || typeof ss.getSheetByName !== 'function') return null;
  const candidates = Array.isArray(names) ? names : [];
  for (const name of candidates) {
    const sheetName = String(name || '').trim();
    if (!sheetName) continue;
    const sh = ss.getSheetByName(sheetName);
    if (sh) return sh;
  }
  return null;
}

function migrateSheetNameIfNeeded_(ss, canonicalName, legacyNames) {
  if (!ss || typeof ss.getSheetByName !== 'function') return null;
  const canonical = String(canonicalName || '').trim();
  if (!canonical) return null;

  const current = ss.getSheetByName(canonical);
  if (current) return current;

  const names = Array.isArray(legacyNames) ? legacyNames : [];
  for (const legacyName of names) {
    const legacy = String(legacyName || '').trim();
    if (!legacy || legacy === canonical) continue;
    const sh = ss.getSheetByName(legacy);
    if (!sh) continue;
    if (typeof sh.setName === 'function') {
      try {
        sh.setName(canonical);
      } catch (_) {}
    }
    return ss.getSheetByName(canonical) || sh;
  }
  return null;
}

function migrateHeadersWithAliases_(sheet, canonicalHeaders, aliasMap, headerRow) {
  if (!sheet || typeof sheet.getRange !== 'function') return false;
  const headers = Array.isArray(canonicalHeaders) ? canonicalHeaders : [];
  if (headers.length === 0) return false;
  const row = Math.max(1, Math.floor(Number(headerRow || 1)));

  const lr = sheet.getLastRow();
  const lc = sheet.getLastColumn();

  if (lr === 0 || lc === 0) {
    sheet.getRange(row, 1, 1, headers.length).setValues([headers]);
    return true;
  }

  const currentHeader = sheet.getRange(row, 1, 1, lc).getDisplayValues()[0].map(v => String(v || '').trim());
  const alreadyCanonical = headers.every((h, i) => currentHeader[i] === h);
  if (alreadyCanonical) return false;

  const idxByHeader = {};
  headers.forEach(header => {
    let idx = currentHeader.indexOf(header);
    if (idx === -1 && aliasMap && aliasMap[header]) {
      const aliases = Array.isArray(aliasMap[header]) ? aliasMap[header] : [aliasMap[header]];
      for (const alias of aliases) {
        const aliasText = String(alias || '').trim();
        if (!aliasText) continue;
        idx = currentHeader.indexOf(aliasText);
        if (idx !== -1) break;
      }
    }
    idxByHeader[header] = idx;
  });

  const hasKnownHeaders = headers.some(h => idxByHeader[h] != null && idxByHeader[h] >= 0);
  if (!hasKnownHeaders) {
    sheet.getRange(row, 1, 1, headers.length).setValues([headers]);
    return true;
  }

  let migratedRows = [];
  if (lr > row) {
    const body = sheet.getRange(row + 1, 1, lr - row, lc).getValues();
    migratedRows = body.map(row => headers.map(h => {
      const idx = idxByHeader[h];
      return (idx != null && idx >= 0) ? row[idx] : '';
    }));
  }

  const clearRange = sheet.getRange(row, 1, Math.max(1, lr - row + 1), headers.length);
  if (clearRange && typeof clearRange.clearContent === 'function') clearRange.clearContent();
  sheet.getRange(row, 1, 1, headers.length).setValues([headers]);
  if (migratedRows.length) {
    sheet.getRange(row + 1, 1, migratedRows.length, headers.length).setValues(migratedRows);
  }
  return true;
}

function applyValidation_(sheet, headerMap, rules, startRow) {
  if (!sheet || !headerMap || !rules) return;
  const dataStart = Math.max(1, Math.floor(Number(startRow || 2)));
  const numRows = Math.max(0, sheet.getMaxRows() - dataStart + 1);
  if (numRows <= 0) return;

  for (const header in rules) {
    if (!Object.prototype.hasOwnProperty.call(rules, header)) continue;
    const colIdx = headerMap.get(header);
    if (colIdx == null) continue;

    const range = sheet.getRange(dataStart, colIdx + 1, numRows, 1);
    const rule = rules[header];

    if (rule === 'CHECKBOX') {
      const dv = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      range.setDataValidation(dv);
      continue;
    }
    if (Array.isArray(rule)) {
      const dv = SpreadsheetApp.newDataValidation()
        .requireValueInList(rule, true)
        .setAllowInvalid(false)
        .build();
      range.setDataValidation(dv);
    }
  }
}

function readTable_(sheet, headerRow) {
  if (!sheet || typeof sheet.getRange !== 'function') {
    return { headerIndex: 0, headerRow: 1, dataStartRow: 2, headerMap: new Map(), data: [] };
  }
  const row = Math.max(1, Math.floor(Number(headerRow || 1)));
  const lr = sheet.getLastRow();
  const lc = sheet.getLastColumn();
  if (lr < row || lc === 0) {
    return { headerIndex: row - 1, headerRow: row, dataStartRow: row + 1, headerMap: new Map(), data: [] };
  }
  const header = sheet.getRange(row, 1, 1, lc).getDisplayValues()[0].map(h => String(h).trim());
  const headerMap = new Map(header.map((h, i) => [h, i]));
  const data = (lr > row) ? sheet.getRange(row + 1, 1, lr - row, lc).getDisplayValues() : [];
  return { headerIndex: row - 1, headerRow: row, dataStartRow: row + 1, headerMap, data };
}

function ensureHeaders_(sheet, headers, headerRow) {
  const row = Math.max(1, Math.floor(Number(headerRow || 1)));
  const lr = sheet.getLastRow(), lc = sheet.getLastColumn();
  if (lr === 0 || lc === 0) {
    sheet.getRange(row, 1, 1, headers.length).setValues([headers]);
    return new Map(headers.map((h, i) => [h, i]));
  }
  const cur = sheet.getRange(row, 1, 1, lc).getDisplayValues()[0];
  const map = new Map(cur.map((h, i) => [h, i]));
  const missing = headers.filter(h => !map.has(h));
  if (missing.length) {
    sheet.getRange(row, lc + 1, 1, missing.length).setValues([missing]);
  }
  const newHeader = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  return new Map(newHeader.map((h, i) => [h, i]));
}

function rowToObj_(row, headerMap) {
  const obj = {};
  for (const [k, idx] of headerMap.entries()) obj[k] = row[idx];
  return obj;
}

function normalizeBool_(v) {
  const s = String(v || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes' || s === 'y' ||
    s === 'on' || s === 'enabled' || s === '有効' || s === 'オン';
}

function normalizeSheetId_(value) {
  if (value == null) return null;
  if (typeof value === 'number' && isFinite(value)) return value;
  const s = String(value).trim();
  if (!s) return null;
  const m = s.match(/gid=([0-9]+)/);
  if (m) return Number(m[1]);
  if (/^\d+$/.test(s)) return Number(s);
  return null;
}

function normalizeDate_(d) {
  try {
    if (Object.prototype.toString.call(d) === '[object Date]' && !isNaN(d)) {
      const x = new Date(d); x.setHours(0,0,0,0); return x;
    }
    if (typeof d === 'number') {
      const epoch = new Date(1899, 11, 30);
      const x = new Date(epoch.getTime() + d * 86400000); x.setHours(0,0,0,0); return x;
    }
    const x = new Date(d); if (!isNaN(x)) { x.setHours(0,0,0,0); return x; }
  } catch (_) {}
  return null;
}

function formatYmd_(d, tz) {
  if (!d) return '';
  const date = (Object.prototype.toString.call(d) === '[object Date]') ? d : normalizeDate_(d);
  if (!date) return String(d);
  return Utilities.formatDate(date, tz || APP_CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function normalizeSiteCode_(name, spreadsheetId) {
  const raw = String(name || '').toUpperCase();
  let code = raw.replace(/[^A-Z0-9]+/g, '_').replace(/^_+|_+$/g, '');
  if (code.length > 16) code = code.slice(0, 16);
  if (!code) {
    const tail = String(spreadsheetId || '').slice(-6);
    code = tail ? `SITE-${tail.toUpperCase()}` : 'SITE';
  }
  return code;
}

function resolveSheetByConfig_(ss, sheetIdValue, sheetNameValue, defaultName) {
  const sheetId = normalizeSheetId_(sheetIdValue);
  if (sheetId != null) {
    try {
      const byId = ss.getSheetById(sheetId);
      if (byId) return { sheet: byId, resolvedBy: 'id', sheetId };
    } catch (e) {}
  }

  const name = String(sheetNameValue || '').trim() || defaultName || '';
  if (!name) return { sheet: null, resolvedBy: 'none', sheetId: null };
  const byName = ss.getSheetByName(name);
  if (byName) return { sheet: byName, resolvedBy: 'name', sheetId: byName.getSheetId() };

  return { sheet: null, resolvedBy: 'none', sheetId: null };
}

function buildCellLink_(ss, sheet, a1) {
  return `${ss.getUrl()}#gid=${sheet.getSheetId()}&range=${encodeURIComponent(a1)}`;
}

function toA1_(row, col) {
  let c = Number(col || 0);
  let colName = '';
  while (c > 0) {
    const rem = (c - 1) % 26;
    colName = String.fromCharCode(65 + rem) + colName;
    c = Math.floor((c - 1) / 26);
  }
  return `${colName}${Number(row || 0)}`;
}

function logRun_(handler, level, message, detailObj) {
  const info = Object.assign({
    handler: String(handler || ''),
    level: String(level || 'INFO').toUpperCase(),
    message: String(message || '')
  }, detailObj || {});
  try { Logger.log(JSON.stringify(info)); } catch (_) {}
  try { if (typeof console !== 'undefined' && console.log) console.log(info); } catch (_) {}
}

function loadNotificationPreference_() {
  return null;
}

function loadTemplateDefinition_() {
  return null;
}

function loadEscalationSettings_() {
  return [];
}

function shouldSendImmediateByPreference_() {
  return true;
}

function applyTaskAttributesToRecord_(rec) {
  return rec || {};
}

function setOperationTimestamp_(key, value) {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.setProperty !== 'function') return false;
  try {
    props.setProperty(String(key || ''), String(value || ''));
    return true;
  } catch (_) {
    return false;
  }
}

function getOperationTimestamp_(key) {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return '';
  try {
    return String(props.getProperty(String(key || '')) || '').trim();
  } catch (_) {
    return '';
  }
}
