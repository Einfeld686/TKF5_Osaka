// 台帳(Config)の読み取りCode

/** 台帳(Config)の読み取り・検索 **/

function normalizeConfigRowForRuntime_(obj) {
  const out = Object.assign({}, obj || {});
  out[CONFIG_HEADERS.ENABLED] = normalizeBool_(out[CONFIG_HEADERS.ENABLED]);
  out[CONFIG_HEADERS.TASK_SHEET_NAME] = out[CONFIG_HEADERS.TASK_SHEET_NAME] || SHEET_NAMES.TASKS_DEFAULT;
  out[CONFIG_HEADERS.TASK_SHEET_ID] = normalizeSheetId_(out[CONFIG_HEADERS.TASK_SHEET_ID]);
  out[CONFIG_HEADERS.MEMBERS_SHEET_NAME] = out[CONFIG_HEADERS.MEMBERS_SHEET_NAME] || SHEET_NAMES.MEMBERS_DEFAULT;
  out[CONFIG_HEADERS.MEMBERS_SHEET_ID] = normalizeSheetId_(out[CONFIG_HEADERS.MEMBERS_SHEET_ID]);
  out[CONFIG_HEADERS.MODE] = normalizeConfigMode_(out[CONFIG_HEADERS.MODE] || APP_CONFIG.DEFAULT_MODE);
  out[CONFIG_HEADERS.NOTIFY_TIMING] = normalizeNotifyTiming_(out[CONFIG_HEADERS.NOTIFY_TIMING] || APP_CONFIG.DEFAULT_NOTIFY_TIMING);
  return out;
}

/** 台帳を行オブジェクト配列で取得 */
function cfgLoadAll() {
  const ttl = getRuntimeCacheTtlSec_();
  if (ttl > 0) {
    const cached = getCachedJson_('runtime_cache:cfg_load_all');
    if (Array.isArray(cached)) {
      return cached.map(row => normalizeConfigRowForRuntime_(row));
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh) return [];
  migrateHeadersWithAliases_(sh, Object.values(CONFIG_HEADERS), LEGACY_CONFIG_HEADER_ALIASES);
  const { headerMap, data } = readTable_(sh);
  const rows = data.map(row => normalizeConfigRowForRuntime_(rowToObj_(row, headerMap)));
  if (ttl > 0) setCachedJson_('runtime_cache:cfg_load_all', rows, ttl);
  return rows;
}

/** スプレッドシートIDで台帳行を検索 */
function cfgFindBySpreadsheetId(spreadsheetId) {
  return cfgFindBySpreadsheetIdIndexed_(spreadsheetId);
}

function buildEnabledConfigIndexBySpreadsheetId_(rows) {
  const map = new Map();
  const list = Array.isArray(rows) ? rows : [];
  list.forEach(row => {
    if (!row || !row[CONFIG_HEADERS.ENABLED]) return;
    const id = extractSpreadsheetId_(row[CONFIG_HEADERS.SPREADSHEET_URL] || '');
    if (!id || map.has(id)) return;
    map.set(id, row);
  });
  return map;
}

function cfgFindBySpreadsheetIdIndexed_(spreadsheetId) {
  const id = String(spreadsheetId || '').trim();
  if (!id) return null;
  const index = buildEnabledConfigIndexBySpreadsheetId_(cfgLoadAll());
  return index.get(id) || null;
}

/** URL or ID から ID を抽出 */
function extractSpreadsheetId_(urlOrId) {
  if (!urlOrId) return '';
  if (/^[a-zA-Z0-9-_]+$/.test(urlOrId)) return urlOrId;
  const m = String(urlOrId).match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : '';
}

/** Drive フォルダ URL or ID からフォルダIDを抽出 */
function extractDriveFolderId_(urlOrId) {
  const raw = String(urlOrId || '').trim();
  if (!raw) return '';
  if (/^[a-zA-Z0-9-_]+$/.test(raw)) return raw;
  const byFolderPath = raw.match(/\/folders\/([a-zA-Z0-9-_]+)/);
  if (byFolderPath && byFolderPath[1]) return byFolderPath[1];
  const byQueryId = raw.match(/[?&]id=([a-zA-Z0-9-_]+)/);
  return (byQueryId && byQueryId[1]) ? byQueryId[1] : '';
}

function resolveEsSiteCode_(configuredSiteCode) {
  const direct = String(configuredSiteCode || '').trim();
  if (direct) return { siteCode: direct, siteCodeResolution: 'configured' };

  const siteCodes = Array.from(new Set(
    cfgLoadAll()
      .filter(row => normalizeBool_(row[CONFIG_HEADERS.ENABLED]))
      .map(row => String(row[CONFIG_HEADERS.SITE_CODE] || '').trim())
      .filter(Boolean)
  ));
  if (siteCodes.length === 1) {
    return { siteCode: siteCodes[0], siteCodeResolution: 'single' };
  }
  if (siteCodes.length === 0) {
    return { siteCode: '', siteCodeResolution: 'none' };
  }
  return { siteCode: '', siteCodeResolution: 'multiple' };
}

/**
 * Configシートの初期化・修復
 * - ヘッダーの不足分を追加
 * - 入力規則の適用
 * - 列幅の調整
 */
function initConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAMES.CONFIG);
  }

  // ヘッダー定義から配列を作成
  const headers = Object.values(CONFIG_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_CONFIG_HEADER_ALIASES);
  const lcBefore = sh.getLastColumn();
  const existingHeaders = (sh.getLastRow() >= 1 && lcBefore > 0)
    ? sh.getRange(1, 1, 1, lcBefore).getDisplayValues()[0].map(h => String(h).trim())
    : [];
  const missingHeaders = headers.filter(h => existingHeaders.indexOf(h) === -1);
  
  // ヘッダー確保
  const headerMap = ensureHeaders_(sh, headers);
  
  // 入力規則の適用ルール作成
  const rules = {};
  rules[CONFIG_HEADERS.ENABLED] = 'CHECKBOX';
  rules[CONFIG_HEADERS.MODE] = CONFIG_VALIDATIONS.MODE;
  rules[CONFIG_HEADERS.NOTIFY_TIMING] = CONFIG_VALIDATIONS.NOTIFY_TIMING;
  
  // 入力規則適用
  applyValidation_(sh, headerMap, rules);
  
  // 列幅調整（列を新規追加した場合のみデフォルト幅を設定）
  if (missingHeaders.length) {
    const DEFAULT_WIDTH = 120;
    const WIDE_WIDTH = 300;
    for (const header of missingHeaders) {
      const col = headerMap.get(header);
      if (col == null) continue;
      const width = (header === CONFIG_HEADERS.SPREADSHEET_URL || header === CONFIG_HEADERS.SLACK_WEBHOOK)
        ? WIDE_WIDTH
        : DEFAULT_WIDTH;
      sh.setColumnWidth(col + 1, width);
    }
  }

  // UI用に不要列を非表示
  hideConfigColumns_(sh, headerMap);
  // 表示モードに応じて内部シートの表示を制御
  try { applySheetVisibility_(); } catch (_) {}

  return sh;
}

function hideConfigColumns_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.hideColumns !== 'function') return;
  const targets = [
    CONFIG_HEADERS.TASK_SHEET_NAME,
    CONFIG_HEADERS.TASK_SHEET_ID,
    CONFIG_HEADERS.MEMBERS_SHEET_NAME,
    CONFIG_HEADERS.MEMBERS_SHEET_ID,
    CONFIG_HEADERS.MODE,
    CONFIG_HEADERS.NOTIFY_TIMING
  ];
  targets.forEach(h => {
    const col = headerMap.get(h);
    if (col != null) sheet.hideColumns(col + 1);
  });
}

function ensureConfigSheetHidden_(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = sheet || migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh || typeof sh.hideSheet !== 'function') return false;
  try {
    if (typeof sh.isSheetHidden === 'function' && sh.isSheetHidden()) return true;
    sh.hideSheet();
    return true;
  } catch (_) {
    // 表示シートが1枚だけ等で非表示不可のケースは無視
    return false;
  }
}

function getLegacySheetNamesByCanonical_(canonicalName) {
  switch (String(canonicalName || '')) {
    case SHEET_NAMES.SETUP: return LEGACY_SETUP_SHEET_NAMES || [];
    case SHEET_NAMES.CONFIG: return LEGACY_CONFIG_SHEET_NAMES || [];
    case SHEET_NAMES.RULES: return LEGACY_RULES_SHEET_NAMES || [];
    case SHEET_NAMES.EVENTS: return LEGACY_EVENTS_SHEET_NAMES || [];
    case SHEET_NAMES.PREFERENCES: return LEGACY_PREFERENCES_SHEET_NAMES || [];
    case SHEET_NAMES.TEMPLATES: return LEGACY_TEMPLATES_SHEET_NAMES || [];
    case SHEET_NAMES.TASK_ATTRIBUTES: return LEGACY_TASK_ATTRIBUTES_SHEET_NAMES || [];
    case SHEET_NAMES.ESCALATION: return LEGACY_ESCALATION_SHEET_NAMES || [];
    case SHEET_NAMES.METRICS: return LEGACY_METRICS_SHEET_NAMES || [];
    case SHEET_NAMES.RUN_LOG: return LEGACY_RUN_LOG_SHEET_NAMES || [];
    case SHEET_NAMES.ES_CONFIG: return LEGACY_ES_CONFIG_SHEET_NAMES || [];
    case SHEET_NAMES.ES_CASES: return LEGACY_ES_CASES_SHEET_NAMES || [];
    case SHEET_NAMES.QUEUE: return LEGACY_QUEUE_SHEET_NAMES || [];
    case SHEET_NAMES.OUTBOX: return LEGACY_OUTBOX_SHEET_NAMES || [];
    default: return [];
  }
}

function resolveManagedSheetByCanonical_(ss, canonicalName) {
  if (String(canonicalName || '') === String(SHEET_NAMES.SETUP || '')) {
    return migrateSetupSheetNameIfNeeded_(ss);
  }
  const legacy = getLegacySheetNamesByCanonical_(canonicalName);
  return migrateSheetNameIfNeeded_(ss, canonicalName, legacy) ||
    findSheetByNames_(ss, [canonicalName].concat(legacy));
}

function setSheetVisibleState_(sheet, shouldShow) {
  if (!sheet) return 0;
  try {
    const hidden = (typeof sheet.isSheetHidden === 'function') ? !!sheet.isSheetHidden() : false;
    if (shouldShow) {
      if (!hidden) return 0;
      if (typeof sheet.showSheet === 'function') sheet.showSheet();
      return 1;
    }
    if (hidden) return 0;
    if (typeof sheet.hideSheet === 'function') sheet.hideSheet();
    return -1;
  } catch (_) {
    // 最後の1シート問題などで隠せないケースは無視
    return 0;
  }
}

function normalizeUxProfile_(value) {
  const profile = String(value || '').trim().toUpperCase();
  if (profile === UX_PROFILE.FULL) return UX_PROFILE.FULL;
  return UX_PROFILE.CORE;
}

function applySheetVisibility_(options) {
  const opts = options || {};
  const uxProfile = normalizeUxProfile_(opts.uxProfile || APP_CONFIG.UX_PROFILE);
  const forceSetupOnly = !!opts.forceSetupOnly || uxProfile === UX_PROFILE.CORE;
  const mode = forceSetupOnly
    ? UI_VIEW_MODE.BASIC
    : normalizeUiViewMode_(opts.mode || getUiViewMode_());
  const visibleNames = forceSetupOnly
    ? [SHEET_NAMES.SETUP]
    : (UI_VISIBLE_SHEETS_BY_MODE[mode] || UI_VISIBLE_SHEETS_BY_MODE[UI_VIEW_MODE_DEFAULT] || [SHEET_NAMES.SETUP]);
  const visibleSet = new Set(visibleNames.map(n => String(n || '').trim()).filter(Boolean));

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resolved = [];
  (UI_MANAGED_SHEETS || []).forEach(canonicalName => {
    const name = String(canonicalName || '').trim();
    if (!name) return;
    const sh = resolveManagedSheetByCanonical_(ss, name);
    if (!sh) return;
    resolved.push({ name, sheet: sh });
  });

  // 表示対象が1枚も存在しない場合は設定シートだけは維持
  const hasVisibleTarget = resolved.some(item => visibleSet.has(item.name));
  if (!hasVisibleTarget) visibleSet.add(SHEET_NAMES.SETUP);

  let shown = 0;
  let hidden = 0;
  resolved.forEach(item => {
    const changed = setSheetVisibleState_(item.sheet, visibleSet.has(item.name));
    if (changed > 0) shown++;
    if (changed < 0) hidden++;
  });
  return { mode, shown, hidden, uxProfile };
}

function enforceSetupOnlyVisibility_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!resolveManagedSheetByCanonical_(ss, SHEET_NAMES.SETUP)) {
    try { initSetupSheet_({ applyUx: false }); } catch (_) {}
  }
  return applySheetVisibility_({ forceSetupOnly: true });
}

function initRulesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.RULES, LEGACY_RULES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.RULES].concat(LEGACY_RULES_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.RULES);

  const headers = Object.values(RULE_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_RULE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[RULE_HEADERS.ENABLED] = 'CHECKBOX';
  rules[RULE_HEADERS.SOURCE_TYPE] = RULE_VALIDATIONS.SOURCE_TYPE;
  rules[RULE_HEADERS.TRIGGER_TYPE] = RULE_VALIDATIONS.TRIGGER_TYPE;
  rules[RULE_HEADERS.CONDITION_TYPE] = RULE_VALIDATIONS.CONDITION_TYPE;
  rules[RULE_HEADERS.DIGEST_TARGET] = RULE_VALIDATIONS.DIGEST_TARGET;
  rules[RULE_HEADERS.TEMPLATE_ID] = RULE_VALIDATIONS.TEMPLATE_ID;
  rules[RULE_HEADERS.OVERDUE_WEEKDAY] = RULE_VALIDATIONS.OVERDUE_WEEKDAY;
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, RULE_HEADERS, RULES_UI, 'Rules auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initEventsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.EVENTS, LEGACY_EVENTS_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.EVENTS].concat(LEGACY_EVENTS_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.EVENTS);

  const headers = Object.values(EVENT_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_EVENT_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[EVENT_HEADERS.ENABLED] = 'CHECKBOX';
  rules[EVENT_HEADERS.COMPLETED] = 'CHECKBOX';
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, EVENT_HEADERS, EVENTS_UI, 'Events auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initEsConfigSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.ES_CONFIG, LEGACY_ES_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.ES_CONFIG].concat(LEGACY_ES_CONFIG_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.ES_CONFIG);

  const headers = Object.values(ES_CONFIG_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_ES_CONFIG_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[ES_CONFIG_HEADERS.ENABLED] = 'CHECKBOX';
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, ES_CONFIG_HEADERS, ES_CONFIG_UI, 'ES config auto column');

  if (sh.getLastRow() < 2) {
    const row = new Array(headers.length).fill('');
    row[headerMap.get(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
    row[headerMap.get(ES_CONFIG_HEADERS.DOC_LINK_COLUMN_INDEX)] = '3';
    row[headerMap.get(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = ES_FORM_QUESTIONS.RETURN_DEADLINE;
    sh.getRange(2, 1, 1, row.length).setValues([row]);
  }

  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initEsCasesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.ES_CASES, LEGACY_ES_CASES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.ES_CASES].concat(LEGACY_ES_CASES_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.ES_CASES);

  const headers = Object.values(ES_CASE_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_ES_CASE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[ES_CASE_HEADERS.ENABLED] = 'CHECKBOX';
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, ES_CASE_HEADERS, ES_CASES_UI, 'ES cases auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function loadEsConfig_() {
  const sh = initEsConfigSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) {
    return {
      enabled: false,
      siteCode: '',
      siteCodeResolution: 'none',
      responseSheetName: '',
      parentFolderId: '',
      parentFolderInput: '',
      docLinkColumnIndex: 3,
      returnDeadlineQuestion: '',
      rowNum: 2
    };
  }

  let targetIdx = 0;
  for (let i = 0; i < data.length; i++) {
    if (normalizeBool_(data[i][headerMap.get(ES_CONFIG_HEADERS.ENABLED)])) {
      targetIdx = i;
      break;
    }
  }

  const row = data[targetIdx] || [];
  const idx = (header) => headerMap.get(header);
  const configuredSiteCode = String(row[idx(ES_CONFIG_HEADERS.SITE_CODE)] || '').trim();
  const resolvedSite = resolveEsSiteCode_(configuredSiteCode);
  const parentFolderInput = String(row[idx(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] || '').trim();
  const normalizedParentFolderId = extractDriveFolderId_(parentFolderInput);
  const linkColRaw = String(row[idx(ES_CONFIG_HEADERS.DOC_LINK_COLUMN_INDEX)] || '').trim();
  const linkCol = /^\d+$/.test(linkColRaw) ? Number(linkColRaw) : 3;
  const returnQuestion = String(row[idx(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] || '').trim();

  return {
    enabled: normalizeBool_(row[idx(ES_CONFIG_HEADERS.ENABLED)]),
    siteCode: resolvedSite.siteCode,
    siteCodeResolution: resolvedSite.siteCodeResolution,
    responseSheetName: String(row[idx(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] || '').trim(),
    parentFolderId: normalizedParentFolderId,
    parentFolderInput,
    docLinkColumnIndex: (linkCol >= 1 ? linkCol : 3),
    returnDeadlineQuestion: returnQuestion,
    rowNum: targetIdx + 2,
    sheet: sh,
    headerMap
  };
}

function getManagedSheetControlRows_(sheet, ui) {
  if (!sheet) return 1;
  const buffer = Number((ui && ui.ROW_BUFFER) || 30);
  const usedRows = Math.max(1, sheet.getLastRow() - 1);
  const maxRows = Math.max(1, sheet.getMaxRows() - 1);
  return Math.max(1, Math.min(maxRows, usedRows + buffer));
}

function applyManagedSheetHeaderFormatting_(sheet, headerMap, headers, ui) {
  if (!sheet || !headerMap || !ui || typeof sheet.getRange !== 'function') return;
  const required = ui.REQUIRED_HEADERS || [];
  const auto = ui.AUTO_HEADERS || [];
  headers.forEach(header => {
    const col = headerMap.get(header);
    if (col == null) return;
    const cell = sheet.getRange(1, col + 1);

    let bg = ui.HEADER_BG || '#ECF2FB';
    if (required.indexOf(header) >= 0) bg = ui.REQUIRED_HEADER_BG || bg;
    if (auto.indexOf(header) >= 0) bg = ui.AUTO_HEADER_BG || bg;

    if (typeof cell.setBackground === 'function') cell.setBackground(bg);
    if (typeof cell.setFontColor === 'function') cell.setFontColor(ui.HEADER_FG || '#1F2937');
    if (typeof cell.setFontWeight === 'function') cell.setFontWeight('bold');
  });
}

function protectManagedSheetAutoColumns_(sheet, headerMap, ui, descriptionPrefix) {
  if (!sheet || !headerMap || !ui || typeof sheet.getRange !== 'function') return;
  const prefix = String(descriptionPrefix || 'Managed auto column');
  const autoHeaders = ui.AUTO_HEADERS || [];
  const numRows = getManagedSheetControlRows_(sheet, ui);

  try {
    const protections = (typeof sheet.getProtections === 'function')
      ? (sheet.getProtections(SpreadsheetApp.ProtectionType && SpreadsheetApp.ProtectionType.RANGE) || [])
      : [];
    protections.forEach(p => {
      try {
        if (!p || typeof p.getDescription !== 'function' || typeof p.remove !== 'function') return;
        const desc = String(p.getDescription() || '');
        if (desc.indexOf(prefix) === 0) p.remove();
      } catch (_) {}
    });
  } catch (_) {}

  autoHeaders.forEach(header => {
    const col = headerMap.get(header);
    if (col == null || numRows <= 0) return;
    const range = sheet.getRange(2, col + 1, numRows, 1);

    try {
      if (typeof range.protect !== 'function') return;
      const protection = range.protect();
      if (protection && typeof protection.setDescription === 'function') {
        protection.setDescription(`${prefix}: ${header}`);
      }
      if (protection && typeof protection.setWarningOnly === 'function') {
        protection.setWarningOnly(false);
      }
    } catch (e) {
      try {
        if (typeof range.protect !== 'function') return;
        const warningProtection = range.protect();
        if (warningProtection && typeof warningProtection.setDescription === 'function') {
          warningProtection.setDescription(`${prefix}(warn): ${header}`);
        }
        if (warningProtection && typeof warningProtection.setWarningOnly === 'function') {
          warningProtection.setWarningOnly(true);
        }
      } catch (_) {}
    }
  });
}

function applyManagedStatusFormatting_(sheet, headerMap, statusHeader, ui) {
  if (!sheet || !headerMap || !statusHeader || !ui || typeof sheet.getRange !== 'function') return;
  const statusIdx = headerMap.get(statusHeader);
  if (statusIdx == null) return;

  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), headerMap.size || 1);
  if (lastRow < 2) return;

  const numRows = lastRow - 1;
  const statusValues = sheet.getRange(2, statusIdx + 1, numRows, 1).getDisplayValues()
    .map(r => String((r && r[0]) || '').trim());

  const rowBgs = [];
  const rowFgs = [];
  const statusFgs = [];
  const statusWeights = [];

  for (let i = 0; i < numRows; i++) {
    const rowNum = i + 2;
    const status = statusValues[i];
    const isError = isErrorStatus_(status);
    const isSkip = isSkipStatus_(status);
    const isOk = (status === buildOkStatus_() || status === 'OK');

    const normalBg = (rowNum % 2 === 0)
      ? (ui.NORMAL_BG_EVEN || '#FFFFFF')
      : (ui.NORMAL_BG_ODD || '#F8FAFC');
    const bg = isError ? (ui.ERROR_BG || '#FDECEA') : (isSkip ? (ui.SKIP_BG || '#F3F4F6') : normalBg);
    const rowFg = isSkip ? (ui.SKIP_FG || '#6B7280') : (ui.BODY_FG || '#0F172A');
    const statusFg = isError
      ? (ui.ERROR_FG || '#B3261E')
      : (isSkip ? (ui.SKIP_FG || '#6B7280') : (isOk ? (ui.OK_FG || ui.BODY_FG || '#0F172A') : (ui.BODY_FG || '#0F172A')));

    rowBgs.push(new Array(lastCol).fill(bg));
    rowFgs.push(new Array(lastCol).fill(rowFg));
    statusFgs.push([statusFg]);
    statusWeights.push([status ? 'bold' : 'normal']);
  }

  const bodyRange = sheet.getRange(2, 1, numRows, lastCol);
  if (typeof bodyRange.setBackgrounds === 'function') {
    bodyRange.setBackgrounds(rowBgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const rowRange = sheet.getRange(i + 2, 1, 1, lastCol);
      if (typeof rowRange.setBackground === 'function') rowRange.setBackground(rowBgs[i][0]);
    }
  }

  if (typeof bodyRange.setFontColors === 'function') {
    bodyRange.setFontColors(rowFgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const rowRange = sheet.getRange(i + 2, 1, 1, lastCol);
      if (typeof rowRange.setFontColor === 'function') rowRange.setFontColor(rowFgs[i][0]);
    }
  }

  const statusRange = sheet.getRange(2, statusIdx + 1, numRows, 1);
  if (typeof statusRange.setFontColors === 'function') {
    statusRange.setFontColors(statusFgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const statusCell = sheet.getRange(i + 2, statusIdx + 1);
      if (typeof statusCell.setFontColor === 'function') statusCell.setFontColor(statusFgs[i][0]);
    }
  }
  if (typeof statusRange.setFontWeights === 'function') {
    statusRange.setFontWeights(statusWeights);
  } else {
    for (let i = 0; i < numRows; i++) {
      const statusCell = sheet.getRange(i + 2, statusIdx + 1);
      if (typeof statusCell.setFontWeight === 'function') statusCell.setFontWeight(statusWeights[i][0]);
    }
  }
}

function applyManagedSheetUx_(sheet, headerMap, headerDef, ui, protectionPrefix) {
  if (!sheet || !headerMap || !headerDef || !ui) return;
  const headers = Object.values(headerDef);
  const rowCount = getManagedSheetControlRows_(sheet, ui);
  const dataRows = Math.max(0, sheet.getLastRow() - 1);

  if (typeof sheet.setFrozenRows === 'function') sheet.setFrozenRows(1);
  if (typeof sheet.setFrozenColumns === 'function') sheet.setFrozenColumns(1);
  if (typeof sheet.setTabColor === 'function') sheet.setTabColor(ui.TAB_COLOR || '#2563EB');
  if (typeof sheet.setHiddenGridlines === 'function') sheet.setHiddenGridlines(false);

  if (typeof sheet.setColumnWidth === 'function') {
    Object.keys(ui.COLUMN_WIDTHS || {}).forEach(header => {
      const col = headerMap.get(header);
      if (col == null) return;
      sheet.setColumnWidth(col + 1, ui.COLUMN_WIDTHS[header]);
    });
  }

  if (typeof sheet.getRange === 'function') {
    const notes = headers.map(h => {
      const text = (ui.HEADER_NOTES || {})[h];
      return text ? String(text) : '';
    });
    const range = sheet.getRange(1, 1, 1, headers.length);
    if (range && typeof range.setNotes === 'function') {
      range.setNotes([notes]);
    }
  }

  if (typeof sheet.setRowHeight === 'function') {
    sheet.setRowHeight(1, Number(ui.HEADER_ROW_HEIGHT || 30));
  }
  if (rowCount > 0 && typeof sheet.setRowHeights === 'function') {
    sheet.setRowHeights(2, rowCount, Number(ui.BODY_ROW_HEIGHT || 24));
  }

  const enabledCol = headerMap.get(headers[0]);
  if (enabledCol != null && typeof sheet.getRange === 'function') {
    const range = sheet.getRange(2, enabledCol + 1, rowCount, 1);
    const dv = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    range.setDataValidation(dv);
  }

  applyManagedSheetHeaderFormatting_(sheet, headerMap, headers, ui);

  if (dataRows > 0 && typeof sheet.getRange === 'function') {
    const bodyRange = sheet.getRange(2, 1, dataRows, headers.length);
    if (bodyRange && typeof bodyRange.setVerticalAlignment === 'function') {
      bodyRange.setVerticalAlignment('middle');
    }
    if (bodyRange && typeof bodyRange.setFontColor === 'function') {
      bodyRange.setFontColor(ui.BODY_FG || '#0F172A');
    }
  }

  (ui.CENTER_HEADERS || []).forEach(header => {
    const col = headerMap.get(header);
    if (col == null || dataRows <= 0) return;
    const range = sheet.getRange(2, col + 1, dataRows, 1);
    if (range && typeof range.setHorizontalAlignment === 'function') {
      range.setHorizontalAlignment('center');
    }
  });

  (ui.WRAP_HEADERS || []).forEach(header => {
    const col = headerMap.get(header);
    if (col == null || dataRows <= 0) return;
    const range = sheet.getRange(2, col + 1, dataRows, 1);
    if (range && typeof range.setWrap === 'function') {
      range.setWrap(true);
    }
  });

  protectManagedSheetAutoColumns_(sheet, headerMap, ui, protectionPrefix);
  const statusHeader = headerMap.has(headerDef.STATUS) ? headerDef.STATUS : null;
  applyManagedStatusFormatting_(sheet, headerMap, statusHeader, ui);
}

function loadActiveRules_() {
  const ttl = getRuntimeCacheTtlSec_();
  if (ttl > 0) {
    const cached = getCachedJson_('runtime_cache:active_rules');
    if (Array.isArray(cached)) {
      return cached.map(r => Object.assign({}, r));
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.RULES, LEGACY_RULES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.RULES].concat(LEGACY_RULES_SHEET_NAMES));
  if (!sh || sh.getLastRow() < 2) return [];
  migrateHeadersWithAliases_(sh, Object.values(RULE_HEADERS), LEGACY_RULE_HEADER_ALIASES);

  const { headerMap, data } = readTable_(sh);
  const rows = data.map((row, i) => {
    const obj = rowToObj_(row, headerMap);
    obj[RULE_HEADERS.ENABLED] = normalizeBool_(obj[RULE_HEADERS.ENABLED]);

    const dueRaw = String(obj[RULE_HEADERS.DUE_OFFSET_DAYS] || '').trim();
    obj[RULE_HEADERS.DUE_OFFSET_DAYS] = /^-?\d+$/.test(dueRaw) ? Number(dueRaw) : null;

    const wdRaw = String(obj[RULE_HEADERS.OVERDUE_WEEKDAY] || '').trim();
    obj[RULE_HEADERS.OVERDUE_WEEKDAY] = /^\d+$/.test(wdRaw) ? Number(wdRaw) : null;

    obj[RULE_HEADERS.RULE_ID] = String(obj[RULE_HEADERS.RULE_ID] || '').trim();
    obj[RULE_HEADERS.SITE_CODE] = String(obj[RULE_HEADERS.SITE_CODE] || '').trim();
    obj[RULE_HEADERS.SOURCE_TYPE] = normalizeRuleSourceType_(obj[RULE_HEADERS.SOURCE_TYPE]);
    obj[RULE_HEADERS.TRIGGER_TYPE] = normalizeRuleTriggerType_(obj[RULE_HEADERS.TRIGGER_TYPE]);
    obj[RULE_HEADERS.CONDITION_TYPE] = normalizeRuleConditionType_(obj[RULE_HEADERS.CONDITION_TYPE]);
    obj[RULE_HEADERS.PRIORITY_FILTER] = normalizePriority_(obj[RULE_HEADERS.PRIORITY_FILTER]);
    obj[RULE_HEADERS.TAG_FILTER] = String(obj[RULE_HEADERS.TAG_FILTER] || '').trim();
    obj[RULE_HEADERS.DIGEST_TARGET] = normalizeDigestTarget_(obj[RULE_HEADERS.DIGEST_TARGET] || RULE_OPTIONS.DIGEST_TARGET.NONE);
    obj[RULE_HEADERS.TEMPLATE_ID] = normalizeTemplateId_(obj[RULE_HEADERS.TEMPLATE_ID]);
    obj[RULE_HEADERS.WEBHOOK_OVERRIDE] = String(obj[RULE_HEADERS.WEBHOOK_OVERRIDE] || '').trim();
    obj._rowNum = i + 2;
    return obj;
  }).filter(r => r[RULE_HEADERS.ENABLED]);
  if (ttl > 0) setCachedJson_('runtime_cache:active_rules', rows, ttl);
  return rows;
}

function buildRuleSummaryIndexBySiteCode_(rules) {
  const index = new Map();
  const list = Array.isArray(rules) ? rules : [];
  list.forEach(rule => {
    if (!rule) return;
    const siteCode = String(rule[RULE_HEADERS.SITE_CODE] || '').trim();
    if (!siteCode) return;
    let summary = index.get(siteCode);
    if (!summary) {
      summary = { hasAnyRule: false, immediateRule: null };
      index.set(siteCode, summary);
    }
    summary.hasAnyRule = true;
    if (summary.immediateRule) return;

    const sourceType = normalizeRuleSourceType_(rule[RULE_HEADERS.SOURCE_TYPE]);
    const triggerType = normalizeRuleTriggerType_(rule[RULE_HEADERS.TRIGGER_TYPE]);
    const conditionType = normalizeRuleConditionType_(rule[RULE_HEADERS.CONDITION_TYPE]);
    if (
      sourceType === RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX &&
      triggerType === RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT &&
      conditionType === RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE
    ) {
      summary.immediateRule = rule;
    }
  });
  return index;
}

function findImmediateTaskRuleBySiteCode_(siteCode, activeRules) {
  const code = String(siteCode || '').trim();
  if (!code) return { immediateRule: null, hasAnyRule: false };
  const rules = Array.isArray(activeRules) ? activeRules : loadActiveRules_();
  const index = buildRuleSummaryIndexBySiteCode_(rules);
  const summary = index.get(code);
  if (!summary) return { immediateRule: null, hasAnyRule: false };
  return {
    immediateRule: summary.immediateRule || null,
    hasAnyRule: !!summary.hasAnyRule
  };
}

function buildRuleId_(siteCode, sourceType, triggerType, conditionType, suffix) {
  const parts = [
    String(siteCode || '').trim(),
    String(sourceType || '').trim(),
    String(triggerType || '').trim(),
    String(conditionType || '').trim(),
    String(suffix || '').trim()
  ].filter(Boolean);
  return parts.join('__');
}

function ensureDefaultManualEventRulesForSite_(siteCode) {
  const code = String(siteCode || '').trim();
  if (!code) return { added: 0 };

  const sh = initRulesSheet_();
  const { headerMap, data } = readTable_(sh);
  const existing = new Set(data.map(r => String(r[headerMap.get(RULE_HEADERS.RULE_ID)] || '').trim()).filter(Boolean));
  const staged = new Set();
  const rows = [];
  const ts = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  const addRule_ = (suffix, conditionType, dueOffset, weekday, templateId) => {
    const ruleId = buildRuleId_(
      code,
      RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS,
      RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN,
      conditionType,
      suffix
    );
    if (!ruleId || existing.has(ruleId) || staged.has(ruleId)) return;
    staged.add(ruleId);

    const rec = {};
    rec[RULE_HEADERS.ENABLED] = 'TRUE';
    rec[RULE_HEADERS.RULE_ID] = ruleId;
    rec[RULE_HEADERS.SITE_CODE] = code;
    rec[RULE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS;
    rec[RULE_HEADERS.TRIGGER_TYPE] = RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN;
    rec[RULE_HEADERS.CONDITION_TYPE] = conditionType;
    rec[RULE_HEADERS.DUE_OFFSET_DAYS] = dueOffset == null ? '' : String(dueOffset);
    rec[RULE_HEADERS.OVERDUE_WEEKDAY] = weekday == null ? '' : String(weekday);
    rec[RULE_HEADERS.PRIORITY_FILTER] = '';
    rec[RULE_HEADERS.TAG_FILTER] = '';
    rec[RULE_HEADERS.DIGEST_TARGET] = RULE_OPTIONS.DIGEST_TARGET.NONE;
    rec[RULE_HEADERS.TEMPLATE_ID] = templateId;
    rec[RULE_HEADERS.WEBHOOK_OVERRIDE] = '';
    rec[RULE_HEADERS.STATUS] = buildOkStatus_();
    rec[RULE_HEADERS.LAST_UPDATED] = ts;
    rows.push(Object.values(RULE_HEADERS).map(h => rec[h] == null ? '' : rec[h]));
  };

  addRule_('ES_7', RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET, 7, '', RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER);
  addRule_('ES_1', RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET, 1, '', RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER);
  addRule_('ES_0', RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET, 0, '', RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER);
  addRule_('ES_土曜', RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY, '', 6, RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY);

  if (rows.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, Object.values(RULE_HEADERS).length).setValues(rows);
    clearRuntimeCache_();
  }
  return { added: rows.length };
}

function migrateLegacyNotifyTimingToRules_() {
  const sh = initRulesSheet_();
  const { headerMap, data } = readTable_(sh);
  const existing = new Set(
    data.map(r => String(r[headerMap.get(RULE_HEADERS.RULE_ID)] || '').trim()).filter(Boolean)
  );

  const nowTs = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const rows = [];
  const stagedIds = new Set();

  const addRule_ = (rec) => {
    const ruleId = String(rec[RULE_HEADERS.RULE_ID] || '').trim();
    if (!ruleId) return;
    if (existing.has(ruleId) || stagedIds.has(ruleId)) return;
    stagedIds.add(ruleId);
    rows.push(Object.values(RULE_HEADERS).map(h => rec[h] == null ? '' : rec[h]));
  };

  const configs = cfgLoadAll();
  configs.forEach(cfg => {
    if (!cfg[CONFIG_HEADERS.ENABLED]) return;
    const siteCode = String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim();
    if (!siteCode) return;
    const timing = normalizeNotifyTiming_(cfg[CONFIG_HEADERS.NOTIFY_TIMING] || APP_CONFIG.DEFAULT_NOTIFY_TIMING);

    const baseImmediate = {};
    baseImmediate[RULE_HEADERS.ENABLED] = 'TRUE';
    baseImmediate[RULE_HEADERS.RULE_ID] = buildRuleId_(
      siteCode,
      RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX,
      RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT,
      RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE,
      '標準'
    );
    baseImmediate[RULE_HEADERS.SITE_CODE] = siteCode;
    baseImmediate[RULE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
    baseImmediate[RULE_HEADERS.TRIGGER_TYPE] = RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT;
    baseImmediate[RULE_HEADERS.CONDITION_TYPE] = RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE;
    baseImmediate[RULE_HEADERS.DUE_OFFSET_DAYS] = '';
    baseImmediate[RULE_HEADERS.OVERDUE_WEEKDAY] = '';
    baseImmediate[RULE_HEADERS.PRIORITY_FILTER] = '';
    baseImmediate[RULE_HEADERS.TAG_FILTER] = '';
    baseImmediate[RULE_HEADERS.DIGEST_TARGET] = RULE_OPTIONS.DIGEST_TARGET.NONE;
    baseImmediate[RULE_HEADERS.TEMPLATE_ID] = RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC;
    baseImmediate[RULE_HEADERS.WEBHOOK_OVERRIDE] = '';
    baseImmediate[RULE_HEADERS.STATUS] = buildOkStatus_();
    baseImmediate[RULE_HEADERS.LAST_UPDATED] = nowTs;

    const addDueOffsetRule_ = (offset) => {
      const rec = {};
      rec[RULE_HEADERS.ENABLED] = 'TRUE';
      rec[RULE_HEADERS.RULE_ID] = buildRuleId_(
        siteCode,
        RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX,
        RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN,
        RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET,
        String(offset)
      );
      rec[RULE_HEADERS.SITE_CODE] = siteCode;
      rec[RULE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
      rec[RULE_HEADERS.TRIGGER_TYPE] = RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN;
      rec[RULE_HEADERS.CONDITION_TYPE] = RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET;
      rec[RULE_HEADERS.DUE_OFFSET_DAYS] = String(offset);
      rec[RULE_HEADERS.OVERDUE_WEEKDAY] = '';
      rec[RULE_HEADERS.PRIORITY_FILTER] = '';
      rec[RULE_HEADERS.TAG_FILTER] = '';
      rec[RULE_HEADERS.DIGEST_TARGET] = RULE_OPTIONS.DIGEST_TARGET.NONE;
      rec[RULE_HEADERS.TEMPLATE_ID] = RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER;
      rec[RULE_HEADERS.WEBHOOK_OVERRIDE] = '';
      rec[RULE_HEADERS.STATUS] = buildOkStatus_();
      rec[RULE_HEADERS.LAST_UPDATED] = nowTs;
      addRule_(rec);
    };

    const overdueWeekly = {};
    overdueWeekly[RULE_HEADERS.ENABLED] = 'TRUE';
    overdueWeekly[RULE_HEADERS.RULE_ID] = buildRuleId_(
      siteCode,
      RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX,
      RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN,
      RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY,
      '土曜'
    );
    overdueWeekly[RULE_HEADERS.SITE_CODE] = siteCode;
    overdueWeekly[RULE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
    overdueWeekly[RULE_HEADERS.TRIGGER_TYPE] = RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN;
    overdueWeekly[RULE_HEADERS.CONDITION_TYPE] = RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY;
    overdueWeekly[RULE_HEADERS.DUE_OFFSET_DAYS] = '';
    overdueWeekly[RULE_HEADERS.OVERDUE_WEEKDAY] = '6';
    overdueWeekly[RULE_HEADERS.PRIORITY_FILTER] = '';
    overdueWeekly[RULE_HEADERS.TAG_FILTER] = '';
    overdueWeekly[RULE_HEADERS.DIGEST_TARGET] = RULE_OPTIONS.DIGEST_TARGET.NONE;
    overdueWeekly[RULE_HEADERS.TEMPLATE_ID] = RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY;
    overdueWeekly[RULE_HEADERS.WEBHOOK_OVERRIDE] = '';
    overdueWeekly[RULE_HEADERS.STATUS] = buildOkStatus_();
    overdueWeekly[RULE_HEADERS.LAST_UPDATED] = nowTs;

    if (timing === CONFIG_OPTIONS.NOTIFY_TIMING.IMMEDIATE || timing === CONFIG_OPTIONS.NOTIFY_TIMING.BOTH) addRule_(baseImmediate);
    if (timing === CONFIG_OPTIONS.NOTIFY_TIMING.MORNING || timing === CONFIG_OPTIONS.NOTIFY_TIMING.BOTH) {
      [7, 1, 0].forEach(addDueOffsetRule_);
      addRule_(overdueWeekly);
    }
  });

  if (rows.length > 0) {
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, rows.length, Object.values(RULE_HEADERS).length).setValues(rows);
    clearRuntimeCache_();
  }
  return { added: rows.length };
}

function validateRules_() {
  notifyUser_('通知ルールチェックを開始します...', 'INFO');
  const sh = initRulesSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) {
    notifyUser_('通知ルールチェック完了: 正常=0 / エラー=0', 'INFO');
    return { ok: 0, ng: 0 };
  }

  const siteCodes = new Set(cfgLoadAll().map(c => String(c[CONFIG_HEADERS.SITE_CODE] || '').trim()).filter(Boolean));
  const ruleIdCount = new Map();
  data.forEach(row => {
    const ruleId = String(row[headerMap.get(RULE_HEADERS.RULE_ID)] || '').trim();
    if (!ruleId) return;
    ruleIdCount.set(ruleId, (ruleIdCount.get(ruleId) || 0) + 1);
  });

  const statusIdx = headerMap.get(RULE_HEADERS.STATUS);
  const updatedIdx = headerMap.get(RULE_HEADERS.LAST_UPDATED);
  const nowTs = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const statusValues = (statusIdx != null)
    ? data.map(row => [String((row && row[statusIdx]) || '')])
    : null;
  const updatedValues = (updatedIdx != null)
    ? data.map(row => [String((row && row[updatedIdx]) || '')])
    : null;
  let statusDirty = false;
  let updatedDirty = false;
  let ok = 0;
  let ng = 0;
  const setCellValue_ = (matrix, rowIndex, nextValue) => {
    if (!matrix || rowIndex < 0 || rowIndex >= matrix.length) return false;
    const current = String((matrix[rowIndex] && matrix[rowIndex][0]) || '');
    const next = String(nextValue == null ? '' : nextValue);
    if (current === next) return false;
    matrix[rowIndex][0] = next;
    return true;
  };

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const enabled = normalizeBool_(row[headerMap.get(RULE_HEADERS.ENABLED)]);
    const ruleId = String(row[headerMap.get(RULE_HEADERS.RULE_ID)] || '').trim();
    const siteCode = String(row[headerMap.get(RULE_HEADERS.SITE_CODE)] || '').trim();
    const sourceType = normalizeRuleSourceType_(row[headerMap.get(RULE_HEADERS.SOURCE_TYPE)]);
    const triggerType = normalizeRuleTriggerType_(row[headerMap.get(RULE_HEADERS.TRIGGER_TYPE)]);
    const conditionType = normalizeRuleConditionType_(row[headerMap.get(RULE_HEADERS.CONDITION_TYPE)]);
    const dueOffsetRaw = String(row[headerMap.get(RULE_HEADERS.DUE_OFFSET_DAYS)] || '').trim();
    const weekdayRaw = String(row[headerMap.get(RULE_HEADERS.OVERDUE_WEEKDAY)] || '').trim();
    const priorityFilter = normalizePriority_(row[headerMap.get(RULE_HEADERS.PRIORITY_FILTER)]);
    const digestTarget = normalizeDigestTarget_(row[headerMap.get(RULE_HEADERS.DIGEST_TARGET)] || RULE_OPTIONS.DIGEST_TARGET.NONE);
    const templateId = normalizeTemplateId_(row[headerMap.get(RULE_HEADERS.TEMPLATE_ID)]);

    const hasAnyInput = [ruleId, siteCode, sourceType, triggerType, conditionType, dueOffsetRaw, weekdayRaw, priorityFilter, digestTarget, templateId].some(Boolean);
    if (!enabled && !hasAnyInput) {
      if (statusIdx != null && setCellValue_(statusValues, i, '')) statusDirty = true;
      if (updatedIdx != null && setCellValue_(updatedValues, i, '')) updatedDirty = true;
      continue;
    }

    const errors = [];
    if (!enabled) {
      if (statusIdx != null && setCellValue_(statusValues, i, buildSkipStatus_('無効（通知しない）'))) statusDirty = true;
      if (updatedIdx != null && setCellValue_(updatedValues, i, nowTs)) updatedDirty = true;
      continue;
    }

    if (!ruleId) errors.push('ルールID未入力');
    if (ruleId && ruleIdCount.get(ruleId) > 1) errors.push('ルールID重複');
    if (!siteCode) errors.push('拠点ID未入力');
    if (siteCode && !siteCodes.has(siteCode)) errors.push('拠点ID不正');

    if (RULE_VALIDATIONS.SOURCE_TYPE.indexOf(sourceType) === -1) errors.push('通知元不正');
    if (RULE_VALIDATIONS.TRIGGER_TYPE.indexOf(triggerType) === -1) errors.push('実行契機不正');
    if (RULE_VALIDATIONS.CONDITION_TYPE.indexOf(conditionType) === -1) errors.push('条件種別不正');
    if (digestTarget && RULE_VALIDATIONS.DIGEST_TARGET.indexOf(digestTarget) === -1) errors.push('ダイジェスト対象不正');
    if (templateId && RULE_VALIDATIONS.TEMPLATE_ID.indexOf(templateId) === -1) errors.push('テンプレート不正');

    if (triggerType === RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT) {
      if (sourceType !== RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX) errors.push('編集時はタスク進捗のみ対応');
      if (conditionType !== RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE) errors.push('編集時はチェック変更のみ対応');
    }

    if (conditionType === RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET) {
      if (!/^-?\d+$/.test(dueOffsetRaw)) errors.push('期限オフセット日数不正');
    }
    if (conditionType === RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY) {
      if (!/^\d+$/.test(weekdayRaw)) {
        errors.push('超過通知曜日不正');
      } else {
        const wd = Number(weekdayRaw);
        if (!(wd >= 0 && wd <= 6)) errors.push('超過通知曜日範囲外');
      }
    }

    if (errors.length) {
      if (statusIdx != null && setCellValue_(statusValues, i, buildErrorStatus_(errors.join(' / ')))) statusDirty = true;
      ng++;
    } else {
      if (statusIdx != null && setCellValue_(statusValues, i, buildOkStatus_())) statusDirty = true;
      ok++;
    }
    if (updatedIdx != null && setCellValue_(updatedValues, i, nowTs)) updatedDirty = true;
  }

  if (statusIdx != null && statusDirty) {
    sh.getRange(2, statusIdx + 1, data.length, 1).setValues(statusValues);
  }
  if (updatedIdx != null && updatedDirty) {
    sh.getRange(2, updatedIdx + 1, data.length, 1).setValues(updatedValues);
  }
  if (statusDirty) {
    applyManagedStatusFormatting_(sh, headerMap, RULE_HEADERS.STATUS, RULES_UI);
  }
  if (statusDirty || updatedDirty) {
    clearRuntimeCache_();
  }
  notifyUser_(`通知ルールチェック完了: 正常=${ok} / エラー=${ng}`, ng ? 'WARN' : 'INFO');
  return { ok, ng };
}

function migrateSetupHeadersIfNeeded_(sheet) {
  return migrateHeadersWithAliases_(sheet, Object.values(SETUP_HEADERS), LEGACY_SETUP_HEADER_ALIASES);
}

function getSetupGuideRowIndex_() {
  const guide = Number(SETUP_UI.GUIDE_ROW_INDEX || 2);
  return guide >= 2 ? guide : 2;
}

function useSetupGuideRow_() {
  return !!(SETUP_UI && SETUP_UI.USE_GUIDE_ROW === true);
}

function getSetupDataStartRow_() {
  if (!useSetupGuideRow_()) {
    const dataStartNoGuide = Number(SETUP_UI.DATA_START_ROW || 2);
    return dataStartNoGuide >= 2 ? dataStartNoGuide : 2;
  }
  const guide = getSetupGuideRowIndex_();
  const dataStart = Number(SETUP_UI.DATA_START_ROW || (guide + 1));
  return dataStart > guide ? dataStart : (guide + 1);
}

function isSetupGuideRow_(row, headerMap) {
  if (!row || !headerMap) return false;
  const statusIdx = headerMap.get(SETUP_HEADERS.STATUS);
  const status = String((statusIdx != null ? row[statusIdx] : '') || '').trim();
  const markers = [
    String(SETUP_UI.GUIDE_MARKER || '').trim(),
    'ガイド行（入力不要）'
  ].filter(Boolean);
  return markers.indexOf(status) >= 0;
}

function removeLegacySetupGuideRowIfNeeded_(sheet, headerMap) {
  const result = migrateSetupGuideRowToDataRow_(sheet, headerMap);
  return !!(result && result.shifted);
}

function markSetupGuideMigrationSkipStatus_(sheet, headerMap, message) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return false;
  const statusIdx = headerMap.get(SETUP_HEADERS.STATUS);
  if (statusIdx == null) return false;
  const rowNum = getSetupGuideRowIndex_();
  if (sheet.getLastRow() < rowNum) return false;
  const cell = sheet.getRange(rowNum, statusIdx + 1);
  const current = String(cell.getValue() || '').trim();
  if (current && !isSkipStatus_(current)) return false;
  cell.setValue(buildSkipStatus_(String(message || '旧ガイド行移行をスキップ')));
  return true;
}

function migrateSetupGuideRowToDataRow_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return { shifted: false, skipped: false };
  if (useSetupGuideRow_()) return { shifted: false, skipped: false };
  const guideRow = getSetupGuideRowIndex_();
  const lastRow = sheet.getLastRow();
  if (lastRow < guideRow) return { shifted: false, skipped: false };

  const lastCol = Math.max(sheet.getLastColumn(), Object.values(SETUP_HEADERS).length);
  const row = sheet.getRange(guideRow, 1, 1, lastCol).getValues()[0];
  if (!isSetupGuideRow_(row, headerMap)) {
    const nextRowNum = guideRow + 1;
    if (lastRow >= nextRowNum) {
      const nextRow = sheet.getRange(nextRowNum, 1, 1, lastCol).getValues()[0];
      const hasDataAtGuideRow = row.some(v => String(v == null ? '' : v).trim() !== '');
      if (hasDataAtGuideRow && isSetupGuideRow_(nextRow, headerMap)) {
        markSetupGuideMigrationSkipStatus_(sheet, headerMap, '旧ガイド行移行をスキップ（2行目に既存データあり）');
        return { shifted: false, skipped: true };
      }
    }
    return { shifted: false, skipped: false };
  }

  const rowsBelow = Math.max(0, lastRow - guideRow);
  if (rowsBelow > 0) {
    const values = sheet.getRange(guideRow + 1, 1, rowsBelow, lastCol).getValues();
    sheet.getRange(guideRow, 1, rowsBelow, lastCol).setValues(values);
  }
  sheet.getRange(lastRow, 1, 1, lastCol).setValues([new Array(lastCol).fill('')]);
  return { shifted: true, skipped: false };
}

function migrateSetupDataForGuideRow_(sheet, headerMap) {
  const result = migrateSetupGuideRowToDataRow_(sheet, headerMap);
  return !!(result && result.shifted);
}

function ensureSetupGuideRow_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return false;
  if (!useSetupGuideRow_()) return false;
  const guideRow = getSetupGuideRowIndex_();
  const headers = Object.values(SETUP_HEADERS);
  const values = headers.map(header => {
    const text = (SETUP_UI.GUIDE_TEXTS || {})[header];
    return text ? String(text) : '';
  });

  const lastCol = Math.max(sheet.getLastColumn(), headers.length);
  const current = sheet.getRange(guideRow, 1, 1, lastCol).getValues()[0];
  const currentMain = current.slice(0, headers.length).map(v => String(v == null ? '' : v));
  const changed = JSON.stringify(currentMain) !== JSON.stringify(values);

  if (changed) {
    sheet.getRange(guideRow, 1, 1, headers.length).setValues([values]);
  }

  const rowRange = sheet.getRange(guideRow, 1, 1, headers.length);
  if (typeof rowRange.setBackground === 'function') rowRange.setBackground(SETUP_UI.GUIDE_BG || '#E8F1FF');
  if (typeof rowRange.setFontColor === 'function') rowRange.setFontColor(SETUP_UI.GUIDE_FG || '#1E40AF');
  if (typeof rowRange.setFontStyle === 'function') rowRange.setFontStyle('italic');
  if (typeof rowRange.setWrap === 'function') rowRange.setWrap(false);
  if (typeof rowRange.setHorizontalAlignment === 'function') rowRange.setHorizontalAlignment('left');
  if (typeof rowRange.setVerticalAlignment === 'function') rowRange.setVerticalAlignment('middle');

  if (typeof sheet.setRowHeight === 'function') {
    sheet.setRowHeight(guideRow, Number(SETUP_UI.GUIDE_ROW_HEIGHT || 26));
  }
  return changed;
}

function readSetupRows_(sheet) {
  const table = readTable_(sheet);
  const dataStart = getSetupDataStartRow_();
  const skipRows = Math.max(0, dataStart - 2); // readTable_のdataはシート2行目開始
  return {
    headerMap: table.headerMap,
    data: table.data.slice(skipRows),
    dataStartRow: dataStart
  };
}

function hasSetupRowInputForSync_(row, setupMap) {
  if (!row || !setupMap) return false;
  const get = (header) => {
    const idx = setupMap.get(header);
    return (idx == null) ? '' : row[idx];
  };
  if (normalizeBool_(get(SETUP_HEADERS.ENABLED))) return true;

  const watchedHeaders = [
    SETUP_HEADERS.SPREADSHEET_URL,
    SETUP_HEADERS.SLACK_WEBHOOK,
    SETUP_HEADERS.SITE_CODE,
    SETUP_HEADERS.STATUS,
    SETUP_HEADERS.LAST_UPDATED
  ];
  for (const header of watchedHeaders) {
    if (String(get(header) == null ? '' : get(header)).trim() !== '') return true;
  }
  return false;
}

function trimSetupRowsForSync_(setupData, setupMap) {
  const rows = Array.isArray(setupData) ? setupData : [];
  let lastUsed = -1;
  for (let i = rows.length - 1; i >= 0; i--) {
    if (hasSetupRowInputForSync_(rows[i], setupMap)) {
      lastUsed = i;
      break;
    }
  }
  if (lastUsed < 0) return { rows: [], lastIndex: -1 };
  return {
    rows: rows.slice(0, lastUsed + 1),
    lastIndex: lastUsed
  };
}

function buildSetupStatusSummary_(setupSheet, setupHeaderMap) {
  const sh = setupSheet || initSetupSheet_();
  if (!sh) {
    return {
      totalRows: 0,
      configuredRows: 0,
      enabledRows: 0,
      disabledRows: 0,
      okRows: 0,
      errorRows: 0,
      skipRows: 0,
      pendingRows: 0,
      missingRequiredRows: 0,
      firstError: null,
      firstMissingRequired: null
    };
  }

  const table = readSetupRows_(sh);
  const headerMap = setupHeaderMap || table.headerMap;
  const requiredHeaders = (SETUP_UI.REQUIRED_HEADERS || []).map(h => String(h || '')).filter(Boolean);
  const requiredCols = requiredHeaders
    .map(header => ({ header, col: headerMap.get(header) }))
    .filter(item => item.col != null);
  const enabledIdx = headerMap.get(SETUP_HEADERS.ENABLED);
  const statusIdx = headerMap.get(SETUP_HEADERS.STATUS);

  const summary = {
    totalRows: table.data.length,
    configuredRows: 0,
    enabledRows: 0,
    disabledRows: 0,
    okRows: 0,
    errorRows: 0,
    skipRows: 0,
    pendingRows: 0,
    missingRequiredRows: 0,
    firstError: null,
    firstMissingRequired: null
  };

  table.data.forEach((row, i) => {
    const rowNum = table.dataStartRow + i;
    const status = String((statusIdx != null ? row[statusIdx] : '') || '').trim();
    const enabledRaw = (enabledIdx != null ? row[enabledIdx] : '');
    const enabled = getSetupEnabled_(row, headerMap);
    const hasAnyRequiredInput = requiredCols.some(item => String(row[item.col] == null ? '' : row[item.col]).trim() !== '');
    const hasAnyInput = hasAnyRequiredInput || String(status || '').trim() !== '';
    if (!hasAnyInput) return;

    summary.configuredRows++;
    if (enabled) summary.enabledRows++;
    else summary.disabledRows++;

    if (isErrorStatus_(status)) {
      summary.errorRows++;
      if (!summary.firstError) summary.firstError = { rowNum, status };
    } else if (isSkipStatus_(status)) {
      summary.skipRows++;
    } else if (status === buildOkStatus_() || status === 'OK' || status === '正常') {
      summary.okRows++;
    } else {
      summary.pendingRows++;
    }

    if (!enabled) return;
    if (isSkipStatus_(status)) return;
    const missing = requiredCols.find(item => String(row[item.col] == null ? '' : row[item.col]).trim() === '');
    if (!missing) return;
    summary.missingRequiredRows++;
    if (!summary.firstMissingRequired) {
      summary.firstMissingRequired = {
        rowNum,
        header: missing.header,
        colNum: missing.col + 1,
        enabledRaw: String(enabledRaw == null ? '' : enabledRaw)
      };
    }
  });

  return summary;
}

function resolveSetupIssueSuggestionType_(issue) {
  const type = String((issue && issue.type) || '').trim().toUpperCase();
  const label = String((issue && issue.label) || '').trim();
  const message = String((issue && issue.message) || '').trim();

  if (type === 'ERROR') {
    if (message.indexOf('URL重複') >= 0) return 'URL_DUPLICATE';
    if (message.indexOf('URL/IDが不正です') >= 0 || message.indexOf('URL/ID不正') >= 0 || message.indexOf('スプレッドシートを開けません') >= 0) {
      return 'URL_FORMAT';
    }
    if (message.indexOf('対象シートURL未入力') >= 0 || message.indexOf('拠点スプレッドシートURL未入力') >= 0) return 'MISSING_URL';
    if (message.indexOf('Slack通知先URL未入力') >= 0 || message.indexOf('Slack通知Webhook URL未入力') >= 0) return 'MISSING_WEBHOOK';
  }

  if (type === 'MISSING_REQUIRED') {
    if (label.indexOf(SETUP_HEADERS.SPREADSHEET_URL) >= 0 || message.indexOf(SETUP_HEADERS.SPREADSHEET_URL) >= 0) return 'MISSING_URL';
    if (label.indexOf(SETUP_HEADERS.SLACK_WEBHOOK) >= 0 || message.indexOf(SETUP_HEADERS.SLACK_WEBHOOK) >= 0) return 'MISSING_WEBHOOK';
    return 'MISSING_REQUIRED';
  }
  return '';
}

function buildSetupIssueSuggestionTemplate_(issue, suggestionType) {
  const rowNum = Math.max(getSetupDataStartRow_(), Math.floor(Number((issue && issue.rowNum) || getSetupDataStartRow_())));
  const type = String(suggestionType || '').trim().toUpperCase();

  if (type === 'URL_FORMAT') {
    return [
      `対象行: ${rowNum}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) URL全体またはスプレッドシートIDのみを入力します',
      '2) URL例: https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit',
      '3) ID例: <SPREADSHEET_ID>',
      '4) 修正後に「設定反映」を実行します'
    ].join('\n');
  }

  if (type === 'URL_DUPLICATE') {
    return [
      `対象行: ${rowNum}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) 同じURLを使っている行を確認します（シート検索でURL文字列を検索）',
      '2) この行には別拠点のURL/IDを設定するか、不要なら「有効=FALSE」にします',
      '3) 重複が解消されたら「設定反映」を実行します'
    ].join('\n');
  }

  if (type === 'MISSING_URL') {
    return [
      `対象行: ${rowNum}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) 監視対象のシートURLまたはIDを入力します',
      '2) URL例: https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit',
      '3) 入力後に「設定反映」を実行します'
    ].join('\n');
  }

  if (type === 'MISSING_WEBHOOK') {
    return [
      `対象行: ${rowNum}行目`,
      `対象列: ${SETUP_HEADERS.SLACK_WEBHOOK}`,
      '',
      '修正手順:',
      '1) Slack通知先URLを入力します',
      '2) 形式例: https://hooks.slack.com/services/<T>/<B>/<TOKEN>',
      '3) 入力後に「設定反映」を実行します'
    ].join('\n');
  }

  if (type === 'MISSING_REQUIRED') {
    return [
      `対象行: ${rowNum}行目`,
      '',
      '修正手順:',
      `1) 必須列（${SETUP_HEADERS.SPREADSHEET_URL} / ${SETUP_HEADERS.SLACK_WEBHOOK}）を入力します`,
      '2) 入力後に「設定反映」を実行します'
    ].join('\n');
  }

  return '';
}

function withSetupIssueSuggestion_(issue) {
  const out = Object.assign({}, issue || {});
  const suggestionType = resolveSetupIssueSuggestionType_(out);
  if (!suggestionType) return out;

  const titles = {
    URL_FORMAT: '修正テンプレート: URL形式ミス',
    URL_DUPLICATE: '修正テンプレート: URL重複',
    MISSING_URL: '修正テンプレート: URL未入力',
    MISSING_WEBHOOK: '修正テンプレート: Webhook未入力',
    MISSING_REQUIRED: '修正テンプレート: 必須項目未入力'
  };
  out.suggestionType = suggestionType;
  out.suggestionTitle = titles[suggestionType] || '修正テンプレート';
  out.suggestionTemplate = buildSetupIssueSuggestionTemplate_(out, suggestionType);
  return out;
}

function collectSetupUxIssues_(setupSheet, setupHeaderMap, maxIssues) {
  const sh = setupSheet || initSetupSheet_();
  if (!sh) return [];
  const table = readSetupRows_(sh);
  const headerMap = setupHeaderMap || table.headerMap;
  const limit = Math.max(1, Math.floor(Number(maxIssues || 30)));
  const statusIdx = headerMap.get(SETUP_HEADERS.STATUS);
  const requiredHeaders = (SETUP_UI.REQUIRED_HEADERS || []).map(h => String(h || '')).filter(Boolean);
  const requiredCols = requiredHeaders
    .map(header => ({ header, col: headerMap.get(header) }))
    .filter(item => item.col != null);
  const pushIssue_ = (item) => issues.push(withSetupIssueSuggestion_(item));

  const issues = [];
  table.data.forEach((row, i) => {
    const rowNum = table.dataStartRow + i;
    const rowValues = Array.isArray(row) ? row : [];
    const status = String((statusIdx != null ? rowValues[statusIdx] : '') || '').trim();
    const hasAnyInput = rowValues.some(v => String(v == null ? '' : v).trim() !== '');
    if (!hasAnyInput) return;

    if (isErrorStatus_(status)) {
      pushIssue_({
        type: 'ERROR',
        severity: 0,
        rowNum,
        colNum: (statusIdx != null ? statusIdx + 1 : 1),
        fieldHeader: SETUP_HEADERS.STATUS,
        currentValue: status,
        label: 'ERROR',
        message: status
      });
    }

    if (!getSetupEnabled_(rowValues, headerMap)) return;
    if (isSkipStatus_(status)) return;

    requiredCols.forEach(item => {
      const raw = String((rowValues[item.col] == null ? '' : rowValues[item.col])).trim();
      if (raw) return;
      pushIssue_({
        type: 'MISSING_REQUIRED',
        severity: 1,
        rowNum,
        colNum: item.col + 1,
        fieldHeader: item.header,
        currentValue: raw,
        label: `未入力: ${item.header}`,
        message: `${item.header} が未入力です`
      });
    });

    if (!status) {
      pushIssue_({
        type: 'PENDING',
        severity: 2,
        rowNum,
        colNum: (statusIdx != null ? statusIdx + 1 : 1),
        fieldHeader: SETUP_HEADERS.STATUS,
        currentValue: '',
        label: '未検証',
        message: '設定反映または設定チェックが未実行です'
      });
    }
  });

  issues.sort((a, b) => {
    if (a.severity !== b.severity) return a.severity - b.severity;
    if (a.rowNum !== b.rowNum) return a.rowNum - b.rowNum;
    return a.colNum - b.colNum;
  });
  return issues.slice(0, limit);
}

function getSetupControlRows_(sheet) {
  const dataStart = getSetupDataStartRow_();
  const buffer = Number(SETUP_UI.ROW_BUFFER || 30);
  const usedRows = Math.max(1, sheet.getLastRow() - (dataStart - 1));
  const maxRows = Math.max(1, sheet.getMaxRows() - (dataStart - 1));
  return Math.max(1, Math.min(maxRows, usedRows + buffer));
}

function looksLikeSetupSheet_(sheet) {
  if (!sheet || typeof sheet.getRange !== 'function' || typeof sheet.getLastColumn !== 'function') return false;
  const lc = Math.max(1, Number(sheet.getLastColumn() || 0));
  const headers = sheet.getRange(1, 1, 1, lc).getDisplayValues()[0].map(v => String(v || '').trim());
  return headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL) >= 0 ||
    headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK) >= 0 ||
    headers.indexOf(SETUP_HEADERS.SITE_CODE) >= 0;
}

function migrateSetupSheetNameIfNeeded_(ss) {
  const canonical = String(SHEET_NAMES.SETUP || '').trim();
  const legacySetup = findSheetByNames_(ss, LEGACY_SETUP_SHEET_NAMES || []);
  const current = canonical ? ss.getSheetByName(canonical) : null;

  // 旧仕様で RULES が canonical 名を使っていた場合は退避し、SETUP を優先する
  if (current && legacySetup && current.getSheetId() !== legacySetup.getSheetId()) {
    const currentIsSetup = looksLikeSetupSheet_(current);
    const legacyIsSetup = looksLikeSetupSheet_(legacySetup);
    if (!currentIsSetup && legacyIsSetup) {
      const rulesName = String(SHEET_NAMES.RULES || '').trim();
      if (rulesName && !ss.getSheetByName(rulesName) && typeof current.setName === 'function') {
        try { current.setName(rulesName); } catch (_) {}
      }
      if (typeof legacySetup.setName === 'function') {
        try { legacySetup.setName(canonical); } catch (_) {}
      }
      const migrated = canonical ? ss.getSheetByName(canonical) : null;
      if (migrated) return migrated;
    }
  }

  return migrateSheetNameIfNeeded_(ss, SHEET_NAMES.SETUP, LEGACY_SETUP_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.SETUP].concat(LEGACY_SETUP_SHEET_NAMES));
}

function applySetupEnabledValidation_(sheet, headerMap) {
  if (!sheet || !headerMap) return;
  const enabledCol = headerMap.get(SETUP_HEADERS.ENABLED);
  if (enabledCol == null) return;

  const dataStart = getSetupDataStartRow_();
  const maxRows = Math.max(1, sheet.getMaxRows() - (dataStart - 1));
  const range = sheet.getRange(dataStart, enabledCol + 1, maxRows, 1);
  const options = (SETUP_UI && Array.isArray(SETUP_UI.ENABLED_OPTIONS) && SETUP_UI.ENABLED_OPTIONS.length >= 2)
    ? SETUP_UI.ENABLED_OPTIONS.map(v => String(v))
    : ['ON', 'OFF'];
  const dv = SpreadsheetApp.newDataValidation()
    .requireValueInList(options, true)
    .setAllowInvalid(false)
    .build();
  range.setDataValidation(dv);
  normalizeSetupEnabledRangeValues_(range, options[0], options[1]);
}

function normalizeSetupEnabledValue_(value, onLabel, offLabel) {
  if (value == null) return '';
  if (typeof value === 'boolean') return value ? onLabel : offLabel;
  const raw = String(value).trim();
  if (!raw) return '';
  const lower = raw.toLowerCase();
  if (lower === String(onLabel).toLowerCase() ||
      lower === 'true' || lower === '1' || lower === 'yes' || lower === 'y' || lower === 'on') {
    return onLabel;
  }
  if (lower === String(offLabel).toLowerCase() ||
      lower === 'false' || lower === '0' || lower === 'no' || lower === 'n' || lower === 'off') {
    return offLabel;
  }
  return null;
}

function normalizeSetupEnabledRangeValues_(range, onLabel, offLabel) {
  if (!range || typeof range.getValues !== 'function' || typeof range.setValues !== 'function') return;
  const values = range.getValues();
  let changed = false;
  for (let i = 0; i < values.length; i++) {
    const current = values[i][0];
    const normalized = normalizeSetupEnabledValue_(current, onLabel, offLabel);
    if (normalized == null || normalized === '') continue;
    if (String(current).trim() === normalized) continue;
    values[i][0] = normalized;
    changed = true;
  }
  if (changed) range.setValues(values);
}

function initSetupSheet_(options) {
  const opts = options || {};
  const applyUxRequested = (typeof opts.applyUx === 'boolean') ? opts.applyUx : true;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSetupSheetNameIfNeeded_(ss);
  let created = false;
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAMES.SETUP);
    created = true;
  }

  const migrated = migrateSetupHeadersIfNeeded_(sh);

  const headers = Object.values(SETUP_HEADERS);
  const headerMap = ensureHeaders_(sh, headers);
  const migration = migrateSetupGuideRowToDataRow_(sh, headerMap);
  const guideUpdated = ensureSetupGuideRow_(sh, headerMap);

  if (sh.getLastRow() < getSetupDataStartRow_()) {
    importConfigToSetup_(sh);
  }

  if (applyUxRequested || created || migrated || migration.shifted || migration.skipped || guideUpdated) {
    applySetupUx_(sh, headerMap);
  }
  return sh;
}

function applySetupUx_(sheet, headerMap) {
  if (!sheet || !headerMap) return;
  ensureSetupGuideRow_(sheet, headerMap);
  if (typeof sheet.setFrozenRows === 'function') sheet.setFrozenRows(1);

  if (typeof sheet.setColumnWidth === 'function') {
    Object.keys(SETUP_UI.COLUMN_WIDTHS || {}).forEach(header => {
      const col = headerMap.get(header);
      if (col == null) return;
      sheet.setColumnWidth(col + 1, SETUP_UI.COLUMN_WIDTHS[header]);
    });
  }

  if (typeof sheet.getRange === 'function') {
    const headers = Object.values(SETUP_HEADERS);
    const notes = headers.map(h => {
      const text = (SETUP_UI.HEADER_NOTES || {})[h];
      return text ? String(text) : '';
    });
    const range = sheet.getRange(1, 1, 1, headers.length);
    if (range && typeof range.setNotes === 'function') {
      range.setNotes([notes]);
    }
  }

  applySetupEnabledValidation_(sheet, headerMap);
  applySetupHeaderFormatting_(sheet, headerMap);
  applySetupVisualPolish_(sheet, headerMap);
  protectSetupAutoColumns_(sheet, headerMap);
  applySetupErrorFormatting_(sheet, headerMap);
}

function applySetupVisualPolish_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return;
  const dataStart = getSetupDataStartRow_();
  const guideRow = getSetupGuideRowIndex_();
  const rowCount = getSetupControlRows_(sheet);
  const colCount = Object.values(SETUP_HEADERS).length;

  if (typeof sheet.setFrozenColumns === 'function') sheet.setFrozenColumns(1);
  if (typeof sheet.setTabColor === 'function') sheet.setTabColor(SETUP_UI.TAB_COLOR || '#2563EB');
  if (typeof sheet.setHiddenGridlines === 'function') sheet.setHiddenGridlines(false);
  if (typeof sheet.setRowHeight === 'function') {
    sheet.setRowHeight(1, Number(SETUP_UI.HEADER_ROW_HEIGHT || 30));
  }
  if (rowCount > 0 && typeof sheet.setRowHeights === 'function') {
    sheet.setRowHeights(dataStart, rowCount, Number(SETUP_UI.BODY_ROW_HEIGHT || 24));
  }
  if (useSetupGuideRow_() && typeof sheet.setRowHeight === 'function') {
    sheet.setRowHeight(guideRow, Number(SETUP_UI.GUIDE_ROW_HEIGHT || 26));
  }

  const headerRange = sheet.getRange(1, 1, 1, colCount);
  if (headerRange && typeof headerRange.setVerticalAlignment === 'function') {
    headerRange.setVerticalAlignment('middle');
  }
  if (headerRange && typeof headerRange.setHorizontalAlignment === 'function') {
    headerRange.setHorizontalAlignment('left');
  }

  if (rowCount > 0) {
    const bodyRange = sheet.getRange(dataStart, 1, rowCount, colCount);
    if (bodyRange && typeof bodyRange.setVerticalAlignment === 'function') {
      bodyRange.setVerticalAlignment('middle');
    }
    if (bodyRange && typeof bodyRange.setFontColor === 'function') {
      bodyRange.setFontColor(SETUP_UI.BODY_FG || '#0F172A');
    }
    if (bodyRange && typeof bodyRange.setWrap === 'function') {
      bodyRange.setWrap(true);
    }
  }

  const centerHeaders = [SETUP_HEADERS.ENABLED, SETUP_HEADERS.LAST_UPDATED];
  centerHeaders.forEach(h => {
    const col = headerMap.get(h);
    if (col == null || rowCount <= 0) return;
    const r = sheet.getRange(dataStart, col + 1, rowCount, 1);
    if (r && typeof r.setHorizontalAlignment === 'function') {
      r.setHorizontalAlignment('center');
    }
  });
}

function applySetupHeaderFormatting_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return;
  const required = SETUP_UI.REQUIRED_HEADERS || [];
  const auto = SETUP_UI.AUTO_HEADERS || [];
  const headers = Object.values(SETUP_HEADERS);

  headers.forEach(header => {
    const col = headerMap.get(header);
    if (col == null) return;
    const cell = sheet.getRange(1, col + 1);

    let bg = SETUP_UI.HEADER_BG || '#ECF2FB';
    if (required.indexOf(header) >= 0) bg = SETUP_UI.REQUIRED_HEADER_BG || bg;
    if (auto.indexOf(header) >= 0) bg = SETUP_UI.AUTO_HEADER_BG || bg;

    if (typeof cell.setBackground === 'function') cell.setBackground(bg);
    if (typeof cell.setFontColor === 'function') cell.setFontColor(SETUP_UI.HEADER_FG || '#1F2937');
    if (typeof cell.setFontWeight === 'function') cell.setFontWeight('bold');
  });
}

function protectSetupAutoColumns_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return;
  const dataStart = getSetupDataStartRow_();
  const numRows = getSetupControlRows_(sheet);
  const autoHeaders = SETUP_UI.AUTO_HEADERS || [];
  const PROTECTION_DESC_PREFIX = 'Setup auto column';

  // 毎回保護を積み増さないよう、既存の自動列保護を先に掃除する
  try {
    const protections = (typeof sheet.getProtections === 'function')
      ? (sheet.getProtections(SpreadsheetApp.ProtectionType && SpreadsheetApp.ProtectionType.RANGE) || [])
      : [];
    protections.forEach(p => {
      try {
        if (!p || typeof p.getDescription !== 'function' || typeof p.remove !== 'function') return;
        const desc = String(p.getDescription() || '');
        if (desc.indexOf(PROTECTION_DESC_PREFIX) === 0) p.remove();
      } catch (_) {}
    });
  } catch (_) {}

  autoHeaders.forEach(header => {
    const col = headerMap.get(header);
    if (col == null) return;

    const range = sheet.getRange(dataStart, col + 1, numRows, 1);
    try {
      if (typeof range.protect !== 'function') return;
      const protection = range.protect();
      if (protection && typeof protection.setDescription === 'function') {
        protection.setDescription(`${PROTECTION_DESC_PREFIX}: ${header}`);
      }
      if (protection && typeof protection.setWarningOnly === 'function') {
        protection.setWarningOnly(false);
      }
    } catch (e) {
      try {
        if (typeof range.protect !== 'function') return;
        const warningProtection = range.protect();
        if (warningProtection && typeof warningProtection.setDescription === 'function') {
          warningProtection.setDescription(`${PROTECTION_DESC_PREFIX}(warn): ${header}`);
        }
        if (warningProtection && typeof warningProtection.setWarningOnly === 'function') {
          warningProtection.setWarningOnly(true);
        }
      } catch (_) {}
    }
  });
}

function applySetupMissingRequiredHintFormatting_(sheet, headerMap, dataStart, numRows, statusValues, rowBgs, rowFgs) {
  if (!sheet || !headerMap || numRows <= 0 || typeof sheet.getRange !== 'function') return;
  const requiredHeaders = (SETUP_UI.REQUIRED_HEADERS || []).map(h => String(h || '')).filter(Boolean);
  if (!requiredHeaders.length) return;

  const lastCol = Math.max(sheet.getLastColumn(), Object.values(SETUP_HEADERS).length);
  const dataValues = sheet.getRange(dataStart, 1, numRows, lastCol).getDisplayValues();
  const hintBg = SETUP_UI.REQUIRED_MISSING_BG || '#FFF8E1';
  const hintFg = SETUP_UI.REQUIRED_MISSING_FG || '#8A5A00';

  requiredHeaders.forEach(header => {
    const col = headerMap.get(header);
    if (col == null) return;
    const bgValues = [];
    const fgValues = [];
    const weightValues = [];

    for (let i = 0; i < numRows; i++) {
      const row = dataValues[i] || [];
      const status = String(statusValues[i] || '').trim();
      const enabled = getSetupEnabled_(row, headerMap);
      const raw = String((row[col] == null ? '' : row[col])).trim();
      const isMissing = enabled && !isErrorStatus_(status) && !isSkipStatus_(status) && raw === '';

      if (isMissing) {
        bgValues.push([hintBg]);
        fgValues.push([hintFg]);
        weightValues.push(['bold']);
      } else {
        const fallbackBg = (rowBgs[i] && rowBgs[i][col]) || (SETUP_UI.NORMAL_BG_EVEN || '#FFFFFF');
        const fallbackFg = (rowFgs[i] && rowFgs[i][col]) || (SETUP_UI.BODY_FG || '#0F172A');
        bgValues.push([fallbackBg]);
        fgValues.push([fallbackFg]);
        weightValues.push(['normal']);
      }
    }

    const range = sheet.getRange(dataStart, col + 1, numRows, 1);
    if (typeof range.setBackgrounds === 'function') range.setBackgrounds(bgValues);
    if (typeof range.setFontColors === 'function') range.setFontColors(fgValues);
    if (typeof range.setFontWeights === 'function') range.setFontWeights(weightValues);
  });
}

function applySetupErrorFormatting_(sheet, headerMap) {
  if (!sheet || !headerMap || typeof sheet.getRange !== 'function') return;
  const dataStart = getSetupDataStartRow_();
  const statusIdx = headerMap.get(SETUP_HEADERS.STATUS);
  if (statusIdx == null) return;
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), Object.values(SETUP_HEADERS).length);
  if (lastRow < dataStart) return;
  const numRows = lastRow - dataStart + 1;
  const statusValues = sheet.getRange(dataStart, statusIdx + 1, numRows, 1).getDisplayValues()
    .map(r => String((r && r[0]) || '').trim());

  const rowBgs = [];
  const rowFgs = [];
  const statusFgs = [];
  const statusWeights = [];

  for (let i = 0; i < numRows; i++) {
    const rowNum = i + dataStart;
    const status = statusValues[i];
    const isError = isErrorStatus_(status);
    const isSkip = isSkipStatus_(status);

    const normalBg = (rowNum % 2 === 0)
      ? (SETUP_UI.NORMAL_BG_EVEN || '#FFFFFF')
      : (SETUP_UI.NORMAL_BG_ODD || '#F8FAFC');
    const bg = isError ? SETUP_UI.ERROR_BG : (isSkip ? SETUP_UI.SKIP_BG : normalBg);
    const rowFg = isSkip ? SETUP_UI.SKIP_FG : (SETUP_UI.BODY_FG || '#0F172A');
    const statusFg = isError ? SETUP_UI.ERROR_FG : (isSkip ? SETUP_UI.SKIP_FG : (SETUP_UI.BODY_FG || '#0F172A'));

    rowBgs.push(new Array(lastCol).fill(bg));
    rowFgs.push(new Array(lastCol).fill(rowFg));
    statusFgs.push([statusFg]);
    statusWeights.push(['bold']);
  }

  const bodyRange = sheet.getRange(dataStart, 1, numRows, lastCol);
  if (typeof bodyRange.setBackgrounds === 'function') {
    bodyRange.setBackgrounds(rowBgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const rowRange = sheet.getRange(i + dataStart, 1, 1, lastCol);
      if (typeof rowRange.setBackground === 'function') rowRange.setBackground(rowBgs[i][0]);
    }
  }

  if (typeof bodyRange.setFontColors === 'function') {
    bodyRange.setFontColors(rowFgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const rowRange = sheet.getRange(i + dataStart, 1, 1, lastCol);
      if (typeof rowRange.setFontColor === 'function') rowRange.setFontColor(rowFgs[i][0]);
    }
  }

  const statusRange = sheet.getRange(dataStart, statusIdx + 1, numRows, 1);
  if (typeof statusRange.setFontColors === 'function') {
    statusRange.setFontColors(statusFgs);
  } else {
    for (let i = 0; i < numRows; i++) {
      const statusCell = sheet.getRange(i + dataStart, statusIdx + 1);
      if (typeof statusCell.setFontColor === 'function') statusCell.setFontColor(statusFgs[i][0]);
    }
  }
  if (typeof statusRange.setFontWeights === 'function') {
    statusRange.setFontWeights(statusWeights);
  } else {
    for (let i = 0; i < numRows; i++) {
      const statusCell = sheet.getRange(i + dataStart, statusIdx + 1);
      if (typeof statusCell.setFontWeight === 'function') statusCell.setFontWeight('bold');
    }
  }

  applySetupMissingRequiredHintFormatting_(sheet, headerMap, dataStart, numRows, statusValues, rowBgs, rowFgs);
}

function getSetupEnabled_(row, setupMap) {
  const enabledRaw = row[setupMap.get(SETUP_HEADERS.ENABLED)];
  if (enabledRaw == null || String(enabledRaw).trim() === '') return true;
  return normalizeBool_(enabledRaw);
}

function normalizeSetupInputText_(value) {
  return String(value == null ? '' : value)
    .replace(/[\u200B-\u200D\u2060\uFEFF]/g, '')
    .replace(/[\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]/g, ' ')
    .trim();
}

function findDuplicateSpreadsheetIds_(setupData, setupMap) {
  const dataStartRow = getSetupDataStartRow_();
  const firstRowById = new Map();
  const duplicateRows = new Set();

  for (let i = 0; i < setupData.length; i++) {
    const row = setupData[i];
    const rowNum = i + dataStartRow;
    const url = normalizeSetupInputText_(row[setupMap.get(SETUP_HEADERS.SPREADSHEET_URL)]);
    const webhook = normalizeSetupInputText_(row[setupMap.get(SETUP_HEADERS.SLACK_WEBHOOK)]);
    if (!url && !webhook) continue;
    if (!getSetupEnabled_(row, setupMap)) continue;

    const spreadsheetId = extractSpreadsheetId_(url);
    if (!spreadsheetId) continue;
    if (!firstRowById.has(spreadsheetId)) {
      firstRowById.set(spreadsheetId, rowNum);
      continue;
    }
    duplicateRows.add(rowNum);
  }

  return duplicateRows;
}

function importConfigToSetup_(setupSheet) {
  const sh = setupSheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SETUP);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh || !config) return;
  migrateHeadersWithAliases_(config, Object.values(CONFIG_HEADERS), LEGACY_CONFIG_HEADER_ALIASES);

  const { headerMap: setupMap, dataStartRow } = readSetupRows_(sh);
  const { headerMap: configMap, data: configData } = readTable_(config);
  if (!setupMap.size || !configMap.size || configData.length === 0) return;

  const rows = [];
  for (const row of configData) {
    const enabled = row[configMap.get(CONFIG_HEADERS.ENABLED)];
    const url = row[configMap.get(CONFIG_HEADERS.SPREADSHEET_URL)];
    const webhook = row[configMap.get(CONFIG_HEADERS.SLACK_WEBHOOK)];
    const siteCode = row[configMap.get(CONFIG_HEADERS.SITE_CODE)];
    const status = row[configMap.get(CONFIG_HEADERS.STATUS)];
    const updated = row[configMap.get(CONFIG_HEADERS.LAST_UPDATED)];
    if (!url && !webhook) continue;
    const rec = {};
    rec[SETUP_HEADERS.ENABLED] = enabled;
    rec[SETUP_HEADERS.SPREADSHEET_URL] = url;
    rec[SETUP_HEADERS.SLACK_WEBHOOK] = webhook;
    rec[SETUP_HEADERS.SITE_CODE] = siteCode;
    rec[SETUP_HEADERS.STATUS] = status;
    rec[SETUP_HEADERS.LAST_UPDATED] = updated;
    rows.push(Object.values(SETUP_HEADERS).map(h => rec[h] || ''));
  }

  if (rows.length) {
    const startRow = Math.max(dataStartRow, sh.getLastRow() + 1);
    sh.getRange(startRow, 1, rows.length, Object.values(SETUP_HEADERS).length).setValues(rows);
  }
}

function buildConfigValuesFromRow_(row, headerMap, headers) {
  return headers.map(h => {
    const idx = headerMap.get(h);
    return (idx != null && idx >= 0) ? String(row[idx] || '') : '';
  });
}

function getSiteCodeCacheKey_(spreadsheetId) {
  return `site_code:${spreadsheetId}`;
}

function getCachedSiteCode_(spreadsheetId) {
  if (!APP_CONFIG.SITE_CODE_CACHE_ENABLED) return '';
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return '';
  try {
    return String(props.getProperty(getSiteCodeCacheKey_(spreadsheetId)) || '').trim();
  } catch (_) {
    return '';
  }
}

function setCachedSiteCode_(spreadsheetId, siteCode) {
  if (!APP_CONFIG.SITE_CODE_CACHE_ENABLED) return;
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.setProperty !== 'function') return;
  try {
    const value = String(siteCode || '').trim();
    if (!value) return;
    props.setProperty(getSiteCodeCacheKey_(spreadsheetId), value);
  } catch (_) {}
}

function clearSiteCodeCache_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperties !== 'function' || typeof props.deleteProperty !== 'function') return 0;
  let cleared = 0;
  const all = props.getProperties() || {};
  for (const key in all) {
    if (!Object.prototype.hasOwnProperty.call(all, key)) continue;
    if (String(key).indexOf('site_code:') !== 0) continue;
    try {
      props.deleteProperty(key);
      cleared++;
    } catch (_) {}
  }
  return cleared;
}

function syncSetupToConfig_(options) {
  const opts = options || {};
  const applyUxOnSync = (typeof opts.applyUxOnSync === 'boolean')
    ? opts.applyUxOnSync
    : !!APP_CONFIG.SETUP_UI_APPLY_ON_SYNC;
  const siteCodeResolution = String(opts.siteCodeResolution || 'STRICT').trim().toUpperCase() === 'DEFER'
    ? 'DEFER'
    : 'STRICT';
  const skipUnchanged = (typeof opts.skipUnchanged === 'boolean')
    ? opts.skipUnchanged
    : !!APP_CONFIG.SYNC_SKIP_UNCHANGED;
  const perfEnabled = (typeof opts.perfLog === 'boolean')
    ? opts.perfLog
    : !!APP_CONFIG.PERF_LOG_ENABLED;

  const perf = { last: Date.now(), marks: [] };
  const mark = (label) => {
    if (!perfEnabled) return;
    const now = Date.now();
    perf.marks.push(`${label}=${now - perf.last}ms`);
    perf.last = now;
  };
  const logPerf = (message) => {
    if (!perfEnabled) return;
    try { Logger.log(message); } catch (_) {}
    try { if (typeof console !== 'undefined' && console.log) console.log(message); } catch (_) {}
  };
  const progressInterval = Math.floor(Number(APP_CONFIG.SETUP_SYNC_PROGRESS_INTERVAL || 0));
  const progressToastSec = Math.max(1, Math.floor(Number(APP_CONFIG.SETUP_SYNC_PROGRESS_TOAST_SEC || 2)));

  notifyUser_('設定反映を開始します...', 'INFO');
  const setup = initSetupSheet_({ applyUx: applyUxOnSync });
  const config = initConfigSheet();
  mark('init');

  const { headerMap: setupMap, data: setupData, dataStartRow } = readSetupRows_(setup);
  const trimmedSetup = trimSetupRowsForSync_(setupData, setupMap);
  const syncSetupData = trimmedSetup.rows;
  const { headerMap: configMap, data: rawConfigData } = readTable_(config);
  const configHeaders = Object.values(CONFIG_HEADERS);
  const configData = rawConfigData.map(row => buildConfigValuesFromRow_(row, configMap, configHeaders));

  const duplicateRows = findDuplicateSpreadsheetIds_(syncSetupData, setupMap);
  mark('read');

  const setupIds = new Set();
  const configIndex = new Map();
  const urlIdx = configHeaders.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  const configEnabledIdx = configHeaders.indexOf(CONFIG_HEADERS.ENABLED);
  const configSiteIdx = configHeaders.indexOf(CONFIG_HEADERS.SITE_CODE);
  const configWebhookIdx = configHeaders.indexOf(CONFIG_HEADERS.SLACK_WEBHOOK);
  const configTaskSheetIdx = configHeaders.indexOf(CONFIG_HEADERS.TASK_SHEET_NAME);
  const configMembersSheetIdx = configHeaders.indexOf(CONFIG_HEADERS.MEMBERS_SHEET_NAME);
  const configModeIdx = configHeaders.indexOf(CONFIG_HEADERS.MODE);
  const configNotifyIdx = configHeaders.indexOf(CONFIG_HEADERS.NOTIFY_TIMING);
  const configStatusIdx = configHeaders.indexOf(CONFIG_HEADERS.STATUS);
  const configUpdatedIdx = configHeaders.indexOf(CONFIG_HEADERS.LAST_UPDATED);

  for (let i = 0; i < configData.length; i++) {
    const rowUrl = configData[i][urlIdx];
    const id = extractSpreadsheetId_(rowUrl);
    if (id) configIndex.set(id, i);
  }

  const nowTs = () => Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const toCell = (v) => String(v == null ? '' : v);
  const isSame = (a, b) => toCell(a) === toCell(b);

  const setupRowCount = syncSetupData.length;
  const setupSiteIdx = setupMap.get(SETUP_HEADERS.SITE_CODE);
  const setupStatusIdx = setupMap.get(SETUP_HEADERS.STATUS);
  const setupUpdatedIdx = setupMap.get(SETUP_HEADERS.LAST_UPDATED);
  const setupSiteValues = syncSetupData.map(row => [setupSiteIdx != null ? toCell(row[setupSiteIdx]) : '']);
  const setupStatusValues = syncSetupData.map(row => [setupStatusIdx != null ? toCell(row[setupStatusIdx]) : '']);
  const setupUpdatedValues = syncSetupData.map(row => [setupUpdatedIdx != null ? toCell(row[setupUpdatedIdx]) : '']);
  let setupSiteDirty = false;
  let setupStatusDirty = false;
  let setupUpdatedDirty = false;

  const applySetupState_ = (rowIndex, statusText, siteCode, options) => {
    const optsState = options || {};
    const currentStatus = setupStatusValues[rowIndex] ? setupStatusValues[rowIndex][0] : '';
    const currentSite = setupSiteValues[rowIndex] ? setupSiteValues[rowIndex][0] : '';
    const nextStatus = (statusText == null) ? currentStatus : toCell(statusText);
    const nextSite = (siteCode == null) ? currentSite : toCell(siteCode);

    const statusChanged = !isSame(currentStatus, nextStatus);
    const siteChanged = !isSame(currentSite, nextSite);

    if (statusText != null && setupStatusIdx != null && statusChanged) {
      setupStatusValues[rowIndex][0] = nextStatus;
      setupStatusDirty = true;
    }
    if (siteCode != null && setupSiteIdx != null && siteChanged) {
      setupSiteValues[rowIndex][0] = nextSite;
      setupSiteDirty = true;
    }
    if (setupUpdatedIdx != null) {
      if (optsState.clearUpdated) {
        if (!isSame(setupUpdatedValues[rowIndex][0], '')) {
          setupUpdatedValues[rowIndex][0] = '';
          setupUpdatedDirty = true;
        }
      } else if (statusChanged || siteChanged) {
        const ts = nowTs();
        if (!isSame(setupUpdatedValues[rowIndex][0], ts)) {
          setupUpdatedValues[rowIndex][0] = ts;
          setupUpdatedDirty = true;
        }
      }
    }
  };

  const clearSetupStateForEmptyRow_ = (rowIndex) => {
    applySetupState_(rowIndex, '', '', { clearUpdated: true });
  };

  let updated = 0;
  let errors = 0;
  let configDirty = false;
  let openByIdCount = 0;

  for (let i = 0; i < syncSetupData.length; i++) {
    if (progressInterval > 0 && syncSetupData.length > progressInterval && i > 0 && (i % progressInterval) === 0) {
      notifyUser_(`設定反映中... ${i}/${syncSetupData.length}`, 'INFO', { toastSec: progressToastSec });
    }

    const row = syncSetupData[i];
    const rowNum = i + dataStartRow;
    const url = normalizeSetupInputText_(row[setupMap.get(SETUP_HEADERS.SPREADSHEET_URL)]);
    const webhook = normalizeSetupInputText_(row[setupMap.get(SETUP_HEADERS.SLACK_WEBHOOK)]);
    if (!url && !webhook) {
      clearSetupStateForEmptyRow_(i);
      continue;
    }
    const enabled = getSetupEnabled_(row, setupMap);

    if (!enabled) {
      applySetupState_(i, buildSkipStatus_('disabled'));
      continue;
    }

    if (!url) {
      applySetupState_(i, buildErrorStatus_('対象シートURL未入力', `${SETUP_HEADERS.SPREADSHEET_URL}を入力してください`));
      errors++;
      continue;
    }

    if (!webhook) {
      applySetupState_(i, buildErrorStatus_('Slack通知先URL未入力', `${SETUP_HEADERS.SLACK_WEBHOOK}を入力してください`));
      errors++;
      continue;
    }

    const spreadsheetId = extractSpreadsheetId_(url);
    if (!spreadsheetId) {
      applySetupState_(i, buildErrorStatus_('URL/IDが不正です', 'URL全体またはIDを貼り直してください'));
      errors++;
      continue;
    }

    if (duplicateRows.has(rowNum)) {
      applySetupState_(i, buildErrorStatus_('URL重複（上の行と重複）', '重複しているURLを整理してください'));
      errors++;
      continue;
    }

    const existingIdx = configIndex.get(spreadsheetId);
    const existingRow = (existingIdx != null) ? configData[existingIdx] : null;
    const rec = existingRow ? existingRow.slice() : new Array(configHeaders.length).fill('');

    // 既存site_codeがある場合は再取得を省略して高速化
    let siteCode = toCell(rec[configSiteIdx]).trim();
    if (!siteCode) siteCode = getCachedSiteCode_(spreadsheetId);
    if (!siteCode) {
      if (siteCodeResolution === 'DEFER') {
        siteCode = normalizeSiteCode_('', spreadsheetId);
      } else {
        let sheetName = '';
        try {
          const openStart = Date.now();
          const target = SpreadsheetApp.openById(spreadsheetId);
          openByIdCount++;
          if (perfEnabled) perf.marks.push(`site_code_resolve=${Date.now() - openStart}ms`);
          sheetName = (target && typeof target.getName === 'function') ? target.getName() : '';
        } catch (e) {
          applySetupState_(i, buildErrorStatus_('スプレッドシートを開けません', '共有権限とURL/IDを確認してください'));
          errors++;
          continue;
        }
        siteCode = normalizeSiteCode_(sheetName, spreadsheetId);
      }
      setCachedSiteCode_(spreadsheetId, siteCode);
    } else {
      setCachedSiteCode_(spreadsheetId, siteCode);
    }

    const nextValues = rec.slice();
    nextValues[configEnabledIdx] = enabled ? 'TRUE' : 'FALSE';
    nextValues[configSiteIdx] = siteCode;
    nextValues[urlIdx] = toCell(url);
    nextValues[configWebhookIdx] = toCell(webhook);
    nextValues[configTaskSheetIdx] = toCell(nextValues[configTaskSheetIdx] || SHEET_NAMES.TASKS_DEFAULT);
    nextValues[configMembersSheetIdx] = toCell(nextValues[configMembersSheetIdx] || SHEET_NAMES.MEMBERS_DEFAULT);
    nextValues[configModeIdx] = toCell(normalizeConfigMode_(nextValues[configModeIdx] || APP_CONFIG.DEFAULT_MODE));
    nextValues[configNotifyIdx] = toCell(normalizeNotifyTiming_(nextValues[configNotifyIdx] || APP_CONFIG.DEFAULT_NOTIFY_TIMING));
    nextValues[configStatusIdx] = buildOkStatus_();

    let configChanged = (existingIdx == null) || !skipUnchanged;
    if (!configChanged && existingRow) {
      for (let col = 0; col < nextValues.length; col++) {
        if (col === configUpdatedIdx) continue;
        if (!isSame(existingRow[col], nextValues[col])) {
          configChanged = true;
          break;
        }
      }
    }

    if (configChanged) {
      nextValues[configUpdatedIdx] = nowTs();
      if (existingIdx != null) {
        configData[existingIdx] = nextValues;
      } else {
        configIndex.set(spreadsheetId, configData.length);
        configData.push(nextValues);
      }
      configDirty = true;
      updated++;
    }

    applySetupState_(i, buildOkStatus_(), siteCode);

    setupIds.add(spreadsheetId);
  }
  mark('validate+build');

  // Setupに存在しないConfig行は無効化
  for (let i = 0; i < configData.length; i++) {
    const rowUrl = configData[i][urlIdx];
    const id = extractSpreadsheetId_(rowUrl);
    if (!id || setupIds.has(id)) continue;
    const before = configData[i];
    const after = before.slice();
    after[configEnabledIdx] = 'FALSE';
    after[configStatusIdx] = buildSkipStatus_('設定シートに未登録');
    const changed = !isSame(before[configEnabledIdx], after[configEnabledIdx]) ||
      !isSame(before[configStatusIdx], after[configStatusIdx]);
    if (!changed && skipUnchanged) continue;
    after[configUpdatedIdx] = nowTs();
    configData[i] = after;
    configDirty = true;
  }

  if (configDirty && configData.length > 0) {
    config.getRange(2, 1, configData.length, configHeaders.length).setValues(configData);
    clearRuntimeCache_();
  }
  mark('write_config');

  if (setupRowCount > 0) {
    if (setupSiteDirty && setupSiteIdx != null) {
      setup.getRange(dataStartRow, setupSiteIdx + 1, setupRowCount, 1).setValues(setupSiteValues);
    }
    if (setupStatusDirty && setupStatusIdx != null) {
      setup.getRange(dataStartRow, setupStatusIdx + 1, setupRowCount, 1).setValues(setupStatusValues);
    }
    if (setupUpdatedDirty && setupUpdatedIdx != null) {
      setup.getRange(dataStartRow, setupUpdatedIdx + 1, setupRowCount, 1).setValues(setupUpdatedValues);
    }
  }
  mark('write_setup');

  if (setupStatusDirty) {
    applySetupErrorFormatting_(setup, setupMap);
  }
  try { applySheetVisibility_(); } catch (_) {}
  mark('format');

  logPerf(`[PERF] syncSetupToConfig_: ${perf.marks.join(', ')} | updated=${updated}, errors=${errors}, openById=${openByIdCount}, rows=${setupRowCount}, siteCodeResolution=${siteCodeResolution}`);
  let summaryText = '';
  try {
    const summary = buildSetupStatusSummary_(setup, setupMap);
    if (summary && summary.configuredRows > 0) {
      summaryText = ` / OK=${summary.okRows} / SKIP=${summary.skipRows} / 入力不足=${summary.missingRequiredRows}`;
    }
  } catch (_) {}
  notifyUser_(`設定反映完了: 更新=${updated} / エラー=${errors}${summaryText}`, errors ? 'WARN' : 'INFO');
  return { updated, errors, processedRows: setupRowCount, siteCodeResolution };
}

function validateConfig_() {
  notifyUser_('設定チェックを開始します...', 'INFO');
  const configs = cfgLoadAll();
  let ok = 0;
  let ng = 0;
  const statusUpdates = [];
  const withActionHint_ = (msg) => {
    const text = String(msg || '').trim();
    if (!text) return '';
    const hints = {
      '拠点ID未入力': '拠点IDを入力してください',
      '拠点ID未入力': '拠点IDを入力してください',
      '拠点コード未入力': '拠点IDを入力してください',
      '拠点ID不正': '拠点IDを候補値から選び直してください',
      '拠点コード不正': '拠点IDを候補値から選び直してください',
      '対象シートURL未入力': `${SETUP_HEADERS.SPREADSHEET_URL}を入力してください`,
      '拠点スプレッドシートURL未入力': `${SETUP_HEADERS.SPREADSHEET_URL}を入力してください`,
      'Slack通知先URL未入力': `${SETUP_HEADERS.SLACK_WEBHOOK}を入力してください`,
      'Slack通知Webhook URL未入力': `${SETUP_HEADERS.SLACK_WEBHOOK}を入力してください`,
      'URL/ID不正': 'URL全体またはIDを貼り直してください',
      '通知モード不正': '通知モードを候補値から選び直してください',
      '通知タイミング不正': '通知タイミングを候補値から選び直してください',
      'タスクシート未検出': 'タスクシート名/IDを確認してください',
      'メンバーシート未検出': 'メンバーシート名/IDを確認してください',
      'スプレッドシートを開けません': '共有権限とURL/IDを確認してください'
    };
    const hint = hints[text] || '入力値と参照先シートを確認して再実行してください';
    return `${text}（対処: ${hint}）`;
  };

  for (const cfg of configs) {
    if (!cfg[CONFIG_HEADERS.ENABLED]) continue;
    const errors = [];

    const url = cfg[CONFIG_HEADERS.SPREADSHEET_URL];
    const webhook = cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
    const siteCode = cfg[CONFIG_HEADERS.SITE_CODE];

    if (!siteCode) errors.push('拠点ID未入力');
    if (!url) errors.push('対象シートURL未入力');
    if (!webhook) errors.push('Slack通知先URL未入力');

    const spreadsheetId = extractSpreadsheetId_(url);
    if (!spreadsheetId) errors.push('URL/ID不正');

    if (cfg[CONFIG_HEADERS.MODE] && CONFIG_VALIDATIONS.MODE.indexOf(normalizeConfigMode_(cfg[CONFIG_HEADERS.MODE])) === -1) {
      errors.push('通知モード不正');
    }
    if (cfg[CONFIG_HEADERS.NOTIFY_TIMING] && CONFIG_VALIDATIONS.NOTIFY_TIMING.indexOf(normalizeNotifyTiming_(cfg[CONFIG_HEADERS.NOTIFY_TIMING])) === -1) {
      errors.push('通知タイミング不正');
    }

    if (errors.length === 0 && spreadsheetId) {
      try {
        const ss = SpreadsheetApp.openById(spreadsheetId);
        const taskInfo = resolveSheetByConfig_(
          ss,
          cfg[CONFIG_HEADERS.TASK_SHEET_ID],
          cfg[CONFIG_HEADERS.TASK_SHEET_NAME],
          SHEET_NAMES.TASKS_DEFAULT
        );
        const membersInfo = resolveSheetByConfig_(
          ss,
          cfg[CONFIG_HEADERS.MEMBERS_SHEET_ID],
          cfg[CONFIG_HEADERS.MEMBERS_SHEET_NAME],
          SHEET_NAMES.MEMBERS_DEFAULT
        );
        if (!taskInfo.sheet) errors.push('タスクシート未検出');
        if (!membersInfo.sheet) errors.push('メンバーシート未検出');
      } catch (e) {
        errors.push('スプレッドシートを開けません');
      }
    }

    if (errors.length) {
      statusUpdates.push({
        spreadsheetIdOrUrl: url || spreadsheetId,
        statusText: buildErrorStatus_(errors.map(withActionHint_).join(' / '))
      });
      ng++;
    } else {
      statusUpdates.push({
        spreadsheetIdOrUrl: url || spreadsheetId,
        statusText: buildOkStatus_()
      });
      ok++;
    }
  }

  applyConfigStatusBatch_(statusUpdates);
  notifyUser_(`設定チェック完了: 正常=${ok} / エラー=${ng}`, ng ? 'WARN' : 'INFO');
}

function composeConfigStatusText_(status, msg) {
  const statusText = String(status == null ? '' : status).trim();
  const msgText = String(msg == null ? '' : msg).trim();
  if (statusText && msgText) {
    if (statusText === buildOkStatus_() && msgText === buildOkStatus_()) {
      return buildOkStatus_();
    }
    if (isErrorStatus_(statusText) || isSkipStatus_(statusText)) {
      return statusText;
    }
    return `${statusText}: ${msgText}`;
  }
  return statusText || msgText;
}

function applyConfigStatusBatch_(updates) {
  const list = Array.isArray(updates) ? updates : [];
  if (list.length === 0) return { updated: 0 };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh) return { updated: 0 };
  migrateHeadersWithAliases_(sh, Object.values(CONFIG_HEADERS), LEGACY_CONFIG_HEADER_ALIASES);

  const { headerMap, data } = readTable_(sh);
  if (!headerMap.has(CONFIG_HEADERS.STATUS) || !headerMap.has(CONFIG_HEADERS.LAST_UPDATED) || !headerMap.has(CONFIG_HEADERS.SPREADSHEET_URL)) {
    return { updated: 0 };
  }
  if (data.length === 0) return { updated: 0 };

  const statusCol = headerMap.get(CONFIG_HEADERS.STATUS);
  const updatedCol = headerMap.get(CONFIG_HEADERS.LAST_UPDATED);
  const urlCol = headerMap.get(CONFIG_HEADERS.SPREADSHEET_URL);
  const ts = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  const byId = new Map();
  const byUrl = new Map();
  for (let i = 0; i < data.length; i++) {
    const rowUrl = String(data[i][urlCol] || '').trim();
    if (rowUrl && !byUrl.has(rowUrl)) byUrl.set(rowUrl, i);
    const rowId = extractSpreadsheetId_(rowUrl);
    if (rowId && !byId.has(rowId)) byId.set(rowId, i);
  }

  const statusValues = data.map(row => [row[statusCol]]);
  const updatedValues = data.map(row => [row[updatedCol]]);
  let statusDirty = false;
  let updatedDirty = false;
  let changedCount = 0;

  list.forEach(item => {
    if (!item) return;
    const key = String(item.spreadsheetIdOrUrl || '').trim();
    if (!key) return;
    const targetId = extractSpreadsheetId_(key);
    const idx = (targetId && byId.has(targetId))
      ? byId.get(targetId)
      : (byUrl.has(key) ? byUrl.get(key) : null);
    if (idx == null) return;

    const nextStatus = (item.statusText != null)
      ? String(item.statusText).trim()
      : composeConfigStatusText_(item.status, item.msg);
    if (statusValues[idx][0] !== nextStatus) {
      statusValues[idx][0] = nextStatus;
      statusDirty = true;
      changedCount++;
    }
    if (updatedValues[idx][0] !== ts) {
      updatedValues[idx][0] = ts;
      updatedDirty = true;
    }
  });

  if (statusDirty) {
    sh.getRange(2, statusCol + 1, data.length, 1).setValues(statusValues);
  }
  if (updatedDirty) {
    sh.getRange(2, updatedCol + 1, data.length, 1).setValues(updatedValues);
  }
  if (statusDirty || updatedDirty) clearRuntimeCache_();
  return { updated: changedCount };
}

/**
 * Configシートのステータス列を更新する
 * @param {string} spreadsheetIdOrUrl - 対象のSpreadsheet ID もしくは URL
 * @param {string} status - 状態種別
 * @param {string} msg - 詳細メッセージ
 */
function updateConfigStatus_(spreadsheetIdOrUrl, status, msg) {
  applyConfigStatusBatch_([{
    spreadsheetIdOrUrl,
    statusText: composeConfigStatusText_(status, msg)
  }]);
}

function applyConfigSheetIdsBatch_(patches) {
  const list = Array.isArray(patches) ? patches : [];
  if (list.length === 0) return { updated: 0 };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh) return { updated: 0 };
  migrateHeadersWithAliases_(sh, Object.values(CONFIG_HEADERS), LEGACY_CONFIG_HEADER_ALIASES);

  const { headerMap, data } = readTable_(sh);
  if (!headerMap.has(CONFIG_HEADERS.SPREADSHEET_URL) || data.length === 0) return { updated: 0 };

  const urlCol = headerMap.get(CONFIG_HEADERS.SPREADSHEET_URL);
  const taskCol = headerMap.has(CONFIG_HEADERS.TASK_SHEET_ID) ? headerMap.get(CONFIG_HEADERS.TASK_SHEET_ID) : null;
  const membersCol = headerMap.has(CONFIG_HEADERS.MEMBERS_SHEET_ID) ? headerMap.get(CONFIG_HEADERS.MEMBERS_SHEET_ID) : null;

  const byId = new Map();
  const byUrl = new Map();
  for (let i = 0; i < data.length; i++) {
    const rowUrl = String(data[i][urlCol] || '').trim();
    if (rowUrl && !byUrl.has(rowUrl)) byUrl.set(rowUrl, i);
    const rowId = extractSpreadsheetId_(rowUrl);
    if (rowId && !byId.has(rowId)) byId.set(rowId, i);
  }

  const taskValues = (taskCol != null) ? data.map(row => [row[taskCol]]) : null;
  const membersValues = (membersCol != null) ? data.map(row => [row[membersCol]]) : null;
  let taskDirty = false;
  let membersDirty = false;
  let changed = 0;

  list.forEach(item => {
    if (!item) return;
    const key = String(item.spreadsheetIdOrUrl || '').trim();
    if (!key) return;
    const targetId = extractSpreadsheetId_(key);
    const idx = (targetId && byId.has(targetId))
      ? byId.get(targetId)
      : (byUrl.has(key) ? byUrl.get(key) : null);
    if (idx == null) return;

    const taskSheetId = normalizeSheetId_(item.taskSheetId);
    const membersSheetId = normalizeSheetId_(item.membersSheetId);

    if (taskCol != null && taskSheetId != null) {
      const current = normalizeSheetId_(taskValues[idx][0]);
      if (current == null && String(taskValues[idx][0] || '') !== String(taskSheetId)) {
        taskValues[idx][0] = taskSheetId;
        taskDirty = true;
        changed++;
      }
    }
    if (membersCol != null && membersSheetId != null) {
      const current = normalizeSheetId_(membersValues[idx][0]);
      if (current == null && String(membersValues[idx][0] || '') !== String(membersSheetId)) {
        membersValues[idx][0] = membersSheetId;
        membersDirty = true;
        changed++;
      }
    }
  });

  if (taskDirty && taskCol != null) {
    sh.getRange(2, taskCol + 1, data.length, 1).setValues(taskValues);
  }
  if (membersDirty && membersCol != null) {
    sh.getRange(2, membersCol + 1, data.length, 1).setValues(membersValues);
  }
  if (taskDirty || membersDirty) clearRuntimeCache_();
  return { updated: changed };
}

/**
 * ConfigシートのシートID列を更新する
 * @param {string} spreadsheetIdOrUrl - 対象のSpreadsheet ID もしくは URL
 * @param {object} sheetIds - { taskSheetId, membersSheetId }
 */
function updateConfigSheetIds_(spreadsheetIdOrUrl, sheetIds) {
  if (!sheetIds) return;
  applyConfigSheetIdsBatch_([{
    spreadsheetIdOrUrl,
    taskSheetId: sheetIds.taskSheetId,
    membersSheetId: sheetIds.membersSheetId
  }]);
}
