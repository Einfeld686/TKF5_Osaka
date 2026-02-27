// onEditトリガー同期＆メニューCode

/** onEdit（インストール型）トリガーの台帳同期＆メニュー **/

const CLOCK_TRIGGER_PROFILE = {
  CORE_MINIMAL: 'CORE_MINIMAL',
  FULL: 'FULL'
};
const CLOCK_TRIGGER_PROFILE_PROPERTY_KEY = 'clock:trigger_profile';

function syncTriggersFromConfig() {
  const rows = cfgLoadAll().filter(r => r[CONFIG_HEADERS.ENABLED]);
  const want = new Set(rows.map(r => extractSpreadsheetId_(r[CONFIG_HEADERS.SPREADSHEET_URL])));

  const trigs = ScriptApp.getProjectTriggers();
  const map = new Map();
  trigs.forEach(t => {
    if (t.getEventType() === ScriptApp.EventType.ON_EDIT && t.getTriggerSourceId()) {
      map.set(t.getTriggerSourceId(), t);
    }
  });

  // 追加
  for (const id of want) {
    if (!map.has(id)) {
      ScriptApp.newTrigger('handleEdit').forSpreadsheet(id).onEdit().create();
    }
  }
  // 削除
  for (const [srcId, trig] of map) {
    if (!want.has(srcId)) ScriptApp.deleteTrigger(trig);
  }
}

function normalizeClockTriggerProfile_(value) {
  const profile = String(value || '').trim().toUpperCase();
  if (profile === CLOCK_TRIGGER_PROFILE.CORE_MINIMAL) return CLOCK_TRIGGER_PROFILE.CORE_MINIMAL;
  return CLOCK_TRIGGER_PROFILE.FULL;
}

function getClockTriggerProfile_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return CLOCK_TRIGGER_PROFILE.FULL;
  try {
    return normalizeClockTriggerProfile_(props.getProperty(CLOCK_TRIGGER_PROFILE_PROPERTY_KEY));
  } catch (_) {
    return CLOCK_TRIGGER_PROFILE.FULL;
  }
}

function setClockTriggerProfile_(profile) {
  const normalized = normalizeClockTriggerProfile_(profile);
  const props = getDocumentPropertiesSafe_();
  if (props && typeof props.setProperty === 'function') {
    try { props.setProperty(CLOCK_TRIGGER_PROFILE_PROPERTY_KEY, normalized); } catch (_) {}
  }
  return normalized;
}

function getClockTriggerTargets_(profile) {
  const base = [
    {
      handler: 'nightlyScanAndQueue',
      hour: APP_CONFIG.NIGHTLY_TRIGGER_HOUR,
      minute: APP_CONFIG.NIGHTLY_TRIGGER_NEAR_MINUTE
    },
    {
      handler: 'morningDispatch',
      hour: APP_CONFIG.MORNING_TRIGGER_HOUR,
      minute: APP_CONFIG.MORNING_TRIGGER_NEAR_MINUTE
    },
    {
      handler: 'watchdogRepairTriggers_',
      hour: APP_CONFIG.WATCHDOG_TRIGGER_HOUR,
      minute: APP_CONFIG.WATCHDOG_TRIGGER_NEAR_MINUTE
    }
  ];
  const normalized = normalizeClockTriggerProfile_(profile);
  if (normalized === CLOCK_TRIGGER_PROFILE.CORE_MINIMAL) return base;
  return base.concat([
    {
      handler: 'dispatchDigestMorning_',
      hour: APP_CONFIG.DIGEST_MORNING_HOUR,
      minute: APP_CONFIG.DIGEST_MORNING_MINUTE
    },
    {
      handler: 'dispatchDigestEvening_',
      hour: APP_CONFIG.DIGEST_EVENING_HOUR,
      minute: APP_CONFIG.DIGEST_EVENING_MINUTE
    }
  ]);
}

function setupTimeTriggers_(options) {
  const opts = options || {};
  const profile = setClockTriggerProfile_(opts.profile || getClockTriggerProfile_());
  const managedClockHandlers = getManagedClockTriggerHandlers_(CLOCK_TRIGGER_PROFILE.FULL);
  const targets = getClockTriggerTargets_(profile);
  const targetHandlers = new Set(managedClockHandlers);
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getEventType() === ScriptApp.EventType.CLOCK) {
      const handler = t.getHandlerFunction();
      if (targetHandlers.has(handler)) ScriptApp.deleteTrigger(t);
    }
  });

  const allowedMinutes = new Set([0, 15, 30, 45]);

  targets.forEach(t => {
    const hour = (typeof t.hour === 'number' && t.hour >= 0 && t.hour <= 23) ? t.hour : 0;
    let builder = ScriptApp.newTrigger(t.handler).timeBased().everyDays(1).atHour(hour);
    if (allowedMinutes.has(t.minute)) builder = builder.nearMinute(t.minute);
    builder.create();
  });
  return { profile, count: targets.length };
}

function getManagedClockTriggerHandlers_(profile) {
  return getClockTriggerTargets_(profile).map(target => target.handler);
}

function syncEsFormSubmitTrigger_() {
  const activeId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const esCfg = loadEsConfig_();
  let blockingReason = '';
  if (esCfg && esCfg.enabled) {
    try {
      if (typeof validateEsConfigForRuntime_ === 'function') {
        validateEsConfigForRuntime_(esCfg);
      } else {
        if (!String(esCfg.siteCode || '').trim()) throw new Error('ES設定: 拠点ID未入力');
        if (!String(esCfg.responseSheetName || '').trim()) throw new Error('ES設定: フォーム回答シート名未入力');
        if (!String(esCfg.parentFolderId || '').trim()) throw new Error('ES設定: 親フォルダID未入力');
      }
    } catch (err) {
      blockingReason = (err && err.message) ? err.message : String(err || 'ES設定エラー');
    }
  }
  const shouldEnable = !!(esCfg && esCfg.enabled && !blockingReason);

  const managedHandlers = new Set(['onEsFormSubmit_', 'onFormSubmit']);
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) return;
    if (t.getTriggerSourceId && t.getTriggerSourceId() !== activeId) return;
    const handler = t.getHandlerFunction ? t.getHandlerFunction() : '';
    if (managedHandlers.has(handler)) ScriptApp.deleteTrigger(t);
  });

  if (shouldEnable) {
    ScriptApp.newTrigger('onEsFormSubmit_').forSpreadsheet(activeId).onFormSubmit().create();
  } else if (esCfg && esCfg.enabled && blockingReason) {
    if (typeof setEsConfigStatus_ === 'function') {
      setEsConfigStatus_(esCfg, buildErrorStatus_(blockingReason));
    }
  }
  return { enabled: shouldEnable, reason: blockingReason };
}

function initEsIntegration_() {
  notifyUser_('ES連携初期化を開始します...', 'INFO');
  try {
    initEsConfigSheet_();
    initEsCasesSheet_();
    const esCfg = loadEsConfig_();
    if (esCfg.enabled && esCfg.siteCode) {
      ensureDefaultManualEventRulesForSite_(esCfg.siteCode);
    }
    validateRules_();
    const syncResult = syncEsFormSubmitTrigger_();
    notifyUser_(`ES連携初期化が完了しました（フォーム連携=${syncResult.enabled ? '有効' : '無効'}）。`, 'INFO');
  } catch (e) {
    notifyUser_(`ES連携初期化に失敗しました: ${e.message}`, 'ERROR');
  }
}

function setupCentral_() {
  notifyUser_('初期セットアップを開始します...', 'INFO');
  try {
    const isFullUx = true;

    initSetupSheet_({ applyUx: true });
    syncSetupToConfig_({
      applyUxOnSync: false,
      siteCodeResolution: isFullUx ? 'STRICT' : 'DEFER'
    });
    const taskLayoutMigration = migrateLegacyTaskSheetsTopRow_();
    if (taskLayoutMigration && taskLayoutMigration.updated > 0) {
      notifyUser_(`お仕事管理タブの先頭に1行追加しました（${taskLayoutMigration.updated}シート）。`, 'INFO');
    }

    if (isFullUx) {
      initRulesSheet_();
      initEventsSheet_();
      if (typeof initPreferencesArtifacts_ === 'function') initPreferencesArtifacts_();
      if (typeof initDashboardArtifacts_ === 'function') initDashboardArtifacts_();
      initEsConfigSheet_();
      initEsCasesSheet_();
      migrateLegacyNotifyTimingToRules_();
      const esCfg = loadEsConfig_();
      if (esCfg.enabled && esCfg.siteCode) {
        ensureDefaultManualEventRulesForSite_(esCfg.siteCode);
      }
      validateRules_();
    }

    syncTriggersFromConfig();
    if (isFullUx) {
      syncEsFormSubmitTrigger_();
      setupTimeTriggers_({ profile: CLOCK_TRIGGER_PROFILE.FULL });
    } else {
      setupTimeTriggers_({ profile: CLOCK_TRIGGER_PROFILE.CORE_MINIMAL });
    }
    if (typeof clearRuntimeCache_ === 'function') clearRuntimeCache_();
    if (typeof applySheetVisibility_ === 'function') {
      applySheetVisibility_();
    } else if (typeof enforceSetupOnlyVisibility_ === 'function') {
      enforceSetupOnlyVisibility_();
    }
    try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
    notifyUser_(
      isFullUx
        ? '初期セットアップが完了しました。'
        : '最小初期化が完了しました。詳細検証は「設定反映」で実行されます。',
      'INFO'
    );
  } catch (e) {
    notifyUser_(`初期セットアップに失敗しました: ${e.message}`, 'ERROR');
  }
}

function addSetupRow_() {
  const sh = initSetupSheet_();
  if (!sh) return;
  const row = Object.values(SETUP_HEADERS).map(h => (h === SETUP_HEADERS.ENABLED ? 'TRUE' : ''));
  const rowNum = Math.max(getSetupDataStartRow_(), sh.getLastRow() + 1);
  sh.getRange(rowNum, 1, 1, row.length).setValues([row]);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const headerMap = readTable_(sh).headerMap;
    const targetCol = (headerMap.get(SETUP_HEADERS.SPREADSHEET_URL) != null)
      ? headerMap.get(SETUP_HEADERS.SPREADSHEET_URL) + 1
      : 2;
    const target = sh.getRange(rowNum, targetCol, 1, 1);
    if (ss && typeof ss.setActiveSheet === 'function') ss.setActiveSheet(sh);
    if (ss && typeof ss.setActiveRange === 'function') ss.setActiveRange(target);
  } catch (_) {}
  notifyUser_(`設定シートに新しい入力行を追加しました（${rowNum}行目）。`, 'INFO');
}

function runPostSyncTasks_() {
  const isFullUx = true;
  initRulesSheet_();
  initEventsSheet_();
  const taskLayoutMigration = migrateLegacyTaskSheetsTopRow_();
  if (taskLayoutMigration && taskLayoutMigration.updated > 0) {
    notifyUser_(`お仕事管理タブの先頭に1行追加しました（${taskLayoutMigration.updated}シート）。`, 'INFO');
  }
  if (isFullUx) {
    if (typeof initPreferencesArtifacts_ === 'function') initPreferencesArtifacts_();
    if (typeof initDashboardArtifacts_ === 'function') initDashboardArtifacts_();
    initEsConfigSheet_();
    initEsCasesSheet_();
  }
  migrateLegacyNotifyTimingToRules_();
  if (isFullUx) {
    const esCfg = loadEsConfig_();
    if (esCfg.enabled && esCfg.siteCode) {
      ensureDefaultManualEventRulesForSite_(esCfg.siteCode);
    }
  }
  validateRules_();
  syncTriggersFromConfig();
  setupTimeTriggers_({ profile: CLOCK_TRIGGER_PROFILE.FULL });
  if (isFullUx) syncEsFormSubmitTrigger_();
  if (typeof clearRuntimeCache_ === 'function') clearRuntimeCache_();
  if (typeof applySheetVisibility_ === 'function') {
    applySheetVisibility_();
  } else if (typeof enforceSetupOnlyVisibility_ === 'function') {
    enforceSetupOnlyVisibility_();
  }
}

function isTaskDeadlineLikeForMigration_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) return true;
  if (typeof value === 'number' && isFinite(value)) return true;
  const text = String(value == null ? '' : value).trim();
  if (!text) return false;
  if (/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}/.test(text)) return true;
  if (/^\d{1,2}[\/-]\d{1,2}([\/-]\d{2,4})?$/.test(text)) return true;
  return false;
}

function shouldInsertTopRowForLegacyTaskLayout_(taskSheet) {
  if (!taskSheet || typeof taskSheet.getRange !== 'function') return false;
  const taskStartCol = Number(TASK_SHEET_LAYOUT.TASK_START_COLUMN || 5);
  const taskNameRow = Number(TASK_SHEET_LAYOUT.TASK_NAME_ROW || 5);
  const deadlineRow = Number(TASK_SHEET_LAYOUT.DEADLINE_ROW || 6);
  const fileUrlRow = Number(TASK_SHEET_LAYOUT.FILE_URL_ROW || 7);
  const staffCol = Number(TASK_SHEET_LAYOUT.STAFF_NAME_COLUMN || 4);
  const lastCol = Number(taskSheet.getLastColumn ? taskSheet.getLastColumn() : 0);
  if (!lastCol || lastCol < taskStartCol || taskNameRow <= 1) return false;

  const sampleCols = Math.max(1, Math.min(5, lastCol - taskStartCol + 1));
  const legacyTaskRow = taskNameRow - 1;
  const legacyTaskText = taskSheet.getRange(legacyTaskRow, taskStartCol, 1, sampleCols).getDisplayValues()[0];
  const currentTaskRaw = taskSheet.getRange(taskNameRow, taskStartCol, 1, sampleCols).getValues()[0];
  const currentDeadlineText = taskSheet.getRange(deadlineRow, taskStartCol, 1, sampleCols).getDisplayValues()[0];
  const marker = String(taskSheet.getRange(fileUrlRow, staffCol, 1, 1).getDisplayValues()[0][0] || '').trim();

  const legacyHasTaskText = legacyTaskText.some(v => String(v || '').trim() !== '');
  const currentLooksDeadline = currentTaskRaw.some(v => isTaskDeadlineLikeForMigration_(v));
  const currentDeadlineLooksUrl = currentDeadlineText.some(v => /^https?:\/\//i.test(String(v || '').trim()));
  const markerLooksStaffName = !!marker && !/^https?:\/\//i.test(marker);

  return legacyHasTaskText && currentLooksDeadline && currentDeadlineLooksUrl && markerLooksStaffName;
}

function insertTopRowForTaskLayoutMigration_(taskSheet) {
  if (!taskSheet) return false;
  if (typeof taskSheet.insertRowsBefore === 'function') {
    taskSheet.insertRowsBefore(1, 1);
    return true;
  }
  if (typeof taskSheet.getRange !== 'function' ||
      typeof taskSheet.getLastRow !== 'function' ||
      typeof taskSheet.getLastColumn !== 'function') {
    return false;
  }

  const rows = Math.max(0, Number(taskSheet.getLastRow() || 0));
  const cols = Math.max(1, Number(taskSheet.getLastColumn() || 1));
  const values = rows > 0 ? taskSheet.getRange(1, 1, rows, cols).getValues() : [];
  const next = [new Array(cols).fill('')].concat(values);
  taskSheet.getRange(1, 1, next.length, cols).setValues(next);
  return true;
}

function migrateLegacyTaskSheetsTopRow_() {
  const list = (typeof cfgLoadAll === 'function') ? cfgLoadAll() : [];
  const configs = Array.isArray(list) ? list : [];
  const seen = new Set();
  const ssById = new Map();
  let checked = 0;
  let updated = 0;
  let errors = 0;

  configs.forEach(cfg => {
    if (!cfg || !cfg[CONFIG_HEADERS.ENABLED]) return;
    const spreadsheetId = extractSpreadsheetId_(cfg[CONFIG_HEADERS.SPREADSHEET_URL] || '');
    if (!spreadsheetId) return;

    try {
      let target = ssById.get(spreadsheetId);
      if (!target) {
        target = SpreadsheetApp.openById(spreadsheetId);
        ssById.set(spreadsheetId, target);
      }
      const taskInfo = resolveSheetByConfig_(
        target,
        cfg[CONFIG_HEADERS.TASK_SHEET_ID],
        cfg[CONFIG_HEADERS.TASK_SHEET_NAME],
        SHEET_NAMES.TASKS_DEFAULT
      );
      if (!taskInfo || !taskInfo.sheet) return;

      const key = `${spreadsheetId}:${String(taskInfo.sheetId != null ? taskInfo.sheetId : taskInfo.sheet.getName())}`;
      if (seen.has(key)) return;
      seen.add(key);
      checked++;

      if (!shouldInsertTopRowForLegacyTaskLayout_(taskInfo.sheet)) return;
      if (insertTopRowForTaskLayoutMigration_(taskInfo.sheet)) updated++;
    } catch (_) {
      errors++;
    }
  });

  return { checked, updated, errors };
}

function syncSetupAndTriggers_() {
  syncSetupToConfig_();
  runPostSyncTasks_();
}

function findFirstSetupErrorCell_(setupSheet) {
  const sh = setupSheet || initSetupSheet_();
  if (!sh) return null;
  const table = readSetupRows_(sh);
  const statusIdx = table.headerMap.get(SETUP_HEADERS.STATUS);
  if (statusIdx == null) return null;

  for (let i = 0; i < table.data.length; i++) {
    const status = String((table.data[i] && table.data[i][statusIdx]) || '').trim();
    if (!isErrorStatus_(status)) continue;
    const rowNum = table.dataStartRow + i;
    return {
      rowNum,
      status,
      range: sh.getRange(rowNum, statusIdx + 1, 1, 1)
    };
  }
  return null;
}

function findFirstSetupMissingRequiredCell_(setupSheet) {
  const sh = setupSheet || initSetupSheet_();
  if (!sh) return null;
  const table = readSetupRows_(sh);
  const requiredHeaders = (SETUP_UI.REQUIRED_HEADERS || []).map(h => String(h || '')).filter(Boolean);
  if (!requiredHeaders.length) return null;
  const statusIdx = table.headerMap.get(SETUP_HEADERS.STATUS);
  const requiredCols = requiredHeaders
    .map(header => ({ header, col: table.headerMap.get(header) }))
    .filter(item => item.col != null);
  if (!requiredCols.length) return null;

  for (let i = 0; i < table.data.length; i++) {
    const row = table.data[i] || [];
    const status = String((statusIdx != null ? row[statusIdx] : '') || '').trim();
    if (!getSetupEnabled_(row, table.headerMap)) continue;
    if (isSkipStatus_(status)) continue;

    const missing = requiredCols.find(item => String(row[item.col] == null ? '' : row[item.col]).trim() === '');
    if (!missing) continue;
    const rowNum = table.dataStartRow + i;
    return {
      rowNum,
      header: missing.header,
      colNum: missing.col + 1,
      status,
      range: sh.getRange(rowNum, missing.col + 1, 1, 1)
    };
  }
  return null;
}

function focusSetupError_(setupSheet, errorInfo) {
  if (!setupSheet || !errorInfo || !errorInfo.range) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    if (ss && typeof ss.setActiveSheet === 'function') ss.setActiveSheet(setupSheet);
  } catch (_) {}
  try {
    if (ss && typeof ss.setActiveRange === 'function') {
      ss.setActiveRange(errorInfo.range);
    } else if (typeof errorInfo.range.activate === 'function') {
      errorInfo.range.activate();
    }
  } catch (_) {}
}

function quickSetupFlow_() {
  notifyUser_('かんたん設定を開始します...', 'INFO');

  const setup = initSetupSheet_({ applyUx: true });
  syncSetupToConfig_({ applyUxOnSync: false });
  const firstError = findFirstSetupErrorCell_(setup);
  if (firstError) {
    focusSetupError_(setup, firstError);
    notifyUser_(`かんたん設定を停止しました: ${firstError.rowNum}行目のエラーを修正してください`, 'WARN');
    return { ok: false, reason: 'setup_error', rowNum: firstError.rowNum, status: firstError.status };
  }

  runPostSyncTasks_();
  validateConfig_();
  notifyUser_('かんたん設定が完了しました。', 'INFO');
  return { ok: true };
}

function jumpToFirstSetupError_() {
  const setup = initSetupSheet_({ applyUx: true });
  const firstError = findFirstSetupErrorCell_(setup);
  if (!firstError) {
    notifyUser_('設定シートにERROR行はありません。', 'INFO');
    return { ok: false, reason: 'no_error' };
  }
  focusSetupError_(setup, firstError);
  notifyUser_(`ERROR行へ移動しました: ${firstError.rowNum}行目`, 'WARN');
  return { ok: true, rowNum: firstError.rowNum, status: firstError.status };
}

function jumpToFirstSetupMissingRequired_() {
  const setup = initSetupSheet_({ applyUx: true });
  const firstMissing = findFirstSetupMissingRequiredCell_(setup);
  if (!firstMissing) {
    notifyUser_('入力不足セルはありません。', 'INFO');
    return { ok: false, reason: 'no_missing_required' };
  }
  focusSetupError_(setup, firstMissing);
  notifyUser_(`入力不足セルへ移動しました: ${firstMissing.rowNum}行目「${firstMissing.header}」`, 'WARN');
  return {
    ok: true,
    rowNum: firstMissing.rowNum,
    header: firstMissing.header,
    colNum: firstMissing.colNum
  };
}

function jumpToSetupCell_(rowNum, colNum) {
  const setup = initSetupSheet_({ applyUx: true });
  if (!setup) return { ok: false, reason: 'setup_not_found' };
  const row = Math.max(getSetupDataStartRow_(), Math.floor(Number(rowNum || getSetupDataStartRow_())));
  const col = Math.max(1, Math.floor(Number(colNum || 1)));
  const range = setup.getRange(row, col, 1, 1);
  focusSetupError_(setup, { rowNum: row, range });
  return { ok: true, rowNum: row, colNum: col };
}

function showSetupStatusSummary_() {
  const setup = initSetupSheet_({ applyUx: true });
  if (!setup) return { ok: false, reason: 'setup_not_found' };

  const table = readSetupRows_(setup);
  const summary = (typeof buildSetupStatusSummary_ === 'function')
    ? buildSetupStatusSummary_(setup, table.headerMap)
    : null;
  if (!summary) {
    notifyUser_('設定サマリーを作成できませんでした。', 'WARN');
    return { ok: false, reason: 'summary_unavailable' };
  }

  const lines = [
    '設定サマリー',
    '',
    `設定行: ${summary.configuredRows} / 全${summary.totalRows}`,
    `有効: ${summary.enabledRows} / 無効: ${summary.disabledRows}`,
    `正常: ${summary.okRows} / 要修正: ${summary.errorRows} / 対象外: ${summary.skipRows} / 保留: ${summary.pendingRows}`,
    `入力不足: ${summary.missingRequiredRows}`
  ];
  if (summary.firstError) {
    lines.push(`次の要修正: ${summary.firstError.rowNum}行目`);
  } else if (summary.firstMissingRequired) {
    lines.push(`次の入力不足: ${summary.firstMissingRequired.rowNum}行目「${summary.firstMissingRequired.header}」`);
  }

  const message = lines.join('\n');
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (_) {
    notifyUser_(message, 'INFO', { toastSec: 8 });
    return { ok: true, summary, fallback: 'toast' };
  }
  return { ok: true, summary };
}

function getSetupUxSnapshot_() {
  const setup = initSetupSheet_({ applyUx: true });
  if (!setup) return { ok: false, reason: 'setup_not_found', summary: null, issues: [] };
  const table = readSetupRows_(setup);
  const summary = (typeof buildSetupStatusSummary_ === 'function')
    ? buildSetupStatusSummary_(setup, table.headerMap)
    : null;
  const issues = (typeof collectSetupUxIssues_ === 'function')
    ? collectSetupUxIssues_(setup, table.headerMap, 50)
    : [];
  return {
    ok: true,
    generatedAt: Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
    sheetName: setup.getName(),
    summary,
    issues
  };
}

function buildSetupAssistantHtml_(snapshot) {
  const seed = JSON.stringify(snapshot || {}).replace(/<\//g, '<\\/');
  return `<!doctype html>
<html lang="ja">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>設定アシスタント</title>
  <style>
    :root {
      --bg1: #f8fbff;
      --bg2: #eef4ff;
      --card: #ffffff;
      --line: #d8e2f1;
      --text: #1f2b3d;
      --muted: #5f6d83;
      --error: #b3261e;
      --warn: #8a5a00;
      --ok: #117a43;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 14px;
      color: var(--text);
      font: 13px/1.45 "Hiragino Sans", "Noto Sans JP", sans-serif;
      background:
        radial-gradient(circle at 0% 0%, #dfeeff 0%, transparent 45%),
        linear-gradient(180deg, var(--bg2), var(--bg1));
    }
    .card {
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 12px;
      box-shadow: 0 8px 20px rgba(33, 64, 125, 0.08);
      padding: 12px;
      margin-bottom: 10px;
    }
    h1 { margin: 0 0 8px; font-size: 16px; }
    .meta { color: var(--muted); font-size: 11px; margin-top: 4px; }
    .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }
    .m {
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #f9fbff;
      padding: 7px 8px;
    }
    .m b { display: block; font-size: 14px; }
    .m span { color: var(--muted); font-size: 11px; }
    .actions {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 6px;
    }
    .toolbar {
      display: grid;
      grid-template-columns: 1fr;
      gap: 6px;
      margin-bottom: 8px;
    }
    .search {
      width: 100%;
      border: 1px solid #c7d7ef;
      border-radius: 8px;
      background: #fff;
      padding: 7px 9px;
      font: inherit;
      color: var(--text);
    }
    .search:focus {
      outline: none;
      border-color: #7ca3da;
      box-shadow: 0 0 0 2px rgba(124, 163, 218, 0.18);
    }
    .chips {
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
    }
    .chip {
      border: 1px solid #c8d7ee;
      background: #f7faff;
      color: #355485;
      border-radius: 999px;
      padding: 4px 8px;
      font-size: 11px;
      cursor: pointer;
    }
    .chip.active {
      border-color: #5e86c5;
      background: #e8f0ff;
      color: #1e3a68;
      font-weight: 700;
    }
    button {
      border: 1px solid #c7d7ef;
      background: linear-gradient(180deg, #ffffff, #f0f6ff);
      color: var(--text);
      border-radius: 8px;
      padding: 7px 8px;
      font: inherit;
      cursor: pointer;
    }
    button:hover { border-color: #8fb0df; }
    ul { list-style: none; margin: 0; padding: 0; }
    li {
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      padding: 8px;
      margin-bottom: 6px;
    }
    .tag {
      display: inline-block;
      font-weight: 700;
      font-size: 10px;
      letter-spacing: .02em;
      padding: 2px 6px;
      border-radius: 999px;
      margin-right: 6px;
      border: 1px solid transparent;
    }
    .tag.error { color: var(--error); background: #fee9e7; border-color: #f6c5c0; }
    .tag.missing { color: var(--warn); background: #fff4da; border-color: #f3d6a3; }
    .tag.pending { color: #475569; background: #eef2f7; border-color: #d6dde7; }
    .rowlink {
      margin-top: 6px;
      border: 1px solid #d8e2f1;
      background: #f7faff;
      border-radius: 6px;
      padding: 4px 6px;
      font-size: 11px;
      color: #2f4a7d;
    }
    .suggestion {
      margin-top: 6px;
      border: 1px solid #d8e2f1;
      border-radius: 6px;
      background: #f8fbff;
      padding: 4px 6px;
    }
    .suggestion > summary {
      cursor: pointer;
      color: #2f4a7d;
      font-size: 11px;
      font-weight: 700;
    }
    .template {
      margin: 6px 0 0;
      font: 11px/1.45 ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      white-space: pre-wrap;
      color: #1f2b3d;
      background: #fff;
      border: 1px solid #e2e8f0;
      border-radius: 6px;
      padding: 6px;
    }
    .issue-head {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
    }
    .field {
      color: var(--muted);
      font-size: 11px;
    }
    .helper-actions {
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
      margin-top: 6px;
    }
    .copybtn {
      margin-top: 0;
      border: 1px solid #c9d8ef;
      background: #f9fbff;
      color: #2f4a7d;
      border-radius: 6px;
      padding: 4px 6px;
      font-size: 11px;
    }
    .copybtn.copied {
      border-color: #8bc6a6;
      color: #116b3e;
      background: #ecf9f1;
    }
    .empty { color: var(--ok); margin: 0; }
  </style>
</head>
<body>
  <div class="card">
    <h1>設定アシスタント</h1>
    <div id="meta" class="meta">読み込み中...</div>
    <div class="grid" id="metrics"></div>
  </div>

  <div class="card">
    <div class="actions">
      <button onclick="runAction('sync')">設定反映</button>
      <button onclick="runAction('validate')">設定チェック</button>
      <button onclick="runAction('jumpError')">ERRORへ移動</button>
      <button onclick="runAction('jumpMissing')">入力不足へ移動</button>
    </div>
  </div>

  <div class="card">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
      <strong>優先修正リスト</strong>
      <div style="display:flex;gap:6px;">
        <button onclick="jumpFirstIssue()">最優先へ移動</button>
        <button onclick="refreshSnapshot()">更新</button>
      </div>
    </div>
    <div class="toolbar">
      <input id="searchBox" class="search" placeholder="行番号 / エラー文 / 列名で検索" oninput="render(currentSnapshot)" />
      <div id="filterChips" class="chips"></div>
    </div>
    <ul id="issues"></ul>
  </div>

  <script>
    const seed = ${seed};
    let currentSnapshot = seed || {};
    let currentFilter = 'ALL';
    let currentRenderedIssues = [];

    function toText(v) { return String(v == null ? '' : v); }
    function esc(v) {
      return toText(v)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }
    function shortText(v, maxLen) {
      const text = toText(v);
      const limit = Number(maxLen || 64);
      if (text.length <= limit) return text;
      return text.slice(0, Math.max(1, limit - 1)) + '…';
    }
    function normalizeIssueType(type) {
      const t = toText(type).toUpperCase();
      if (t === 'ERROR') return 'ERROR';
      if (t === 'MISSING_REQUIRED') return 'MISSING_REQUIRED';
      if (t === 'PENDING') return 'PENDING';
      return 'OTHER';
    }
    function getIssueCounts(issues) {
      const list = Array.isArray(issues) ? issues : [];
      const counts = { ALL: list.length, ERROR: 0, MISSING_REQUIRED: 0, PENDING: 0 };
      list.forEach((item) => {
        const key = normalizeIssueType(item && item.type);
        if (counts[key] == null) counts[key] = 0;
        counts[key] += 1;
      });
      return counts;
    }
    function renderFilterChips(issues) {
      const counts = getIssueCounts(issues);
      const defs = [
        { key: 'ALL', label: 'すべて' },
        { key: 'ERROR', label: 'ERROR' },
        { key: 'MISSING_REQUIRED', label: '未入力' },
        { key: 'PENDING', label: '未検証' }
      ];
      const root = document.getElementById('filterChips');
      root.innerHTML = defs.map((d) => {
        const active = d.key === currentFilter ? ' active' : '';
        const count = Number(counts[d.key] || 0);
        return '<button class="chip' + active + '" onclick="setFilter(\\'' + d.key + '\\')">' +
          esc(d.label) + ' (' + esc(count) + ')' +
        '</button>';
      }).join('');
    }
    function setFilter(filterKey) {
      currentFilter = toText(filterKey || 'ALL').toUpperCase() || 'ALL';
      render(currentSnapshot);
    }
    function getSearchQuery() {
      const el = document.getElementById('searchBox');
      return el ? toText(el.value || '').trim().toLowerCase() : '';
    }
    function matchesIssueFilter(item) {
      if (currentFilter === 'ALL') return true;
      return normalizeIssueType(item && item.type) === currentFilter;
    }
    function matchesIssueSearch(item, query) {
      const q = toText(query || '').trim().toLowerCase();
      if (!q) return true;
      const targets = [
        toText(item && item.rowNum),
        toText(item && item.label),
        toText(item && item.message),
        toText(item && item.fieldHeader),
        toText(item && item.suggestionTitle)
      ];
      return targets.some((t) => t.toLowerCase().indexOf(q) >= 0);
    }
    function getVisibleIssues(issues) {
      const list = Array.isArray(issues) ? issues : [];
      const q = getSearchQuery();
      return list.filter((item) => matchesIssueFilter(item) && matchesIssueSearch(item, q));
    }
    async function writeToClipboard(text) {
      const value = toText(text);
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(value);
        return true;
      }
      const ta = document.createElement('textarea');
      ta.value = value;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      const copied = document.execCommand('copy');
      document.body.removeChild(ta);
      return !!copied;
    }
    async function copyTemplate(issueIndex, button) {
      const issue = currentRenderedIssues[Number(issueIndex)];
      if (!issue || !issue.suggestionTemplate) return;
      try {
        await writeToClipboard(issue.suggestionTemplate);
        if (button && button.classList) {
          const before = button.textContent;
          button.classList.add('copied');
          button.textContent = 'コピー済み';
          setTimeout(() => {
            button.classList.remove('copied');
            button.textContent = before || 'テンプレートをコピー';
          }, 1200);
        }
      } catch (e) {
        console.error(e);
      }
    }
    function jumpFirstIssue() {
      const first = currentRenderedIssues[0];
      if (!first) return;
      jumpTo(first.rowNum, first.colNum);
    }

    function render(snapshot) {
      const data = snapshot && typeof snapshot === 'object' ? snapshot : {};
      currentSnapshot = data;
      const summary = data.summary || {};
      const issues = Array.isArray(data.issues) ? data.issues : [];
      renderFilterChips(issues);
      const visibleIssues = getVisibleIssues(issues);
      currentRenderedIssues = visibleIssues;
      document.getElementById('meta').innerHTML =
        'シート: <b>' + esc(data.sheetName || '設定') + '</b> / 更新: ' + esc(data.generatedAt || '-');

      const metrics = [
        ['設定行', summary.configuredRows || 0],
        ['有効', summary.enabledRows || 0],
        ['ERROR', summary.errorRows || 0],
        ['入力不足', summary.missingRequiredRows || 0]
      ];
      document.getElementById('metrics').innerHTML = metrics.map(([label, val]) =>
        '<div class="m"><b>' + esc(val) + '</b><span>' + esc(label) + '</span></div>'
      ).join('');

      const list = document.getElementById('issues');
      if (!visibleIssues.length) {
        list.innerHTML = issues.length
          ? '<p class="empty">条件に一致する項目がありません。</p>'
          : '<p class="empty">修正が必要な項目はありません。</p>';
        return;
      }
      list.innerHTML = visibleIssues.map((item, idx) => {
        const type = toText(item.type);
        const tagClass = type === 'ERROR' ? 'error' : (type === 'MISSING_REQUIRED' ? 'missing' : 'pending');
        const tagText = type === 'ERROR' ? 'ERROR' : (type === 'MISSING_REQUIRED' ? '未入力' : '未検証');
        const row = Number(item.rowNum || 0);
        const col = Number(item.colNum || 1);
        const field = toText(item.fieldHeader || '');
        const current = toText(item.currentValue || '');
        const currentLabel = current ? ('現在値: ' + shortText(current, 80)) : '現在値: （空）';
        const suggestionTitle = toText(item.suggestionTitle || '修正テンプレート');
        const suggestionTemplate = toText(item.suggestionTemplate || '');
        const suggestionHtml = suggestionTemplate
          ? '<details class="suggestion"><summary>' + esc(suggestionTitle) + '</summary><pre class="template">' + esc(suggestionTemplate) + '</pre></details>'
          : '';
        return '' +
          '<li>' +
            '<div class="issue-head"><span class="tag ' + tagClass + '">' + esc(tagText) + '</span>' + esc(item.label || '') + '</div>' +
            '<div class="field">行: ' + esc(row + '行目') + (field ? ' / 列: ' + esc(field) : '') + '</div>' +
            '<div style="margin-top:4px;color:#4b5a73;">' + esc(item.message || '') + '</div>' +
            '<div class="field">' + esc(currentLabel) + '</div>' +
            suggestionHtml +
            '<div class="helper-actions">' +
              (suggestionTemplate ? '<button class="copybtn" onclick="copyTemplate(' + idx + ', this)">テンプレートをコピー</button>' : '') +
              '<button class="rowlink" onclick="jumpTo(' + row + ',' + col + ')">対象セルへ移動: ' + esc(row + '行目') + '</button>' +
            '</div>' +
          '</li>';
      }).join('');
    }

    function onFailure(err) {
      console.error(err);
    }

    function refreshSnapshot() {
      google.script.run
        .withSuccessHandler(render)
        .withFailureHandler(onFailure)
        .getSetupUxSnapshot_();
    }

    function runAction(action) {
      const runner = google.script.run
        .withSuccessHandler(refreshSnapshot)
        .withFailureHandler(onFailure);
      if (action === 'sync') return runner.syncSetupAndTriggers_();
      if (action === 'validate') return runner.validateConfig_();
      if (action === 'jumpError') return runner.jumpToFirstSetupError_();
      if (action === 'jumpMissing') return runner.jumpToFirstSetupMissingRequired_();
      return null;
    }

    function jumpTo(rowNum, colNum) {
      google.script.run
        .withSuccessHandler(refreshSnapshot)
        .withFailureHandler(onFailure)
        .jumpToSetupCell_(rowNum, colNum);
    }

    render(seed);
  </script>
</body>
</html>`;
}

function showSetupInputHelp_() {
  const message = [
    '設定シート入力ヘルプ',
    '',
    '1) 「有効」は通常TRUEのままでOK',
    '2) 「対象シートURL」はURL全体またはIDを入力',
    '   例: https://docs.google.com/spreadsheets/d/... または 1Abc...',
    '3) 「Slack通知先URL」を入力',
    '   例: https://hooks.slack.com/services/...',
    '4) 「設定反映」を実行し、「状態」がERRORの行を修正',
    '5) 「入力不足セルへ移動」または「設定サマリーを表示」で不足を確認'
  ].join('\n');
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (_) {
    notifyUser_(message, 'INFO', { toastSec: 8 });
    return { ok: true, fallback: 'toast' };
  }
  notifyUser_('入力ヘルプを表示しました。', 'INFO');
  return { ok: true };
}

function watchdogRepairTriggers_() {
  notifyUser_('トリガー自己修復を開始します...', 'INFO');
  try {
    syncTriggersFromConfig();
    setupTimeTriggers_();
    const esResult = syncEsFormSubmitTrigger_();
    notifyUser_(`トリガー自己修復が完了しました（ESフォーム連携=${esResult.enabled ? '有効' : '無効'}）。`, 'INFO');
    return { ok: true, esEnabled: !!esResult.enabled };
  } catch (e) {
    notifyUser_(`トリガー自己修復に失敗しました: ${e.message}`, 'ERROR');
    return { ok: false, error: e.message };
  }
}

function runOpsHealthCheck_() {
  notifyUser_('運用ヘルスチェックを開始します...', 'INFO');
  try {
    const snapshot = collectOpsHealthSnapshot_();
    const notes = [];
    if (snapshot.missingClockHandlers.length > 0) notes.push(`CLOCK欠損=${snapshot.missingClockHandlers.join(',')}`);
    if (snapshot.missingOnEditIds.length > 0) notes.push(`onEdit欠損=${snapshot.missingOnEditIds.length}`);
    if (snapshot.missingEsFormTrigger) notes.push('ESフォームトリガー欠損');
    if (snapshot.stalePendingCount > 0) notes.push(`古い送信待ち=${snapshot.stalePendingCount}`);
    if (snapshot.dlqLast24h >= Number(APP_CONFIG.HEALTHCHECK_DLQ_ALERT_THRESHOLD || 0)) {
      notes.push(`DLQ(24h)=${snapshot.dlqLast24h}`);
    }
    if (snapshot.configErrorCount > 0) notes.push(`設定エラー=${snapshot.configErrorCount}`);

    const ok = notes.length === 0;
    const message = ok
      ? '運用ヘルスチェック: 問題は検出されませんでした'
      : `運用ヘルスチェック: ${notes.join(' / ')}`;
    notifyUser_(message, ok ? 'INFO' : 'WARN');
    return Object.assign({ ok }, snapshot);
  } catch (e) {
    notifyUser_(`運用ヘルスチェックに失敗しました: ${e.message}`, 'ERROR');
    return { ok: false, error: e.message };
  }
}

function collectOpsHealthSnapshot_() {
  const triggers = ScriptApp.getProjectTriggers();
  const managedClockHandlers = getManagedClockTriggerHandlers_();
  const clockHandlers = new Set();
  const onEditSourceIds = new Set();
  const activeId = SpreadsheetApp.getActiveSpreadsheet().getId();
  let hasEsFormTrigger = false;

  triggers.forEach(t => {
    const eventType = t.getEventType ? t.getEventType() : '';
    const handler = t.getHandlerFunction ? String(t.getHandlerFunction() || '') : '';
    const sourceId = t.getTriggerSourceId ? t.getTriggerSourceId() : '';
    if (eventType === ScriptApp.EventType.CLOCK) {
      clockHandlers.add(handler);
    } else if (eventType === ScriptApp.EventType.ON_EDIT && sourceId) {
      onEditSourceIds.add(sourceId);
    } else if (eventType === ScriptApp.EventType.ON_FORM_SUBMIT) {
      if (sourceId === activeId && handler === 'onEsFormSubmit_') hasEsFormTrigger = true;
    }
  });

  const missingClockHandlers = managedClockHandlers.filter(h => !clockHandlers.has(h));

  const enabledConfigs = cfgLoadAll().filter(r => r[CONFIG_HEADERS.ENABLED]);
  const wantedOnEditIds = new Set(
    enabledConfigs
      .map(r => extractSpreadsheetId_(r[CONFIG_HEADERS.SPREADSHEET_URL]))
      .filter(id => !!id)
  );
  const missingOnEditIds = Array.from(wantedOnEditIds).filter(id => !onEditSourceIds.has(id));

  const esCfg = loadEsConfig_();
  const esShouldEnable = !!(
    esCfg &&
    esCfg.enabled &&
    String(esCfg.siteCode || '').trim() &&
    String(esCfg.responseSheetName || '').trim() &&
    String(esCfg.parentFolderId || '').trim()
  );
  const missingEsFormTrigger = esShouldEnable && !hasEsFormTrigger;

  const queueStats = collectQueueHealthStats_();
  const configErrorCount = collectConfigErrorCount_();

  return {
    missingClockHandlers,
    missingOnEditIds,
    missingEsFormTrigger,
    stalePendingCount: queueStats.stalePendingCount,
    dlqLast24h: queueStats.dlqLast24h,
    configErrorCount
  };
}

function collectQueueHealthStats_() {
  const now = Date.now();
  const staleHours = Math.max(1, Number(APP_CONFIG.HEALTHCHECK_STALE_PENDING_HOURS || 26));
  const staleThresholdMs = now - (staleHours * 3600000);
  const recentDlqThresholdMs = now - 24 * 3600000;

  const active = SpreadsheetApp.getActiveSpreadsheet();
  const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
  if (!qsh || qsh.getLastRow() < 2) return { stalePendingCount: 0, dlqLast24h: 0 };

  migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
  const idxStatus = headerMap.get(QUEUE_HEADERS.STATUS);
  if (idxStatus == null) return { stalePendingCount: 0, dlqLast24h: 0 };
  const idxCreatedAt = headerMap.get(QUEUE_HEADERS.CREATED_AT);
  const idxLastAttemptAt = headerMap.get(QUEUE_HEADERS.LAST_ATTEMPT_AT);
  const idxDeadLetterAt = headerMap.get(QUEUE_HEADERS.DEAD_LETTER_AT);

  const values = qsh.getRange(2, 1, qsh.getLastRow() - 1, qsh.getLastColumn()).getValues();
  let stalePendingCount = 0;
  let dlqLast24h = 0;
  values.forEach(row => {
    const status = normalizeQueueStatus_(row[idxStatus]);
    if (status === QUEUE_OPTIONS.STATUS.PENDING || status === QUEUE_OPTIONS.STATUS.RETRY_PENDING) {
      const ts = parseDateLikeForHealth_(idxLastAttemptAt != null ? row[idxLastAttemptAt] : null) ||
        parseDateLikeForHealth_(idxCreatedAt != null ? row[idxCreatedAt] : null);
      if (ts && ts.getTime() < staleThresholdMs) stalePendingCount++;
      return;
    }
    if (status === QUEUE_OPTIONS.STATUS.SKIP || status === QUEUE_OPTIONS.STATUS.FAILED) {
      const ts = parseDateLikeForHealth_(idxDeadLetterAt != null ? row[idxDeadLetterAt] : null);
      if (ts && ts.getTime() >= recentDlqThresholdMs) dlqLast24h++;
    }
  });
  return { stalePendingCount, dlqLast24h };
}

function collectConfigErrorCount_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  const sh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.CONFIG, LEGACY_CONFIG_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.CONFIG].concat(LEGACY_CONFIG_SHEET_NAMES));
  if (!sh || sh.getLastRow() < 2) return 0;
  migrateHeadersWithAliases_(sh, Object.values(CONFIG_HEADERS), LEGACY_CONFIG_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, Object.values(CONFIG_HEADERS));
  const idxStatus = headerMap.get(CONFIG_HEADERS.STATUS);
  if (idxStatus == null) return 0;
  const values = sh.getRange(2, idxStatus + 1, sh.getLastRow() - 1, 1).getDisplayValues();
  let errors = 0;
  values.forEach(v => {
    if (isErrorStatus_(v && v[0])) errors++;
  });
  return errors;
}

function parseDateLikeForHealth_(value) {
  if (typeof parseDateLikeValue_ === 'function') {
    return parseDateLikeValue_(value);
  }
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) return value;
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return null;
  const d = new Date(raw);
  if (isNaN(d)) return null;
  return d;
}

function regenerateRulesFromLegacy_() {
  notifyUser_('通知ルールの初期化/再生成を開始します...', 'INFO');
  try {
    initRulesSheet_();
    initEventsSheet_();
    const migrated = migrateLegacyNotifyTimingToRules_();
    notifyUser_(`通知ルールの再生成完了: 追加=${migrated.added || 0}`, 'INFO');
  } catch (e) {
    notifyUser_(`通知ルールの再生成に失敗しました: ${e.message}`, 'ERROR');
  }
}

function validateRulesMenu_() {
  validateRules_();
}

function getMainMenuTitle_() {
  return 'かんたん設定';
}

function renderMainMenu_(ui) {
  const targetUi = ui || SpreadsheetApp.getUi();
  targetUi
    .createMenu(getMainMenuTitle_())
    .addItem('設定アシスタントを開く', 'openSetupAssistant_')
    .addToUi();
}

function setBasicViewMode_() {
  if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.BASIC);
  if (typeof applySheetVisibility_ === 'function') {
    applySheetVisibility_({ mode: UI_VIEW_MODE.BASIC });
  } else if (typeof enforceSetupOnlyVisibility_ === 'function') {
    enforceSetupOnlyVisibility_();
  }
  try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
  notifyUser_('表示を「基本」に切り替えました（設定シートのみ表示）。', 'INFO');
}

function setAdvancedViewMode_() {
  if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.ADVANCED);
  if (typeof initConfigSheet === 'function') { try { initConfigSheet(); } catch (_) {} }
  if (typeof initRulesSheet_ === 'function') { try { initRulesSheet_(); } catch (_) {} }
  if (typeof initEventsSheet_ === 'function') { try { initEventsSheet_(); } catch (_) {} }
  if (typeof initEsConfigSheet_ === 'function') { try { initEsConfigSheet_(); } catch (_) {} }
  if (typeof initEsCasesSheet_ === 'function') { try { initEsCasesSheet_(); } catch (_) {} }
  if (typeof applySheetVisibility_ === 'function') {
    applySheetVisibility_({ mode: UI_VIEW_MODE.ADVANCED });
  }
  try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
  notifyUser_('表示を「詳細」に切り替えました（運用タブ表示・内部シートは非表示のまま）。', 'INFO');
}

function onOpen() {
  try {
    if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.ADVANCED);
    if (typeof initSetupSheet_ === 'function') { try { initSetupSheet_({ applyUx: true }); } catch (_) {} }
    if (typeof initConfigSheet === 'function') { try { initConfigSheet(); } catch (_) {} }
    if (typeof initRulesSheet_ === 'function') { try { initRulesSheet_(); } catch (_) {} }
    if (typeof initEventsSheet_ === 'function') { try { initEventsSheet_(); } catch (_) {} }
    if (typeof initEsConfigSheet_ === 'function') { try { initEsConfigSheet_(); } catch (_) {} }
    if (typeof initEsCasesSheet_ === 'function') { try { initEsCasesSheet_(); } catch (_) {} }
    if (typeof applySheetVisibility_ === 'function') {
      applySheetVisibility_({ mode: UI_VIEW_MODE.ADVANCED, uxProfile: UX_PROFILE.FULL });
    } else if (typeof enforceSetupOnlyVisibility_ === 'function') {
      enforceSetupOnlyVisibility_();
    }
  } catch (_) {}

  const ui = SpreadsheetApp.getUi();

  renderMainMenu_(ui);
}
