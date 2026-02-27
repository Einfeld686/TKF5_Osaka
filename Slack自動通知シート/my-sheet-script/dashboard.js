// ダッシュボード/実行ログ

/** ダッシュボード/実行ログ **/

function initMetricsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.METRICS, LEGACY_METRICS_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.METRICS].concat(LEGACY_METRICS_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.METRICS);

  const headers = Object.values(METRIC_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_METRIC_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  applyManagedSheetUx_(sh, headerMap, METRIC_HEADERS, METRICS_UI, 'Metrics auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initRunLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.RUN_LOG, LEGACY_RUN_LOG_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.RUN_LOG].concat(LEGACY_RUN_LOG_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.RUN_LOG);

  const headers = Object.values(RUN_LOG_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_RUN_LOG_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  applyManagedSheetUx_(sh, headerMap, RUN_LOG_HEADERS, RUN_LOG_UI, 'Run log auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initDashboardArtifacts_() {
  initMetricsSheet_();
  initRunLogSheet_();
}

function logRun_(handler, level, message, detailObj) {
  try {
    const sh = initRunLogSheet_();
    const headers = Object.values(RUN_LOG_HEADERS);
    const map = ensureHeaders_(sh, headers);
    const rec = {};
    rec[RUN_LOG_HEADERS.EXECUTED_AT] = new Date();
    rec[RUN_LOG_HEADERS.HANDLER] = String(handler || '').trim() || 'unknown';
    rec[RUN_LOG_HEADERS.LEVEL] = String(level || 'INFO').trim().toUpperCase();
    rec[RUN_LOG_HEADERS.MESSAGE] = String(message || '').trim();
    rec[RUN_LOG_HEADERS.DETAIL_JSON] = detailObj ? JSON.stringify(detailObj) : '';

    const row = headers.map(h => rec[h] == null ? '' : rec[h]);
    const rowNum = Math.max(2, sh.getLastRow() + 1);
    sh.getRange(rowNum, 1, 1, row.length).setValues([row]);
  } catch (_) {}
}

function refreshDashboard_() {
  notifyUser_('ダッシュボード更新を開始します...', 'INFO');
  try {
    const metricsSheet = initMetricsSheet_();
    const active = SpreadsheetApp.getActiveSpreadsheet();
    const queue = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
      findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
    const outbox = migrateSheetNameIfNeeded_(active, SHEET_NAMES.OUTBOX, LEGACY_OUTBOX_SHEET_NAMES) ||
      findSheetByNames_(active, [SHEET_NAMES.OUTBOX].concat(LEGACY_OUTBOX_SHEET_NAMES));

    const stats = new Map();
    const ensureStat_ = (dateKey, siteCode) => {
      const key = `${dateKey}|${siteCode}`;
      if (!stats.has(key)) {
        stats.set(key, {
          dateKey,
          siteCode,
          sent: 0,
          failed: 0,
          retryPending: 0,
          dlq: 0,
          immediateSent: 0,
          digestSent: 0
        });
      }
      return stats.get(key);
    };

    const collectFromSheet_ = (sheet, sourceName) => {
      if (!sheet || sheet.getLastRow() < 2) return;
      migrateHeadersWithAliases_(sheet, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
      const headerMap = ensureHeaders_(sheet, Object.values(QUEUE_HEADERS));
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

      const idxStatus = headerMap.get(QUEUE_HEADERS.STATUS);
      const idxSite = headerMap.get(QUEUE_HEADERS.SITE_CODE);
      const idxSentAt = headerMap.get(QUEUE_HEADERS.SENT_AT);
      const idxCreatedAt = headerMap.get(QUEUE_HEADERS.CREATED_AT);
      const idxTemplate = headerMap.get(QUEUE_HEADERS.TEMPLATE_ID);

      rows.forEach(row => {
        const status = normalizeQueueStatus_(idxStatus != null ? row[idxStatus] : '');
        const siteCode = String(idxSite != null ? row[idxSite] : '').trim() || 'UNKNOWN';
        const ts = parseDateLikeValue_(idxSentAt != null ? row[idxSentAt] : null) ||
          parseDateLikeValue_(idxCreatedAt != null ? row[idxCreatedAt] : null) ||
          new Date();
        const dateKey = formatYmd_(ts, APP_CONFIG.TIMEZONE);
        const st = ensureStat_(dateKey, siteCode);

        if (status === QUEUE_OPTIONS.STATUS.SENT) st.sent++;
        if (status === QUEUE_OPTIONS.STATUS.FAILED) st.failed++;
        if (status === QUEUE_OPTIONS.STATUS.RETRY_PENDING) st.retryPending++;
        if (status === QUEUE_OPTIONS.STATUS.SKIP) st.dlq++;

        const templateId = normalizeTemplateId_(idxTemplate != null ? row[idxTemplate] : '');
        if (status === QUEUE_OPTIONS.STATUS.SENT && templateId === RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC) {
          st.immediateSent++;
        }
        if (status === QUEUE_OPTIONS.STATUS.SENT && templateId === 'digest_summary') {
          st.digestSent++;
        }
      });

      logRun_('refreshDashboard_', 'INFO', `${sourceName}集計完了`, { rows: rows.length });
    };

    collectFromSheet_(queue, 'queue');
    collectFromSheet_(outbox, 'outbox');

    const map = ensureHeaders_(metricsSheet, Object.values(METRIC_HEADERS));
    const rows = Array.from(stats.values())
      .sort((a, b) => a.dateKey === b.dateKey
        ? String(a.siteCode).localeCompare(String(b.siteCode))
        : String(a.dateKey).localeCompare(String(b.dateKey))
      )
      .map(st => {
        const rec = {};
        rec[METRIC_HEADERS.AGG_DATE] = st.dateKey;
        rec[METRIC_HEADERS.SITE_CODE] = st.siteCode;
        rec[METRIC_HEADERS.SENT_COUNT] = st.sent;
        rec[METRIC_HEADERS.FAILED_COUNT] = st.failed;
        rec[METRIC_HEADERS.RETRY_PENDING_COUNT] = st.retryPending;
        rec[METRIC_HEADERS.DLQ_COUNT] = st.dlq;
        rec[METRIC_HEADERS.IMMEDIATE_SENT_COUNT] = st.immediateSent;
        rec[METRIC_HEADERS.DIGEST_SENT_COUNT] = st.digestSent;
        rec[METRIC_HEADERS.UPDATED_AT] = new Date();
        return buildQueueLikeRowByMap_(map, METRIC_HEADERS, rec);
      });

    clearDataRows_(metricsSheet);
    if (rows.length > 0) {
      metricsSheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }

    cleanupMetricsRetention_(metricsSheet, map);
    logRun_('refreshDashboard_', 'INFO', 'ダッシュボード更新完了', { rows: rows.length });
    notifyUser_(`ダッシュボード更新完了: ${rows.length}件`, 'INFO');
    return { ok: true, rows: rows.length };
  } catch (e) {
    logRun_('refreshDashboard_', 'ERROR', 'ダッシュボード更新失敗', { message: e.message });
    notifyUser_(`ダッシュボード更新に失敗しました: ${e.message}`, 'ERROR');
    return { ok: false, error: e.message };
  }
}

function buildQueueLikeRowByMap_(map, headerDef, rec) {
  const headers = Object.values(headerDef);
  const row = new Array(map.size).fill('');
  headers.forEach(h => {
    const idx = map.get(h);
    if (idx == null) return;
    row[idx] = rec[h] == null ? '' : rec[h];
  });
  return row;
}

function clearDataRows_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const rows = [];
  for (let r = 2; r <= sheet.getLastRow(); r++) rows.push(r);
  deleteRowsByRowNumbers_(sheet, rows);
}

function cleanupMetricsRetention_(sheet, headerMap) {
  if (!sheet || !headerMap) return 0;
  const days = Number(APP_CONFIG.DASHBOARD_RETENTION_DAYS || 0);
  if (!isFinite(days) || days <= 0) return 0;

  const idxDate = headerMap.get(METRIC_HEADERS.AGG_DATE);
  if (idxDate == null || sheet.getLastRow() < 2) return 0;

  const thresholdMs = Date.now() - (days * 86400000);
  const rows = sheet.getRange(2, idxDate + 1, sheet.getLastRow() - 1, 1).getValues();
  const rowsToDelete = [];
  rows.forEach((r, i) => {
    const ts = parseDateLikeValue_(r && r[0]);
    if (!ts) return;
    if (ts.getTime() < thresholdMs) rowsToDelete.push(i + 2);
  });
  return deleteRowsByRowNumbers_(sheet, rowsToDelete);
}
