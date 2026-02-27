// 夜間スキャン→Queue化、朝の送信Code

/** 夜間スキャン→Queue化、朝の送信（軽処理） **/

function applySheetVisibilityAfterBackgroundJob_() {
  if (typeof applySheetVisibility_ === 'function') {
    applySheetVisibility_();
  } else if (typeof enforceSetupOnlyVisibility_ === 'function') {
    enforceSetupOnlyVisibility_();
  }
}

function nightlyScanAndQueue() {
  return withScriptLock_('nightly_scan', 12000, function() {
    return nightlyScanAndQueueCore_();
  });
}

function nightlyScanAndQueueCore_() {
  notifyUser_('夜間スキャンを開始します...', 'INFO');
  let queued = 0;
  let reachedLimit = false;
  let pausedByBudget = false;
  try {
    const active = getActive_();
    const queueSheet = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
      findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES)) ||
      active.insertSheet(SHEET_NAMES.QUEUE);
    migrateHeadersWithAliases_(queueSheet, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
    const queueHeaderMap = ensureHeaders_(queueSheet, Object.values(QUEUE_HEADERS));
    applySheetVisibilityAfterBackgroundJob_();
    const today0 = new Date(); today0.setHours(0,0,0,0);
    const dispatchDate = new Date(today0); dispatchDate.setDate(dispatchDate.getDate() + 1);
    const dispatchYmd = formatYmd_(dispatchDate, APP_CONFIG.TIMEZONE);
    cleanupQueueRetention_(queueSheet, queueHeaderMap);
    const existingKeys = new Set(readQueueKeys_(queueSheet, queueHeaderMap, dispatchYmd)); // 同一配信日の重複防止
    const scanCursor = loadScanCursor_(dispatchYmd);

    const ctx = {
      queueSheet,
      queueHeaderMap,
      existingKeys,
      dispatchDate,
      dispatchYmd,
      processedUnits: 0,
      reachedBudget: false,
      scanStartedAt: Date.now(),
      scanBudgetMs: Number(APP_CONFIG.PERF_RESUMABLE_SCAN_BUDGET_MS || 0),
      scanCursor,
      queueRows: [],
      queueNextRow: Math.max(2, queueSheet.getLastRow() + 1),
      configSheetIdPatches: []
    };

    const rules = loadActiveRules_();
    const result = (rules && rules.length > 0)
      ? nightlyScanWithRules_(rules, ctx)
      : nightlyScanLegacy_(ctx);

    flushQueueBatch_(ctx);
    flushConfigSheetIdPatches_(ctx);
    queued = result.queued;
    reachedLimit = result.reachedLimit;
    pausedByBudget = !!(ctx.reachedBudget && result.resumeCursor);
    if (pausedByBudget) {
      saveScanCursor_(dispatchYmd, result.resumeCursor);
    } else {
      clearScanCursor_();
    }
  } catch (e) {
    notifyUser_(`夜間スキャンに失敗しました: ${e.message}`, 'ERROR');
    return;
  }
  applySheetVisibilityAfterBackgroundJob_();

  if (pausedByBudget) {
    notifyUser_(`夜間スキャンを中断: キュー追加=${queued}（次回続きから再開）`, 'WARN');
  } else if (reachedLimit) {
    notifyUser_(`夜間スキャンを一時停止: キュー追加=${queued}（上限に達しました）`, 'WARN');
  } else {
    notifyUser_(`夜間スキャン完了: キュー追加=${queued}`, 'INFO');
  }
}

function getScanCursorKey_() {
  return 'nightly_scan:cursor';
}

function loadScanCursor_(dispatchYmd) {
  if (!APP_CONFIG.PERF_RESUMABLE_SCAN_ENABLED) return null;
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return null;
  try {
    const raw = props.getProperty(getScanCursorKey_());
    if (!raw) return null;
    const cursor = JSON.parse(raw);
    if (!cursor || cursor.dispatchYmd !== dispatchYmd) return null;
    return cursor;
  } catch (_) {
    return null;
  }
}

function saveScanCursor_(dispatchYmd, resumeCursor) {
  if (!APP_CONFIG.PERF_RESUMABLE_SCAN_ENABLED || !resumeCursor) return;
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.setProperty !== 'function') return;
  const cursor = {
    dispatchYmd,
    mode: String(resumeCursor.mode || ''),
    index: Number(resumeCursor.index || 0)
  };
  try {
    props.setProperty(getScanCursorKey_(), JSON.stringify(cursor));
  } catch (_) {}
}

function clearScanCursor_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.deleteProperty !== 'function') return;
  try { props.deleteProperty(getScanCursorKey_()); } catch (_) {}
}

function flushQueueBatch_(ctx) {
  if (!ctx || !ctx.queueSheet || !ctx.queueRows || ctx.queueRows.length === 0) return 0;
  const rows = ctx.queueRows.slice();
  const startRow = Math.max(2, Number(ctx.queueNextRow || 2));
  ctx.queueSheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
  ctx.queueNextRow = startRow + rows.length;
  ctx.queueRows = [];
  return rows.length;
}

function appendQueueRecordBuffered_(ctx, rec) {
  if (!ctx || !rec) return;
  const values = buildQueueRowByHeaderMap_(ctx.queueHeaderMap, rec);
  if (!Array.isArray(ctx.queueRows)) ctx.queueRows = [];
  ctx.queueRows.push(values);
  const key = rec[QUEUE_HEADERS.KEY];
  if (key) ctx.existingKeys.add(key);

  const batchSize = Math.max(1, Number(APP_CONFIG.PERF_QUEUE_BATCH_SIZE || 200));
  if (!APP_CONFIG.PERF_BATCH_QUEUE_WRITES || ctx.queueRows.length >= batchSize) {
    flushQueueBatch_(ctx);
  }
}

function queueConfigSheetIdPatch_(ctx, spreadsheetIdOrUrl, sheetIds) {
  if (!ctx || !sheetIds) return;
  if (!Array.isArray(ctx.configSheetIdPatches)) ctx.configSheetIdPatches = [];
  ctx.configSheetIdPatches.push({
    spreadsheetIdOrUrl,
    taskSheetId: sheetIds.taskSheetId,
    membersSheetId: sheetIds.membersSheetId
  });
}

function flushConfigSheetIdPatches_(ctx) {
  if (!ctx || !Array.isArray(ctx.configSheetIdPatches) || ctx.configSheetIdPatches.length === 0) return;
  applyConfigSheetIdsBatch_(ctx.configSheetIdPatches);
  ctx.configSheetIdPatches = [];
}

function nightlyScanWithRules_(rules, ctx) {
  const configs = cfgLoadAll().filter(r => r[CONFIG_HEADERS.ENABLED]);
  const cfgBySite = new Map();
  configs.forEach(cfg => {
    const siteCode = String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim();
    if (siteCode) cfgBySite.set(siteCode, cfg);
  });

  const scheduledRules = rules.filter(r =>
    normalizeRuleTriggerType_(r[RULE_HEADERS.TRIGGER_TYPE]) === RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN
  );
  if (scheduledRules.length === 0) return { queued: 0, reachedLimit: false, resumeCursor: null };

  const rulesBySite = new Map();
  scheduledRules.forEach(rule => {
    const siteCode = String(rule[RULE_HEADERS.SITE_CODE] || '').trim();
    if (!siteCode) return;
    if (!rulesBySite.has(siteCode)) {
      rulesBySite.set(siteCode, { tasks: [], events: [] });
    }
    const bucket = rulesBySite.get(siteCode);
    const sourceType = normalizeRuleSourceType_(rule[RULE_HEADERS.SOURCE_TYPE]);
    if (sourceType === RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX) {
      bucket.tasks.push(rule);
    } else if (sourceType === RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS) {
      bucket.events.push(rule);
    }
  });

  const entries = Array.from(rulesBySite.entries());
  let startIndex = 0;
  if (ctx.scanCursor && ctx.scanCursor.mode === 'rules') {
    startIndex = Math.max(0, Math.min(entries.length - 1, Number(ctx.scanCursor.index || 0)));
  }

  let queued = 0;
  let reachedLimit = false;
  for (let siteIdx = startIndex; siteIdx < entries.length; siteIdx++) {
    const siteCode = entries[siteIdx][0];
    const grouped = entries[siteIdx][1];
    const cfg = cfgBySite.get(siteCode);
    if (!cfg) continue;
    if (grouped.tasks.length > 0) {
      const res = queueTasksByRulesForSite_(cfg, grouped.tasks, ctx);
      queued += res.queued;
      if (res.reachedLimit) {
        if (ctx.reachedBudget) return { queued, reachedLimit: false, resumeCursor: { mode: 'rules', index: siteIdx } };
        reachedLimit = true;
        break;
      }
    }
    if (grouped.events.length > 0) {
      const res = queueEventsByRulesForSite_(cfg, grouped.events, ctx);
      queued += res.queued;
      if (res.reachedLimit) {
        if (ctx.reachedBudget) return { queued, reachedLimit: false, resumeCursor: { mode: 'rules', index: siteIdx } };
        reachedLimit = true;
        break;
      }
    }
  }
  return { queued, reachedLimit, resumeCursor: null };
}

function nightlyScanLegacy_(ctx) {
  const configs = cfgLoadAll().filter(r => r[CONFIG_HEADERS.ENABLED]);
  let queued = 0;
  let reachedLimit = false;
  let startIndex = 0;
  if (ctx.scanCursor && ctx.scanCursor.mode === 'legacy') {
    startIndex = Math.max(0, Math.min(configs.length - 1, Number(ctx.scanCursor.index || 0)));
  }

  for (let cfgIdx = startIndex; cfgIdx < configs.length; cfgIdx++) {
    const cfg = configs[cfgIdx];
    if (normalizeNotifyTiming_(cfg[CONFIG_HEADERS.NOTIFY_TIMING]) === CONFIG_OPTIONS.NOTIFY_TIMING.IMMEDIATE) continue;

    const spreadsheetId = extractSpreadsheetId_(cfg[CONFIG_HEADERS.SPREADSHEET_URL]);
    if (!spreadsheetId) continue;
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const taskInfo = resolveSheetByConfig_(
      ss,
      cfg[CONFIG_HEADERS.TASK_SHEET_ID],
      cfg[CONFIG_HEADERS.TASK_SHEET_NAME],
      SHEET_NAMES.TASKS_DEFAULT
    );
    const tasks = taskInfo.sheet;
    if (!tasks) continue;
    if (taskInfo.resolvedBy === 'name') {
      queueConfigSheetIdPatch_(ctx, spreadsheetId, { taskSheetId: taskInfo.sheetId });
    }

    const lastCol = tasks.getLastColumn();
    const lastRow = tasks.getLastRow();
    if (lastCol < TASK_SHEET_LAYOUT.TASK_START_COLUMN || lastRow < TASK_SHEET_LAYOUT.STAFF_START_ROW) continue;

    const taskNames = tasks.getRange(TASK_SHEET_LAYOUT.TASK_NAME_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getDisplayValues()[0];
    const deadlines = tasks.getRange(TASK_SHEET_LAYOUT.DEADLINE_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getValues()[0];
    const fileUrls  = tasks.getRange(TASK_SHEET_LAYOUT.FILE_URL_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getDisplayValues()[0];
    const staffNames = tasks.getRange(TASK_SHEET_LAYOUT.STAFF_START_ROW, TASK_SHEET_LAYOUT.STAFF_NAME_COLUMN, lastRow - TASK_SHEET_LAYOUT.STAFF_START_ROW + 1, 1).getDisplayValues().map(r => String(r[0] || '').trim());
    const checkboxValues = tasks.getRange(
      TASK_SHEET_LAYOUT.STAFF_START_ROW, TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN,
      lastRow - TASK_SHEET_LAYOUT.STAFF_START_ROW + 1,
      lastCol - TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN + 1
    ).getValues();

    const membersInfo = resolveSheetByConfig_(
      ss,
      cfg[CONFIG_HEADERS.MEMBERS_SHEET_ID],
      cfg[CONFIG_HEADERS.MEMBERS_SHEET_NAME],
      SHEET_NAMES.MEMBERS_DEFAULT
    );
    const slackMap = buildSlackIdMapFromSheet_(membersInfo.sheet, {
      cacheKey: `${spreadsheetId}:${membersInfo.sheetId == null ? '' : membersInfo.sheetId}`
    });
    if (membersInfo.sheet && membersInfo.resolvedBy === 'name') {
      queueConfigSheetIdPatch_(ctx, spreadsheetId, { membersSheetId: membersInfo.sheetId });
    }

    for (let r = 0; r < staffNames.length; r++) {
      const staff = staffNames[r];
      if (!staff) continue;
      for (let c = 0; c < taskNames.length; c++) {
        if (touchNightlyLimit_(ctx)) {
          if (ctx.reachedBudget) {
            return { queued, reachedLimit: false, resumeCursor: { mode: 'legacy', index: cfgIdx } };
          }
          reachedLimit = true;
          break;
        }

        const taskName = (taskNames[c] || '').toString().trim();
        if (!taskName) continue;
        const done = (checkboxValues[r][c] === true || checkboxValues[r][c] === 'TRUE');
        if (done) continue;

        const dl = normalizeDate_(deadlines[c]);
        if (!dl) continue;
        const diffDays = Math.round((dl.getTime() - ctx.dispatchDate.getTime()) / 86400000);
        let reason = '';
        if (diffDays === 7) {
          reason = QUEUE_OPTIONS.REASON.DUE_IN_7D;
        } else if (diffDays === 1) {
          reason = QUEUE_OPTIONS.REASON.DUE_IN_1D;
        } else if (diffDays === 0) {
          reason = QUEUE_OPTIONS.REASON.DUE_TODAY;
        } else if (diffDays < 0 && ctx.dispatchDate.getDay() === 6) {
          reason = QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY;
        }
        if (!reason) continue;

        const row = TASK_SHEET_LAYOUT.STAFF_START_ROW + r;
        const col = TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN + c;
        const a1 = toA1_(row, col);
        const deadlineYmd = formatYmd_(dl, APP_CONFIG.TIMEZONE);
        const entityKey = [spreadsheetId, tasks.getSheetId(), row, col, taskName, deadlineYmd].join('|');
        const ruleId = `legacy__${reason}`;
        const key = [
          cfg[CONFIG_HEADERS.SITE_CODE],
          RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX,
          ruleId,
          entityKey,
          ctx.dispatchYmd
        ].join('|');
        if (ctx.existingKeys.has(key)) continue;

        const rec = {};
        rec[QUEUE_HEADERS.KEY] = key;
        rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.PENDING;
        rec[QUEUE_HEADERS.RULE_ID] = ruleId;
        rec[QUEUE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
        rec[QUEUE_HEADERS.ENTITY_KEY] = entityKey;
        rec[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = ctx.dispatchYmd;
        rec[QUEUE_HEADERS.SITE_CODE] = cfg[CONFIG_HEADERS.SITE_CODE];
        rec[QUEUE_HEADERS.SPREADSHEET_ID] = spreadsheetId;
        rec[QUEUE_HEADERS.SHEET_NAME] = tasks.getName();
        rec[QUEUE_HEADERS.STAFF_NAME] = staff;
        rec[QUEUE_HEADERS.STAFF_SLACK_ID] = slackMap.get(staff) || '';
        rec[QUEUE_HEADERS.TASK_NAME] = taskName;
        rec[QUEUE_HEADERS.DEADLINE_ISO] = dl.toISOString();
        rec[QUEUE_HEADERS.FILE_URL] = (fileUrls[c] || '').toString().trim();
        rec[QUEUE_HEADERS.CELL_A1] = a1;
        rec[QUEUE_HEADERS.CELL_LINK] = buildCellLink_(ss, tasks, a1);
        rec[QUEUE_HEADERS.REASON] = reason;
        rec[QUEUE_HEADERS.WEBHOOK] = cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
        rec[QUEUE_HEADERS.DESTINATION_TYPE] = 'webhook';
        rec[QUEUE_HEADERS.DESTINATION_ID] = cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
        rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] = '';
        rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] = '';
        rec[QUEUE_HEADERS.TEMPLATE_ID] = (reason === QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY)
          ? RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY
          : RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER;
        rec[QUEUE_HEADERS.PRIORITY] = '';
        rec[QUEUE_HEADERS.TAGS] = '';
        rec[QUEUE_HEADERS.ESCALATION_STAGE] = '';
        rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
        rec[QUEUE_HEADERS.CREATED_AT] = new Date().toISOString();
        rec[QUEUE_HEADERS.SENT_AT] = '';
        rec[QUEUE_HEADERS.ATTEMPT_COUNT] = 0;
        rec[QUEUE_HEADERS.RETRY_COUNT] = 0;
        rec[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
        rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = '';
        rec[QUEUE_HEADERS.LAST_ERROR] = '';
        rec[QUEUE_HEADERS.DEAD_LETTER_AT] = '';
        if (typeof applyTaskAttributesToRecord_ === 'function') {
          applyTaskAttributesToRecord_(rec, cfg[CONFIG_HEADERS.SITE_CODE], taskName);
        }

        appendQueueRecordBuffered_(ctx, rec);
        queued++;
      }
      if (reachedLimit) break;
    }
    if (reachedLimit) break;
  }
  return { queued, reachedLimit, resumeCursor: null };
}

/** 朝の送信（QueueからPENDINGを送るだけ） */
function morningDispatch() {
  return withScriptLock_('morning_dispatch', 12000, function() {
    return morningDispatchCore_();
  });
}

function retryFailedDispatch_() {
  return withScriptLock_('retry_dispatch', 12000, function() {
    notifyUser_('再送処理を開始します...', 'INFO');
    try {
      const active = getActive_();
      const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
        findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
      if (!qsh || qsh.getLastRow() < 2) {
        notifyUser_('再送対象はありません', 'INFO');
        return { retried: 0 };
      }
      migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
      const map = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
      const idxStatus = map.get(QUEUE_HEADERS.STATUS);
      const idxNextRetryAt = map.get(QUEUE_HEADERS.NEXT_RETRY_AT);
      if (idxStatus != null) {
        const rows = qsh.getRange(2, 1, qsh.getLastRow() - 1, qsh.getLastColumn()).getValues();
        const now = new Date();
        let retried = 0;
        rows.forEach((row, i) => {
          const rowStatus = normalizeQueueStatus_(row[idxStatus]);
          if (rowStatus !== QUEUE_OPTIONS.STATUS.FAILED) return;
          const nextRetryAt = parseDateLikeValue_(idxNextRetryAt != null ? row[idxNextRetryAt] : null);
          if (nextRetryAt && nextRetryAt.getTime() > now.getTime()) return;
          qsh.getRange(i + 2, idxStatus + 1).setValue(QUEUE_OPTIONS.STATUS.RETRY_PENDING);
          retried++;
        });
        logRun_('retryFailedDispatch_', 'INFO', '失敗キュー再送準備', { retried });
      }
    } catch (e) {
      notifyUser_(`再送準備でエラー: ${e.message}`, 'ERROR');
      return { retried: 0, error: e.message };
    }
    return morningDispatchCore_();
  });
}

function morningDispatchCore_() {
  notifyUser_('朝の送信を開始します...', 'INFO');
  let sent = 0;
  let dlq = 0;
  try {
    const active = getActive_();
    const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
      findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
    if (!qsh) {
      notifyUser_(`${SHEET_NAMES.QUEUE}シートが見つかりませんでした`, 'WARN');
      return;
    }
    migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
    const headerMap = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
    cleanupQueueRetention_(qsh, headerMap);

    const pendingRows = collectPendingQueueRowNumbers_(qsh, headerMap, APP_CONFIG.DISPATCH_LIMIT_PER_RUN);
    const records = readQueueRecordsByRowNumbers_(qsh, headerMap, pendingRows);
    const retryCfg = getDispatchRetryConfig_();
    const dispatchUpdates = [];
    const outboxRecords = [];
    const cfgBySite = new Map();
    cfgLoadAll().forEach(cfg => {
      const code = String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim();
      if (code) cfgBySite.set(code, cfg);
    });

    for (const rec of records) {
      if (sent >= APP_CONFIG.DISPATCH_LIMIT_PER_RUN) break;
      const rowNum = Number(rec._rowNum);
      if (!isFinite(rowNum) || rowNum < 2) continue;

      const payload = buildPayloadByTemplate_(rec[QUEUE_HEADERS.TEMPLATE_ID], rec) || buildOverduePayload_(rec);
      let attempts = parseQueueAttemptCount_(rec[QUEUE_HEADERS.ATTEMPT_COUNT]);
      let retryCount = parseQueueAttemptCount_(rec[QUEUE_HEADERS.RETRY_COUNT]);
      const existingSentAt = parseDateLikeValue_(rec[QUEUE_HEADERS.SENT_AT]);
      let lastAttemptAt = null;
      let lastError = '';
      let sentAt = existingSentAt || null;
      let deadLetterAt = parseDateLikeValue_(rec[QUEUE_HEADERS.DEAD_LETTER_AT]) || null;
      let status = normalizeQueueStatus_(rec[QUEUE_HEADERS.STATUS]) || QUEUE_OPTIONS.STATUS.PENDING;
      let nextRetryAt = parseDateLikeValue_(rec[QUEUE_HEADERS.NEXT_RETRY_AT]) || null;
      let escalationStage = Number(rec[QUEUE_HEADERS.ESCALATION_STAGE] || 0);
      let success = false;
      let lastRetryable = false;
      let sentChannel = String(rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] || '').trim();
      let sentTs = String(rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] || '').trim();
      let destinationType = String(rec[QUEUE_HEADERS.DESTINATION_TYPE] || '').trim() || 'webhook';
      let destinationId = String(rec[QUEUE_HEADERS.DESTINATION_ID] || '').trim();

      const siteCode = String(rec[QUEUE_HEADERS.SITE_CODE] || '').trim();
      const cfg = cfgBySite.get(siteCode);
      const escalation = resolveEscalationDestinationForRecord_(rec, cfg);
      if (escalation.stage > 0) {
        escalationStage = escalation.stage;
        if (escalation.destinationType) destinationType = escalation.destinationType;
        if (escalation.destinationId) destinationId = escalation.destinationId;
      }

      const sendDestination = buildSendDestinationFromQueueRecord_(rec, cfg, {
        destinationType,
        destinationId
      });
      if (!sendDestination.webhookUrl && !sendDestination.channelId && !sendDestination.destinationId) continue;

      if (attempts >= retryCfg.maxAttemptsTotal) {
        status = QUEUE_OPTIONS.STATUS.FAILED;
        deadLetterAt = deadLetterAt || new Date();
      } else {
        while (attempts < retryCfg.maxAttemptsTotal) {
          attempts++;
          lastAttemptAt = new Date();
          const result = sendSlackMessage_(sendDestination, payload, {
            templateId: rec[QUEUE_HEADERS.TEMPLATE_ID],
            templateContext: buildTemplateContextFromQueueRecord_(rec),
            interactiveMeta: buildInteractiveMetaFromQueueRecord_(rec),
            allowInteractive: true
          });

          if (result.ok) {
            success = true;
            status = QUEUE_OPTIONS.STATUS.SENT;
            sentAt = lastAttemptAt;
            nextRetryAt = null;
            deadLetterAt = null;
            lastError = '';
            sentChannel = String(result.channel || sendDestination.channelId || '');
            sentTs = String(result.ts || '');
            break;
          }

          lastError = buildSlackFailureMessage_(result);
          lastRetryable = isRetryableSlackFailure_(result);
          if (!lastRetryable) break;
          if (attempts >= retryCfg.maxAttemptsTotal) break;

          const sleepMs = computeDispatchRetrySleepMs_(attempts, retryCfg);
          if (sleepMs > 0) Utilities.sleep(sleepMs);
        }

        if (!success) {
          retryCount++;
          if (!lastRetryable) {
            status = QUEUE_OPTIONS.STATUS.FAILED;
            deadLetterAt = deadLetterAt || (lastAttemptAt || new Date());
            nextRetryAt = null;
          } else if (attempts >= retryCfg.maxAttemptsTotal) {
            status = QUEUE_OPTIONS.STATUS.FAILED;
            deadLetterAt = deadLetterAt || (lastAttemptAt || new Date());
            nextRetryAt = null;
          } else {
            status = QUEUE_OPTIONS.STATUS.RETRY_PENDING;
            const retryAfterSec = Number((typeof parseRetryAfterFromBody_ === 'function')
              ? parseRetryAfterFromBody_(lastError)
              : 0);
            const waitMs = retryAfterSec > 0
              ? retryAfterSec * 1000
              : computeDispatchRetrySleepMs_(attempts, retryCfg);
            nextRetryAt = new Date(Date.now() + Math.max(3000, waitMs));
          }
        }
      }

      const update = {
        rowNum,
        status,
        sentAt: success ? sentAt : (existingSentAt || ''),
        attemptCount: attempts,
        retryCount,
        nextRetryAt: nextRetryAt || '',
        destinationType,
        destinationId,
        slackChannelId: sentChannel,
        slackMessageTs: sentTs,
        escalationStage: escalationStage || '',
        lastAttemptAt: lastAttemptAt || '',
        lastError: success ? '' : lastError,
        deadLetterAt: (status === QUEUE_OPTIONS.STATUS.FAILED) ? (deadLetterAt || new Date()) : ''
      };
      dispatchUpdates.push(update);

      if (success) {
        const outbox = Object.assign({}, rec);
        outbox[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.SENT;
        outbox[QUEUE_HEADERS.SENT_AT] = sentAt || new Date();
        outbox[QUEUE_HEADERS.ATTEMPT_COUNT] = attempts;
        outbox[QUEUE_HEADERS.RETRY_COUNT] = retryCount;
        outbox[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
        outbox[QUEUE_HEADERS.DESTINATION_TYPE] = destinationType;
        outbox[QUEUE_HEADERS.DESTINATION_ID] = destinationId;
        outbox[QUEUE_HEADERS.SLACK_CHANNEL_ID] = sentChannel;
        outbox[QUEUE_HEADERS.SLACK_MESSAGE_TS] = sentTs;
        outbox[QUEUE_HEADERS.ESCALATION_STAGE] = escalationStage || '';
        outbox[QUEUE_HEADERS.LAST_ATTEMPT_AT] = lastAttemptAt || '';
        outbox[QUEUE_HEADERS.LAST_ERROR] = '';
        outbox[QUEUE_HEADERS.DEAD_LETTER_AT] = '';
        outboxRecords.push(outbox);

        sent++;
        Utilities.sleep(APP_CONFIG.RATE_SLEEP_MS);
      } else if (status === QUEUE_OPTIONS.STATUS.FAILED) {
        const outbox = Object.assign({}, rec);
        outbox[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.FAILED;
        outbox[QUEUE_HEADERS.SENT_AT] = '';
        outbox[QUEUE_HEADERS.ATTEMPT_COUNT] = attempts;
        outbox[QUEUE_HEADERS.RETRY_COUNT] = retryCount;
        outbox[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
        outbox[QUEUE_HEADERS.DESTINATION_TYPE] = destinationType;
        outbox[QUEUE_HEADERS.DESTINATION_ID] = destinationId;
        outbox[QUEUE_HEADERS.SLACK_CHANNEL_ID] = sentChannel;
        outbox[QUEUE_HEADERS.SLACK_MESSAGE_TS] = sentTs;
        outbox[QUEUE_HEADERS.ESCALATION_STAGE] = escalationStage || '';
        outbox[QUEUE_HEADERS.LAST_ATTEMPT_AT] = lastAttemptAt || '';
        outbox[QUEUE_HEADERS.LAST_ERROR] = lastError;
        outbox[QUEUE_HEADERS.DEAD_LETTER_AT] = deadLetterAt || new Date();
        outboxRecords.push(outbox);
        dlq++;
      }
    }
    flushDispatchUpdates_(qsh, headerMap, dispatchUpdates);
    logOutboxBatch_(outboxRecords);
    cleanupOutboxRetention_();
  } catch (e) {
    notifyUser_(`朝の送信に失敗しました: ${e.message}`, 'ERROR');
    return;
  }
  applySheetVisibilityAfterBackgroundJob_();
  notifyUser_(`朝の送信完了: 送信=${sent}, DLQ=${dlq}`, 'INFO');
}

/** Outboxへの記録（Queueヘッダを共用して保存） */
function logOutboxBatch_(records) {
  const list = Array.isArray(records) ? records : [];
  if (list.length === 0) return;

  const active = getActive_();
  const osh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.OUTBOX, LEGACY_OUTBOX_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.OUTBOX].concat(LEGACY_OUTBOX_SHEET_NAMES)) ||
    active.insertSheet(SHEET_NAMES.OUTBOX);
  migrateHeadersWithAliases_(osh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  const map = ensureHeaders_(osh, Object.values(QUEUE_HEADERS));
  cleanupOutboxRetentionOnSheet_(osh, map);
  const rows = list.map(rec => buildQueueRowByHeaderMap_(map, rec));
  const lr = osh.getLastRow();
  const startRow = lr + 1 === 1 ? 2 : lr + 1;
  osh.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function logOutbox_(rec) {
  logOutboxBatch_([rec]);
}

function getDispatchRetryConfig_() {
  const maxAttemptsTotal = Math.max(1, Math.floor(Number(APP_CONFIG.DISPATCH_RETRY_MAX_ATTEMPTS || APP_CONFIG.MAX_RETRY || 1)));
  const baseSleepMs = Math.max(0, Math.floor(Number(APP_CONFIG.DISPATCH_RETRY_BASE_SLEEP_MS || (Number(APP_CONFIG.RETRY_BACKOFF_BASE_SEC || 0) * 1000) || 0)));
  const multiplier = Math.max(1, Number(APP_CONFIG.DISPATCH_RETRY_BACKOFF_MULTIPLIER || 1));
  const maxSleepMs = Math.max(baseSleepMs, Math.floor(Number(APP_CONFIG.DISPATCH_RETRY_MAX_SLEEP_MS || (Number(APP_CONFIG.RETRY_BACKOFF_MAX_SEC || 0) * 1000) || baseSleepMs)));
  return { maxAttemptsTotal, baseSleepMs, multiplier, maxSleepMs };
}

function buildSendDestinationFromQueueRecord_(rec, cfg, override) {
  const options = override || {};
  const destinationType = String(options.destinationType || rec[QUEUE_HEADERS.DESTINATION_TYPE] || '').trim().toLowerCase();
  const destinationId = String(options.destinationId || rec[QUEUE_HEADERS.DESTINATION_ID] || '').trim();
  const webhookFromRec = String(rec[QUEUE_HEADERS.WEBHOOK] || '').trim();
  const webhookFromCfg = cfg ? String(cfg[CONFIG_HEADERS.SLACK_WEBHOOK] || '').trim() : '';

  const out = {
    destinationType: destinationType || 'webhook',
    destinationId: destinationId || '',
    webhookUrl: webhookFromRec || webhookFromCfg || '',
    channelId: '',
    templateId: rec[QUEUE_HEADERS.TEMPLATE_ID]
  };
  if (out.destinationType === 'channel' || out.destinationType === 'user') {
    out.channelId = out.destinationId || '';
  }
  return out;
}

function buildTemplateContextFromQueueRecord_(rec) {
  const record = rec || {};
  const tags = parseTagList_(record[QUEUE_HEADERS.TAGS]);
  const owner = record[QUEUE_HEADERS.STAFF_SLACK_ID]
    ? `<@${record[QUEUE_HEADERS.STAFF_SLACK_ID]}>`
    : String(record[QUEUE_HEADERS.STAFF_NAME] || '-');
  return {
    site_code: String(record[QUEUE_HEADERS.SITE_CODE] || ''),
    task_name: String(record[QUEUE_HEADERS.TASK_NAME] || ''),
    deadline: String(record[QUEUE_HEADERS.DEADLINE_ISO] || '').slice(0, 10),
    owner,
    priority: normalizePriority_(record[QUEUE_HEADERS.PRIORITY]) || '-',
    tags: tags.join(',')
  };
}

function buildInteractiveMetaFromQueueRecord_(rec) {
  const record = rec || {};
  return {
    queueKey: String(record[QUEUE_HEADERS.KEY] || '').trim(),
    eventId: (normalizeRuleSourceType_(record[QUEUE_HEADERS.SOURCE_TYPE]) === RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS)
      ? String(record[QUEUE_HEADERS.ENTITY_KEY] || '').split('|')[0]
      : '',
    spreadsheetId: String(record[QUEUE_HEADERS.SPREADSHEET_ID] || '').trim(),
    sheetName: String(record[QUEUE_HEADERS.SHEET_NAME] || '').trim(),
    cellA1: String(record[QUEUE_HEADERS.CELL_A1] || '').trim()
  };
}

function resolveEscalationDestinationForRecord_(rec, cfg) {
  const record = rec || {};
  const siteCode = String(record[QUEUE_HEADERS.SITE_CODE] || '').trim();
  const deadline = parseDateLikeValue_(record[QUEUE_HEADERS.DEADLINE_ISO]);
  if (!deadline) return { stage: 0, destinationType: '', destinationId: '' };

  const now = new Date();
  const overdueHours = Math.floor((now.getTime() - deadline.getTime()) / 3600000);
  if (!isFinite(overdueHours) || overdueHours < 0) return { stage: 0, destinationType: '', destinationId: '' };

  let steps = [];
  if (typeof loadEscalationSettings_ === 'function') {
    steps = loadEscalationSettings_(siteCode);
  }
  if (!Array.isArray(steps) || steps.length === 0) {
    steps = parseEscalationSteps_(APP_CONFIG.ESCALATION_STEPS || '');
  }
  if (!steps || steps.length === 0) return { stage: 0, destinationType: '', destinationId: '' };

  let selected = null;
  steps.forEach(step => {
    if (!step) return;
    if (overdueHours >= Number(step.stepHours || step.hours || 0)) {
      selected = step;
    }
  });
  if (!selected) return { stage: 0, destinationType: '', destinationId: '' };

  const stage = Number(selected.stepHours || selected.hours || 0);
  const targetType = String(selected.targetType || '').trim().toLowerCase();
  let destinationType = '';
  let destinationId = '';

  if (targetType === 'channel') {
    destinationType = 'channel';
    destinationId = String(selected.targetValue || '').trim();
  } else if (targetType === 'leader') {
    destinationType = 'channel';
    destinationId = String(selected.targetValue || '').trim();
  } else if (targetType === 'owner') {
    destinationType = 'user';
    destinationId = String(record[QUEUE_HEADERS.STAFF_SLACK_ID] || '').replace(/[<@>]/g, '').trim();
  }
  if (!destinationId && cfg) {
    destinationType = 'webhook';
    destinationId = String(cfg[CONFIG_HEADERS.SLACK_WEBHOOK] || '').trim();
  }
  return { stage, destinationType, destinationId };
}

function computeDispatchRetrySleepMs_(attemptCount, retryCfg) {
  const cfg = retryCfg || getDispatchRetryConfig_();
  if (!cfg || cfg.baseSleepMs <= 0) return 0;
  const exp = Math.max(0, Number(attemptCount || 1) - 1);
  const raw = cfg.baseSleepMs * Math.pow(cfg.multiplier, exp);
  const sleepMs = Math.floor(raw);
  if (!isFinite(sleepMs) || sleepMs <= 0) return 0;
  return Math.min(cfg.maxSleepMs, sleepMs);
}

function parseQueueAttemptCount_(value) {
  const num = Number(value);
  if (!isFinite(num) || num <= 0) return 0;
  return Math.floor(num);
}

function buildSlackFailureMessage_(result) {
  if (!result) return 'Slack送信失敗';
  if (result.error) return `例外: ${String(result.error)}`;

  const code = Number(result.code);
  const body = String(result.body || '').trim();
  const shortBody = body.length > 200 ? `${body.slice(0, 200)}...` : body;
  if (isFinite(code)) return shortBody ? `HTTP ${code}: ${shortBody}` : `HTTP ${code}`;
  return shortBody || 'Slack送信失敗';
}

function flushDispatchUpdates_(qsh, headerMapOrIdxStatus, idxSentAtOrUpdates, maybeUpdates) {
  let headerMap = null;
  let updates = [];
  if (headerMapOrIdxStatus instanceof Map) {
    headerMap = headerMapOrIdxStatus;
    updates = Array.isArray(idxSentAtOrUpdates) ? idxSentAtOrUpdates : [];
  } else {
    headerMap = new Map();
    const idxStatus = headerMapOrIdxStatus;
    const idxSentAt = idxSentAtOrUpdates;
    if (idxStatus != null) headerMap.set(QUEUE_HEADERS.STATUS, idxStatus);
    if (idxSentAt != null) headerMap.set(QUEUE_HEADERS.SENT_AT, idxSentAt);
    updates = Array.isArray(maybeUpdates) ? maybeUpdates : [];
  }
  if (!qsh || !headerMap || updates.length === 0) return 0;

  const idxStatus = headerMap.get(QUEUE_HEADERS.STATUS);
  if (idxStatus == null) return 0;
  const idxSentAt = headerMap.get(QUEUE_HEADERS.SENT_AT);
  const idxAttemptCount = headerMap.get(QUEUE_HEADERS.ATTEMPT_COUNT);
  const idxRetryCount = headerMap.get(QUEUE_HEADERS.RETRY_COUNT);
  const idxNextRetryAt = headerMap.get(QUEUE_HEADERS.NEXT_RETRY_AT);
  const idxDestinationType = headerMap.get(QUEUE_HEADERS.DESTINATION_TYPE);
  const idxDestinationId = headerMap.get(QUEUE_HEADERS.DESTINATION_ID);
  const idxSlackChannelId = headerMap.get(QUEUE_HEADERS.SLACK_CHANNEL_ID);
  const idxSlackMessageTs = headerMap.get(QUEUE_HEADERS.SLACK_MESSAGE_TS);
  const idxEscalationStage = headerMap.get(QUEUE_HEADERS.ESCALATION_STAGE);
  const idxSnoozeUntil = headerMap.get(QUEUE_HEADERS.SNOOZE_UNTIL);
  const idxStaffSlackId = headerMap.get(QUEUE_HEADERS.STAFF_SLACK_ID);
  const idxLastAttemptAt = headerMap.get(QUEUE_HEADERS.LAST_ATTEMPT_AT);
  const idxLastError = headerMap.get(QUEUE_HEADERS.LAST_ERROR);
  const idxDeadLetterAt = headerMap.get(QUEUE_HEADERS.DEAD_LETTER_AT);

  const normalizedMap = new Map();
  updates.forEach(item => {
    if (!item) return;
    const rowNum = Number(item.rowNum);
    if (!isFinite(rowNum) || rowNum < 2) return;
    normalizedMap.set(rowNum, {
      rowNum,
      status: item.status || QUEUE_OPTIONS.STATUS.PENDING,
      sentAt: item.sentAt != null ? item.sentAt : '',
      attemptCount: item.attemptCount != null ? item.attemptCount : '',
      retryCount: item.retryCount != null ? item.retryCount : '',
      nextRetryAt: item.nextRetryAt != null ? item.nextRetryAt : '',
      destinationType: item.destinationType != null ? item.destinationType : '',
      destinationId: item.destinationId != null ? item.destinationId : '',
      slackChannelId: item.slackChannelId != null ? item.slackChannelId : '',
      slackMessageTs: item.slackMessageTs != null ? item.slackMessageTs : '',
      escalationStage: item.escalationStage != null ? item.escalationStage : '',
      snoozeUntil: item.snoozeUntil != null ? item.snoozeUntil : '',
      staffSlackId: item.staffSlackId != null ? item.staffSlackId : '',
      lastAttemptAt: item.lastAttemptAt != null ? item.lastAttemptAt : '',
      lastError: item.lastError != null ? item.lastError : '',
      deadLetterAt: item.deadLetterAt != null ? item.deadLetterAt : ''
    });
  });
  const normalized = Array.from(normalizedMap.values()).sort((a, b) => a.rowNum - b.rowNum);
  if (normalized.length === 0) return 0;

  const writeColumnBatch = (segment, colIdx, picker) => {
    if (colIdx == null) return;
    const values = segment.items.map(item => [picker(item)]);
    qsh.getRange(segment.startRow, colIdx + 1, segment.items.length, 1).setValues(values);
  };

  if (APP_CONFIG.PERF_BATCH_DISPATCH_WRITES) {
    const segments = groupConsecutiveRowItems_(normalized);
    segments.forEach(segment => {
      const count = segment.items.length;
      if (count <= 0) return;
      writeColumnBatch(segment, idxStatus, item => item.status || QUEUE_OPTIONS.STATUS.PENDING);
      writeColumnBatch(segment, idxSentAt, item => item.sentAt || '');
      writeColumnBatch(segment, idxAttemptCount, item => item.attemptCount === '' ? '' : Number(item.attemptCount));
      writeColumnBatch(segment, idxRetryCount, item => item.retryCount === '' ? '' : Number(item.retryCount));
      writeColumnBatch(segment, idxNextRetryAt, item => item.nextRetryAt || '');
      writeColumnBatch(segment, idxDestinationType, item => item.destinationType || '');
      writeColumnBatch(segment, idxDestinationId, item => item.destinationId || '');
      writeColumnBatch(segment, idxSlackChannelId, item => item.slackChannelId || '');
      writeColumnBatch(segment, idxSlackMessageTs, item => item.slackMessageTs || '');
      writeColumnBatch(segment, idxEscalationStage, item => item.escalationStage === '' ? '' : Number(item.escalationStage));
      writeColumnBatch(segment, idxSnoozeUntil, item => item.snoozeUntil || '');
      writeColumnBatch(segment, idxStaffSlackId, item => item.staffSlackId || '');
      writeColumnBatch(segment, idxLastAttemptAt, item => item.lastAttemptAt || '');
      writeColumnBatch(segment, idxLastError, item => item.lastError || '');
      writeColumnBatch(segment, idxDeadLetterAt, item => item.deadLetterAt || '');
    });
  } else {
    normalized.forEach(item => {
      const rowNum = Number(item.rowNum);
      qsh.getRange(rowNum, idxStatus + 1).setValue(item.status || QUEUE_OPTIONS.STATUS.PENDING);
      if (idxSentAt != null) qsh.getRange(rowNum, idxSentAt + 1).setValue(item.sentAt || '');
      if (idxAttemptCount != null) qsh.getRange(rowNum, idxAttemptCount + 1).setValue(item.attemptCount === '' ? '' : Number(item.attemptCount));
      if (idxRetryCount != null) qsh.getRange(rowNum, idxRetryCount + 1).setValue(item.retryCount === '' ? '' : Number(item.retryCount));
      if (idxNextRetryAt != null) qsh.getRange(rowNum, idxNextRetryAt + 1).setValue(item.nextRetryAt || '');
      if (idxDestinationType != null) qsh.getRange(rowNum, idxDestinationType + 1).setValue(item.destinationType || '');
      if (idxDestinationId != null) qsh.getRange(rowNum, idxDestinationId + 1).setValue(item.destinationId || '');
      if (idxSlackChannelId != null) qsh.getRange(rowNum, idxSlackChannelId + 1).setValue(item.slackChannelId || '');
      if (idxSlackMessageTs != null) qsh.getRange(rowNum, idxSlackMessageTs + 1).setValue(item.slackMessageTs || '');
      if (idxEscalationStage != null) qsh.getRange(rowNum, idxEscalationStage + 1).setValue(item.escalationStage === '' ? '' : Number(item.escalationStage));
      if (idxSnoozeUntil != null) qsh.getRange(rowNum, idxSnoozeUntil + 1).setValue(item.snoozeUntil || '');
      if (idxStaffSlackId != null) qsh.getRange(rowNum, idxStaffSlackId + 1).setValue(item.staffSlackId || '');
      if (idxLastAttemptAt != null) qsh.getRange(rowNum, idxLastAttemptAt + 1).setValue(item.lastAttemptAt || '');
      if (idxLastError != null) qsh.getRange(rowNum, idxLastError + 1).setValue(item.lastError || '');
      if (idxDeadLetterAt != null) qsh.getRange(rowNum, idxDeadLetterAt + 1).setValue(item.deadLetterAt || '');
    });
  }
  return normalized.length;
}

/** 既存キーの取得（重複予約防止） */
function readQueueKeys_(queueSheet, queueHeaderMap, dispatchYmd) {
  const active = getActive_();
  const sh = queueSheet || migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
  if (!sh || sh.getLastRow() < 2) return [];
  const headerMap = queueHeaderMap || ensureHeaders_(sh, Object.values(QUEUE_HEADERS));
  const idxKey = headerMap.get(QUEUE_HEADERS.KEY);
  if (idxKey == null) return [];
  const idxScheduled = headerMap.get(QUEUE_HEADERS.SCHEDULED_FOR_YMD);
  const lastRow = sh.getLastRow();
  const rowCount = lastRow - 1;
  const keyValues = sh.getRange(2, idxKey + 1, rowCount, 1).getDisplayValues();
  const targetYmd = String(dispatchYmd || '').trim();
  const scheduledValues = (targetYmd && idxScheduled != null)
    ? sh.getRange(2, idxScheduled + 1, rowCount, 1).getDisplayValues()
    : null;
  const keys = [];
  for (let i = 0; i < keyValues.length; i++) {
    const key = String((keyValues[i] && keyValues[i][0]) || '').trim();
    if (!key) continue;
    if (targetYmd && scheduledValues) {
      const ymd = String((scheduledValues[i] && scheduledValues[i][0]) || '').trim();
      if (ymd !== targetYmd) continue;
    }
    keys.push(key);
  }
  return keys;
}

function collectPendingQueueRowNumbers_(queueSheet, headerMap, limit, options) {
  const opts = options || {};
  if (!queueSheet || !headerMap) return [];
  const idxStatus = headerMap.get(QUEUE_HEADERS.STATUS);
  if (idxStatus == null) return [];
  const lastRow = queueSheet.getLastRow();
  if (lastRow < 2) return [];
  const rowLimit = Math.max(1, Number(limit || APP_CONFIG.DISPATCH_LIMIT_PER_RUN || 1));
  const values = queueSheet.getRange(2, idxStatus + 1, lastRow - 1, 1).getDisplayValues();
  const idxNextRetryAt = headerMap.get(QUEUE_HEADERS.NEXT_RETRY_AT);
  const idxSnoozeUntil = headerMap.get(QUEUE_HEADERS.SNOOZE_UNTIL);
  const nextRetryValues = idxNextRetryAt != null
    ? queueSheet.getRange(2, idxNextRetryAt + 1, lastRow - 1, 1).getValues()
    : null;
  const snoozeValues = idxSnoozeUntil != null
    ? queueSheet.getRange(2, idxSnoozeUntil + 1, lastRow - 1, 1).getValues()
    : null;

  const now = new Date();
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const status = normalizeQueueStatus_(values[i][0]);
    const snoozeUntil = parseDateLikeValue_(snoozeValues && snoozeValues[i] ? snoozeValues[i][0] : null);
    if (snoozeUntil && snoozeUntil.getTime() > now.getTime()) continue;

    let matched = false;
    if (status === QUEUE_OPTIONS.STATUS.PENDING) {
      matched = true;
    } else if (status === QUEUE_OPTIONS.STATUS.RETRY_PENDING) {
      const nextRetryAt = parseDateLikeValue_(nextRetryValues && nextRetryValues[i] ? nextRetryValues[i][0] : null);
      matched = !nextRetryAt || nextRetryAt.getTime() <= now.getTime();
    } else if (status === QUEUE_OPTIONS.STATUS.FAILED && opts.includeFailed) {
      matched = true;
    }
    if (!matched) continue;
    rows.push(i + 2);
    if (rows.length >= rowLimit) break;
  }
  return rows;
}

function readQueueRecordsByRowNumbers_(queueSheet, headerMap, rowNumbers) {
  const list = Array.isArray(rowNumbers) ? rowNumbers : [];
  if (!queueSheet || !headerMap || list.length === 0) return [];

  const normalizedRows = Array.from(new Set(
    list
      .map(v => Number(v))
      .filter(v => isFinite(v) && v >= 2)
  )).sort((a, b) => a - b);
  if (normalizedRows.length === 0) return [];

  const queueHeaders = Object.values(QUEUE_HEADERS);
  const colIndexes = queueHeaders
    .map(h => headerMap.get(h))
    .filter(idx => idx != null && idx >= 0);
  if (colIndexes.length === 0) return [];
  const maxCol = Math.max.apply(null, colIndexes) + 1;

  const segments = groupConsecutiveRows_(normalizedRows);
  const records = [];
  segments.forEach(seg => {
    const values = queueSheet.getRange(seg.startRow, 1, seg.count, maxCol).getDisplayValues();
    values.forEach((row, offset) => {
      const rec = { _rowNum: seg.startRow + offset };
      queueHeaders.forEach(header => {
        const idx = headerMap.get(header);
        rec[header] = (idx != null && idx < row.length) ? row[idx] : '';
      });
      records.push(rec);
    });
  });
  return records;
}

function groupConsecutiveRows_(rows) {
  const list = Array.isArray(rows) ? rows : [];
  if (list.length === 0) return [];
  const out = [];
  let start = list[0];
  let prev = start;
  for (let i = 1; i < list.length; i++) {
    const cur = list[i];
    if (cur === prev + 1) {
      prev = cur;
      continue;
    }
    out.push({ startRow: start, count: (prev - start + 1) });
    start = cur;
    prev = cur;
  }
  out.push({ startRow: start, count: (prev - start + 1) });
  return out;
}

function groupConsecutiveRowItems_(items) {
  const list = Array.isArray(items) ? items : [];
  if (list.length === 0) return [];
  const segments = [];
  let current = { startRow: list[0].rowNum, items: [list[0]] };
  for (let i = 1; i < list.length; i++) {
    const item = list[i];
    const last = current.items[current.items.length - 1];
    if (item.rowNum === last.rowNum + 1) {
      current.items.push(item);
    } else {
      segments.push(current);
      current = { startRow: item.rowNum, items: [item] };
    }
  }
  segments.push(current);
  return segments;
}

function getRetentionCleanupIntervalHours_() {
  const hours = Number(APP_CONFIG.RETENTION_CLEANUP_MIN_INTERVAL_HOURS || 0);
  if (!isFinite(hours) || hours <= 0) return 0;
  return hours;
}

function getRetentionCleanupPropertyKey_(target) {
  return `retention_cleanup:last_${String(target || '')}`;
}

function shouldRunRetentionCleanup_(target, nowMs) {
  const intervalHours = getRetentionCleanupIntervalHours_();
  if (intervalHours <= 0) return true;
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return true;
  try {
    const raw = String(props.getProperty(getRetentionCleanupPropertyKey_(target)) || '').trim();
    if (!raw) return true;
    const asNum = Number(raw);
    const lastMs = (isFinite(asNum) && asNum > 0) ? asNum : Date.parse(raw);
    if (!isFinite(lastMs) || lastMs <= 0) return true;
    return (Number(nowMs || Date.now()) - lastMs) >= (intervalHours * 3600000);
  } catch (_) {
    return true;
  }
}

function markRetentionCleanupRun_(target, nowMs) {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.setProperty !== 'function') return false;
  try {
    props.setProperty(getRetentionCleanupPropertyKey_(target), String(Math.floor(Number(nowMs || Date.now()))));
    return true;
  } catch (_) {
    return false;
  }
}

function cleanupQueueRetention_(queueSheet, headerMap) {
  const retentionDays = Number(APP_CONFIG.QUEUE_RETENTION_DAYS || 0);
  if (!isFinite(retentionDays) || retentionDays <= 0) return 0;
  if (!queueSheet || !headerMap) return 0;
  const nowMs = Date.now();
  if (!shouldRunRetentionCleanup_('queue', nowMs)) return 0;
  const deleted = cleanupRetentionOnSheet_(queueSheet, headerMap, retentionDays);
  markRetentionCleanupRun_('queue', nowMs);
  return deleted;
}

function cleanupOutboxRetention_() {
  const retentionDays = Number(APP_CONFIG.OUTBOX_RETENTION_DAYS || 0);
  if (!isFinite(retentionDays) || retentionDays <= 0) return 0;
  const nowMs = Date.now();
  if (!shouldRunRetentionCleanup_('outbox', nowMs)) return 0;
  const active = getActive_();
  const osh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.OUTBOX, LEGACY_OUTBOX_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.OUTBOX].concat(LEGACY_OUTBOX_SHEET_NAMES));
  if (!osh) return 0;
  migrateHeadersWithAliases_(osh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(osh, Object.values(QUEUE_HEADERS));
  const deleted = cleanupRetentionOnSheet_(osh, headerMap, retentionDays);
  markRetentionCleanupRun_('outbox', nowMs);
  return deleted;
}

function cleanupOutboxRetentionOnSheet_(sheet, headerMap) {
  const retentionDays = Number(APP_CONFIG.OUTBOX_RETENTION_DAYS || 0);
  if (!isFinite(retentionDays) || retentionDays <= 0) return 0;
  if (!sheet || !headerMap) return 0;
  const nowMs = Date.now();
  if (!shouldRunRetentionCleanup_('outbox', nowMs)) return 0;
  const deleted = cleanupRetentionOnSheet_(sheet, headerMap, retentionDays);
  markRetentionCleanupRun_('outbox', nowMs);
  return deleted;
}

function cleanupRetentionOnSheet_(sheet, headerMap, retentionDays) {
  if (!sheet || !headerMap) return 0;
  const days = Number(retentionDays || 0);
  if (!isFinite(days) || days <= 0) return 0;
  const idxStatus = headerMap.get(QUEUE_HEADERS.STATUS);
  const idxSentAt = headerMap.get(QUEUE_HEADERS.SENT_AT);
  const idxCreatedAt = headerMap.get(QUEUE_HEADERS.CREATED_AT);
  if (idxStatus == null || (idxSentAt == null && idxCreatedAt == null)) return 0;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const rowCount = lastRow - 1;
  const statusValues = sheet.getRange(2, idxStatus + 1, rowCount, 1).getDisplayValues();
  const sentValues = (idxSentAt != null)
    ? sheet.getRange(2, idxSentAt + 1, rowCount, 1).getValues()
    : null;
  const createdValues = (idxCreatedAt != null)
    ? sheet.getRange(2, idxCreatedAt + 1, rowCount, 1).getValues()
    : null;
  const thresholdMs = Date.now() - Math.floor(days * 86400000);
  const rowsToDelete = [];

  for (let i = 0; i < rowCount; i++) {
    const status = normalizeQueueStatus_(statusValues[i] ? statusValues[i][0] : '');
    if (
      status !== QUEUE_OPTIONS.STATUS.SENT &&
      status !== QUEUE_OPTIONS.STATUS.SKIP &&
      status !== QUEUE_OPTIONS.STATUS.FAILED
    ) continue;
    const ts = parseDateLikeValue_(sentValues && sentValues[i] ? sentValues[i][0] : null) ||
      parseDateLikeValue_(createdValues && createdValues[i] ? createdValues[i][0] : null);
    if (!ts) continue;
    if (ts.getTime() < thresholdMs) rowsToDelete.push(i + 2);
  }
  return deleteRowsByRowNumbers_(sheet, rowsToDelete);
}

function parseDateLikeValue_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return value;
  }
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return null;
  const parsed = new Date(raw);
  if (isNaN(parsed)) return null;
  return parsed;
}

function deleteRowsByRowNumbers_(sheet, rowNumbers) {
  const list = Array.isArray(rowNumbers) ? rowNumbers : [];
  if (!sheet || list.length === 0) return 0;
  const sorted = Array.from(new Set(
    list
      .map(v => Number(v))
      .filter(v => isFinite(v) && v >= 2)
  )).sort((a, b) => a - b);
  if (sorted.length === 0) return 0;

  const segments = groupConsecutiveRows_(sorted);
  if (typeof sheet.deleteRows === 'function') {
    for (let i = segments.length - 1; i >= 0; i--) {
      const seg = segments[i];
      if (!seg || seg.count <= 0) continue;
      sheet.deleteRows(seg.startRow, seg.count);
    }
    return sorted.length;
  }

  // テスト用モック環境（deleteRows未実装）向けフォールバック
  if (Array.isArray(sheet.data)) {
    for (let i = segments.length - 1; i >= 0; i--) {
      const seg = segments[i];
      if (!seg || seg.count <= 0) continue;
      sheet.data.splice(seg.startRow - 1, seg.count);
    }
    if (typeof sheet.maxRows === 'number') {
      sheet.maxRows = Math.max(sheet.data.length, 1);
    }
  }
  return sorted.length;
}

function touchNightlyLimit_(ctx) {
  ctx.processedUnits = (ctx.processedUnits || 0) + 1;
  if (APP_CONFIG.PERF_RESUMABLE_SCAN_ENABLED) {
    const budgetMs = Number(ctx.scanBudgetMs || 0);
    if (budgetMs > 0 && (Date.now() - Number(ctx.scanStartedAt || Date.now())) >= budgetMs) {
      ctx.reachedBudget = true;
      return true;
    }
  }
  return ctx.processedUnits > APP_CONFIG.NIGHTLY_SCAN_CELL_LIMIT;
}

function appendQueueRecord_(queueSheet, rec, existingKeys) {
  const ctx = {
    queueSheet,
    queueHeaderMap: ensureHeaders_(queueSheet, Object.values(QUEUE_HEADERS)),
    queueRows: [],
    queueNextRow: Math.max(2, queueSheet.getLastRow() + 1),
    existingKeys: existingKeys || new Set()
  };
  appendQueueRecordBuffered_(ctx, rec);
  flushQueueBatch_(ctx);
}

function buildQueueRowByHeaderMap_(headerMap, rec, sentAtOverride) {
  const row = new Array(headerMap.size).fill('');
  for (const [header, idx] of headerMap.entries()) {
    if (header === QUEUE_HEADERS.SENT_AT && sentAtOverride != null) {
      row[idx] = sentAtOverride;
    } else {
      row[idx] = rec[header] == null ? '' : rec[header];
    }
  }
  return row;
}

function reasonFromDueOffset_(offset) {
  if (offset === 7) return QUEUE_OPTIONS.REASON.DUE_IN_7D;
  if (offset === 1) return QUEUE_OPTIONS.REASON.DUE_IN_1D;
  if (offset === 0) return QUEUE_OPTIONS.REASON.DUE_TODAY;
  return `期限オフセット_${offset}`;
}

function evaluateScheduledRule_(rule, diffDays, dispatchDate) {
  const conditionType = normalizeRuleConditionType_(rule[RULE_HEADERS.CONDITION_TYPE]);
  if (conditionType === RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET) {
    const offset = rule[RULE_HEADERS.DUE_OFFSET_DAYS];
    if (typeof offset === 'number' && diffDays === offset) {
      return reasonFromDueOffset_(offset);
    }
    return '';
  }
  if (conditionType === RULE_OPTIONS.CONDITION_TYPE.OVERDUE_WEEKLY) {
    const weekday = rule[RULE_HEADERS.OVERDUE_WEEKDAY];
    if (typeof weekday === 'number' && weekday >= 0 && weekday <= 6 &&
      diffDays < 0 && dispatchDate.getDay() === weekday) {
      return QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY;
    }
    return '';
  }
  return '';
}

function queueTasksByRulesForSite_(cfg, rules, ctx) {
  let queued = 0;
  const spreadsheetId = extractSpreadsheetId_(cfg[CONFIG_HEADERS.SPREADSHEET_URL]);
  if (!spreadsheetId) return { queued, reachedLimit: false };

  const ss = SpreadsheetApp.openById(spreadsheetId);
  const taskInfo = resolveSheetByConfig_(
    ss,
    cfg[CONFIG_HEADERS.TASK_SHEET_ID],
    cfg[CONFIG_HEADERS.TASK_SHEET_NAME],
    SHEET_NAMES.TASKS_DEFAULT
  );
  const tasks = taskInfo.sheet;
  if (!tasks) return { queued, reachedLimit: false };
  if (taskInfo.resolvedBy === 'name') {
    queueConfigSheetIdPatch_(ctx, spreadsheetId, { taskSheetId: taskInfo.sheetId });
  }

  const lastCol = tasks.getLastColumn();
  const lastRow = tasks.getLastRow();
  if (lastCol < TASK_SHEET_LAYOUT.TASK_START_COLUMN || lastRow < TASK_SHEET_LAYOUT.STAFF_START_ROW) {
    return { queued, reachedLimit: false };
  }

  const taskNames = tasks.getRange(TASK_SHEET_LAYOUT.TASK_NAME_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getDisplayValues()[0];
  const deadlines = tasks.getRange(TASK_SHEET_LAYOUT.DEADLINE_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getValues()[0];
  const fileUrls  = tasks.getRange(TASK_SHEET_LAYOUT.FILE_URL_ROW, TASK_SHEET_LAYOUT.TASK_START_COLUMN, 1, lastCol - TASK_SHEET_LAYOUT.TASK_START_COLUMN + 1).getDisplayValues()[0];
  const staffNames = tasks.getRange(TASK_SHEET_LAYOUT.STAFF_START_ROW, TASK_SHEET_LAYOUT.STAFF_NAME_COLUMN, lastRow - TASK_SHEET_LAYOUT.STAFF_START_ROW + 1, 1).getDisplayValues().map(r => String(r[0] || '').trim());
  const checkboxValues = tasks.getRange(
    TASK_SHEET_LAYOUT.STAFF_START_ROW, TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN,
    lastRow - TASK_SHEET_LAYOUT.STAFF_START_ROW + 1,
    lastCol - TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN + 1
  ).getValues();

  const membersInfo = resolveSheetByConfig_(
    ss,
    cfg[CONFIG_HEADERS.MEMBERS_SHEET_ID],
    cfg[CONFIG_HEADERS.MEMBERS_SHEET_NAME],
    SHEET_NAMES.MEMBERS_DEFAULT
  );
  const slackMap = buildSlackIdMapFromSheet_(membersInfo.sheet, {
    cacheKey: `${spreadsheetId}:${membersInfo.sheetId == null ? '' : membersInfo.sheetId}`
  });
  if (membersInfo.sheet && membersInfo.resolvedBy === 'name') {
    queueConfigSheetIdPatch_(ctx, spreadsheetId, { membersSheetId: membersInfo.sheetId });
  }

  const taskSheetId = tasks.getSheetId();
  const taskSheetName = tasks.getName();
  const precomputedTasks = new Array(taskNames.length).fill(null);
  for (let c = 0; c < taskNames.length; c++) {
    const taskName = String(taskNames[c] || '').trim();
    if (!taskName) continue;
    const deadline = normalizeDate_(deadlines[c]);
    if (!deadline) continue;
    const taskAttr = (typeof loadTaskAttribute_ === 'function')
      ? loadTaskAttribute_(cfg[CONFIG_HEADERS.SITE_CODE], taskName)
      : null;
    const taskPriority = taskAttr ? normalizePriority_(taskAttr.priority) : '';
    const taskTags = taskAttr ? (taskAttr.tags || []).join(',') : '';
    const diffDays = Math.round((deadline.getTime() - ctx.dispatchDate.getTime()) / 86400000);
    const matchedRules = [];
    for (const rule of rules) {
      if (typeof ruleMatchesPriorityTags_ === 'function' && !ruleMatchesPriorityTags_(rule, taskPriority, taskTags)) continue;
      const reason = evaluateScheduledRule_(rule, diffDays, ctx.dispatchDate);
      if (!reason) continue;
      matchedRules.push({ rule, reason });
    }
    if (matchedRules.length === 0) continue;
    precomputedTasks[c] = {
      taskName,
      deadline,
      diffDays,
      deadlineYmd: formatYmd_(deadline, APP_CONFIG.TIMEZONE),
      fileUrl: String(fileUrls[c] || '').trim(),
      priority: taskPriority || '',
      tags: taskTags || '',
      matchedRules
    };
  }

  for (let r = 0; r < staffNames.length; r++) {
    const staff = staffNames[r];
    if (!staff) continue;
    for (let c = 0; c < taskNames.length; c++) {
      if (touchNightlyLimit_(ctx)) return { queued, reachedLimit: true };
      const task = precomputedTasks[c];
      if (!task) continue;
      const done = (checkboxValues[r][c] === true || checkboxValues[r][c] === 'TRUE');
      if (done) continue;
      const row = TASK_SHEET_LAYOUT.STAFF_START_ROW + r;
      const col = TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN + c;
      const a1 = toA1_(row, col);
      const entityKey = [spreadsheetId, taskSheetId, row, col, task.taskName, task.deadlineYmd].join('|');

      for (const entry of task.matchedRules) {
        const rule = entry.rule;
        const reason = entry.reason;

        const ruleId = String(rule[RULE_HEADERS.RULE_ID] || '');
        const key = [
          cfg[CONFIG_HEADERS.SITE_CODE],
          RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX,
          ruleId,
          entityKey,
          ctx.dispatchYmd
        ].join('|');
        if (ctx.existingKeys.has(key)) continue;

        const rec = {};
        rec[QUEUE_HEADERS.KEY] = key;
        rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.PENDING;
        rec[QUEUE_HEADERS.RULE_ID] = ruleId;
        rec[QUEUE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
        rec[QUEUE_HEADERS.ENTITY_KEY] = entityKey;
        rec[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = ctx.dispatchYmd;
        rec[QUEUE_HEADERS.SITE_CODE] = cfg[CONFIG_HEADERS.SITE_CODE];
        rec[QUEUE_HEADERS.SPREADSHEET_ID] = spreadsheetId;
        rec[QUEUE_HEADERS.SHEET_NAME] = taskSheetName;
        rec[QUEUE_HEADERS.STAFF_NAME] = staff;
        rec[QUEUE_HEADERS.STAFF_SLACK_ID] = slackMap.get(staff) || '';
        rec[QUEUE_HEADERS.TASK_NAME] = task.taskName;
        rec[QUEUE_HEADERS.DEADLINE_ISO] = task.deadline.toISOString();
        rec[QUEUE_HEADERS.FILE_URL] = task.fileUrl;
        rec[QUEUE_HEADERS.CELL_A1] = a1;
        rec[QUEUE_HEADERS.CELL_LINK] = buildCellLink_(ss, tasks, a1);
        rec[QUEUE_HEADERS.REASON] = reason;
        rec[QUEUE_HEADERS.WEBHOOK] = String(rule[RULE_HEADERS.WEBHOOK_OVERRIDE] || '').trim() || cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
        rec[QUEUE_HEADERS.DESTINATION_TYPE] = 'webhook';
        rec[QUEUE_HEADERS.DESTINATION_ID] = rec[QUEUE_HEADERS.WEBHOOK];
        rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] = '';
        rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] = '';
        rec[QUEUE_HEADERS.TEMPLATE_ID] = normalizeTemplateId_(rule[RULE_HEADERS.TEMPLATE_ID]) ||
          (reason === QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY ? RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY : RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER);
        rec[QUEUE_HEADERS.PRIORITY] = task.priority || '';
        rec[QUEUE_HEADERS.TAGS] = task.tags || '';
        rec[QUEUE_HEADERS.ESCALATION_STAGE] = '';
        rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
        rec[QUEUE_HEADERS.CREATED_AT] = new Date().toISOString();
        rec[QUEUE_HEADERS.SENT_AT] = '';
        rec[QUEUE_HEADERS.ATTEMPT_COUNT] = 0;
        rec[QUEUE_HEADERS.RETRY_COUNT] = 0;
        rec[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
        rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = '';
        rec[QUEUE_HEADERS.LAST_ERROR] = '';
        rec[QUEUE_HEADERS.DEAD_LETTER_AT] = '';
        if (typeof applyTaskAttributesToRecord_ === 'function') {
          applyTaskAttributesToRecord_(rec, cfg[CONFIG_HEADERS.SITE_CODE], task.taskName);
        }

        appendQueueRecordBuffered_(ctx, rec);
        queued++;
      }
    }
  }
  return { queued, reachedLimit: false };
}

function queueEventsByRulesForSite_(cfg, rules, ctx) {
  let queued = 0;
  const active = getActive_();
  const eventsSheet = migrateSheetNameIfNeeded_(active, SHEET_NAMES.EVENTS, LEGACY_EVENTS_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.EVENTS].concat(LEGACY_EVENTS_SHEET_NAMES));
  if (!eventsSheet || eventsSheet.getLastRow() < 2) return { queued, reachedLimit: false };
  migrateHeadersWithAliases_(eventsSheet, Object.values(EVENT_HEADERS), LEGACY_EVENT_HEADER_ALIASES);

  const { headerMap, data } = readTable_(eventsSheet);
  const activeSs = active;

  for (let i = 0; i < data.length; i++) {
    if (touchNightlyLimit_(ctx)) return { queued, reachedLimit: true };

    const row = data[i];
    const enabled = normalizeBool_(row[headerMap.get(EVENT_HEADERS.ENABLED)]);
    if (!enabled) continue;

    const siteCode = String(row[headerMap.get(EVENT_HEADERS.SITE_CODE)] || '').trim();
    if (siteCode !== String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim()) continue;

    const dueDate = normalizeDate_(row[headerMap.get(EVENT_HEADERS.DUE_DATE)]);
    if (!dueDate) continue;
    const diffDays = Math.round((dueDate.getTime() - ctx.dispatchDate.getTime()) / 86400000);
    const rowNum = i + 2;
    const a1 = `A${rowNum}`;
    const eventId = String(row[headerMap.get(EVENT_HEADERS.EVENT_ID)] || '').trim() || `row_${rowNum}`;
    const title = String(row[headerMap.get(EVENT_HEADERS.TITLE)] || '').trim();
    if (!title) continue;

    const ownerName = String(row[headerMap.get(EVENT_HEADERS.OWNER_NAME)] || '').trim();
    const ownerSlackRaw = String(row[headerMap.get(EVENT_HEADERS.OWNER_SLACK_ID)] || '').trim();
    const ownerSlackId = ownerSlackRaw.replace(/[<@>]/g, '');
    const ownerRole = String(row[headerMap.get(EVENT_HEADERS.OWNER_ROLE)] || '').trim();
    const detailUrl = String(row[headerMap.get(EVENT_HEADERS.DETAIL_URL)] || '').trim();
    const fileUrl = String(row[headerMap.get(EVENT_HEADERS.FILE_URL)] || '').trim();
    const priority = normalizePriority_(row[headerMap.get(EVENT_HEADERS.PRIORITY)]);
    const tags = parseTagList_(row[headerMap.get(EVENT_HEADERS.TAGS)]).join(',');
    const completed = normalizeBool_(row[headerMap.get(EVENT_HEADERS.COMPLETED)]);
    if (completed) continue;
    const overrideWebhook = String(row[headerMap.get(EVENT_HEADERS.WEBHOOK_OVERRIDE)] || '').trim();
    const deadlineYmd = formatYmd_(dueDate, APP_CONFIG.TIMEZONE);
    const entityKey = [eventId, deadlineYmd].join('|');
    const cellLink = `${activeSs.getUrl()}#gid=${eventsSheet.getSheetId()}&range=${encodeURIComponent(a1)}`;

    for (const rule of rules) {
      if (typeof ruleMatchesPriorityTags_ === 'function' && !ruleMatchesPriorityTags_(rule, priority, tags)) continue;
      const reason = evaluateScheduledRule_(rule, diffDays, ctx.dispatchDate);
      if (!reason) continue;

      const ruleId = String(rule[RULE_HEADERS.RULE_ID] || '');
      const key = [
        cfg[CONFIG_HEADERS.SITE_CODE],
        RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS,
        ruleId,
        entityKey,
        ctx.dispatchYmd
      ].join('|');
      if (ctx.existingKeys.has(key)) continue;

      const rec = {};
      rec[QUEUE_HEADERS.KEY] = key;
      rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.PENDING;
      rec[QUEUE_HEADERS.RULE_ID] = ruleId;
      rec[QUEUE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS;
      rec[QUEUE_HEADERS.ENTITY_KEY] = entityKey;
      rec[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = ctx.dispatchYmd;
      rec[QUEUE_HEADERS.SITE_CODE] = cfg[CONFIG_HEADERS.SITE_CODE];
      rec[QUEUE_HEADERS.SPREADSHEET_ID] = activeSs.getId();
      rec[QUEUE_HEADERS.SHEET_NAME] = SHEET_NAMES.EVENTS;
      rec[QUEUE_HEADERS.STAFF_NAME] = ownerName;
      rec[QUEUE_HEADERS.STAFF_SLACK_ID] = ownerSlackId;
      rec[QUEUE_HEADERS.TASK_NAME] = title;
      rec[QUEUE_HEADERS.DEADLINE_ISO] = dueDate.toISOString();
      rec[QUEUE_HEADERS.FILE_URL] = fileUrl || detailUrl;
      rec[QUEUE_HEADERS.CELL_A1] = a1;
      rec[QUEUE_HEADERS.CELL_LINK] = cellLink;
      rec[QUEUE_HEADERS.REASON] = reason;
      rec[QUEUE_HEADERS.WEBHOOK] = String(rule[RULE_HEADERS.WEBHOOK_OVERRIDE] || '').trim() || overrideWebhook || cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
      rec[QUEUE_HEADERS.DESTINATION_TYPE] = 'webhook';
      rec[QUEUE_HEADERS.DESTINATION_ID] = rec[QUEUE_HEADERS.WEBHOOK];
      rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] = '';
      rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] = '';
      rec[QUEUE_HEADERS.TEMPLATE_ID] = normalizeTemplateId_(rule[RULE_HEADERS.TEMPLATE_ID]) ||
        (reason === QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY ? RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY : RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER);
      rec[QUEUE_HEADERS.PRIORITY] = priority || '';
      rec[QUEUE_HEADERS.TAGS] = tags;
      rec[QUEUE_HEADERS.ESCALATION_STAGE] = '';
      rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
      rec[QUEUE_HEADERS.CREATED_AT] = new Date().toISOString();
      rec[QUEUE_HEADERS.SENT_AT] = '';
      rec[QUEUE_HEADERS.ATTEMPT_COUNT] = 0;
      rec[QUEUE_HEADERS.RETRY_COUNT] = 0;
      rec[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
      rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = '';
      rec[QUEUE_HEADERS.LAST_ERROR] = '';
      rec[QUEUE_HEADERS.DEAD_LETTER_AT] = '';

      appendQueueRecordBuffered_(ctx, rec);
      queued++;
    }
  }
  return { queued, reachedLimit: false };
}
