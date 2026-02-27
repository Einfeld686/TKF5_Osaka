// 即時通知ハンドラ（onEdit）Code

/** 即時通知ハンドラ（中央集約：onEdit実行） **/

function handleEdit(e) {
  try {
    if (!e || !e.range || !e.source) return;

    const spreadsheetId = e.source.getId();
    const cfg = (typeof cfgFindBySpreadsheetIdIndexed_ === 'function')
      ? cfgFindBySpreadsheetIdIndexed_(spreadsheetId)
      : cfgFindBySpreadsheetId(spreadsheetId);
    if (!cfg) return;

    const sheet = e.range.getSheet();
    const targetSheetId = cfg[CONFIG_HEADERS.TASK_SHEET_ID];
    const targetSheetName = cfg[CONFIG_HEADERS.TASK_SHEET_NAME] || SHEET_NAMES.TASKS_DEFAULT;
    if (targetSheetId != null) {
      if (sheet.getSheetId() !== targetSheetId) return;
    } else {
      if (sheet.getName() !== targetSheetName) return;
      updateConfigSheetIds_(spreadsheetId, { taskSheetId: sheet.getSheetId() });
    }

    const row = e.range.getRow();
    const col = e.range.getColumn();
    if (row < TASK_SHEET_LAYOUT.STAFF_START_ROW) return;
    if (col < TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN) return;

    // チェックボックス変更のみ対象
    const newVal = e.value;
    const isCheckboxEdit = (newVal === 'TRUE' || newVal === 'FALSE' || newVal === undefined);
    if (!isCheckboxEdit) return;
    const checked = (newVal === 'TRUE');

    const siteCode = String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim();
    const activeRules = loadActiveRules_();
    const ruleSummary = (typeof findImmediateTaskRuleBySiteCode_ === 'function')
      ? findImmediateTaskRuleBySiteCode_(siteCode, activeRules)
      : null;
    const immediateRule = ruleSummary ? ruleSummary.immediateRule : activeRules.find(rule =>
      String(rule[RULE_HEADERS.SITE_CODE] || '').trim() === siteCode &&
      normalizeRuleSourceType_(rule[RULE_HEADERS.SOURCE_TYPE]) === RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX &&
      normalizeRuleTriggerType_(rule[RULE_HEADERS.TRIGGER_TYPE]) === RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT &&
      normalizeRuleConditionType_(rule[RULE_HEADERS.CONDITION_TYPE]) === RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE
    );
    const hasAnySiteRule = ruleSummary
      ? !!ruleSummary.hasAnyRule
      : activeRules.some(rule => String(rule[RULE_HEADERS.SITE_CODE] || '').trim() === siteCode);
    const shouldUseLegacy = !hasAnySiteRule;
    if (!immediateRule && shouldUseLegacy) {
      if (normalizeConfigMode_(cfg[CONFIG_HEADERS.MODE]) === CONFIG_OPTIONS.MODE.LOCAL) return; // 即時は拠点側に任せる設定
      if (normalizeNotifyTiming_(cfg[CONFIG_HEADERS.NOTIFY_TIMING]) === CONFIG_OPTIONS.NOTIFY_TIMING.MORNING) return; // 定時のみ
    }
    if (!immediateRule && !shouldUseLegacy) return; // ルール優先時は明示ルールがなければ送信しない

    // 文脈抽出（列方向の情報はまとめて取得）
    const ctxRowStart = Math.min(
      TASK_SHEET_LAYOUT.TASK_NAME_ROW,
      TASK_SHEET_LAYOUT.DEADLINE_ROW,
      TASK_SHEET_LAYOUT.FILE_URL_ROW
    );
    const ctxRowEnd = Math.max(
      TASK_SHEET_LAYOUT.TASK_NAME_ROW,
      TASK_SHEET_LAYOUT.DEADLINE_ROW,
      TASK_SHEET_LAYOUT.FILE_URL_ROW
    );
    const ctxHeight = ctxRowEnd - ctxRowStart + 1;
    const ctxRange = sheet.getRange(ctxRowStart, col, ctxHeight, 1);
    const ctxDisplayValues = ctxRange.getDisplayValues().map(r => String((r && r[0]) || '').trim());
    const ctxValues = ctxRange.getValues().map(r => (r ? r[0] : ''));
    const pickCtxDisplay = (targetRow) => {
      const idx = targetRow - ctxRowStart;
      return (idx >= 0 && idx < ctxDisplayValues.length) ? ctxDisplayValues[idx] : '';
    };
    const pickCtxValue = (targetRow) => {
      const idx = targetRow - ctxRowStart;
      return (idx >= 0 && idx < ctxValues.length) ? ctxValues[idx] : '';
    };

    const staffName = sheet.getRange(row, TASK_SHEET_LAYOUT.STAFF_NAME_COLUMN, 1, 1).getDisplayValues()[0][0].trim();
    const taskName  = pickCtxDisplay(TASK_SHEET_LAYOUT.TASK_NAME_ROW);
    const deadline  = pickCtxValue(TASK_SHEET_LAYOUT.DEADLINE_ROW);
    const fileUrl   = pickCtxDisplay(TASK_SHEET_LAYOUT.FILE_URL_ROW);
    const a1        = (e.range && typeof e.range.getA1Notation === 'function')
      ? e.range.getA1Notation()
      : sheet.getRange(row, col).getA1Notation();
    const link      = buildCellLink_(e.source, sheet, a1);

    // Slack ID 引き
    const membersInfo = resolveSheetByConfig_(
      e.source,
      cfg[CONFIG_HEADERS.MEMBERS_SHEET_ID],
      cfg[CONFIG_HEADERS.MEMBERS_SHEET_NAME],
      SHEET_NAMES.MEMBERS_DEFAULT
    );
    if (membersInfo.sheet && membersInfo.resolvedBy === 'name') {
      updateConfigSheetIds_(spreadsheetId, { membersSheetId: membersInfo.sheetId });
    }
    const slackMap = buildSlackIdMapFromSheet_(membersInfo.sheet, {
      cacheKey: `${spreadsheetId}:${membersInfo.sheetId == null ? '' : membersInfo.sheetId}`
    });
    const slackId = slackMap.get(staffName) || '';
    const deadlineText = formatYmd_(deadline, APP_CONFIG.TIMEZONE);

    const templateId = immediateRule ? immediateRule[RULE_HEADERS.TEMPLATE_ID] : RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC;
    const payload = buildPayloadByTemplate_(
      templateId,
      null,
      {
        siteCode,
        immediateContext: { staffName, slackId, taskName, deadlineText, fileUrl, cellLink: link, checked }
      }
    ) || buildImmediatePayload_(cfg[CONFIG_HEADERS.SITE_CODE], {
      staffName, slackId, taskName, deadlineText, fileUrl, cellLink: link, checked
    });

    const pref = (typeof loadNotificationPreference_ === 'function')
      ? loadNotificationPreference_(siteCode, slackId)
      : null;
    const webhook = String(immediateRule ? immediateRule[RULE_HEADERS.WEBHOOK_OVERRIDE] : '').trim() || cfg[CONFIG_HEADERS.SLACK_WEBHOOK];
    const allowImmediate = (typeof shouldSendImmediateByPreference_ === 'function')
      ? shouldSendImmediateByPreference_(pref, new Date())
      : true;

    const destinationType = (pref && String(pref.destinationType || '').trim() && String(pref.destinationType || '').trim() !== PREFERENCE_OPTIONS.DESTINATION_TYPE.DEFAULT)
      ? String(pref.destinationType || '').trim()
      : 'webhook';
    const destinationId = (pref && String(pref.destinationId || '').trim())
      ? String(pref.destinationId || '').trim()
      : webhook;

    if (!allowImmediate) {
      enqueueImmediateQueueRecord_({
        cfg,
        siteCode,
        spreadsheetId,
        sheetName: sheet.getName(),
        staffName,
        slackId,
        taskName,
        deadlineIso: deadline ? new Date(deadline).toISOString() : '',
        fileUrl,
        cellA1: a1,
        cellLink: link,
        webhook,
        destinationType,
        destinationId,
        templateId,
        reason: '即時抑止（個人設定）',
        status: QUEUE_OPTIONS.STATUS.PENDING
      });
      return;
    }

    const sendResult = sendSlackMessage_({
      webhookUrl: webhook,
      destinationType,
      destinationId,
      channelId: (destinationType === 'channel' || destinationType === 'user') ? destinationId : '',
      templateId
    }, payload, {
      templateId,
      templateContext: {
        site_code: siteCode,
        task_name: taskName,
        deadline: deadlineText,
        owner: slackId ? `<@${slackId}>` : staffName,
        priority: '',
        tags: ''
      },
      interactiveMeta: {
        queueKey: '',
        eventId: '',
        spreadsheetId,
        sheetName: sheet.getName(),
        cellA1: a1
      },
      allowInteractive: true
    });

    if (sendResult && sendResult.ok) {
      enqueueImmediateOutboxRecord_({
        cfg,
        siteCode,
        spreadsheetId,
        sheetName: sheet.getName(),
        staffName,
        slackId,
        taskName,
        deadlineIso: deadline ? new Date(deadline).toISOString() : '',
        fileUrl,
        cellA1: a1,
        cellLink: link,
        webhook,
        destinationType,
        destinationId,
        templateId,
        reason: checked ? '即時通知（完了）' : '即時通知（更新）',
        sentChannel: String(sendResult.channel || ''),
        sentTs: String(sendResult.ts || '')
      });
    } else {
      const err = buildSlackFailureMessage_(sendResult);
      enqueueImmediateQueueRecord_({
        cfg,
        siteCode,
        spreadsheetId,
        sheetName: sheet.getName(),
        staffName,
        slackId,
        taskName,
        deadlineIso: deadline ? new Date(deadline).toISOString() : '',
        fileUrl,
        cellA1: a1,
        cellLink: link,
        webhook,
        destinationType,
        destinationId,
        templateId,
        reason: '即時通知失敗',
        status: QUEUE_OPTIONS.STATUS.RETRY_PENDING,
        attemptCount: 1,
        retryCount: 1,
        nextRetryAt: new Date(Date.now() + Math.max(3000, computeDispatchRetrySleepMs_(1, getDispatchRetryConfig_()))),
        lastError: err
      });
    }

  } catch (err) {
    console.error('[handleEdit] ', err);
  }
}

function buildImmediateQueueRecord_(options, defaults) {
  const opts = options || {};
  const extra = defaults || {};
  const now = new Date();
  const rec = {};
  const dispatchYmd = formatYmd_(now, APP_CONFIG.TIMEZONE);
  const entityKey = [
    String(opts.spreadsheetId || ''),
    String(opts.sheetName || ''),
    String(opts.cellA1 || ''),
    String(opts.taskName || ''),
    String(opts.deadlineIso || '')
  ].join('|');

  rec[QUEUE_HEADERS.KEY] = `immediate|${String(opts.siteCode || '')}|${entityKey}|${now.getTime()}`;
  rec[QUEUE_HEADERS.STATUS] = extra.status || QUEUE_OPTIONS.STATUS.PENDING;
  rec[QUEUE_HEADERS.RULE_ID] = `immediate__${String(opts.siteCode || '')}`;
  rec[QUEUE_HEADERS.SOURCE_TYPE] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
  rec[QUEUE_HEADERS.ENTITY_KEY] = entityKey;
  rec[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = dispatchYmd;
  rec[QUEUE_HEADERS.SITE_CODE] = String(opts.siteCode || '');
  rec[QUEUE_HEADERS.SPREADSHEET_ID] = String(opts.spreadsheetId || '');
  rec[QUEUE_HEADERS.SHEET_NAME] = String(opts.sheetName || '');
  rec[QUEUE_HEADERS.STAFF_NAME] = String(opts.staffName || '');
  rec[QUEUE_HEADERS.STAFF_SLACK_ID] = String(opts.slackId || '');
  rec[QUEUE_HEADERS.TASK_NAME] = String(opts.taskName || '');
  rec[QUEUE_HEADERS.DEADLINE_ISO] = String(opts.deadlineIso || '');
  rec[QUEUE_HEADERS.FILE_URL] = String(opts.fileUrl || '');
  rec[QUEUE_HEADERS.CELL_A1] = String(opts.cellA1 || '');
  rec[QUEUE_HEADERS.CELL_LINK] = String(opts.cellLink || '');
  rec[QUEUE_HEADERS.REASON] = String(opts.reason || '即時通知');
  rec[QUEUE_HEADERS.WEBHOOK] = String(opts.webhook || '');
  rec[QUEUE_HEADERS.DESTINATION_TYPE] = String(opts.destinationType || 'webhook');
  rec[QUEUE_HEADERS.DESTINATION_ID] = String(opts.destinationId || opts.webhook || '');
  rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] = String(extra.sentChannel || '');
  rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] = String(extra.sentTs || '');
  rec[QUEUE_HEADERS.TEMPLATE_ID] = normalizeTemplateId_(opts.templateId) || RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC;
  rec[QUEUE_HEADERS.PRIORITY] = '';
  rec[QUEUE_HEADERS.TAGS] = '';
  rec[QUEUE_HEADERS.ESCALATION_STAGE] = '';
  rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
  rec[QUEUE_HEADERS.CREATED_AT] = now.toISOString();
  rec[QUEUE_HEADERS.SENT_AT] = extra.sentAt || '';
  rec[QUEUE_HEADERS.ATTEMPT_COUNT] = extra.attemptCount == null ? 0 : Number(extra.attemptCount);
  rec[QUEUE_HEADERS.RETRY_COUNT] = extra.retryCount == null ? 0 : Number(extra.retryCount);
  rec[QUEUE_HEADERS.NEXT_RETRY_AT] = extra.nextRetryAt || '';
  rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = extra.lastAttemptAt || '';
  rec[QUEUE_HEADERS.LAST_ERROR] = String(extra.lastError || '');
  rec[QUEUE_HEADERS.DEAD_LETTER_AT] = extra.deadLetterAt || '';
  if (typeof applyTaskAttributesToRecord_ === 'function') {
    applyTaskAttributesToRecord_(rec, String(opts.siteCode || ''), String(opts.taskName || ''));
  }
  return rec;
}

function enqueueImmediateQueueRecord_(options) {
  const opts = options || {};
  const active = SpreadsheetApp.getActiveSpreadsheet();
  const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES)) ||
    active.insertSheet(SHEET_NAMES.QUEUE);
  migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  const map = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
  const rec = buildImmediateQueueRecord_(opts, {
    status: opts.status,
    attemptCount: opts.attemptCount,
    retryCount: opts.retryCount,
    nextRetryAt: opts.nextRetryAt,
    lastAttemptAt: new Date(),
    lastError: opts.lastError
  });
  const row = buildQueueRowByHeaderMap_(map, rec);
  const rowNum = Math.max(2, qsh.getLastRow() + 1);
  qsh.getRange(rowNum, 1, 1, row.length).setValues([row]);
}

function enqueueImmediateOutboxRecord_(options) {
  const rec = buildImmediateQueueRecord_(options || {}, {
    status: QUEUE_OPTIONS.STATUS.SENT,
    sentAt: new Date(),
    attemptCount: 1,
    retryCount: 0,
    lastAttemptAt: new Date(),
    sentChannel: options && options.sentChannel,
    sentTs: options && options.sentTs
  });
  if (typeof logOutbox_ === 'function') logOutbox_(rec);
}
