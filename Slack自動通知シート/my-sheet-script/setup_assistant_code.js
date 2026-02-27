// 設定アシスタント（単一導線）Code

function openSetupAssistant_() {
  const output = HtmlService.createHtmlOutputFromFile('setup_assistant');
  if (output && typeof output.setTitle === 'function') output.setTitle('設定アシスタント');
  if (output && typeof output.setWidth === 'function') output.setWidth(420);
  SpreadsheetApp.getUi().showSidebar(output);
  notifyUser_('設定アシスタントを開きました。', 'INFO', {
    toastSec: Number(APP_CONFIG.SETUP_ASSISTANT_TOAST_SEC || 4)
  });
  return { ok: true };
}

function getSetupAssistantState_() {
  const setup = initSetupSheet_({ applyUx: true });
  const table = readSetupRows_(setup);
  const summary = buildSetupStatusSummary_(setup, table.headerMap);
  const maxRows = getSetupAssistantMaxRows_();
  const entries = buildSetupAssistantEntriesFromSheet_(table, maxRows);

  return {
    ok: true,
    summary,
    rowResults: [],
    firstErrorRow: summary && summary.firstError ? summary.firstError.rowNum : null,
    entries,
    maxRows
  };
}

function runSetupAssistantDryRun_(entries) {
  const normalized = normalizeSetupAssistantEntries_(entries);
  const validation = validateSetupAssistantEntries_(normalized);
  return buildSetupAssistantResponse_('dry-run', validation.rowResults, {
    inputRows: normalized.length,
    configuredRows: validation.configuredRows
  });
}

function runSetupAssistantConnectivityTest_(entries) {
  const normalized = normalizeSetupAssistantEntries_(entries);
  const validation = validateSetupAssistantEntries_(normalized);
  if (!validation.ok) {
    return buildSetupAssistantResponse_('connectivity', validation.rowResults, {
      inputRows: normalized.length,
      configuredRows: validation.configuredRows,
      blockedBy: 'dry-run'
    });
  }

  const rows = validation.rowResults.map((row) => Object.assign({}, row));
  const colNums = getSetupAssistantColNums_();
  const prefix = String(APP_CONFIG.SETUP_ASSISTANT_TEST_MESSAGE_PREFIX || '[接続テスト]').trim() || '[接続テスト]';

  for (let i = 0; i < normalized.length; i++) {
    const entry = normalized[i];
    const rowResult = rows[i];
    if (!entry || !rowResult || entry.isEmpty || !entry.enabled || !rowResult.ok) continue;

    let ssName = '';
    try {
      const target = SpreadsheetApp.openById(entry.spreadsheetId);
      ssName = (target && typeof target.getName === 'function') ? String(target.getName() || '') : '';
    } catch (_) {
      rows[i] = buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.spreadsheetUrl,
        'スプレッドシートに接続できません',
        '共有権限とURL/IDを確認してください'
      );
      continue;
    }

    const payload = {
      text: `${prefix} ${ssName || entry.spreadsheetId}`
    };
    const slackRes = postToSlackResult_(entry.slackWebhook, payload);
    if (!slackRes || !slackRes.ok) {
      const reason = `Webhook接続に失敗しました${slackRes && slackRes.code ? ` (HTTP ${slackRes.code})` : ''}`;
      rows[i] = buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.slackWebhook,
        reason,
        'Webhook URLが有効か確認してください'
      );
      continue;
    }

    rows[i] = buildSetupAssistantOkRow_(entry.rowNum, colNums.slackWebhook, '接続OK');
  }

  return buildSetupAssistantResponse_('connectivity', rows, {
    inputRows: normalized.length,
    configuredRows: validation.configuredRows
  });
}

function runSetupAssistantApply_(entries) {
  const normalized = normalizeSetupAssistantEntries_(entries);
  const validation = validateSetupAssistantEntries_(normalized);
  if (!validation.ok) {
    return buildSetupAssistantResponse_('apply', validation.rowResults, {
      inputRows: normalized.length,
      configuredRows: validation.configuredRows,
      blockedBy: 'dry-run'
    });
  }

  const writableEntries = normalized.filter((entry) => entry && !entry.isEmpty);
  if (writableEntries.length === 0) {
    const rowNum = getSetupDataStartRow_();
    const errorRows = [buildSetupAssistantErrorRow_(
      rowNum,
      getSetupAssistantColNums_().spreadsheetUrl,
      '入力行がありません',
      '少なくとも1行、URLとWebhookを入力してください'
    )];
    return buildSetupAssistantResponse_('apply', errorRows, {
      inputRows: normalized.length,
      configuredRows: 0
    });
  }

  const setup = writeSetupAssistantEntries_(writableEntries);
  syncSetupToConfig_({ applyUxOnSync: false });
  if (typeof runPostSyncTasks_ === 'function') runPostSyncTasks_();
  validateConfig_();

  const appliedResults = collectSetupAssistantApplyResults_(setup, writableEntries);
  const response = buildSetupAssistantResponse_('apply', appliedResults, {
    inputRows: normalized.length,
    configuredRows: writableEntries.length
  });

  if (!response.ok && response.firstErrorRow) {
    focusSetupAssistantRow_(setup, response.firstErrorRow, getSetupAssistantColNums_().status);
  }
  notifyUser_(
    response.ok ? '設定アシスタント: 反映が完了しました。' : '設定アシスタント: エラーがあるため反映を停止しました。',
    response.ok ? 'INFO' : 'WARN',
    { toastSec: Number(APP_CONFIG.SETUP_ASSISTANT_TOAST_SEC || 4) }
  );
  return response;
}

function getSetupAssistantMaxRows_() {
  const n = Number(APP_CONFIG.SETUP_ASSISTANT_MAX_ROWS || 50);
  if (!isFinite(n) || n <= 0) return 50;
  return Math.max(1, Math.floor(n));
}

function getSetupAssistantColNums_() {
  const headers = Object.values(SETUP_HEADERS);
  const colOf = (header, fallback) => {
    const idx = headers.indexOf(header);
    return idx >= 0 ? idx + 1 : fallback;
  };
  return {
    enabled: colOf(SETUP_HEADERS.ENABLED, 1),
    spreadsheetUrl: colOf(SETUP_HEADERS.SPREADSHEET_URL, 2),
    slackWebhook: colOf(SETUP_HEADERS.SLACK_WEBHOOK, 3),
    siteCode: colOf(SETUP_HEADERS.SITE_CODE, 4),
    status: colOf(SETUP_HEADERS.STATUS, 5),
    updatedAt: colOf(SETUP_HEADERS.LAST_UPDATED, 6)
  };
}

function normalizeSetupAssistantText_(value) {
  if (typeof normalizeSetupInputText_ === 'function') {
    return normalizeSetupInputText_(value);
  }
  return String(value == null ? '' : value).trim();
}

function normalizeSetupAssistantEnabled_(value) {
  if (value == null || String(value).trim() === '') return true;
  if (typeof normalizeBool_ === 'function') return normalizeBool_(value);
  return !(String(value).toLowerCase() === 'false' || String(value) === '0');
}

function normalizeSetupAssistantEntries_(entries) {
  const list = Array.isArray(entries) ? entries : [];
  const maxRows = getSetupAssistantMaxRows_();
  const dataStartRow = getSetupDataStartRow_();
  const limited = list.slice(0, maxRows);
  return limited.map((raw, idx) => {
    const entry = raw || {};
    const rowNumRaw = Number(entry.rowNum);
    const rowNum = isFinite(rowNumRaw) && rowNumRaw >= dataStartRow
      ? Math.floor(rowNumRaw)
      : (dataStartRow + idx);
    const enabled = normalizeSetupAssistantEnabled_(entry.enabled);
    const spreadsheetUrl = normalizeSetupAssistantText_(entry.spreadsheetUrl);
    const slackWebhook = normalizeSetupAssistantText_(entry.slackWebhook);
    const spreadsheetId = extractSpreadsheetId_(spreadsheetUrl);
    const isEmpty = (!spreadsheetUrl && !slackWebhook);
    return {
      rowNum,
      enabled,
      spreadsheetUrl,
      spreadsheetId,
      slackWebhook,
      isEmpty
    };
  });
}

function validateSetupAssistantEntries_(entries) {
  const rows = [];
  const firstRowById = new Map();
  const duplicateRowNums = new Set();
  const colNums = getSetupAssistantColNums_();

  const activeEntries = [];
  (entries || []).forEach((entry) => {
    if (!entry || entry.isEmpty || !entry.enabled) return;
    activeEntries.push(entry);
    if (!entry.spreadsheetId) return;
    if (!firstRowById.has(entry.spreadsheetId)) {
      firstRowById.set(entry.spreadsheetId, entry.rowNum);
      return;
    }
    duplicateRowNums.add(entry.rowNum);
  });

  (entries || []).forEach((entry) => {
    if (!entry) return;
    if (entry.isEmpty) {
      rows.push(buildSetupAssistantOkRow_(entry.rowNum, colNums.spreadsheetUrl, '未入力行（無視）'));
      return;
    }
    if (!entry.enabled) {
      rows.push(buildSetupAssistantOkRow_(entry.rowNum, colNums.enabled, '無効行（スキップ）'));
      return;
    }
    if (!entry.spreadsheetUrl) {
      rows.push(buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.spreadsheetUrl,
        '拠点スプレッドシートURL未入力',
        '拠点スプレッドシートURLを入力してください'
      ));
      return;
    }
    if (!entry.slackWebhook) {
      rows.push(buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.slackWebhook,
        'Slack通知Webhook URL未入力',
        'Slack通知Webhook URLを入力してください'
      ));
      return;
    }
    if (!entry.spreadsheetId) {
      rows.push(buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.spreadsheetUrl,
        'URL/IDが不正です',
        'URL全体またはIDを貼り直してください'
      ));
      return;
    }
    if (duplicateRowNums.has(entry.rowNum)) {
      rows.push(buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.spreadsheetUrl,
        'URL重複（上の行と重複）',
        '重複しているURLを整理してください'
      ));
      return;
    }
    if (!/^https:\/\/hooks\.slack\.com\/services\/.+/i.test(entry.slackWebhook)) {
      rows.push(buildSetupAssistantErrorRow_(
        entry.rowNum,
        colNums.slackWebhook,
        'Webhook URLの形式が不正です',
        'https://hooks.slack.com/services/... 形式で入力してください'
      ));
      return;
    }
    rows.push(buildSetupAssistantOkRow_(entry.rowNum, colNums.spreadsheetUrl, '入力OK'));
  });

  return {
    ok: rows.every((row) => row.ok),
    rowResults: rows,
    configuredRows: activeEntries.length
  };
}

function buildSetupAssistantOkRow_(rowNum, colNum, message) {
  return {
    rowNum: Number(rowNum || 0),
    colNum: Number(colNum || 1),
    ok: true,
    message: String(message || 'OK'),
    cause: '',
    action: ''
  };
}

function resolveSetupAssistantSuggestionType_(causeText) {
  const cause = String(causeText || '').trim();
  if (!cause) return '';
  if (cause.indexOf('URL重複') >= 0) return 'URL_DUPLICATE';
  if (cause.indexOf('URL/IDが不正') >= 0 || cause.indexOf('URL/ID不正') >= 0 || cause.indexOf('スプレッドシートを開けません') >= 0) {
    return 'URL_FORMAT';
  }
  if (cause.indexOf('拠点スプレッドシートURL未入力') >= 0) return 'MISSING_URL';
  if (cause.indexOf('Slack通知Webhook URL未入力') >= 0) return 'MISSING_WEBHOOK';
  if (cause.indexOf('Webhook URLの形式が不正') >= 0 || cause.indexOf('Webhook接続に失敗') >= 0) return 'WEBHOOK_FORMAT';
  return '';
}

function buildSetupAssistantSuggestionTemplate_(rowNum, suggestionType) {
  const row = Math.max(getSetupDataStartRow_(), Math.floor(Number(rowNum || getSetupDataStartRow_())));
  const type = String(suggestionType || '').trim().toUpperCase();

  if (type === 'URL_FORMAT') {
    return [
      `対象行: ${row}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) URL全体またはスプレッドシートIDのみを入力します',
      '2) URL例: https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit',
      '3) ID例: <SPREADSHEET_ID>',
      '4) 修正後に「この内容で設定する」を再実行します'
    ].join('\n');
  }

  if (type === 'URL_DUPLICATE') {
    return [
      `対象行: ${row}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) 同じURLを使っている行を確認します',
      '2) この行を別拠点URLに修正するか、不要なら有効をOFFにします',
      '3) 重複解消後に「この内容で設定する」を再実行します'
    ].join('\n');
  }

  if (type === 'MISSING_URL') {
    return [
      `対象行: ${row}行目`,
      `対象列: ${SETUP_HEADERS.SPREADSHEET_URL}`,
      '',
      '修正手順:',
      '1) 拠点スプレッドシートURLまたはIDを入力します',
      '2) URL例: https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit',
      '3) 入力後に「この内容で設定する」を再実行します'
    ].join('\n');
  }

  if (type === 'MISSING_WEBHOOK') {
    return [
      `対象行: ${row}行目`,
      `対象列: ${SETUP_HEADERS.SLACK_WEBHOOK}`,
      '',
      '修正手順:',
      '1) Slack Incoming Webhook URLを入力します',
      '2) 形式例: https://hooks.slack.com/services/<T>/<B>/<TOKEN>',
      '3) 入力後に「この内容で設定する」を再実行します'
    ].join('\n');
  }

  if (type === 'WEBHOOK_FORMAT') {
    return [
      `対象行: ${row}行目`,
      `対象列: ${SETUP_HEADERS.SLACK_WEBHOOK}`,
      '',
      '修正手順:',
      '1) SlackアプリのIncoming Webhook設定でURLを再発行します',
      '2) https://hooks.slack.com/services/... 形式で貼り直します',
      '3) 再度「この内容で設定する」を実行します'
    ].join('\n');
  }

  return '';
}

function applySetupAssistantSuggestion_(row) {
  const out = Object.assign({}, row || {});
  if (out.ok) return out;
  const suggestionType = resolveSetupAssistantSuggestionType_(out.cause || out.message || '');
  if (!suggestionType) return out;

  const titleByType = {
    URL_FORMAT: '修正テンプレート: URL形式ミス',
    URL_DUPLICATE: '修正テンプレート: URL重複',
    MISSING_URL: '修正テンプレート: URL未入力',
    MISSING_WEBHOOK: '修正テンプレート: Webhook未入力',
    WEBHOOK_FORMAT: '修正テンプレート: Webhook形式/接続'
  };

  out.suggestionType = suggestionType;
  out.suggestionTitle = titleByType[suggestionType] || '修正テンプレート';
  out.suggestionTemplate = buildSetupAssistantSuggestionTemplate_(out.rowNum, suggestionType);
  return out;
}

function buildSetupAssistantErrorRow_(rowNum, colNum, cause, action) {
  return applySetupAssistantSuggestion_({
    rowNum: Number(rowNum || 0),
    colNum: Number(colNum || 1),
    ok: false,
    message: buildErrorStatus_(cause, action),
    cause: String(cause || ''),
    action: String(action || '')
  });
}

function buildSetupAssistantResponse_(stage, rowResults, extraSummary) {
  const rows = Array.isArray(rowResults) ? rowResults : [];
  const firstError = rows.find((row) => row && !row.ok) || null;
  const okRows = rows.filter((row) => row && row.ok).length;
  const errorRows = rows.filter((row) => row && !row.ok).length;
  const summary = Object.assign({
    stage: String(stage || ''),
    totalRows: rows.length,
    okRows,
    errorRows
  }, extraSummary || {});

  return {
    ok: errorRows === 0,
    summary,
    rowResults: rows,
    firstErrorRow: firstError ? firstError.rowNum : null
  };
}

function buildSetupAssistantEntriesFromSheet_(table, maxRows) {
  const rows = (table && Array.isArray(table.data)) ? table.data : [];
  const headerMap = table && table.headerMap ? table.headerMap : new Map();
  const dataStartRow = (table && Number(table.dataStartRow)) ? Number(table.dataStartRow) : getSetupDataStartRow_();

  const idxEnabled = headerMap.get(SETUP_HEADERS.ENABLED);
  const idxUrl = headerMap.get(SETUP_HEADERS.SPREADSHEET_URL);
  const idxWebhook = headerMap.get(SETUP_HEADERS.SLACK_WEBHOOK);
  const idxSiteCode = headerMap.get(SETUP_HEADERS.SITE_CODE);
  const idxStatus = headerMap.get(SETUP_HEADERS.STATUS);

  const entries = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i] || [];
    const enabled = (idxEnabled != null) ? normalizeSetupAssistantEnabled_(row[idxEnabled]) : true;
    const spreadsheetUrl = (idxUrl != null) ? normalizeSetupAssistantText_(row[idxUrl]) : '';
    const slackWebhook = (idxWebhook != null) ? normalizeSetupAssistantText_(row[idxWebhook]) : '';
    const siteCode = (idxSiteCode != null) ? normalizeSetupAssistantText_(row[idxSiteCode]) : '';
    const status = (idxStatus != null) ? String(row[idxStatus] || '').trim() : '';
    const hasContent = !!(spreadsheetUrl || slackWebhook || siteCode || status || !enabled);
    if (!hasContent) continue;
    entries.push({
      rowNum: dataStartRow + i,
      enabled,
      spreadsheetUrl,
      slackWebhook,
      siteCode,
      status
    });
    if (entries.length >= maxRows) break;
  }

  if (entries.length === 0) {
    entries.push({
      rowNum: dataStartRow,
      enabled: true,
      spreadsheetUrl: '',
      slackWebhook: '',
      siteCode: '',
      status: ''
    });
  } else if (entries.length < maxRows) {
    entries.push({
      rowNum: dataStartRow + entries.length,
      enabled: true,
      spreadsheetUrl: '',
      slackWebhook: '',
      siteCode: '',
      status: ''
    });
  }
  return entries.slice(0, maxRows);
}

function writeSetupAssistantEntries_(entries) {
  const setup = initSetupSheet_({ applyUx: true });
  const { headerMap, dataStartRow } = readSetupRows_(setup);
  const headers = Object.values(SETUP_HEADERS);
  const enabledOptions = (SETUP_UI && Array.isArray(SETUP_UI.ENABLED_OPTIONS) && SETUP_UI.ENABLED_OPTIONS.length >= 2)
    ? SETUP_UI.ENABLED_OPTIONS.map(v => String(v))
    : ['ON', 'OFF'];
  const idxEnabled = headerMap.get(SETUP_HEADERS.ENABLED);
  const idxUrl = headerMap.get(SETUP_HEADERS.SPREADSHEET_URL);
  const idxWebhook = headerMap.get(SETUP_HEADERS.SLACK_WEBHOOK);
  const idxSiteCode = headerMap.get(SETUP_HEADERS.SITE_CODE);
  const idxStatus = headerMap.get(SETUP_HEADERS.STATUS);
  const idxUpdated = headerMap.get(SETUP_HEADERS.LAST_UPDATED);

  const rows = (entries || []).map((entry) => {
    const row = new Array(headers.length).fill('');
    if (idxEnabled != null) row[idxEnabled] = entry.enabled ? enabledOptions[0] : enabledOptions[1];
    if (idxUrl != null) row[idxUrl] = entry.spreadsheetUrl;
    if (idxWebhook != null) row[idxWebhook] = entry.slackWebhook;
    if (idxSiteCode != null) row[idxSiteCode] = '';
    if (idxStatus != null) row[idxStatus] = '';
    if (idxUpdated != null) row[idxUpdated] = '';
    return row;
  });

  const existingRows = Math.max(0, setup.getLastRow() - dataStartRow + 1);
  if (rows.length > 0) {
    setup.getRange(dataStartRow, 1, rows.length, headers.length).setValues(rows);
  }
  if (existingRows > rows.length) {
    const blankRows = new Array(existingRows - rows.length).fill(null).map(() => new Array(headers.length).fill(''));
    setup.getRange(dataStartRow + rows.length, 1, blankRows.length, headers.length).setValues(blankRows);
  }
  return setup;
}

function collectSetupAssistantApplyResults_(setupSheet, writableEntries) {
  const setup = setupSheet || initSetupSheet_({ applyUx: true });
  const { headerMap, data, dataStartRow } = readSetupRows_(setup);
  const idxStatus = headerMap.get(SETUP_HEADERS.STATUS);
  const colNums = getSetupAssistantColNums_();
  const byRow = new Map();

  for (let i = 0; i < data.length; i++) {
    byRow.set(dataStartRow + i, data[i] || []);
  }

  return (writableEntries || []).map((entry) => {
    const row = byRow.get(entry.rowNum) || [];
    const status = (idxStatus != null) ? String(row[idxStatus] || '').trim() : '';
    if (isErrorStatus_(status)) {
      return buildSetupAssistantErrorRow_(entry.rowNum, colNums.status, status, '該当行を修正して再実行してください');
    }
    if (isSkipStatus_(status)) {
      return buildSetupAssistantOkRow_(entry.rowNum, colNums.status, status || 'SKIP');
    }
    return buildSetupAssistantOkRow_(entry.rowNum, colNums.status, status || buildOkStatus_());
  });
}

function focusSetupAssistantRow_(setupSheet, rowNum, colNum) {
  const setup = setupSheet || initSetupSheet_({ applyUx: true });
  const row = Math.max(getSetupDataStartRow_(), Number(rowNum || getSetupDataStartRow_()));
  const col = Math.max(1, Number(colNum || 1));
  const range = setup.getRange(row, col, 1, 1);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && typeof ss.setActiveSheet === 'function') ss.setActiveSheet(setup);
    if (ss && typeof ss.setActiveRange === 'function') ss.setActiveRange(range);
  } catch (_) {}
}
