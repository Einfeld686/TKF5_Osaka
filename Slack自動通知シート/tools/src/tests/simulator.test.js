const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { loadGasFiles } = require('../test-helpers');
const {
  resetMockState,
  getSlackRequests,
  getActiveSpreadsheetMock,
  getMenuItems,
  getSidebars,
  getToasts,
  setSlackFetchResponses
} = require('../mock-gas');

loadGasFiles();

function withFixedDate(isoString, fn) {
  const RealDate = Date;
  class MockDate extends RealDate {
    constructor(...args) {
      if (args.length === 0) super(isoString);
      else super(...args);
    }
    static now() { return new RealDate(isoString).getTime(); }
    static parse(str) { return RealDate.parse(str); }
    static UTC(...args) { return RealDate.UTC(...args); }
  }
  global.Date = MockDate;
  try {
    return fn();
  } finally {
    global.Date = RealDate;
  }
}

function setupDataStartRow() {
  return (typeof SETUP_UI !== 'undefined' && SETUP_UI && Number(SETUP_UI.DATA_START_ROW))
    ? Number(SETUP_UI.DATA_START_ROW)
    : 2;
}

function configHeaderRow() {
  return (typeof getConfigHeaderRow_ === 'function') ? Number(getConfigHeaderRow_()) : 2;
}

function configDataStartRow() {
  return configHeaderRow() + 1;
}

function readConfigHeaders_(configSheet) {
  return configSheet.getRange(configHeaderRow(), 1, 1, configSheet.getLastColumn()).getValues()[0];
}

function readConfigRows_(configSheet) {
  const count = Math.max(0, configSheet.getLastRow() - configHeaderRow());
  if (count <= 0) return [];
  return configSheet.getRange(configDataStartRow(), 1, count, configSheet.getLastColumn()).getValues();
}

function findConfigRowBySpreadsheetId_(configSheet, spreadsheetId) {
  const headers = readConfigHeaders_(configSheet);
  const rows = readConfigRows_(configSheet);
  const idxUrl = headers.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  return rows.find((row) => extractSpreadsheetId_(row[idxUrl]) === spreadsheetId) || null;
}

function appendQueueRowByHeaders_(queueSheet, rowByHeader) {
  const headers = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  headers.forEach((header, idx) => {
    if (Object.prototype.hasOwnProperty.call(rowByHeader, header)) {
      row[idx] = rowByHeader[header];
    }
  });
  queueSheet.getRange(queueSheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

test('buildErrorStatus keeps action hints', () => {
  assert.equal(buildErrorStatus_('URL/ID不正'), 'ERROR: URL/ID不正');
  assert.equal(
    buildErrorStatus_('URL/ID不正', 'URL全体またはIDを貼り直してください'),
    'ERROR: URL/ID不正（対処: URL全体またはIDを貼り直してください）'
  );
});

test('notifyUser shows toast and keeps modal opt-in', () => {
  resetMockState();

  notifyUser_('default error', 'ERROR');
  notifyUser_('forced error', 'ERROR', { modal: true });

  assert.ok(getToasts().length >= 2);
});

test('syncSetupToConfig_ uses 5-column setup UI and keeps site code internal', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_({ applyUx: true });
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];
  setup.maxRows = Math.max(setup.maxRows, 1000);
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-osaka';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/OSAKA';
  setup.getRange(setupDataStartRow(), 1, 1, headers.length).setValues([row]);

  const result = syncSetupToConfig_();
  assert.equal(result.errors, 0);

  const setupHeaders = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  assert.deepEqual(setupHeaders, [
    SETUP_HEADERS.ENABLED,
    SETUP_HEADERS.SPREADSHEET_URL,
    SETUP_HEADERS.SLACK_WEBHOOK,
    SETUP_HEADERS.STATUS,
    SETUP_HEADERS.LAST_UPDATED
  ]);
  assert.equal(setup.getRange(setupDataStartRow(), 4).getValue(), buildOkStatus_());

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const configRow = findConfigRowBySpreadsheetId_(config, 'mock-doc-osaka');
  const configHeaders = readConfigHeaders_(config);
  assert.ok(configRow);
  assert.ok(String(configRow[configHeaders.indexOf(CONFIG_HEADERS.SITE_CODE)] || '').trim());
  assert.equal(configRow[configHeaders.indexOf(CONFIG_HEADERS.NOTIFY_TIMING)], CONFIG_OPTIONS.NOTIFY_TIMING.MORNING);
});

test('syncSetupToConfig_ surfaces URL/Webhook/duplicate errors on setup sheet', () => {
  resetMockState();
  const setup = initSetupSheet_({ applyUx: true });
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const rows = [
    ['TRUE', '', 'https://hooks.slack.com/services/MOCK/NO_URL', '', ''],
    ['TRUE', 'https://docs.google.com/spreadsheets/d/mock-doc-osaka', 'invalid-webhook', '', ''],
    ['TRUE', 'https://docs.google.com/spreadsheets/d/mock-doc-osaka', 'https://hooks.slack.com/services/MOCK/A', '', ''],
    ['TRUE', 'https://docs.google.com/spreadsheets/d/mock-doc-osaka', 'https://hooks.slack.com/services/MOCK/B', '', '']
  ];
  setup.getRange(setupDataStartRow(), 1, rows.length, headers.length).setValues(rows);

  syncSetupToConfig_();

  const statuses = setup.getRange(setupDataStartRow(), 4, rows.length, 1).getDisplayValues().map((r) => r[0]);
  assert.ok(statuses[0].startsWith('ERROR: 対象シートURL未入力'));
  assert.ok(statuses[1].startsWith('ERROR: Webhook不正'));
  assert.ok(statuses[3].startsWith('ERROR: 重複登録'));
});

test('onOpen keeps only setup visible and hides deprecated sheets when present', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  ss.insertSheet(SHEET_NAMES.CONFIG);
  ss.insertSheet('通知条件');
  ss.insertSheet('手動通知');
  ss.insertSheet('通知先');

  onOpen();

  assert.equal(ss.getSheetByName(SHEET_NAMES.SETUP).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.CONFIG).isSheetHidden(), true);
  assert.equal(ss.getSheetByName('通知条件').isSheetHidden(), true);
  assert.equal(ss.getSheetByName('手動通知').isSheetHidden(), true);
  assert.equal(ss.getSheetByName('通知先').isSheetHidden(), true);
  assert.deepEqual(getMenuItems().map((item) => item.label), ['設定アシスタントを開く']);
});

test('setupCentral_ and watchdogRepairTriggers_ keep only nightly/morning/watchdog triggers', () => {
  resetMockState();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet('mock-doc-osaka').onEdit().create();
  setupCentral_();

  let handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
  assert.equal(
    ScriptApp.getProjectTriggers().filter((t) => t.getEventType() === ScriptApp.EventType.ON_EDIT).length,
    0
  );

  ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK && t.getHandlerFunction() === 'morningDispatch')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onEsFormSubmit_').forSpreadsheet(getActiveSpreadsheetMock().getId()).onFormSubmit().create();

  const repaired = watchdogRepairTriggers_();
  assert.equal(repaired.ok, true);
  assert.equal(repaired.removedFormSubmitTriggers, 1);

  handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
  assert.equal(
    ScriptApp.getProjectTriggers().filter((t) => t.getEventType() === ScriptApp.EventType.ON_EDIT).length,
    0
  );
});

test('openSetupAssistant_ opens sidebar and state includes operation status', () => {
  resetMockState();
  openSetupAssistant_();
  const state = getSetupAssistantState_();

  assert.equal(getSidebars().length, 1);
  assert.equal(state.ok, true);
  assert.ok(state.operationStatus);
  assert.equal(typeof state.operationStatus.enabledSites, 'number');
});

test('runSetupAssistantApply_ writes rows and syncs config', () => {
  resetMockState();
  const result = runSetupAssistantApply_([
    {
      rowNum: 2,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-tokyo',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/TOKYO'
    }
  ]);

  assert.equal(result.ok, true);
  const ss = getActiveSpreadsheetMock();
  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const row = findConfigRowBySpreadsheetId_(config, 'mock-doc-tokyo');
  assert.ok(row);
});

test('handleEdit does not send Slack payload in scheduled-only mode', () => {
  resetMockState();
  const rowNum = TASK_SHEET_LAYOUT.STAFF_START_ROW;
  const colNum = TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN;
  const source = SpreadsheetApp.openById('mock-doc-osaka');
  const sheet = source.getSheetByName('Tasks');
  const e = {
    source,
    range: {
      getRow: () => rowNum,
      getColumn: () => colNum,
      getSheet: () => sheet,
      getA1Notation: () => 'E8',
      getDisplayValue: () => 'TRUE',
      getValue: () => 'TRUE'
    },
    value: 'TRUE'
  };

  handleEdit(e);

  const requests = getSlackRequests();
  assert.equal(requests.length, 0);
});

test('nightlyScanAndQueue queues due reminders without rules sheet', () => {
  resetMockState();
  const active = getActiveSpreadsheetMock();
  const legacyRules = active.getSheetByName(SHEET_NAMES.RULES);
  if (legacyRules && !legacyRules.isSheetHidden()) legacyRules.hideSheet();

  withFixedDate('2025-12-16T12:00:00.000Z', () => nightlyScanAndQueue());

  const queue = active.getSheetByName(SHEET_NAMES.QUEUE);
  assert.ok(queue);
  assert.ok(queue.getLastRow() > 1);
  const headers = queue.getRange(1, 1, 1, queue.getLastColumn()).getValues()[0];
  const rows = queue.getRange(2, 1, queue.getLastRow() - 1, queue.getLastColumn()).getValues();
  const idxReason = headers.indexOf(QUEUE_HEADERS.REASON);
  assert.ok(rows.some((row) => row[idxReason] === QUEUE_OPTIONS.REASON.DUE_TODAY));
  assert.ok(getOperationTimestamp_('ops:last_nightly_at'));
});

test('morningDispatch sends pending queue rows and writes outbox', () => {
  resetMockState();
  const active = getActiveSpreadsheetMock();
  const queue = active.getSheetByName(SHEET_NAMES.QUEUE) || active.insertSheet(SHEET_NAMES.QUEUE);
  migrateHeadersWithAliases_(queue, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  ensureHeaders_(queue, Object.values(QUEUE_HEADERS));

  appendQueueRowByHeaders_(queue, {
    [QUEUE_HEADERS.KEY]: 'queue-1',
    [QUEUE_HEADERS.STATUS]: QUEUE_OPTIONS.STATUS.PENDING,
    [QUEUE_HEADERS.SITE_CODE]: 'TOKYO',
    [QUEUE_HEADERS.SPREADSHEET_ID]: 'mock-doc-tokyo',
    [QUEUE_HEADERS.SHEET_NAME]: 'Tasks',
    [QUEUE_HEADERS.STAFF_NAME]: '鈴木 花子',
    [QUEUE_HEADERS.STAFF_SLACK_ID]: 'U002',
    [QUEUE_HEADERS.TASK_NAME]: '週次MTG資料',
    [QUEUE_HEADERS.DEADLINE_ISO]: '2025-12-17T00:00:00.000Z',
    [QUEUE_HEADERS.REASON]: QUEUE_OPTIONS.REASON.DUE_TODAY,
    [QUEUE_HEADERS.WEBHOOK]: 'https://hooks.slack.com/services/MOCK/TOKYO',
    [QUEUE_HEADERS.DESTINATION_TYPE]: 'webhook',
    [QUEUE_HEADERS.DESTINATION_ID]: 'https://hooks.slack.com/services/MOCK/TOKYO',
    [QUEUE_HEADERS.TEMPLATE_ID]: RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER,
    [QUEUE_HEADERS.CREATED_AT]: '2025-12-16T23:00:00.000Z'
  });

  morningDispatch();

  const outbox = active.getSheetByName(SHEET_NAMES.OUTBOX);
  assert.ok(outbox);
  assert.ok(outbox.getLastRow() > 1);
  assert.ok(getSlackRequests().length >= 1);
  assert.ok(getOperationTimestamp_('ops:last_morning_dispatch_at'));
});

test('README reflects one-tab no-code model', () => {
  const readmePath = path.join(__dirname, '../../../README.md');
  const readme = fs.readFileSync(readmePath, 'utf8');

  assert.match(readme, /ノーコード設定シート/);
  assert.match(readme, /利用者向けシートは `お仕事通知` のみ/);
  assert.doesNotMatch(readme, /ダイジェスト/);
  assert.doesNotMatch(readme, /通知条件/);
});
