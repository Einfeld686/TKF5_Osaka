const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { loadGasFiles } = require('../test-helpers');
const {
  resetMockState,
  getSlackRequests,
  getActiveSpreadsheetMock,
  getMetrics,
  getMenuItems,
  getSidebars,
  getAlerts,
  getToasts,
  setSlackFetchResponses
} = require('../mock-gas');

loadGasFiles();

function withFixedDate(isoString, fn) {
  const RealDate = Date;
  class MockDate extends RealDate {
    constructor(...args) {
      if (args.length === 0) {
        super(isoString);
      } else {
        super(...args);
      }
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

function withUxProfile(profile, fn) {
  const prev = APP_CONFIG.UX_PROFILE;
  APP_CONFIG.UX_PROFILE = profile;
  try {
    return fn();
  } finally {
    APP_CONFIG.UX_PROFILE = prev;
  }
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

function buildSlackSignature_(rawBody, timestamp, secret) {
  const base = `v0:${timestamp}:${rawBody}`;
  const bytes = Utilities.computeHmacSha256Signature(base, secret);
  const hex = bytes.map((b) => {
    const v = b < 0 ? b + 256 : b;
    return (`0${v.toString(16)}`).slice(-2);
  }).join('');
  return `v0=${hex}`;
}

test('buildErrorStatus keeps compatibility and supports action hints', () => {
  assert.equal(buildErrorStatus_('URL/IDが不正です'), 'ERROR: URL/IDが不正です');
  assert.equal(
    buildErrorStatus_('URL/IDが不正です', 'URL全体またはIDを貼り直してください'),
    'ERROR: URL/IDが不正です（対処: URL全体またはIDを貼り直してください）'
  );
});

test('notifyUser does not show ERROR modal by default and shows modal only when requested', () => {
  resetMockState();

  notifyUser_('default error', 'ERROR');
  assert.equal(getAlerts().length, 0);

  notifyUser_('forced error', 'ERROR', { modal: true });
  assert.equal(getAlerts().length, 1);
});

function buildEsSubmitEvent_(sheet, rowNum) {
  const eventRange = {
    getSheet: () => sheet,
    getRow: () => rowNum
  };
  return {
    range: eventRange,
    namedValues: {
      [ES_FORM_QUESTIONS.MENTOR_NAME]: ['田中メンター'],
      [ES_FORM_QUESTIONS.SUBMITTER_NAME]: ['山田太郎'],
      [ES_FORM_QUESTIONS.COMPANY_NAME]: ['株式会社サンプル'],
      [ES_FORM_QUESTIONS.HOMEPAGE_LINK]: ['https://example.com/intern'],
      [ES_FORM_QUESTIONS.IDEAL_CANDIDATE]: ['主体性'],
      [ES_FORM_QUESTIONS.INDUSTRY]: ['IT'],
      [ES_FORM_QUESTIONS.ES_DEADLINE]: ['2025-12-20'],
      [ES_FORM_QUESTIONS.RETURN_DEADLINE]: ['2025-12-17'],
      [ES_FORM_QUESTIONS.ADDITIONAL_NOTES]: ['備考あり'],
      [ES_FORM_QUESTIONS.ES_QUESTION_1]: ['志望動機'],
      [ES_FORM_QUESTIONS.ES_ANSWER_1]: ['御社の事業に共感したため']
    }
  };
}

test('handleEdit sends Slack payload', () => {
  resetMockState();
  const rowNum = TASK_SHEET_LAYOUT.STAFF_START_ROW;
  const colNum = TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN;
  const a1 = `${String.fromCharCode(64 + colNum)}${rowNum}`;
  const e = {
    source: SpreadsheetApp.openById('mock-doc-osaka'),
    range: {
      getRow: () => rowNum,
      getColumn: () => colNum,
      getSheet: () => e.source.getSheetByName('Tasks'),
      getA1Notation: () => a1,
      getDisplayValue: () => 'TRUE',
      getValue: () => 'TRUE'
    },
    value: 'TRUE'
  };

  handleEdit(e);

  const requests = getSlackRequests();
  assert.equal(requests.length, 1);
  assert.match(requests[0].payload.text, /\[OSAKA\]/);
  assert.match(requests[0].payload.text, /日次報告/);
});

test('migrateLegacyNotifyTimingToRules creates expected rule rows', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initRulesSheet_();
  const migrated1 = migrateLegacyNotifyTimingToRules_();
  assert.equal(migrated1.added, 6); // TOKYO(both)=5 + OSAKA(immediate)=1

  const rules = ss.getSheetByName(SHEET_NAMES.RULES);
  const rows = rules.getRange(2, 1, Math.max(0, rules.getLastRow() - 1), rules.getLastColumn()).getValues();
  assert.equal(rows.length, 6);

  const migrated2 = migrateLegacyNotifyTimingToRules_();
  assert.equal(migrated2.added, 0);
});

test('validateRules marks invalid source_type as ERROR', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const rules = initRulesSheet_();
  const headers = rules.getRange(1, 1, 1, rules.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(RULE_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(RULE_HEADERS.RULE_ID)] = 'bad_rule_1';
  row[headers.indexOf(RULE_HEADERS.SITE_CODE)] = 'TOKYO';
  row[headers.indexOf(RULE_HEADERS.SOURCE_TYPE)] = 'invalid_source';
  row[headers.indexOf(RULE_HEADERS.TRIGGER_TYPE)] = RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN;
  row[headers.indexOf(RULE_HEADERS.CONDITION_TYPE)] = RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET;
  row[headers.indexOf(RULE_HEADERS.DUE_OFFSET_DAYS)] = '1';
  row[headers.indexOf(RULE_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER;
  rules.getRange(2, 1, 1, row.length).setValues([row]);

  const metricsBefore = getMetrics();
  validateRules_();
  const metricsAfter = getMetrics();

  const status = rules.getRange(2, headers.indexOf(RULE_HEADERS.STATUS) + 1).getValue();
  assert.match(String(status), /^ERROR:/);

  const deltaRulesSetValue = (metricsAfter.setValueBySheet[SHEET_NAMES.RULES] || 0) - (metricsBefore.setValueBySheet[SHEET_NAMES.RULES] || 0);
  const deltaRulesSetValues = (metricsAfter.setValuesBySheet[SHEET_NAMES.RULES] || 0) - (metricsBefore.setValuesBySheet[SHEET_NAMES.RULES] || 0);
  assert.equal(deltaRulesSetValue, 0);
  assert.ok(deltaRulesSetValues >= 1);
});

test('handleEdit prioritizes immediate rule and webhook override', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const rules = initRulesSheet_();
  const headers = rules.getRange(1, 1, 1, rules.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(RULE_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(RULE_HEADERS.RULE_ID)] = 'OSAKA__tasks_matrix__immediate_on_edit__checkbox_toggle__default';
  row[headers.indexOf(RULE_HEADERS.SITE_CODE)] = 'OSAKA';
  row[headers.indexOf(RULE_HEADERS.SOURCE_TYPE)] = RULE_OPTIONS.SOURCE_TYPE.TASKS_MATRIX;
  row[headers.indexOf(RULE_HEADERS.TRIGGER_TYPE)] = RULE_OPTIONS.TRIGGER_TYPE.IMMEDIATE_ON_EDIT;
  row[headers.indexOf(RULE_HEADERS.CONDITION_TYPE)] = RULE_OPTIONS.CONDITION_TYPE.CHECKBOX_TOGGLE;
  row[headers.indexOf(RULE_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC;
  row[headers.indexOf(RULE_HEADERS.WEBHOOK_OVERRIDE)] = 'https://hooks.slack.com/services/MOCK/RULE_OVERRIDE';
  rules.getRange(2, 1, 1, row.length).setValues([row]);

  const rowNum = TASK_SHEET_LAYOUT.STAFF_START_ROW;
  const colNum = TASK_SHEET_LAYOUT.CHECKBOX_START_COLUMN;
  const a1 = `${String.fromCharCode(64 + colNum)}${rowNum}`;
  const e = {
    source: SpreadsheetApp.openById('mock-doc-osaka'),
    range: {
      getRow: () => rowNum,
      getColumn: () => colNum,
      getSheet: () => e.source.getSheetByName('Tasks'),
      getA1Notation: () => a1,
      getDisplayValue: () => 'TRUE',
      getValue: () => 'TRUE'
    },
    value: 'TRUE'
  };

  handleEdit(e);
  const requests = getSlackRequests();
  assert.equal(requests.length, 1);
  assert.equal(requests[0].url, 'https://hooks.slack.com/services/MOCK/RULE_OVERRIDE');
});

test('nightlyScanAndQueue queues manual events when rules exist', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const rules = initRulesSheet_();
  const events = initEventsSheet_();

  const rh = rules.getRange(1, 1, 1, rules.getLastColumn()).getValues()[0];
  const rr = new Array(rh.length).fill('');
  rr[rh.indexOf(RULE_HEADERS.ENABLED)] = 'TRUE';
  rr[rh.indexOf(RULE_HEADERS.RULE_ID)] = 'OSAKA__manual_events__scheduled_scan__due_offset__0';
  rr[rh.indexOf(RULE_HEADERS.SITE_CODE)] = 'OSAKA';
  rr[rh.indexOf(RULE_HEADERS.SOURCE_TYPE)] = RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS;
  rr[rh.indexOf(RULE_HEADERS.TRIGGER_TYPE)] = RULE_OPTIONS.TRIGGER_TYPE.SCHEDULED_SCAN;
  rr[rh.indexOf(RULE_HEADERS.CONDITION_TYPE)] = RULE_OPTIONS.CONDITION_TYPE.DUE_OFFSET;
  rr[rh.indexOf(RULE_HEADERS.DUE_OFFSET_DAYS)] = '0';
  rr[rh.indexOf(RULE_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER;
  rules.getRange(2, 1, 1, rr.length).setValues([rr]);

  const eh = events.getRange(1, 1, 1, events.getLastColumn()).getValues()[0];
  const er = new Array(eh.length).fill('');
  er[eh.indexOf(EVENT_HEADERS.ENABLED)] = 'TRUE';
  er[eh.indexOf(EVENT_HEADERS.EVENT_ID)] = 'event-001';
  er[eh.indexOf(EVENT_HEADERS.SITE_CODE)] = 'OSAKA';
  er[eh.indexOf(EVENT_HEADERS.TITLE)] = '備品棚卸し';
  er[eh.indexOf(EVENT_HEADERS.OWNER_NAME)] = '鈴木 花子';
  er[eh.indexOf(EVENT_HEADERS.OWNER_SLACK_ID)] = 'U002';
  er[eh.indexOf(EVENT_HEADERS.DUE_DATE)] = '2025-12-16';
  er[eh.indexOf(EVENT_HEADERS.DETAIL_URL)] = 'http://event-detail';
  events.getRange(2, 1, 1, er.length).setValues([er]);

  const queue = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queue.getLastRow();

  withFixedDate('2025-12-15T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queue.getLastRow();
  assert.equal(afterRows, initialRows + 1);

  const qh = queue.getRange(1, 1, 1, queue.getLastColumn()).getValues()[0];
  const rowData = queue.getRange(afterRows, 1, 1, queue.getLastColumn()).getValues()[0];
  assert.equal(rowData[qh.indexOf(QUEUE_HEADERS.SOURCE_TYPE)], RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS);
  assert.equal(rowData[qh.indexOf(QUEUE_HEADERS.REASON)], QUEUE_OPTIONS.REASON.DUE_TODAY);
  assert.equal(rowData[qh.indexOf(QUEUE_HEADERS.TASK_NAME)], '備品棚卸し');
});

test('nightlyScanAndQueue adds due_today and due_in_1d reminders', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queueSheet.getLastRow();

  withFixedDate('2025-12-15T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queueSheet.getLastRow();
  assert.equal(afterRows, initialRows + 3);

  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxReason = header.indexOf(QUEUE_HEADERS.REASON);
  const rows = queueSheet.getRange(initialRows + 1, 1, afterRows - initialRows, queueSheet.getLastColumn()).getValues();
  const reasons = rows.map(r => r[idxReason]).sort();
  assert.deepEqual(reasons, [QUEUE_OPTIONS.REASON.DUE_IN_1D, QUEUE_OPTIONS.REASON.DUE_IN_1D, QUEUE_OPTIONS.REASON.DUE_TODAY]);
});

test('nightlyScanAndQueue adds due_in_7d reminders', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queueSheet.getLastRow();

  withFixedDate('2025-12-23T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queueSheet.getLastRow();
  assert.equal(afterRows, initialRows + 2);

  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxReason = header.indexOf(QUEUE_HEADERS.REASON);
  const rows = queueSheet.getRange(initialRows + 1, 1, afterRows - initialRows, queueSheet.getLastColumn()).getValues();
  const reasons = rows.map(r => r[idxReason]);
  reasons.forEach(reason => assert.equal(reason, QUEUE_OPTIONS.REASON.DUE_IN_7D));
});

test('nightlyScanAndQueue queues overdue tasks only for Saturday morning dispatch', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queueSheet.getLastRow();

  // 金曜夜スキャン -> 土曜朝配信
  withFixedDate('2025-12-19T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queueSheet.getLastRow();
  assert.equal(afterRows, initialRows + 4);

  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxReason = header.indexOf(QUEUE_HEADERS.REASON);
  const rows = queueSheet.getRange(initialRows + 1, 1, afterRows - initialRows, queueSheet.getLastColumn()).getValues();
  const reasons = rows.map(r => r[idxReason]);
  reasons.forEach(reason => assert.equal(reason, QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY));
});

test('nightlyScanAndQueue re-queues overdue tasks weekly on each Saturday window', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queueSheet.getLastRow();

  withFixedDate('2025-12-19T12:00:00', () => {
    nightlyScanAndQueue();
  });
  withFixedDate('2025-12-26T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queueSheet.getLastRow();
  assert.equal(afterRows, initialRows + 8);
});

test('nightlyScanAndQueue does not queue overdue tasks on non-Saturday dispatch', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const initialRows = queueSheet.getLastRow();

  // 木曜夜スキャン -> 金曜朝配信（超過通知は出さない）
  withFixedDate('2025-12-18T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const afterRows = queueSheet.getLastRow();
  assert.equal(afterRows, initialRows);
});

test('morningDispatch updates queue and writes outbox', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxKey = header.indexOf(QUEUE_HEADERS.KEY);
  const idxStatus = header.indexOf(QUEUE_HEADERS.STATUS);
  const idxSentAt = header.indexOf(QUEUE_HEADERS.SENT_AT);
  const idxAttemptCount = header.indexOf(QUEUE_HEADERS.ATTEMPT_COUNT);
  const targetKey = 'TOKYO|123|10|5|週次MTG資料|2025-12-17';

  morningDispatch();

  const requests = getSlackRequests();
  assert.equal(requests.length, 1);

  const data = queueSheet.getRange(2, 1, queueSheet.getLastRow() - 1, queueSheet.getLastColumn()).getValues();
  const targetRow = data.find(row => row[idxKey] === targetKey);
  assert.ok(targetRow);
  assert.equal(targetRow[idxStatus], QUEUE_OPTIONS.STATUS.SENT);
  assert.ok(targetRow[idxSentAt]);
  assert.equal(Number(targetRow[idxAttemptCount]), 1);

  const outbox = ss.getSheetByName(SHEET_NAMES.OUTBOX);
  assert.ok(outbox);
  assert.equal(outbox.getLastRow(), 2);
});

test('morningDispatch retries 429 then succeeds', () => {
  resetMockState();
  setSlackFetchResponses([
    { code: 429, body: 'rate_limited' },
    { code: 200, body: 'ok' }
  ]);
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxStatus = header.indexOf(QUEUE_HEADERS.STATUS);
  const idxAttemptCount = header.indexOf(QUEUE_HEADERS.ATTEMPT_COUNT);
  const idxLastError = header.indexOf(QUEUE_HEADERS.LAST_ERROR);
  const idxDeadLetterAt = header.indexOf(QUEUE_HEADERS.DEAD_LETTER_AT);
  const idxSentAt = header.indexOf(QUEUE_HEADERS.SENT_AT);

  morningDispatch();

  const reqs = getSlackRequests();
  assert.equal(reqs.length, 2);

  const row = queueSheet.getRange(2, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  assert.equal(row[idxStatus], QUEUE_OPTIONS.STATUS.SENT);
  assert.equal(Number(row[idxAttemptCount]), 2);
  assert.equal(String(row[idxLastError] || ''), '');
  assert.equal(String(row[idxDeadLetterAt] || ''), '');
  assert.ok(row[idxSentAt]);
});

test('morningDispatch marks FAILED on non-retryable 400', () => {
  resetMockState();
  setSlackFetchResponses([{ code: 400, body: 'invalid_payload' }]);
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxStatus = header.indexOf(QUEUE_HEADERS.STATUS);
  const idxAttemptCount = header.indexOf(QUEUE_HEADERS.ATTEMPT_COUNT);
  const idxLastError = header.indexOf(QUEUE_HEADERS.LAST_ERROR);
  const idxDeadLetterAt = header.indexOf(QUEUE_HEADERS.DEAD_LETTER_AT);

  morningDispatch();

  const reqs = getSlackRequests();
  assert.equal(reqs.length, 1);

  const row = queueSheet.getRange(2, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  assert.equal(row[idxStatus], QUEUE_OPTIONS.STATUS.FAILED);
  assert.equal(Number(row[idxAttemptCount]), 1);
  assert.match(String(row[idxLastError] || ''), /HTTP 400/);
  assert.ok(row[idxDeadLetterAt]);
});

test('morningDispatch marks DLQ when retries exhaust on 5xx', () => {
  resetMockState();
  setSlackFetchResponses([
    { code: 503, body: 'unavailable-1' },
    { code: 503, body: 'unavailable-2' },
    { code: 503, body: 'unavailable-3' }
  ]);
  const ss = getActiveSpreadsheetMock();
  const queueSheet = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const header = queueSheet.getRange(1, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  const idxStatus = header.indexOf(QUEUE_HEADERS.STATUS);
  const idxAttemptCount = header.indexOf(QUEUE_HEADERS.ATTEMPT_COUNT);
  const idxLastError = header.indexOf(QUEUE_HEADERS.LAST_ERROR);
  const idxDeadLetterAt = header.indexOf(QUEUE_HEADERS.DEAD_LETTER_AT);
  const idxSentAt = header.indexOf(QUEUE_HEADERS.SENT_AT);

  morningDispatch();

  const reqs = getSlackRequests();
  assert.equal(reqs.length, 3);

  const row = queueSheet.getRange(2, 1, 1, queueSheet.getLastColumn()).getValues()[0];
  assert.equal(row[idxStatus], QUEUE_OPTIONS.STATUS.FAILED);
  assert.equal(Number(row[idxAttemptCount]), 3);
  assert.match(String(row[idxLastError] || ''), /HTTP 503/);
  assert.ok(row[idxDeadLetterAt]);
  assert.equal(String(row[idxSentAt] || ''), '');

  const outbox = ss.getSheetByName(SHEET_NAMES.OUTBOX);
  const outboxHeader = outbox.getRange(1, 1, 1, outbox.getLastColumn()).getValues()[0];
  const outboxStatusIdx = outboxHeader.indexOf(QUEUE_HEADERS.STATUS);
  const outboxRows = outbox.getRange(2, 1, outbox.getLastRow() - 1, outbox.getLastColumn()).getValues();
  assert.ok(outboxRows.some(r => r[outboxStatusIdx] === QUEUE_OPTIONS.STATUS.FAILED));
});

test('retention cleanup runs at most once within interval', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queue = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const header = queue.getRange(1, 1, 1, queue.getLastColumn()).getValues()[0];
  const idxKey = header.indexOf(QUEUE_HEADERS.KEY);
  const idxStatus = header.indexOf(QUEUE_HEADERS.STATUS);
  const idxSentAt = header.indexOf(QUEUE_HEADERS.SENT_AT);
  const idxCreatedAt = header.indexOf(QUEUE_HEADERS.CREATED_AT);

  const row1 = new Array(header.length).fill('');
  row1[idxKey] = 'cleanup_once_row_1';
  row1[idxStatus] = QUEUE_OPTIONS.STATUS.SENT;
  row1[idxSentAt] = '2025-01-01T00:00:00.000Z';
  row1[idxCreatedAt] = '2025-01-01T00:00:00.000Z';
  queue.getRange(queue.getLastRow() + 1, 1, 1, row1.length).setValues([row1]);

  withFixedDate('2026-02-01T08:00:00', () => {
    morningDispatch();
  });

  const dataAfterFirst = queue.getRange(2, 1, Math.max(0, queue.getLastRow() - 1), queue.getLastColumn()).getValues();
  assert.equal(dataAfterFirst.some(r => r[idxKey] === 'cleanup_once_row_1'), false);

  const row2 = new Array(header.length).fill('');
  row2[idxKey] = 'cleanup_once_row_2';
  row2[idxStatus] = QUEUE_OPTIONS.STATUS.SENT;
  row2[idxSentAt] = '2025-01-01T00:00:00.000Z';
  row2[idxCreatedAt] = '2025-01-01T00:00:00.000Z';
  queue.getRange(queue.getLastRow() + 1, 1, 1, row2.length).setValues([row2]);

  withFixedDate('2026-02-01T08:10:00', () => {
    morningDispatch();
  });

  const dataAfterSecond = queue.getRange(2, 1, Math.max(0, queue.getLastRow() - 1), queue.getLastColumn()).getValues();
  assert.equal(dataAfterSecond.some(r => r[idxKey] === 'cleanup_once_row_2'), true);
});

test('syncSetupToConfig creates config rows with defaults', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const H = SETUP_HEADERS;
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(H.ENABLED)] = '';
  row[headers.indexOf(H.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-new';
  row[headers.indexOf(H.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/NEW';
  setup.getRange(dataStartRow, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const ch = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  const data = config.getRange(2, 1, config.getLastRow() - 1, config.getLastColumn()).getValues();
  const idxUrl = ch.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  const idxMode = ch.indexOf(CONFIG_HEADERS.MODE);
  const idxTiming = ch.indexOf(CONFIG_HEADERS.NOTIFY_TIMING);
  const idxSite = ch.indexOf(CONFIG_HEADERS.SITE_CODE);
  const target = data.find(r => r[idxUrl] === 'https://docs.google.com/spreadsheets/d/mock-doc-new');

  assert.ok(target);
  assert.equal(target[idxMode], CONFIG_OPTIONS.MODE.CENTRAL);
  assert.equal(target[idxTiming], CONFIG_OPTIONS.NOTIFY_TIMING.MORNING);
  assert.equal(target[idxSite], 'MOCK_DOC_NEW');

  const sh = setup.getRange(dataStartRow, 1, 1, setup.getLastColumn()).getValues()[0];
  const idxSetupSite = headers.indexOf(H.SITE_CODE);
  assert.equal(sh[idxSetupSite], 'MOCK_DOC_NEW');
});

test('syncSetupToConfig marks invalid url', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const H = SETUP_HEADERS;
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(H.SPREADSHEET_URL)] = 'https://example.com/invalid';
  row[headers.indexOf(H.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/BAD';
  setup.getRange(dataStartRow, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();

  const after = setup.getRange(dataStartRow, 1, 1, setup.getLastColumn()).getValues()[0];
  const idxStatus = headers.indexOf(H.STATUS);
  assert.match(after[idxStatus], /^ERROR: URL\/IDが不正です/);
});

test('syncSetupToConfig marks duplicate spreadsheet url', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const H = SETUP_HEADERS;
  const row = new Array(headers.length).fill('');
  const rowNum = setup.getLastRow() + 1;
  row[headers.indexOf(H.ENABLED)] = 'TRUE';
  row[headers.indexOf(H.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-tokyo';
  row[headers.indexOf(H.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/DUP';
  setup.getRange(rowNum, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();

  const status = setup.getRange(rowNum, headers.indexOf(H.STATUS) + 1).getValue();
  assert.match(String(status), /ERROR: URL重複/);

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  assert.equal(config.getLastRow(), 3);
});

test('syncSetupToConfig clears stale status for blank disabled row', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  const rowNum = Math.max(dataStartRow, setup.getLastRow() + 1);
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'FALSE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = '　　';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = '  ';
  row[headers.indexOf(SETUP_HEADERS.SITE_CODE)] = 'OLD_SITE';
  row[headers.indexOf(SETUP_HEADERS.STATUS)] = buildSkipStatus_('disabled');
  row[headers.indexOf(SETUP_HEADERS.LAST_UPDATED)] = '2026-02-07 14:16:12';
  setup.getRange(rowNum, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();

  const after = setup.getRange(rowNum, 1, 1, setup.getLastColumn()).getValues()[0];
  assert.equal(after[headers.indexOf(SETUP_HEADERS.SITE_CODE)], '');
  assert.equal(after[headers.indexOf(SETUP_HEADERS.STATUS)], '');
  assert.equal(after[headers.indexOf(SETUP_HEADERS.LAST_UPDATED)], '');
});

test('initSetupSheet applies protection for auto columns', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  initSetupSheet_();

  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const targetCols = [SETUP_HEADERS.SITE_CODE, SETUP_HEADERS.STATUS, SETUP_HEADERS.LAST_UPDATED].map(h => headers.indexOf(h) + 1);
  const protectedCols = setup.protections.map(p => p.col);

  targetCols.forEach(col => {
    assert.ok(protectedCols.includes(col));
  });
});

test('syncSetupToConfig applies row error formatting', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const H = SETUP_HEADERS;
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  const rowNum = Math.max(dataStartRow, setup.getLastRow() + 1);
  row[headers.indexOf(H.ENABLED)] = 'TRUE';
  row[headers.indexOf(H.SPREADSHEET_URL)] = 'https://example.com/invalid';
  row[headers.indexOf(H.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/BAD';
  setup.getRange(rowNum, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();

  const statusCol = headers.indexOf(H.STATUS) + 1;
  assert.equal(setup.backgrounds[`${rowNum}:1`], '#FDECEA');
  assert.equal(setup.fontColors[`${rowNum}:${statusCol}`], '#B3261E');
});

test('initSetupSheet migrates legacy english headers to japanese', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const legacyName = (LEGACY_SETUP_SHEET_NAMES && LEGACY_SETUP_SHEET_NAMES[0]) || 'Setup';
  const setup = ss.insertSheet(legacyName);

  setup.data = [[
    'enabled',
    'spreadsheet_url',
    'slack_webhook',
    'site_code',
    'status',
    'last_updated'
  ], [
    'TRUE',
    'https://docs.google.com/spreadsheets/d/mock-doc-migrate',
    'https://hooks.slack.com/services/MOCK/MIGRATE',
    '',
    '',
    ''
  ]];

  initSetupSheet_();

  assert.ok(ss.getSheetByName(SHEET_NAMES.SETUP));

  const headers = setup.getRange(1, 1, 1, Object.values(SETUP_HEADERS).length).getValues()[0];
  assert.deepEqual(headers, Object.values(SETUP_HEADERS));
  const row = setup.getRange(setupDataStartRow(), 1, 1, headers.length).getValues()[0];
  assert.equal(row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)], 'https://docs.google.com/spreadsheets/d/mock-doc-migrate');
  assert.equal(row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)], 'https://hooks.slack.com/services/MOCK/MIGRATE');
});

test('initSetupSheet migrates legacy guide row and moves data start to row2', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = ss.insertSheet(SHEET_NAMES.SETUP);
  const headers = Object.values(SETUP_HEADERS);
  const guideTexts = headers.map((h) => {
    if (h === SETUP_HEADERS.STATUS) return 'ガイド行（入力不要）';
    return '';
  });

  setup.getRange(1, 1, 1, headers.length).setValues([headers]);
  setup.getRange(2, 1, 3, headers.length).setValues([
    guideTexts,
    ['TRUE', 'https://docs.google.com/spreadsheets/d/mock-doc-shift-1', 'https://hooks.slack.com/services/MOCK/SHIFT1', '', '', ''],
    ['TRUE', 'https://docs.google.com/spreadsheets/d/mock-doc-shift-2', 'https://hooks.slack.com/services/MOCK/SHIFT2', '', '', '']
  ]);

  initSetupSheet_();

  const dataStartRow = setupDataStartRow();
  assert.equal(dataStartRow, 2);
  const topRow = setup.getRange(dataStartRow, 1, 1, headers.length).getValues()[0];
  assert.notEqual(String(topRow[headers.indexOf(SETUP_HEADERS.STATUS)] || ''), SETUP_UI.GUIDE_MARKER);

  const firstData = setup.getRange(dataStartRow, 1, 1, headers.length).getValues()[0];
  const secondData = setup.getRange(dataStartRow + 1, 1, 1, headers.length).getValues()[0];
  assert.equal(firstData[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)], 'https://docs.google.com/spreadsheets/d/mock-doc-shift-1');
  assert.equal(secondData[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)], 'https://docs.google.com/spreadsheets/d/mock-doc-shift-2');
});

test('syncSetupToConfig skips unchanged config writes on second run', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  initSetupSheet_();

  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-unchanged';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/UNCHANGED';
  setup.getRange(dataStartRow, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();
  const first = getMetrics();
  const firstConfigSetValues = first.setValuesBySheet[SHEET_NAMES.CONFIG] || 0;
  const firstOpenById = first.openById;

  syncSetupToConfig_();
  const second = getMetrics();
  const secondConfigSetValues = second.setValuesBySheet[SHEET_NAMES.CONFIG] || 0;
  const secondOpenById = second.openById;

  assert.equal(secondConfigSetValues, firstConfigSetValues);
  assert.equal(secondOpenById, firstOpenById);
});

test('syncSetupToConfig resolves site_code from cache when config site_code is blank', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  initSetupSheet_();

  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const dataStartRow = setupDataStartRow();
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-cache';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/CACHE';
  setup.getRange(dataStartRow, 1, 1, row.length).setValues([row]);

  syncSetupToConfig_();
  const first = getMetrics();

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const ch = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  const idxUrl = ch.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  const idxSite = ch.indexOf(CONFIG_HEADERS.SITE_CODE);
  const rows = config.getRange(2, 1, config.getLastRow() - 1, config.getLastColumn()).getValues();
  const rowIndex = rows.findIndex(r => r[idxUrl] === 'https://docs.google.com/spreadsheets/d/mock-doc-cache');
  assert.ok(rowIndex >= 0);
  const targetRowNum = rowIndex + 2;
  config.getRange(targetRowNum, idxSite + 1).setValue('');

  syncSetupToConfig_();
  const second = getMetrics();
  assert.equal(second.openById, first.openById);

  const refreshed = config.getRange(targetRowNum, 1, 1, config.getLastColumn()).getValues()[0];
  assert.equal(refreshed[idxSite], 'MOCK_DOC_CACHE');
});

test('onOpen shows operator tabs and hides system tabs', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  initConfigSheet();
  initRulesSheet_();
  initEventsSheet_();
  if (!ss.getSheetByName(SHEET_NAMES.QUEUE)) ss.insertSheet(SHEET_NAMES.QUEUE);
  if (!ss.getSheetByName(SHEET_NAMES.OUTBOX)) ss.insertSheet(SHEET_NAMES.OUTBOX);

  onOpen();

  assert.equal(ss.getSheetByName(SHEET_NAMES.SETUP).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.CONFIG).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.RULES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.EVENTS).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CONFIG).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CASES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.QUEUE).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.OUTBOX).isSheetHidden(), true);
});

test('setupCentral_ keeps only work-notify and ES tabs visible', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  setupCentral_();

  assert.equal(getUiViewMode_(), UI_VIEW_MODE.ADVANCED);
  assert.equal(ss.getSheetByName(SHEET_NAMES.SETUP).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.CONFIG).isSheetHidden(), true);
  assert.ok(ss.getSheetByName(SHEET_NAMES.RULES));
  assert.ok(ss.getSheetByName(SHEET_NAMES.EVENTS));
  assert.equal(ss.getSheetByName(SHEET_NAMES.RULES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.EVENTS).isSheetHidden(), true);
  assert.ok(ss.getSheetByName(SHEET_NAMES.PREFERENCES));
  assert.ok(ss.getSheetByName(SHEET_NAMES.TEMPLATES));
  assert.ok(ss.getSheetByName(SHEET_NAMES.TASK_ATTRIBUTES));
  assert.ok(ss.getSheetByName(SHEET_NAMES.ESCALATION));
  assert.ok(ss.getSheetByName(SHEET_NAMES.METRICS));
  assert.ok(ss.getSheetByName(SHEET_NAMES.RUN_LOG));
  assert.equal(ss.getSheetByName(SHEET_NAMES.PREFERENCES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.TEMPLATES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.TASK_ATTRIBUTES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ESCALATION).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.METRICS).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.RUN_LOG).isSheetHidden(), true);
  assert.ok(ss.getSheetByName(SHEET_NAMES.ES_CONFIG));
  assert.ok(ss.getSheetByName(SHEET_NAMES.ES_CASES));
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CONFIG).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CASES).isSheetHidden(), true);
});

test('setupCentral_ performs strict validation and keeps full clock triggers', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const rows = [];
  for (let i = 0; i < 10; i++) {
    const row = new Array(headers.length).fill('');
    row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
    row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = `https://docs.google.com/spreadsheets/d/mock-doc-core-${i + 1}`;
    row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = `https://hooks.slack.com/services/MOCK/CORE/${i + 1}`;
    rows.push(row);
  }
  setup.getRange(setupDataStartRow(), 1, rows.length, headers.length).setValues(rows);

  setupCentral_();

  const metrics = getMetrics();
  assert.ok(metrics.openById >= rows.length);

  const handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const ch = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  const idxSite = ch.indexOf(CONFIG_HEADERS.SITE_CODE);
  const idxUrl = ch.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  const values = config.getRange(2, 1, Math.max(0, config.getLastRow() - 1), config.getLastColumn()).getValues();
  const target = values.find((r) => String(r[idxUrl] || '').indexOf('mock-doc-core-') >= 0);
  assert.ok(target);
  assert.ok(String(target[idxSite] || '').length > 0);
});

test('runPostSyncTasks_ keeps FULL clock profile after setupCentral_', () => {
  resetMockState();
  setupCentral_();

  let handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);

  runPostSyncTasks_();
  handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
});

test('onOpen creates a single simple menu entry', () => {
  resetMockState();
  onOpen();
  const menus = getMenuItems();
  assert.equal(menus.length, 1);
  assert.equal(menus[0].menu, 'かんたん設定');
  assert.equal(menus[0].label, '設定アシスタントを開く');
});

test('onOpen does not expose admin menus', () => {
  resetMockState();
  onOpen();
  const adminItems = getMenuItems().filter((m) => String(m.menu || '').indexOf('管理者') >= 0);
  assert.equal(adminItems.length, 0);
});

test('setupTimeTriggers_ creates nightly/morning/watchdog clock triggers', () => {
  resetMockState();
  setupTimeTriggers_();
  const handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
});

test('watchdogRepairTriggers_ recreates missing managed clock triggers', () => {
  resetMockState();
  setupTimeTriggers_();
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK && t.getHandlerFunction() === 'morningDispatch')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  const beforeHandlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction());
  assert.equal(beforeHandlers.includes('morningDispatch'), false);

  const result = watchdogRepairTriggers_();
  assert.equal(result.ok, true);

  const afterHandlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(afterHandlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
});

test('watchdogRepairTriggers_ keeps FULL trigger profile', () => {
  resetMockState();
  setupCentral_();

  ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK && t.getHandlerFunction() === 'morningDispatch')
    .forEach((t) => ScriptApp.deleteTrigger(t));

  const result = watchdogRepairTriggers_();
  assert.equal(result.ok, true);

  const handlers = ScriptApp.getProjectTriggers()
    .filter((t) => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map((t) => t.getHandlerFunction())
    .sort();
  assert.deepEqual(handlers, ['dispatchDigestEvening_', 'dispatchDigestMorning_', 'morningDispatch', 'nightlyScanAndQueue', 'watchdogRepairTriggers_']);
});

test('setAdvancedViewMode keeps internal sheets hidden and operator sheets visible', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CASES), null);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CONFIG), null);

  withUxProfile(UX_PROFILE.FULL, () => {
    setAdvancedViewMode_();
  });

  const esCases = ss.getSheetByName(SHEET_NAMES.ES_CASES);
  const esConfig = ss.getSheetByName(SHEET_NAMES.ES_CONFIG);
  assert.ok(esCases);
  assert.ok(esConfig);
  assert.equal(esCases.isSheetHidden(), true);
  assert.equal(esConfig.isSheetHidden(), false);
});

test('README reflects operator-facing tabs and hidden system tabs', () => {
  const readmePath = path.join(__dirname, '../../../README.md');
  const readme = fs.readFileSync(readmePath, 'utf8');
  assert.match(readme, /最短3手順/);
  assert.match(readme, /運用者が設定するタブのみ表示する UX（FULL）/);
  assert.match(readme, /通知キュー/);
  assert.match(readme, /UX_PROFILE/);
});

test('runOpsHealthCheck returns WARN when stale pending exists', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const queue = ss.getSheetByName(SHEET_NAMES.QUEUE);
  appendQueueRowByHeaders_(queue, {
    [QUEUE_HEADERS.KEY]: 'stale_pending_case',
    [QUEUE_HEADERS.STATUS]: QUEUE_OPTIONS.STATUS.PENDING,
    [QUEUE_HEADERS.CREATED_AT]: '2025-01-01T00:00:00.000Z'
  });

  const result = withFixedDate('2026-02-01T09:00:00', () => runOpsHealthCheck_());
  assert.equal(result.ok, false);
  assert.ok(result.stalePendingCount >= 1);
});

test('quickSetupFlow stops on setup errors and focuses first error row', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/NO_URL';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  const result = quickSetupFlow_();
  assert.equal(result.ok, false);
  assert.equal(result.rowNum, setupDataStartRow());

  const activeRange = ss.getActiveRange();
  assert.ok(activeRange);
  assert.equal(activeRange.getRow(), setupDataStartRow());
  assert.equal(activeRange.getColumn(), headers.indexOf(SETUP_HEADERS.STATUS) + 1);
});

test('jumpToFirstSetupError_ focuses first ERROR row from menu helper', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://example.com/invalid-url';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/INVALID';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  syncSetupToConfig_({ applyUxOnSync: false });
  const result = jumpToFirstSetupError_();
  assert.equal(result.ok, true);
  assert.equal(result.rowNum, setupDataStartRow());

  const activeRange = ss.getActiveRange();
  assert.ok(activeRange);
  assert.equal(activeRange.getRow(), setupDataStartRow());
  assert.equal(activeRange.getColumn(), headers.indexOf(SETUP_HEADERS.STATUS) + 1);
});

test('jumpToFirstSetupMissingRequired_ focuses first missing required cell', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/NO_URL';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  const result = jumpToFirstSetupMissingRequired_();
  assert.equal(result.ok, true);
  assert.equal(result.rowNum, setupDataStartRow());
  assert.equal(result.header, SETUP_HEADERS.SPREADSHEET_URL);

  const activeRange = ss.getActiveRange();
  assert.ok(activeRange);
  assert.equal(activeRange.getRow(), setupDataStartRow());
  assert.equal(activeRange.getColumn(), headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL) + 1);
});

test('showSetupStatusSummary_ opens alert and includes error/missing counters', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/NO_URL';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  syncSetupToConfig_({ applyUxOnSync: false });
  const before = getAlerts().length;
  const result = showSetupStatusSummary_();
  const after = getAlerts().length;

  assert.equal(result.ok, true);
  assert.equal(after, before + 1);
  const latest = getAlerts()[getAlerts().length - 1] || '';
  assert.ok(String(latest).indexOf('設定サマリー') >= 0);
  assert.ok(String(latest).indexOf('要修正: 1') >= 0);
  assert.ok(String(latest).indexOf('入力不足: 1') >= 0);
});

test('openSetupAssistant_ opens setup_assistant sidebar file', () => {
  resetMockState();
  const before = getSidebars().length;
  const result = openSetupAssistant_();
  const after = getSidebars().length;
  const sidebars = getSidebars();
  const latest = sidebars[sidebars.length - 1] || {};

  assert.equal(result.ok, true);
  assert.equal(after, before + 1);
  assert.equal(latest.title, '設定アシスタント');
  assert.equal(latest.filename, 'setup_assistant');
});

test('getSetupAssistantState_ returns entries and summary', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/NO_URL';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);
  syncSetupToConfig_({ applyUxOnSync: false });

  const state = getSetupAssistantState_();
  assert.equal(state.ok, true);
  assert.ok(state.summary);
  assert.equal(state.summary.errorRows, 1);
  assert.ok(Array.isArray(state.entries));
  assert.ok(state.entries.length >= 1);
  assert.equal(state.entries[0].rowNum, setupDataStartRow());
});

test('runSetupAssistantDryRun_ detects required/format/duplicate errors', () => {
  resetMockState();
  const baseRow = setupDataStartRow();
  const result = runSetupAssistantDryRun_([
    {
      rowNum: baseRow,
      enabled: true,
      spreadsheetUrl: '',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/NO_URL'
    },
    {
      rowNum: baseRow + 1,
      enabled: true,
      spreadsheetUrl: 'https://example.com/invalid',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/INVALID'
    },
    {
      rowNum: baseRow + 2,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-dup',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/DUP_A'
    },
    {
      rowNum: baseRow + 3,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-dup',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/DUP_B'
    }
  ]);

  assert.equal(result.ok, false);
  assert.equal(result.firstErrorRow, baseRow);
  assert.ok(result.rowResults.some((row) => String(row.cause || '').indexOf('URL重複') >= 0));
  assert.ok(result.rowResults.some((row) => String(row.cause || '').indexOf('URL/IDが不正') >= 0));
});

test('runSetupAssistantConnectivityTest_ returns row error when webhook fails', () => {
  resetMockState();
  setSlackFetchResponses([{ code: 500, body: 'server error' }]);
  const baseRow = setupDataStartRow();
  const result = runSetupAssistantConnectivityTest_([
    {
      rowNum: baseRow,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-connect',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/FAIL'
    }
  ]);

  assert.equal(result.ok, false);
  assert.equal(result.firstErrorRow, baseRow);
  assert.ok(String(result.rowResults[0].cause || '').indexOf('Webhook接続に失敗') >= 0);
});

test('runSetupAssistantApply_ writes setup and syncs config', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const baseRow = setupDataStartRow();

  const result = runSetupAssistantApply_([
    {
      rowNum: baseRow,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-assistant',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/ASSISTANT'
    }
  ]);
  assert.equal(result.ok, true);

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const headers = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  const urlCol = headers.indexOf(CONFIG_HEADERS.SPREADSHEET_URL) + 1;
  const values = config.getRange(2, urlCol, Math.max(0, config.getLastRow() - 1), 1).getValues().map((r) => r[0]);
  assert.ok(values.includes('https://docs.google.com/spreadsheets/d/mock-doc-assistant'));
});

test('getSetupUxSnapshot_ includes URL_FORMAT fix template for invalid URL errors', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://example.com/invalid-url';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/INVALID';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);
  syncSetupToConfig_({ applyUxOnSync: false });

  const snapshot = getSetupUxSnapshot_();
  const issue = snapshot.issues.find((x) => x.suggestionType === 'URL_FORMAT');
  assert.ok(issue);
  assert.ok(String(issue.suggestionTemplate || '').indexOf('URL全体またはスプレッドシートID') >= 0);
});

test('getSetupUxSnapshot_ includes URL_DUPLICATE fix template for duplicate URL errors', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row1 = new Array(headers.length).fill('');
  row1[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row1[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-dup';
  row1[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/DUP1';
  const row2 = row1.slice();
  row2[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/DUP2';
  setup.getRange(setupDataStartRow(), 1, 2, row1.length).setValues([row1, row2]);
  syncSetupToConfig_({ applyUxOnSync: false });

  const snapshot = getSetupUxSnapshot_();
  const issue = snapshot.issues.find((x) => x.suggestionType === 'URL_DUPLICATE');
  assert.ok(issue);
  assert.ok(String(issue.suggestionTemplate || '').indexOf('重複') >= 0);
});

test('setup assistant dry-run exposes row-level fix guidance', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://example.com/invalid-url';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/INVALID';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  const state = getSetupAssistantState_();
  const dryRun = runSetupAssistantDryRun_(state.entries);
  const errorRow = (dryRun.rowResults || []).find((r) => !r.ok);
  assert.equal(dryRun.ok, false);
  assert.ok(errorRow);
  assert.ok(String(errorRow.cause || '').indexOf('URL/IDが不正') >= 0);
  assert.ok(String(errorRow.action || '').indexOf('貼り直してください') >= 0);
  assert.equal(errorRow.suggestionType, 'URL_FORMAT');
  assert.ok(String(errorRow.suggestionTemplate || '').indexOf('URL全体またはスプレッドシートID') >= 0);
});

test('setup assistant dry-run classifies duplicate/missing rows and provides templates', () => {
  resetMockState();
  const baseRow = setupDataStartRow();
  const result = runSetupAssistantDryRun_([
    {
      rowNum: baseRow,
      enabled: true,
      spreadsheetUrl: '',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/MISS_URL'
    },
    {
      rowNum: baseRow + 1,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-dup-2',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/DUP_1'
    },
    {
      rowNum: baseRow + 2,
      enabled: true,
      spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/mock-doc-dup-2',
      slackWebhook: 'https://hooks.slack.com/services/MOCK/DUP_2'
    }
  ]);

  const missing = (result.rowResults || []).find((r) => r.suggestionType === 'MISSING_URL');
  const duplicate = (result.rowResults || []).find((r) => r.suggestionType === 'URL_DUPLICATE');
  assert.ok(missing);
  assert.ok(duplicate);
  assert.ok(String(missing.suggestionTemplate || '').indexOf('URLまたはIDを入力') >= 0);
  assert.ok(String(duplicate.suggestionTemplate || '').indexOf('重複') >= 0);
});

test('showSetupInputHelp_ opens alert dialog', () => {
  resetMockState();
  const alertsBefore = getAlerts().length;
  const result = showSetupInputHelp_();
  const alertsAfter = getAlerts().length;

  assert.equal(result.ok, true);
  assert.equal(alertsAfter, alertsBefore + 1);
});

test('syncSetupAndTriggers keeps only feature tabs visible', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();

  initSetupSheet_();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-visibility';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/VISIBLE';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  syncSetupAndTriggers_();

  assert.equal(ss.getSheetByName(SHEET_NAMES.SETUP).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.CONFIG).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.RULES).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.EVENTS).isSheetHidden(), true);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CONFIG).isSheetHidden(), false);
});

test('nightlyScanAndQueue batches queue writes', () => {
  resetMockState();
  const metricsBefore = getMetrics();
  withFixedDate('2025-12-15T12:00:00', () => {
    nightlyScanAndQueue();
  });
  const metricsAfter = getMetrics();
  const deltaQueueSetValues = (metricsAfter.setValuesBySheet[SHEET_NAMES.QUEUE] || 0) - (metricsBefore.setValuesBySheet[SHEET_NAMES.QUEUE] || 0);
  assert.ok(deltaQueueSetValues <= 2);
});

test('morningDispatch batches queue status updates', () => {
  resetMockState();
  const metricsBefore = getMetrics();
  morningDispatch();
  const metricsAfter = getMetrics();

  const deltaQueueSetValue = (metricsAfter.setValueBySheet[SHEET_NAMES.QUEUE] || 0) - (metricsBefore.setValueBySheet[SHEET_NAMES.QUEUE] || 0);
  const deltaQueueSetValues = (metricsAfter.setValuesBySheet[SHEET_NAMES.QUEUE] || 0) - (metricsBefore.setValuesBySheet[SHEET_NAMES.QUEUE] || 0);
  assert.equal(deltaQueueSetValue, 0);
  assert.ok(deltaQueueSetValues >= 1);
});

test('validateConfig batches status writes', () => {
  resetMockState();
  const metricsBefore = getMetrics();
  validateConfig_();
  const metricsAfter = getMetrics();

  const deltaConfigSetValue = (metricsAfter.setValueBySheet[SHEET_NAMES.CONFIG] || 0) - (metricsBefore.setValueBySheet[SHEET_NAMES.CONFIG] || 0);
  const deltaConfigSetValues = (metricsAfter.setValuesBySheet[SHEET_NAMES.CONFIG] || 0) - (metricsBefore.setValuesBySheet[SHEET_NAMES.CONFIG] || 0);
  assert.equal(deltaConfigSetValue, 0);
  assert.ok(deltaConfigSetValues >= 1);
});

test('syncSetupToConfig shows progress toast for large setup rows', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const rows = [];
  for (let i = 0; i < 55; i++) {
    const row = new Array(headers.length).fill('');
    row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
    row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = `https://hooks.slack.com/services/MOCK/PROGRESS/${i}`;
    rows.push(row);
  }
  setup.getRange(setupDataStartRow(), 1, rows.length, headers.length).setValues(rows);

  syncSetupToConfig_();

  const progressToasts = getToasts().filter((t) => String(t.message || '').indexOf('設定反映中...') === 0);
  assert.ok(progressToasts.length >= 1);
});

test('syncSetupToConfig with DEFER skips openById and returns deterministic site code', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = 'https://docs.google.com/spreadsheets/d/mock-doc-defer-001';
  row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = 'https://hooks.slack.com/services/MOCK/DEFER/001';
  setup.getRange(setupDataStartRow(), 1, 1, row.length).setValues([row]);

  const result = syncSetupToConfig_({ siteCodeResolution: 'DEFER' });
  const metrics = getMetrics();
  assert.equal(result.siteCodeResolution, 'DEFER');
  assert.equal(metrics.openById, 0);

  const config = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const ch = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  const idxUrl = ch.indexOf(CONFIG_HEADERS.SPREADSHEET_URL);
  const idxSite = ch.indexOf(CONFIG_HEADERS.SITE_CODE);
  const values = config.getRange(2, 1, Math.max(0, config.getLastRow() - 1), config.getLastColumn()).getValues();
  const target = values.find((r) => r[idxUrl] === 'https://docs.google.com/spreadsheets/d/mock-doc-defer-001');
  assert.ok(target);
  assert.match(String(target[idxSite] || ''), /^SITE-/);
});

test('syncSetupToConfig ignores trailing setup buffer rows when reporting progress', () => {
  resetMockState();
  const setup = initSetupSheet_();
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  setup.data = [headers.slice()];

  const rows = [];
  for (let i = 0; i < 10; i++) {
    const row = new Array(headers.length).fill('');
    row[headers.indexOf(SETUP_HEADERS.ENABLED)] = 'TRUE';
    row[headers.indexOf(SETUP_HEADERS.SPREADSHEET_URL)] = `https://docs.google.com/spreadsheets/d/mock-doc-trim-${i + 1}`;
    row[headers.indexOf(SETUP_HEADERS.SLACK_WEBHOOK)] = `https://hooks.slack.com/services/MOCK/TRIM/${i + 1}`;
    rows.push(row);
  }
  setup.getRange(setupDataStartRow(), 1, rows.length, headers.length).setValues(rows);

  syncSetupToConfig_({ siteCodeResolution: 'DEFER' });
  const progressToasts = getToasts().filter((t) => String(t.message || '').indexOf('設定反映中...') === 0);
  assert.equal(progressToasts.length, 0);
});

test('setupCentral_ keeps existing advanced sheets data (no destructive delete)', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esConfig = ss.insertSheet(SHEET_NAMES.ES_CONFIG);
  esConfig.getRange(1, 1, 1, 2).setValues([['k', 'v']]);
  esConfig.getRange(2, 1, 1, 2).setValues([['enabled', 'TRUE']]);

  setupCentral_();

  const target = ss.getSheetByName(SHEET_NAMES.ES_CONFIG);
  assert.ok(target);
  const row = target.getRange(2, 1, 1, 2).getValues()[0];
  assert.equal(row[0], 'enabled');
  assert.equal(row[1], 'TRUE');
});

test('initEsConfigSheet and initEsCasesSheet initialize expected headers and visibility', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfg = initEsConfigSheet_();
  const esCases = initEsCasesSheet_();

  const cfgHeaders = esCfg.getRange(1, 1, 1, esCfg.getLastColumn()).getValues()[0];
  const caseHeaders = esCases.getRange(1, 1, 1, esCases.getLastColumn()).getValues()[0];
  assert.deepEqual(cfgHeaders, Object.values(ES_CONFIG_HEADERS));
  assert.deepEqual(caseHeaders, Object.values(ES_CASE_HEADERS));

  const defaultRow = esCfg.getRange(2, 1, 1, cfgHeaders.length).getValues()[0];
  assert.equal(defaultRow[cfgHeaders.indexOf(ES_CONFIG_HEADERS.ENABLED)], 'TRUE');
  assert.equal(String(defaultRow[cfgHeaders.indexOf(ES_CONFIG_HEADERS.DOC_LINK_COLUMN_INDEX)]), '3');
  assert.equal(defaultRow[cfgHeaders.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)], ES_FORM_QUESTIONS.RETURN_DEADLINE);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CONFIG).isSheetHidden(), false);
  assert.equal(ss.getSheetByName(SHEET_NAMES.ES_CASES).isSheetHidden(), true);
});

test('loadEsConfig normalizes parent folder URL input', () => {
  resetMockState();
  const esCfgSheet = initEsConfigSheet_();
  const headers = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[headers.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[headers.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'https://drive.google.com/drive/folders/folder-es-parent?usp=sharing';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const cfg = loadEsConfig_();
  assert.equal(cfg.parentFolderId, 'folder-es-parent');
});

test('onEsFormSubmit sets ERROR when parent folder input is invalid', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'https://example.com/not-drive-folder';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);

  onEsFormSubmit_(buildEsSubmitEvent_(response, 2));

  assert.equal(String(response.getRange(2, 3).getValue() || ''), 'ドキュメント生成エラー');
  const status = String(esCfgSheet.getRange(2, ch.indexOf(ES_CONFIG_HEADERS.STATUS) + 1).getValue() || '');
  assert.match(status, /^ERROR: ES設定: 親フォルダID\/URL不正/);
});

test('loadEsConfig auto-resolves siteCode when exactly one enabled site exists', () => {
  resetMockState();
  const config = initConfigSheet();
  const configHeaders = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  config.getRange(3, configHeaders.indexOf(CONFIG_HEADERS.ENABLED) + 1).setValue('FALSE');

  const esCfgSheet = initEsConfigSheet_();
  const headers = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(headers.length).fill('');
  row[headers.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = '';
  row[headers.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[headers.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const cfg = loadEsConfig_();
  assert.equal(cfg.siteCode, 'TOKYO');
  assert.equal(cfg.siteCodeResolution, 'single');
});

test('onEsFormSubmit uses auto-resolved siteCode when ES設定の拠点ID is blank', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const config = initConfigSheet();
  const configHeaders = config.getRange(1, 1, 1, config.getLastColumn()).getValues()[0];
  config.getRange(3, configHeaders.indexOf(CONFIG_HEADERS.ENABLED) + 1).setValue('FALSE');

  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();
  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = '';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);
  onEsFormSubmit_(buildEsSubmitEvent_(response, 2));

  const events = ss.getSheetByName(SHEET_NAMES.EVENTS);
  const eventHeaders = events.getRange(1, 1, 1, events.getLastColumn()).getValues()[0];
  const eventRows = events.getRange(2, 1, Math.max(0, events.getLastRow() - 1), events.getLastColumn()).getValues();
  assert.equal(eventRows[0][eventHeaders.indexOf(EVENT_HEADERS.SITE_CODE)], 'TOKYO');
});

test('syncEsFormSubmitTrigger writes ERROR and disables when siteCode is unresolved with multiple enabled sites', () => {
  resetMockState();
  const esCfg = initEsConfigSheet_();
  const headers = esCfg.getRange(1, 1, 1, esCfg.getLastColumn()).getValues()[0];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = '';
  row[headers.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[headers.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  esCfg.getRange(2, 1, 1, row.length).setValues([row]);

  const result = syncEsFormSubmitTrigger_();
  assert.equal(result.enabled, false);
  assert.match(String(result.reason || ''), /有効拠点が複数あるため自動判定不可/);

  const status = String(esCfg.getRange(2, headers.indexOf(ES_CONFIG_HEADERS.STATUS) + 1).getValue() || '');
  assert.match(status, /^ERROR: ES設定: 拠点ID未入力（有効拠点が複数あるため自動判定不可）/);
  const formSubmitTriggers = ScriptApp.getProjectTriggers().filter(t => t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT);
  assert.equal(formSubmitTriggers.length, 0);
});

test('onEsFormSubmit accepts empty return deadline question by falling back to default question', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[ch.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = '';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);

  onEsFormSubmit_(buildEsSubmitEvent_(response, 2));
  assert.match(String(response.getRange(2, 3).getValue() || ''), /^https:\/\/docs\.google\.com\/document\/d\/doc-\d+\/edit$/);
});

test('onEsFormSubmit resolves return deadline from fallback candidate question', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[ch.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = '返却希望日時（旧フォーム）';
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);

  const event = buildEsSubmitEvent_(response, 2);
  event.namedValues[ES_FORM_QUESTIONS.RETURN_DEADLINE] = ['not-a-date'];
  event.namedValues['返却希望日付を記入してください'] = ['2025-12-18'];
  onEsFormSubmit_(event);

  const cases = ss.getSheetByName(SHEET_NAMES.ES_CASES);
  const headers = cases.getRange(1, 1, 1, cases.getLastColumn()).getValues()[0];
  const rows = cases.getRange(2, 1, Math.max(0, cases.getLastRow() - 1), cases.getLastColumn()).getValues();
  const caseId = `${response.getSheetId()}:2`;
  const caseRow = rows.find(r => String(r[headers.indexOf(ES_CASE_HEADERS.CASE_ID)] || '') === caseId);
  assert.ok(caseRow);
  const expectedYmd = formatYmd_(normalizeDate_('2025-12-18'), APP_CONFIG.TIMEZONE);
  assert.equal(caseRow[headers.indexOf(ES_CASE_HEADERS.RETURN_DEADLINE)], expectedYmd);
});

test('onEsFormSubmit creates document, upserts case/event, and is idempotent by case_id', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[ch.indexOf(ES_CONFIG_HEADERS.DOC_LINK_COLUMN_INDEX)] = '3';
  row[ch.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = ES_FORM_QUESTIONS.RETURN_DEADLINE;
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);
  const e = buildEsSubmitEvent_(response, 2);

  onEsFormSubmit_(e);
  const firstDocUrl = response.getRange(2, 3).getValue();
  assert.match(String(firstDocUrl), /^https:\/\/docs\.google\.com\/document\/d\/doc-\d+\/edit$/);

  const cases = ss.getSheetByName(SHEET_NAMES.ES_CASES);
  const caseHeaders = cases.getRange(1, 1, 1, cases.getLastColumn()).getValues()[0];
  const caseRows = cases.getRange(2, 1, Math.max(0, cases.getLastRow() - 1), cases.getLastColumn()).getValues();
  const caseId = `${response.getSheetId()}:2`;
  const caseRow = caseRows.find(r => String(r[caseHeaders.indexOf(ES_CASE_HEADERS.CASE_ID)] || '') === caseId);
  assert.ok(caseRow);
  assert.equal(String(caseRow[caseHeaders.indexOf(ES_CASE_HEADERS.SUBMISSION_COUNT)]), '1');

  const events = ss.getSheetByName(SHEET_NAMES.EVENTS);
  const eventHeaders = events.getRange(1, 1, 1, events.getLastColumn()).getValues()[0];
  const eventRows = events.getRange(2, 1, Math.max(0, events.getLastRow() - 1), events.getLastColumn()).getValues();
  const targetEventId = `ES_${caseId}`;
  const eventRow = eventRows.find(r => String(r[eventHeaders.indexOf(EVENT_HEADERS.EVENT_ID)] || '') === targetEventId);
  assert.ok(eventRow);
  assert.equal(eventRow[eventHeaders.indexOf(EVENT_HEADERS.SITE_CODE)], 'TOKYO');

  onEsFormSubmit_(e);
  const secondDocUrl = response.getRange(2, 3).getValue();
  assert.equal(secondDocUrl, firstDocUrl);

  const caseRowsAfter = cases.getRange(2, 1, Math.max(0, cases.getLastRow() - 1), cases.getLastColumn()).getValues();
  const eventRowsAfter = events.getRange(2, 1, Math.max(0, events.getLastRow() - 1), events.getLastColumn()).getValues();
  assert.equal(caseRowsAfter.filter(r => String(r[caseHeaders.indexOf(ES_CASE_HEADERS.CASE_ID)] || '') === caseId).length, 1);
  assert.equal(eventRowsAfter.filter(r => String(r[eventHeaders.indexOf(EVENT_HEADERS.EVENT_ID)] || '') === targetEventId).length, 1);
});

test('onEsFormSubmit skips when response sheet name does not match ES設定', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[ch.indexOf(ES_CONFIG_HEADERS.DOC_LINK_COLUMN_INDEX)] = '3';
  row[ch.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = ES_FORM_QUESTIONS.RETURN_DEADLINE;
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const otherResponse = ss.insertSheet('別フォーム回答');
  otherResponse.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  otherResponse.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);

  onEsFormSubmit_(buildEsSubmitEvent_(otherResponse, 2));

  assert.equal(otherResponse.getRange(2, 3).getValue(), '');

  const status = String(esCfgSheet.getRange(2, ch.indexOf(ES_CONFIG_HEADERS.STATUS) + 1).getValue() || '');
  assert.match(status, /^SKIP:/);

  const cases = ss.getSheetByName(SHEET_NAMES.ES_CASES);
  const events = ss.getSheetByName(SHEET_NAMES.EVENTS);
  assert.equal(cases.getLastRow(), 1);
  assert.equal(events.getLastRow(), 1);
});

test('onEsFormSubmit generated event is queued by nightly scan with manual_events rules', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfgSheet = initEsConfigSheet_();
  initEsCasesSheet_();
  initEventsSheet_();

  const ch = esCfgSheet.getRange(1, 1, 1, esCfgSheet.getLastColumn()).getValues()[0];
  const row = new Array(ch.length).fill('');
  row[ch.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[ch.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[ch.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[ch.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[ch.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = ES_FORM_QUESTIONS.RETURN_DEADLINE;
  esCfgSheet.getRange(2, 1, 1, row.length).setValues([row]);

  const response = ss.insertSheet('フォーム回答');
  response.getRange(1, 1, 1, 5).setValues([['ts', 'es_deadline', 'doc_url', 'name', 'company']]);
  response.getRange(2, 1, 1, 5).setValues([['2025-12-10', '2025-12-20', '', '山田太郎', '株式会社サンプル']]);
  onEsFormSubmit_(buildEsSubmitEvent_(response, 2));

  withFixedDate('2025-12-15T12:00:00', () => {
    nightlyScanAndQueue();
  });

  const queue = ss.getSheetByName(SHEET_NAMES.QUEUE);
  const qh = queue.getRange(1, 1, 1, queue.getLastColumn()).getValues()[0];
  const qRows = queue.getRange(2, 1, Math.max(0, queue.getLastRow() - 1), queue.getLastColumn()).getValues();
  const sourceIdx = qh.indexOf(QUEUE_HEADERS.SOURCE_TYPE);
  const taskIdx = qh.indexOf(QUEUE_HEADERS.TASK_NAME);
  const matched = qRows.find(r =>
    String(r[sourceIdx] || '') === RULE_OPTIONS.SOURCE_TYPE.MANUAL_EVENTS &&
    String(r[taskIdx] || '').indexOf('ES添削:') === 0
  );
  assert.ok(matched);
});

test('syncEsFormSubmitTrigger keeps one ON_FORM_SUBMIT trigger and disables when ES設定 is OFF', () => {
  resetMockState();
  const ss = getActiveSpreadsheetMock();
  const esCfg = initEsConfigSheet_();
  const headers = esCfg.getRange(1, 1, 1, esCfg.getLastColumn()).getValues()[0];

  const row = new Array(headers.length).fill('');
  row[headers.indexOf(ES_CONFIG_HEADERS.ENABLED)] = 'TRUE';
  row[headers.indexOf(ES_CONFIG_HEADERS.SITE_CODE)] = 'TOKYO';
  row[headers.indexOf(ES_CONFIG_HEADERS.RESPONSE_SHEET_NAME)] = 'フォーム回答';
  row[headers.indexOf(ES_CONFIG_HEADERS.PARENT_FOLDER_ID)] = 'folder-es-parent';
  row[headers.indexOf(ES_CONFIG_HEADERS.RETURN_DEADLINE_QUESTION)] = ES_FORM_QUESTIONS.RETURN_DEADLINE;
  esCfg.getRange(2, 1, 1, row.length).setValues([row]);

  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss.getId()).onFormSubmit().create();
  syncEsFormSubmitTrigger_();

  const afterEnable = ScriptApp.getProjectTriggers().filter(t =>
    t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT
  );
  assert.equal(afterEnable.length, 1);
  assert.equal(afterEnable[0].getHandlerFunction(), 'onEsFormSubmit_');

  esCfg.getRange(2, headers.indexOf(ES_CONFIG_HEADERS.ENABLED) + 1).setValue('FALSE');
  syncEsFormSubmitTrigger_();
  const afterDisable = ScriptApp.getProjectTriggers().filter(t =>
    t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT
  );
  assert.equal(afterDisable.length, 0);
});
