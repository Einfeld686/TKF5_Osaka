const { loadGasFiles } = require('./test-helpers');
const {
  resetMockState,
  getActiveSpreadsheetMock,
  getMenuItems
} = require('./mock-gas');

const EXPECTED_HEADERS = [
  '有効',
  '対象シートURL',
  'Slack通知先URL',
  '状態',
  '最終更新'
];

const EXPECTED_MENU_ORDER = [
  '設定アシスタントを開く'
];

const EXPECTED_WIDTHS = {
  有効: 80,
  対象シートURL: 460,
  'Slack通知先URL': 460,
  状態: 320,
  最終更新: 170
};

const EXPECTED_NOTES = {
  有効: '任意',
  対象シートURL: '必須入力',
  'Slack通知先URL': '必須入力',
  状態: '自動項目',
  最終更新: '自動項目'
};

const EXPECTED_AUTO_HEADERS = ['状態', '最終更新'];
const EXPECTED_REQUIRED_HEADERS = ['対象シートURL', 'Slack通知先URL'];
const EXPECTED_ERROR_BG = '#FDECEA';
const EXPECTED_ERROR_FG = '#B3261E';
const EXPECTED_SKIP_BG = '#F3F4F6';
const EXPECTED_SKIP_FG = '#6B7280';
const EXPECTED_HEADER_BG = '#ECF2FB';
const EXPECTED_REQUIRED_HEADER_BG = '#FFF4D6';
const EXPECTED_AUTO_HEADER_BG = '#EEF2F7';
const EXPECTED_MAX_DIFF_RATIO = 0.003;

function getSetupDataStartRow() {
  if (typeof SETUP_UI !== 'undefined' && SETUP_UI && Number(SETUP_UI.DATA_START_ROW)) {
    return Number(SETUP_UI.DATA_START_ROW);
  }
  return 2;
}

function isErrorStatusText(text) {
  const v = String(text || '');
  return v.indexOf('ERROR:') === 0 || v.indexOf('エラー:') === 0;
}

function isSkipStatusText(text) {
  const v = String(text || '');
  return v.indexOf('SKIP:') === 0 || v.indexOf('スキップ:') === 0;
}

function toRowValues(headers, record) {
  return headers.map((h) => record[h] || '');
}

function prepareSetupScenario() {
  resetMockState();
  loadGasFiles();

  if (typeof onOpen === 'function') onOpen();
  if (typeof initSetupSheet_ !== 'function') {
    throw new Error('initSetupSheet_ が見つかりません');
  }
  if (typeof syncSetupToConfig_ !== 'function') {
    throw new Error('syncSetupToConfig_ が見つかりません');
  }

  initSetupSheet_();

  const ss = getActiveSpreadsheetMock();
  const setup = ss.getSheetByName(SHEET_NAMES.SETUP);
  const headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  const dataStartRow = getSetupDataStartRow();

  // 初期データをクリアして、視覚確認用の固定シナリオを投入
  setup.data = [headers.slice()];
  setup.maxRows = Math.max(setup.maxRows, 1000);

  const rows = [
    {
      有効: 'TRUE',
      対象シートURL: 'https://docs.google.com/spreadsheets/d/mock-doc-good',
      'Slack通知先URL': 'https://hooks.slack.com/services/MOCK/GOOD'
    },
    {
      有効: 'TRUE',
      対象シートURL: '',
      'Slack通知先URL': 'https://hooks.slack.com/services/MOCK/NO_URL'
    },
    {
      有効: 'TRUE',
      対象シートURL: 'https://docs.google.com/spreadsheets/d/mock-doc-no-hook',
      'Slack通知先URL': ''
    },
    {
      有効: 'TRUE',
      対象シートURL: 'https://example.com/invalid',
      'Slack通知先URL': 'https://hooks.slack.com/services/MOCK/INVALID'
    },
    {
      有効: 'TRUE',
      対象シートURL: 'https://docs.google.com/spreadsheets/d/mock-doc-good',
      'Slack通知先URL': 'https://hooks.slack.com/services/MOCK/DUPLICATE'
    },
    {
      有効: 'FALSE',
      対象シートURL: 'https://docs.google.com/spreadsheets/d/mock-doc-disabled',
      'Slack通知先URL': 'https://hooks.slack.com/services/MOCK/DISABLED'
    }
  ];

  const values = rows.map((rec) => toRowValues(headers, rec));
  setup.getRange(dataStartRow, 1, values.length, headers.length).setValues(values);

  syncSetupToConfig_();

  return { ss, setup, headers };
}

function getHeaderNotes(setup, headers) {
  const noteEntry = [...setup.notes]
    .reverse()
    .find((n) => n.row === 1 && n.col === 1 && n.numRows === 1 && n.numCols === headers.length);
  if (!noteEntry || !noteEntry.values || !noteEntry.values[0]) {
    return {};
  }
  const notes = {};
  headers.forEach((h, idx) => {
    notes[h] = String(noteEntry.values[0][idx] || '');
  });
  return notes;
}

function getColumnWidths(headers, setup) {
  const widths = {};
  headers.forEach((h, idx) => {
    widths[h] = setup.columnWidths[idx + 1] || null;
  });
  return widths;
}

function getProtectionHeaders(headers, setup) {
  const protectedHeaders = new Set();
  (setup.protections || []).forEach((p) => {
    const idx = Number(p.col) - 1;
    if (idx >= 0 && idx < headers.length) {
      protectedHeaders.add(headers[idx]);
    }
  });
  return Array.from(protectedHeaders);
}

function getHeaderBackgrounds(headers, setup) {
  const styles = {};
  headers.forEach((h, idx) => {
    styles[h] = setup.backgrounds[`1:${idx + 1}`] || '';
  });
  return styles;
}

function collectRows(setup, headers) {
  const dataStartRow = getSetupDataStartRow();
  const rowCount = Math.max(0, setup.getLastRow() - (dataStartRow - 1));
  if (rowCount === 0) return [];

  const values = setup.getRange(dataStartRow, 1, rowCount, headers.length).getValues();
  const statusCol = headers.indexOf('状態') + 1;

  return values.map((row, idx) => {
    const rowNum = idx + dataStartRow;
    const item = { rowNum };
    headers.forEach((h, colIdx) => {
      item[h] = row[colIdx] == null ? '' : String(row[colIdx]);
    });
    item.rowBg = setup.backgrounds[`${rowNum}:1`] || '';
    item.statusColor = setup.fontColors[`${rowNum}:${statusCol}`] || '';
    return item;
  });
}

function evaluateUxContract(state) {
  const checks = [];
  const pushCheck = (id, ok, detail) => checks.push({ id, ok: !!ok, detail: detail || '' });

  pushCheck(
    'headers.order',
    JSON.stringify(state.headers) === JSON.stringify(EXPECTED_HEADERS),
    `actual=${JSON.stringify(state.headers)}`
  );

  const widthOk = Object.keys(EXPECTED_WIDTHS).every((h) => state.columnWidths[h] === EXPECTED_WIDTHS[h]);
  pushCheck('columns.width', widthOk, `actual=${JSON.stringify(state.columnWidths)}`);

  const notesOk = Object.keys(EXPECTED_NOTES).every((h) =>
    String(state.headerNotes[h] || '').indexOf(EXPECTED_NOTES[h]) >= 0
  );
  pushCheck('headers.notes', notesOk, `actual=${JSON.stringify(state.headerNotes)}`);

  const protectionOk = EXPECTED_AUTO_HEADERS.every((h) => state.protectedHeaders.includes(h));
  pushCheck('columns.protection', protectionOk, `actual=${JSON.stringify(state.protectedHeaders)}`);

  const requiredHeaderOk = EXPECTED_REQUIRED_HEADERS.every((h) => state.headerBackgrounds[h] === EXPECTED_REQUIRED_HEADER_BG);
  pushCheck('headers.required_style', requiredHeaderOk, `actual=${JSON.stringify(state.headerBackgrounds)}`);

  const autoHeaderOk = EXPECTED_AUTO_HEADERS.every((h) => state.headerBackgrounds[h] === EXPECTED_AUTO_HEADER_BG);
  pushCheck('headers.auto_style', autoHeaderOk, `actual=${JSON.stringify(state.headerBackgrounds)}`);

  const plainHeaderOk = state.headerBackgrounds.有効 === EXPECTED_HEADER_BG;
  pushCheck('headers.base_style', plainHeaderOk, `actual=${JSON.stringify(state.headerBackgrounds)}`);

  const errorRow = state.rows.find((r) => isErrorStatusText(r.状態));
  const errorStyleOk = !!errorRow && errorRow.rowBg === EXPECTED_ERROR_BG && errorRow.statusColor === EXPECTED_ERROR_FG;
  pushCheck('rows.error_style', errorStyleOk, errorRow ? JSON.stringify(errorRow) : 'error row not found');

  const skipRow = state.rows.find((r) => isSkipStatusText(r.状態));
  const skipStyleOk = !!skipRow && skipRow.rowBg === EXPECTED_SKIP_BG && skipRow.statusColor === EXPECTED_SKIP_FG;
  pushCheck('rows.skip_style', skipStyleOk, skipRow ? JSON.stringify(skipRow) : 'skip row not found');

  const hasOk = state.rows.some((r) => r.状態 === '正常（通知対象）');
  pushCheck('status.ok_exists', hasOk, '正常（通知対象）行がありません');

  const hasSkip = state.rows.some((r) => r.状態 === 'SKIP: disabled');
  pushCheck('status.skip_disabled_exists', hasSkip, 'SKIP: disabled 行がありません');

  const hasDup = state.rows.some((r) => String(r.状態 || '').indexOf('ERROR: URL重複') === 0);
  const hasDupNew = state.rows.some((r) => String(r.状態 || '').indexOf('ERROR: 重複登録') === 0);
  pushCheck('status.duplicate_exists', hasDup || hasDupNew, '重複エラー行がありません');

  const menuOk = JSON.stringify(state.menuLabels) === JSON.stringify(EXPECTED_MENU_ORDER);
  pushCheck('menu.order', menuOk, `actual=${JSON.stringify(state.menuLabels)}`);

  const fail = checks.filter((c) => !c.ok).length;
  const pass = checks.length - fail;
  return { checks, pass, fail, warn: 0, maxDiffRatio: EXPECTED_MAX_DIFF_RATIO };
}

function buildUxState() {
  const { setup, headers } = prepareSetupScenario();
  const rows = collectRows(setup, headers);

  return {
    generatedAt: new Date().toISOString(),
    headers,
    rows,
    frozenRows: setup.frozenRows,
    columnWidths: getColumnWidths(headers, setup),
    headerNotes: getHeaderNotes(setup, headers),
    protectedHeaders: getProtectionHeaders(headers, setup),
    headerBackgrounds: getHeaderBackgrounds(headers, setup),
    menuLabels: getMenuItems()
      .filter((m) => String(m.menu || '') === 'かんたん設定')
      .map((m) => m.label),
    expected: {
      headers: EXPECTED_HEADERS,
      menu: EXPECTED_MENU_ORDER,
      statusHeader: '状態',
      requiredHeaders: EXPECTED_REQUIRED_HEADERS,
      autoHeaders: EXPECTED_AUTO_HEADERS,
      errorBg: EXPECTED_ERROR_BG,
      errorFg: EXPECTED_ERROR_FG,
      skipBg: EXPECTED_SKIP_BG,
      skipFg: EXPECTED_SKIP_FG,
      headerBg: EXPECTED_HEADER_BG,
      requiredHeaderBg: EXPECTED_REQUIRED_HEADER_BG,
      autoHeaderBg: EXPECTED_AUTO_HEADER_BG,
      maxDiffRatio: EXPECTED_MAX_DIFF_RATIO
    }
  };
}

module.exports = {
  buildUxState,
  evaluateUxContract,
  EXPECTED_HEADERS,
  EXPECTED_MENU_ORDER,
  EXPECTED_MAX_DIFF_RATIO
};
