function initializeSettingsSheet() {
  const settingsSheet = ensureSettingsSheet_();
  ensureStateSheet_();
  toast_('設定シートを初期化しました。');
  return settingsSheet;
}

function validateSettings() {
  const result = validateSettingsInternal_();
  if (result.isValid) {
    showInfoAlert_('設定チェック', '設定は有効です。');
  } else {
    showInfoAlert_('設定チェック', result.errors.join('\n'));
  }
  return result;
}

function getSettingsOrThrow_() {
  const result = readExecutionSettingsResult_();
  if (!result.isValid) {
    throw new Error(result.errors.join(' / '));
  }
  return result.settings;
}

function readExecutionSettingsResult_() {
  let sheet = null;
  try {
    sheet = getSettingsSheetOrThrow_();
  } catch (error) {
    return {
      isValid: false,
      errors: [error.message],
      settings: null
    };
  }

  const rawSettings = readRawSettings_(sheet);
  const settings = materializeSettings_(rawSettings);
  const errors = [];

  SETTINGS_DEFINITIONS.forEach(function(definition) {
    if (!definition.required || definition.inputType === 'TOGGLE') return;
    if (normalizeText_(rawSettings[definition.key]) === '') {
      errors.push(definition.label + ' が未入力です。');
    }
  });

  if (!settings.scheduledTimeParts) {
    errors.push('定時通知時刻 の値が不正です。');
  }

  return {
    isValid: errors.length === 0,
    errors: errors,
    settings: settings
  };
}

function validateSettingsInternal_() {
  let sheet = null;
  try {
    sheet = getSettingsSheetOrThrow_();
  } catch (error) {
    return {
      isValid: false,
      errors: [error.message],
      settings: null
    };
  }
  const rawSettings = readRawSettings_(sheet);
  const settings = materializeSettings_(rawSettings);
  const errors = [];

  SETTINGS_DEFINITIONS.forEach(function(definition) {
    if (!definition.required) return;
    const rawValue = rawSettings[definition.key];
    if (definition.inputType === 'TOGGLE') return;
    if (normalizeText_(rawValue) === '') {
      errors.push(definition.label + ' が未入力です。');
    }
  });

  if (settings.slackWebhookUrl && !APP_CONFIG.WEBHOOK_PATTERN.test(settings.slackWebhookUrl)) {
    errors.push('Slack通知先URL の形式が不正です。');
  }

  if (normalizeText_(rawSettings.memberSpreadsheetId) && !settings.memberSpreadsheetId) {
    errors.push('名簿スプレッドシートID の形式が不正です。');
  }

  if (!settings.scheduledTimeParts) {
    errors.push('定時通知時刻 の値が不正です。');
  }

  [
    ['氏名列', settings.memberNameColumn],
    ['Slack ID列', settings.memberSlackIdColumn]
  ].forEach(function(entry) {
    if (!entry[1] || entry[1] < 1 || entry[1] > COLUMN_OPTIONS.length) {
      errors.push(entry[0] + ' の値が不正です。');
    }
  });

  return {
    isValid: errors.length === 0,
    errors: errors,
    settings: settings
  };
}

function getSettingsSheetOrThrow_() {
  const spreadsheet = getActiveSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(APP_CONFIG.SETTINGS_SHEET_NAME);
  if (!sheet) {
    throw new Error(APP_CONFIG.SETTINGS_INIT_REQUIRED_MESSAGE);
  }
  return sheet;
}

function ensureSettingsSheet_() {
  const spreadsheet = getActiveSpreadsheet_();
  let sheet = spreadsheet.getSheetByName(APP_CONFIG.SETTINGS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(APP_CONFIG.SETTINGS_SHEET_NAME);
  const startCol = APP_CONFIG.SETTINGS_START_COLUMN;
  const existingStartCol = detectSettingsStartColumn_(sheet);

  removeLegacyDescriptionColumn_(sheet);

  const existingValuesByLabel = readExistingSettingValuesByLabel_(sheet, existingStartCol);
  const rows = [SETTINGS_HEADERS];
  SETTINGS_DEFINITIONS.forEach(function(definition) {
    const existing = existingValuesByLabel.has(definition.label)
      ? existingValuesByLabel.get(definition.label)
      : '';
    const value = existing === '' || existing == null
      ? definition.defaultValue
      : existing;
    rows.push([definition.label, normalizeSettingDisplayValue_(definition, value)]);
  });

  const previousLastRow = sheet.getLastRow();
  ensureSheetSize_(sheet, rows.length, startCol + SETTINGS_HEADERS.length - 1);
  sheet.getRange(1, startCol, rows.length, SETTINGS_HEADERS.length).setValues(rows);
  if (sheet.getMaxRows() < rows.length) {
    sheet.insertRowsAfter(sheet.getMaxRows(), rows.length - sheet.getMaxRows());
  }
  sheet.getRange(1, startCol, rows.length, SETTINGS_HEADERS.length).clearDataValidations();
  if (previousLastRow > rows.length) {
    sheet.getRange(rows.length + 1, startCol, previousLastRow - rows.length, SETTINGS_HEADERS.length)
      .clearContent()
      .clearDataValidations();
  }
  if (existingStartCol !== startCol) {
    const leadingColumnsToClear = Math.max(0, startCol - existingStartCol);
    if (leadingColumnsToClear > 0) {
      sheet.getRange(1, existingStartCol, Math.max(previousLastRow, rows.length), leadingColumnsToClear)
        .clearContent()
        .clearDataValidations();
    }
  }
  applySettingsSheetFormatting_(sheet, rows.length, startCol);
  applySettingsSheetValidations_(sheet);
  return sheet;
}

function ensureStateSheet_() {
  const spreadsheet = getActiveSpreadsheet_();
  let sheet = spreadsheet.getSheetByName(APP_CONFIG.STATE_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(APP_CONFIG.STATE_SHEET_NAME);
  ensureSheetHeaders_(sheet, STATE_HEADERS);
  if (!sheet.isSheetHidden()) sheet.hideSheet();
  return sheet;
}

function readExistingSettingValuesByLabel_(sheet, startCol) {
  const map = new Map();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  const values = sheet.getRange(2, startCol, lastRow - 1, 2).getValues();
  values.forEach(function(row) {
    const label = normalizeText_(row[0]);
    if (!label) return;
    map.set(label, row[1]);
  });
  return map;
}

function applySettingsSheetFormatting_(sheet, rowCount, startCol) {
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(startCol, 180);
  sheet.setColumnWidth(startCol + 1, 220);
  sheet.getRange(1, startCol, 1, 2)
    .setFontWeight('bold')
    .setBackground('#e8f0fe');
  sheet.getRange(2, startCol, rowCount - 1, 1).setFontWeight('bold');
  sheet.getRange(2, startCol + 1, rowCount - 1, 1).setWrap(true);
}

function applySettingsSheetValidations_(sheet) {
  const startCol = APP_CONFIG.SETTINGS_START_COLUMN;
  SETTINGS_DEFINITIONS.forEach(function(definition, index) {
    const row = index + 2;
    const target = sheet.getRange(row, startCol + 1);
    let validation = null;
    if (definition.inputType === 'COLUMN') {
      validation = SpreadsheetApp.newDataValidation()
        .requireValueInList(COLUMN_OPTIONS, true)
        .setAllowInvalid(false)
        .build();
    } else if (definition.inputType === 'TIME') {
      validation = SpreadsheetApp.newDataValidation()
        .requireValueInList(TIME_OPTIONS, true)
        .setAllowInvalid(false)
        .build();
    } else if (definition.inputType === 'TOGGLE') {
      validation = SpreadsheetApp.newDataValidation()
        .requireValueInList(TOGGLE_OPTIONS, true)
        .setAllowInvalid(false)
        .build();
    }
    if (validation) target.setDataValidation(validation);
  });
}

function readRawSettings_(sheet) {
  const targetSheet = sheet || getSettingsSheetOrThrow_();
  const startCol = detectSettingsStartColumn_(targetSheet);
  const lastRow = Math.max(targetSheet.getLastRow(), SETTINGS_DEFINITIONS.length + 1);
  const values = targetSheet.getRange(2, startCol, lastRow - 1, 2).getValues();
  const byLabel = new Map();
  values.forEach(function(row) {
    const label = normalizeText_(row[0]);
    if (!label) return;
    byLabel.set(label, row[1]);
  });

  const raw = {};
  SETTINGS_DEFINITIONS.forEach(function(definition) {
    raw[definition.key] = byLabel.has(definition.label)
      ? byLabel.get(definition.label)
      : definition.defaultValue;
  });
  return raw;
}

function materializeSettings_(rawSettings) {
  const scheduledTimeParts = parseScheduledTime_(rawSettings.scheduledTime);
  return {
    slackWebhookUrl: normalizeText_(rawSettings.slackWebhookUrl),
    memberSpreadsheetId: extractSpreadsheetId_(rawSettings.memberSpreadsheetId),
    memberSheetName: normalizeText_(rawSettings.memberSheetName),
    memberNameColumnLetter: normalizeText_(rawSettings.memberNameColumnLetter).toUpperCase(),
    memberSlackIdColumnLetter: normalizeText_(rawSettings.memberSlackIdColumnLetter).toUpperCase(),
    scheduledTime: scheduledTimeParts ? scheduledTimeParts.normalized : normalizeText_(rawSettings.scheduledTime),
    memberNameColumn: columnLetterToNumber_(rawSettings.memberNameColumnLetter),
    memberSlackIdColumn: columnLetterToNumber_(rawSettings.memberSlackIdColumnLetter),
    taskStartColumn: APP_CONFIG.TASK_START_COLUMN,
    checkboxStartColumn: APP_CONFIG.CHECKBOX_START_COLUMN,
    taskNameRow: APP_CONFIG.TASK_NAME_ROW,
    deadlineRow: APP_CONFIG.DEADLINE_ROW,
    fileUrlRow: APP_CONFIG.FILE_URL_ROW,
    staffStartRow: APP_CONFIG.STAFF_START_ROW,
    scheduledTimeParts: scheduledTimeParts,
    taskStaffNameColumn: APP_CONFIG.TASK_STAFF_NAME_COLUMN,
    notifyOnAdded: parseToggleValue_(rawSettings.notifyOnAdded),
    notifyOnDay5: parseToggleValue_(rawSettings.notifyOnDay5),
    notifyOnDay3: parseToggleValue_(rawSettings.notifyOnDay3),
    notifyOnDay1: parseToggleValue_(rawSettings.notifyOnDay1),
    notifyOnSameDay: parseToggleValue_(rawSettings.notifyOnSameDay),
    notifyOnOverdue: parseToggleValue_(rawSettings.notifyOnOverdue)
  };
}

function detectSettingsStartColumn_(sheet) {
  if (normalizeText_(sheet.getRange(1, APP_CONFIG.SETTINGS_START_COLUMN).getDisplayValue()) === SETTINGS_HEADERS[0]) {
    return APP_CONFIG.SETTINGS_START_COLUMN;
  }
  if (normalizeText_(sheet.getRange(1, 1).getDisplayValue()) === SETTINGS_HEADERS[0]) {
    return 1;
  }
  return APP_CONFIG.SETTINGS_START_COLUMN;
}

function removeLegacyDescriptionColumn_(sheet) {
  const candidates = [3, 4];
  candidates.forEach(function(column) {
    if (sheet.getLastColumn() < column) return;
    if (normalizeText_(sheet.getRange(1, column).getDisplayValue()) === '説明') {
      sheet.deleteColumn(column);
    }
  });
}

function ensureSheetSize_(sheet, requiredRows, requiredColumns) {
  if (sheet.getMaxRows() < requiredRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < requiredColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), requiredColumns - sheet.getMaxColumns());
  }
}

function normalizeSettingDisplayValue_(definition, value) {
  if (definition.inputType === 'TOGGLE') {
    return parseToggleValue_(value) ? 'ON' : 'OFF';
  }
  return value;
}

function parseToggleValue_(value) {
  if (value === true) return true;
  if (value === false) return false;
  const normalized = normalizeText_(value).toUpperCase();
  return normalized === 'ON' || normalized === 'TRUE';
}
