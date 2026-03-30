function scanTaskSheets_(settings, memberMap) {
  const spreadsheet = getActiveSpreadsheet_();
  const sheets = spreadsheet.getSheets().filter(function(sheet) {
    return isTaskSourceSheetName_(sheet.getName());
  });
  const tasks = [];

  sheets.forEach(function(sheet) {
    tasks.push.apply(tasks, scanTasksFromSheet_(sheet, settings, memberMap));
  });

  return tasks;
}

function scanTasksFromSheet_(sheet, settings, memberMap) {
  const scanContext = buildTaskScanContext_(sheet, settings);
  if (!scanContext) return [];
  const tasks = [];

  scanContext.activeTaskColumns.forEach(function(taskCol) {
    const task = buildTaskSnapshotFromScanContext_(scanContext, settings, memberMap, taskCol);
    if (task) tasks.push(task);
  });

  return tasks;
}

function getTaskSnapshotForColumn_(sheet, settings, memberMap, taskCol) {
  const headerData = loadTaskHeaderColumnData_(sheet, settings, taskCol);
  if (!headerData) return null;

  const lastRow = sheet.getLastRow();
  const staffCount = lastRow - settings.staffStartRow + 1;
  const checkboxCol = settings.checkboxStartColumn + (taskCol - settings.taskStartColumn);
  const staffNames = sheet.getRange(settings.staffStartRow, settings.taskStaffNameColumn, staffCount, 1).getDisplayValues();
  const checkboxValues = sheet.getRange(settings.staffStartRow, checkboxCol, staffCount, 1).getValues();
  const assignees = [];

  for (let rowIndex = 0; rowIndex < staffCount; rowIndex++) {
    const staffName = normalizeText_(staffNames[rowIndex][0]);
    if (!staffName || isSpreadsheetErrorText_(staffName)) continue;
    if (checkboxValues[rowIndex][0] === true) continue;
    assignees.push({
      name: staffName,
      mention: resolveMentionLabel_(staffName, memberMap)
    });
  }

  return buildTaskSnapshotRecord_(
    sheet.getName(),
    taskCol,
    checkboxCol,
    headerData.taskName,
    headerData.deadlineValue,
    headerData.deadlineYmd,
    headerData.fileUrl,
    assignees
  );
}

function getTaskStateSnapshotForColumn_(sheet, settings, taskCol) {
  const headerData = loadTaskHeaderColumnData_(sheet, settings, taskCol);
  if (!headerData) return null;

  return {
    stateKey: buildStateKey_(sheet.getName(), taskCol),
    sheetName: sheet.getName(),
    taskCol: taskCol,
    taskName: headerData.taskName,
    deadlineYmd: headerData.deadlineYmd,
    fileUrl: headerData.fileUrl,
    snapshotHash: buildSnapshotHash_(sheet.getName(), taskCol, headerData.taskName, headerData.deadlineYmd, headerData.fileUrl)
  };
}

function buildTaskSnapshotFromGrid_(sheetName, rawValues, displayValues, settings, memberMap, taskCol) {
  const taskName = normalizeText_(displayValues[settings.taskNameRow - 1][taskCol - 1]);
  const deadlineValue = rawValues[settings.deadlineRow - 1][taskCol - 1];

  if (!taskName || !isValidDateObject_(deadlineValue)) return null;

  const checkboxCol = settings.checkboxStartColumn + (taskCol - settings.taskStartColumn);
  if (checkboxCol < 1 || checkboxCol > rawValues[0].length) return null;

  const deadlineYmd = formatYmd_(deadlineValue);
  const fileUrl = normalizeText_(displayValues[settings.fileUrlRow - 1][taskCol - 1]);
  const assignees = [];

  for (let rowIndex = settings.staffStartRow - 1; rowIndex < rawValues.length; rowIndex++) {
    const rawName = displayValues[rowIndex][settings.taskStaffNameColumn - 1];
    const staffName = normalizeText_(rawName);
    if (!staffName || isSpreadsheetErrorText_(staffName)) continue;
    const checked = rawValues[rowIndex][checkboxCol - 1] === true;
    if (checked) continue;
    assignees.push({
      name: staffName,
      mention: resolveMentionLabel_(staffName, memberMap)
    });
  }

  return buildTaskSnapshotRecord_(sheetName, taskCol, checkboxCol, taskName, deadlineValue, deadlineYmd, fileUrl, assignees);
}

function buildTaskScanContext_(sheet, settings) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < settings.staffStartRow || lastColumn < settings.taskStartColumn) return null;

  const taskColumnCount = lastColumn - settings.taskStartColumn + 1;
  const taskNameRow = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, 1, taskColumnCount).getDisplayValues()[0];
  const activeTaskColumns = [];
  taskNameRow.forEach(function(value, index) {
    if (normalizeText_(value)) {
      activeTaskColumns.push(settings.taskStartColumn + index);
    }
  });
  if (!activeTaskColumns.length) return null;

  const headerRowCount = settings.fileUrlRow - settings.taskNameRow + 1;
  const headerRawValues = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, headerRowCount, taskColumnCount).getValues();
  const headerDisplayValues = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, headerRowCount, taskColumnCount).getDisplayValues();
  const staffCount = lastRow - settings.staffStartRow + 1;
  const staffNames = sheet.getRange(settings.staffStartRow, settings.taskStaffNameColumn, staffCount, 1).getDisplayValues();
  const firstTaskCol = activeTaskColumns[0];
  const lastTaskCol = activeTaskColumns[activeTaskColumns.length - 1];
  const checkboxRangeStartCol = settings.checkboxStartColumn + (firstTaskCol - settings.taskStartColumn);
  const checkboxRangeWidth = lastTaskCol - firstTaskCol + 1;
  const checkboxValues = sheet.getRange(settings.staffStartRow, checkboxRangeStartCol, staffCount, checkboxRangeWidth).getValues();

  return {
    sheetName: sheet.getName(),
    activeTaskColumns: activeTaskColumns,
    headerRawValues: headerRawValues,
    headerDisplayValues: headerDisplayValues,
    staffNames: staffNames,
    checkboxValues: checkboxValues,
    checkboxRangeStartCol: checkboxRangeStartCol
  };
}

function buildTaskSnapshotFromScanContext_(scanContext, settings, memberMap, taskCol) {
  const headerIndex = taskCol - settings.taskStartColumn;
  const deadlineRowIndex = settings.deadlineRow - settings.taskNameRow;
  const fileUrlRowIndex = settings.fileUrlRow - settings.taskNameRow;
  const taskName = normalizeText_(scanContext.headerDisplayValues[0][headerIndex]);
  const deadlineValue = scanContext.headerRawValues[deadlineRowIndex][headerIndex];
  if (!taskName || !isValidDateObject_(deadlineValue)) return null;

  const checkboxCol = settings.checkboxStartColumn + (taskCol - settings.taskStartColumn);
  const checkboxIndex = checkboxCol - scanContext.checkboxRangeStartCol;
  if (checkboxIndex < 0 || !scanContext.checkboxValues.length || checkboxIndex >= scanContext.checkboxValues[0].length) {
    return null;
  }

  const fileUrl = normalizeText_(scanContext.headerDisplayValues[fileUrlRowIndex][headerIndex]);
  const deadlineYmd = formatYmd_(deadlineValue);
  const assignees = [];

  for (let rowIndex = 0; rowIndex < scanContext.staffNames.length; rowIndex++) {
    const staffName = normalizeText_(scanContext.staffNames[rowIndex][0]);
    if (!staffName || isSpreadsheetErrorText_(staffName)) continue;
    if (scanContext.checkboxValues[rowIndex][checkboxIndex] === true) continue;
    assignees.push({
      name: staffName,
      mention: resolveMentionLabel_(staffName, memberMap)
    });
  }

  return buildTaskSnapshotRecord_(
    scanContext.sheetName,
    taskCol,
    checkboxCol,
    taskName,
    deadlineValue,
    deadlineYmd,
    fileUrl,
    assignees
  );
}

function loadTaskHeaderColumnData_(sheet, settings, taskCol) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < settings.staffStartRow || taskCol > lastColumn || taskCol < settings.taskStartColumn) return null;

  const headerRowCount = settings.fileUrlRow - settings.taskNameRow + 1;
  const rawValues = sheet.getRange(settings.taskNameRow, taskCol, headerRowCount, 1).getValues();
  const displayValues = sheet.getRange(settings.taskNameRow, taskCol, headerRowCount, 1).getDisplayValues();
  const taskName = normalizeText_(displayValues[0][0]);
  const deadlineValue = rawValues[settings.deadlineRow - settings.taskNameRow][0];
  if (!taskName || !isValidDateObject_(deadlineValue)) return null;

  return {
    taskName: taskName,
    deadlineValue: deadlineValue,
    deadlineYmd: formatYmd_(deadlineValue),
    fileUrl: normalizeText_(displayValues[settings.fileUrlRow - settings.taskNameRow][0])
  };
}

function buildTaskSnapshotRecord_(sheetName, taskCol, checkboxCol, taskName, deadlineValue, deadlineYmd, fileUrl, assignees) {
  return {
    stateKey: buildStateKey_(sheetName, taskCol),
    sheetName: sheetName,
    taskCol: taskCol,
    taskColLetter: numberToColumnLetter_(taskCol),
    checkboxCol: checkboxCol,
    taskName: taskName,
    deadlineDate: new Date(deadlineValue.getTime()),
    deadlineYmd: deadlineYmd,
    fileUrl: fileUrl,
    incompleteAssignees: assignees,
    snapshotHash: buildSnapshotHash_(sheetName, taskCol, taskName, deadlineYmd, fileUrl)
  };
}
