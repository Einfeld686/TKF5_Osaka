function scanTaskSheets_(settings, memberMap) {
  const profile = createPerformanceTracker_('月シート走査');
  const spreadsheet = getActiveSpreadsheet_();
  const sheets = spreadsheet.getSheets().filter(function(sheet) {
    return isTaskSourceSheetName_(sheet.getName());
  });
  const tasks = [];

  sheets.forEach(function(sheet) {
    const sheetStartedAt = Date.now();
    const scannedTasks = scanTasksFromSheet_(sheet, settings, memberMap);
    Logger.log(
      '[perf] 月シート走査 | sheet=' + sheet.getName() +
      ' | tasks=' + scannedTasks.length +
      ' | ms=' + (Date.now() - sheetStartedAt) + 'ms'
    );
    tasks.push.apply(tasks, scannedTasks);
  });

  finishPerformanceTracker_(profile, {
    sheets: sheets.length,
    tasks: tasks.length
  });
  return tasks;
}

function scanTasksFromSheet_(sheet, settings, memberMap) {
  const scanContext = buildTaskScanContext_(sheet, settings, memberMap);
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
  const staffEntries = buildStaffEntries_(staffNames, memberMap);
  const checkboxValues = sheet.getRange(settings.staffStartRow, checkboxCol, staffCount, 1).getValues();
  const assignees = [];

  for (let rowIndex = 0; rowIndex < staffCount; rowIndex++) {
    const staffEntry = staffEntries[rowIndex];
    if (!staffEntry.isTarget) continue;
    if (checkboxValues[rowIndex][0] === true) continue;
    assignees.push({
      name: staffEntry.name,
      mention: staffEntry.mention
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

function buildTaskScanContext_(sheet, settings, memberMap) {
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
  const staffEntries = buildStaffEntries_(staffNames, memberMap);
  const checkboxSegments = buildCheckboxSegments_(sheet, settings, activeTaskColumns, staffCount);

  return {
    sheetName: sheet.getName(),
    activeTaskColumns: activeTaskColumns,
    headerRawValues: headerRawValues,
    headerDisplayValues: headerDisplayValues,
    staffEntries: staffEntries,
    checkboxSegments: checkboxSegments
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
  const checkboxSegment = findCheckboxSegmentForColumn_(scanContext.checkboxSegments, taskCol);
  if (!checkboxSegment) {
    return null;
  }
  const checkboxIndex = checkboxCol - checkboxSegment.checkboxStartCol;

  const fileUrl = normalizeText_(scanContext.headerDisplayValues[fileUrlRowIndex][headerIndex]);
  const deadlineYmd = formatYmd_(deadlineValue);
  const assignees = [];

  for (let rowIndex = 0; rowIndex < scanContext.staffEntries.length; rowIndex++) {
    const staffEntry = scanContext.staffEntries[rowIndex];
    if (!staffEntry.isTarget) continue;
    if (checkboxSegment.checkboxValues[rowIndex][checkboxIndex] === true) continue;
    assignees.push({
      name: staffEntry.name,
      mention: staffEntry.mention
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

function buildStaffEntries_(staffNames, memberMap) {
  return staffNames.map(function(row) {
    const name = normalizeText_(row[0]);
    if (!name || isSpreadsheetErrorText_(name)) {
      return {
        name: '',
        mention: '',
        normalizedName: '',
        isTarget: false
      };
    }
    return {
      name: name,
      mention: resolveMentionLabel_(name, memberMap),
      normalizedName: normalizePersonName_(name),
      isTarget: true
    };
  });
}

function buildCheckboxSegments_(sheet, settings, activeTaskColumns, staffCount) {
  return buildContiguousColumnSegments_(activeTaskColumns).map(function(segment) {
    const checkboxStartCol = settings.checkboxStartColumn + (segment.startCol - settings.taskStartColumn);
    const checkboxWidth = segment.endCol - segment.startCol + 1;
    return {
      taskStartCol: segment.startCol,
      taskEndCol: segment.endCol,
      checkboxStartCol: checkboxStartCol,
      checkboxValues: sheet.getRange(settings.staffStartRow, checkboxStartCol, staffCount, checkboxWidth).getValues()
    };
  });
}

function buildContiguousColumnSegments_(columns) {
  if (!columns.length) return [];
  const sorted = columns.slice().sort(function(left, right) {
    return left - right;
  });
  const segments = [];
  let current = { startCol: sorted[0], endCol: sorted[0] };
  for (let index = 1; index < sorted.length; index++) {
    const column = sorted[index];
    if (column === current.endCol + 1) {
      current.endCol = column;
      continue;
    }
    segments.push(current);
    current = { startCol: column, endCol: column };
  }
  segments.push(current);
  return segments;
}

function findCheckboxSegmentForColumn_(segments, taskCol) {
  for (let index = 0; index < segments.length; index++) {
    const segment = segments[index];
    if (taskCol >= segment.taskStartCol && taskCol <= segment.taskEndCol) {
      return segment;
    }
  }
  return null;
}
