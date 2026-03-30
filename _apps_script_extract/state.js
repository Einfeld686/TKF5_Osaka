function loadStateStore_() {
  const sheet = ensureStateSheet_();
  const records = new Map();
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, STATE_HEADERS.length).getValues();
    values.forEach(function(row, index) {
      if (!normalizeText_(row[0]) || !normalizeText_(row[1])) return;
      const record = rowToStateRecord_(row, index + 2);
      records.set(buildStateKey_(record.sheet_name, record.task_col), record);
    });
  }

  return {
    sheet: sheet,
    records: records,
    dirtyKeys: new Set(),
    persistedRowCount: Math.max(0, lastRow - 1),
    rowIndexMap: buildStateRowIndexMapFromRecords_(records)
  };
}

function rowToStateRecord_(row, rowNumber) {
  const record = {};
  STATE_HEADERS.forEach(function(header, index) {
    record[header] = row[index] == null ? '' : row[index];
  });
  record._rowNumber = rowNumber;
  return record;
}

function createEmptyStateRecord_(sheetName, taskCol) {
  const record = {};
  STATE_HEADERS.forEach(function(header) {
    record[header] = '';
  });
  record.sheet_name = normalizeText_(sheetName);
  record.task_col = String(Number(taskCol));
  record._rowNumber = null;
  return record;
}

function saveStateRecord_(store, record) {
  const key = buildStateKey_(record.sheet_name, record.task_col);
  store.records.set(key, record);
  store.dirtyKeys.add(key);
  return record;
}

function upsertTaskStateSnapshot_(store, task, seenAt) {
  const key = task.stateKey;
  const existing = store.records.get(key) || createEmptyStateRecord_(task.sheetName, task.taskCol);
  const previousSnapshotHash = normalizeText_(existing.snapshot_hash);
  const nextSnapshotHash = normalizeText_(task.snapshotHash);
  const shouldSetFirstSeen = !normalizeText_(existing.first_seen_at) && !previousSnapshotHash;
  const shouldPersist = previousSnapshotHash !== nextSnapshotHash || shouldSetFirstSeen;

  existing.sheet_name = task.sheetName;
  existing.task_col = String(task.taskCol);
  if (shouldPersist) {
    existing.task_name = task.taskName;
    existing.deadline_ymd = task.deadlineYmd;
    existing.file_url = task.fileUrl;
    existing.snapshot_hash = nextSnapshotHash;
  }
  if (shouldSetFirstSeen) {
    existing.first_seen_at = seenAt;
  }
  if (shouldPersist) saveStateRecord_(store, existing);
  return {
    record: existing,
    previousSnapshotHash: previousSnapshotHash
  };
}

function clearTaskStateSnapshot_(store, sheetName, taskCol) {
  const key = buildStateKey_(sheetName, taskCol);
  const record = store.records.get(key);
  if (!record) return null;
  clearStateRecordSnapshot_(record);
  saveStateRecord_(store, record);
  return record;
}

function clearUnseenTaskSnapshots_(store, seenKeys) {
  store.records.forEach(function(record, key) {
    if (seenKeys.has(key)) return;
    if (!normalizeText_(record.snapshot_hash)) return;
    clearStateRecordSnapshot_(record);
    saveStateRecord_(store, record);
  });
}

function clearStateRecordSnapshot_(record) {
  record.task_name = '';
  record.deadline_ymd = '';
  record.file_url = '';
  record.snapshot_hash = '';
  record.first_seen_at = '';
  record.added_sent_at = '';
  record.day5_sent_at = '';
  record.day3_sent_at = '';
  record.day1_sent_at = '';
  record.same_day_sent_at = '';
  record.overdue_sent_at = '';
}

function markNotificationSent_(store, record, notifyType, sentAt) {
  const field = STATE_SENT_FIELD_BY_TYPE[notifyType];
  if (!field) return;
  record[field] = sentAt;
  saveStateRecord_(store, record);
}

function flushStateStore_(store) {
  if (!store || !store.dirtyKeys || !store.dirtyKeys.size) return false;

  const startedAt = Date.now();
  ensureSheetHeaders_(store.sheet, STATE_HEADERS);
  const dirtyRecords = [];
  store.dirtyKeys.forEach(function(key) {
    const record = store.records.get(key);
    if (record) dirtyRecords.push(record);
  });

  const existingRecords = dirtyRecords.filter(function(record) {
    return !!record._rowNumber;
  }).sort(function(left, right) {
    return left._rowNumber - right._rowNumber;
  });
  const newRecords = dirtyRecords.filter(function(record) {
    return !record._rowNumber;
  });
  const existingGroups = groupStateRecordsByContiguousRows_(existingRecords);

  existingGroups.forEach(function(group) {
    const rowValues = group.records.map(function(record) {
      return stateRecordToRowValues_(record);
    });
    store.sheet.getRange(group.startRow, 1, group.records.length, STATE_HEADERS.length).setValues(rowValues);
  });

  let shouldPersistIndex = false;
  if (newRecords.length) {
    const startRow = store.persistedRowCount + 2;
    ensureSheetSize_(store.sheet, startRow + newRecords.length - 1, STATE_HEADERS.length);
    store.sheet.getRange(startRow, 1, newRecords.length, STATE_HEADERS.length).setValues(newRecords.map(function(record) {
      return stateRecordToRowValues_(record);
    }));
    newRecords.forEach(function(record, index) {
      record._rowNumber = startRow + index;
      store.rowIndexMap[buildStateKey_(record.sheet_name, record.task_col)] = record._rowNumber;
    });
    store.persistedRowCount += newRecords.length;
    shouldPersistIndex = true;
  }

  if (shouldPersistIndex) {
    saveStateRowIndexMap_(store.rowIndexMap);
  }

  store.dirtyKeys.clear();
  Logger.log(
    '[perf] 通知状態保存' +
    ' | dirty=' + dirtyRecords.length +
    ' | existing=' + existingRecords.length +
    ' | groups=' + existingGroups.length +
    ' | new=' + newRecords.length +
    ' | ms=' + (Date.now() - startedAt) + 'ms'
  );
  return true;
}

function loadSingleStateRecordAccess_(sheetName, taskCol) {
  const sheet = ensureStateSheet_();
  return findStateRecordByKey_(sheet, buildStateKey_(sheetName, taskCol));
}

function upsertSingleTaskStateSnapshot_(task, seenAt) {
  const access = loadSingleStateRecordAccess_(task.sheetName, task.taskCol);
  const existing = access.record || createEmptyStateRecord_(task.sheetName, task.taskCol);
  const previousSnapshotHash = normalizeText_(existing.snapshot_hash);
  const nextSnapshotHash = normalizeText_(task.snapshotHash);
  const shouldSetFirstSeen = !normalizeText_(existing.first_seen_at) && !previousSnapshotHash;
  const shouldPersist = previousSnapshotHash !== nextSnapshotHash || shouldSetFirstSeen;

  existing.sheet_name = task.sheetName;
  existing.task_col = String(task.taskCol);
  if (shouldPersist) {
    existing.task_name = task.taskName;
    existing.deadline_ymd = task.deadlineYmd;
    existing.file_url = task.fileUrl;
    existing.snapshot_hash = nextSnapshotHash;
  }
  if (shouldSetFirstSeen) {
    existing.first_seen_at = seenAt;
  }
  if (shouldPersist) saveSingleStateRecord_(access.sheet, access.rowIndexMap, existing);
  return {
    record: existing,
    previousSnapshotHash: previousSnapshotHash
  };
}

function clearSingleTaskStateSnapshot_(sheetName, taskCol) {
  const access = loadSingleStateRecordAccess_(sheetName, taskCol);
  if (!access.record) return null;
  clearStateRecordSnapshot_(access.record);
  saveSingleStateRecord_(access.sheet, access.rowIndexMap, access.record);
  return access.record;
}

function markNotificationSentIfSnapshotMatches_(store, stateKey, notifyType, snapshotHash, sentAt) {
  const record = store.records.get(stateKey);
  if (!record) return false;
  if (normalizeText_(record.snapshot_hash) !== normalizeText_(snapshotHash)) return false;
  markNotificationSent_(store, record, notifyType, sentAt);
  return true;
}

function findStateRecordByKey_(sheet, stateKey) {
  let rowIndexMap = loadStateRowIndexMap_();
  let rowNumber = Number(rowIndexMap[stateKey] || 0);
  let record = readStateRecordByRow_(sheet, rowNumber);

  if (record && buildStateKey_(record.sheet_name, record.task_col) === stateKey) {
    return {
      sheet: sheet,
      rowIndexMap: rowIndexMap,
      record: record
    };
  }

  rowIndexMap = rebuildStateRowIndexMap_(sheet);
  rowNumber = Number(rowIndexMap[stateKey] || 0);
  record = readStateRecordByRow_(sheet, rowNumber);
  if (record && buildStateKey_(record.sheet_name, record.task_col) !== stateKey) {
    record = null;
  }

  return {
    sheet: sheet,
    rowIndexMap: rowIndexMap,
    record: record
  };
}

function saveSingleStateRecord_(sheet, rowIndexMap, record) {
  ensureSheetHeaders_(sheet, STATE_HEADERS);
  const rowValues = [stateRecordToRowValues_(record)];
  const stateKey = buildStateKey_(record.sheet_name, record.task_col);

  if (record._rowNumber) {
    sheet.getRange(record._rowNumber, 1, 1, STATE_HEADERS.length).setValues(rowValues);
    if (Number(rowIndexMap[stateKey] || 0) !== record._rowNumber) {
      rowIndexMap[stateKey] = record._rowNumber;
      saveStateRowIndexMap_(rowIndexMap);
    }
    return record;
  }

  const rowNumber = Math.max(sheet.getLastRow(), 1) + 1;
  ensureSheetSize_(sheet, rowNumber, STATE_HEADERS.length);
  sheet.getRange(rowNumber, 1, 1, STATE_HEADERS.length).setValues(rowValues);
  record._rowNumber = rowNumber;
  rowIndexMap[stateKey] = rowNumber;
  saveStateRowIndexMap_(rowIndexMap);
  return record;
}

function readStateRecordByRow_(sheet, rowNumber) {
  if (!isValidStateRowNumber_(sheet, rowNumber)) return null;
  const row = sheet.getRange(rowNumber, 1, 1, STATE_HEADERS.length).getValues()[0];
  if (!normalizeText_(row[0]) || !normalizeText_(row[1])) return null;
  return rowToStateRecord_(row, rowNumber);
}

function isValidStateRowNumber_(sheet, rowNumber) {
  return Number(rowNumber) >= 2 && Number(rowNumber) <= sheet.getLastRow();
}

function buildStateRowIndexMapFromRecords_(records) {
  const map = {};
  records.forEach(function(record) {
    if (!record._rowNumber) return;
    map[buildStateKey_(record.sheet_name, record.task_col)] = record._rowNumber;
  });
  return map;
}

function rebuildStateRowIndexMap_(sheet) {
  const map = {};
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    values.forEach(function(row, index) {
      if (!normalizeText_(row[0]) || !normalizeText_(row[1])) return;
      map[buildStateKey_(row[0], row[1])] = index + 2;
    });
  }
  saveStateRowIndexMap_(map);
  return map;
}

function loadStateRowIndexMap_() {
  const properties = getDocumentPropertiesSafely_();
  if (!properties) return {};
  const raw = properties.getProperty(APP_CONFIG.STATE_ROW_INDEX_PROPERTY_KEY);
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (error) {
    return {};
  }
}

function saveStateRowIndexMap_(rowIndexMap) {
  const properties = getDocumentPropertiesSafely_();
  if (!properties) return;
  properties.setProperty(APP_CONFIG.STATE_ROW_INDEX_PROPERTY_KEY, JSON.stringify(rowIndexMap || {}));
}

function getDocumentPropertiesSafely_() {
  if (typeof PropertiesService === 'undefined' || !PropertiesService || typeof PropertiesService.getDocumentProperties !== 'function') {
    return null;
  }
  try {
    return PropertiesService.getDocumentProperties();
  } catch (error) {
    return null;
  }
}

function groupStateRecordsByContiguousRows_(records) {
  const groups = [];
  records.forEach(function(record) {
    const lastGroup = groups.length ? groups[groups.length - 1] : null;
    if (lastGroup && lastGroup.endRow + 1 === record._rowNumber) {
      lastGroup.records.push(record);
      lastGroup.endRow = record._rowNumber;
      return;
    }
    groups.push({
      startRow: record._rowNumber,
      endRow: record._rowNumber,
      records: [record]
    });
  });
  return groups;
}

function stateRecordToRowValues_(record) {
  return STATE_HEADERS.map(function(header) {
    return record[header] == null ? '' : record[header];
  });
}
