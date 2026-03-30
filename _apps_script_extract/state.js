function loadStateStore_() {
  const sheet = ensureStateSheet_();
  const records = new Map();
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, STATE_HEADERS.length).getValues();
    values.forEach(function(row, index) {
      const record = rowToStateRecord_(row, index + 2);
      records.set(buildStateKey_(record.sheet_name, record.task_col), record);
    });
  }

  return {
    sheet: sheet,
    records: records,
    dirtyKeys: new Set(),
    persistedRowCount: Math.max(0, lastRow - 1)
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

  existing.sheet_name = task.sheetName;
  existing.task_col = String(task.taskCol);
  existing.task_name = task.taskName;
  existing.deadline_ymd = task.deadlineYmd;
  existing.file_url = task.fileUrl;
  if (!previousSnapshotHash && !normalizeText_(existing.first_seen_at)) {
    existing.first_seen_at = seenAt;
  }
  existing.snapshot_hash = task.snapshotHash;
  existing.last_seen_at = seenAt;

  saveStateRecord_(store, existing);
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

  ensureSheetHeaders_(store.sheet, STATE_HEADERS);
  const records = Array.from(store.records.values()).sort(compareStateRecordsForWrite_);
  const rowValues = records.map(function(record) {
    return STATE_HEADERS.map(function(header) {
      return record[header] == null ? '' : record[header];
    });
  });

  ensureSheetSize_(store.sheet, Math.max(2, rowValues.length + 1), STATE_HEADERS.length);

  if (rowValues.length) {
    store.sheet.getRange(2, 1, rowValues.length, STATE_HEADERS.length).setValues(rowValues);
  }
  if (store.persistedRowCount > rowValues.length) {
    store.sheet.getRange(rowValues.length + 2, 1, store.persistedRowCount - rowValues.length, STATE_HEADERS.length)
      .clearContent();
  }

  records.forEach(function(record, index) {
    record._rowNumber = index + 2;
  });

  store.persistedRowCount = rowValues.length;
  store.dirtyKeys.clear();
  return true;
}

function compareStateRecordsForWrite_(left, right) {
  if (left._rowNumber && right._rowNumber) return left._rowNumber - right._rowNumber;
  if (left._rowNumber) return -1;
  if (right._rowNumber) return 1;
  const sheetCompare = normalizeText_(left.sheet_name).localeCompare(normalizeText_(right.sheet_name), 'ja');
  if (sheetCompare !== 0) return sheetCompare;
  return Number(left.task_col) - Number(right.task_col);
}
