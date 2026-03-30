const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const scriptDir = path.join(__dirname, '_apps_script_extract');
const files = [
  'utils.js',
  'constants.js',
  'settings.js',
  'members.js',
  'tasks.js',
  'state.js',
  'slack.js',
  'notify.js',
  'triggers.js'
];

const context = {
  console,
  Logger: { log() {} },
  UrlFetchApp: { fetch() { return { getResponseCode: () => 200, getContentText: () => 'ok' }; } },
  __scriptCacheStore: new Map(),
  __documentPropertyStore: new Map(),
  CacheService: {
    getScriptCache() {
      return {
        get(key) {
          return context.__scriptCacheStore.has(key) ? context.__scriptCacheStore.get(key) : null;
        },
        put(key, value) {
          context.__scriptCacheStore.set(key, value);
        }
      };
    }
  },
  PropertiesService: {
    getDocumentProperties() {
      return {
        getProperty(key) {
          return context.__documentPropertyStore.has(key) ? context.__documentPropertyStore.get(key) : null;
        },
        setProperty(key, value) {
          context.__documentPropertyStore.set(key, String(value));
        }
      };
    }
  },
  __lockEvents: [],
  LockService: {
    getDocumentLock() {
      return {
        tryLock(timeoutMs) {
          context.__lockEvents.push({ type: 'try', timeoutMs });
          return true;
        },
        releaseLock() {
          context.__lockEvents.push({ type: 'release' });
        }
      };
    }
  },
  SpreadsheetApp: {
    getActiveSpreadsheet() {
      return {
        getUrl() {
          return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit';
        }
      };
    },
    getUi() {
      return {
        alert() {},
        ButtonSet: { OK: 'OK' },
        createMenu() {
          return {
            addItem() { return this; },
            addSeparator() { return this; },
            addToUi() { return this; }
          };
        }
      };
    }
  },
  ScriptApp: {
    EventType: { CLOCK: 'CLOCK', ON_EDIT: 'ON_EDIT' }
  },
  Utilities: {
    DigestAlgorithm: { MD5: 'md5' },
    computeDigest(_algorithm, value) {
      return Array.from(crypto.createHash('md5').update(String(value)).digest());
    },
    formatDate(date, _timezone, pattern) {
      const target = new Date(date.getTime() + 9 * 60 * 60 * 1000);
      const pad = (value) => String(value).padStart(2, '0');
      const yyyy = target.getUTCFullYear();
      const mm = pad(target.getUTCMonth() + 1);
      const dd = pad(target.getUTCDate());
      const hh = pad(target.getUTCHours());
      const mi = pad(target.getUTCMinutes());
      const ss = pad(target.getUTCSeconds());
      if (pattern === 'yyyy-MM-dd') return `${yyyy}-${mm}-${dd}`;
      if (pattern === 'yyyy-MM-dd HH:mm:ss') return `${yyyy}-${mm}-${dd} ${hh}:${mi}:${ss}`;
      if (pattern === 'HH:mm') return `${hh}:${mi}`;
      if (pattern === 'M/d') return `${target.getUTCMonth() + 1}/${target.getUTCDate()}`;
      if (pattern === 'u') {
        const day = target.getUTCDay();
        return String(day === 0 ? 7 : day);
      }
      throw new Error('Unsupported format: ' + pattern);
    },
    sleep() {}
  }
};

vm.createContext(context);
files.forEach((file) => {
  const code = fs.readFileSync(path.join(scriptDir, file), 'utf8');
  vm.runInContext(code, context, { filename: file });
});

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

assert(context.columnLetterToNumber_('A') === 1, 'A should map to 1');
assert(context.columnLetterToNumber_('AZ') === 52, 'AZ should map to 52');
assert(context.numberToColumnLetter_(52) === 'AZ', '52 should map to AZ');
assert(context.diffDaysBetweenYmd_('2026-03-25', '2026-03-30') === 5, 'diff should be 5');
assert(
  context.extractSpreadsheetId_('https://docs.google.com/spreadsheets/d/1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY/edit') === '1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY',
  'spreadsheet URL should be normalized to id'
);
assert(context.isSpreadsheetErrorText_('#REF!') === true, '#REF! should be treated as spreadsheet error');
assert(context.isTaskSourceSheetName_('4月') === true, '4月 should be treated as a task source sheet');
assert(context.isTaskSourceSheetName_('toH') === true, 'arbitrary sheet names should be treated as task source sheets');
assert(context.isTaskSourceSheetName_('設定') === false, 'settings sheet should be excluded from task source sheets');
assert(context.isTaskSourceSheetName_('テンプレート') === false, 'template sheet should be excluded from task source sheets');
assert(context.isTaskSourceSheetName_('通知状態') === false, 'state sheet should be excluded from task source sheets');
assert(context.isTaskSourceSheetName_('') === false, 'blank sheet names should not be treated as task source sheets');
assert(context.parseScheduledTime_('08:00').hour === 8, '08:00 should parse');
assert(context.parseScheduledTime_('8:00').normalized === '08:00', '8:00 should normalize');
assert(context.parseScheduledTime_('08:15').minute === 15, '08:15 should parse');
assert(context.parseScheduledTime_(new Date('2026-01-01T23:15:00Z')).normalized === '08:15', 'Date time should parse');
assert(context.parseScheduledTime_('08:10') == null, '08:10 should be invalid');
assert(context.extractYmdFromTimestamp_('2026-03-30 09:15:00') === '2026-03-30', 'timestamp should yield ymd');
assert(context.parseToggleValue_('ON') === true, 'ON should be enabled');
assert(context.parseToggleValue_('OFF') === false, 'OFF should be disabled');
assert(context.parseToggleValue_(true) === true, 'legacy checkbox true should stay enabled');
assert(typeof context.sendImmediateNotification === 'function', 'sendImmediateNotification should exist');

const fixedLayoutSettings = context.materializeSettings_({
  slackWebhookUrl: 'https://hooks.slack.com/services/test/test/test',
  memberSpreadsheetId: 'https://docs.google.com/spreadsheets/d/spreadsheet-id/edit',
  memberSheetName: '名簿',
  memberNameColumnLetter: 'C',
  memberSlackIdColumnLetter: 'B',
  scheduledTime: '08:00',
  notifyOnAdded: 'ON',
  notifyOnDay5: 'OFF',
  notifyOnDay3: 'ON',
  notifyOnDay1: 'ON',
  notifyOnSameDay: 'ON',
  notifyOnOverdue: 'ON'
});
assert(fixedLayoutSettings.memberSpreadsheetId === 'spreadsheet-id', 'member spreadsheet should be normalized to id');
assert(fixedLayoutSettings.taskStartColumn === 5, 'taskStartColumn should be fixed');
assert(fixedLayoutSettings.checkboxStartColumn === 5, 'checkboxStartColumn should be fixed');
assert(fixedLayoutSettings.taskNameRow === 4, 'taskNameRow should be fixed');
assert(fixedLayoutSettings.deadlineRow === 5, 'deadlineRow should be fixed');
assert(fixedLayoutSettings.fileUrlRow === 6, 'fileUrlRow should be fixed');
assert(fixedLayoutSettings.staffStartRow === 7, 'staffStartRow should be fixed');
assert(fixedLayoutSettings.notifyOnAdded === true, 'notifyOnAdded should parse from ON');
assert(fixedLayoutSettings.notifyOnDay5 === false, 'notifyOnDay5 should parse from OFF');
assert(fixedLayoutSettings.notifyOnOverdue === true, 'notifyOnOverdue should parse from ON');

context.SpreadsheetApp.openById = () => { throw new Error('access denied'); };
const fallbackMemberMap = context.loadMemberMap_({
  memberSpreadsheetId: 'unreachable',
  memberSheetName: '名簿',
  memberNameColumn: 3,
  memberSlackIdColumn: 2
});
assert(fallbackMemberMap.size === 0, 'loadMemberMap_ should fallback to empty map when member sheet is inaccessible');

context.__scriptCacheStore.clear();
let memberOpenByIdCallCount = 0;
let memberRangeCalls = [];
context.SpreadsheetApp.openById = () => {
  memberOpenByIdCallCount += 1;
  return {
    getSheetByName() {
      return {
        getLastRow() { return 3; },
        getLastColumn() { return 3; },
        getRange(row, col, numRows, numCols) {
          memberRangeCalls.push({ row, col, numRows, numCols });
          return {
            getDisplayValues() {
              if (col === 3) return [['田中 太郎'], ['鈴木 一郎']];
              if (col === 2) return [['U001'], ['U002']];
              return [[''], ['']];
            }
          };
        }
      };
    }
  };
};
const cachedMemberSettings = {
  memberSpreadsheetId: 'member-spreadsheet',
  memberSheetName: '名簿',
  memberNameColumn: 3,
  memberSlackIdColumn: 2
};
const cachedMemberMap1 = context.loadMemberMap_(cachedMemberSettings);
const cachedMemberMap2 = context.loadMemberMap_(cachedMemberSettings);
assert(cachedMemberMap1.get('田中太郎') === 'U001', 'member map should load slack id');
assert(cachedMemberMap2.get('鈴木一郎') === 'U002', 'member map should restore from cache');
assert(memberOpenByIdCallCount === 1, 'member sheet should be opened only once when cache is available');
assert(
  memberRangeCalls.some((call) => call.col === 3 && call.numCols === 1) &&
  memberRangeCalls.some((call) => call.col === 2 && call.numCols === 1),
  'member map should read only the required name and slack id columns'
);

let immediateAlertMessage = '';
let immediatePreviewCalled = 0;
const originalRunImmediateNotificationPreview = context.runImmediateNotificationPreview_;
context.runImmediateNotificationPreview_ = () => {
  immediatePreviewCalled += 1;
  return { sent: true, count: 2 };
};
context.showInfoAlert_ = (_title, message) => { immediateAlertMessage = message; };
const immediateResult = context.sendImmediateNotification();
assert(immediateResult.sent === true && immediateResult.count === 2, 'sendImmediateNotification should proxy immediate preview notifications');
assert(/2 件/.test(immediateAlertMessage), 'sendImmediateNotification should show sent count');
assert(immediatePreviewCalled === 1, 'sendImmediateNotification should call the dry-run preview path');
context.runImmediateNotificationPreview_ = originalRunImmediateNotificationPreview;

const settings = {
  taskStartColumn: 5,
  checkboxStartColumn: 5,
  taskNameRow: 4,
  deadlineRow: 5,
  fileUrlRow: 6,
  staffStartRow: 7,
  taskStaffNameColumn: 4
};

const rawValues = [
  ['', '', '', '', '', ''],
  ['', '', '', '', '', ''],
  ['', '', '', '', '', ''],
  ['', '', '', '', '入口面談スライドへのスライド挿入', ''],
  ['', '', '', '', new Date('2026-04-02T00:00:00Z'), ''],
  ['', '', '', '', 'https://example.com/file', ''],
  ['', '', '', '田中 太郎', false, ''],
  ['', '', '', '佐藤 花子', true, ''],
  ['', '', '', '鈴木 一郎', '', '']
];
const displayValues = rawValues.map((row) => row.map((cell) => {
  if (cell instanceof Date) return '2026/04/02';
  return cell == null ? '' : String(cell);
}));
const memberMap = new Map([
  ['田中太郎', 'U001'],
  ['鈴木一郎', 'U002']
]);

function createMatrixSheet(rawMatrix, displayMatrix, name, tracker) {
  return {
    getName() { return name || '4月'; },
    getLastRow() { return rawMatrix.length; },
    getLastColumn() { return rawMatrix[0].length; },
    getRange(row, col, numRows, numCols) {
      if (tracker) tracker.push({ row, col, numRows, numCols });
      return {
        getValues() {
          return rawMatrix.slice(row - 1, row - 1 + numRows).map((line) => line.slice(col - 1, col - 1 + numCols));
        },
        getDisplayValues() {
          return displayMatrix.slice(row - 1, row - 1 + numRows).map((line) => line.slice(col - 1, col - 1 + numCols));
        },
        getValue() {
          return rawMatrix[row - 1][col - 1];
        },
        getDisplayValue() {
          return displayMatrix[row - 1][col - 1];
        }
      };
    }
  };
}

const task = context.buildTaskSnapshotFromGrid_('4月', rawValues, displayValues, settings, memberMap, 5);
assert(task != null, 'task should be detected');
assert(task.incompleteAssignees.length === 2, 'two assignees should be incomplete');
assert(task.incompleteAssignees[0].mention === '<@U001>', 'known member should be mentioned');
assert(task.incompleteAssignees[1].mention === '<@U002>', 'blank checkbox should be treated as incomplete');
assert(context.formatReadableDeadline_(task.deadlineDate) === '4/2(木)', 'deadline should be rendered in readable format');
const scheduledPayload = context.buildScheduledMessage_({ '3日前': [task] });
assert(scheduledPayload && Array.isArray(scheduledPayload.blocks), 'scheduled message should build Slack blocks');
assert(
  scheduledPayload.text.includes(':bell: 定時通知\nhttps://docs.google.com/spreadsheets/d/mock-sheet/edit'),
  'scheduled plain text should include the spreadsheet url under the header'
);
assert(
  scheduledPayload.blocks.some((block) =>
    block.type === 'actions' &&
    Array.isArray(block.elements) &&
    block.elements.some((element) => element.text && element.text.text === 'お仕事管理シートを開く')
  ),
  'scheduled blocks should include a button for the spreadsheet url'
);
assert(scheduledPayload.text.includes(':date: 3日前'), 'scheduled plain text should include the notify type heading');
assert(
  scheduledPayload.text.includes('入口面談スライドへのスライド挿入\n4月 | 期限: 4/2(木)\n未完了: 2名\n\n担当者'),
  'scheduled plain text should include the multi-line task format'
);
assert(scheduledPayload.text.includes('\n・<@U001>\n・<@U002>'), 'scheduled plain text should include assignee lines');
const toHTask = context.buildTaskSnapshotFromGrid_('toH', rawValues, displayValues, settings, memberMap, 5);
const toHScheduledPayload = context.buildScheduledMessage_({ '3日前': [toHTask] });
assert(
  toHScheduledPayload.text.includes('toH | 期限: 4/2(木)'),
  'scheduled plain text should show arbitrary task sheet names'
);
const batchedMessages = context.buildScheduledMessages_({
  '3日前': Array.from({ length: 30 }, (_, index) => ({
    ...task,
    taskName: `task-${index}`,
    fileUrl: `https://example.com/${index}`,
    snapshotHash: `hash-${index}`,
    stateKey: `4月|${index + 1}`
  }))
});
assert(batchedMessages.length > 1, 'large scheduled notifications should be split into multiple messages');
assert(
  batchedMessages.every((message) => message.blocks.length <= 45),
  'each scheduled message should stay within the block limit'
);

const sparseRawValues = [
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '入口面談スライドへのスライド挿入', '', '後輩への連絡', ''],
  ['', '', '', '', new Date('2026-04-02T00:00:00Z'), '', new Date('2026-03-31T00:00:00Z'), ''],
  ['', '', '', '', 'https://example.com/file', '', '', ''],
  ['', '', '', '田中 太郎', false, '', false, ''],
  ['', '', '', '佐藤 花子', true, '', false, ''],
  ['', '', '', '鈴木 一郎', '', '', '', '']
];
const sparseDisplayValues = sparseRawValues.map((row) => row.map((cell) => {
  if (cell instanceof Date) {
    const target = new Date(cell.getTime() + 9 * 60 * 60 * 1000);
    const yyyy = target.getUTCFullYear();
    const mm = String(target.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(target.getUTCDate()).padStart(2, '0');
    return `${yyyy}/${mm}/${dd}`;
  }
  return cell == null ? '' : String(cell);
}));
const sparseRangeCalls = [];
const sparseSheet = createMatrixSheet(sparseRawValues, sparseDisplayValues, '4月', sparseRangeCalls);
const scannedTasks = context.scanTasksFromSheet_(sparseSheet, settings, memberMap);
assert(scannedTasks.length === 2, 'scanTasksFromSheet_ should detect only active task columns');
assert(scannedTasks[0].incompleteAssignees.length === 2, 'first sparse task should keep incomplete assignees');
assert(scannedTasks[1].taskName === '後輩への連絡', 'second sparse task should be detected');
assert(context.getTaskStateSnapshotForColumn_(sparseSheet, settings, 7).taskName === '後輩への連絡', 'state snapshot should read only header cells');
assert(
  sparseRangeCalls.some((call) => call.row === 7 && call.col === 5 && call.numCols === 1) &&
  sparseRangeCalls.some((call) => call.row === 7 && call.col === 7 && call.numCols === 1),
  'scanTasksFromSheet_ should read checkbox ranges in contiguous segments'
);

context.getActiveSpreadsheet_ = () => ({
  getSheets() {
    return [
      createMatrixSheet(sparseRawValues, sparseDisplayValues, 'toH'),
      createMatrixSheet(sparseRawValues, sparseDisplayValues, '設定'),
      createMatrixSheet(sparseRawValues, sparseDisplayValues, '通知状態')
    ];
  }
});
const taskSheetScan = context.scanTaskSheets_(settings, memberMap);
assert(taskSheetScan.length === 2, 'scanTaskSheets_ should scan arbitrary task sheets and exclude internal sheets');
assert(taskSheetScan.every((entry) => entry.sheetName === 'toH'), 'scanTaskSheets_ should keep arbitrary source sheet names');

const notifySettings = {
  notifyOnAdded: false,
  notifyOnDay5: true,
  notifyOnDay3: false,
  notifyOnDay1: false,
  notifyOnSameDay: false,
  notifyOnOverdue: true
};
const stateRecord = {
  first_seen_at: '',
  added_sent_at: '',
  day5_sent_at: '',
  day3_sent_at: '',
  day1_sent_at: '',
  same_day_sent_at: '',
  overdue_sent_at: ''
};

assert(
  context.resolveScheduledNotifyType_(task, notifySettings, stateRecord, '2026-03-28') === '5日前',
  '5日前 should be selected'
);
context.isFridayJst_ = () => true;
assert(
  context.resolveScheduledNotifyType_(task, notifySettings, stateRecord, '2026-04-03') === '超過後',
  '超過時は金曜日に通知されるべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    notifySettings,
    { ...stateRecord, overdue_sent_at: '2026-04-03 08:00:00' },
    '2026-04-03'
  ) === '',
  '同じ金曜日の再送は防ぐべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    notifySettings,
    { ...stateRecord, day5_sent_at: '2026-03-28 17:09:47' },
    '2026-03-28',
    { ignoreSentState: true }
  ) === '5日前',
  'ignoreSentState があれば送信済みでも再通知できるべき'
);
context.isFridayJst_ = () => false;
assert(
  context.resolveScheduledNotifyType_(task, notifySettings, stateRecord, '2026-04-04') === '',
  '超過通知は金曜日以外は送らないべき'
);
context.isFridayJst_ = () => true;
assert(
  context.resolveScheduledNotifyType_(
    task,
    { ...notifySettings, notifyOnOverdue: false },
    stateRecord,
    '2026-04-03'
  ) === '',
  '超過通知は設定がOFFなら送らないべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    { ...notifySettings, notifyOnAdded: true },
    { ...stateRecord, first_seen_at: '2026-03-30 09:00:00' },
    '2026-03-30'
  ) === '本日追加',
  '追加通知は当日なら本日追加になるべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    { ...notifySettings, notifyOnAdded: true },
    { ...stateRecord, first_seen_at: '2026-03-29 21:00:00' },
    '2026-03-30'
  ) === '先日追加',
  '追加通知は当日以前なら先日追加になるべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    { ...notifySettings, notifyOnAdded: true },
    { ...stateRecord, first_seen_at: '2026-03-29 21:00:00', added_sent_at: '2026-03-30 08:00:00' },
    '2026-03-30'
  ) === '',
  '追加通知は送信済みなら再送しないべき'
);
assert(
  context.resolveScheduledNotifyType_(
    task,
    { ...notifySettings, notifyOnAdded: true },
    { ...stateRecord, first_seen_at: '2026-03-29 21:00:00', added_sent_at: '2026-03-30 08:00:00' },
    '2026-03-30',
    { ignoreSentState: true }
  ) === '先日追加',
  'ignoreSentState があれば追加通知も再送できるべき'
);

let validateInsertCount = 0;
context.getActiveSpreadsheet_ = () => ({
  getSheetByName() { return null; },
  insertSheet() {
    validateInsertCount += 1;
    return {};
  }
});
const missingSettingsResult = context.validateSettingsInternal_();
assert(missingSettingsResult.isValid === false, 'missing settings sheet should be invalid');
assert(/設定シートを初期化/.test(missingSettingsResult.errors[0]), 'missing settings sheet should prompt initialization');
assert(validateInsertCount === 0, 'validation should not create settings sheet');

function createStateSheetHarness(initialRows) {
  let headerRow = [
    'sheet_name',
    'task_col',
    'task_name',
    'deadline_ymd',
    'file_url',
    'snapshot_hash',
    'first_seen_at',
    'added_sent_at',
    'day5_sent_at',
    'day3_sent_at',
    'day1_sent_at',
    'same_day_sent_at',
    'overdue_sent_at',
    'last_seen_at'
  ];
  let dataRows = initialRows.map((row) => row.slice());
  let writeOps = [];

  return {
    sheet: {
      getLastRow() { return dataRows.length + 1; },
      getLastColumn() { return headerRow.length; },
      getMaxRows() { return Math.max(20, dataRows.length + 1); },
      getMaxColumns() { return headerRow.length; },
      insertRowsAfter() {},
      insertColumnsAfter() {},
      isSheetHidden() { return true; },
      hideSheet() {},
      getRange(row, col, numRows, numCols) {
        return {
          getDisplayValues() {
            if (row === 1 && col === 1) return [headerRow.slice(0, numCols)];
            return Array.from({ length: numRows }, (_, index) => {
              const line = dataRows[row - 2 + index] || new Array(headerRow.length).fill('');
              return line.slice(col - 1, col - 1 + numCols);
            });
          },
          getValues() {
            return Array.from({ length: numRows }, (_, index) => {
              const line = dataRows[row - 2 + index] || new Array(headerRow.length).fill('');
              return line.slice(col - 1, col - 1 + numCols);
            });
          },
          setValues(values) {
            writeOps.push({ type: 'set', row, col, numRows, numCols });
            if (row === 1 && col === 1) {
              headerRow = values[0].slice();
              return;
            }
            const startIndex = row - 2;
            while (dataRows.length < startIndex) {
              dataRows.push(new Array(headerRow.length).fill(''));
            }
            values.forEach((line, index) => {
              dataRows[startIndex + index] = line.slice();
            });
          },
          clearContent() {
            writeOps.push({ type: 'clear', row, col, numRows, numCols });
            if (row >= 2) {
              for (let rowIndex = 0; rowIndex < numRows; rowIndex++) {
                const targetIndex = row - 2 + rowIndex;
                if (!dataRows[targetIndex]) continue;
                for (let colIndex = 0; colIndex < numCols; colIndex++) {
                  dataRows[targetIndex][col - 1 + colIndex] = '';
                }
              }
            }
            return this;
          }
        };
      }
    },
    getWriteOps() { return writeOps.slice(); },
    getDataRows() { return dataRows.map((row) => row.slice()); }
  };
}

context.__documentPropertyStore.clear();
const singleStateHarness = createStateSheetHarness([[
  '4月',
  '5',
  '既存タスク',
  '2026-04-02',
  '',
  'existing-hash',
  '2026-03-30 09:00:00',
  '',
  '',
  '',
  '',
  '',
  '',
  '2026-03-30 09:00:00'
]]);
context.ensureStateSheet_ = () => singleStateHarness.sheet;
const singleStateAccess = context.loadSingleStateRecordAccess_('4月', 5);
assert(singleStateAccess.record.task_name === '既存タスク', 'single state access should load the target row');
assert(
  JSON.parse(context.__documentPropertyStore.get('state-row-index'))['4月|5'] === 2,
  'single state access should rebuild and persist the row index when missing'
);
context.upsertSingleTaskStateSnapshot_({
  stateKey: '4月|5',
  sheetName: '4月',
  taskCol: 5,
  taskName: '既存タスク更新',
  deadlineYmd: '2026-04-02',
  fileUrl: '',
  snapshotHash: 'updated-hash'
}, '2026-03-30 10:00:00');
assert(
  singleStateHarness.getWriteOps().some((op) => op.type === 'set' && op.row === 2 && op.numRows === 1),
  'single state upsert should update only one row'
);
const unchangedSingleWriteCount = singleStateHarness.getWriteOps().length;
context.upsertSingleTaskStateSnapshot_({
  stateKey: '4月|5',
  sheetName: '4月',
  taskCol: 5,
  taskName: '既存タスク更新',
  deadlineYmd: '2026-04-02',
  fileUrl: '',
  snapshotHash: 'updated-hash'
}, '2026-03-30 10:30:00');
assert(
  singleStateHarness.getWriteOps().length === unchangedSingleWriteCount,
  'single state upsert should not write when snapshot hash is unchanged'
);
context.clearSingleTaskStateSnapshot_('4月', 5);
assert(
  singleStateHarness.getDataRows()[0][2] === '' && singleStateHarness.getDataRows()[0][5] === '',
  'single state clear should blank the target row snapshot'
);

const flushHarness = createStateSheetHarness([
  ['4月', '5', 'タスクA', '2026-04-02', '', 'hash-a', '2026-03-30 09:00:00', '', '', '', '', '', '', '2026-03-30 09:00:00'],
  ['4月', '7', 'タスクB', '2026-04-03', '', 'hash-b', '2026-03-30 09:00:00', '', '', '', '', '', '', '2026-03-30 09:00:00']
]);
context.ensureStateSheet_ = () => flushHarness.sheet;
const stateStore = context.loadStateStore_();
const dirtyRecord = stateStore.records.get('4月|5');
dirtyRecord.task_name = 'タスクA更新';
context.saveStateRecord_(stateStore, dirtyRecord);
context.flushStateStore_(stateStore);
assert(
  flushHarness.getWriteOps().some((op) => op.type === 'set' && op.row === 2 && op.numRows === 1),
  'flushStateStore_ should update only the dirty existing row'
);
const unchangedWriteCount = flushHarness.getWriteOps().length;
context.upsertTaskStateSnapshot_(stateStore, {
  stateKey: '4月|5',
  sheetName: '4月',
  taskCol: 5,
  taskName: 'タスクA更新',
  deadlineYmd: '2026-04-02',
  fileUrl: '',
  snapshotHash: 'hash-a'
}, '2026-03-30 12:00:00');
context.flushStateStore_(stateStore);
assert(
  flushHarness.getWriteOps().length === unchangedWriteCount,
  'scheduled state upsert should not write when snapshot hash is unchanged'
);
const newRecord = context.createEmptyStateRecord_('4月', 9);
newRecord.task_name = '新規タスク';
newRecord.deadline_ymd = '2026-04-04';
newRecord.snapshot_hash = 'hash-c';
newRecord.first_seen_at = '2026-03-30 11:00:00';
newRecord.last_seen_at = '2026-03-30 11:00:00';
context.saveStateRecord_(stateStore, newRecord);
context.flushStateStore_(stateStore);
assert(
  flushHarness.getWriteOps().some((op) => op.type === 'set' && op.row === 4 && op.numRows === 1),
  'flushStateStore_ should append only the new dirty row'
);

let handleTaskUpsertCount = 0;
let handleTaskClearCount = 0;
context.__lockEvents = [];
context.getSettingsOrThrow_ = () => settings;
context.isTaskSourceSheetName_ = (name) => name !== '設定';
context.loadStateStore_ = () => { throw new Error('loadStateStore_ should not be called'); };
context.getTaskStateSnapshotForColumn_ = () => ({
  stateKey: '4月|5',
  sheetName: '4月',
  taskCol: 5,
  taskName: '追加タスク',
  deadlineYmd: '2026-04-02',
  fileUrl: '',
  snapshotHash: 'added-hash'
});
context.upsertSingleTaskStateSnapshot_ = () => { handleTaskUpsertCount += 1; };
context.clearSingleTaskStateSnapshot_ = () => { handleTaskClearCount += 1; };
context.handleTaskHeaderEdit({
  range: {
    getNumRows() { return 1; },
    getNumColumns() { return 1; },
    getSheet() { return { getName() { return 'toH'; } }; },
    getRow() { return 4; },
    getColumn() { return 5; }
  }
});
assert(handleTaskUpsertCount === 1, 'handleTaskHeaderEdit should update state snapshot');
assert(handleTaskClearCount === 0, 'handleTaskHeaderEdit should not clear when task is valid');
assert(context.__lockEvents.some((event) => event.type === 'try'), 'handleTaskHeaderEdit should acquire a document lock');

context.handleTaskHeaderEdit({
  range: {
    getNumRows() { return 1; },
    getNumColumns() { return 1; },
    getSheet() { return { getName() { return '設定'; } }; },
    getRow() { return 4; },
    getColumn() { return 5; }
  }
});
assert(handleTaskUpsertCount === 1, 'handleTaskHeaderEdit should ignore internal sheets');
assert(handleTaskClearCount === 0, 'handleTaskHeaderEdit should not clear for internal sheets');

context.getTaskStateSnapshotForColumn_ = () => null;
context.handleTaskHeaderEdit({
  range: {
    getNumRows() { return 1; },
    getNumColumns() { return 1; },
    getSheet() { return { getName() { return 'toH'; } }; },
    getRow() { return 4; },
    getColumn() { return 5; }
  }
});
assert(handleTaskClearCount === 1, 'handleTaskHeaderEdit should clear the target state when task becomes invalid');

let lazyMemberLoadCount = 0;
let immediateStateLoadCount = 0;
context.getSettingsOrThrow_ = () => ({
  slackWebhookUrl: 'https://hooks.slack.com/services/test/test/test',
  notifyOnAdded: false,
  notifyOnDay5: true,
  notifyOnDay3: false,
  notifyOnDay1: false,
  notifyOnSameDay: false
});
context.loadStateStore_ = () => ({
  records: new Map(),
  dirtyKeys: new Set(),
  persistedRowCount: 0,
  rowIndexMap: {},
  sheet: {}
});
context.scanTaskSheets_ = () => [];
context.clearUnseenTaskSnapshots_ = () => {};
context.flushStateStore_ = () => {};
context.loadMemberMap_ = () => {
  lazyMemberLoadCount += 1;
  return new Map([['田中太郎', 'U001']]);
};
const noCandidateResult = context.runScheduledNotifications();
assert(noCandidateResult.sent === false, 'scheduled notifications should report no send when there are no candidates');
assert(lazyMemberLoadCount === 0, 'scheduled notifications should not read the member sheet when there are no candidates');

context.loadStateStore_ = () => {
  immediateStateLoadCount += 1;
  return {
    records: new Map(),
    dirtyKeys: new Set(),
    persistedRowCount: 0,
    rowIndexMap: {},
    sheet: {}
  };
};
const noCandidatePreview = context.runImmediateNotificationPreview_();
assert(noCandidatePreview.sent === false, 'immediate preview should report no send when there are no candidates');
assert(immediateStateLoadCount === 0, 'immediate preview should not load state when there are no tasks');

let sentPayloadText = '';
let previewStateWriteTouched = false;
context.formatYmd_ = () => '2026-03-28';
context.formatTimestamp_ = () => '2026-03-28 09:00:00';
context.scanTaskSheets_ = () => [{
  stateKey: '4月|5',
  sheetName: '4月',
  taskCol: 5,
  taskName: '候補タスク',
  deadlineDate: new Date('2026-04-02T00:00:00Z'),
  deadlineYmd: '2026-04-02',
  fileUrl: '',
  incompleteAssignees: [{ name: '田中 太郎', mention: '田中 太郎' }],
  snapshotHash: 'candidate-hash'
}];
context.loadStateStore_ = () => ({
  records: new Map([
    ['4月|5', {
      sheet_name: '4月',
      task_col: '5',
      first_seen_at: '',
      added_sent_at: '',
      day5_sent_at: '',
      day3_sent_at: '',
      day1_sent_at: '',
      same_day_sent_at: '',
      overdue_sent_at: ''
    }]
  ]),
  dirtyKeys: new Set(),
  persistedRowCount: 0,
  rowIndexMap: {},
  sheet: {}
});
context.upsertTaskStateSnapshot_ = (_store, candidateTask) => ({
  record: {
    sheet_name: candidateTask.sheetName,
    task_col: String(candidateTask.taskCol),
    first_seen_at: '',
    added_sent_at: '',
    day5_sent_at: '',
    day3_sent_at: '',
    day1_sent_at: '',
    same_day_sent_at: '',
    overdue_sent_at: ''
  }
});
context.clearUnseenTaskSnapshots_ = () => { previewStateWriteTouched = true; };
context.flushStateStore_ = () => { previewStateWriteTouched = true; };
context.sendSlackMessage_ = (_url, payload) => {
  sentPayloadText = payload.text;
  return { ok: true, statusCode: 200 };
};
const candidateResult = context.runScheduledNotifications({ skipSentMark: true });
assert(candidateResult.sent === true, 'scheduled notifications should send when a candidate exists');
assert(lazyMemberLoadCount === 1, 'scheduled notifications should load the member map only after candidates are found');
assert(sentPayloadText.includes('<@U001>'), 'scheduled notification payload should resolve mentions after the deferred member load');
context.loadMemberMap_ = () => {
  lazyMemberLoadCount += 1;
  return new Map([['田中太郎', 'U001']]);
};
previewStateWriteTouched = false;
const previewResult = context.runImmediateNotificationPreview_();
assert(previewResult.sent === true, 'immediate preview should send when a candidate exists');
assert(previewStateWriteTouched === false, 'immediate preview should not mutate state');
assert(sentPayloadText.includes('<@U001>'), 'immediate preview should also resolve mentions after the deferred member load');

console.log('single-sheet-script tests passed');
