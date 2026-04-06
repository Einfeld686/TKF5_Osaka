const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const scriptDir = path.join(__dirname, '_apps_script_extract');
const files = ['utils.js', 'settings.js', 'main.js'];

function createPropertiesStore(backingMap) {
  return {
    getProperty(key) {
      return backingMap.has(key) ? backingMap.get(key) : null;
    },
    setProperty(key, value) {
      backingMap.set(key, String(value));
    },
    deleteProperty(key) {
      backingMap.delete(key);
    },
    getProperties() {
      const result = {};
      backingMap.forEach((value, key) => {
        result[key] = value;
      });
      return result;
    }
  };
}

function createMatrixSheet(rawMatrix, displayMatrix, name, tracker) {
  return {
    getName() { return name; },
    getLastRow() { return rawMatrix.length; },
    getLastColumn() { return rawMatrix[0].length; },
    getMaxRows() { return rawMatrix.length; },
    getMaxColumns() { return rawMatrix[0].length; },
    insertRowsAfter() {},
    insertColumnsAfter() {},
    setFrozenRows() { return this; },
    setColumnWidth() { return this; },
    deleteColumn() {},
    getRange(row, col, numRows = 1, numCols = 1) {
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
        },
        setValues(values) {
          values.forEach((line, rowIndex) => {
            line.forEach((value, colIndex) => {
              rawMatrix[row - 1 + rowIndex][col - 1 + colIndex] = value;
              displayMatrix[row - 1 + rowIndex][col - 1 + colIndex] = value == null ? '' : String(value);
            });
          });
          return this;
        },
        clearDataValidations() { return this; },
        clearContent() { return this; },
        setFontWeight() { return this; },
        setBackground() { return this; },
        setWrap() { return this; },
        setDataValidation() { return this; }
      };
    }
  };
}

const context = {
  console,
  Logger: { log() {} },
  __scriptPropertyStore: new Map(),
  __documentPropertyStore: new Map(),
  __lockEvents: [],
  __projectTriggers: [],
  __alerts: [],
  __toastMessages: [],
  __fetchCalls: [],
  __activeSpreadsheet: {
    getSheets() { return []; },
    getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
    getSheetByName() { return null; },
    insertSheet(name) {
      const raw = Array.from({ length: 20 }, () => Array(5).fill(''));
      const display = Array.from({ length: 20 }, () => Array(5).fill(''));
      const sheet = createMatrixSheet(raw, display, name);
      this.__insertedSheet = sheet;
      return sheet;
    },
    toast(message, title) {
      context.__toastMessages.push({ message, title });
    }
  },
  UrlFetchApp: {
    fetch(url, options) {
      context.__fetchCalls.push({ url, options });
      return {
        getResponseCode() { return 200; },
        getContentText() { return 'ok'; }
      };
    }
  },
  PropertiesService: {
    getScriptProperties() {
      return createPropertiesStore(context.__scriptPropertyStore);
    },
    getDocumentProperties() {
      return createPropertiesStore(context.__documentPropertyStore);
    }
  },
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
      return context.__activeSpreadsheet;
    },
    getUi() {
      return {
        alert(title, message) {
          context.__alerts.push({ title, message });
        },
        ButtonSet: { OK: 'OK' },
        createMenu() {
          return {
            addItem() { return this; },
            addSeparator() { return this; },
            addToUi() { return this; }
          };
        }
      };
    },
    newDataValidation() {
      return {
        requireValueInList() { return this; },
        setAllowInvalid() { return this; },
        build() { return { type: 'validation' }; }
      };
    },
    openById() {
      throw new Error('openById not mocked');
    }
  },
  ScriptApp: {
    EventType: { CLOCK: 'CLOCK', ON_EDIT: 'ON_EDIT' },
    getProjectTriggers() {
      return context.__projectTriggers.slice();
    },
    deleteTrigger(target) {
      context.__projectTriggers = context.__projectTriggers.filter((trigger) => trigger !== target);
    },
    newTrigger(handlerFunction) {
      const trigger = {
        _handlerFunction: handlerFunction,
        _eventType: '',
        _hour: null,
        _minute: null,
        _spreadsheet: null,
        getEventType() { return this._eventType; },
        getHandlerFunction() { return this._handlerFunction; }
      };
      return {
        timeBased() {
          trigger._eventType = context.ScriptApp.EventType.CLOCK;
          return this;
        },
        inTimezone(timezone) {
          trigger._timezone = timezone;
          return this;
        },
        atHour(hour) {
          trigger._hour = hour;
          return this;
        },
        everyDays(days) {
          trigger._everyDays = days;
          return this;
        },
        nearMinute(minute) {
          trigger._minute = minute;
          return this;
        },
        forSpreadsheet(spreadsheet) {
          trigger._spreadsheet = spreadsheet;
          return this;
        },
        onEdit() {
          trigger._eventType = context.ScriptApp.EventType.ON_EDIT;
          return this;
        },
        create() {
          context.__projectTriggers.push(trigger);
          return trigger;
        }
      };
    }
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

assert(context.columnLetterToNumber_('AZ') === 52, 'AZ should map to 52');
assert(context.numberToColumnLetter_(52) === 'AZ', '52 should map to AZ');
assert(context.diffDaysBetweenYmd_('2026-03-25', '2026-03-30') === 5, 'diff should be 5');
assert(
  context.extractSpreadsheetId_('https://docs.google.com/spreadsheets/d/1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY/edit') === '1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY',
  'spreadsheet URL should be normalized to id'
);
let openedSpreadsheetId = '';
const fallbackSpreadsheet = { getUrl() { return 'https://docs.google.com/spreadsheets/d/fallback-sheet-id/edit'; } };
context.__scriptPropertyStore.set('notifications:bound-spreadsheet-id', 'fallback-sheet-id');
context.__activeSpreadsheet = null;
context.SpreadsheetApp.openById = (spreadsheetId) => {
  openedSpreadsheetId = spreadsheetId;
  return fallbackSpreadsheet;
};
assert(context.getActiveSpreadsheet_() === fallbackSpreadsheet, 'getActiveSpreadsheet_ should fall back to stored spreadsheet id');
assert(openedSpreadsheetId === 'fallback-sheet-id', 'fallback spreadsheet id should be used with openById');
context.__scriptPropertyStore.clear();
context.__activeSpreadsheet = {
  getSheets() { return []; },
  getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
  getSheetByName() { return null; },
  toast(message, title) {
    context.__toastMessages.push({ message, title });
  }
};
assert(context.isTaskSourceSheetName_('4月') === true, '4月 should be treated as a task source sheet');
assert(context.isTaskSourceSheetName_('通知状態') === false, 'legacy state sheet should be excluded');
assert(context.parseScheduledTime_('8:00').normalized === '08:00', '8:00 should normalize');
assert(context.parseScheduledTime_('08:10') == null, '08:10 should be invalid');

const materializedSettings = context.materializeSettings_({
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
assert(materializedSettings.memberSpreadsheetId === 'spreadsheet-id', 'member spreadsheet should be normalized to id');
assert(materializedSettings.notifyOnAdded === true, 'notifyOnAdded should parse from ON');
assert(materializedSettings.notifyOnDay5 === false, 'notifyOnDay5 should parse from OFF');
assert(materializedSettings.taskStartColumn === 5, 'task layout should remain fixed');

let memberOpenByIdCount = 0;
let memberRangeCalls = [];
context.SpreadsheetApp.openById = () => {
  memberOpenByIdCount += 1;
  return {
    getSheetByName() {
      return {
        getLastRow() { return 3; },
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
const memberMap = context.loadMemberMap_({
  memberSpreadsheetId: 'member-spreadsheet',
  memberSheetName: '名簿',
  memberNameColumn: 3,
  memberSlackIdColumn: 2
});
assert(memberMap.get('田中太郎') === 'U001', 'member map should load slack id');
assert(memberOpenByIdCount === 1, 'member sheet should be opened once');
assert(
  memberRangeCalls.some((call) => call.col === 3 && call.numCols === 1) &&
  memberRangeCalls.some((call) => call.col === 2 && call.numCols === 1),
  'member map should read only the required columns'
);

const settings = {
  ...materializedSettings,
  taskStaffNameColumn: 4
};
const sparseRawValues = [
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '', '', '', ''],
  ['', '', '', '', '入口面談スライドへのスライド挿入', '', '後輩への連絡', ''],
  ['', '', '', '', new Date('2026-04-07T00:00:00Z'), '', new Date('2026-04-05T00:00:00Z'), ''],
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
const sparseCalls = [];
const sparseSheet = createMatrixSheet(sparseRawValues, sparseDisplayValues, '4月', sparseCalls);
const scannedTasks = context.scanTasksFromSheet_(sparseSheet, settings);
assert(scannedTasks.length === 2, 'scanTasksFromSheet_ should detect active task columns only');
assert(scannedTasks[0].incompleteAssigneeNames.length === 2, 'scanTasksFromSheet_ should keep incomplete assignees');
assert(
  sparseCalls.some((call) => call.row === 7 && call.col === 5 && call.numCols === 1) &&
  sparseCalls.some((call) => call.row === 7 && call.col === 7 && call.numCols === 1),
  'scanTasksFromSheet_ should read checkbox ranges in contiguous segments'
);

context.applyMentionLabelsToGroupedTasks_({
  '3日前': [scannedTasks[0]]
}, new Map([
  ['田中太郎', 'U001'],
  ['鈴木一郎', 'U002']
]));
const scheduledPayload = context.buildScheduledMessages_({
  '3日前': [scannedTasks[0]]
})[0];
assert(scheduledPayload.text.includes(':bell: 定時通知'), 'scheduled text should include the header');
assert(scheduledPayload.text.includes(':date: 3日前'), 'scheduled text should include the notify type heading');
assert(scheduledPayload.text.includes('<@U001>'), 'scheduled text should include resolved mentions');
assert(
  scheduledPayload.blocks.some((block) =>
    block.type === 'actions' &&
    block.elements.some((element) => element.text && element.text.text === 'お仕事管理シートを開く')
  ),
  'scheduled blocks should include the spreadsheet button'
);
const manyAssigneesTask = {
  ...scannedTasks[0],
  incompleteAssignees: Array.from({ length: 220 }, (_, index) => ({
    name: '担当者' + index,
    mention: '<@U' + String(index).padStart(6, '0') + '>'
  }))
};
const manyAssigneesPayload = context.buildTaskPayload_(manyAssigneesTask);
assert(
  manyAssigneesPayload.blocks
    .filter((block) => block.type === 'section')
    .every((block) => block.text.text.length <= 3000),
  'task payload should split long assignee lists into valid Slack section block lengths'
);

context.__scriptPropertyStore.clear();
context.__fetchCalls = [];
context.__activeSpreadsheet = {
  getSheets() { return [sparseSheet]; },
  getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
  getSheetByName() { return null; },
  toast(message, title) { context.__toastMessages.push({ message, title }); }
};
context.getSettingsOrThrow_ = () => ({
  ...settings,
  slackWebhookUrl: 'https://hooks.slack.com/services/test/test/test',
  notifyOnAdded: true,
  notifyOnDay5: false,
  notifyOnDay3: false,
  notifyOnDay1: false,
  notifyOnSameDay: false,
  notifyOnOverdue: true
});
context.SpreadsheetApp.openById = () => ({
  getSheetByName() {
    return {
      getLastRow() { return 3; },
      getRange(_row, col) {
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
});
let scheduledResult = context.runScheduledNotifications();
assert(scheduledResult.sent === false, 'first scheduled run should not send existing tasks as added');
assert(context.__scriptPropertyStore.get('notifications:known-initialized') === '1', 'first scheduled run should initialize known-task tracking');
assert(context.__fetchCalls.length === 0, 'first scheduled run should not call Slack when no candidates exist');

scheduledResult = context.runScheduledNotifications();
assert(scheduledResult.sent === false, 'same tasks should stay silent after initialization');

const newTaskRawValues = sparseRawValues.map((row) => row.slice());
const newTaskDisplayValues = sparseDisplayValues.map((row) => row.slice());
newTaskRawValues[3][4] = '新規タスク';
newTaskDisplayValues[3][4] = '新規タスク';
const newTaskSheet = createMatrixSheet(newTaskRawValues, newTaskDisplayValues, '4月');
context.__activeSpreadsheet = {
  getSheets() { return [newTaskSheet]; },
  getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
  getSheetByName() { return null; },
  toast() {}
};
context.__fetchCalls = [];
scheduledResult = context.runScheduledNotifications();
assert(scheduledResult.sent === true, 'a new task after initialization should be sent as added');
assert(context.__fetchCalls.length === 1, 'scheduled run should send one Slack payload');
assert(
  JSON.parse(context.__fetchCalls[0].options.payload).text.includes(':date: 追加時'),
  'added notifications should be grouped under 追加時'
);

const propertySnapshot = JSON.stringify(Array.from(context.__scriptPropertyStore.entries()).sort());
context.getSettingsOrThrow_ = () => ({
  ...settings,
  slackWebhookUrl: 'https://hooks.slack.com/services/test/test/test',
  notifyOnAdded: false,
  notifyOnDay5: false,
  notifyOnDay3: false,
  notifyOnDay1: true,
  notifyOnSameDay: false,
  notifyOnOverdue: true
});
context.__activeSpreadsheet = {
  getSheets() { return [sparseSheet]; },
  getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
  getSheetByName() { return null; },
  toast() {}
};
context.__fetchCalls = [];
const previewResult = context.sendImmediateNotification();
assert(previewResult.sent === true, 'immediate notification should send current candidates');
assert(
  JSON.stringify(Array.from(context.__scriptPropertyStore.entries()).sort()) === propertySnapshot,
  'immediate notification should not mutate ScriptProperties state'
);

context.__projectTriggers = [
  {
    getEventType() { return context.ScriptApp.EventType.ON_EDIT; },
    getHandlerFunction() { return 'handleTaskHeaderEdit'; }
  },
  {
    getEventType() { return context.ScriptApp.EventType.CLOCK; },
    getHandlerFunction() { return 'DailyChecks'; }
  },
  {
    getEventType() { return context.ScriptApp.EventType.CLOCK; },
    getHandlerFunction() { return 'runScheduledNotifications'; }
  },
  {
    getEventType() { return context.ScriptApp.EventType.CLOCK; },
    getHandlerFunction() { return 'otherHandler'; }
  }
];
context.__alerts = [];
context.getSettingsOrThrow_ = () => ({
  ...settings,
  scheduledTime: '08:00',
  scheduledTimeParts: { hour: 8, minute: 0, normalized: '08:00' }
});
const triggerResult = context.createNotificationTriggers();
assert(triggerResult.scheduledTime === '08:00', 'createNotificationTriggers should return the configured time');
assert(
  context.__projectTriggers.some((trigger) =>
    trigger.getEventType() === context.ScriptApp.EventType.CLOCK &&
    trigger.getHandlerFunction() === 'runScheduledNotifications'
  ),
  'createNotificationTriggers should recreate the scheduled trigger'
);
assert(
  !context.__projectTriggers.some((trigger) =>
    trigger.getEventType() === context.ScriptApp.EventType.ON_EDIT &&
    trigger.getHandlerFunction() === 'handleTaskHeaderEdit'
  ),
  'createNotificationTriggers should remove the legacy onEdit trigger'
);
assert(
  !context.__projectTriggers.some((trigger) =>
    trigger.getEventType() === context.ScriptApp.EventType.CLOCK &&
    trigger.getHandlerFunction() === 'DailyChecks'
  ),
  'createNotificationTriggers should remove the legacy DailyChecks trigger'
);
assert(
  context.__alerts[0].message.includes('この操作はトリガー作成のみを行います。'),
  'createNotificationTriggers should explain that it only creates triggers'
);

let deletedLegacySheet = null;
const legacySheet = { getName() { return '通知状態'; } };
context.__activeSpreadsheet = {
  getSheets() { return []; },
  getUrl() { return 'https://docs.google.com/spreadsheets/d/mock-sheet/edit'; },
  getSheetByName(name) {
    return name === '通知状態' ? legacySheet : null;
  },
  deleteSheet(sheet) {
    deletedLegacySheet = sheet;
  },
  toast() {}
};
context.onOpen();
assert(deletedLegacySheet === legacySheet, 'onOpen should delete the legacy 通知状態 sheet when present');

console.log('single-sheet-script tests passed');
