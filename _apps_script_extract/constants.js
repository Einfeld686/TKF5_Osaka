const APP_CONFIG = {
  TIMEZONE: 'Asia/Tokyo',
  MENU_NAME: '通知設定',
  SETTINGS_SHEET_NAME: '設定',
  SETTINGS_START_COLUMN: 2,
  SETTINGS_INIT_REQUIRED_MESSAGE: '設定シートが見つかりません。通知設定 > 設定シートを初期化 を実行してください。',
  TEMPLATE_SHEET_NAME: 'テンプレート',
  STATE_SHEET_NAME: '通知状態',
  STATE_ROW_INDEX_PROPERTY_KEY: 'state-row-index',
  TASK_STAFF_NAME_COLUMN: 4,
  TASK_START_COLUMN: 5,
  CHECKBOX_START_COLUMN: 5,
  TASK_NAME_ROW: 4,
  DEADLINE_ROW: 5,
  FILE_URL_ROW: 6,
  STAFF_START_ROW: 7,
  SLACK_MAX_BLOCKS_PER_MESSAGE: 45,
  SLACK_BATCH_INTERVAL_MS: 1100,
  LOCK_TIMEOUT_MS: 5000,
  MEMBER_CACHE_TTL_SECONDS: 600,
  MEMBER_CACHE_MAX_BYTES: 90 * 1024,
  DEFAULT_MEMBER_SHEET_ID: '1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY',
  DEFAULT_MEMBER_SHEET_NAME: '【6期】名簿',
  WEBHOOK_PATTERN: /^https:\/\/hooks\.slack\.com\/services\/.+/i
};

const SETTINGS_HEADERS = ['項目名', '値'];

const NOTIFY_TYPES = {
  ADDED: '追加時',
  ADDED_TODAY: '本日追加',
  ADDED_RECENT: '先日追加',
  DAY_5: '5日前',
  DAY_3: '3日前',
  DAY_1: '1日前',
  SAME_DAY: '当日',
  OVERDUE: '超過後'
};

const STATE_SENT_FIELD_BY_TYPE = {};
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.ADDED] = 'added_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.ADDED_TODAY] = 'added_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.ADDED_RECENT] = 'added_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.DAY_5] = 'day5_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.DAY_3] = 'day3_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.DAY_1] = 'day1_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.SAME_DAY] = 'same_day_sent_at';
STATE_SENT_FIELD_BY_TYPE[NOTIFY_TYPES.OVERDUE] = 'overdue_sent_at';

const NOTIFY_TYPE_ORDER = [
  NOTIFY_TYPES.ADDED_TODAY,
  NOTIFY_TYPES.ADDED_RECENT,
  NOTIFY_TYPES.DAY_5,
  NOTIFY_TYPES.DAY_3,
  NOTIFY_TYPES.DAY_1,
  NOTIFY_TYPES.SAME_DAY,
  NOTIFY_TYPES.OVERDUE
];

const STATE_HEADERS = [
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

const SETTINGS_DEFINITIONS = [
  {
    key: 'slackWebhookUrl',
    label: 'Slack通知先URL',
    inputType: 'TEXT',
    defaultValue: '',
    required: true
  },
  {
    key: 'memberSpreadsheetId',
    label: '名簿スプレッドシートID',
    inputType: 'TEXT',
    defaultValue: APP_CONFIG.DEFAULT_MEMBER_SHEET_ID,
    required: true
  },
  {
    key: 'memberSheetName',
    label: '名簿シート名',
    inputType: 'TEXT',
    defaultValue: APP_CONFIG.DEFAULT_MEMBER_SHEET_NAME,
    required: true
  },
  {
    key: 'memberNameColumnLetter',
    label: '氏名列',
    inputType: 'COLUMN',
    defaultValue: 'C',
    required: true
  },
  {
    key: 'memberSlackIdColumnLetter',
    label: 'Slack ID列',
    inputType: 'COLUMN',
    defaultValue: 'B',
    required: true
  },
  {
    key: 'scheduledTime',
    label: '定時通知時刻',
    inputType: 'TIME',
    defaultValue: '08:00',
    required: true
  },
  {
    key: 'notifyOnAdded',
    label: NOTIFY_TYPES.ADDED,
    inputType: 'TOGGLE',
    defaultValue: 'OFF',
    required: false
  },
  {
    key: 'notifyOnDay5',
    label: NOTIFY_TYPES.DAY_5,
    inputType: 'TOGGLE',
    defaultValue: 'OFF',
    required: false
  },
  {
    key: 'notifyOnDay3',
    label: NOTIFY_TYPES.DAY_3,
    inputType: 'TOGGLE',
    defaultValue: 'ON',
    required: false
  },
  {
    key: 'notifyOnDay1',
    label: NOTIFY_TYPES.DAY_1,
    inputType: 'TOGGLE',
    defaultValue: 'ON',
    required: false
  },
  {
    key: 'notifyOnSameDay',
    label: NOTIFY_TYPES.SAME_DAY,
    inputType: 'TOGGLE',
    defaultValue: 'ON',
    required: false
  },
  {
    key: 'notifyOnOverdue',
    label: NOTIFY_TYPES.OVERDUE,
    inputType: 'TOGGLE',
    defaultValue: 'ON',
    required: false
  }
];

const COLUMN_OPTIONS = buildColumnOptions_('AZ');
const TIME_OPTIONS = buildTimeOptions_(15);
const TOGGLE_OPTIONS = ['ON', 'OFF'];

function buildColumnOptions_(maxLetter) {
  const max = columnLetterToNumber_(maxLetter);
  const options = [];
  for (let i = 1; i <= max; i++) options.push(numberToColumnLetter_(i));
  return options;
}

function buildTimeOptions_(stepMinutes) {
  const options = [];
  for (let hour = 0; hour < 24; hour++) {
    for (let minute = 0; minute < 60; minute += stepMinutes) {
      options.push(
        ('0' + hour).slice(-2) + ':' + ('0' + minute).slice(-2)
      );
    }
  }
  return options;
}
