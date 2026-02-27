const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { printLog, printSlack } = require('./display');

// モックデータのロード
const MOCK_DIR = path.join(__dirname, '../mock');
const configData = JSON.parse(fs.readFileSync(path.join(MOCK_DIR, 'config.json'), 'utf8'));
const tasksData = JSON.parse(fs.readFileSync(path.join(MOCK_DIR, 'tasks.json'), 'utf8'));
const membersData = JSON.parse(fs.readFileSync(path.join(MOCK_DIR, 'members.json'), 'utf8'));
const queueData = JSON.parse(fs.readFileSync(path.join(MOCK_DIR, 'queue.json'), 'utf8'));
const slackRequests = [];
const slackFetchResponses = [];
const spreadsheetStore = new Map();
const triggerStore = [];
const menuStore = [];
const sidebarStore = [];
const toastStore = [];
const alertStore = [];
const propertyStore = new Map();
const cacheStore = new Map();
const driveFolderStore = new Map();
const driveFileStore = new Map();
const documentStore = new Map();
let documentSeq = 1;
const metrics = {
    openById: 0,
    setValue: 0,
    setValues: 0,
    setValueBySheet: {},
    setValuesBySheet: {}
};

function incrementCounter(map, key) {
    const name = String(key || '');
    map[name] = (map[name] || 0) + 1;
}

function isSheetName_(actual, canonical, legacyNames) {
    const current = String(actual || '');
    const candidates = new Set();
    if (canonical) candidates.add(String(canonical));
    (legacyNames || []).forEach((name) => {
        if (name) candidates.add(String(name));
    });
    return candidates.has(current);
}

function toBoolCell_(value) {
    if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
    return value == null ? '' : value;
}

function mapConfigHeaderToMockKey_(header) {
    if (typeof CONFIG_HEADERS === 'undefined') return String(header || '');
    const table = {};
    table[CONFIG_HEADERS.ENABLED] = 'enabled';
    table[CONFIG_HEADERS.SITE_CODE] = 'site_code';
    table[CONFIG_HEADERS.SPREADSHEET_URL] = 'spreadsheet_url';
    table[CONFIG_HEADERS.TASK_SHEET_NAME] = 'task_sheet';
    table[CONFIG_HEADERS.TASK_SHEET_ID] = 'task_sheet_id';
    table[CONFIG_HEADERS.MEMBERS_SHEET_NAME] = 'members_sheet';
    table[CONFIG_HEADERS.MEMBERS_SHEET_ID] = 'members_sheet_id';
    table[CONFIG_HEADERS.SLACK_WEBHOOK] = 'slack_webhook';
    table[CONFIG_HEADERS.MODE] = 'mode';
    table[CONFIG_HEADERS.NOTIFY_TIMING] = 'notify_timing';
    table[CONFIG_HEADERS.STATUS] = 'status';
    table[CONFIG_HEADERS.LAST_UPDATED] = 'last_updated';
    return table[header] || String(header || '');
}

function mapQueueHeaderToMockKey_(header) {
    if (typeof QUEUE_HEADERS === 'undefined') return String(header || '');
    const table = {};
    table[QUEUE_HEADERS.KEY] = 'key';
    table[QUEUE_HEADERS.STATUS] = 'status';
    table[QUEUE_HEADERS.RULE_ID] = 'rule_id';
    table[QUEUE_HEADERS.SOURCE_TYPE] = 'source_type';
    table[QUEUE_HEADERS.ENTITY_KEY] = 'entity_key';
    table[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = 'scheduled_for_ymd';
    table[QUEUE_HEADERS.SITE_CODE] = 'site_code';
    table[QUEUE_HEADERS.SPREADSHEET_ID] = 'spreadsheet_id';
    table[QUEUE_HEADERS.SHEET_NAME] = 'sheet_name';
    table[QUEUE_HEADERS.STAFF_NAME] = 'staff_name';
    table[QUEUE_HEADERS.STAFF_SLACK_ID] = 'staff_slack_id';
    table[QUEUE_HEADERS.TASK_NAME] = 'task_name';
    table[QUEUE_HEADERS.DEADLINE_ISO] = 'deadline_iso';
    table[QUEUE_HEADERS.FILE_URL] = 'file_url';
    table[QUEUE_HEADERS.CELL_A1] = 'cell_a1';
    table[QUEUE_HEADERS.CELL_LINK] = 'cell_link';
    table[QUEUE_HEADERS.REASON] = 'reason';
    table[QUEUE_HEADERS.WEBHOOK] = 'slack_webhook';
    table[QUEUE_HEADERS.DESTINATION_TYPE] = 'destination_type';
    table[QUEUE_HEADERS.DESTINATION_ID] = 'destination_id';
    table[QUEUE_HEADERS.SLACK_CHANNEL_ID] = 'slack_channel_id';
    table[QUEUE_HEADERS.SLACK_MESSAGE_TS] = 'slack_message_ts';
    table[QUEUE_HEADERS.TEMPLATE_ID] = 'template_id';
    table[QUEUE_HEADERS.PRIORITY] = 'priority';
    table[QUEUE_HEADERS.TAGS] = 'tags';
    table[QUEUE_HEADERS.ESCALATION_STAGE] = 'escalation_stage';
    table[QUEUE_HEADERS.SNOOZE_UNTIL] = 'snooze_until';
    table[QUEUE_HEADERS.CREATED_AT] = 'created_at';
    table[QUEUE_HEADERS.SENT_AT] = 'sent_at';
    table[QUEUE_HEADERS.ATTEMPT_COUNT] = 'attempt_count';
    table[QUEUE_HEADERS.RETRY_COUNT] = 'retry_count';
    table[QUEUE_HEADERS.NEXT_RETRY_AT] = 'next_retry_at';
    table[QUEUE_HEADERS.LAST_ATTEMPT_AT] = 'last_attempt_at';
    table[QUEUE_HEADERS.LAST_ERROR] = 'last_error';
    table[QUEUE_HEADERS.DEAD_LETTER_AT] = 'dead_letter_at';
    return table[header] || String(header || '');
}

// Utilities Mock
global.Utilities = {
    formatDate: (date, tz, fmt) => {
        // 簡易的な実装: yyyy-MM-dd のみ対応
        const d = new Date(date);
        if (fmt === 'yyyy-MM-dd HH:mm:ss') {
            const pad = (n) => String(n).padStart(2, '0');
            return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
        }
        return d.toISOString().split('T')[0];
    },
    sleep: (ms) => { /* no-op */ },
    computeHmacSha256Signature: (value, key) => {
        const text = String(value == null ? '' : value);
        const secret = String(key == null ? '' : key);
        const digest = crypto.createHmac('sha256', secret).update(text).digest();
        return Array.from(digest.values());
    }
};

// UrlFetchApp Mock
global.UrlFetchApp = {
    fetch: (url, params) => {
        printLog('API', 'UrlFetchApp.fetch called');
        const payload = params && params.payload ? JSON.parse(params.payload) : {};
        slackRequests.push({ url, payload, params });

        const next = slackFetchResponses.length > 0 ? slackFetchResponses.shift() : null;
        if (next && next.throwError) {
            throw new Error(String(next.throwError));
        }
        if (next && next.error) {
            throw new Error(String(next.error));
        }

        const code = (next && Number(next.code)) || 200;
        let body = (next && next.body != null) ? String(next.body) : 'ok';
        if (!next && url.includes('/api/chat.postMessage')) {
            body = JSON.stringify({
                ok: true,
                channel: payload.channel || 'C-MOCK',
                ts: String(Date.now() / 1000)
            });
        } else if (!next && url.includes('/api/chat.update')) {
            body = JSON.stringify({
                ok: true,
                channel: payload.channel || 'C-MOCK',
                ts: payload.ts || String(Date.now() / 1000)
            });
        } else if (!next && url.includes('/api/auth.test')) {
            body = JSON.stringify({ ok: true, user_id: 'U_MOCK_BOT' });
        }
        if (url.includes('slack.com')) {
            printSlack(payload);
        }
        return {
            getResponseCode: () => code,
            getContentText: () => body
        };
    }
};

// Sheet Mock
class SheetMock {
    constructor(name, data) {
        this.name = name;
        this.data = data; // 2D array representation
        this.validations = [];
        this.maxRows = Math.max(this.data.length, 1000);
        this.hiddenColumns = [];
        this.frozenRows = 0;
        this.columnWidths = {};
        this.notes = [];
        this.protections = [];
        this.conditionalFormatRules = [];
        this.backgrounds = {};
        this.fontColors = {};
        this.fontWeights = {};
        this.sheetHidden = false;
    }

    getName() { return this.name; }
    setName(name) {
        this.name = String(name || '');
        return this;
    }
    getSheetId() { return 12345; } // dummy
    getLastRow() { return this.data.length; }
    getLastColumn() { return this.data.reduce((max, row) => Math.max(max, row.length), 0); }
    getMaxRows() { return this.maxRows; }
    hideColumns(col, numCols = 1) {
        this.hiddenColumns.push({ col, numCols });
    }
    setFrozenRows(numRows) { this.frozenRows = numRows; }
    setColumnWidth(col, width) { this.columnWidths[col] = width; }
    hideSheet() {
        this.sheetHidden = true;
        return this;
    }
    showSheet() {
        this.sheetHidden = false;
        return this;
    }
    isSheetHidden() {
        return this.sheetHidden;
    }
    setConditionalFormatRules(rules) { this.conditionalFormatRules = rules || []; }
    getConditionalFormatRules() { return this.conditionalFormatRules.slice(); }
    getProtections() { return this.protections.slice(); }

    _ensureSize(row, col) {
        while (this.data.length < row) this.data.push([]);
        const targetRow = this.data[row - 1];
        while (targetRow.length < col) targetRow.push('');
        if (row > this.maxRows) this.maxRows = row;
    }

    getRange(row, col, numRows = 1, numCols = 1) {
        return new RangeMock(this, row, col, numRows, numCols);
    }

    getDataRange() {
        return new RangeMock(this, 1, 1, this.getLastRow(), this.getLastColumn());
    }
}

// Range Mock
class RangeMock {
    constructor(sheet, row, col, numRows, numCols) {
        this.sheet = sheet;
        this.row = row;
        this.col = col;
        this.numRows = numRows;
        this.numCols = numCols;
    }

    getRow() { return this.row; }
    getColumn() { return this.col; }
    getSheet() { return this.sheet; }

    getValue() {
        const r = this.sheet.data[this.row - 1];
        return r ? r[this.col - 1] : '';
    }

    getValues() {
        const res = [];
        for (let i = 0; i < this.numRows; i++) {
            const r = this.sheet.data[this.row - 1 + i] || [];
            const rowData = [];
            for (let j = 0; j < this.numCols; j++) {
                rowData.push(r[this.col - 1 + j]);
            }
            res.push(rowData);
        }
        return res;
    }

    getDisplayValue() { return String(this.getValue()); }
    getDisplayValues() { return this.getValues().map(r => r.map(c => String(c))); }

    setValue(val) {
        printLog('Sheet', `SetValue [${this.sheet.name}] ${val}`);
        metrics.setValue += 1;
        incrementCounter(metrics.setValueBySheet, this.sheet.name);
        this.sheet._ensureSize(this.row, this.col);
        this.sheet.data[this.row - 1][this.col - 1] = val;
    }

    setValues(values) {
        printLog('Sheet', `SetValues [${this.sheet.name}] (${values.length} rows)`);
        metrics.setValues += 1;
        incrementCounter(metrics.setValuesBySheet, this.sheet.name);
        for (let i = 0; i < values.length; i++) {
            const rowValues = values[i] || [];
            for (let j = 0; j < rowValues.length; j++) {
                const r = this.row + i;
                const c = this.col + j;
                this.sheet._ensureSize(r, c);
                this.sheet.data[r - 1][c - 1] = rowValues[j];
            }
        }
    }

    setDataValidation(rule) {
        this.sheet.validations.push({
            row: this.row,
            col: this.col,
            numRows: this.numRows,
            numCols: this.numCols,
            rule
        });
    }
    clearDataValidations() {
        this.sheet.validations = this.sheet.validations.filter(v => {
            const rowOverlap = !(v.row + v.numRows - 1 < this.row || this.row + this.numRows - 1 < v.row);
            const colOverlap = !(v.col + v.numCols - 1 < this.col || this.col + this.numCols - 1 < v.col);
            return !(rowOverlap && colOverlap);
        });
        return this;
    }
    setNotes(values) {
        this.sheet.notes.push({
            row: this.row,
            col: this.col,
            numRows: this.numRows,
            numCols: this.numCols,
            values
        });
    }
    setNote(value) {
        this.setNotes([[value]]);
    }
    setBackground(color) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                this.sheet._ensureSize(r, c);
                this.sheet.backgrounds[`${r}:${c}`] = color;
            }
        }
        return this;
    }
    setBackgrounds(colors) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                const color = colors && colors[i] ? colors[i][j] : '';
                this.sheet._ensureSize(r, c);
                this.sheet.backgrounds[`${r}:${c}`] = color;
            }
        }
        return this;
    }
    setFontColor(color) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                this.sheet._ensureSize(r, c);
                this.sheet.fontColors[`${r}:${c}`] = color;
            }
        }
        return this;
    }
    setFontColors(colors) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                const color = colors && colors[i] ? colors[i][j] : '';
                this.sheet._ensureSize(r, c);
                this.sheet.fontColors[`${r}:${c}`] = color;
            }
        }
        return this;
    }
    setFontWeight(weight) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                this.sheet._ensureSize(r, c);
                this.sheet.fontWeights[`${r}:${c}`] = weight;
            }
        }
        return this;
    }
    setFontWeights(weights) {
        for (let i = 0; i < this.numRows; i++) {
            for (let j = 0; j < this.numCols; j++) {
                const r = this.row + i;
                const c = this.col + j;
                const weight = weights && weights[i] ? weights[i][j] : '';
                this.sheet._ensureSize(r, c);
                this.sheet.fontWeights[`${r}:${c}`] = weight;
            }
        }
        return this;
    }
    protect() {
        const protection = {
            row: this.row,
            col: this.col,
            numRows: this.numRows,
            numCols: this.numCols,
            description: '',
            warningOnly: false,
            setDescription(value) { this.description = value; return this; },
            setWarningOnly(value) { this.warningOnly = !!value; return this; },
            getDescription() { return this.description; },
            getEditors() { return []; },
            removeEditors() { return this; },
            remove() {
                const idx = this._sheet.protections.indexOf(this);
                if (idx >= 0) this._sheet.protections.splice(idx, 1);
            },
            _sheet: this.sheet
        };
        this.sheet.protections.push(protection);
        return protection;
    }

    getA1Notation() {
        const colStr = String.fromCharCode(64 + this.col); // 簡易: A-Zのみ
        return `${colStr}${this.row}`;
    }
}

// Spreadsheet Mock
class SpreadsheetMock {
    constructor(id, url) {
        this.id = id;
        this.url = url;
        this.name = id;
        this.sheets = new Map();
        this.activeSheet = null;
        this.activeRange = null;
    }

    getId() { return this.id; }
    getUrl() { return this.url; }
    getName() { return this.name; }
    toast(msg, title, seconds) {
        toastStore.push({
            spreadsheetId: this.id,
            message: String(msg == null ? '' : msg),
            title: String(title == null ? '' : title),
            seconds: Number(seconds || 0)
        });
        const label = title ? ` [${title}]` : '';
        printLog('Toast', `${msg}${label}`);
    }
    setActiveSheet(sheet) {
        this.activeSheet = sheet || null;
        return sheet;
    }
    setActiveRange(range) {
        this.activeRange = range || null;
        if (range && typeof range.getSheet === 'function') this.activeSheet = range.getSheet();
        return range;
    }
    getActiveRange() {
        return this.activeRange;
    }

    getSheetByName(name) {
        if (this.sheets.has(name)) return this.sheets.get(name);

        for (const [key, sheet] of this.sheets.entries()) {
            if (sheet && typeof sheet.getName === 'function' && sheet.getName() === name) {
                if (key !== name) this.sheets.set(name, sheet);
                return sheet;
            }
        }

        const configName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.CONFIG) ? SHEET_NAMES.CONFIG : 'Config';
        const rulesName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.RULES) ? SHEET_NAMES.RULES : 'Rules';
        const eventsName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.EVENTS) ? SHEET_NAMES.EVENTS : 'Events';
        const queueName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.QUEUE) ? SHEET_NAMES.QUEUE : 'Queue';
        const outboxName = (typeof SHEET_NAMES !== 'undefined' && SHEET_NAMES.OUTBOX) ? SHEET_NAMES.OUTBOX : 'Outbox';

        if (this.sheets.has(configName) && isSheetName_(name, configName, ['Config'])) {
            const sh = this.sheets.get(configName);
            this.sheets.set(name, sh);
            return sh;
        }
        if (this.sheets.has(queueName) && isSheetName_(name, queueName, ['Queue'])) {
            const sh = this.sheets.get(queueName);
            this.sheets.set(name, sh);
            return sh;
        }
        if (this.sheets.has(outboxName) && isSheetName_(name, outboxName, ['Outbox'])) {
            const sh = this.sheets.get(outboxName);
            this.sheets.set(name, sh);
            return sh;
        }

        // Config Sheet
        if (isSheetName_(name, configName, ['Config'])) {
            // JSONから2次元配列へ変換
            const headers = (typeof CONFIG_HEADERS !== 'undefined')
                ? Object.values(CONFIG_HEADERS)
                : [
                    'enabled',
                    'site_code',
                    'spreadsheet_url',
                    'task_sheet',
                    'task_sheet_id',
                    'members_sheet',
                    'members_sheet_id',
                    'slack_webhook',
                    'mode',
                    'notify_timing',
                    'status',
                    'last_updated'
                ];
            const data = [headers];
            configData.forEach(c => {
                data.push(headers.map((header) => {
                    const key = mapConfigHeaderToMockKey_(header);
                    return toBoolCell_(c[key]);
                }));
            });
            const sh = new SheetMock(configName, data);
            this.sheets.set(configName, sh);
            if (name !== configName) this.sheets.set(name, sh);
            return sh;
        }

        // Tasks Sheet
        if (name === 'Tasks') {
            // tasks.json からマトリクス構築
            // Layout based on constants.gs: TASK_SHEET_LAYOUT
            const layout = (typeof TASK_SHEET_LAYOUT !== 'undefined' && TASK_SHEET_LAYOUT)
                ? TASK_SHEET_LAYOUT
                : {};
            const taskNameRow = Number(layout.TASK_NAME_ROW || 4);
            const deadlineRow = Number(layout.DEADLINE_ROW || 5);
            const fileUrlRow = Number(layout.FILE_URL_ROW || 6);
            const staffStartRow = Number(layout.STAFF_START_ROW || 7);

            const maxCols = 4 + tasksData.taskNames.length; // Staff Col(4) + Tasks
            const data = [];
            const makeBlankRow = () => new Array(maxCols).fill('');
            const ensureRow = (rowNum) => {
                const row = Math.max(1, Number(rowNum || 1));
                while (data.length < row) data.push(makeBlankRow());
                return data[row - 1];
            };

            // タスク定義行
            const taskRow = ensureRow(taskNameRow);
            tasksData.taskNames.forEach((n, i) => taskRow[4 + i] = n);
            const deadlineRowValues = ensureRow(deadlineRow);
            tasksData.deadlines.forEach((d, i) => deadlineRowValues[4 + i] = new Date(d));
            const fileRow = ensureRow(fileUrlRow);
            tasksData.fileUrls.forEach((u, i) => fileRow[4 + i] = u);

            // 担当者行
            while (data.length < staffStartRow - 1) data.push(makeBlankRow());
            tasksData.staffs.forEach(staff => {
                const row = makeBlankRow();
                row[3] = staff.name; // Col 4 (index 3)
                staff.checks.forEach((chk, i) => row[4 + i] = chk);
                data.push(row);
            });

            const sh = new SheetMock(name, data);
            this.sheets.set(name, sh);
            return sh;
        }

        // Members Sheet
        if (name === 'Members') {
            // 1: Header
            const data = [['Name', 'SlackID', 'Role']];
            membersData.forEach(m => {
                data.push([m.name, m.slack_id, '']);
            });
            const sh = new SheetMock(name, data);
            this.sheets.set(name, sh);
            return sh;
        }

        // Queue Sheet
        if (isSheetName_(name, queueName, ['Queue'])) {
            const headers = (typeof QUEUE_HEADERS !== 'undefined')
                ? Object.values(QUEUE_HEADERS)
                : [
                    'key',
                    'status',
                    'rule_id',
                    'source_type',
                    'entity_key',
                    'scheduled_for_ymd',
                    'site_code',
                    'spreadsheet_id',
                    'sheet_name',
                    'staff_name',
                    'staff_slack_id',
                    'task_name',
                    'deadline_iso',
                    'file_url',
                    'cell_a1',
                    'cell_link',
                    'reason',
                    'slack_webhook',
                    'template_id',
                    'created_at',
                    'sent_at',
                    'attempt_count',
                    'last_attempt_at',
                    'last_error',
                    'dead_letter_at'
                ];
            const data = [headers];
            queueData.forEach(q => {
                data.push(headers.map((header) => {
                    const key = mapQueueHeaderToMockKey_(header);
                    return q[key] || '';
                }));
            });
            const sh = new SheetMock(queueName, data);
            this.sheets.set(queueName, sh);
            if (name !== queueName) this.sheets.set(name, sh);
            return sh;
        }

        if (isSheetName_(name, rulesName, ['Rules'])) {
            return null;
        }

        if (isSheetName_(name, eventsName, ['Events'])) {
            return null;
        }

        if (isSheetName_(name, outboxName, ['Outbox'])) {
            return null;
        }

        return null;
    }

    insertSheet(name) {
        printLog('Sheet', `InsertSheet: ${name}`);
        const sh = new SheetMock(name, []);
        this.sheets.set(name, sh);
        return sh;
    }
}

// Global SpreadsheetApp
const ACTIVE_SPREADSHEET_ID = 'main-doc-id';
const ACTIVE_SPREADSHEET_URL = 'http://main-doc';

function getOrCreateSpreadsheet(id, url) {
    if (!spreadsheetStore.has(id)) {
        spreadsheetStore.set(id, new SpreadsheetMock(id, url));
    }
    return spreadsheetStore.get(id);
}

function createDriveFile_(id, name) {
    const fileId = String(id || '');
    if (!driveFileStore.has(fileId)) {
        driveFileStore.set(fileId, {
            id: fileId,
            name: String(name || fileId),
            getId() { return this.id; },
            getName() { return this.name; }
        });
    }
    return driveFileStore.get(fileId);
}

function ensureFolder_(id, name) {
    const folderId = String(id || '');
    if (!driveFolderStore.has(folderId)) {
        driveFolderStore.set(folderId, {
            id: folderId,
            name: String(name || folderId),
            files: new Set(),
            childIds: new Set(),
            getId() { return this.id; },
            getName() { return this.name; },
            getFoldersByName(folderName) {
                const target = String(folderName || '');
                const list = [];
                this.childIds.forEach((childId) => {
                    const child = driveFolderStore.get(childId);
                    if (child && child.name === target) list.push(child);
                });
                let idx = 0;
                return {
                    hasNext: () => idx < list.length,
                    next: () => list[idx++]
                };
            },
            createFolder(folderName) {
                const nameText = String(folderName || '');
                const childId = `${this.id}:${nameText}:${this.childIds.size + 1}`;
                const child = ensureFolder_(childId, nameText);
                this.childIds.add(child.id);
                return child;
            },
            addFile(file) {
                if (file && typeof file.getId === 'function') this.files.add(file.getId());
                return this;
            },
            removeFile(file) {
                if (file && typeof file.getId === 'function') this.files.delete(file.getId());
                return this;
            }
        });
    }
    return driveFolderStore.get(folderId);
}

global.SpreadsheetApp = {
    getActiveSpreadsheet: () => {
        // デフォルトでConfig用のシートを返すなどの挙動
        return getOrCreateSpreadsheet(ACTIVE_SPREADSHEET_ID, ACTIVE_SPREADSHEET_URL);
    },
    openById: (id) => {
        // どのIDでも同じモック構造を返す（簡易化のため）
        metrics.openById += 1;
        return getOrCreateSpreadsheet(id, `http://doc/${id}`);
    },
    getUi: () => ({
        createMenu: (menuTitle = '') => {
            const title = String(menuTitle || '');
            const menu = {
                addItem: (label, handler) => {
                    menuStore.push({
                        menu: title,
                        label: String(label || ''),
                        handler: String(handler || '')
                    });
                    return menu;
                },
                addToUi: () => { }
            };
            return menu;
        },
        alert: (message) => {
            alertStore.push(String(message == null ? '' : message));
            printLog('UI', `Alert: ${message}`);
        },
        showSidebar: (html) => {
            sidebarStore.push(html);
        }
    }),
    newDataValidation: () => {
        const state = { type: '', values: [], allowInvalid: true };
        const builder = {
            requireCheckbox: () => { state.type = 'checkbox'; return builder; },
            requireValueInList: (values, showDropdown) => {
                state.type = 'list';
                state.values = values || [];
                state.showDropdown = !!showDropdown;
                return builder;
            },
            setAllowInvalid: (allow) => { state.allowInvalid = !!allow; return builder; },
            build: () => ({ ...state })
        };
        return builder;
    },
    ProtectionType: {
        RANGE: 'RANGE'
    }
};

global.PropertiesService = {
    getDocumentProperties: () => {
        const props = {
            getProperty: (key) => propertyStore.has(key) ? propertyStore.get(key) : null,
            setProperty: (key, value) => {
                propertyStore.set(String(key), String(value));
                return props;
            },
            deleteProperty: (key) => {
                propertyStore.delete(String(key));
                return props;
            },
            getProperties: () => {
                const out = {};
                for (const [k, v] of propertyStore.entries()) out[k] = v;
                return out;
            },
            deleteAllProperties: () => {
                propertyStore.clear();
                return props;
            }
        };
        return props;
    },
    getScriptProperties: () => global.PropertiesService.getDocumentProperties()
};

global.CacheService = {
    getDocumentCache: () => {
        const cache = {
            get: (key) => cacheStore.has(String(key)) ? cacheStore.get(String(key)) : null,
            put: (key, value, ttlSec) => {
                cacheStore.set(String(key), String(value));
                return cache;
            },
            remove: (key) => {
                cacheStore.delete(String(key));
                return cache;
            }
        };
        return cache;
    },
    getScriptCache: () => global.CacheService.getDocumentCache()
};

global.HtmlService = {
    createHtmlOutput: (content) => {
        const output = {
            content: String(content == null ? '' : content),
            title: '',
            width: 300,
            setTitle(value) { this.title = String(value || ''); return this; },
            setWidth(value) { this.width = Number(value || 300); return this; },
            getContent() { return this.content; }
        };
        return output;
    },
    createHtmlOutputFromFile: (filename) => {
        const output = {
            filename: String(filename || ''),
            content: '',
            title: '',
            width: 300,
            setTitle(value) { this.title = String(value || ''); return this; },
            setWidth(value) { this.width = Number(value || 300); return this; },
            getContent() { return this.content; }
        };
        return output;
    }
};

global.ContentService = {
    MimeType: {
        JSON: 'application/json',
        TEXT: 'text/plain'
    },
    createTextOutput: (text) => {
        const out = {
            _text: String(text == null ? '' : text),
            _mimeType: 'text/plain',
            setMimeType(type) { this._mimeType = String(type || 'text/plain'); return this; },
            getContent() { return this._text; },
            getMimeType() { return this._mimeType; }
        };
        return out;
    }
};

const _lockState = { held: false };
global.LockService = {
    getScriptLock: () => ({
        tryLock: (timeoutMs) => {
            if (_lockState.held) return false;
            _lockState.held = true;
            return true;
        },
        releaseLock: () => {
            _lockState.held = false;
        }
    })
};

global.DocumentApp = {
    ParagraphHeading: {
        TITLE: 'TITLE',
        HEADING2: 'HEADING2'
    },
    create: (name) => {
        const id = `doc-${documentSeq++}`;
        const lines = [];
        const body = {
            appendParagraph: (text) => {
                lines.push({ type: 'paragraph', text: String(text == null ? '' : text) });
                return {
                    setHeading: () => body
                };
            },
            appendHorizontalRule: () => {
                lines.push({ type: 'hr' });
                return body;
            }
        };
        const doc = {
            id,
            name: String(name || id),
            getId() { return this.id; },
            getUrl() { return `https://docs.google.com/document/d/${this.id}/edit`; },
            getBody() { return body; },
            saveAndClose() { return this; }
        };
        documentStore.set(id, { doc, lines });
        createDriveFile_(id, doc.name);
        return doc;
    }
};

global.DriveApp = {
    getFolderById: (id) => ensureFolder_(id, id),
    getFileById: (id) => createDriveFile_(id, id),
    getRootFolder: () => ensureFolder_('root', 'root')
};

const EVENT_TYPES = { ON_EDIT: 'ON_EDIT', ON_FORM_SUBMIT: 'ON_FORM_SUBMIT', CLOCK: 'CLOCK' };

global.ScriptApp = {
    getProjectTriggers: () => triggerStore.slice(),
    newTrigger: (handler) => ({
        forSpreadsheet: (id) => ({
            onEdit: () => ({
                create: () => {
                    triggerStore.push({
                        handler,
                        eventType: EVENT_TYPES.ON_EDIT,
                        sourceId: id,
                        getEventType() { return this.eventType; },
                        getTriggerSourceId() { return this.sourceId; },
                        getHandlerFunction() { return this.handler; }
                    });
                }
            }),
            onFormSubmit: () => ({
                create: () => {
                    triggerStore.push({
                        handler,
                        eventType: EVENT_TYPES.ON_FORM_SUBMIT,
                        sourceId: id,
                        getEventType() { return this.eventType; },
                        getTriggerSourceId() { return this.sourceId; },
                        getHandlerFunction() { return this.handler; }
                    });
                }
            })
        }),
        timeBased: () => {
            const timeTrigger = {
                handler,
                eventType: EVENT_TYPES.CLOCK,
                hour: null,
                minute: null,
                getEventType() { return this.eventType; },
                getHandlerFunction() { return this.handler; }
            };
            const builder = {
                everyDays: () => builder,
                atHour: (hour) => { timeTrigger.hour = hour; return builder; },
                nearMinute: (minute) => { timeTrigger.minute = minute; return builder; },
                create: () => { triggerStore.push(timeTrigger); }
            };
            return builder;
        }
    }),
    deleteTrigger: (trigger) => {
        const idx = triggerStore.indexOf(trigger);
        if (idx >= 0) triggerStore.splice(idx, 1);
    },
    EventType: EVENT_TYPES
};

function resetMockState() {
    slackRequests.length = 0;
    slackFetchResponses.length = 0;
    triggerStore.length = 0;
    menuStore.length = 0;
    sidebarStore.length = 0;
    toastStore.length = 0;
    alertStore.length = 0;
    spreadsheetStore.clear();
    propertyStore.clear();
    cacheStore.clear();
    driveFolderStore.clear();
    driveFileStore.clear();
    documentStore.clear();
    documentSeq = 1;
    _lockState.held = false;
    ensureFolder_('root', 'root');
    metrics.openById = 0;
    metrics.setValue = 0;
    metrics.setValues = 0;
    metrics.setValueBySheet = {};
    metrics.setValuesBySheet = {};
}

module.exports = {
    getSpreadsheetMock: (id) => getOrCreateSpreadsheet(id, 'http://mock'),
    getActiveSpreadsheetMock: () => getOrCreateSpreadsheet(ACTIVE_SPREADSHEET_ID, ACTIVE_SPREADSHEET_URL),
    getMenuItems: () => menuStore.slice(),
    getSidebars: () => sidebarStore.slice(),
    getToasts: () => toastStore.slice(),
    getAlerts: () => alertStore.slice(),
    getSlackRequests: () => slackRequests,
    setSlackFetchResponses: (responses) => {
        slackFetchResponses.length = 0;
        (responses || []).forEach((entry) => {
            if (!entry || typeof entry !== 'object') return;
            slackFetchResponses.push({
                code: entry.code,
                body: entry.body,
                error: entry.error,
                throwError: entry.throwError
            });
        });
    },
    getMetrics: () => ({
        openById: metrics.openById,
        setValue: metrics.setValue,
        setValues: metrics.setValues,
        setValueBySheet: { ...metrics.setValueBySheet },
        setValuesBySheet: { ...metrics.setValuesBySheet },
        alertCount: alertStore.length,
        toastCount: toastStore.length
    }),
    resetMockState
};
