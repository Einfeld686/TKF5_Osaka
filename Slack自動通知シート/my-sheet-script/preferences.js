// 通知プリファレンス/テンプレート/タスク属性/エスカレーション設定

/** 通知プリファレンス/テンプレート/タスク属性/エスカレーション設定 **/

function initNotificationPreferencesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.PREFERENCES, LEGACY_PREFERENCES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.PREFERENCES].concat(LEGACY_PREFERENCES_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.PREFERENCES);

  const headers = Object.values(PREFERENCE_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_PREFERENCE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[PREFERENCE_HEADERS.ENABLED] = 'CHECKBOX';
  rules[PREFERENCE_HEADERS.NOTIFY_MODE] = PREFERENCE_VALIDATIONS.NOTIFY_MODE;
  rules[PREFERENCE_HEADERS.DIGEST_MODE] = PREFERENCE_VALIDATIONS.DIGEST_MODE;
  rules[PREFERENCE_HEADERS.DESTINATION_TYPE] = PREFERENCE_VALIDATIONS.DESTINATION_TYPE;
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, PREFERENCE_HEADERS, PREFERENCES_UI, 'Preferences auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initNotificationTemplatesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.TEMPLATES, LEGACY_TEMPLATES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.TEMPLATES].concat(LEGACY_TEMPLATES_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.TEMPLATES);

  const headers = Object.values(TEMPLATE_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_TEMPLATE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[TEMPLATE_HEADERS.ENABLED] = 'CHECKBOX';
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, TEMPLATE_HEADERS, TEMPLATES_UI, 'Templates auto column');

  if (sh.getLastRow() < 2) {
    const nowTs = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const rows = [];

    const immediate = new Array(headers.length).fill('');
    immediate[headerMap.get(TEMPLATE_HEADERS.ENABLED)] = 'TRUE';
    immediate[headerMap.get(TEMPLATE_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC;
    immediate[headerMap.get(TEMPLATE_HEADERS.TITLE_TEMPLATE)] = ':white_large_square: [{{site_code}}] {{task_name}}';
    immediate[headerMap.get(TEMPLATE_HEADERS.BODY_TEMPLATE)] = '*担当* {{owner}}\\n*期限* {{deadline}}';
    immediate[headerMap.get(TEMPLATE_HEADERS.MENTION_TEMPLATE)] = '{{owner}}';
    immediate[headerMap.get(TEMPLATE_HEADERS.STATUS)] = buildOkStatus_();
    immediate[headerMap.get(TEMPLATE_HEADERS.LAST_UPDATED)] = nowTs;
    rows.push(immediate);

    const reminder = new Array(headers.length).fill('');
    reminder[headerMap.get(TEMPLATE_HEADERS.ENABLED)] = 'TRUE';
    reminder[headerMap.get(TEMPLATE_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER;
    reminder[headerMap.get(TEMPLATE_HEADERS.TITLE_TEMPLATE)] = ':alarm_clock: [{{site_code}}] {{task_name}}';
    reminder[headerMap.get(TEMPLATE_HEADERS.BODY_TEMPLATE)] = '*担当* {{owner}}\\n*期限* {{deadline}}\\n*優先度* {{priority}}';
    reminder[headerMap.get(TEMPLATE_HEADERS.MENTION_TEMPLATE)] = '{{owner}}';
    reminder[headerMap.get(TEMPLATE_HEADERS.STATUS)] = buildOkStatus_();
    reminder[headerMap.get(TEMPLATE_HEADERS.LAST_UPDATED)] = nowTs;
    rows.push(reminder);

    sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }

  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initTaskAttributesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.TASK_ATTRIBUTES, LEGACY_TASK_ATTRIBUTES_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.TASK_ATTRIBUTES].concat(LEGACY_TASK_ATTRIBUTES_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.TASK_ATTRIBUTES);

  const headers = Object.values(TASK_ATTRIBUTE_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_TASK_ATTRIBUTE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[TASK_ATTRIBUTE_HEADERS.ENABLED] = 'CHECKBOX';
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, TASK_ATTRIBUTE_HEADERS, TASK_ATTRIBUTES_UI, 'Task attributes auto column');
  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initEscalationSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = migrateSheetNameIfNeeded_(ss, SHEET_NAMES.ESCALATION, LEGACY_ESCALATION_SHEET_NAMES) ||
    findSheetByNames_(ss, [SHEET_NAMES.ESCALATION].concat(LEGACY_ESCALATION_SHEET_NAMES));
  if (!sh) sh = ss.insertSheet(SHEET_NAMES.ESCALATION);

  const headers = Object.values(ESCALATION_HEADERS);
  migrateHeadersWithAliases_(sh, headers, LEGACY_ESCALATION_HEADER_ALIASES);
  const headerMap = ensureHeaders_(sh, headers);
  const rules = {};
  rules[ESCALATION_HEADERS.ENABLED] = 'CHECKBOX';
  rules[ESCALATION_HEADERS.TARGET_TYPE] = Object.values(ESCALATION_OPTIONS.TARGET_TYPE);
  applyValidation_(sh, headerMap, rules);
  applyManagedSheetUx_(sh, headerMap, ESCALATION_HEADERS, ESCALATION_UI, 'Escalation auto column');

  if (sh.getLastRow() < 2) {
    const defaults = parseEscalationSteps_(APP_CONFIG.ESCALATION_STEPS || '');
    const nowTs = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    if (defaults.length > 0) {
      const rows = defaults.map(step => {
        const row = new Array(headers.length).fill('');
        row[headerMap.get(ESCALATION_HEADERS.ENABLED)] = 'TRUE';
        row[headerMap.get(ESCALATION_HEADERS.SITE_CODE)] = '';
        row[headerMap.get(ESCALATION_HEADERS.STEP_HOURS)] = String(step.hours);
        row[headerMap.get(ESCALATION_HEADERS.TARGET_TYPE)] = step.targetType;
        row[headerMap.get(ESCALATION_HEADERS.TARGET_VALUE)] = '';
        row[headerMap.get(ESCALATION_HEADERS.TEMPLATE_ID)] = RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY;
        row[headerMap.get(ESCALATION_HEADERS.STATUS)] = buildOkStatus_();
        row[headerMap.get(ESCALATION_HEADERS.LAST_UPDATED)] = nowTs;
        return row;
      });
      sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
    }
  }

  try { applySheetVisibility_(); } catch (_) {}
  return sh;
}

function initPreferencesArtifacts_() {
  initNotificationPreferencesSheet_();
  initNotificationTemplatesSheet_();
  initTaskAttributesSheet_();
  initEscalationSheet_();
}

function loadNotificationPreference_(siteCode, slackId) {
  const code = String(siteCode || '').trim();
  const uid = String(slackId || '').replace(/[<@>]/g, '').trim();
  if (!code || !uid) return null;

  const sh = initNotificationPreferencesSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) return null;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!normalizeBool_(row[headerMap.get(PREFERENCE_HEADERS.ENABLED)])) continue;
    const rowSite = String(row[headerMap.get(PREFERENCE_HEADERS.SITE_CODE)] || '').trim();
    const rowUid = String(row[headerMap.get(PREFERENCE_HEADERS.STAFF_SLACK_ID)] || '').replace(/[<@>]/g, '').trim();
    if (rowSite !== code || rowUid !== uid) continue;
    return {
      siteCode: rowSite,
      slackId: rowUid,
      staffName: String(row[headerMap.get(PREFERENCE_HEADERS.STAFF_NAME)] || '').trim(),
      notifyMode: String(row[headerMap.get(PREFERENCE_HEADERS.NOTIFY_MODE)] || '').trim() || PREFERENCE_OPTIONS.NOTIFY_MODE.BOTH,
      digestMode: String(row[headerMap.get(PREFERENCE_HEADERS.DIGEST_MODE)] || '').trim() || PREFERENCE_OPTIONS.DIGEST_MODE.NONE,
      quietHours: String(row[headerMap.get(PREFERENCE_HEADERS.QUIET_HOURS)] || '').trim(),
      destinationType: String(row[headerMap.get(PREFERENCE_HEADERS.DESTINATION_TYPE)] || '').trim() || PREFERENCE_OPTIONS.DESTINATION_TYPE.DEFAULT,
      destinationId: String(row[headerMap.get(PREFERENCE_HEADERS.DESTINATION_ID)] || '').trim(),
      rowNum: i + 2
    };
  }
  return null;
}

function loadTaskAttribute_(siteCode, taskName) {
  const code = String(siteCode || '').trim();
  const task = String(taskName || '').trim();
  if (!code || !task) return null;

  const sh = initTaskAttributesSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) return null;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!normalizeBool_(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.ENABLED)])) continue;
    const rowSite = String(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.SITE_CODE)] || '').trim();
    const rowTask = String(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.TASK_NAME)] || '').trim();
    if (rowSite !== code || rowTask !== task) continue;
    return {
      siteCode: rowSite,
      taskName: rowTask,
      priority: normalizePriority_(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.PRIORITY)]),
      tags: parseTagList_(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.TAGS)]),
      ownerRole: String(row[headerMap.get(TASK_ATTRIBUTE_HEADERS.OWNER_ROLE)] || '').trim(),
      rowNum: i + 2
    };
  }
  return null;
}

function loadTemplateDefinition_(templateId) {
  const id = normalizeTemplateId_(templateId || '');
  if (!id) return null;

  const sh = initNotificationTemplatesSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) return null;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!normalizeBool_(row[headerMap.get(TEMPLATE_HEADERS.ENABLED)])) continue;
    const rowId = normalizeTemplateId_(row[headerMap.get(TEMPLATE_HEADERS.TEMPLATE_ID)]);
    if (rowId !== id) continue;

    const buttonsRaw = String(row[headerMap.get(TEMPLATE_HEADERS.BUTTONS_JSON)] || '').trim();
    let buttons = null;
    if (buttonsRaw) {
      try { buttons = JSON.parse(buttonsRaw); } catch (_) { buttons = null; }
    }

    return {
      templateId: rowId,
      titleTemplate: String(row[headerMap.get(TEMPLATE_HEADERS.TITLE_TEMPLATE)] || '').trim(),
      bodyTemplate: String(row[headerMap.get(TEMPLATE_HEADERS.BODY_TEMPLATE)] || '').trim(),
      mentionTemplate: String(row[headerMap.get(TEMPLATE_HEADERS.MENTION_TEMPLATE)] || '').trim(),
      buttons
    };
  }
  return null;
}

function loadEscalationSettings_(siteCode) {
  const code = String(siteCode || '').trim();
  const sh = initEscalationSheet_();
  const { headerMap, data } = readTable_(sh);
  const rows = [];
  if (!headerMap.size || data.length === 0) return rows;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!normalizeBool_(row[headerMap.get(ESCALATION_HEADERS.ENABLED)])) continue;
    const rowSite = String(row[headerMap.get(ESCALATION_HEADERS.SITE_CODE)] || '').trim();
    if (rowSite && code && rowSite !== code) continue;

    const stepHours = Number(row[headerMap.get(ESCALATION_HEADERS.STEP_HOURS)]);
    if (!isFinite(stepHours) || stepHours <= 0) continue;
    const targetType = String(row[headerMap.get(ESCALATION_HEADERS.TARGET_TYPE)] || '').trim().toLowerCase();
    if (['owner', 'leader', 'channel'].indexOf(targetType) === -1) continue;

    rows.push({
      stepHours,
      targetType,
      targetValue: String(row[headerMap.get(ESCALATION_HEADERS.TARGET_VALUE)] || '').trim(),
      templateId: normalizeTemplateId_(row[headerMap.get(ESCALATION_HEADERS.TEMPLATE_ID)]) || RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY,
      rowNum: i + 2
    });
  }
  rows.sort((a, b) => a.stepHours - b.stepHours);
  return rows;
}

function renderTemplateString_(template, context) {
  const tpl = String(template || '');
  const data = context || {};
  return tpl.replace(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g, (_, key) => {
    const val = data[key];
    if (val == null) return '';
    return String(val);
  });
}

function buildPayloadFromTemplateDefinition_(templateDef, context, fallbackPayload) {
  const fallback = fallbackPayload || null;
  if (!templateDef) return fallback;

  const title = renderTemplateString_(templateDef.titleTemplate, context).trim();
  const body = renderTemplateString_(templateDef.bodyTemplate, context).trim();
  const mention = renderTemplateString_(templateDef.mentionTemplate, context).trim();

  const lines = [];
  if (mention) lines.push(mention);
  if (body) lines.push(body);
  const text = title || (lines[0] || (fallback && fallback.text) || '通知');

  const blocks = [
    { type: 'section', text: { type: 'mrkdwn', text: `*${text}*` } }
  ];
  if (lines.length > 0) {
    blocks.push({ type: 'section', text: { type: 'mrkdwn', text: lines.join('\n') } });
  }
  if (Array.isArray(templateDef.buttons) && templateDef.buttons.length > 0) {
    const elements = templateDef.buttons
      .map(btn => {
        if (!btn || typeof btn !== 'object') return null;
        const label = String(btn.label || '').trim();
        const url = String(btn.url || '').trim();
        if (!label || !url) return null;
        return { type: 'button', text: { type: 'plain_text', text: label }, url };
      })
      .filter(Boolean);
    if (elements.length > 0) {
      blocks.push({ type: 'actions', elements });
    }
  }

  return { text, blocks };
}

function isWithinQuietHours_(quietHoursText, nowDate) {
  const text = String(quietHoursText || '').trim();
  if (!text) return false;
  const m = text.match(/^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$/);
  if (!m) return false;

  const start = Number(m[1]) * 60 + Number(m[2]);
  const end = Number(m[3]) * 60 + Number(m[4]);
  const now = nowDate || new Date();
  const nowMin = now.getHours() * 60 + now.getMinutes();

  if (start === end) return true;
  if (start < end) return nowMin >= start && nowMin < end;
  return nowMin >= start || nowMin < end;
}

function shouldSendImmediateByPreference_(pref, nowDate) {
  if (!pref) return true;
  const mode = String(pref.notifyMode || '').trim();
  if (mode === PREFERENCE_OPTIONS.NOTIFY_MODE.NONE) return false;
  if (mode === PREFERENCE_OPTIONS.NOTIFY_MODE.DIGEST) return false;
  if (isWithinQuietHours_(pref.quietHours, nowDate || new Date())) return false;
  return true;
}

function shouldIncludeDigestByPreference_(pref, window) {
  if (!pref) return true;
  const mode = String(pref.notifyMode || '').trim();
  if (mode === PREFERENCE_OPTIONS.NOTIFY_MODE.NONE) return false;
  if (mode === PREFERENCE_OPTIONS.NOTIFY_MODE.IMMEDIATE) return false;

  const digestMode = String(pref.digestMode || '').trim() || PREFERENCE_OPTIONS.DIGEST_MODE.NONE;
  const w = String(window || 'morning').trim().toLowerCase();
  if (digestMode === PREFERENCE_OPTIONS.DIGEST_MODE.BOTH) return true;
  if (w === 'morning') return digestMode === PREFERENCE_OPTIONS.DIGEST_MODE.MORNING;
  if (w === 'evening') return digestMode === PREFERENCE_OPTIONS.DIGEST_MODE.EVENING;
  return true;
}

function applyTaskAttributesToRecord_(rec, siteCode, taskName) {
  const record = rec || {};
  const attr = loadTaskAttribute_(siteCode, taskName);
  if (!attr) return record;

  if (!record[QUEUE_HEADERS.PRIORITY]) record[QUEUE_HEADERS.PRIORITY] = attr.priority || '';
  if (!record[QUEUE_HEADERS.TAGS]) record[QUEUE_HEADERS.TAGS] = (attr.tags || []).join(',');
  return record;
}

function ruleMatchesPriorityTags_(rule, priority, tags) {
  const priorityFilter = normalizePriority_(rule[RULE_HEADERS.PRIORITY_FILTER]);
  if (priorityFilter) {
    const targetPriority = normalizePriority_(priority);
    if (priorityFilter !== targetPriority) return false;
  }

  const tagFilters = parseTagList_(rule[RULE_HEADERS.TAG_FILTER]);
  if (tagFilters.length > 0) {
    const currentTags = new Set(parseTagList_(tags).map(t => t.toLowerCase()));
    const hasAny = tagFilters.some(tag => currentTags.has(String(tag || '').toLowerCase()));
    if (!hasAny) return false;
  }
  return true;
}

function validateNotificationTemplates_() {
  notifyUser_('通知テンプレート検証を開始します...', 'INFO');
  const sh = initNotificationTemplatesSheet_();
  const { headerMap, data } = readTable_(sh);
  if (!headerMap.size || data.length === 0) {
    notifyUser_('通知テンプレート検証完了: 正常=0 / エラー=0', 'INFO');
    return { ok: 0, ng: 0 };
  }

  const statusIdx = headerMap.get(TEMPLATE_HEADERS.STATUS);
  const updatedIdx = headerMap.get(TEMPLATE_HEADERS.LAST_UPDATED);
  const nowTs = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  let ok = 0;
  let ng = 0;

  const statusValues = statusIdx != null ? data.map(row => [String((row && row[statusIdx]) || '')]) : null;
  const updatedValues = updatedIdx != null ? data.map(row => [String((row && row[updatedIdx]) || '')]) : null;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const enabled = normalizeBool_(row[headerMap.get(TEMPLATE_HEADERS.ENABLED)]);
    const templateId = normalizeTemplateId_(row[headerMap.get(TEMPLATE_HEADERS.TEMPLATE_ID)]);
    const buttonsRaw = String(row[headerMap.get(TEMPLATE_HEADERS.BUTTONS_JSON)] || '').trim();

    const errors = [];
    if (!enabled) {
      if (statusValues) statusValues[i][0] = buildSkipStatus_('無効（通知しない）');
      if (updatedValues) updatedValues[i][0] = nowTs;
      continue;
    }

    if (!templateId) errors.push('テンプレートID未入力/不正');
    if (buttonsRaw) {
      try {
        const parsed = JSON.parse(buttonsRaw);
        if (!Array.isArray(parsed)) errors.push('ボタン定義JSON不正');
      } catch (_) {
        errors.push('ボタン定義JSON不正');
      }
    }

    if (errors.length > 0) {
      ng++;
      if (statusValues) statusValues[i][0] = buildErrorStatus_(errors.join(' / '));
    } else {
      ok++;
      if (statusValues) statusValues[i][0] = buildOkStatus_();
    }
    if (updatedValues) updatedValues[i][0] = nowTs;
  }

  if (statusIdx != null) sh.getRange(2, statusIdx + 1, data.length, 1).setValues(statusValues);
  if (updatedIdx != null) sh.getRange(2, updatedIdx + 1, data.length, 1).setValues(updatedValues);
  applyManagedStatusFormatting_(sh, headerMap, TEMPLATE_HEADERS.STATUS, TEMPLATES_UI);

  notifyUser_(`通知テンプレート検証完了: 正常=${ok} / エラー=${ng}`, ng ? 'WARN' : 'INFO');
  return { ok, ng };
}
