// Slack Interactivity

/** Slack Interactivity 受口と操作反映 **/

function doPost(e) {
  const payload = parseSlackInteractivePayload_(e);
  const meta = {
    signature: String((e && e.parameter && e.parameter.x_slack_signature) || '').trim(),
    timestamp: String((e && e.parameter && e.parameter.x_slack_request_timestamp) || '').trim(),
    rawBody: String((e && e.postData && e.postData.contents) || '').trim()
  };

  const result = handleSlackInteractive_(payload, meta);
  if (typeof ContentService !== 'undefined' && ContentService && typeof ContentService.createTextOutput === 'function') {
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return result;
}

function parseSlackInteractivePayload_(e) {
  if (!e) return {};
  if (e.parameter && e.parameter.payload) {
    try { return JSON.parse(String(e.parameter.payload)); } catch (_) { return {}; }
  }

  const raw = String((e.postData && e.postData.contents) || '').trim();
  if (!raw) return {};

  const payloadMatch = raw.match(/(?:^|&)payload=([^&]*)/);
  if (payloadMatch && payloadMatch[1] != null) {
    try { return JSON.parse(decodeURIComponent(payloadMatch[1])); } catch (_) {}
  }

  try { return JSON.parse(raw); } catch (_) {}
  return {};
}

function verifySlackRequestSignature_(rawBody, signature, timestamp) {
  if (!APP_CONFIG.INTERACTIVE_ACTIONS_ENABLED) return false;

  const signingSecret = getSecretProperty_('SLACK_SIGNING_SECRET', '');
  if (!signingSecret) return false;

  const ts = Number(timestamp);
  if (!isFinite(ts) || ts <= 0) return false;
  const nowSec = Math.floor(Date.now() / 1000);
  if (Math.abs(nowSec - ts) > 300) return false;

  const base = `v0:${ts}:${String(rawBody || '')}`;
  let sigBytes;
  try {
    sigBytes = Utilities.computeHmacSha256Signature(base, signingSecret);
  } catch (_) {
    return false;
  }
  if (!sigBytes || sigBytes.length === 0) return false;

  const hex = sigBytes.map(b => {
    const v = (b < 0) ? b + 256 : b;
    return (`0${v.toString(16)}`).slice(-2);
  }).join('');
  const expected = `v0=${hex}`;
  return String(signature || '').trim() === expected;
}

function handleSlackInteractive_(payload, requestMeta) {
  const pl = payload || {};
  const meta = requestMeta || {};

  if (!verifySlackRequestSignature_(meta.rawBody, meta.signature, meta.timestamp)) {
    logRun_('handleSlackInteractive_', 'WARN', '署名検証失敗', {
      hasSignature: !!meta.signature,
      hasTimestamp: !!meta.timestamp
    });
    return { ok: false, message: 'invalid signature' };
  }

  const actions = Array.isArray(pl.actions) ? pl.actions : [];
  if (actions.length === 0) return { ok: false, message: 'no actions' };
  const action = actions[0] || {};
  const actionId = String(action.action_id || '').trim();

  let value = {};
  const rawValue = String(action.value || '').trim();
  if (rawValue) {
    try { value = JSON.parse(rawValue); } catch (_) { value = {}; }
  }

  const actorSlackId = String((pl.user && pl.user.id) || '').trim();

  if (actionId === 'complete_task') {
    return handleInteractiveComplete_(value, actorSlackId);
  }
  if (actionId === 'snooze_24h') {
    return handleInteractiveSnooze_(value, 24, actorSlackId);
  }
  if (actionId === 'snooze_72h') {
    return handleInteractiveSnooze_(value, 72, actorSlackId);
  }
  if (actionId === 'reassign_owner') {
    return handleInteractiveReassign_(value, actorSlackId);
  }

  return { ok: false, message: `unsupported action: ${actionId}` };
}

function handleInteractiveComplete_(meta, actorSlackId) {
  const m = meta || {};
  let changed = 0;

  if (m.spreadsheetId && m.sheetName && m.cellA1) {
    try {
      const ss = SpreadsheetApp.openById(String(m.spreadsheetId));
      const sh = ss.getSheetByName(String(m.sheetName));
      if (sh) {
        sh.getRange(String(m.cellA1)).setValue(true);
        changed++;
      }
    } catch (_) {}
  }

  if (m.eventId) {
    changed += markEventCompletedById_(String(m.eventId), actorSlackId);
  }

  if (m.queueKey) {
    changed += updateQueueRecordsByKey_(String(m.queueKey), rec => {
      rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.SKIP;
      rec[QUEUE_HEADERS.REASON] = `${String(rec[QUEUE_HEADERS.REASON] || '')} / completed`;
      rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
      rec[QUEUE_HEADERS.LAST_ERROR] = '';
      rec[QUEUE_HEADERS.DEAD_LETTER_AT] = '';
      rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = new Date();
      return rec;
    });
  }

  logRun_('handleSlackInteractive_', 'INFO', '完了操作を反映', { queueKey: m.queueKey || '', changed });
  return { ok: true, action: 'complete', changed };
}

function handleInteractiveSnooze_(meta, hours, actorSlackId) {
  const m = meta || {};
  const snoozeUntil = new Date(Date.now() + Math.max(1, Number(hours || 24)) * 3600000);
  let changed = 0;

  if (m.queueKey) {
    changed += updateQueueRecordsByKey_(String(m.queueKey), rec => {
      rec[QUEUE_HEADERS.SNOOZE_UNTIL] = snoozeUntil.toISOString();
      rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.RETRY_PENDING;
      rec[QUEUE_HEADERS.NEXT_RETRY_AT] = snoozeUntil.toISOString();
      return rec;
    });
  }

  logRun_('handleSlackInteractive_', 'INFO', 'スヌーズ操作を反映', {
    queueKey: m.queueKey || '',
    hours: Number(hours || 24),
    actor: actorSlackId,
    changed
  });
  return { ok: true, action: 'snooze', hours: Number(hours || 24), changed };
}

function handleInteractiveReassign_(meta, actorSlackId) {
  const m = meta || {};
  const nextOwner = String(m.reassignTo || actorSlackId || '').replace(/[<@>]/g, '').trim();
  if (!nextOwner) return { ok: false, message: 'reassign target is empty' };

  let changed = 0;
  if (m.queueKey) {
    changed += updateQueueRecordsByKey_(String(m.queueKey), rec => {
      rec[QUEUE_HEADERS.STAFF_SLACK_ID] = nextOwner;
      rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.PENDING;
      rec[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
      rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
      return rec;
    });
  }

  if (m.eventId) {
    changed += reassignEventOwnerById_(String(m.eventId), nextOwner);
  }

  logRun_('handleSlackInteractive_', 'INFO', '担当変更を反映', {
    queueKey: m.queueKey || '',
    eventId: m.eventId || '',
    nextOwner,
    changed
  });
  return { ok: true, action: 'reassign', changed, nextOwner };
}

function updateQueueRecordsByKey_(queueKey, mapper) {
  const key = String(queueKey || '').trim();
  if (!key || typeof mapper !== 'function') return 0;

  const active = SpreadsheetApp.getActiveSpreadsheet();
  const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
  if (!qsh || qsh.getLastRow() < 2) return 0;

  migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
  const headerMap = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
  const idxKey = headerMap.get(QUEUE_HEADERS.KEY);
  if (idxKey == null) return 0;

  const rows = qsh.getRange(2, 1, qsh.getLastRow() - 1, qsh.getLastColumn()).getValues();
  const rowNums = [];
  rows.forEach((row, i) => {
    if (String(row[idxKey] || '').trim() !== key) return;
    rowNums.push(i + 2);
  });
  if (rowNums.length === 0) return 0;

  const records = readQueueRecordsByRowNumbers_(qsh, headerMap, rowNums);
  const updates = records.map(rec => {
    const next = mapper(Object.assign({}, rec)) || rec;
    return {
      rowNum: Number(rec._rowNum),
      status: next[QUEUE_HEADERS.STATUS],
      sentAt: next[QUEUE_HEADERS.SENT_AT],
      attemptCount: next[QUEUE_HEADERS.ATTEMPT_COUNT],
      lastAttemptAt: next[QUEUE_HEADERS.LAST_ATTEMPT_AT],
      lastError: next[QUEUE_HEADERS.LAST_ERROR],
      deadLetterAt: next[QUEUE_HEADERS.DEAD_LETTER_AT],
      retryCount: next[QUEUE_HEADERS.RETRY_COUNT],
      nextRetryAt: next[QUEUE_HEADERS.NEXT_RETRY_AT],
      snoozeUntil: next[QUEUE_HEADERS.SNOOZE_UNTIL],
      staffSlackId: next[QUEUE_HEADERS.STAFF_SLACK_ID],
      escalationStage: next[QUEUE_HEADERS.ESCALATION_STAGE]
    };
  });
  flushDispatchUpdates_(qsh, headerMap, updates);

  const idxStaffSlack = headerMap.get(QUEUE_HEADERS.STAFF_SLACK_ID);
  const idxEscalation = headerMap.get(QUEUE_HEADERS.ESCALATION_STAGE);
  const idxSnoozeUntil = headerMap.get(QUEUE_HEADERS.SNOOZE_UNTIL);
  const idxNextRetryAt = headerMap.get(QUEUE_HEADERS.NEXT_RETRY_AT);
  updates.forEach(upd => {
    if (idxStaffSlack != null && upd.staffSlackId != null) qsh.getRange(upd.rowNum, idxStaffSlack + 1).setValue(upd.staffSlackId || '');
    if (idxEscalation != null && upd.escalationStage != null) qsh.getRange(upd.rowNum, idxEscalation + 1).setValue(upd.escalationStage || '');
    if (idxSnoozeUntil != null && upd.snoozeUntil != null) qsh.getRange(upd.rowNum, idxSnoozeUntil + 1).setValue(upd.snoozeUntil || '');
    if (idxNextRetryAt != null && upd.nextRetryAt != null) qsh.getRange(upd.rowNum, idxNextRetryAt + 1).setValue(upd.nextRetryAt || '');
  });
  return updates.length;
}

function markEventCompletedById_(eventId, actorSlackId) {
  const id = String(eventId || '').trim();
  if (!id) return 0;

  const active = SpreadsheetApp.getActiveSpreadsheet();
  const events = migrateSheetNameIfNeeded_(active, SHEET_NAMES.EVENTS, LEGACY_EVENTS_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.EVENTS].concat(LEGACY_EVENTS_SHEET_NAMES));
  if (!events || events.getLastRow() < 2) return 0;

  migrateHeadersWithAliases_(events, Object.values(EVENT_HEADERS), LEGACY_EVENT_HEADER_ALIASES);
  const map = ensureHeaders_(events, Object.values(EVENT_HEADERS));
  const idxEventId = map.get(EVENT_HEADERS.EVENT_ID);
  const idxCompleted = map.get(EVENT_HEADERS.COMPLETED);
  const idxCompletedAt = map.get(EVENT_HEADERS.COMPLETED_AT);
  const idxStatus = map.get(EVENT_HEADERS.STATUS);

  if (idxEventId == null) return 0;

  const rows = events.getRange(2, 1, events.getLastRow() - 1, events.getLastColumn()).getValues();
  let changed = 0;
  rows.forEach((row, i) => {
    if (String(row[idxEventId] || '').trim() !== id) return;
    const rowNum = i + 2;
    if (idxCompleted != null) events.getRange(rowNum, idxCompleted + 1).setValue('TRUE');
    if (idxCompletedAt != null) events.getRange(rowNum, idxCompletedAt + 1).setValue(new Date());
    if (idxStatus != null) events.getRange(rowNum, idxStatus + 1).setValue(buildOkStatus_());
    changed++;
  });
  return changed;
}

function reassignEventOwnerById_(eventId, slackId) {
  const id = String(eventId || '').trim();
  const next = String(slackId || '').replace(/[<@>]/g, '').trim();
  if (!id || !next) return 0;

  const active = SpreadsheetApp.getActiveSpreadsheet();
  const events = migrateSheetNameIfNeeded_(active, SHEET_NAMES.EVENTS, LEGACY_EVENTS_SHEET_NAMES) ||
    findSheetByNames_(active, [SHEET_NAMES.EVENTS].concat(LEGACY_EVENTS_SHEET_NAMES));
  if (!events || events.getLastRow() < 2) return 0;

  migrateHeadersWithAliases_(events, Object.values(EVENT_HEADERS), LEGACY_EVENT_HEADER_ALIASES);
  const map = ensureHeaders_(events, Object.values(EVENT_HEADERS));
  const idxEventId = map.get(EVENT_HEADERS.EVENT_ID);
  const idxOwnerSlackId = map.get(EVENT_HEADERS.OWNER_SLACK_ID);
  if (idxEventId == null || idxOwnerSlackId == null) return 0;

  const rows = events.getRange(2, 1, events.getLastRow() - 1, events.getLastColumn()).getValues();
  let changed = 0;
  rows.forEach((row, i) => {
    if (String(row[idxEventId] || '').trim() !== id) return;
    events.getRange(i + 2, idxOwnerSlackId + 1).setValue(next);
    changed++;
  });
  return changed;
}
