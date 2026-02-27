// ダイジェスト通知

/** ダイジェスト通知 **/

function dispatchDigestMorning_() {
  return dispatchDigestByWindow_('morning');
}

function dispatchDigestEvening_() {
  return dispatchDigestByWindow_('evening');
}

function dispatchDigestByWindow_(window) {
  const targetWindow = String(window || 'morning').toLowerCase();
  const label = targetWindow === 'evening' ? '夕' : '朝';
  notifyUser_(`${label}ダイジェスト送信を開始します...`, 'INFO');

  try {
    initPreferencesArtifacts_();
    const active = SpreadsheetApp.getActiveSpreadsheet();
    const qsh = migrateSheetNameIfNeeded_(active, SHEET_NAMES.QUEUE, LEGACY_QUEUE_SHEET_NAMES) ||
      findSheetByNames_(active, [SHEET_NAMES.QUEUE].concat(LEGACY_QUEUE_SHEET_NAMES));
    if (!qsh || qsh.getLastRow() < 2) {
      notifyUser_(`${label}ダイジェスト対象なし`, 'INFO');
      return { sent: 0, targets: 0 };
    }

    migrateHeadersWithAliases_(qsh, Object.values(QUEUE_HEADERS), LEGACY_QUEUE_HEADER_ALIASES);
    const map = ensureHeaders_(qsh, Object.values(QUEUE_HEADERS));
    const records = readQueueRecordsByRowNumbers_(qsh, map, collectPendingQueueRowNumbers_(qsh, map, 1000));

    const cfgMap = new Map();
    cfgLoadAll().forEach(cfg => {
      const code = String(cfg[CONFIG_HEADERS.SITE_CODE] || '').trim();
      if (code) cfgMap.set(code, cfg);
    });

    const groups = new Map();
    const now = new Date();
    records.forEach(rec => {
      const status = normalizeQueueStatus_(rec[QUEUE_HEADERS.STATUS]);
      if (status !== QUEUE_OPTIONS.STATUS.PENDING && status !== QUEUE_OPTIONS.STATUS.RETRY_PENDING) return;

      const snoozeUntil = parseDateLikeValue_(rec[QUEUE_HEADERS.SNOOZE_UNTIL]);
      if (snoozeUntil && snoozeUntil.getTime() > now.getTime()) return;

      const siteCode = String(rec[QUEUE_HEADERS.SITE_CODE] || '').trim();
      const cfg = cfgMap.get(siteCode);
      if (!cfg) return;

      const pref = loadNotificationPreference_(siteCode, rec[QUEUE_HEADERS.STAFF_SLACK_ID]);
      if (!shouldIncludeDigestByPreference_(pref, targetWindow)) return;

      const webhook = String(rec[QUEUE_HEADERS.WEBHOOK] || cfg[CONFIG_HEADERS.SLACK_WEBHOOK] || '').trim();
      if (!webhook) return;
      const key = `${siteCode}|${webhook}`;
      if (!groups.has(key)) {
        groups.set(key, { siteCode, webhook, records: [] });
      }
      groups.get(key).records.push(rec);
    });

    let sent = 0;
    const outbox = [];
    groups.forEach(group => {
      if (!group.records || group.records.length === 0) return;
      const payload = buildDigestPayload_(group.siteCode, group.records, targetWindow);
      const res = sendSlackMessage_({ webhookUrl: group.webhook }, payload, {
        mode: 'digest',
        allowInteractive: false
      });
      if (!res || !res.ok) return;

      sent++;
      const rec = {};
      rec[QUEUE_HEADERS.KEY] = `digest|${group.siteCode}|${targetWindow}|${new Date().toISOString()}`;
      rec[QUEUE_HEADERS.STATUS] = QUEUE_OPTIONS.STATUS.SENT;
      rec[QUEUE_HEADERS.RULE_ID] = 'digest_summary';
      rec[QUEUE_HEADERS.SOURCE_TYPE] = 'digest';
      rec[QUEUE_HEADERS.ENTITY_KEY] = `digest:${targetWindow}`;
      rec[QUEUE_HEADERS.SCHEDULED_FOR_YMD] = formatYmd_(new Date(), APP_CONFIG.TIMEZONE);
      rec[QUEUE_HEADERS.SITE_CODE] = group.siteCode;
      rec[QUEUE_HEADERS.SPREADSHEET_ID] = active.getId();
      rec[QUEUE_HEADERS.SHEET_NAME] = SHEET_NAMES.QUEUE;
      rec[QUEUE_HEADERS.STAFF_NAME] = '';
      rec[QUEUE_HEADERS.STAFF_SLACK_ID] = '';
      rec[QUEUE_HEADERS.TASK_NAME] = `${label}ダイジェスト`;
      rec[QUEUE_HEADERS.DEADLINE_ISO] = '';
      rec[QUEUE_HEADERS.FILE_URL] = '';
      rec[QUEUE_HEADERS.CELL_A1] = '';
      rec[QUEUE_HEADERS.CELL_LINK] = '';
      rec[QUEUE_HEADERS.REASON] = `${label}ダイジェスト`;
      rec[QUEUE_HEADERS.WEBHOOK] = group.webhook;
      rec[QUEUE_HEADERS.DESTINATION_TYPE] = 'webhook';
      rec[QUEUE_HEADERS.DESTINATION_ID] = group.webhook;
      rec[QUEUE_HEADERS.SLACK_CHANNEL_ID] = res.channel || '';
      rec[QUEUE_HEADERS.SLACK_MESSAGE_TS] = res.ts || '';
      rec[QUEUE_HEADERS.TEMPLATE_ID] = 'digest_summary';
      rec[QUEUE_HEADERS.PRIORITY] = '';
      rec[QUEUE_HEADERS.TAGS] = '';
      rec[QUEUE_HEADERS.ESCALATION_STAGE] = '';
      rec[QUEUE_HEADERS.SNOOZE_UNTIL] = '';
      rec[QUEUE_HEADERS.CREATED_AT] = new Date().toISOString();
      rec[QUEUE_HEADERS.SENT_AT] = new Date();
      rec[QUEUE_HEADERS.ATTEMPT_COUNT] = 1;
      rec[QUEUE_HEADERS.RETRY_COUNT] = 0;
      rec[QUEUE_HEADERS.NEXT_RETRY_AT] = '';
      rec[QUEUE_HEADERS.LAST_ATTEMPT_AT] = new Date();
      rec[QUEUE_HEADERS.LAST_ERROR] = '';
      rec[QUEUE_HEADERS.DEAD_LETTER_AT] = '';
      outbox.push(rec);
    });

    logOutboxBatch_(outbox);
    logRun_('dispatchDigestByWindow_', 'INFO', `${label}ダイジェスト送信完了`, { sent, targets: groups.size });
    notifyUser_(`${label}ダイジェスト送信完了: ${sent}/${groups.size}`, 'INFO');
    return { sent, targets: groups.size };
  } catch (e) {
    logRun_('dispatchDigestByWindow_', 'ERROR', `${label}ダイジェスト送信失敗`, { message: e.message });
    notifyUser_(`${label}ダイジェスト送信に失敗しました: ${e.message}`, 'ERROR');
    return { sent: 0, targets: 0, error: e.message };
  }
}

function buildDigestPayload_(siteCode, records, window) {
  const list = Array.isArray(records) ? records : [];
  const top = list.slice(0, 12);

  const counters = {
    dueToday: 0,
    dueSoon: 0,
    overdue: 0,
    high: 0
  };

  top.forEach(rec => {
    const reason = normalizeQueueReason_(rec[QUEUE_HEADERS.REASON]);
    if (reason === QUEUE_OPTIONS.REASON.DUE_TODAY) counters.dueToday++;
    else if (reason === QUEUE_OPTIONS.REASON.DUE_IN_1D || reason === QUEUE_OPTIONS.REASON.DUE_IN_7D) counters.dueSoon++;
    else if (reason === QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY) counters.overdue++;

    if (normalizePriority_(rec[QUEUE_HEADERS.PRIORITY]) === 'high') counters.high++;
  });

  const title = `:spiral_calendar_pad: [${siteCode}] ${window === 'evening' ? '夕' : '朝'}ダイジェスト`;
  const summaryLines = [
    `対象件数: *${list.length}*`,
    `当日期限: *${counters.dueToday}*`,
    `直近期限: *${counters.dueSoon}*`,
    `期限超過: *${counters.overdue}*`,
    `高優先度: *${counters.high}*`
  ];

  const itemLines = top.map((rec, idx) => {
    const owner = rec[QUEUE_HEADERS.STAFF_SLACK_ID] ? `<@${rec[QUEUE_HEADERS.STAFF_SLACK_ID]}>` : String(rec[QUEUE_HEADERS.STAFF_NAME] || '-');
    const deadline = String(rec[QUEUE_HEADERS.DEADLINE_ISO] || '').slice(0, 10) || '-';
    const task = String(rec[QUEUE_HEADERS.TASK_NAME] || '-');
    const priority = normalizePriority_(rec[QUEUE_HEADERS.PRIORITY]) || '-';
    return `${idx + 1}. ${task} / ${owner} / ${deadline} / ${priority}`;
  });

  const blocks = [
    { type: 'section', text: { type: 'mrkdwn', text: `*${title}*` } },
    { type: 'section', text: { type: 'mrkdwn', text: summaryLines.join('\n') } }
  ];
  if (itemLines.length > 0) {
    blocks.push({ type: 'section', text: { type: 'mrkdwn', text: itemLines.join('\n') } });
  }

  return {
    text: `${title} (${list.length}件)`,
    blocks
  };
}
