// Slack投稿＆メッセージ生成Code

/** Slack 投稿とメッセージ生成 **/

function postToSlack_(webhookUrl, payload) {
  return postToSlackResult_(webhookUrl, payload).ok;
}

function postToSlackResult_(webhookUrl, payload) {
  try {
    const res = UrlFetchApp.fetch(webhookUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const body = String(res.getContentText() || '');
    if (code >= 300) {
      console.error('Slack error', code, body);
      return { ok: false, code, body, error: '', retryAfterSec: parseRetryAfterFromBody_(body) };
    }
    return { ok: true, code, body, error: '', retryAfterSec: 0 };
  } catch (e) {
    console.error('Slack fetch error', e);
    return { ok: false, code: null, body: '', error: String(e && e.message ? e.message : e), retryAfterSec: 0 };
  }
}

function postToSlackBotResult_(botToken, method, bodyObj) {
  const token = String(botToken || '').trim();
  if (!token) return { ok: false, code: null, body: '', error: 'SLACK_BOT_TOKEN未設定', retryAfterSec: 0 };

  const apiMethod = String(method || 'chat.postMessage').trim();
  const url = `https://slack.com/api/${apiMethod}`;

  try {
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        Authorization: `Bearer ${token}`
      },
      payload: JSON.stringify(bodyObj || {}),
      muteHttpExceptions: true
    });
    const code = Number(res.getResponseCode());
    const text = String(res.getContentText() || '');

    let parsed = null;
    try { parsed = JSON.parse(text); } catch (_) { parsed = null; }
    const slackOk = !!(parsed && parsed.ok === true);
    const ok = code < 300 && slackOk;
    const errText = parsed && parsed.error ? String(parsed.error) : (ok ? '' : text);

    return {
      ok,
      code,
      body: text,
      error: errText,
      ts: parsed && parsed.ts ? String(parsed.ts) : '',
      channel: parsed && parsed.channel ? String(parsed.channel) : String((bodyObj && bodyObj.channel) || ''),
      retryAfterSec: parseRetryAfterFromBody_(text)
    };
  } catch (e) {
    return { ok: false, code: null, body: '', error: String(e && e.message ? e.message : e), retryAfterSec: 0 };
  }
}

function parseRetryAfterFromBody_(text) {
  const body = String(text || '').trim();
  if (!body) return 0;
  const m = body.match(/retry[_-]?after["'\s:=]+(\d+)/i);
  if (!m) return 0;
  const sec = Number(m[1]);
  if (!isFinite(sec) || sec <= 0) return 0;
  return Math.floor(sec);
}

function isRetryableSlackFailure_(result) {
  if (!result || result.ok) return false;
  if (result.error) {
    const text = String(result.error || '').toLowerCase();
    if (text.indexOf('invalid') >= 0 || text.indexOf('not_found') >= 0 || text.indexOf('missing') >= 0) {
      return false;
    }
    return true;
  }

  const code = Number(result.code);
  if (!isFinite(code)) return true;
  if (code === 429) return true;
  if (code >= 500) return true;
  return false;
}

function sendSlackMessage_(destination, payload, options) {
  const dest = destination || {};
  const opts = options || {};
  const basePayload = payload || {};
  const allowInteractive = (opts.allowInteractive !== false);

  const botToken = String(opts.botToken || getSecretProperty_('SLACK_BOT_TOKEN', '')).trim();
  const useBot = !!(APP_CONFIG.SLACK_BOT_MODE_ENABLED || opts.forceBot) && !!botToken;

  let finalPayload = Object.assign({}, basePayload);
  const templateId = normalizeTemplateId_(opts.templateId || dest.templateId || '');
  const templateDef = templateId ? loadTemplateDefinition_(templateId) : null;
  if (templateDef && opts.templateContext) {
    finalPayload = buildPayloadFromTemplateDefinition_(templateDef, opts.templateContext, finalPayload) || finalPayload;
  }

  if (allowInteractive && APP_CONFIG.INTERACTIVE_ACTIONS_ENABLED) {
    finalPayload = appendInteractiveActionsToPayload_(finalPayload, opts.interactiveMeta || null);
  }

  if (useBot) {
    const method = opts.updateTs ? 'chat.update' : 'chat.postMessage';
    const channel = String(opts.channelId || dest.channelId || dest.destinationId || '').trim();
    if (!channel) {
      return { ok: false, error: 'Bot送信先channel未設定', code: null, body: '', retryAfterSec: 0 };
    }

    const body = {
      channel,
      text: String(finalPayload.text || ''),
      blocks: finalPayload.blocks || []
    };
    if (opts.threadTs) body.thread_ts = String(opts.threadTs);
    if (opts.updateTs) body.ts = String(opts.updateTs);

    const botRes = postToSlackBotResult_(botToken, method, body);
    return Object.assign({ mode: 'bot' }, botRes);
  }

  const webhookUrl = String(opts.webhookUrl || dest.webhookUrl || dest.webhook || '').trim();
  if (!webhookUrl) {
    return { ok: false, error: 'Webhook未設定', code: null, body: '', retryAfterSec: 0 };
  }
  const webhookRes = postToSlackResult_(webhookUrl, finalPayload);
  return Object.assign({ mode: 'webhook' }, webhookRes);
}

function appendInteractiveActionsToPayload_(payload, interactiveMeta) {
  const base = payload || {};
  const blocks = Array.isArray(base.blocks) ? base.blocks.slice() : [];
  const meta = interactiveMeta || {};
  const value = buildInteractiveActionValue_(meta);

  const actions = [
    {
      type: 'button',
      text: { type: 'plain_text', text: '完了' },
      style: 'primary',
      action_id: 'complete_task',
      value
    },
    {
      type: 'button',
      text: { type: 'plain_text', text: 'スヌーズ24h' },
      action_id: 'snooze_24h',
      value
    },
    {
      type: 'button',
      text: { type: 'plain_text', text: 'スヌーズ72h' },
      action_id: 'snooze_72h',
      value
    },
    {
      type: 'button',
      text: { type: 'plain_text', text: '担当変更' },
      action_id: 'reassign_owner',
      value
    }
  ];

  blocks.push({ type: 'actions', elements: actions });
  return {
    text: String(base.text || ''),
    blocks
  };
}

function buildInteractiveActionValue_(meta) {
  const m = meta || {};
  const out = {
    queueKey: String(m.queueKey || '').trim(),
    eventId: String(m.eventId || '').trim(),
    spreadsheetId: String(m.spreadsheetId || '').trim(),
    sheetName: String(m.sheetName || '').trim(),
    cellA1: String(m.cellA1 || '').trim(),
    reassignTo: String(m.reassignTo || '').replace(/[<@>]/g, '').trim()
  };
  return JSON.stringify(out);
}

function validateSlackConnectivity_() {
  notifyUser_('Slack接続チェックを開始します...', 'INFO');
  try {
    const cfg = cfgLoadAll().find(r => r[CONFIG_HEADERS.ENABLED] && String(r[CONFIG_HEADERS.SLACK_WEBHOOK] || '').trim());
    const webhook = cfg ? String(cfg[CONFIG_HEADERS.SLACK_WEBHOOK] || '').trim() : '';
    const botToken = getSecretProperty_('SLACK_BOT_TOKEN', '');
    const appEnabled = String(getSecretProperty_('SLACK_APP_ENABLED', '') || '').toLowerCase() === 'true';

    let webhookOk = false;
    let botOk = false;

    if (webhook) {
      const res = postToSlackResult_(webhook, { text: '[healthcheck] webhook connectivity test' });
      webhookOk = !!res.ok;
      if (!res.ok) logRun_('validateSlackConnectivity_', 'WARN', 'Webhook接続失敗', { code: res.code, error: res.error, body: res.body });
    }

    if (appEnabled && botToken) {
      const res = postToSlackBotResult_(botToken, 'auth.test', {});
      botOk = !!res.ok;
      if (!res.ok) logRun_('validateSlackConnectivity_', 'WARN', 'Bot接続失敗', { code: res.code, error: res.error, body: res.body });
    }

    const msg = `Slack接続チェック完了: webhook=${webhookOk ? 'OK' : 'NG'} / bot=${appEnabled ? (botOk ? 'OK' : 'NG') : 'SKIP'}`;
    notifyUser_(msg, (webhookOk && (botOk || !appEnabled)) ? 'INFO' : 'WARN');
    return { ok: webhookOk && (botOk || !appEnabled), webhookOk, botOk, appEnabled };
  } catch (e) {
    notifyUser_(`Slack接続チェックに失敗しました: ${e.message}`, 'ERROR');
    return { ok: false, error: e.message };
  }
}

function buildPayloadByTemplate_(templateId, rec, opts) {
  const options = opts || {};
  const id = normalizeTemplateId_(templateId);

  if (id === RULE_OPTIONS.TEMPLATE_ID.IMMEDIATE_BASIC) {
    const siteCode = String(options.siteCode || (rec && rec[QUEUE_HEADERS.SITE_CODE]) || '').trim();
    const context = options.immediateContext || null;
    if (context) {
      return buildImmediatePayload_(siteCode, context);
    }
    if (rec) {
      const deadlineText = (rec[QUEUE_HEADERS.DEADLINE_ISO] || '').slice(0, 10);
      return buildImmediatePayload_(siteCode, {
        staffName: rec[QUEUE_HEADERS.STAFF_NAME],
        slackId: rec[QUEUE_HEADERS.STAFF_SLACK_ID],
        taskName: rec[QUEUE_HEADERS.TASK_NAME],
        deadlineText,
        fileUrl: rec[QUEUE_HEADERS.FILE_URL],
        cellLink: rec[QUEUE_HEADERS.CELL_LINK],
        checked: false
      });
    }
    return null;
  }

  if (id === RULE_OPTIONS.TEMPLATE_ID.DEADLINE_REMINDER || id === RULE_OPTIONS.TEMPLATE_ID.OVERDUE_WEEKLY) {
    if (!rec) return null;
    return buildOverduePayload_(rec);
  }

  if (rec) return buildOverduePayload_(rec);
  if (options.immediateContext) {
    return buildImmediatePayload_(String(options.siteCode || ''), options.immediateContext);
  }
  return null;
}

function buildImmediatePayload_(siteCode, { staffName, slackId, taskName, deadlineText, fileUrl, cellLink, checked }) {
  const who = slackId ? `<@${slackId}>` : staffName;
  const statusEmoji = checked ? ':white_check_mark:' : ':white_large_square:';
  const title = `${statusEmoji} [${siteCode}] ${taskName}`;

  const fields = [
    { type: 'mrkdwn', text: `*担当*\n${who}` },
    { type: 'mrkdwn', text: `*期限*\n${deadlineText || '-'}` }
  ];

  const blocks = [
    { type: 'section', text: { type: 'mrkdwn', text: `*${title}*` } },
    { type: 'section', fields }
  ];

  const actions = [];
  if (cellLink) actions.push({ type: 'button', text: { type: 'plain_text', text: 'セルを開く' }, url: cellLink });
  if (fileUrl) actions.push({ type: 'button', text: { type: 'plain_text', text: '関連ファイル' }, url: fileUrl });
  if (actions.length) blocks.push({ type: 'actions', elements: actions });

  return { text: title, blocks };
}

function buildOverduePayload_(rec) {
  const who = rec[QUEUE_HEADERS.STAFF_SLACK_ID] ? `<@${rec[QUEUE_HEADERS.STAFF_SLACK_ID]}>` : rec[QUEUE_HEADERS.STAFF_NAME];
  const deadlineYmd = (rec[QUEUE_HEADERS.DEADLINE_ISO] || '').slice(0, 10);
  const reason = normalizeQueueReason_(rec[QUEUE_HEADERS.REASON]);

  let titlePrefix = '期限通知';
  let emoji = ':alarm_clock:';
  if (reason === QUEUE_OPTIONS.REASON.DUE_IN_7D) {
    titlePrefix = '期限1週間前';
    emoji = ':spiral_calendar_pad:';
  } else if (reason === QUEUE_OPTIONS.REASON.DUE_IN_1D) {
    titlePrefix = '期限前日';
    emoji = ':spiral_calendar_pad:';
  } else if (reason === QUEUE_OPTIONS.REASON.DUE_TODAY) {
    titlePrefix = '期限当日';
    emoji = ':alarm_clock:';
  } else if (reason === QUEUE_OPTIONS.REASON.OVERDUE_WEEKLY) {
    titlePrefix = '期限超過（週次）';
    emoji = ':rotating_light:';
  }

  const title = `${emoji} [${rec[QUEUE_HEADERS.SITE_CODE]}] ${titlePrefix}: ${rec[QUEUE_HEADERS.TASK_NAME]}`;

  const fields = [
    { type: 'mrkdwn', text: `*担当*\n${who}` },
    { type: 'mrkdwn', text: `*期限*\n${deadlineYmd || '-'}` }
  ];

  const blocks = [
    { type: 'section', text: { type: 'mrkdwn', text: `*${title}*` } },
    { type: 'section', fields }
  ];
  const actions = [];
  if (rec[QUEUE_HEADERS.CELL_LINK]) actions.push({ type: 'button', text: { type: 'plain_text', text: 'セルを開く' }, url: rec[QUEUE_HEADERS.CELL_LINK] });
  if (rec[QUEUE_HEADERS.FILE_URL]) actions.push({ type: 'button', text: { type: 'plain_text', text: '関連ファイル' }, url: rec[QUEUE_HEADERS.FILE_URL] });
  if (actions.length) blocks.push({ type: 'actions', elements: actions });

  return { text: title, blocks };
}
