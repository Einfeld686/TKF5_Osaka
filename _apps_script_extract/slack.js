function sendSlackMessage_(webhookUrl, message) {
  const payload = normalizeSlackPayload_(message);

  const response = UrlFetchApp.fetch(webhookUrl, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify(payload)
  });

  const statusCode = response.getResponseCode();
  const body = normalizeText_(response.getContentText());
  if (statusCode >= 200 && statusCode < 300) {
    return {
      ok: true,
      statusCode: statusCode,
      body: body
    };
  }

  Logger.log('Slack送信失敗: ' + statusCode + ' ' + body);
  return {
    ok: false,
    statusCode: statusCode,
    body: body
  };
}

function normalizeSlackPayload_(message) {
  if (typeof message === 'string') {
    return {
      text: message,
      mrkdwn: true
    };
  }

  const payload = {
    text: normalizeText_(message && message.text) || '通知',
    mrkdwn: true
  };

  if (message && Array.isArray(message.blocks) && message.blocks.length) {
    payload.blocks = message.blocks;
  }

  return payload;
}
