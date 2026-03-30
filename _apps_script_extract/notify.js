function runScheduledNotifications(options) {
  const runtimeOptions = options || {};
  const settings = getSettingsOrThrow_();
  const memberMap = loadMemberMap_(settings);
  const stateStore = loadStateStore_();
  const tasks = scanTaskSheets_(settings, memberMap);
  const seenAt = formatTimestamp_(new Date());
  const todayYmd = formatYmd_(new Date());
  const grouped = {};
  const pendingMarks = [];
  const seenKeys = new Set();

  tasks.forEach(function(task) {
    seenKeys.add(task.stateKey);
    const stateInfo = upsertTaskStateSnapshot_(stateStore, task, seenAt);
    const notifyType = resolveScheduledNotifyType_(task, settings, stateInfo.record, todayYmd, runtimeOptions);
    if (!notifyType) return;
    if (!grouped[notifyType]) grouped[notifyType] = [];
    grouped[notifyType].push(task);
    pendingMarks.push({
      record: stateInfo.record,
      notifyType: notifyType
    });
  });

  clearUnseenTaskSnapshots_(stateStore, seenKeys);
  flushStateStore_(stateStore);

  const messages = buildScheduledMessages_(grouped);
  if (!messages.length) {
    Logger.log('定時通知対象はありませんでした。');
    return { sent: false, count: 0 };
  }

  messages.forEach(function(message, index) {
    if (index > 0 && typeof Utilities.sleep === 'function') {
      Utilities.sleep(APP_CONFIG.SLACK_BATCH_INTERVAL_MS);
    }
    const result = sendSlackMessage_(settings.slackWebhookUrl, message);
    if (!result.ok) {
      throw new Error('Slack送信に失敗しました: HTTP ' + result.statusCode);
    }
  });

  const sentAt = formatTimestamp_(new Date());
  if (!runtimeOptions.skipSentMark) {
    pendingMarks.forEach(function(item) {
      markNotificationSent_(stateStore, item.record, item.notifyType, sentAt);
    });
    flushStateStore_(stateStore);
  }

  Logger.log('定時通知を送信しました: ' + pendingMarks.length + '件');
  return { sent: true, count: pendingMarks.length, messageCount: messages.length };
}

function handleTaskHeaderEdit(e) {
  try {
    const settings = getSettingsOrThrow_();
    if (!e || !e.range) return;
    if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;

    const sheet = e.range.getSheet();
    if (!isTaskSourceSheetName_(sheet.getName())) return;

    const row = e.range.getRow();
    const col = e.range.getColumn();
    if ([settings.taskNameRow, settings.deadlineRow, settings.fileUrlRow].indexOf(row) === -1) return;
    if (col < settings.taskStartColumn) return;

    const stateStore = loadStateStore_();
    const task = getTaskStateSnapshotForColumn_(sheet, settings, col);

    if (!task) {
      clearTaskStateSnapshot_(stateStore, sheet.getName(), col);
      flushStateStore_(stateStore);
      return;
    }

    upsertTaskStateSnapshot_(stateStore, task, formatTimestamp_(new Date()));
    flushStateStore_(stateStore);
    Logger.log('追加検知を更新しました: ' + task.sheetName + ' ' + task.taskName);
  } catch (error) {
    Logger.log('追加検知エラー: ' + error.message);
  }
}

function sendImmediateNotification() {
  const result = runScheduledNotifications({
    ignoreSentState: true,
    skipSentMark: true
  });
  if (result.sent) {
    showInfoAlert_('即時通知', 'Slackへ ' + result.count + ' 件の通知を ' + result.messageCount + ' 通にまとめて送信しました。');
  } else {
    showInfoAlert_('即時通知', '現時点で通知対象のタスクはありません。Slackには送信していません。');
  }
  return result;
}

function sendTestNotification() {
  return sendImmediateNotification();
}

function resolveScheduledNotifyType_(task, settings, stateRecord, todayYmd, options) {
  const runtimeOptions = options || {};
  if (!task.incompleteAssignees.length) return '';
  const diff = diffDaysBetweenYmd_(todayYmd, task.deadlineYmd);
  const shouldCheckSent = !runtimeOptions.ignoreSentState;

  const addedNotifyType = resolveAddedNotifyType_(settings, stateRecord, todayYmd, shouldCheckSent);
  if (addedNotifyType) {
    return addedNotifyType;
  }
  if (diff === 5 && settings.notifyOnDay5 && (!shouldCheckSent || !normalizeText_(stateRecord.day5_sent_at))) {
    return NOTIFY_TYPES.DAY_5;
  }
  if (diff === 3 && settings.notifyOnDay3 && (!shouldCheckSent || !normalizeText_(stateRecord.day3_sent_at))) {
    return NOTIFY_TYPES.DAY_3;
  }
  if (diff === 1 && settings.notifyOnDay1 && (!shouldCheckSent || !normalizeText_(stateRecord.day1_sent_at))) {
    return NOTIFY_TYPES.DAY_1;
  }
  if (diff === 0 && settings.notifyOnSameDay && (!shouldCheckSent || !normalizeText_(stateRecord.same_day_sent_at))) {
    return NOTIFY_TYPES.SAME_DAY;
  }
  if (shouldSendOverdueNotification_(diff, stateRecord, todayYmd, runtimeOptions)) {
    return NOTIFY_TYPES.OVERDUE;
  }
  return '';
}

function resolveAddedNotifyType_(settings, stateRecord, todayYmd, shouldCheckSent) {
  if (!settings.notifyOnAdded) return '';
  if (shouldCheckSent && normalizeText_(stateRecord.added_sent_at)) return '';
  const firstSeenYmd = extractYmdFromTimestamp_(stateRecord.first_seen_at);
  if (!firstSeenYmd) return '';
  return firstSeenYmd === todayYmd ? NOTIFY_TYPES.ADDED_TODAY : NOTIFY_TYPES.ADDED_RECENT;
}

function shouldSendOverdueNotification_(diff, stateRecord, todayYmd, options) {
  const runtimeOptions = options || {};
  return diff < 0 &&
    isFridayJst_() &&
    (runtimeOptions.ignoreSentState || !hasSentOverdueOnDate_(stateRecord, todayYmd));
}

function hasSentOverdueOnDate_(stateRecord, todayYmd) {
  return normalizeText_(stateRecord.overdue_sent_at).indexOf(todayYmd) === 0;
}

function buildScheduledMessage_(groupedTasks) {
  const messages = buildScheduledMessages_(groupedTasks);
  return messages.length ? messages[0] : '';
}

function buildScheduledMessages_(groupedTasks) {
  const messages = [];
  let current = createScheduledMessageAccumulator_();

  NOTIFY_TYPE_ORDER.forEach(function(type) {
    const tasks = groupedTasks[type] || [];
    if (!tasks.length) return;
    let hasTypeHeaderInCurrentMessage = false;

    tasks.forEach(function(task) {
      const taskPayload = buildTaskPayload_(task, type);
      const requiredBlocks = taskPayload.blocks.length + (hasTypeHeaderInCurrentMessage ? 0 : 1);

      if (current.taskCount > 0 &&
          current.blocks.length + requiredBlocks > APP_CONFIG.SLACK_MAX_BLOCKS_PER_MESSAGE) {
        messages.push(finalizeScheduledMessage_(current));
        current = createScheduledMessageAccumulator_();
        hasTypeHeaderInCurrentMessage = false;
      }

      if (!hasTypeHeaderInCurrentMessage) {
        if (current.taskCount > 0) current.textLines.push('');
        current.blocks.push(buildSlackSectionBlock_(buildNotifyTypeHeader_(type)));
        current.textLines.push(buildNotifyTypeHeader_(type));
        hasTypeHeaderInCurrentMessage = true;
      }

      if (current.textLines.length > 0) {
        const lastLine = current.textLines[current.textLines.length - 1];
        if (lastLine !== buildNotifyTypeHeader_(type) && lastLine !== '') current.textLines.push('');
      }

      current.blocks.push.apply(current.blocks, taskPayload.blocks);
      current.textLines.push(taskPayload.text);
      current.taskCount += 1;
    });
  });

  if (current.taskCount > 0) {
    messages.push(finalizeScheduledMessage_(current));
  }

  return messages;
}

function createScheduledMessageAccumulator_() {
  return {
    textLines: [':bell: 定時通知'],
    blocks: [buildSlackSectionBlock_(':bell: 定時通知')],
    taskCount: 0
  };
}

function finalizeScheduledMessage_(message) {
  return {
    text: message.textLines.join('\n'),
    blocks: message.blocks
  };
}

function formatTaskBlock_(task, notifyType) {
  return buildTaskText_(task, notifyType);
}

function buildTaskPayload_(task, notifyType) {
  const blocks = [
    buildSlackSectionBlock_(buildTaskText_(task, notifyType))
  ];
  if (task.fileUrl) {
    blocks.push({
      type: 'actions',
      elements: [
        {
          type: 'button',
          text: {
            type: 'plain_text',
            text: '関連ファイル'
          },
          url: task.fileUrl
        }
      ]
    });
  }
  return {
    text: buildTaskPlainText_(task, notifyType),
    blocks: blocks
  };
}

function buildTaskText_(task, notifyType) {
  const lines = [];
  lines.push(task.taskName);
  lines.push(buildTaskMetaLine_(task));
  lines.push('未完了: ' + task.incompleteAssignees.length + '名');
  lines.push('');
  lines.push('担当者');
  lines.push(formatAssigneeBlockText_(task.incompleteAssignees));
  return lines.join('\n');
}

function buildTaskPlainText_(task, notifyType) {
  const lines = [];
  lines.push(task.taskName);
  lines.push(buildTaskMetaLine_(task));
  lines.push('未完了: ' + task.incompleteAssignees.length + '名');
  lines.push('');
  lines.push('担当者');
  task.incompleteAssignees.forEach(function(item) {
    lines.push('・' + item.mention);
  });
  if (task.fileUrl) {
    lines.push('');
    lines.push('関連ファイル: ' + task.fileUrl);
  }
  return lines.join('\n');
}

function formatAssigneeBlockText_(assignees) {
  return assignees.map(function(item) {
    return '・' + item.mention;
  }).join('\n');
}

function buildNotifyTypeHeader_(notifyType) {
  return ':date: ' + notifyType;
}

function buildTaskMetaLine_(task) {
  return task.sheetName + ' | 期限: ' + formatReadableDeadline_(task.deadlineDate);
}

function buildSlackSectionBlock_(text) {
  return {
    type: 'section',
    text: {
      type: 'mrkdwn',
      text: text
    }
  };
}
