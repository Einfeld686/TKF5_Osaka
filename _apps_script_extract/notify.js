function runScheduledNotifications(options) {
  const profile = createPerformanceTracker_('定時通知');
  const runtimeOptions = options || {};
  const settings = getSettingsOrThrow_();
  logPerformanceStep_(profile, '設定読込', {
    scheduledTime: settings.scheduledTime
  });
  const tasks = scanTaskSheets_(settings, null);
  logPerformanceStep_(profile, '月シート走査', {
    tasks: tasks.length
  });
  const todayYmd = formatYmd_(new Date());
  const seenAt = formatTimestamp_(new Date());
  const evaluation = withDocumentLock_('定時通知のstate更新', function() {
    const stateStore = loadStateStore_();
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
        stateKey: task.stateKey,
        snapshotHash: task.snapshotHash,
        notifyType: notifyType
      });
    });

    clearUnseenTaskSnapshots_(stateStore, seenKeys);
    flushStateStore_(stateStore);
    return {
      grouped: grouped,
      pendingMarks: pendingMarks
    };
  });
  logPerformanceStep_(profile, 'state更新', {
    candidates: evaluation ? evaluation.pendingMarks.length : 0
  });

  if (!evaluation) {
    finishPerformanceTracker_(profile, {
      result: 'lock-failed'
    });
    return { sent: false, count: 0 };
  }

  if (!evaluation.pendingMarks.length) {
    Logger.log('定時通知対象はありませんでした。');
    finishPerformanceTracker_(profile, {
      sent: false,
      candidates: 0
    });
    return { sent: false, count: 0 };
  }

  const memberMap = loadMemberMap_(settings);
  logPerformanceStep_(profile, '名簿読込', {
    members: memberMap.size
  });
  applyMentionLabelsToGroupedTasks_(evaluation.grouped, memberMap);
  const messages = buildScheduledMessages_(evaluation.grouped);
  logPerformanceStep_(profile, 'メッセージ構築', {
    messages: messages.length,
    tasks: evaluation.pendingMarks.length
  });

  messages.forEach(function(message, index) {
    if (index > 0 && typeof Utilities.sleep === 'function') {
      Utilities.sleep(APP_CONFIG.SLACK_BATCH_INTERVAL_MS);
    }
    const result = sendSlackMessage_(settings.slackWebhookUrl, message);
    if (!result.ok) {
      throw new Error('Slack送信に失敗しました: HTTP ' + result.statusCode);
    }
  });
  logPerformanceStep_(profile, 'Slack送信', {
    messages: messages.length
  });

  const sentAt = formatTimestamp_(new Date());
  if (!runtimeOptions.skipSentMark) {
    withDocumentLock_('定時通知の送信済み反映', function() {
      const stateStore = loadStateStore_();
      evaluation.pendingMarks.forEach(function(item) {
        markNotificationSentIfSnapshotMatches_(stateStore, item.stateKey, item.notifyType, item.snapshotHash, sentAt);
      });
      flushStateStore_(stateStore);
    });
    logPerformanceStep_(profile, '送信済み反映', {
      marks: evaluation.pendingMarks.length
    });
  }

  Logger.log('定時通知を送信しました: ' + evaluation.pendingMarks.length + '件');
  finishPerformanceTracker_(profile, {
    sent: true,
    tasks: evaluation.pendingMarks.length,
    messages: messages.length
  });
  return { sent: true, count: evaluation.pendingMarks.length, messageCount: messages.length };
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

    const task = getTaskStateSnapshotForColumn_(sheet, settings, col);
    withDocumentLock_('追加検知のstate更新', function() {
      if (!task) {
        clearSingleTaskStateSnapshot_(sheet.getName(), col);
        return;
      }
      upsertSingleTaskStateSnapshot_(task, formatTimestamp_(new Date()));
    });
    if (!task) return;
    Logger.log('追加検知を更新しました: ' + task.sheetName + ' ' + task.taskName);
  } catch (error) {
    Logger.log('追加検知エラー: ' + error.message);
  }
}

function sendImmediateNotification() {
  const result = runImmediateNotificationPreview_();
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

function runImmediateNotificationPreview_() {
  const profile = createPerformanceTracker_('即時通知');
  const settings = getSettingsOrThrow_();
  logPerformanceStep_(profile, '設定読込', {
    scheduledTime: settings.scheduledTime
  });
  const tasks = scanTaskSheets_(settings, null);
  logPerformanceStep_(profile, '月シート走査', {
    tasks: tasks.length
  });
  if (!tasks.length) {
    finishPerformanceTracker_(profile, {
      sent: false,
      tasks: 0
    });
    return { sent: false, count: 0 };
  }

  const stateStore = loadStateStore_();
  logPerformanceStep_(profile, 'state読込', {
    records: stateStore.records.size
  });
  const grouped = {};
  const todayYmd = formatYmd_(new Date());

  tasks.forEach(function(task) {
    const stateRecord = stateStore.records.get(task.stateKey) || createEmptyStateRecord_(task.sheetName, task.taskCol);
    const notifyType = resolveScheduledNotifyType_(task, settings, stateRecord, todayYmd, {
      ignoreSentState: true
    });
    if (!notifyType) return;
    if (!grouped[notifyType]) grouped[notifyType] = [];
    grouped[notifyType].push(task);
  });

  const count = countGroupedTasks_(grouped);
  logPerformanceStep_(profile, '通知候補判定', {
    candidates: count
  });
  if (!count) {
    finishPerformanceTracker_(profile, {
      sent: false,
      tasks: tasks.length,
      candidates: 0
    });
    return { sent: false, count: 0 };
  }

  const memberMap = loadMemberMap_(settings);
  logPerformanceStep_(profile, '名簿読込', {
    members: memberMap.size
  });
  applyMentionLabelsToGroupedTasks_(grouped, memberMap);
  const messages = buildScheduledMessages_(grouped);
  logPerformanceStep_(profile, 'メッセージ構築', {
    messages: messages.length,
    tasks: count
  });
  messages.forEach(function(message, index) {
    if (index > 0 && typeof Utilities.sleep === 'function') {
      Utilities.sleep(APP_CONFIG.SLACK_BATCH_INTERVAL_MS);
    }
    const result = sendSlackMessage_(settings.slackWebhookUrl, message);
    if (!result.ok) {
      throw new Error('Slack送信に失敗しました: HTTP ' + result.statusCode);
    }
  });
  logPerformanceStep_(profile, 'Slack送信', {
    messages: messages.length
  });

  finishPerformanceTracker_(profile, {
    sent: true,
    tasks: count,
    messages: messages.length
  });
  return { sent: true, count: count, messageCount: messages.length };
}

function applyMentionLabelsToGroupedTasks_(groupedTasks, memberMap) {
  Object.keys(groupedTasks).forEach(function(notifyType) {
    groupedTasks[notifyType].forEach(function(task) {
      task.incompleteAssignees = task.incompleteAssignees.map(function(assignee) {
        return {
          name: assignee.name,
          mention: resolveMentionLabel_(assignee.name, memberMap)
        };
      });
    });
  });
}

function countGroupedTasks_(groupedTasks) {
  return Object.keys(groupedTasks).reduce(function(total, key) {
    return total + groupedTasks[key].length;
  }, 0);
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
  if (shouldSendOverdueNotification_(diff, settings, stateRecord, todayYmd, runtimeOptions)) {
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

function shouldSendOverdueNotification_(diff, settings, stateRecord, todayYmd, options) {
  const runtimeOptions = options || {};
  return diff < 0 &&
    settings.notifyOnOverdue !== false &&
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
  const spreadsheetUrl = getScheduledNotificationSpreadsheetUrl_();
  const textLines = [':bell: 定時通知'];
  const blocks = [buildSlackSectionBlock_(':bell: 定時通知')];
  if (spreadsheetUrl) {
    textLines.push(spreadsheetUrl);
    blocks.push(buildSlackLinkButtonBlock_('お仕事管理シートを開く', spreadsheetUrl));
  }
  return {
    textLines: textLines,
    blocks: blocks,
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
    blocks.push(buildSlackLinkButtonBlock_('関連ファイル', task.fileUrl));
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

function getScheduledNotificationSpreadsheetUrl_() {
  try {
    const spreadsheet = getActiveSpreadsheet_();
    if (!spreadsheet || typeof spreadsheet.getUrl !== 'function') return '';
    return normalizeText_(spreadsheet.getUrl());
  } catch (_error) {
    return '';
  }
}

function buildSlackLinkButtonBlock_(label, url) {
  return {
    type: 'actions',
    elements: [
      {
        type: 'button',
        text: {
          type: 'plain_text',
          text: label
        },
        url: url
      }
    ]
  };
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
