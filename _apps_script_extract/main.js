function onOpen() {
  rememberBoundSpreadsheetId_(SpreadsheetApp.getActiveSpreadsheet());
  cleanupLegacyStateSheetIfPresent_();
  SpreadsheetApp.getUi()
    .createMenu(APP_CONFIG.MENU_NAME)
    .addItem('設定シートを初期化', 'initializeSettingsSheet')
    .addItem('設定をチェック', 'validateSettings')
    .addItem('即時通知', 'sendImmediateNotification')
    .addSeparator()
    .addItem('通知トリガーを作成', 'createNotificationTriggers')
    .addToUi();
}

function cleanupLegacyStateSheetIfPresent_() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) return;
    const legacySheet = spreadsheet.getSheetByName(APP_CONFIG.LEGACY_STATE_SHEET_NAME);
    if (!legacySheet) return;
    spreadsheet.deleteSheet(legacySheet);
    Logger.log('旧シートを削除しました: ' + APP_CONFIG.LEGACY_STATE_SHEET_NAME);
  } catch (error) {
    Logger.log('旧シート削除はスキップしました: ' + error);
  }
}

function createNotificationTriggers() {
  const settings = getSettingsOrThrow_();
  recreateScheduledTrigger_(settings);
  deleteLegacyImmediateTriggers_();
  showInfoAlert_(
    'トリガー設定',
    '通知トリガーを作成しました。\n' +
    '定時通知: ' + settings.scheduledTime + '\n' +
    '\n' +
    'この操作はトリガー作成のみを行います。\n' +
    '以後の通知判定は定時通知時に自動で行われます。'
  );
  return {
    scheduledTime: settings.scheduledTime
  };
}

function recreateScheduledTrigger_(settings) {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getEventType() !== ScriptApp.EventType.CLOCK) return;
    if (['runScheduledNotifications', 'DailyChecks'].indexOf(trigger.getHandlerFunction()) === -1) return;
    ScriptApp.deleteTrigger(trigger);
  });

  const timeParts = settings.scheduledTimeParts;
  let builder = ScriptApp.newTrigger('runScheduledNotifications')
    .timeBased()
    .inTimezone(APP_CONFIG.TIMEZONE)
    .atHour(timeParts.hour)
    .everyDays(1);

  builder = builder.nearMinute(timeParts.minute);
  builder.create();
}

function deleteLegacyImmediateTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getEventType() !== ScriptApp.EventType.ON_EDIT) return;
    if (trigger.getHandlerFunction() !== 'handleTaskHeaderEdit') return;
    ScriptApp.deleteTrigger(trigger);
  });
}

function runScheduledNotifications() {
  const result = withDocumentLock_('定時通知', function() {
    return runNotificationFlow_({
      preview: false,
      ignoreSentState: false
    });
  });

  if (!result) return { sent: false, count: 0 };
  return result;
}

function DailyChecks() {
  return runScheduledNotifications();
}

function sendImmediateNotification() {
  const result = runNotificationFlow_({
    preview: true,
    ignoreSentState: true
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

function runNotificationFlow_(options) {
  const runtimeOptions = options || {};
  const settings = getSettingsOrThrow_();
  const tasks = scanTaskSheets_(settings);
  const state = loadNotificationState_();
  const evaluation = evaluateNotificationCandidates_(tasks, settings, state, runtimeOptions);

  if (!evaluation.count) {
    if (!runtimeOptions.preview) {
      persistNotificationState_(state, tasks, []);
      Logger.log('定時通知対象はありませんでした。');
    }
    return { sent: false, count: 0 };
  }

  const memberMap = loadMemberMap_(settings);
  applyMentionLabelsToGroupedTasks_(evaluation.grouped, memberMap);
  const messages = buildScheduledMessages_(evaluation.grouped);
  sendSlackMessages_(settings.slackWebhookUrl, messages);

  if (!runtimeOptions.preview) {
    persistNotificationState_(state, tasks, evaluation.sentKeys);
    Logger.log('定時通知を送信しました: ' + evaluation.count + '件');
  }

  return {
    sent: true,
    count: evaluation.count,
    messageCount: messages.length
  };
}

function evaluateNotificationCandidates_(tasks, settings, state, options) {
  const runtimeOptions = options || {};
  const todayYmd = formatYmd_(new Date());
  const grouped = {};
  const sentKeys = [];

  tasks.forEach(function(task) {
    const notifyType = resolveNotifyType_(task, settings, state, todayYmd, runtimeOptions);
    if (!notifyType) return;
    if (!grouped[notifyType]) grouped[notifyType] = [];
    grouped[notifyType].push(task);
    sentKeys.push(buildSentPropertyKey_(task, notifyType, todayYmd));
  });

  return {
    grouped: grouped,
    sentKeys: sentKeys,
    count: countGroupedTasks_(grouped)
  };
}

function resolveNotifyType_(task, settings, state, todayYmd, options) {
  const runtimeOptions = options || {};
  if (!task.incompleteAssigneeNames.length) return '';

  const previousSignature = state.knownBySlot.get(task.slotKey) || '';
  const isNewTask = state.initialized && previousSignature !== task.signature;
  const ignoreSentState = !!runtimeOptions.ignoreSentState;

  if (settings.notifyOnAdded && isNewTask) {
    const addedSentKey = buildSentPropertyKey_(task, NOTIFY_TYPES.ADDED, todayYmd);
    if (ignoreSentState || !state.sentKeys.has(addedSentKey)) {
      return NOTIFY_TYPES.ADDED;
    }
  }

  const diff = diffDaysBetweenYmd_(todayYmd, task.deadlineYmd);
  if (diff === 5 && settings.notifyOnDay5) {
    return shouldSendBySentKey_(state, task, NOTIFY_TYPES.DAY_5, todayYmd, ignoreSentState) ? NOTIFY_TYPES.DAY_5 : '';
  }
  if (diff === 3 && settings.notifyOnDay3) {
    return shouldSendBySentKey_(state, task, NOTIFY_TYPES.DAY_3, todayYmd, ignoreSentState) ? NOTIFY_TYPES.DAY_3 : '';
  }
  if (diff === 1 && settings.notifyOnDay1) {
    return shouldSendBySentKey_(state, task, NOTIFY_TYPES.DAY_1, todayYmd, ignoreSentState) ? NOTIFY_TYPES.DAY_1 : '';
  }
  if (diff === 0 && settings.notifyOnSameDay) {
    return shouldSendBySentKey_(state, task, NOTIFY_TYPES.SAME_DAY, todayYmd, ignoreSentState) ? NOTIFY_TYPES.SAME_DAY : '';
  }
  if (diff < 0 && settings.notifyOnOverdue && isFridayJst_()) {
    return shouldSendBySentKey_(state, task, NOTIFY_TYPES.OVERDUE, todayYmd, ignoreSentState) ? NOTIFY_TYPES.OVERDUE : '';
  }
  return '';
}

function shouldSendBySentKey_(state, task, notifyType, todayYmd, ignoreSentState) {
  if (ignoreSentState) return true;
  return !state.sentKeys.has(buildSentPropertyKey_(task, notifyType, todayYmd));
}

function countGroupedTasks_(groupedTasks) {
  return Object.keys(groupedTasks).reduce(function(total, key) {
    return total + groupedTasks[key].length;
  }, 0);
}

function scanTaskSheets_(settings) {
  const spreadsheet = getActiveSpreadsheet_();
  const sheets = spreadsheet.getSheets().filter(function(sheet) {
    return isTaskSourceSheetName_(sheet.getName());
  });
  const tasks = [];

  sheets.forEach(function(sheet) {
    tasks.push.apply(tasks, scanTasksFromSheet_(sheet, settings));
  });

  return tasks;
}

function scanTasksFromSheet_(sheet, settings) {
  const scanContext = buildTaskScanContext_(sheet, settings);
  if (!scanContext) return [];
  const tasks = [];

  scanContext.activeTaskColumns.forEach(function(taskCol) {
    const task = buildTaskSnapshotFromScanContext_(scanContext, settings, taskCol);
    if (task) tasks.push(task);
  });

  return tasks;
}

function buildTaskScanContext_(sheet, settings) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < settings.staffStartRow || lastColumn < settings.taskStartColumn) return null;

  const taskColumnCount = lastColumn - settings.taskStartColumn + 1;
  const taskNameRow = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, 1, taskColumnCount).getDisplayValues()[0];
  const activeTaskColumns = [];
  taskNameRow.forEach(function(value, index) {
    if (normalizeText_(value)) activeTaskColumns.push(settings.taskStartColumn + index);
  });
  if (!activeTaskColumns.length) return null;

  const headerRowCount = settings.fileUrlRow - settings.taskNameRow + 1;
  const headerRawValues = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, headerRowCount, taskColumnCount).getValues();
  const headerDisplayValues = sheet.getRange(settings.taskNameRow, settings.taskStartColumn, headerRowCount, taskColumnCount).getDisplayValues();
  const staffCount = lastRow - settings.staffStartRow + 1;
  const staffNames = sheet.getRange(settings.staffStartRow, settings.taskStaffNameColumn, staffCount, 1).getDisplayValues();
  const staffEntries = buildStaffEntries_(staffNames);
  const checkboxSegments = buildCheckboxSegments_(sheet, settings, activeTaskColumns, staffCount);

  return {
    sheetName: sheet.getName(),
    activeTaskColumns: activeTaskColumns,
    headerRawValues: headerRawValues,
    headerDisplayValues: headerDisplayValues,
    staffEntries: staffEntries,
    checkboxSegments: checkboxSegments
  };
}

function buildTaskSnapshotFromScanContext_(scanContext, settings, taskCol) {
  const headerIndex = taskCol - settings.taskStartColumn;
  const deadlineRowIndex = settings.deadlineRow - settings.taskNameRow;
  const fileUrlRowIndex = settings.fileUrlRow - settings.taskNameRow;
  const taskName = normalizeText_(scanContext.headerDisplayValues[0][headerIndex]);
  const deadlineValue = scanContext.headerRawValues[deadlineRowIndex][headerIndex];
  if (!taskName || !isValidDateObject_(deadlineValue)) return null;

  const checkboxCol = settings.checkboxStartColumn + (taskCol - settings.taskStartColumn);
  const checkboxSegment = findCheckboxSegmentForColumn_(scanContext.checkboxSegments, taskCol);
  if (!checkboxSegment) return null;
  const checkboxIndex = checkboxCol - checkboxSegment.checkboxStartCol;
  const fileUrl = normalizeText_(scanContext.headerDisplayValues[fileUrlRowIndex][headerIndex]);
  const deadlineYmd = formatYmd_(deadlineValue);
  const assigneeNames = [];

  for (let rowIndex = 0; rowIndex < scanContext.staffEntries.length; rowIndex++) {
    const staffEntry = scanContext.staffEntries[rowIndex];
    if (!staffEntry.isTarget) continue;
    if (checkboxSegment.checkboxValues[rowIndex][checkboxIndex] === true) continue;
    assigneeNames.push(staffEntry.name);
  }

  return buildTaskSnapshotRecord_(
    scanContext.sheetName,
    taskCol,
    checkboxCol,
    taskName,
    deadlineValue,
    deadlineYmd,
    fileUrl,
    assigneeNames
  );
}

function buildTaskSnapshotFromGrid_(sheetName, rawValues, displayValues, settings, taskCol) {
  const taskName = normalizeText_(displayValues[settings.taskNameRow - 1][taskCol - 1]);
  const deadlineValue = rawValues[settings.deadlineRow - 1][taskCol - 1];
  if (!taskName || !isValidDateObject_(deadlineValue)) return null;

  const checkboxCol = settings.checkboxStartColumn + (taskCol - settings.taskStartColumn);
  const deadlineYmd = formatYmd_(deadlineValue);
  const fileUrl = normalizeText_(displayValues[settings.fileUrlRow - 1][taskCol - 1]);
  const assigneeNames = [];

  for (let rowIndex = settings.staffStartRow - 1; rowIndex < rawValues.length; rowIndex++) {
    const staffName = normalizeText_(displayValues[rowIndex][settings.taskStaffNameColumn - 1]);
    if (!staffName || isSpreadsheetErrorText_(staffName)) continue;
    if (rawValues[rowIndex][checkboxCol - 1] === true) continue;
    assigneeNames.push(staffName);
  }

  return buildTaskSnapshotRecord_(
    sheetName,
    taskCol,
    checkboxCol,
    taskName,
    deadlineValue,
    deadlineYmd,
    fileUrl,
    assigneeNames
  );
}

function buildTaskSnapshotRecord_(sheetName, taskCol, checkboxCol, taskName, deadlineValue, deadlineYmd, fileUrl, assigneeNames) {
  const signature = buildTaskSignature_(taskName, deadlineYmd, fileUrl);
  return {
    slotKey: buildTaskSlotKey_(sheetName, taskCol),
    sheetName: sheetName,
    taskCol: taskCol,
    taskColLetter: numberToColumnLetter_(taskCol),
    checkboxCol: checkboxCol,
    taskName: taskName,
    deadlineDate: new Date(deadlineValue.getTime()),
    deadlineYmd: deadlineYmd,
    fileUrl: fileUrl,
    incompleteAssigneeNames: assigneeNames,
    incompleteAssignees: assigneeNames.map(function(name) {
      return { name: name, mention: name };
    }),
    signature: signature,
    signatureDigest: digestText_(signature)
  };
}

function buildStaffEntries_(staffNames) {
  return staffNames.map(function(row) {
    const name = normalizeText_(row[0]);
    return {
      name: name,
      isTarget: !!name && !isSpreadsheetErrorText_(name)
    };
  });
}

function buildCheckboxSegments_(sheet, settings, activeTaskColumns, staffCount) {
  return buildContiguousColumnSegments_(activeTaskColumns).map(function(segment) {
    const checkboxStartCol = settings.checkboxStartColumn + (segment.startCol - settings.taskStartColumn);
    return {
      taskStartCol: segment.startCol,
      taskEndCol: segment.endCol,
      checkboxStartCol: checkboxStartCol,
      checkboxValues: sheet.getRange(settings.staffStartRow, checkboxStartCol, staffCount, segment.endCol - segment.startCol + 1).getValues()
    };
  });
}

function buildContiguousColumnSegments_(columns) {
  if (!columns.length) return [];
  const sorted = columns.slice().sort(function(left, right) {
    return left - right;
  });
  const segments = [];
  let startCol = sorted[0];
  let endCol = sorted[0];

  for (let index = 1; index < sorted.length; index++) {
    if (sorted[index] === endCol + 1) {
      endCol = sorted[index];
      continue;
    }
    segments.push({ startCol: startCol, endCol: endCol });
    startCol = sorted[index];
    endCol = sorted[index];
  }

  segments.push({ startCol: startCol, endCol: endCol });
  return segments;
}

function findCheckboxSegmentForColumn_(segments, taskCol) {
  for (let index = 0; index < segments.length; index++) {
    if (taskCol >= segments[index].taskStartCol && taskCol <= segments[index].taskEndCol) {
      return segments[index];
    }
  }
  return null;
}

function applyMentionLabelsToGroupedTasks_(groupedTasks, memberMap) {
  Object.keys(groupedTasks).forEach(function(notifyType) {
    groupedTasks[notifyType].forEach(function(task) {
      task.incompleteAssignees = task.incompleteAssigneeNames.map(function(name) {
        return {
          name: name,
          mention: resolveMentionLabel_(name, memberMap)
        };
      });
    });
  });
}

function buildScheduledMessages_(groupedTasks) {
  const messages = [];
  let current = createScheduledMessageAccumulator_();

  NOTIFY_TYPE_ORDER.forEach(function(type) {
    const tasks = groupedTasks[type] || [];
    let hasTypeHeader = false;

    tasks.forEach(function(task) {
      const taskPayload = buildTaskPayload_(task);
      const requiredBlocks = taskPayload.blocks.length + (hasTypeHeader ? 0 : 1);
      if (current.taskCount > 0 && (
        current.taskCount >= APP_CONFIG.MAX_TASKS_PER_MESSAGE ||
        current.blocks.length + requiredBlocks > APP_CONFIG.MAX_BLOCKS_PER_MESSAGE
      )) {
        messages.push(finalizeScheduledMessage_(current));
        current = createScheduledMessageAccumulator_();
        hasTypeHeader = false;
      }

      if (!hasTypeHeader) {
        if (current.textLines[current.textLines.length - 1] !== '') {
          current.textLines.push('');
        }
        current.blocks.push(buildSlackSectionBlock_(buildNotifyTypeHeader_(type)));
        current.textLines.push(buildNotifyTypeHeader_(type));
        hasTypeHeader = true;
      }

      current.blocks.push.apply(current.blocks, taskPayload.blocks);
      current.textLines.push(taskPayload.text);
      current.textLines.push('');
      current.taskCount += 1;
    });
  });

  if (current.taskCount > 0) {
    messages.push(finalizeScheduledMessage_(current));
  }

  return messages;
}

function createScheduledMessageAccumulator_() {
  const spreadsheetUrl = getActiveSpreadsheetUrl_();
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
  const textLines = message.textLines.slice();
  if (textLines[textLines.length - 1] === '') textLines.pop();
  return {
    text: textLines.join('\n'),
    blocks: message.blocks
  };
}

function buildTaskPayload_(task) {
  const blocks = buildTaskBlocks_(task);
  if (task.fileUrl) {
    blocks.push(buildSlackLinkButtonBlock_('関連ファイル', task.fileUrl));
  }
  return {
    text: buildTaskPlainText_(task),
    blocks: blocks
  };
}

function buildTaskBlocks_(task) {
  const blocks = [
    buildSlackSectionBlock_([
      task.taskName,
      buildTaskMetaLine_(task),
      '未完了: ' + task.incompleteAssignees.length + '名'
    ].join('\n'))
  ];

  buildAssigneeSectionTexts_(task.incompleteAssignees).forEach(function(text) {
    blocks.push(buildSlackSectionBlock_(text));
  });

  return blocks;
}

function buildAssigneeSectionTexts_(assignees) {
  const maxLength = 2800;
  const chunks = [];
  let current = '担当者';

  assignees.forEach(function(item) {
    const line = '\n・' + item.mention;
    if (current.length + line.length > maxLength && current !== '担当者') {
      chunks.push(current);
      current = '担当者(続き)\n・' + item.mention;
      return;
    }
    current += line;
  });

  if (current) {
    chunks.push(current);
  }

  return chunks;
}

function buildTaskPlainText_(task) {
  const lines = [
    task.taskName,
    buildTaskMetaLine_(task),
    '未完了: ' + task.incompleteAssignees.length + '名',
    '',
    '担当者'
  ];
  task.incompleteAssignees.forEach(function(item) {
    lines.push('・' + item.mention);
  });
  if (task.fileUrl) {
    lines.push('');
    lines.push('関連ファイル: ' + task.fileUrl);
  }
  return lines.join('\n');
}

function buildNotifyTypeHeader_(notifyType) {
  return ':date: ' + notifyType;
}

function buildTaskMetaLine_(task) {
  return task.sheetName + ' | 期限: ' + formatReadableDeadline_(task.deadlineDate);
}

function formatAssigneeLines_(assignees) {
  return assignees.map(function(item) {
    return '・' + item.mention;
  }).join('\n');
}

function getActiveSpreadsheetUrl_() {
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

function sendSlackMessages_(webhookUrl, messages) {
  messages.forEach(function(message, index) {
    if (index > 0 && typeof Utilities.sleep === 'function') {
      Utilities.sleep(APP_CONFIG.SLACK_BATCH_INTERVAL_MS);
    }
    const result = sendSlackMessage_(webhookUrl, message);
    if (!result.ok) {
      throw new Error(
        'Slack送信に失敗しました: HTTP ' +
        result.statusCode +
        (result.body ? ' / ' + result.body : '')
      );
    }
  });
}
