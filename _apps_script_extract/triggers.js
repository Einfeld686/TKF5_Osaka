function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(APP_CONFIG.MENU_NAME)
    .addItem('設定シートを初期化', 'initializeSettingsSheet')
    .addItem('設定をチェック', 'validateSettings')
    .addItem('即時通知', 'sendImmediateNotification')
    .addSeparator()
    .addItem('定時通知トリガーを再作成', 'recreateScheduledTrigger')
    .addItem('追加検知トリガーを再作成', 'recreateImmediateTrigger')
    .addToUi();
}

function recreateScheduledTrigger() {
  const settings = getSettingsOrThrow_();
  const timeParts = settings.scheduledTimeParts;

  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getEventType() !== ScriptApp.EventType.CLOCK) return;
    if (trigger.getHandlerFunction() !== 'runScheduledNotifications') return;
    ScriptApp.deleteTrigger(trigger);
  });

  let builder = ScriptApp.newTrigger('runScheduledNotifications')
    .timeBased()
    .inTimezone(APP_CONFIG.TIMEZONE)
    .atHour(timeParts.hour)
    .everyDays(1);

  builder = builder.nearMinute(timeParts.minute);
  builder.create();

  showInfoAlert_('トリガー設定', '定時通知トリガーを再作成しました。(' + settings.scheduledTime + ')');
}

function recreateImmediateTrigger() {
  const spreadsheet = getActiveSpreadsheet_();
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getEventType() !== ScriptApp.EventType.ON_EDIT) return;
    if (trigger.getHandlerFunction() !== 'handleTaskHeaderEdit') return;
    ScriptApp.deleteTrigger(trigger);
  });

  ScriptApp.newTrigger('handleTaskHeaderEdit')
    .forSpreadsheet(spreadsheet)
    .onEdit()
    .create();

  showInfoAlert_('トリガー設定', '追加検知トリガーを再作成しました。');
}
