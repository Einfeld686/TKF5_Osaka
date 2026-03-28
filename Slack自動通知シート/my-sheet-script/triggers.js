// トリガー同期＆メニューCode

/** 定時通知向けトリガー同期＆メニュー **/

const CLOCK_TRIGGER_PROFILE = {
  CORE_MINIMAL: 'CORE_MINIMAL',
  FULL: 'FULL'
};
const CLOCK_TRIGGER_PROFILE_PROPERTY_KEY = 'clock:trigger_profile';

function syncTriggersFromConfig() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getEventType() !== ScriptApp.EventType.ON_EDIT) return;
    const handler = trigger.getHandlerFunction ? trigger.getHandlerFunction() : '';
    if (handler !== 'handleEdit') return;
    ScriptApp.deleteTrigger(trigger);
    removed++;
  });
  return { removed };
}

function normalizeClockTriggerProfile_(value) {
  const profile = String(value || '').trim().toUpperCase();
  if (profile === CLOCK_TRIGGER_PROFILE.CORE_MINIMAL) return CLOCK_TRIGGER_PROFILE.CORE_MINIMAL;
  return CLOCK_TRIGGER_PROFILE.FULL;
}

function getClockTriggerProfile_() {
  const props = getDocumentPropertiesSafe_();
  if (!props || typeof props.getProperty !== 'function') return CLOCK_TRIGGER_PROFILE.FULL;
  try {
    return normalizeClockTriggerProfile_(props.getProperty(CLOCK_TRIGGER_PROFILE_PROPERTY_KEY));
  } catch (_) {
    return CLOCK_TRIGGER_PROFILE.FULL;
  }
}

function setClockTriggerProfile_(profile) {
  const normalized = normalizeClockTriggerProfile_(profile);
  const props = getDocumentPropertiesSafe_();
  if (props && typeof props.setProperty === 'function') {
    try { props.setProperty(CLOCK_TRIGGER_PROFILE_PROPERTY_KEY, normalized); } catch (_) {}
  }
  return normalized;
}

function getClockTriggerTargets_(profile) {
  const normalized = normalizeClockTriggerProfile_(profile);
  const base = [
    {
      handler: 'nightlyScanAndQueue',
      hour: APP_CONFIG.NIGHTLY_TRIGGER_HOUR,
      minute: APP_CONFIG.NIGHTLY_TRIGGER_NEAR_MINUTE
    },
    {
      handler: 'morningDispatch',
      hour: APP_CONFIG.MORNING_TRIGGER_HOUR,
      minute: APP_CONFIG.MORNING_TRIGGER_NEAR_MINUTE
    },
    {
      handler: 'watchdogRepairTriggers_',
      hour: APP_CONFIG.WATCHDOG_TRIGGER_HOUR,
      minute: APP_CONFIG.WATCHDOG_TRIGGER_NEAR_MINUTE
    }
  ];
  return normalized === CLOCK_TRIGGER_PROFILE.CORE_MINIMAL ? base : base;
}

function getManagedClockTriggerHandlers_(profile) {
  return getClockTriggerTargets_(profile).map(target => target.handler);
}

function setupTimeTriggers_(options) {
  const opts = options || {};
  const profile = setClockTriggerProfile_(opts.profile || getClockTriggerProfile_());
  const targets = getClockTriggerTargets_(profile);
  const managed = new Set(getManagedClockTriggerHandlers_(CLOCK_TRIGGER_PROFILE.FULL));
  const allowedMinutes = new Set([0, 15, 30, 45]);

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getEventType() !== ScriptApp.EventType.CLOCK) return;
    const handler = trigger.getHandlerFunction();
    if (!managed.has(handler)) return;
    ScriptApp.deleteTrigger(trigger);
  });

  targets.forEach(target => {
    const hour = (typeof target.hour === 'number' && target.hour >= 0 && target.hour <= 23) ? target.hour : 0;
    let builder = ScriptApp.newTrigger(target.handler).timeBased().everyDays(1).atHour(hour);
    if (allowedMinutes.has(target.minute)) builder = builder.nearMinute(target.minute);
    builder.create();
  });
  return { profile, count: targets.length };
}

function removeEsFormSubmitTriggers_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active || typeof active.getId !== 'function') return { removed: 0 };
  const activeId = active.getId();
  const managedHandlers = new Set(['onEsFormSubmit_', 'onFormSubmit']);
  let removed = 0;

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getEventType() !== ScriptApp.EventType.ON_FORM_SUBMIT) return;
    if (trigger.getTriggerSourceId && trigger.getTriggerSourceId() !== activeId) return;
    const handler = trigger.getHandlerFunction ? trigger.getHandlerFunction() : '';
    if (!managedHandlers.has(handler)) return;
    ScriptApp.deleteTrigger(trigger);
    removed++;
  });
  return { removed };
}

function setupCentral_() {
  notifyUser_('初期セットアップを開始します...', 'INFO');
  try {
    initSetupSheet_({ applyUx: true });
    syncSetupToConfig_({ applyUxOnSync: false, siteCodeResolution: 'STRICT' });
    runPostSyncTasks_();
    notifyUser_('初期セットアップが完了しました。', 'INFO');
    return { ok: true };
  } catch (e) {
    notifyUser_(`初期セットアップに失敗しました: ${e.message}`, 'ERROR');
    return { ok: false, error: e.message };
  }
}

function syncSetupAndTriggers_() {
  syncSetupToConfig_({ applyUxOnSync: false, siteCodeResolution: 'STRICT' });
  return runPostSyncTasks_();
}

function runPostSyncTasks_() {
  syncTriggersFromConfig();
  setupTimeTriggers_({ profile: CLOCK_TRIGGER_PROFILE.FULL });
  removeEsFormSubmitTriggers_();
  if (typeof clearRuntimeCache_ === 'function') clearRuntimeCache_();
  if (typeof applySheetVisibility_ === 'function') {
    applySheetVisibility_({ mode: UI_VIEW_MODE.ADVANCED });
  }
  try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
  return { ok: true };
}

function watchdogRepairTriggers_() {
  const expected = new Set(getManagedClockTriggerHandlers_(CLOCK_TRIGGER_PROFILE.FULL));
  const current = new Set();

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getEventType() !== ScriptApp.EventType.CLOCK) return;
    current.add(trigger.getHandlerFunction());
  });

  if (expected.size !== current.size || Array.from(expected).some(handler => !current.has(handler))) {
    setupTimeTriggers_({ profile: CLOCK_TRIGGER_PROFILE.FULL });
  }
  const removedLegacyFormSubmit = removeEsFormSubmitTriggers_();
  return { ok: true, removedFormSubmitTriggers: removedLegacyFormSubmit.removed };
}

function renderMainMenu_(ui) {
  const targetUi = ui || SpreadsheetApp.getUi();
  targetUi
    .createMenu('かんたん設定')
    .addItem('設定アシスタントを開く', 'openSetupAssistant_')
    .addToUi();
}

function setBasicViewMode_() {
  if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.BASIC);
  if (typeof applySheetVisibility_ === 'function') applySheetVisibility_({ mode: UI_VIEW_MODE.BASIC });
  try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
}

function setAdvancedViewMode_() {
  if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.ADVANCED);
  initSetupSheet_({ applyUx: true });
  if (typeof applySheetVisibility_ === 'function') applySheetVisibility_({ mode: UI_VIEW_MODE.ADVANCED });
  try { renderMainMenu_(SpreadsheetApp.getUi()); } catch (_) {}
}

function onOpen() {
  try {
    if (typeof setUiViewMode_ === 'function') setUiViewMode_(UI_VIEW_MODE.ADVANCED);
    initSetupSheet_({ applyUx: true });
    if (typeof applySheetVisibility_ === 'function') {
      applySheetVisibility_({ mode: UI_VIEW_MODE.ADVANCED });
    }
  } catch (_) {}

  renderMainMenu_(SpreadsheetApp.getUi());
}
