// 編集イベント互換ハンドラCode

/** 旧 onEdit 導線との互換用。定時通知のみ運用するため Slack 送信は行わない。 **/

function isSetupSheetName_(name) {
  const target = String(name || '').trim();
  if (!target) return false;
  if (target === String(SHEET_NAMES.SETUP || '').trim()) return true;
  const legacy = Array.isArray(LEGACY_SETUP_SHEET_NAMES) ? LEGACY_SETUP_SHEET_NAMES : [];
  return legacy.some(n => String(n || '').trim() === target);
}

function refreshSetupRowColorOnEnabledEdit_(e, sheet) {
  if (!e || !sheet || typeof sheet.getName !== 'function') return false;
  if (!isSetupSheetName_(sheet.getName())) return false;
  if (!e.range || typeof e.range.getRow !== 'function' || typeof e.range.getColumn !== 'function') return false;

  const row = Number(e.range.getRow() || 0);
  const col = Number(e.range.getColumn() || 0);
  const table = readSetupRows_(sheet);
  const dataStart = Number(table && table.dataStartRow ? table.dataStartRow : getSetupDataStartRow_());
  if (row < dataStart) return false;

  const headerMap = table && table.headerMap ? table.headerMap : null;
  if (!headerMap) return false;
  const enabledIdx = headerMap.get(SETUP_HEADERS.ENABLED);
  if (enabledIdx == null || col !== enabledIdx + 1) return false;

  applySetupErrorFormatting_(sheet, headerMap);
  return true;
}

function handleEdit(e) {
  try {
    if (!e || !e.range || !e.source) return;
    const editedSheet = e.range.getSheet();
    refreshSetupRowColorOnEnabledEdit_(e, editedSheet);
  } catch (err) {
    console.error('[handleEdit]', err);
  }
}
