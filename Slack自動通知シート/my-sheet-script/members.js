// Members参照（氏名→Slack ID）Code

/** Members 参照（氏名→Slack ID） **/

/** Members シートから氏名→Slack ID マップを構築 */
function buildSlackIdMapFromSheet_(sheet, options) {
  const map = new Map();
  if (!sheet) return map;
  const last = sheet.getLastRow();
  if (last < 2) return map;

  const opts = options || {};
  const ttl = getRuntimeCacheTtlSec_();
  const cacheKeySeed = String(opts.cacheKey || '').trim();
  const cacheKey = (ttl > 0 && cacheKeySeed)
    ? `runtime_cache:members_map:${getMembersCacheVersion_()}:${cacheKeySeed}`
    : '';

  if (cacheKey) {
    const cached = getCachedJson_(cacheKey);
    if (cached && typeof cached === 'object') {
      for (const name in cached) {
        if (!Object.prototype.hasOwnProperty.call(cached, name)) continue;
        map.set(name, String(cached[name] || ''));
      }
      return map;
    }
  }

  const needCols = Math.max(MEMBER_SHEET_COLUMNS.NAME, MEMBER_SHEET_COLUMNS.SLACK_ID);
  const values = sheet.getRange(2, 1, last - 1, needCols).getDisplayValues();
  const cacheObj = {};
  for (const row of values) {
    const name = String(row[MEMBER_SHEET_COLUMNS.NAME - 1] || '').trim();
    const sidRaw = String(row[MEMBER_SHEET_COLUMNS.SLACK_ID - 1] || '').trim();
    if (!name || !sidRaw) continue;
    const sid = sidRaw.replace(/[<@>]/g, ''); // "<@U12345>" → "U12345" に寄せる
    map.set(name, sid);
    cacheObj[name] = sid;
  }
  if (cacheKey) {
    setCachedJson_(cacheKey, cacheObj, ttl);
  }
  return map;
}

/** 拠点ファイルの Members から氏名→Slack ID マップを構築 */
function buildSlackIdMap_(ss, membersSheetName, membersSheetId) {
  const info = resolveSheetByConfig_(ss, membersSheetId, membersSheetName, SHEET_NAMES.MEMBERS_DEFAULT);
  const key = `${ss && typeof ss.getId === 'function' ? ss.getId() : ''}:${info.sheetId == null ? '' : info.sheetId}`;
  return buildSlackIdMapFromSheet_(info.sheet, { cacheKey: key });
}

/** シート指定の単発ルックアップ（氏名→Slack ID） */
function lookupSlackIdFromSheet_(sheet, staffName) {
  const key = `${sheet && typeof sheet.getName === 'function' ? sheet.getName() : ''}:${sheet && typeof sheet.getSheetId === 'function' ? sheet.getSheetId() : ''}:${sheet && typeof sheet.getLastRow === 'function' ? sheet.getLastRow() : ''}`;
  const map = buildSlackIdMapFromSheet_(sheet, { cacheKey: key });
  return (map.get(staffName) || '');
}

/** 単発ルックアップ（氏名→Slack ID） */
function lookupSlackId_(ss, membersSheetName, staffName, membersSheetId) {
  const map = buildSlackIdMap_(ss, membersSheetName, membersSheetId);
  return (map.get(staffName) || '');
}
