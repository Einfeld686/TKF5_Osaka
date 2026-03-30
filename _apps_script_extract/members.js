function loadMemberMap_(settings) {
  const cacheKey = buildMemberMapCacheKey_(settings);
  const cachedMap = loadMemberMapFromCache_(cacheKey);
  if (cachedMap) return cachedMap;

  const map = new Map();
  let spreadsheet = null;
  let sheet = null;

  try {
    spreadsheet = SpreadsheetApp.openById(settings.memberSpreadsheetId);
    sheet = spreadsheet.getSheetByName(settings.memberSheetName);
  } catch (error) {
    Logger.log('名簿シートの読み込みに失敗したため、氏名ベース通知にフォールバックします: ' + error.message);
    return map;
  }

  if (!sheet) {
    Logger.log('名簿シートが見つからないため、氏名ベース通知にフォールバックします: ' + settings.memberSheetName);
    return map;
  }
  if (sheet.getLastRow() < 2) return map;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();

  values.forEach(function(row) {
    const normalizedName = normalizePersonName_(row[settings.memberNameColumn - 1]);
    const slackId = normalizeSlackId_(row[settings.memberSlackIdColumn - 1]);
    if (!normalizedName || !slackId) return;
    if (!map.has(normalizedName)) map.set(normalizedName, slackId);
  });

  cacheMemberMap_(cacheKey, map);
  return map;
}

function resolveMentionLabel_(staffName, memberMap) {
  const normalizedName = normalizePersonName_(staffName);
  const slackId = memberMap.get(normalizedName);
  return slackId ? `<@${slackId}>` : normalizeText_(staffName);
}

function buildMemberMapCacheKey_(settings) {
  return [
    'member-map',
    normalizeText_(settings.memberSpreadsheetId),
    normalizeText_(settings.memberSheetName),
    Number(settings.memberNameColumn),
    Number(settings.memberSlackIdColumn)
  ].join('|');
}

function loadMemberMapFromCache_(cacheKey) {
  const cache = getScriptCacheSafely_();
  if (!cache) return null;
  const cached = cache.get(cacheKey);
  if (!cached) return null;

  try {
    const parsed = JSON.parse(cached);
    return new Map(Object.keys(parsed).map(function(key) {
      return [key, parsed[key]];
    }));
  } catch (error) {
    Logger.log('名簿キャッシュの復元に失敗したため、再取得します: ' + error.message);
    return null;
  }
}

function cacheMemberMap_(cacheKey, memberMap) {
  const cache = getScriptCacheSafely_();
  if (!cache || !memberMap || !memberMap.size) return;

  const payload = JSON.stringify(Object.fromEntries(memberMap));
  if (estimateTextBytes_(payload) > APP_CONFIG.MEMBER_CACHE_MAX_BYTES) return;

  try {
    cache.put(cacheKey, payload, APP_CONFIG.MEMBER_CACHE_TTL_SECONDS);
  } catch (error) {
    Logger.log('名簿キャッシュの保存をスキップしました: ' + error.message);
  }
}

function getScriptCacheSafely_() {
  if (typeof CacheService === 'undefined' || !CacheService || typeof CacheService.getScriptCache !== 'function') {
    return null;
  }
  try {
    return CacheService.getScriptCache();
  } catch (error) {
    Logger.log('Script Cache が利用できないため、キャッシュを無効化します: ' + error.message);
    return null;
  }
}
