function loadMemberMap_(settings) {
  const startedAt = Date.now();
  const cacheKey = buildMemberMapCacheKey_(settings);
  const cachedMap = loadMemberMapFromCache_(cacheKey);
  if (cachedMap) {
    Logger.log(
      '[perf] 名簿読込 | source=cache' +
      ' | size=' + cachedMap.size +
      ' | ms=' + (Date.now() - startedAt) + 'ms'
    );
    return cachedMap;
  }

  const map = new Map();
  let spreadsheet = null;
  let sheet = null;

  try {
    spreadsheet = SpreadsheetApp.openById(settings.memberSpreadsheetId);
    sheet = spreadsheet.getSheetByName(settings.memberSheetName);
  } catch (error) {
    Logger.log('名簿シートの読み込みに失敗したため、氏名ベース通知にフォールバックします: ' + error.message);
    Logger.log('[perf] 名簿読込 | source=fallback | reason=open-failed | ms=' + (Date.now() - startedAt) + 'ms');
    return map;
  }

  if (!sheet) {
    Logger.log('名簿シートが見つからないため、氏名ベース通知にフォールバックします: ' + settings.memberSheetName);
    Logger.log('[perf] 名簿読込 | source=fallback | reason=sheet-missing | ms=' + (Date.now() - startedAt) + 'ms');
    return map;
  }
  if (sheet.getLastRow() < 2) {
    Logger.log('[perf] 名簿読込 | source=sheet | rows=0 | size=0 | ms=' + (Date.now() - startedAt) + 'ms');
    return map;
  }

  const rowCount = sheet.getLastRow() - 1;
  const nameValues = readMemberColumnDisplayValues_(sheet, settings.memberNameColumn, rowCount);
  const slackValues = settings.memberSlackIdColumn === settings.memberNameColumn
    ? nameValues
    : readMemberColumnDisplayValues_(sheet, settings.memberSlackIdColumn, rowCount);

  for (let index = 0; index < rowCount; index++) {
    const normalizedName = normalizePersonName_(nameValues[index]);
    const slackId = normalizeSlackId_(slackValues[index]);
    if (!normalizedName || !slackId) continue;
    if (!map.has(normalizedName)) map.set(normalizedName, slackId);
  }

  cacheMemberMap_(cacheKey, map);
  Logger.log(
    '[perf] 名簿読込 | source=sheet' +
    ' | rows=' + rowCount +
    ' | size=' + map.size +
    ' | ms=' + (Date.now() - startedAt) + 'ms'
  );
  return map;
}

function resolveMentionLabel_(staffName, memberMap) {
  if (!memberMap || typeof memberMap.get !== 'function') return normalizeText_(staffName);
  const normalizedName = normalizePersonName_(staffName);
  const slackId = memberMap.get(normalizedName);
  return slackId ? `<@${slackId}>` : normalizeText_(staffName);
}

function readMemberColumnDisplayValues_(sheet, columnNumber, rowCount) {
  return sheet.getRange(2, columnNumber, rowCount, 1).getDisplayValues().map(function(row) {
    return row[0];
  });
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
