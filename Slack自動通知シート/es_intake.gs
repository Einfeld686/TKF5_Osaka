// ES添削フォーム連携（ドキュメント生成 + イベント通知連携）

function onEsFormSubmit_(e) {
  const event = e || {};
  const range = event.range || null;
  const responseSheet = range && typeof range.getSheet === 'function' ? range.getSheet() : null;
  const responseRow = range && typeof range.getRow === 'function' ? Number(range.getRow()) : 0;
  const namedValues = event.namedValues || {};
  let esConfig = null;
  let linkCol = 3;

  const writeResultToResponse_ = (value) => {
    if (!responseSheet || !responseRow || !linkCol) return;
    try {
      responseSheet.getRange(responseRow, linkCol).setValue(String(value || ''));
    } catch (_) {}
  };

  try {
    esConfig = loadEsConfig_();
    linkCol = Number(esConfig.docLinkColumnIndex || 3);
    if (!esConfig.enabled) {
      setEsConfigStatus_(esConfig, buildSkipStatus_('無効（通知しない）'));
      writeResultToResponse_('ES連携無効');
      return;
    }
    validateEsConfigForRuntime_(esConfig);

    const responseSheetName = (responseSheet && typeof responseSheet.getName === 'function')
      ? String(responseSheet.getName() || '').trim()
      : '';
    if (!responseSheetName) {
      setEsConfigStatus_(esConfig, buildSkipStatus_('フォーム回答シートを判定できないため処理をスキップ'));
      return;
    }
    const targetResponseSheetName = String(esConfig.responseSheetName || '').trim();
    if (responseSheetName !== targetResponseSheetName) {
      setEsConfigStatus_(esConfig, buildSkipStatus_(`対象外の回答シートのため処理をスキップ: ${responseSheetName}`));
      return;
    }

    const siteConfig = cfgLoadAll().find(r =>
      String(r[CONFIG_HEADERS.SITE_CODE] || '').trim() === String(esConfig.siteCode || '').trim()
    );
    if (!siteConfig) {
      throw new Error(`拠点ID未登録: ${esConfig.siteCode}`);
    }

    initEsCasesSheet_();
    initEventsSheet_();
    ensureDefaultManualEventRulesForSite_(esConfig.siteCode);

    const esPayload = extractEsFormPayload_(namedValues, esConfig);
    const caseContext = buildEsCaseContext_(responseSheet, responseRow, esPayload);
    const persisted = upsertEsCaseAndMaybeCreateDoc_(caseContext, esConfig);

    upsertEventFromEsCase_(persisted, esConfig);
    setEsConfigStatus_(esConfig, buildOkStatus_());
    writeResultToResponse_(persisted.docUrl || 'ドキュメント生成エラー');
  } catch (err) {
    const msg = (err && err.message) ? err.message : String(err || 'unknown error');
    writeResultToResponse_('ドキュメント生成エラー');
    if (esConfig) setEsConfigStatus_(esConfig, buildErrorStatus_(msg));
    try { Logger.log(err); } catch (_) {}
  }
}

function validateEsConfigForRuntime_(cfg) {
  if (!cfg) throw new Error('ES設定を読み込めません');
  if (!String(cfg.siteCode || '').trim()) {
    if (cfg.siteCodeResolution === 'multiple') {
      throw new Error('ES設定: 拠点ID未入力（有効拠点が複数あるため自動判定不可）');
    }
    if (cfg.siteCodeResolution === 'none') {
      throw new Error('ES設定: 拠点ID未入力（設定台帳に有効拠点がありません）');
    }
    throw new Error('ES設定: 拠点ID未入力');
  }
  if (!String(cfg.responseSheetName || '').trim()) throw new Error('ES設定: フォーム回答シート名未入力');
  if (!String(cfg.parentFolderId || '').trim()) {
    if (!String(cfg.parentFolderInput || '').trim()) throw new Error('ES設定: 親フォルダID未入力');
    throw new Error('ES設定: 親フォルダID/URL不正');
  }
}

function getFormAnswer_(namedValues, questionText, fallback) {
  const key = String(questionText || '').trim();
  const arr = key && namedValues && namedValues[key];
  if (Array.isArray(arr) && arr.length > 0) return String(arr[0] || '').trim();
  return String(fallback || '').trim();
}

function collectReturnDeadlineCandidates_(namedValues, esConfig) {
  const candidates = [];
  const seen = new Set();
  const addByQuestion = (questionText) => {
    const question = String(questionText || '').trim();
    if (!question || seen.has(question)) return;
    seen.add(question);
    const answer = getFormAnswer_(namedValues, question, '');
    if (answer) candidates.push(answer);
  };

  addByQuestion(esConfig && esConfig.returnDeadlineQuestion);
  addByQuestion(ES_FORM_QUESTIONS.RETURN_DEADLINE);

  const keys = (namedValues && typeof namedValues === 'object') ? Object.keys(namedValues) : [];
  keys.forEach((key) => {
    const q = String(key || '').trim();
    if (!q) return;
    if (q.indexOf('返却') === -1) return;
    if (q.indexOf('希望') === -1) return;
    if (q.indexOf('日時') === -1 && q.indexOf('日付') === -1) return;
    addByQuestion(q);
  });
  return candidates;
}

function extractEsFormPayload_(namedValues, esConfig) {
  const returnDeadlineCandidates = collectReturnDeadlineCandidates_(namedValues, esConfig);
  const payload = {
    mentorName: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.MENTOR_NAME, '担当未定'),
    submitterName: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.SUBMITTER_NAME, ''),
    companyName: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.COMPANY_NAME, ''),
    homepageLink: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.HOMEPAGE_LINK, ''),
    idealCandidate: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.IDEAL_CANDIDATE, ''),
    industry: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.INDUSTRY, ''),
    esDeadlineRaw: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_DEADLINE, ''),
    returnDeadlineRaw: '',
    additionalNotes: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ADDITIONAL_NOTES, ''),
    qa: [
      { q: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_QUESTION_1, ''), a: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_ANSWER_1, '') },
      { q: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_QUESTION_2, ''), a: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_ANSWER_2, '') },
      { q: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_QUESTION_3, ''), a: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_ANSWER_3, '') },
      { q: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_QUESTION_4, ''), a: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_ANSWER_4, '') },
      { q: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_QUESTION_5, ''), a: getFormAnswer_(namedValues, ES_FORM_QUESTIONS.ES_ANSWER_5, '') }
    ]
  };

  if (!payload.submitterName) throw new Error('提出者名未入力');
  if (!payload.companyName) throw new Error('企業名未入力');

  const esDeadline = normalizeDate_(payload.esDeadlineRaw);
  if (!esDeadline) throw new Error('ES締切日の形式が不正');
  payload.esDeadline = esDeadline;

  let returnDeadline = null;
  for (let i = 0; i < returnDeadlineCandidates.length; i++) {
    const candidate = String(returnDeadlineCandidates[i] || '').trim();
    if (!candidate) continue;
    const normalized = normalizeDate_(candidate);
    if (!normalized) continue;
    returnDeadline = normalized;
    payload.returnDeadlineRaw = candidate;
    break;
  }
  if (!returnDeadline) throw new Error('返却希望日時の形式が不正');
  payload.returnDeadline = returnDeadline;
  return payload;
}

function buildEsCaseContext_(responseSheet, responseRow, payload) {
  const sheetId = responseSheet && typeof responseSheet.getSheetId === 'function'
    ? responseSheet.getSheetId()
    : 'unknown';
  const rowNum = responseRow > 0 ? responseRow : 0;
  const caseId = `${sheetId}:${rowNum}`;
  return {
    caseId,
    eventId: `ES_${caseId}`,
    responseRow,
    payload
  };
}

function countEsSubmissionHistory_(rows, map, context) {
  const submitter = String(context.payload.submitterName || '').trim();
  const company = String(context.payload.companyName || '').trim();
  const esDeadlineYmd = formatYmd_(context.payload.esDeadline, APP_CONFIG.TIMEZONE);
  let count = 1;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const caseId = String(row[map.get(ES_CASE_HEADERS.CASE_ID)] || '').trim();
    if (caseId === context.caseId) continue;
    const rowSubmitter = String(row[map.get(ES_CASE_HEADERS.SUBMITTER_NAME)] || '').trim();
    const rowCompany = String(row[map.get(ES_CASE_HEADERS.COMPANY_NAME)] || '').trim();
    const rowDeadline = normalizeDate_(row[map.get(ES_CASE_HEADERS.ES_DEADLINE)]);
    const rowDeadlineYmd = formatYmd_(rowDeadline, APP_CONFIG.TIMEZONE);
    if (rowSubmitter === submitter && rowCompany === company && rowDeadlineYmd === esDeadlineYmd) {
      count++;
    }
  }
  return count;
}

function createEsDocument_(payload, esConfig, submissionCount) {
  const parentFolder = DriveApp.getFolderById(esConfig.parentFolderId);
  const folderIterator = parentFolder.getFoldersByName(payload.mentorName || '担当未定');
  const mentorFolder = folderIterator.hasNext()
    ? folderIterator.next()
    : parentFolder.createFolder(payload.mentorName || '担当未定');

  const docName = `${payload.submitterName}_${payload.companyName}_${submissionCount}回目`;
  const doc = DocumentApp.create(docName);
  const body = doc.getBody();
  body.appendParagraph(payload.companyName).setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph('');
  body.appendParagraph(`担当メンター: ${payload.mentorName || '担当未定'}`);
  body.appendParagraph(`締切日: ${formatYmd_(payload.esDeadline, APP_CONFIG.TIMEZONE)}`);
  body.appendParagraph(`返却希望日時: ${formatYmd_(payload.returnDeadline, APP_CONFIG.TIMEZONE)}`);
  body.appendParagraph(`業界: ${payload.industry || ''}`);
  body.appendParagraph(`求める人物像: ${payload.idealCandidate || ''}`);
  body.appendParagraph(`参考リンク: ${payload.homepageLink || ''}`);
  if (payload.additionalNotes) {
    body.appendParagraph(`追記: ${payload.additionalNotes}`);
  }
  body.appendParagraph('');
  (payload.qa || []).forEach(pair => {
    const q = String(pair && pair.q || '').trim();
    const a = String(pair && pair.a || '').trim();
    if (!q || !a) return;
    body.appendHorizontalRule();
    body.appendParagraph('');
    body.appendParagraph(q).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(a);
    body.appendParagraph('');
  });
  doc.saveAndClose();

  const file = DriveApp.getFileById(doc.getId());
  mentorFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
  return doc.getUrl();
}

function upsertEsCaseAndMaybeCreateDoc_(context, esConfig) {
  const sh = initEsCasesSheet_();
  const { headerMap, data } = readTable_(sh);
  const headers = Object.values(ES_CASE_HEADERS);
  const caseIdIdx = headerMap.get(ES_CASE_HEADERS.CASE_ID);

  let rowIndex = -1;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][caseIdIdx] || '').trim() === context.caseId) {
      rowIndex = i;
      break;
    }
  }

  let rowValues = new Array(headers.length).fill('');
  if (rowIndex >= 0) {
    const existing = data[rowIndex];
    headers.forEach((h) => {
      const idx = headerMap.get(h);
      rowValues[idx] = existing[idx] || '';
    });
  }

  const submissionCount = countEsSubmissionHistory_(data, headerMap, context);
  const existingDocUrl = String(rowValues[headerMap.get(ES_CASE_HEADERS.DOC_URL)] || '').trim();
  const docUrl = existingDocUrl || createEsDocument_(context.payload, esConfig, submissionCount);

  rowValues[headerMap.get(ES_CASE_HEADERS.ENABLED)] = 'TRUE';
  rowValues[headerMap.get(ES_CASE_HEADERS.CASE_ID)] = context.caseId;
  rowValues[headerMap.get(ES_CASE_HEADERS.SITE_CODE)] = esConfig.siteCode;
  rowValues[headerMap.get(ES_CASE_HEADERS.MENTOR_NAME)] = context.payload.mentorName;
  rowValues[headerMap.get(ES_CASE_HEADERS.SUBMITTER_NAME)] = context.payload.submitterName;
  rowValues[headerMap.get(ES_CASE_HEADERS.COMPANY_NAME)] = context.payload.companyName;
  rowValues[headerMap.get(ES_CASE_HEADERS.ES_DEADLINE)] = formatYmd_(context.payload.esDeadline, APP_CONFIG.TIMEZONE);
  rowValues[headerMap.get(ES_CASE_HEADERS.RETURN_DEADLINE)] = formatYmd_(context.payload.returnDeadline, APP_CONFIG.TIMEZONE);
  rowValues[headerMap.get(ES_CASE_HEADERS.SUBMISSION_COUNT)] = String(submissionCount);
  rowValues[headerMap.get(ES_CASE_HEADERS.DOC_URL)] = docUrl;
  rowValues[headerMap.get(ES_CASE_HEADERS.HOMEPAGE_URL)] = context.payload.homepageLink;
  rowValues[headerMap.get(ES_CASE_HEADERS.EVENT_ID)] = context.eventId;
  rowValues[headerMap.get(ES_CASE_HEADERS.RESPONSE_ROW_NUMBER)] = String(context.responseRow || '');
  rowValues[headerMap.get(ES_CASE_HEADERS.STATUS)] = buildOkStatus_();
  rowValues[headerMap.get(ES_CASE_HEADERS.LAST_UPDATED)] = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  const targetRow = rowIndex >= 0 ? rowIndex + 2 : sh.getLastRow() + 1;
  sh.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  applyManagedStatusFormatting_(sh, headerMap, ES_CASE_HEADERS.STATUS, ES_CASES_UI);

  return {
    caseId: context.caseId,
    eventId: context.eventId,
    siteCode: esConfig.siteCode,
    mentorName: context.payload.mentorName,
    submitterName: context.payload.submitterName,
    companyName: context.payload.companyName,
    returnDeadline: context.payload.returnDeadline,
    homepageLink: context.payload.homepageLink,
    docUrl,
    submissionCount
  };
}

function upsertEventFromEsCase_(esCase, esConfig) {
  const sh = initEventsSheet_();
  const { headerMap, data } = readTable_(sh);
  const headers = Object.values(EVENT_HEADERS);
  const eventIdIdx = headerMap.get(EVENT_HEADERS.EVENT_ID);
  let rowIndex = -1;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][eventIdIdx] || '').trim() === String(esCase.eventId || '').trim()) {
      rowIndex = i;
      break;
    }
  }

  const row = new Array(headers.length).fill('');
  row[headerMap.get(EVENT_HEADERS.ENABLED)] = 'TRUE';
  row[headerMap.get(EVENT_HEADERS.EVENT_ID)] = esCase.eventId;
  row[headerMap.get(EVENT_HEADERS.SITE_CODE)] = esConfig.siteCode;
  row[headerMap.get(EVENT_HEADERS.TITLE)] = `ES添削: ${esCase.submitterName} / ${esCase.companyName} (${esCase.submissionCount}回目)`;
  row[headerMap.get(EVENT_HEADERS.OWNER_NAME)] = esCase.mentorName;
  row[headerMap.get(EVENT_HEADERS.OWNER_SLACK_ID)] = '';
  row[headerMap.get(EVENT_HEADERS.DUE_DATE)] = formatYmd_(esCase.returnDeadline, APP_CONFIG.TIMEZONE);
  row[headerMap.get(EVENT_HEADERS.DETAIL_URL)] = esCase.docUrl;
  row[headerMap.get(EVENT_HEADERS.FILE_URL)] = esCase.homepageLink;
  row[headerMap.get(EVENT_HEADERS.WEBHOOK_OVERRIDE)] = '';
  row[headerMap.get(EVENT_HEADERS.STATUS)] = buildOkStatus_();
  row[headerMap.get(EVENT_HEADERS.LAST_UPDATED)] = Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  const targetRow = rowIndex >= 0 ? rowIndex + 2 : sh.getLastRow() + 1;
  sh.getRange(targetRow, 1, 1, row.length).setValues([row]);
  applyManagedStatusFormatting_(sh, headerMap, EVENT_HEADERS.STATUS, EVENTS_UI);
}

function setEsConfigStatus_(cfg, statusText) {
  if (!cfg || !cfg.sheet || !cfg.headerMap) return;
  const rowNum = Number(cfg.rowNum || 2);
  const statusIdx = cfg.headerMap.get(ES_CONFIG_HEADERS.STATUS);
  const updatedIdx = cfg.headerMap.get(ES_CONFIG_HEADERS.LAST_UPDATED);
  if (statusIdx != null) cfg.sheet.getRange(rowNum, statusIdx + 1).setValue(statusText || '');
  if (updatedIdx != null) {
    cfg.sheet.getRange(rowNum, updatedIdx + 1)
      .setValue(Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'));
  }
  applyManagedStatusFormatting_(cfg.sheet, cfg.headerMap, ES_CONFIG_HEADERS.STATUS, ES_CONFIG_UI);
}
