// ====================================================
// WebApp.gs：各模組獨立網頁互動入口與即時批改後端
// ====================================================

var WEB_SESSION_SHEET_NAME = '互動場次紀錄';
var WEB_SESSION_RETENTION_MS = 60 * 24 * 60 * 60 * 1000;

function web_getOrCreateSessionSheet_(ss) {
  var sheet = ss.getSheetByName(WEB_SESSION_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(WEB_SESSION_SHEET_NAME);
    sheet.getRange('A1:F1').setValues([
      ['sessionId', 'module', 'createdAt', 'submitted', 'submittedAt', 'sessionJson']
    ]);
    sheet.getRange('A1:F1').setFontWeight('bold').setBackground('#e8eaed');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 220);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 130);
    sheet.setColumnWidth(4, 90);
    sheet.setColumnWidth(5, 160);
    sheet.setColumnWidth(6, 360);
    if (ss.getSheets().length > 1) {
      try {
        sheet.hideSheet();
      } catch (e) {
        // 略過隱藏失敗
      }
    }
  } else if (!String(sheet.getRange(1, 1).getValue() || '').trim()) {
    sheet.getRange('A1:F1').setValues([
      ['sessionId', 'module', 'createdAt', 'submitted', 'submittedAt', 'sessionJson']
    ]);
    sheet.getRange('A1:F1').setFontWeight('bold').setBackground('#e8eaed');
  }
  return sheet;
}

function web_isSubmittedVal_(val) {
  return (val === true || String(val).toUpperCase() === 'TRUE');
}

function web_findSessionInSheet_(sheet, sessionId) {
  if (!sheet || !sessionId) return null;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0] || '').trim() === sessionId) {
      var rawJson = String(rows[i][5] || '').trim();
      if (!rawJson) return null;
      try {
        var obj = JSON.parse(rawJson);
        obj.submitted = web_isSubmittedVal_(rows[i][3]) || (obj.submitted === true);
        if (!obj.createdAt && rows[i][2]) {
          obj.createdAt = Number(rows[i][2]) || 0;
        }
        return {
          rowIndex: i + 2,
          session: obj
        };
      } catch (err) {
        return {
          rowIndex: i + 2,
          session: null,
          parseError: true
        };
      }
    }
  }
  return null;
}

function web_saveSessionToSheet_(sheet, sessionData, existingRowIndex) {
  var rowValues = [
    String(sessionData.sessionId || ''),
    String(sessionData.module || ''),
    Number(sessionData.createdAt || new Date().getTime()),
    !!sessionData.submitted,
    String(sessionData.submittedAt || ''),
    JSON.stringify(sessionData)
  ];
  if (existingRowIndex && existingRowIndex >= 2) {
    sheet.getRange(existingRowIndex, 1, 1, 6).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
}

function web_buildInteractionUrl_(sessionId) {
  var props = PropertiesService.getScriptProperties();
  var baseUrl = String(props.getProperty('WEB_APP_URL') || '').trim();
  var token = String(props.getProperty('WEB_APP_TOKEN') || '').trim();
  if (!baseUrl || !token || !sessionId) {
    return '';
  }
  var sep = baseUrl.indexOf('?') === -1 ? '?' : '&';
  return baseUrl + sep
    + 'token=' + encodeURIComponent(token)
    + '&session=' + encodeURIComponent(sessionId);
}

function web_createSession_(moduleType, sessionData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = web_getOrCreateSessionSheet_(ss);
    web_cleanupOldSessions_(sheet);

    var now = new Date();
    var stamp = Utilities.formatDate(now, 'Asia/Taipei', 'yyyyMMdd_HHmmss');
    var rand = Math.floor(Math.random() * 900 + 100);
    var sessionId = moduleType + '_' + stamp + '_' + rand;

    sessionData.sessionId = sessionId;
    sessionData.module = moduleType;
    sessionData.createdAt = now.getTime();
    sessionData.submitted = false;
    sessionData.submittedAt = '';
    sessionData.userResult = null;

    web_saveSessionToSheet_(sheet, sessionData, -1);
    SpreadsheetApp.flush();
    return sessionId;
  } finally {
    lock.releaseLock();
  }
}

function web_cleanupOldSessions_(sheet) {
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var cutoff = new Date().getTime() - WEB_SESSION_RETENTION_MS;
  var keptRows = [];

  for (var i = 0; i < rows.length; i++) {
    var sid = String(rows[i][0] || '').trim();
    var createdAt = Number(rows[i][2]) || 0;
    if (sid && createdAt >= cutoff) {
      keptRows.push(rows[i]);
    }
  }

  if (keptRows.length === rows.length) {
    return;
  }

  if (keptRows.length > 0) {
    sheet.getRange(2, 1, keptRows.length, 6).setValues(keptRows);
  }
  var clearStart = 2 + keptRows.length;
  var clearCount = lastRow - clearStart + 1;
  if (clearCount > 0) {
    sheet.getRange(clearStart, 1, clearCount, 6).clearContent();
  }
}

/**
 * 一次性搬移函式：將指令碼屬性內的所有 WEB_SESSION_* 搬入試算表「互動場次紀錄」隱藏分頁，
 * 確認寫入成功後才刪除對應舊屬性；其餘私密設定與狀態屬性完全保留。
 */
function migrateWebSessionsToSheet() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var props = PropertiesService.getScriptProperties();
    var allProps = props.getProperties();
    var sheet = web_getOrCreateSessionSheet_(ss);

    var existingIds = {};
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var idVals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var e = 0; e < idVals.length; e++) {
        var existingSid = String(idVals[e][0] || '').trim();
        if (existingSid) existingIds[existingSid] = true;
      }
    }

    var cutoff = new Date().getTime() - WEB_SESSION_RETENTION_MS;
    var rowsToAppend = [];
    var migratedKeys = [];
    var migratedIds = [];
    var duplicateKeys = [];
    var expiredKeys = [];

    for (var key in allProps) {
      if (!Object.prototype.hasOwnProperty.call(allProps, key)) continue;
      if (key.indexOf('WEB_SESSION_') !== 0) continue;

      var raw = String(allProps[key] || '').trim();
      var obj = null;
      try {
        obj = JSON.parse(raw);
      } catch (parseErr) {
        obj = null;
      }

      if (!obj || !obj.createdAt || Number(obj.createdAt) < cutoff) {
        expiredKeys.push(key);
        continue;
      }

      var sid = String(obj.sessionId || key.replace('WEB_SESSION_', '')).trim();
      if (!sid) {
        expiredKeys.push(key);
        continue;
      }

      if (existingIds[sid]) {
        duplicateKeys.push(key);
        continue;
      }

      obj.sessionId = sid;
      rowsToAppend.push([
        sid,
        String(obj.module || ''),
        Number(obj.createdAt),
        !!obj.submitted,
        String(obj.submittedAt || ''),
        JSON.stringify(obj)
      ]);
      migratedKeys.push(key);
      migratedIds.push(sid);
      existingIds[sid] = true;
    }

    if (rowsToAppend.length > 0) {
      var startWriteRow = Math.max(2, sheet.getLastRow() + 1);
      sheet.getRange(startWriteRow, 1, rowsToAppend.length, 6).setValues(rowsToAppend);
      SpreadsheetApp.flush();

      // 二次讀回確認寫入成功後才刪除指令碼屬性
      var verifyVals = sheet.getRange(startWriteRow, 1, rowsToAppend.length, 1).getValues();
      var verifiedMap = {};
      for (var v = 0; v < verifyVals.length; v++) {
        var vId = String(verifyVals[v][0] || '').trim();
        if (vId) verifiedMap[vId] = true;
      }
      for (var m = 0; m < migratedIds.length; m++) {
        if (!verifiedMap[migratedIds[m]]) {
          throw new Error('搬移驗證失敗：找不到已寫入的場次 ' + migratedIds[m] + '，已中止刪除舊屬性以確保資料安全。');
        }
      }
    }

    for (var a = 0; a < migratedKeys.length; a++) {
      props.deleteProperty(migratedKeys[a]);
    }
    for (var d = 0; d < duplicateKeys.length; d++) {
      props.deleteProperty(duplicateKeys[d]);
    }
    for (var x = 0; x < expiredKeys.length; x++) {
      props.deleteProperty(expiredKeys[x]);
    }

    var remainingCount = 0;
    var afterProps = props.getProperties();
    for (var rk in afterProps) {
      if (Object.prototype.hasOwnProperty.call(afterProps, rk)) {
        remainingCount++;
      }
    }

    var summary = {
      migratedCount: migratedKeys.length,
      duplicateRemoved: duplicateKeys.length,
      expiredRemoved: expiredKeys.length,
      remainingPropertiesCount: remainingCount
    };
    var msg = '場次搬移完成：搬入分頁 ' + summary.migratedCount
      + ' 筆、清理過期 ' + summary.expiredRemoved
      + ' 筆、去重 ' + summary.duplicateRemoved
      + ' 筆；指令碼屬性目前剩餘 ' + summary.remainingPropertiesCount + ' 筆。';
    console.log(msg);
    try {
      ss.toast(msg, '每日腦力輸入系統', 8);
    } catch (e) {
      // 非試算表 UI 執行時略過 toast
    }
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var reqToken = String(params.token || '').trim();
  var reqMode = String(params.mode || '').trim();
  var sessionId = String(params.session || '').trim();

  var props = PropertiesService.getScriptProperties();
  var validToken = String(props.getProperty('WEB_APP_TOKEN') || '').trim();

  if (!validToken || reqToken !== validToken) {
    return web_renderErrorHtml_('驗證失敗', '連結無效或安全驗證碼（Token）不符，請確認是否為最新信件連結。');
  }

  // 常駐生活隨手提問入口（不受 60 天期限限制，可加入手機桌面捷徑）
  if (reqMode === 'life_qa') {
    return web_renderLifeQaOnlyPageHtml_(reqToken);
  }

  if (!sessionId) {
    return web_renderErrorHtml_('缺少參數', '網址缺少互動場次識別碼（session）。');
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = web_getOrCreateSessionSheet_(ss);
  var found = web_findSessionInSheet_(sheet, sessionId);
  var session = null;

  if (found) {
    if (found.parseError || !found.session) {
      return web_renderErrorHtml_('資料異常', '互動資料格式解析失敗，請聯繫系統管理員。');
    }
    session = found.session;
  } else {
    // 過渡期相容：尚未執行搬移前若點開舊信連結，仍可讀取舊指令碼屬性
    var legacyRaw = props.getProperty('WEB_SESSION_' + sessionId);
    if (!legacyRaw) {
      return web_renderErrorHtml_('連結已過期', '找不到對應的作答紀錄，可能已超過 60 天保存期限或尚未建立。');
    }
    try {
      session = JSON.parse(legacyRaw);
    } catch (err) {
      return web_renderErrorHtml_('資料異常', '互動資料格式解析失敗，請聯繫系統管理員。');
    }
  }

  var cutoff = new Date().getTime() - WEB_SESSION_RETENTION_MS;
  if (!session.createdAt || Number(session.createdAt) < cutoff) {
    return web_renderErrorHtml_('連結已過期', '這筆作答紀錄已超過 60 天保存期限。');
  }

  return web_renderPageHtml_(session, reqToken);
}



function submitWebInteraction(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!payload || !payload.token || !payload.sessionId) {
      return { ok: false, message: '缺少必要驗證參數，無法送出。' };
    }

    var props = PropertiesService.getScriptProperties();
    var validToken = String(props.getProperty('WEB_APP_TOKEN') || '').trim();
    if (!validToken || String(payload.token).trim() !== validToken) {
      return { ok: false, message: '安全驗證碼無效，請重新開啟信件連結。' };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sid = String(payload.sessionId).trim();
    var sheet = web_getOrCreateSessionSheet_(ss);
    var found = web_findSessionInSheet_(sheet, sid);
    var session = null;
    var targetRowIndex = -1;
    var legacyKey = 'WEB_SESSION_' + sid;
    var fromLegacyProp = false;

    if (found) {
      if (found.parseError || !found.session) {
        return { ok: false, message: '互動資料格式解析失敗，無法送出。' };
      }
      session = found.session;
      targetRowIndex = found.rowIndex;
    } else {
      var legacyRaw = props.getProperty(legacyKey);
      if (!legacyRaw) {
        return { ok: false, message: '找不到此場次資料或連結已過期。' };
      }
      session = JSON.parse(legacyRaw);
      fromLegacyProp = true;
    }

    if (session.submitted) {
      return {
        ok: true,
        alreadySubmitted: true,
        userResult: session.userResult,
        message: '這份作答先前已完成送出，以下為當時的紀錄與解析。'
      };
    }

    var result = null;
    var mod = session.module;

    if (mod === 'knowledge') {
      result = web_handleKnowledgeSubmit_(ss, props, session, payload);
    } else if (mod === 'life') {
      result = web_handleLifeSubmit_(ss, props, session, payload);
    } else if (mod === 'policy') {
      result = web_handlePolicySubmit_(ss, props, session, payload);
    } else if (mod === 'lit_main') {
      result = web_handleLitMainSubmit_(props, session, payload);
    } else if (mod === 'lit_quiz') {
      result = web_handleLitQuizSubmit_(ss, props, session, payload);
    } else {
      return { ok: false, message: '未知的模組類型：' + mod };
    }

    session.submitted = true;
    session.submittedAt = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    session.userResult = result;
    web_saveSessionToSheet_(sheet, session, targetRowIndex);
    SpreadsheetApp.flush();

    if (fromLegacyProp) {
      props.deleteProperty(legacyKey);
    }

    return {
      ok: true,
      alreadySubmitted: false,
      userResult: result,
      message: '已成功送出並更新系統紀錄！'
    };
  } catch (err) {
    return { ok: false, message: '系統處理時發生錯誤：' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function submitLifeQuestionsOnly(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!payload || !payload.token) {
      return { ok: false, message: '缺少安全驗證參數，無法新增。' };
    }

    var props = PropertiesService.getScriptProperties();
    var validToken = String(props.getProperty('WEB_APP_TOKEN') || '').trim();
    if (!validToken || String(payload.token).trim() !== validToken) {
      return { ok: false, message: '安全驗證碼無效，請重新開啟正確連結。' };
    }

    var rawList = (payload.lifeQuestions && payload.lifeQuestions.length) ? payload.lifeQuestions : [];
    var pool = [];
    try {
      pool = JSON.parse(props.getProperty('LIFE_QUESTION_POOL_JSON') || '[]');
    } catch (e) {
      pool = [];
    }

    var legacyThought = String(props.getProperty('WEB_PENDING_LIFE_THOUGHT') || '').trim();
    if (legacyThought && pool.indexOf(legacyThought) === -1) {
      pool.push(legacyThought);
      props.deleteProperty('WEB_PENDING_LIFE_THOUGHT');
    }

    var addedQuestions = [];
    for (var i = 0; i < rawList.length; i++) {
      var q = String(rawList[i] || '').trim();
      if (q) {
        if (pool.indexOf(q) === -1) {
          pool.push(q);
        }
        addedQuestions.push(q);
      }
    }

    if (addedQuestions.length === 0) {
      return { ok: false, message: '請至少輸入 1 個疑問再送出喔！' };
    }

    if (pool.length > 40) {
      pool = pool.slice(pool.length - 40);
    }
    props.setProperty('LIFE_QUESTION_POOL_JSON', JSON.stringify(pool));

    return {
      ok: true,
      addedQuestions: addedQuestions,
      poolTotal: pool.length,
      poolItems: pool,
      message: '已加入 ' + addedQuestions.length + ' 題至生活疑問池（目前共 ' + pool.length + ' 題排隊中）！'
    };
  } catch (err) {
    return { ok: false, message: '新增時發生錯誤：' + err.message };
  } finally {
    lock.releaseLock();
  }
}


function web_handleKnowledgeSubmit_(ss, props, session, payload) {
  var quizAns = String(payload.quizAnswer || '').toUpperCase().trim();
  var branchChoice = Number(payload.branchChoice || 0);
  var forceNewTopic = (payload.forceNewTopic === true) || (branchChoice === 4);
  var thought = String(payload.thought || '').trim();

  var quizFeedback = web_evaluateQuiz_(
    props,
    'MASTERED_TITLES_JSON',
    'WEB_REINFORCE_KNOWLEDGE_JSON',
    session.quiz,
    quizAns
  );

  if (thought) {
    var acc = [];
    try {
      acc = JSON.parse(props.getProperty('ACCUMULATED_THOUGHTS_JSON') || '[]');
    } catch (e) {
      acc = [];
    }
    var prefixNote = session.title ? ('閱讀「' + session.title + '」時：') : '隨手筆記：';
    acc.push(prefixNote + thought);
    if (acc.length > 15) {
      acc = acc.slice(acc.length - 15);
    }
    props.setProperty('ACCUMULATED_THOUGHTS_JSON', JSON.stringify(acc));
  }

  props.setProperty('WEB_PENDING_KNOWLEDGE_JSON', JSON.stringify({
    choice: branchChoice,
    forceNewTopic: forceNewTopic,
    thought: thought
  }));

  var replyParts = [];
  if (quizAns) replyParts.push('測驗:' + quizAns);
  if (branchChoice === 4) {
    replyParts.push('隨機探索(靈感/冷門)');
  } else if (forceNewTopic) {
    replyParts.push('換題');
  } else if (branchChoice >= 1) {
    replyParts.push('選' + branchChoice);
  }
  if (thought) replyParts.push(thought);

  var logSheet = ss.getSheetByName('歷史與想法');
  if (logSheet) {
    var kReplyText = replyParts.length > 0 ? replyParts.join('｜') : '已閱讀';
    web_updateSheetReply_(logSheet, session.date, session.title, 4, 6, kReplyText);
  }

  return {
    quizFeedback: quizFeedback,
    branchChoice: branchChoice,
    forceNewTopic: forceNewTopic,
    thought: thought
  };
}

function web_handleLifeSubmit_(ss, props, session, payload) {
  var quizAns = String(payload.quizAnswer || '').toUpperCase().trim();
  var rawList = (payload.lifeQuestions && payload.lifeQuestions.length) ? payload.lifeQuestions : [];
  var fallbackThought = String(payload.thought || '').trim();
  if (rawList.length === 0 && fallbackThought) {
    rawList = [fallbackThought];
  }

  var quizFeedback = web_evaluateQuiz_(
    props,
    'LIFE_MASTERED_TITLES_JSON',
    'WEB_REINFORCE_LIFE_JSON',
    session.quiz,
    quizAns
  );

  var pool = [];
  try {
    pool = JSON.parse(props.getProperty('LIFE_QUESTION_POOL_JSON') || '[]');
  } catch (e) {
    pool = [];
  }

  var legacyThought = String(props.getProperty('WEB_PENDING_LIFE_THOUGHT') || '').trim();
  if (legacyThought && pool.indexOf(legacyThought) === -1) {
    pool.push(legacyThought);
    props.deleteProperty('WEB_PENDING_LIFE_THOUGHT');
  }

  var addedQuestions = [];
  for (var i = 0; i < rawList.length; i++) {
    var q = String(rawList[i] || '').trim();
    if (q) {
      if (pool.indexOf(q) === -1) {
        pool.push(q);
      }
      addedQuestions.push(q);
    }
  }

  if (pool.length > 40) {
    pool = pool.slice(pool.length - 40);
  }
  if (addedQuestions.length > 0 || legacyThought) {
    props.setProperty('LIFE_QUESTION_POOL_JSON', JSON.stringify(pool));
  }

  var replyParts = [];
  if (quizAns) replyParts.push('測驗:' + quizAns);
  if (addedQuestions.length > 0) replyParts.push('新增疑問:' + addedQuestions.join('；'));

  var lifeSheet = ss.getSheetByName('生活原理紀錄');
  if (lifeSheet) {
    var lReplyText = replyParts.length > 0 ? replyParts.join('｜') : '已閱讀';
    web_updateSheetReply_(lifeSheet, session.date, session.title, 4, 6, lReplyText);
  }

  return {
    quizFeedback: quizFeedback,
    lifeQuestions: addedQuestions,
    poolTotal: pool.length
  };
}

function web_handlePolicySubmit_(ss, props, session, payload) {
  var quizAns = String(payload.quizAnswer || '').toUpperCase().trim();
  var policyAction = String(payload.policyAction || 'continue').trim();
  var thought = String(payload.thought || '').trim();

  var quizFeedback = web_evaluateQuiz_(
    props,
    'POLICY_MASTERED_TITLES_JSON',
    'WEB_REINFORCE_POLICY_JSON',
    session.quiz,
    quizAns
  );

  props.setProperty('WEB_PENDING_POLICY_JSON', JSON.stringify({
    policyAction: policyAction,
    thought: thought
  }));

  var replyParts = [];
  if (quizAns) replyParts.push('測驗:' + quizAns);
  if (policyAction === 'switch') {
    replyParts.push('下期換新議題');
  } else {
    replyParts.push('續追新問題');
  }
  if (thought) replyParts.push(thought);

  var policySheet = ss.getSheetByName('政策拆解紀錄');
  if (policySheet) {
    var pReplyText = replyParts.length > 0 ? replyParts.join('｜') : '已閱讀';
    web_updateSheetReply_(policySheet, session.date, session.title, 4, 6, pReplyText);
  }

  return {
    quizFeedback: quizFeedback,
    policyAction: policyAction,
    thought: thought
  };
}


function web_handleLitMainSubmit_(props, session, payload) {
  var thought = String(payload.thought || '').trim();
  if (thought) {
    props.setProperty('WEB_PENDING_LIT_MAIN_THOUGHT', JSON.stringify({
      bookTitle: session.title || '',
      text: thought
    }));
  }
  return { thought: thought };
}

function web_handleLitQuizSubmit_(ss, props, session, payload) {
  var quizAns = String(payload.quizAnswer || '').toUpperCase().trim();
  var thought = String(payload.thought || '').trim();
  var q = session.quiz;
  var quizFeedback = null;

  if (q && quizAns) {
    var correctOpt = String(q.correct_option || '').toUpperCase();
    var isForgot = (quizAns === 'D');
    var isCorrect = (!isForgot && quizAns === correctOpt);

    quizFeedback = {
      isCorrect: isCorrect,
      isForgot: isForgot,
      userAnswer: quizAns,
      correctOption: correctOpt,
      sourceTitle: q.source_title || '',
      sourceDomain: q.source_domain || '',
      explanation: q.explanation || ''
    };

    var logSheet = ss.getSheetByName('文學賞析紀錄');
    if (logSheet && typeof lit_updateBookMastery_ === 'function') {
      lit_updateBookMastery_(props, logSheet, q.source_title, session.questionType || 'A', isCorrect);
    }
  }

  if (thought) {
    props.setProperty('WEB_PENDING_LIT_MAIN_THOUGHT', JSON.stringify({
      bookTitle: (q && q.source_title) ? q.source_title : '',
      text: thought
    }));
  }

  return {
    quizFeedback: quizFeedback,
    thought: thought
  };
}

function web_evaluateQuiz_(props, masteredKey, reinforceKey, quiz, userAnswer) {
  if (!quiz || !userAnswer) return null;

  var masteredTitles = [];
  try {
    masteredTitles = JSON.parse(props.getProperty(masteredKey) || '[]');
  } catch (e) {
    masteredTitles = [];
  }

  var correctOpt = String(quiz.correct_option || '').toUpperCase();
  var isForgot = (userAnswer === 'D');
  var isCorrect = (!isForgot && userAnswer === correctOpt);

  if (isCorrect) {
    if (quiz.source_title && masteredTitles.indexOf(quiz.source_title) === -1) {
      masteredTitles.push(quiz.source_title);
      if (masteredTitles.length > 25) {
        masteredTitles = masteredTitles.slice(masteredTitles.length - 25);
      }
      props.setProperty(masteredKey, JSON.stringify(masteredTitles));
    }
    props.deleteProperty(reinforceKey);
  } else {
    props.setProperty(reinforceKey, JSON.stringify({
      domain: quiz.source_domain || '',
      title: quiz.source_title || ''
    }));
  }

  return {
    isCorrect: isCorrect,
    isForgot: isForgot,
    userAnswer: userAnswer,
    correctOption: correctOpt,
    sourceTitle: quiz.source_title || '',
    sourceDomain: quiz.source_domain || '',
    explanation: quiz.explanation || ''
  };
}

function web_formatDateCell_(val) {
  if (typeof formatSheetDate_ === 'function') {
    return formatSheetDate_(val);
  }
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function web_updateSheetReply_(sheet, dateStr, titleStr, replyCol, statusCol, replyText) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var startRow = Math.max(2, lastRow - 15);
  var rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, 3).getValues();
  var targetRow = lastRow;

  for (var i = rows.length - 1; i >= 0; i--) {
    var rDate = web_formatDateCell_(rows[i][0]);
    var rTitle = String(rows[i][2] || '');
    if ((dateStr && rDate === dateStr) || (titleStr && rTitle.indexOf(titleStr) !== -1)) {
      targetRow = startRow + i;
      break;
    }
  }

  sheet.getRange(targetRow, replyCol).setValue(replyText);
  sheet.getRange(targetRow, statusCol).setValue('已作答');
}

function web_renderErrorHtml_(title, message) {
  var html = '<!DOCTYPE html><html><head><meta charset="utf-8">'
    + '<meta name="viewport" content="width=device-width, initial-scale=1">'
    + '<title>' + web_escapeHtml_(title) + '</title>'
    + '<style>body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;background:#f1f3f4;margin:0;padding:16px;color:#202124;font-size:16px;}'
    + '.card{max-width:520px;margin:24px auto;background:#fff;border-radius:14px;padding:24px;border:1px solid #e0e0e0;text-align:center;}'
    + 'h2{color:#c5221f;margin-top:0;font-size:20px;}p{line-height:1.65;color:#5f6368;font-size:16px;}</style></head>'
    + '<body><div class="card"><h2>' + web_escapeHtml_(title) + '</h2>'
    + '<p>' + web_escapeHtml_(message) + '</p></div></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function web_renderPageHtml_(session, token) {
  var modTitles = {
    knowledge: '知識演化樹｜每日互動',
    life: '每日生活原理｜測驗與答疑區',
    policy: '政策演進脈絡｜思辨互動',
    lit_main: '每週文學賞析｜閱讀心得',
    lit_quiz: '文學複習隨堂考｜作答頁'
  };
  var pageTitle = modTitles[session.module] || '每日腦力輸入｜互動頁面';

  var quizSection = '';
  if (session.quiz && session.quiz.question && session.quiz.options && session.quiz.options.length > 0) {
    var qOptsHtml = '';
    for (var i = 0; i < session.quiz.options.length; i++) {
      var optText = session.quiz.options[i];
      var letterMatch = String(optText).match(/^([A-Da-d])[\.\s、]/);
      var letter = letterMatch ? letterMatch[1].toUpperCase() : String.fromCharCode(65 + i);
      qOptsHtml += '<label class="opt-item">'
        + '<input type="radio" name="quizAnswer" value="' + letter + '">'
        + '<span>' + web_escapeHtml_(optText) + '</span>'
        + '</label>';
    }
    var srcTag = session.quiz.source_title ? ('（回顧：' + web_escapeHtml_(session.quiz.source_title) + '）') : '';
    quizSection = '<div class="section-box">'
      + '<div class="section-title">複習小測驗 ' + srcTag + '</div>'
      + '<div class="question-text">' + web_escapeHtml_(session.quiz.question) + '</div>'
      + '<div class="opt-group">' + qOptsHtml + '</div>'
      + '</div>';
  }

  var branchSection = '';
  if (session.module === 'knowledge' && session.nextOptions && session.nextOptions.length > 0) {
    var isNewOriginMode = (session.nextMode === 'NEW_ORIGINS');
    var bHeader = isNewOriginMode
      ? '本主線已收束・請選擇明天的新主題起點（3 溯源 ＋ 1 隨機盲盒）：'
      : '下一步演化分支・請選擇明天想繼續深挖的方向：';
    var bOptsHtml = '';
    for (var j = 0; j < session.nextOptions.length; j++) {
      var bo = session.nextOptions[j];
      bOptsHtml += '<label class="opt-item">'
        + '<input type="radio" name="branchChoice" value="' + bo.id + '">'
        + '<span><strong>選項 ' + bo.id + '｜[' + web_escapeHtml_(bo.domain) + '] ' + web_escapeHtml_(bo.title) + '</strong><br>'
        + '<small class="opt-teaser">' + web_escapeHtml_(bo.teaser) + '</small></span>'
        + '</label>';
    }

    var extraControlHtml = '';
    if (isNewOriginMode) {
      var accCount = 0;
      try {
        var rawAcc = PropertiesService.getScriptProperties().getProperty('ACCUMULATED_THOUGHTS_JSON') || '[]';
        accCount = JSON.parse(rawAcc).length || 0;
      } catch (e) {
        accCount = 0;
      }
      var randomTeaser = accCount > 0
        ? ('目前累積靈感庫有 ' + accCount + ' 則筆記，將優先歸納同源靈感開啟全新主線（僅清除被涵蓋的靈感）')
        : '目前靈感庫無存貨，將自動挑選最冷門領域從頭開啟全新主線';
      bOptsHtml += '<label class="opt-item" style="border-color:#f9ab00;background:#fffdf4;">'
        + '<input type="radio" name="branchChoice" value="4">'
        + '<span><strong>選項 4｜🎲 隨機探索（靈感／冷門盲盒）</strong><br>'
        + '<small class="opt-teaser">' + randomTeaser + '</small></span>'
        + '</label>';
    } else {
      extraControlHtml = '<label class="chk-item"><input type="checkbox" id="forceNewTopic"> <span>提前結束本條主線，明天直接換全新主題</span></label>';
    }

    branchSection = '<div class="section-box">'
      + '<div class="section-title">' + bHeader + '</div>'
      + '<div class="opt-group">' + bOptsHtml + '</div>'
      + extraControlHtml
      + '</div>';
  }

  var policyTrackSection = '';
  if (session.module === 'policy') {
    var stageNum = Number(session.seriesStage || 1);
    var isSeriesDone = (session.seriesCompleted === true);
    if (isSeriesDone) {
      policyTrackSection = '<div class="section-box">'
        + '<div class="section-title">本期已達第 ' + stageNum + ' 期收束・下期將自動輪換至下一個政策領域</div>'
        + '<label class="opt-item"><input type="radio" name="policyAction" value="switch" checked><span><strong>換下一個政策領域</strong><br><small class="opt-teaser">從 12 大議題池挑最久沒碰的領域開啟新連載</small></span></label>'
        + '<label class="opt-item"><input type="radio" name="policyAction" value="continue"><span><strong>再多追一期</strong><br><small class="opt-teaser">針對本期末尾的新問題與提案再往下拆解一層</small></span></label>'
        + '</div>';
    } else {
      policyTrackSection = '<div class="section-box">'
        + '<div class="section-title">下期節奏選擇（目前第 ' + stageNum + '／3 期）</div>'
        + '<label class="opt-item"><input type="radio" name="policyAction" value="continue" checked><span><strong>繼續追本議題的新問題與解法提案</strong><br><small class="opt-teaser">承接本期尾聲衍生的新問題，建立完整前後脈絡</small></span></label>'
        + '<label class="opt-item"><input type="radio" name="policyAction" value="switch"><span><strong>提早換下一個政策領域</strong><br><small class="opt-teaser">結束本議題短連載，下期直接改聊新領域</small></span></label>'
        + '</div>';
    }
  }

  var lifePoolItems = [];
  var thoughtSection = '';
  var extraLifeQaBox = '';

  if (session.module === 'life') {
    try {
      var rawPool = PropertiesService.getScriptProperties().getProperty('LIFE_QUESTION_POOL_JSON') || '[]';
      lifePoolItems = JSON.parse(rawPool) || [];
    } catch (e) {
      lifePoolItems = [];
    }

    var queueHtml = '';
    if (lifePoolItems.length > 0) {
      for (var lq = 0; lq < lifePoolItems.length; lq++) {
        queueHtml += '<li>' + web_escapeHtml_(lifePoolItems[lq]) + '</li>';
      }
    } else {
      queueHtml = '<li style="color:#5f6368;">目前沒有排隊中的疑問</li>';
    }

    thoughtSection = '<div class="section-box">'
      + '<div class="section-title">生活疑問答疑區（可一次提多題，同原理會一併解答）</div>'
      + '<div id="lifeQuestionsWrap">'
      + '<input type="text" class="input-field life-q-input" style="margin-bottom:8px;" placeholder="輸入想問的生活疑問（例如：不鏽鋼鍋怎麼養鍋？）">'
      + '</div>'
      + '<button type="button" class="btn-add" onclick="addLifeQuestionInput(\'lifeQuestionsWrap\', \'life-q-input\')">＋ 再新增一個疑問</button>'
      + '</div>';

    extraLifeQaBox = '<div id="lifeQaExtraBox" class="section-box" style="display:none;">'
      + '<div class="section-title">隨時補問生活疑問（不影響已鎖定的測驗結果）</div>'
      + '<div id="lifeQaExtraMsg" class="fb-ok" style="display:none;"></div>'
      + '<div id="lifeExtraQuestionsWrap">'
      + '<input type="text" class="input-field life-extra-q-input" style="margin-bottom:8px;" placeholder="想到新的生活疑問？隨時丟進來排隊">'
      + '</div>'
      + '<button type="button" class="btn-add" onclick="addLifeQuestionInput(\'lifeExtraQuestionsWrap\', \'life-extra-q-input\')">＋ 再新增一個疑問</button>'
      + '<button type="button" id="extraSubmitBtn" class="btn-submit" style="margin-top:10px;background:#188038;" onclick="handleExtraLifeSubmit()">加入待答疑問池</button>'
      + '<div style="margin-top:14px;font-size:14px;color:#3c4043;">'
      + '<strong>目前排隊中（<span id="lifePoolCount">' + lifePoolItems.length + '</span> 題）：</strong>'
      + '<ul id="lifePoolList" class="queue-list">' + queueHtml + '</ul>'
      + '</div>'
      + '</div>';
  } else {
    var thoughtLabels = {
      knowledge: '額外疑問或靈感筆記（選填，將存入累積靈感庫，待選擇隨機探索時歸納使用）',
      policy: '想插播拆解的政策名詞或新聞說法（選填，填寫後下期優先從它開篇）',
      lit_main: '留下你的閱讀心得或聯想（選填，下週賞析將回應）',
      lit_quiz: '閱讀隨想或筆記（選填）'
    };
    thoughtSection = '<div class="section-box">'
      + '<div class="section-title">' + (thoughtLabels[session.module] || '想法筆記（選填）') + '</div>'
      + '<textarea id="thoughtInput" rows="3" class="input-field" placeholder="輸入你的想法..."></textarea>'
      + '</div>';
  }

  var payloadConfig = JSON.stringify({
    token: token,
    sessionId: session.sessionId,
    module: session.module,
    submitted: !!session.submitted,
    submittedAt: session.submittedAt || '',
    userResult: session.userResult || null
  });

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8">'
    + '<meta name="viewport" content="width=device-width, initial-scale=1">'
    + '<title>' + web_escapeHtml_(pageTitle) + '</title>'
    + '<style>'
    + '*{box-sizing:border-box;}'
    + 'body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;background:#f1f3f4;margin:0;padding:14px;color:#202124;font-size:16px;-webkit-text-size-adjust:100%;}'
    + '.container{max-width:600px;margin:0 auto;}'
    + '.header{background:#1a73e8;color:#fff;padding:18px 20px;border-radius:14px;margin-bottom:14px;}'
    + '.header h1{margin:0;font-size:20px;line-height:1.4;}'
    + '.header .meta{font-size:14px;opacity:0.92;margin-top:6px;line-height:1.45;}'
    + '.section-box{background:#fff;border:1px solid #e0e0e0;border-radius:14px;padding:18px 16px;margin-bottom:14px;}'
    + '.section-title{font-size:15px;font-weight:bold;color:#1967d2;margin-bottom:10px;line-height:1.5;}'
    + '.question-text{font-size:18px;font-weight:bold;margin-bottom:14px;line-height:1.55;color:#202124;}'
    + '.opt-item{display:flex;align-items:flex-start;gap:12px;padding:14px 14px;border:1.5px solid #dadce0;border-radius:10px;margin-bottom:10px;cursor:pointer;font-size:16px;line-height:1.55;min-height:50px;-webkit-tap-highlight-color:rgba(26,115,232,0.12);}'
    + '.opt-item:active,.opt-item:hover{background:#f8faff;border-color:#1a73e8;}'
    + '.opt-item input{width:22px;height:22px;flex-shrink:0;margin:2px 0 0 0;}'
    + '.opt-teaser{display:block;color:#5f6368;font-size:14px;margin-top:4px;line-height:1.5;}'
    + '.chk-item{display:flex;align-items:center;gap:10px;padding:10px 4px;margin-top:6px;font-size:15px;color:#c5221f;cursor:pointer;line-height:1.45;}'
    + '.chk-item input{width:20px;height:20px;flex-shrink:0;margin:0;}'
    + '.input-field{width:100%;padding:12px 14px;border:1.5px solid #dadce0;border-radius:10px;font-size:16px;font-family:inherit;background:#fff;}'
    + '.btn-add{width:100%;padding:11px;background:#f0f6ff;color:#1967d2;border:1.5px dashed #8ab4f8;border-radius:10px;font-size:15px;font-weight:bold;cursor:pointer;margin-top:4px;}'
    + '.btn-submit{width:100%;padding:16px;background:#1a73e8;color:#fff;border:none;border-radius:12px;font-size:17px;font-weight:bold;cursor:pointer;margin-top:4px;}'
    + '.btn-submit:disabled{background:#9aa0a6;cursor:not-allowed;}'
    + '.result-box{display:none;background:#fff;border:1px solid #e0e0e0;border-radius:14px;padding:18px 16px;margin-bottom:14px;}'
    + '.fb-ok{background:#e6f4ea;color:#137333;padding:14px;border-radius:10px;margin-bottom:10px;font-size:16px;line-height:1.6;}'
    + '.fb-warn{background:#fef7e0;color:#b06000;padding:14px;border-radius:10px;margin-bottom:10px;font-size:16px;line-height:1.6;}'
    + '.fb-info{background:#e8f0fe;color:#174ea6;padding:14px;border-radius:10px;margin-bottom:10px;font-size:16px;line-height:1.6;}'
    + '.queue-list{margin:8px 0 0 0;padding-left:20px;line-height:1.6;font-size:14px;color:#3c4043;}'
    + '</style></head><body>'
    + '<div class="container">'
    + '<div class="header">'
    + '<h1>' + web_escapeHtml_(pageTitle) + '</h1>'
    + '<div class="meta">' + web_escapeHtml_(session.date || '') + (session.title ? ('｜' + web_escapeHtml_(session.title)) : '') + '</div>'
    + '</div>'
    + '<div id="resultBox" class="result-box"></div>'
    + '<form id="interactForm">'
    + quizSection
    + branchSection
    + policyTrackSection
    + thoughtSection
    + '<button type="button" id="submitBtn" class="btn-submit" onclick="handleSubmit()">送出作答與紀錄</button>'
    + '</form>'
    + extraLifeQaBox
    + '</div>'
    + '<script>'
    + 'var INIT_CFG = ' + payloadConfig + ';'
    + 'function addLifeQuestionInput(wrapId, clsName) {'
    + '  var wrap = document.getElementById(wrapId);'
    + '  if (!wrap) return;'
    + '  var inp = document.createElement("input");'
    + '  inp.type = "text";'
    + '  inp.className = "input-field " + clsName;'
    + '  inp.style.marginBottom = "8px";'
    + '  inp.placeholder = "再輸入一個想問的生活疑問...";'
    + '  wrap.appendChild(inp);'
    + '  inp.focus();'
    + '}'
    + 'function updateQueueDom(items, total) {'
    + '  var cnt = document.getElementById("lifePoolCount");'
    + '  var list = document.getElementById("lifePoolList");'
    + '  if (cnt) cnt.textContent = String(total || 0);'
    + '  if (!list) return;'
    + '  list.innerHTML = "";'
    + '  if (items && items.length > 0) {'
    + '    for (var i = 0; i < items.length; i++) {'
    + '      var li = document.createElement("li");'
    + '      li.textContent = items[i];'
    + '      list.appendChild(li);'
    + '    }'
    + '  } else {'
    + '    var emptyLi = document.createElement("li");'
    + '    emptyLi.textContent = "目前沒有排隊中的疑問";'
    + '    list.appendChild(emptyLi);'
    + '  }'
    + '}'
    + 'function showResult(resData, statusMsg) {'
    + '  document.getElementById("interactForm").style.display = "none";'
    + '  var box = document.getElementById("resultBox");'
    + '  box.style.display = "block";'
    + '  box.innerHTML = "";'
    + '  var msgDiv = document.createElement("div");'
    + '  msgDiv.className = "fb-info";'
    + '  msgDiv.textContent = statusMsg;'
    + '  box.appendChild(msgDiv);'
    + '  if (resData && resData.quizFeedback) {'
    + '    var qf = resData.quizFeedback;'
    + '    var qDiv = document.createElement("div");'
    + '    qDiv.className = qf.isCorrect ? "fb-ok" : "fb-warn";'
    + '    var head = qf.isCorrect ? ("答對了（你選 " + qf.userAnswer + "）！") : ("你選了 " + qf.userAnswer + "，正確答案是 " + qf.correctOption + "。");'
    + '    qDiv.textContent = head + " " + (qf.explanation || "");'
    + '    box.appendChild(qDiv);'
    + '  }'
    + '  if (resData && (resData.branchChoice || resData.forceNewTopic)) {'
    + '    var bDiv = document.createElement("div");'
    + '    bDiv.className = "fb-info";'
    + '    if (resData.branchChoice === 4) {'
    + '      bDiv.textContent = "已選擇：選項 4（隨機探索：靈感／冷門盲盒）";'
    + '    } else if (resData.forceNewTopic) {'
    + '      bDiv.textContent = "已選擇：換全新主題";'
    + '    } else {'
    + '      bDiv.textContent = "已選擇分支：選項 " + resData.branchChoice;'
    + '    }'
    + '    box.appendChild(bDiv);'
    + '  }'
    + '  if (resData && resData.policyAction) {'
    + '    var pDiv = document.createElement("div");'
    + '    pDiv.className = "fb-info";'
    + '    pDiv.textContent = (resData.policyAction === "switch") ? "已選擇：下期換下一個政策領域" : "已選擇：下期繼續追本議題的新問題";'
    + '    box.appendChild(pDiv);'
    + '  }'
    + '  if (resData && resData.lifeQuestions && resData.lifeQuestions.length > 0) {'
    + '    var lDiv = document.createElement("div");'
    + '    lDiv.className = "fb-info";'
    + '    lDiv.textContent = "已加入待答疑問池（目前共 " + (resData.poolTotal || resData.lifeQuestions.length) + " 題排隊）：" + resData.lifeQuestions.join("；");'
    + '    box.appendChild(lDiv);'
    + '  }'
    + '  if (resData && resData.thought) {'
    + '    var thDiv = document.createElement("div");'
    + '    thDiv.className = "fb-info";'
    + '    thDiv.textContent = "已記錄你的想法：" + resData.thought;'
    + '    box.appendChild(thDiv);'
    + '  }'
    + '  var extraBox = document.getElementById("lifeQaExtraBox");'
    + '  if (extraBox && INIT_CFG.module === "life") {'
    + '    extraBox.style.display = "block";'
    + '  }'
    + '}'
    + 'if (INIT_CFG.submitted) {'
    + '  showResult(INIT_CFG.userResult, "已完成作答（時間：" + INIT_CFG.submittedAt + "），以下為當時紀錄：");'
    + '}'
    + 'function getCheckedVal(name) {'
    + '  var els = document.getElementsByName(name);'
    + '  for (var i = 0; i < els.length; i++) {'
    + '    if (els[i].checked) return els[i].value;'
    + '  }'
    + '  return "";'
    + '}'
    + 'function handleSubmit() {'
    + '  var btn = document.getElementById("submitBtn");'
    + '  btn.disabled = true;'
    + '  btn.textContent = "送出處理中...";'
    + '  var forceChk = document.getElementById("forceNewTopic");'
    + '  var thoughtEl = document.getElementById("thoughtInput");'
    + '  var lifeInputs = document.getElementsByClassName("life-q-input");'
    + '  var lifeQuestions = [];'
    + '  for (var k = 0; k < lifeInputs.length; k++) {'
    + '    var val = lifeInputs[k].value.trim();'
    + '    if (val) lifeQuestions.push(val);'
    + '  }'
    + '  var payload = {'
    + '    token: INIT_CFG.token,'
    + '    sessionId: INIT_CFG.sessionId,'
    + '    quizAnswer: getCheckedVal("quizAnswer"),'
    + '    branchChoice: getCheckedVal("branchChoice"),'
    + '    forceNewTopic: forceChk ? forceChk.checked : false,'
    + '    policyAction: getCheckedVal("policyAction") || "continue",'
    + '    lifeQuestions: lifeQuestions,'
    + '    thought: thoughtEl ? thoughtEl.value.trim() : ""'
    + '  };'
    + '  google.script.run'
    + '    .withSuccessHandler(function(resp) {'
    + '      if (resp && resp.ok) {'
    + '        showResult(resp.userResult, resp.message);'
    + '      } else {'
    + '        alert((resp && resp.message) ? resp.message : "送出失敗，請再試一次。");'
    + '        btn.disabled = false;'
    + '        btn.textContent = "送出作答與紀錄";'
    + '      }'
    + '    })'
    + '    .withFailureHandler(function(err) {'
    + '      alert("連線發生錯誤：" + (err ? err.message : ""));'
    + '      btn.disabled = false;'
    + '      btn.textContent = "送出作答與紀錄";'
    + '    })'
    + '    .submitWebInteraction(payload);'
    + '}'
    + 'function handleExtraLifeSubmit() {'
    + '  var btn = document.getElementById("extraSubmitBtn");'
    + '  var msgBox = document.getElementById("lifeQaExtraMsg");'
    + '  var inputs = document.getElementsByClassName("life-extra-q-input");'
    + '  var list = [];'
    + '  for (var i = 0; i < inputs.length; i++) {'
    + '    var v = inputs[i].value.trim();'
    + '    if (v) list.push(v);'
    + '  }'
    + '  if (list.length === 0) { alert("請至少輸入 1 個疑問喔！"); return; }'
    + '  btn.disabled = true;'
    + '  btn.textContent = "新增中...";'
    + '  google.script.run'
    + '    .withSuccessHandler(function(resp) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "加入待答疑問池";'
    + '      if (resp && resp.ok) {'
    + '        if (msgBox) { msgBox.style.display = "block"; msgBox.textContent = resp.message; }'
    + '        var wrap = document.getElementById("lifeExtraQuestionsWrap");'
    + '        if (wrap) {'
    + '          wrap.innerHTML = "<input type=\\"text\\" class=\\"input-field life-extra-q-input\\" style=\\"margin-bottom:8px;\\" placeholder=\\"想到新的生活疑問？隨時丟進來排隊\\">";'
    + '        }'
    + '        updateQueueDom(resp.poolItems, resp.poolTotal);'
    + '      } else {'
    + '        alert((resp && resp.message) ? resp.message : "新增失敗");'
    + '      }'
    + '    })'
    + '    .withFailureHandler(function(err) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "加入待答疑問池";'
    + '      alert("連線發生錯誤：" + (err ? err.message : ""));'
    + '    })'
    + '    .submitLifeQuestionsOnly({ token: INIT_CFG.token, lifeQuestions: list });'
    + '}'
    + '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle(pageTitle)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


function web_renderLifeQaOnlyPageHtml_(token) {
  var poolItems = [];
  try {
    var rawPool = PropertiesService.getScriptProperties().getProperty('LIFE_QUESTION_POOL_JSON') || '[]';
    poolItems = JSON.parse(rawPool) || [];
  } catch (e) {
    poolItems = [];
  }

  var queueHtml = '';
  if (poolItems.length > 0) {
    for (var i = 0; i < poolItems.length; i++) {
      queueHtml += '<li>' + web_escapeHtml_(poolItems[i]) + '</li>';
    }
  } else {
    queueHtml = '<li style="color:#5f6368;">目前沒有排隊中的疑問</li>';
  }

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8">'
    + '<meta name="viewport" content="width=device-width, initial-scale=1">'
    + '<title>生活疑問隨手記</title>'
    + '<style>'
    + '*{box-sizing:border-box;}'
    + 'body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;background:#f1f3f4;margin:0;padding:14px;color:#202124;font-size:16px;-webkit-text-size-adjust:100%;}'
    + '.container{max-width:600px;margin:0 auto;}'
    + '.header{background:#188038;color:#fff;padding:18px 20px;border-radius:14px;margin-bottom:14px;}'
    + '.header h1{margin:0;font-size:20px;line-height:1.4;}'
    + '.header .meta{font-size:14px;opacity:0.92;margin-top:6px;line-height:1.45;}'
    + '.section-box{background:#fff;border:1px solid #e0e0e0;border-radius:14px;padding:18px 16px;margin-bottom:14px;}'
    + '.section-title{font-size:15px;font-weight:bold;color:#137333;margin-bottom:10px;line-height:1.5;}'
    + '.input-field{width:100%;padding:12px 14px;border:1.5px solid #dadce0;border-radius:10px;font-size:16px;font-family:inherit;background:#fff;}'
    + '.btn-add{width:100%;padding:11px;background:#e6f4ea;color:#137333;border:1.5px dashed #81c995;border-radius:10px;font-size:15px;font-weight:bold;cursor:pointer;margin-top:4px;}'
    + '.btn-submit{width:100%;padding:16px;background:#188038;color:#fff;border:none;border-radius:12px;font-size:17px;font-weight:bold;cursor:pointer;margin-top:10px;}'
    + '.btn-submit:disabled{background:#9aa0a6;cursor:not-allowed;}'
    + '.fb-ok{background:#e6f4ea;color:#137333;padding:14px;border-radius:10px;margin-bottom:12px;font-size:15px;line-height:1.6;}'
    + '.queue-list{margin:8px 0 0 0;padding-left:20px;line-height:1.65;font-size:15px;color:#3c4043;}'
    + '</style></head><body>'
    + '<div class="container">'
    + '<div class="header">'
    + '<h1>💡 生活疑問隨手記</h1>'
    + '<div class="meta">隨時想到隨時丟進來；同原理的問題會在寄信時自動一併解答！</div>'
    + '</div>'
    + '<div class="section-box">'
    + '<div id="qaMsg" class="fb-ok" style="display:none;"></div>'
    + '<div id="qaWrap">'
    + '<input type="text" class="input-field qa-input" style="margin-bottom:8px;" placeholder="輸入想問的生活疑問（例如：除濕機要放哪裡？）">'
    + '</div>'
    + '<button type="button" class="btn-add" onclick="addQaInput()">＋ 再新增一個疑問</button>'
    + '<button type="button" id="qaBtn" class="btn-submit" onclick="submitQa()">加入待答疑問池</button>'
    + '</div>'
    + '<div class="section-box">'
    + '<div class="section-title">目前排隊中（<span id="qaCount">' + poolItems.length + '</span> 題）</div>'
    + '<ul id="qaList" class="queue-list">' + queueHtml + '</ul>'
    + '</div>'
    + '</div>'
    + '<script>'
    + 'var QA_TOKEN = ' + JSON.stringify(token) + ';'
    + 'function addQaInput() {'
    + '  var wrap = document.getElementById("qaWrap");'
    + '  var inp = document.createElement("input");'
    + '  inp.type = "text";'
    + '  inp.className = "input-field qa-input";'
    + '  inp.style.marginBottom = "8px";'
    + '  inp.placeholder = "再輸入一個想問的生活疑問...";'
    + '  wrap.appendChild(inp);'
    + '  inp.focus();'
    + '}'
    + 'function renderList(items, total) {'
    + '  document.getElementById("qaCount").textContent = String(total || 0);'
    + '  var ul = document.getElementById("qaList");'
    + '  ul.innerHTML = "";'
    + '  if (items && items.length > 0) {'
    + '    for (var i = 0; i < items.length; i++) {'
    + '      var li = document.createElement("li");'
    + '      li.textContent = items[i];'
    + '      ul.appendChild(li);'
    + '    }'
    + '  } else {'
    + '    var empty = document.createElement("li");'
    + '    empty.textContent = "目前沒有排隊中的疑問";'
    + '    ul.appendChild(empty);'
    + '  }'
    + '}'
    + 'function submitQa() {'
    + '  var btn = document.getElementById("qaBtn");'
    + '  var msg = document.getElementById("qaMsg");'
    + '  var inputs = document.getElementsByClassName("qa-input");'
    + '  var list = [];'
    + '  for (var i = 0; i < inputs.length; i++) {'
    + '    var v = inputs[i].value.trim();'
    + '    if (v) list.push(v);'
    + '  }'
    + '  if (list.length === 0) { alert("請至少輸入 1 個疑問喔！"); return; }'
    + '  btn.disabled = true;'
    + '  btn.textContent = "新增中...";'
    + '  google.script.run'
    + '    .withSuccessHandler(function(resp) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "加入待答疑問池";'
    + '      if (resp && resp.ok) {'
    + '        msg.style.display = "block";'
    + '        msg.textContent = resp.message;'
    + '        document.getElementById("qaWrap").innerHTML = "<input type=\\"text\\" class=\\"input-field qa-input\\" style=\\"margin-bottom:8px;\\" placeholder=\\"輸入想問的生活疑問（例如：除濕機要放哪裡？）\\">";'
    + '        renderList(resp.poolItems, resp.poolTotal);'
    + '      } else {'
    + '        alert((resp && resp.message) ? resp.message : "新增失敗");'
    + '      }'
    + '    })'
    + '    .withFailureHandler(function(err) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "加入待答疑問池";'
    + '      alert("連線發生錯誤：" + (err ? err.message : ""));'
    + '    })'
    + '    .submitLifeQuestionsOnly({ token: QA_TOKEN, lifeQuestions: list });'
    + '}'
    + '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle('生活疑問隨手記')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


function web_escapeHtml_(str) {
  if (typeof escapeHtml_ === 'function') {
    return escapeHtml_(str);
  }
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}