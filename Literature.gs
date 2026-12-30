/**
 * ==========================================
 * 每週文學賞析 ＋ 複習隨堂考模組 (Literature.gs)
 * ==========================================
 * 預設排程：
 * - 主體信件：週日 (0)
 * - 複習問答：週三 (3)、週五 (5) 各一封不同題型
 *   若未來想改成週一到週六每日一題，把 LIT_QUIZ_DAYS 改成 [1, 2, 3, 4, 5, 6] 即可
 */

var LIT_MAIN_DAYS = [0];
var LIT_QUIZ_DAYS = [3, 5];

var LIT_POOL_SHEET_NAME = '文學書單池';
var LIT_LOG_SHEET_NAME = '文學賞析紀錄';

var LIT_PROP_KEYS = {
  MASTERED_TITLES_JSON: 'LIT_MASTERED_TITLES_JSON',
  WEAK_TITLES_JSON: 'LIT_WEAK_TITLES_JSON'
};

/**
 * 立刻寄出第一封正式版【每週文學賞析】並寫入紀錄（不受星期幾限制，方便馬上開始累積書單）
 */
function sendFirstLiteratureNow() {
  runLiteratureDigest_(false, true);
}

/**
 * 測試函式 1：測試寄出【每週文學賞析】主體信件（不寫入紀錄）
 */
function testLiteratureDigest() {
  runLiteratureDigest_(true, true);
}

/**
 * 測試函式 2：測試寄出【文學複習隨堂考】（只從已讀紀錄出題，不改動答題狀態）
 */
function testLiteratureQuiz() {
  runLiteratureQuizDigest_(true);
}

/**
 * 正式執行：檢查是否為寄送日並執行主體信件
 */
function runLiteratureDigest_(isTest, forceRun) {
  var todayDay = new Date().getDay();
  if (!isTest && !forceRun && LIT_MAIN_DAYS.indexOf(todayDay) === -1) {
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cfg = (typeof loadBaseConfig_ === 'function') ? loadBaseConfig_(ss) : null;
  var freeApiKey = cfg ? (cfg.freeApiKey || cfg.apiKey) : lit_getApiKey_(ss);
  if (!freeApiKey) {
    throw new Error('找不到有效的免費 Gemini API Key，請於指令碼屬性設定 GEMINI_API_KEY_FREE');
  }
  var preferredModel = (cfg && cfg.preferredModel) ? cfg.preferredModel : 'auto';
  var tierMode = (cfg && cfg.tierMode) ? cfg.tierMode : 'AUTO';
  var paidApiKey = (cfg && cfg.paidApiKey) ? cfg.paidApiKey : '';
  var usePaidFallback = !!(cfg && cfg.usePaidFallback === true);
  var recipient = (cfg && cfg.email) ? cfg.email : Session.getActiveUser().getEmail();

  var poolSheet = lit_getOrCreatePoolSheet_(ss);
  var logSheet = lit_getOrCreateLogSheet_(ss);
  var todayStr = lit_formatDateStr_(new Date());

  if (!isTest && !forceRun && typeof isAlreadySentToday_ === 'function' && isAlreadySentToday_(logSheet, todayStr)) {
    Logger.log('每週文學賞析今日已寄送過，本日略過重複執行。');
    return;
  }

  var selectedCategory = lit_pickLeastUsedCategory_(poolSheet);
  var readTitles = lit_getReadTitles_(logSheet);

  var props = PropertiesService.getScriptProperties();
  var lastMainReply = null;
  try {
    var pendingRaw = props.getProperty('WEB_PENDING_LIT_MAIN_THOUGHT');
    if (pendingRaw) {
      var pendingObj = JSON.parse(pendingRaw);
      if (pendingObj && pendingObj.text) {
        lastMainReply = { text: String(pendingObj.text).trim() };
      }
    }
  } catch (e) {
    lastMainReply = null;
  }

  var prompt = lit_buildMainPrompt_(selectedCategory, readTitles, lastMainReply);
  var result = callGeminiWithAutoModel_(freeApiKey, preferredModel, prompt, {
    tierMode: tierMode,
    preferPro: false,
    enableSearch: false,
    paidApiKey: paidApiKey,
    usePaidFallback: usePaidFallback
  });
  var data = result ? result.digest : null;

  if (!data || !String(data.title || '').trim()) {
    throw new Error('文學賞析 JSON 格式異常（缺少標題欄位）');
  }

  var interactionUrl = '';
  if (!isTest) {
    var sessionId = web_createSession_('lit_main', {
      date: todayStr,
      title: data.title,
      domain: selectedCategory.name
    });
    interactionUrl = web_buildInteractionUrl_(sessionId);
  }

  var htmlBody = lit_buildMainEmailHtml_(data, lastMainReply, interactionUrl);
  var subjectPrefix = isTest ? '[測試] ' : '';
  var subject = subjectPrefix + '【每週文學賞析】' + data.title + '（' + (data.author || '經典作家') + '）';

  MailApp.sendEmail({
    to: recipient,
    subject: subject,
    htmlBody: htmlBody
  });

  if (!isTest) {
    props.deleteProperty('WEB_PENDING_LIT_MAIN_THOUGHT');
    lit_markCategoryUsed_(poolSheet, selectedCategory.rowIndex, data.title);
    lit_appendBookLog_(logSheet, selectedCategory.name, data);
  }
}

function runLiteratureQuizDigest_(isTest) {
  var todayDay = new Date().getDay();
  if (!isTest && LIT_QUIZ_DAYS.indexOf(todayDay) === -1) {
    return;
  }

  if (!isTest && lit_hasUnsubmittedSession_('lit_quiz')) {
    Logger.log('上一封文學隨堂考尚未作答，本日略過寄送。');
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cfg = (typeof loadBaseConfig_ === 'function') ? loadBaseConfig_(ss) : null;
  var freeApiKey = cfg ? (cfg.freeApiKey || cfg.apiKey) : lit_getApiKey_(ss);
  if (!freeApiKey) {
    throw new Error('找不到有效的免費 Gemini API Key，請於指令碼屬性設定 GEMINI_API_KEY_FREE');
  }
  var preferredModel = (cfg && cfg.preferredModel) ? cfg.preferredModel : 'auto';
  var tierMode = (cfg && cfg.tierMode) ? cfg.tierMode : 'AUTO';
  var paidApiKey = (cfg && cfg.paidApiKey) ? cfg.paidApiKey : '';
  var usePaidFallback = !!(cfg && cfg.usePaidFallback === true);
  var recipient = (cfg && cfg.email) ? cfg.email : Session.getActiveUser().getEmail();

  var logSheet = lit_getOrCreateLogSheet_(ss);
  var loggedBooks = lit_getAllLoggedBooks_(logSheet);

  if (loggedBooks.length === 0) {
    Logger.log('「文學賞析紀錄」尚無已讀作品，跳過本次隨堂考。');
    if (isTest) {
      MailApp.sendEmail({
        to: recipient,
        subject: '[測試] 【文學複習隨堂考】尚無已讀書目',
        htmlBody: '<div style="font-family: sans-serif; padding: 20px; line-height: 1.7;">目前試算表的「<strong>文學賞析紀錄</strong>」還是空的，為了避免考你沒讀過的作品，系統已自動跳過出題。<br><br>你可以先執行一次 <code>sendFirstLiteratureNow</code> 寄出第一篇正式賞析（寫入紀錄），之後再執行 <code>testLiteratureQuiz</code> 就會從你讀過的作品出題囉！</div>'
      });
    }
    return;
  }

  var props = PropertiesService.getScriptProperties();
  var weakTitles = lit_getJsonProp_(props, LIT_PROP_KEYS.WEAK_TITLES_JSON, []);
  var masteredTitles = lit_getJsonProp_(props, LIT_PROP_KEYS.MASTERED_TITLES_JSON, []);

  var targetBook = lit_pickQuizTargetBook_(loggedBooks, weakTitles, masteredTitles);
  var questionTypeObj = lit_pickQuestionType_(todayDay, targetBook);

  var prompt = lit_buildQuizPrompt_(targetBook, questionTypeObj, loggedBooks);
  var result = callGeminiWithAutoModel_(freeApiKey, preferredModel, prompt, {
    tierMode: tierMode,
    preferPro: true,
    enableSearch: false,
    paidApiKey: paidApiKey,
    usePaidFallback: usePaidFallback
  });
  var quizData = result ? result.digest : null;

  if (!quizData || !String(quizData.question || '').trim() || !String(quizData.answer || '').trim()) {
    throw new Error('文學隨堂考 JSON 格式異常（缺少題目或答案欄位）');
  }

  var todayStr = lit_formatDateStr_(new Date());
  var quizObj = {
    source_domain: targetBook.category || '',
    source_title: targetBook.title,
    question: quizData.question,
    options: [
      'A. ' + (quizData.optionA || ''),
      'B. ' + (quizData.optionB || ''),
      'C. ' + (quizData.optionC || ''),
      'D. 沒印象或不確定，請下次換個角度再幫我複習'
    ],
    correct_option: quizData.answer,
    explanation: quizData.explanation || ''
  };

  var interactionUrl = '';
  if (!isTest) {
    var sessionId = web_createSession_('lit_quiz', {
      date: todayStr,
      title: questionTypeObj.label,
      questionType: questionTypeObj.code,
      quiz: quizObj
    });
    interactionUrl = web_buildInteractionUrl_(sessionId);

    // 累加儲存該本書的隨堂考題庫至 N 欄（第 14 欄）
    if (targetBook.rowIndex >= 2) {
      var quizCell = logSheet.getRange(targetBook.rowIndex, 14);
      var prevQuizzes = [];
      try {
        prevQuizzes = JSON.parse(String(quizCell.getValue() || '[]'));
      } catch (e) {
        prevQuizzes = [];
      }
      prevQuizzes.push({
        date: todayStr,
        questionType: questionTypeObj.code,
        label: questionTypeObj.label,
        question: quizObj.question,
        options: quizObj.options,
        correct_option: quizObj.correct_option,
        explanation: quizObj.explanation
      });
      quizCell.setValue(JSON.stringify(prevQuizzes));
    }
  }

  var htmlBody = lit_buildQuizEmailHtml_(quizData, questionTypeObj, interactionUrl);
  var subjectPrefix = isTest ? '[測試] ' : '';
  var subject = subjectPrefix + '【文學複習隨堂考】' + questionTypeObj.label + '（' + todayStr + '）';

  MailApp.sendEmail({
    to: recipient,
    subject: subject,
    htmlBody: htmlBody
  });
}

function lit_hasUnsubmittedSession_(moduleOrPrefix) {
  var targetModule = String(moduleOrPrefix || 'lit_quiz')
    .replace(/^WEB_SESSION_/, '')
    .replace(/_$/, '');
  var legacyPrefix = 'WEB_SESSION_' + targetModule + '_';
  var cutoff = new Date().getTime() - (60 * 24 * 60 * 60 * 1000);

  // 優先檢查「互動場次紀錄」隱藏分頁
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    var sheetName = (typeof WEB_SESSION_SHEET_NAME !== 'undefined') ? WEB_SESSION_SHEET_NAME : '互動場次紀錄';
    var sessionSheet = ss.getSheetByName(sheetName);
    if (sessionSheet && sessionSheet.getLastRow() >= 2) {
      var rows = sessionSheet.getRange(2, 1, sessionSheet.getLastRow() - 1, 4).getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        var mod = String(rows[i][1] || '').trim();
        var createdAt = Number(rows[i][2]) || 0;
        var submitted = (rows[i][3] === true || String(rows[i][3]).toUpperCase() === 'TRUE');
        if (mod === targetModule && createdAt >= cutoff && !submitted) {
          return true;
        }
      }
    }
  }

  // 過渡期相容：若尚未執行搬移，仍檢查舊指令碼屬性
  var props = PropertiesService.getScriptProperties();
  var allProps = props.getProperties();
  for (var key in allProps) {
    if (key.indexOf(legacyPrefix) === 0) {
      try {
        var obj = JSON.parse(allProps[key]);
        if (obj && obj.submitted === false && (!obj.createdAt || Number(obj.createdAt) >= cutoff)) {
          return true;
        }
      } catch (e) {
        // 忽略異常資料
      }
    }
  }
  return false;
}


/**
 * ==========================================
 * 試算表初始化與讀寫工具
 * ==========================================
 */

function lit_getOrCreatePoolSheet_(ss) {
  var sheet = ss.getSheetByName(LIT_POOL_SHEET_NAME);
  if (sheet) {
    return sheet;
  }
  sheet = ss.insertSheet(LIT_POOL_SHEET_NAME);
  sheet.appendRow(['文學脈絡與領域', '選書方向與代表視角', '上次推薦日期', '累計推薦次數', '已推薦書目', '啟用']);

  var defaults = [
    ['俄國寫實與存在主義', '杜斯妥也夫斯基、托爾斯泰、契訶夫等對人性幽微、道德掙扎與社會階層的解剖', '', 0, '', true],
    ['英美反烏托邦與現代主義', '極權監控、消費異化、階級幻滅與科技倫理反思（如歐威爾、赫胥黎、費茲傑羅）', '', 0, '', true],
    ['拉丁美洲魔幻寫實', '家族史詩、殖民記憶、時間循環與荒誕政治寓言（如馬奎斯、波赫士）', '', 0, '', true],
    ['日本現當代與戰後文學', '疏離感、傳統與現代衝突、自我認同與細膩心理刻畫（如夏目漱石、太宰治、三島由紀夫）', '', 0, '', true],
    ['法國存在主義與社會批判', '自由意志、荒謬感、社會正義與資產階級偽善（如卡繆、雨果、福樓拜）', '', 0, '', true],
    ['德語哲理與成長小說', '精神覺醒、體制壓迫、人性的雙重性與自我追尋（如赫曼赫塞、卡夫卡、湯瑪斯曼）', '', 0, '', true],
    ['華文現當代經典', '鄉土變遷、家族倫理、歷史創傷與底層小人物命運（如魯迅、張愛玲、白先勇、余華）', '', 0, '', true],
    ['東歐／北歐荒誕與政治寓言', '極權下的日常幽默、記憶抹除、生命輕重與體制荒謬（如米蘭昆德拉、恰佩克）', '', 0, '', true],
    ['希臘悲劇與古典史詩', '命運與自由意志的對抗、權力傲慢與人性原罪（如索福克勒斯、荷馬）', '', 0, '', true],
    ['女性書寫與自我覺醒經典', '婚姻、經濟獨立、社會規訓與女性主體性（如維吉尼亞吳爾芙、珍奧斯汀、西蒙波娃）', '', 0, '', true]
  ];

  for (var i = 0; i < defaults.length; i++) {
    sheet.appendRow(defaults[i]);
  }
  sheet.setFrozenRows(1);
  return sheet;
}

function lit_getOrCreateLogSheet_(ss) {
  var sheet = ss.getSheetByName(LIT_LOG_SHEET_NAME);
  if (sheet) {
    if (!String(sheet.getRange(1, 13).getValue() || '').trim()) {
      sheet.getRange(1, 13).setValue('完整內容JSON');
    }
    if (!String(sheet.getRange(1, 14).getValue() || '').trim()) {
      sheet.getRange(1, 14).setValue('隨堂考題庫JSON');
    }
    return sheet;
  }
  sheet = ss.insertSheet(LIT_LOG_SHEET_NAME);
  sheet.appendRow([
    '日期',
    '書名',
    '作者／國籍／年代',
    '文學脈絡',
    '內容簡介',
    '作品精神',
    '經典金句與賞析',
    '類似作品對照',
    '當代世界觀察點',
    '熟練度狀態',
    '已出過題型',
    '錯題次數',
    '完整內容JSON',
    '隨堂考題庫JSON'
  ]);
  sheet.setFrozenRows(1);
  return sheet;
}

function lit_pickLeastUsedCategory_(poolSheet) {
  var lastRow = poolSheet.getLastRow();
  var candidates = [];
  if (lastRow >= 2) {
    var values = poolSheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var i = 0; i < values.length; i++) {
      var enabled = values[i][5];
      if (enabled === true || enabled === 'TRUE' || enabled === '') {
        candidates.push({
          rowIndex: i + 2,
          name: String(values[i][0] || ''),
          desc: String(values[i][1] || ''),
          count: Number(values[i][3] || 0)
        });
      }
    }
  }
  if (candidates.length === 0) {
    return { rowIndex: 2, name: '世界經典文學', desc: '跨越時代與文化的人性經典', count: 0 };
  }
  candidates.sort(function(a, b) { return a.count - b.count; });
  return candidates[0];
}

function lit_markCategoryUsed_(poolSheet, rowIndex, bookTitle) {
  var todayStr = lit_formatDateStr_(new Date());
  var countCell = poolSheet.getRange(rowIndex, 4);
  var prevCount = Number(countCell.getValue() || 0);
  var historyCell = poolSheet.getRange(rowIndex, 5);
  var prevHistory = String(historyCell.getValue() || '');
  var newHistory = prevHistory ? (prevHistory + '、' + bookTitle) : bookTitle;

  poolSheet.getRange(rowIndex, 3).setValue(todayStr);
  countCell.setValue(prevCount + 1);
  historyCell.setValue(newHistory);
}

function lit_getReadTitles_(logSheet) {
  var lastRow = logSheet.getLastRow();
  var titles = [];
  if (lastRow >= 2) {
    var values = logSheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (var i = 0; i < values.length; i++) {
      if (values[i][0]) {
        titles.push(String(values[i][0]));
      }
    }
  }
  return titles;
}

function lit_appendBookLog_(logSheet, categoryName, data) {
  var todayStr = lit_formatDateStr_(new Date());
  var authorMeta = data.author + '｜' + data.nationality + '｜' + data.era;
  var summaryText = (data.summaryBackground || '') + '\n' + (data.summarySituation || '') + '\n' + (data.summaryTurningPoint || '');
  var quoteText = '「' + (data.quote || '') + '」\n' + (data.quoteAnalysis || '');
  var similarText = '';
  if (data.similarWorks && data.similarWorks.length) {
    var parts = [];
    for (var i = 0; i < data.similarWorks.length; i++) {
      var sw = data.similarWorks[i];
      parts.push((i + 1) + '. ' + sw.title + '（' + sw.authorAndEra + '）：' + sw.comparison);
    }
    similarText = parts.join('\n');
  }

  var archiveJson = JSON.stringify({
    title: data.title || '',
    author: data.author || '',
    nationality: data.nationality || '',
    era: data.era || '',
    category: categoryName || '',
    summaryBackground: data.summaryBackground || '',
    summarySituation: data.summarySituation || '',
    summaryTurningPoint: data.summaryTurningPoint || '',
    spirit: data.spirit || '',
    quote: data.quote || '',
    quoteAnalysis: data.quoteAnalysis || '',
    similarWorks: data.similarWorks || [],
    modernObservation: data.modernObservation || ''
  });

  logSheet.appendRow([
    todayStr,
    data.title,
    authorMeta,
    categoryName,
    summaryText,
    data.spirit || '',
    quoteText,
    similarText,
    data.modernObservation || '',
    '待複習',
    '',
    0,
    archiveJson,
    '[]'
  ]);
}


function lit_getAllLoggedBooks_(logSheet) {
  var lastRow = logSheet.getLastRow();
  var books = [];
  if (lastRow < 2) {
    return books;
  }
  var values = logSheet.getRange(2, 1, lastRow - 1, 12).getValues();
  for (var i = 0; i < values.length; i++) {
    if (!values[i][1]) continue;
    books.push({
      rowIndex: i + 2,
      date: String(values[i][0] || ''),
      title: String(values[i][1] || ''),
      authorMeta: String(values[i][2] || ''),
      category: String(values[i][3] || ''),
      summary: String(values[i][4] || ''),
      spirit: String(values[i][5] || ''),
      quote: String(values[i][6] || ''),
      similar: String(values[i][7] || ''),
      modernObs: String(values[i][8] || ''),
      status: String(values[i][9] || '待複習'),
      usedTypes: String(values[i][10] || ''),
      wrongCount: Number(values[i][11] || 0)
    });
  }
  return books;
}

/**
 * ==========================================
 * 選書、選題與錯題再出題邏輯
 * ==========================================
 */

function lit_pickQuizTargetBook_(loggedBooks, weakTitles, masteredTitles) {
  for (var i = 0; i < loggedBooks.length; i++) {
    if (weakTitles.indexOf(loggedBooks[i].title) !== -1) {
      loggedBooks[i].isWeakRetry = true;
      return loggedBooks[i];
    }
  }
  var unmastered = [];
  for (var j = 0; j < loggedBooks.length; j++) {
    if (masteredTitles.indexOf(loggedBooks[j].title) === -1) {
      unmastered.push(loggedBooks[j]);
    }
  }
  if (unmastered.length > 0) {
    return unmastered[Math.floor(Math.random() * unmastered.length)];
  }
  return loggedBooks[Math.floor(Math.random() * loggedBooks.length)];
}

function lit_pickQuestionType_(todayDay, targetBook) {
  var types = [
    { code: 'A', label: '題型A｜簡介猜著作', desc: '顯示一段不出現書名與作者的故事處境與背景簡介，選出對應的著作（含書名、作者、國籍、年代）。' },
    { code: 'B', label: '題型B｜著作配精神', desc: '給出書名、作者、國籍與年代，反過來選出最準確描述其核心轉折與作品精神的選項。' },
    { code: 'C', label: '題型C｜類似著作對照', desc: '描述本作的核心命題或困境，選出最相近的類似經典著作及具體對照切入點。' },
    { code: 'D', label: '題型D｜當代現象連結', desc: '描述一個目前真實世界正在發生的社會、科技或制度現象，選出與之最呼應的經典著作與理由。' },
    { code: 'E', label: '題型E｜金句意象解讀', desc: '給出書中最具代表性的金句或意象片段，選出它出自哪本著作與背後的人性批判。' },
    { code: 'F', label: '題型F｜當代處境換位', desc: '假設這本書的主角活在當代職場或現代社會，選出最符合原著精神的推演或作者警訊。' }
  ];

  var defaultIdx = (todayDay >= 1 && todayDay <= 6) ? (todayDay - 1) : 0;
  var chosen = types[defaultIdx];

  if (targetBook && targetBook.usedTypes) {
    var usedList = targetBook.usedTypes.split(',');
    for (var k = 0; k < types.length; k++) {
      var candidate = types[(defaultIdx + k) % types.length];
      if (usedList.indexOf(candidate.code) === -1) {
        chosen = candidate;
        break;
      }
    }
  }
  return chosen;
}

function lit_updateBookMastery_(props, logSheet, bookTitle, questionType, isCorrect) {
  var mastered = lit_getJsonProp_(props, LIT_PROP_KEYS.MASTERED_TITLES_JSON, []);
  var weak = lit_getJsonProp_(props, LIT_PROP_KEYS.WEAK_TITLES_JSON, []);

  if (isCorrect) {
    if (mastered.indexOf(bookTitle) === -1) {
      mastered.push(bookTitle);
    }
    var weakIdx = weak.indexOf(bookTitle);
    if (weakIdx !== -1) {
      weak.splice(weakIdx, 1);
    }
  } else {
    if (weak.indexOf(bookTitle) === -1) {
      weak.push(bookTitle);
    }
    var mIdx = mastered.indexOf(bookTitle);
    if (mIdx !== -1) {
      mastered.splice(mIdx, 1);
    }
  }

  props.setProperty(LIT_PROP_KEYS.MASTERED_TITLES_JSON, JSON.stringify(mastered));
  props.setProperty(LIT_PROP_KEYS.WEAK_TITLES_JSON, JSON.stringify(weak));

  var lastRow = logSheet.getLastRow();
  if (lastRow >= 2 && bookTitle) {
    var titles = logSheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (var i = 0; i < titles.length; i++) {
      if (String(titles[i][0]) === bookTitle) {
        var rowIdx = i + 2;
        logSheet.getRange(rowIdx, 10).setValue(isCorrect ? '已掌握' : '不熟悉(將換角度重測)');
        var prevTypes = String(logSheet.getRange(rowIdx, 11).getValue() || '');
        var typeArr = prevTypes ? prevTypes.split(',') : [];
        if (typeArr.indexOf(questionType) === -1) {
          typeArr.push(questionType);
        }
        logSheet.getRange(rowIdx, 11).setValue(typeArr.join(','));
        if (!isCorrect) {
          var prevWrong = Number(logSheet.getRange(rowIdx, 12).getValue() || 0);
          logSheet.getRange(rowIdx, 12).setValue(prevWrong + 1);
        }
        break;
      }
    }
  }
}

/**
 * ==========================================
 * Gemini Prompt 建構
 * ==========================================
 */

function lit_buildMainPrompt_(category, readTitles, lastMainReply) {
  var readListText = readTitles.length > 0 ? readTitles.join('、') : '目前尚無紀錄';
  var replyInstruction = '';
  if (lastMainReply && lastMainReply.text) {
    replyInstruction = '\n\n【使用者對上一封文學賞析的回饋】\n「' + lastMainReply.text + '」\n請在 replyResponse 欄位用 80～120 字溫暖且有深度地回應他的想法，並延伸一個更細膩的文學或人性觀察。';
  }

  return '你是一位深諳世界文學史與當代社會觀察的文學導讀人。請使用繁體中文（台灣用語），從「' + category.name + '」（方向：' + category.desc + '）挑選一部經典文學作品。\n' +
    '【已推薦過的書名，請勿重複】：' + readListText + '\n\n' +
    '請嚴格遵守以下字數與結構要求，並以純 JSON 格式回傳（不要包含 Markdown 標籤）：\n' +
    '{\n' +
    '  "replyResponse": "若有使用者上一封回饋則填寫回應，否則填空字串",\n' +
    '  "title": "書名（繁體中文常見譯名）",\n' +
    '  "author": "作者姓名",\n' +
    '  "nationality": "作者國籍",\n' +
    '  "era": "創作或出版年代（例如：1866年／19世紀中期）",\n' +
    '  "summaryBackground": "【內容簡介第一段：時代背景，約110～140字】具體描寫當時的社會氛圍、歷史張力與場景感。",\n' +
    '  "summarySituation": "【內容簡介第二段：主角處境，約120～150字】描寫主角的性格、困境與內外壓力，要有畫面感。",\n' +
    '  "summaryTurningPoint": "【內容簡介第三段：核心轉折，約120～160字】描寫推動命運的關鍵事件與張力（三段合計務必落在350～450字之間）。",\n' +
    '  "spirit": "【作品精神，務必落在250～350字之間】深入拆解書中的人性矛盾、道德兩難與時代意義，不要流於表面讚美。",\n' +
    '  "quote": "書中最具代表性的一句經典金句或關鍵意象片段",\n' +
    '  "quoteAnalysis": "【金句賞析，約100～150字】解析這句話或意象在全書結構中的象徵意義與餘韻。",\n' +
    '  "similarWorks": [\n' +
    '    {"title": "類似作品1", "authorAndEra": "作者／國籍／年代", "comparison": "具體對照點與切入角度（約60～90字）"},\n' +
    '    {"title": "類似作品2", "authorAndEra": "作者／國籍／年代", "comparison": "具體對照點與切入角度（約60～90字）"},\n' +
    '    {"title": "類似作品3", "authorAndEra": "作者／國籍／年代", "comparison": "具體對照點與切入角度（約60～90字）"}\n' +
    '  ],\n' +
    '  "modernObservation": "【當代世界觀察點，約150～220字】舉出目前真實世界中（如AI勞動、演算法社會、地緣政治、住房與階級、網路輿論等）正在發生的具體類似故事或結構現象，指出為何這本經典在今天依然成立。"\n' +
    '}' + replyInstruction;
}

function lit_buildQuizPrompt_(targetBook, questionTypeObj, loggedBooks) {
  var bookContext = '【本次唯一指定考題標的（使用者已讀過的作品）】\n' +
    '書名：' + targetBook.title + '\n' +
    '作者／國籍／年代：' + targetBook.authorMeta + '\n' +
    '內容簡介：' + targetBook.summary + '\n' +
    '作品精神：' + targetBook.spirit + '\n' +
    '金句賞析：' + targetBook.quote + '\n' +
    '類似作品：' + targetBook.similar + '\n' +
    '當代觀察：' + targetBook.modernObs + '\n';

  if (targetBook.isWeakRetry) {
    bookContext += '\n【重要提醒】使用者上次對這本書答錯或不熟悉！這次請務必「換一種全新的描述方式或切入觀點」重新出題，不要照抄原本的簡介文字。\n';
  }

  var otherTitles = [];
  for (var i = 0; i < loggedBooks.length; i++) {
    if (loggedBooks[i].title !== targetBook.title) {
      otherTitles.push(loggedBooks[i].title + '（' + loggedBooks[i].authorMeta + '）');
    }
  }
  var distractorHint = otherTitles.length > 0
    ? ('誘答選項優先從其他已讀書單挑選：' + otherTitles.join('；') + '（若不足再補充其他經典名著作為誘答）。')
    : '請搭配另外兩部真實存在的經典名著作為誘答選項，但「正確答案」必須是上述的已讀作品《' + targetBook.title + '》！';

  return '你是一位擅長設計深度文學思辨題的導讀老師。請使用繁體中文（台灣用語），嚴格針對上述「已讀作品」出一道單選複習題，絕對不可把沒讀過的書當成正確答案。\n\n' +
    bookContext + '\n' +
    '【指定題型】' + questionTypeObj.label + '\n' +
    '【出題規則】' + questionTypeObj.desc + '\n' +
    distractorHint + '\n\n' +
    '請務必設計 A、B、C 三個具鑑別度的選項（D 固定留給使用者表示不熟，不要自己生成 D 選項），並隨機分配正確答案為 A、B 或 C。\n' +
    '請以純 JSON 格式回傳：\n' +
    '{\n' +
    '  "bookTitle": "' + targetBook.title + '",\n' +
    '  "question": "完整題目內容（若是題型A或題型E，題目中絕對不可洩漏書名或作者名）",\n' +
    '  "optionA": "選項 A 內容",\n' +
    '  "optionB": "選項 B 內容",\n' +
    '  "optionC": "選項 C 內容",\n' +
    '  "answer": "A 或 B 或 C",\n' +
    '  "explanation": "【解析，約120～180字】說明為什麼正確選項成立、其他選項錯在哪裡，並點出一個值得記住的文學洞察。"\n' +
    '}';
}

/**
 * ==========================================
 * HTML 信件排版
 * ==========================================
 */
function lit_buildMainEmailHtml_(data, lastMainReply, interactionUrl) {
  var html = '<div style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Noto Sans TC\', sans-serif; max-width: 680px; margin: 0 auto; color: #1f2937; line-height: 1.75; background-color: #f9fafb; padding: 20px;">';

  html += '<div style="background: linear-gradient(135deg, #312e81 0%, #4c1d95 100%); color: #ffffff; padding: 24px 28px; border-radius: 14px; margin-bottom: 20px;">';
  html += '<div style="font-size: 12px; letter-spacing: 1.5px; opacity: 0.85; margin-bottom: 6px;">WEEKLY LITERATURE DIGEST</div>';
  html += '<h1 style="margin: 0; font-size: 24px; font-weight: 700;">' + lit_escapeHtml_(data.title) + '</h1>';
  html += '<div style="margin-top: 8px; font-size: 14px; opacity: 0.92;">✍️ ' + lit_escapeHtml_(data.author) + ' ｜ 🌍 ' + lit_escapeHtml_(data.nationality) + ' ｜ 🕰️ ' + lit_escapeHtml_(data.era) + '</div>';
  html += '</div>';

  if (lastMainReply && lastMainReply.text && data.replyResponse) {
    html += '<div style="background-color: #fef3c7; border-left: 4px solid #d97706; padding: 16px 20px; border-radius: 8px; margin-bottom: 20px;">';
    html += '<div style="font-weight: 700; color: #92400e; margin-bottom: 6px;">💬 回應你上一封的心得</div>';
    html += '<div style="font-size: 14px; color: #78350f;">' + lit_escapeHtml_(data.replyResponse) + '</div>';
    html += '</div>';
  }

  html += '<div style="background: #ffffff; padding: 22px 24px; border-radius: 12px; border: 1px solid #e5e7eb; margin-bottom: 16px;">';
  html += '<h2 style="margin: 0 0 12px 0; font-size: 17px; color: #312e81;">📖 內容簡介與故事畫面</h2>';
  html += '<p style="margin: 0 0 12px 0;"><strong style="color: #4b5563;">【時代背景】</strong>' + lit_escapeHtml_(data.summaryBackground) + '</p>';
  html += '<p style="margin: 0 0 12px 0;"><strong style="color: #4b5563;">【主角處境】</strong>' + lit_escapeHtml_(data.summarySituation) + '</p>';
  html += '<p style="margin: 0;"><strong style="color: #4b5563;">【核心轉折】</strong>' + lit_escapeHtml_(data.summaryTurningPoint) + '</p>';
  html += '</div>';

  html += '<div style="background: #ffffff; padding: 22px 24px; border-radius: 12px; border: 1px solid #e5e7eb; margin-bottom: 16px;">';
  html += '<h2 style="margin: 0 0 12px 0; font-size: 17px; color: #312e81;">🧠 作品精神與人性矛盾</h2>';
  html += '<p style="margin: 0;">' + lit_escapeHtml_(data.spirit) + '</p>';
  html += '</div>';

  html += '<div style="background: #f5f3ff; padding: 22px 24px; border-radius: 12px; border-left: 4px solid #6d28d9; margin-bottom: 16px;">';
  html += '<h2 style="margin: 0 0 12px 0; font-size: 17px; color: #4c1d95;">✍️ 書中經典金句與賞析</h2>';
  html += '<blockquote style="margin: 0 0 12px 0; padding: 12px 16px; background: #ffffff; border-radius: 8px; font-style: italic; color: #1f2937; font-size: 15px;">「' + lit_escapeHtml_(data.quote) + '」</blockquote>';
  html += '<p style="margin: 0; font-size: 14px; color: #374151;">' + lit_escapeHtml_(data.quoteAnalysis) + '</p>';
  html += '</div>';

  html += '<div style="background: #ffffff; padding: 22px 24px; border-radius: 12px; border: 1px solid #e5e7eb; margin-bottom: 16px;">';
  html += '<h2 style="margin: 0 0 12px 0; font-size: 17px; color: #312e81;">📚 類似作品對照（3 部延伸座標）</h2>';
  if (data.similarWorks && data.similarWorks.length) {
    for (var i = 0; i < data.similarWorks.length; i++) {
      var sw = data.similarWorks[i];
      html += '<div style="padding: 12px 14px; background: #f9fafb; border-radius: 8px; margin-bottom: 10px;">';
      html += '<div style="font-weight: 700; color: #111827;">' + (i + 1) + '. 《' + lit_escapeHtml_(sw.title) + '》 <span style="font-weight: 400; font-size: 13px; color: #6b7280;">（' + lit_escapeHtml_(sw.authorAndEra) + '）</span></div>';
      html += '<div style="font-size: 14px; color: #374151; margin-top: 4px;">' + lit_escapeHtml_(sw.comparison) + '</div>';
      html += '</div>';
    }
  }
  html += '</div>';

  html += '<div style="background: #ecfdf5; padding: 22px 24px; border-radius: 12px; border-left: 4px solid #059669; margin-bottom: 16px;">';
  html += '<h2 style="margin: 0 0 12px 0; font-size: 17px; color: #065f46;">🌍 當代世界觀察點：類似的故事正在發生嗎？</h2>';
  html += '<p style="margin: 0; color: #064e3b;">' + lit_escapeHtml_(data.modernObservation) + '</p>';
  html += '</div>';

  if (interactionUrl) {
    html += '<div style="text-align: center; margin: 24px 0 8px 0;">';
    html += '<a href="' + lit_escapeHtml_(interactionUrl) + '" target="_blank" style="display: inline-block; background: #4c1d95; color: #ffffff; text-decoration: none; font-size: 15px; font-weight: bold; padding: 13px 26px; border-radius: 8px;">點此留下閱讀心得與筆記</a>';
    html += '<div style="font-size: 12px; color: #6b7280; margin-top: 8px;">接下來的週三、週五會寄出針對已讀書目的隨堂考！</div>';
    html += '</div>';
  } else {
    html += '<div style="text-align: center; font-size: 13px; color: #c5221f; padding-top: 8px;">（測試模式不產生互動網頁連結）</div>';
  }

  html += '</div>';
  return html;
}

function lit_buildQuizEmailHtml_(quizData, questionTypeObj, interactionUrl) {
  var html = '<div style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Roboto, \'Noto Sans TC\', sans-serif; max-width: 640px; margin: 0 auto; color: #1f2937; line-height: 1.75; background-color: #f9fafb; padding: 20px;">';

  html += '<div style="background: #ffffff; padding: 24px; border-radius: 14px; border: 1px solid #e5e7eb;">';
  html += '<div style="display: inline-block; background: #ede9fe; color: #5b21b6; font-size: 12px; font-weight: 700; padding: 4px 10px; border-radius: 999px; margin-bottom: 12px;">' + lit_escapeHtml_(questionTypeObj.label) + '</div>';
  html += '<h2 style="margin: 0 0 16px 0; font-size: 18px; color: #111827;">' + lit_escapeHtml_(quizData.question) + '</h2>';

  var opts = [
    { key: 'A', text: quizData.optionA },
    { key: 'B', text: quizData.optionB },
    { key: 'C', text: quizData.optionC },
    { key: 'D', text: '沒印象或不確定，請下次換個角度再幫我複習' }
  ];

  for (var i = 0; i < opts.length; i++) {
    html += '<div style="padding: 12px 14px; background: #f9fafb; border: 1px solid #e5e7eb; border-radius: 8px; margin-bottom: 10px; font-size: 15px;">';
    html += '<strong style="color: #4c1d95;">' + opts[i].key + '.</strong> ' + lit_escapeHtml_(opts[i].text);
    html += '</div>';
  }

  if (interactionUrl) {
    html += '<div style="margin-top: 20px; text-align: center;">';
    html += '<a href="' + lit_escapeHtml_(interactionUrl) + '" target="_blank" style="display: inline-block; background: #5b21b6; color: #ffffff; text-decoration: none; font-size: 15px; font-weight: bold; padding: 13px 26px; border-radius: 8px;">前往隨堂考作答網頁</a>';
    html += '<div style="font-size: 12px; color: #6b7280; margin-top: 8px;">點選選項送出後即可立即看解答與解析！</div>';
    html += '</div>';
  } else {
    html += '<div style="margin-top: 16px; font-size: 13px; color: #c5221f; text-align: center;">（測試模式不產生互動網頁連結）</div>';
  }

  html += '</div></div>';
  return html;
}

/**
 * ==========================================
 * 內部共用：Gemini API、信件讀取、回覆解析
 * ==========================================
 */

function lit_getApiKey_(ss) {
  var props = PropertiesService.getScriptProperties();
  var freeKey = String(props.getProperty('GEMINI_API_KEY_FREE') || '').trim();
  if (freeKey) return freeKey;
  var legacyKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  if (legacyKey) return legacyKey;
  var settingSheet = ss.getSheetByName('設定');
  if (settingSheet) {
    var sheetKey = String(settingSheet.getRange('B2').getValue() || '').trim();
    if (sheetKey && sheetKey.indexOf('請在這裡貼上') === -1 && sheetKey.indexOf('已改存') === -1 && sheetKey.indexOf('建議改存') === -1) {
      return sheetKey;
    }
  }
  return '';
}


function lit_getJsonProp_(props, key, defaultVal) {
  var val = props.getProperty(key);
  if (!val) return defaultVal;
  try {
    return JSON.parse(val);
  } catch (e) {
    return defaultVal;
  }
}

function lit_formatDateStr_(dateObj) {
  return Utilities.formatDate(dateObj, 'Asia/Taipei', 'yyyy-MM-dd');
}

function lit_escapeHtml_(str) {
  if (typeof escapeHtml_ === 'function') {
    return escapeHtml_(str);
  }
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}