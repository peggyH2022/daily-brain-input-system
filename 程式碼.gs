/**
 * @OnlyCurrentDoc
 */

const IS_TEST = false;

function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userEmail = Session.getActiveUser().getEmail();

  let configSheet = ss.getSheetByName('設定');
  if (!configSheet) {
    configSheet = ss.insertSheet('設定');
    configSheet.getRange('A1:B8').setValues([
      ['項目', '設定值（請修改這一欄）'],
      ['Gemini API Key', '建議改存於專案設定的指令碼屬性 GEMINI_API_KEY'],
      ['收件 Email', userEmail],
      ['AI 模型', 'auto'],
      ['每日則數', 1],
      ['每則字數上限', 220],
      ['信件主旨前綴', '【每日腦力輸入】'],
      ['執行模式 (TIER_MODE)', 'FREE']
    ]);
    configSheet.setColumnWidth(1, 180);
    configSheet.setColumnWidth(2, 380);
    configSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#e8f0fe');
  } else {
    ensureTierModeConfigRow_(configSheet, 'AUTO');
  }

  let domainSheet = ss.getSheetByName('領域池');
  if (!domainSheet) {
    domainSheet = ss.insertSheet('領域池');
    domainSheet.getRange('A1:E11').setValues([
      ['領域名稱', '領域方向說明', '最近使用日期', '已出現次數', '啟用'],
      ['行為心理學', '決策偏誤、習慣養成、認知錯覺', '', 0, true],
      ['經濟與賽局', '誘因機制、機會成本、系統動力', '', 0, true],
      ['生物演化與神經', '演化適應、大腦機制、睡眠與壓力', '', 0, true],
      ['物理與複雜系統', '熵增、臨界點、冪次法則', '', 0, true],
      ['歷史與文明', '歷史轉折、制度演變、技術擴散', '', 0, true],
      ['哲學與邏輯', '思辨謬誤、認識論、倫理兩難', '', 0, true],
      ['設計與人因', '人因工程、空間心理、資訊設計', '', 0, true],
      ['語言與文化', '語源學、跨文化思維、隱喻力量', '', 0, true],
      ['策略與管理', '第二序效應、資源配置、組織行為', '', 0, true],
      ['統計與機率', '貝氏思維、倖存者偏差、回歸均值', '', 0, true]
    ]);
    domainSheet.setColumnWidth(1, 150);
    domainSheet.setColumnWidth(2, 280);
    domainSheet.getRange('A1:E1').setFontWeight('bold').setBackground('#e8f0fe');
  }

  let logSheet = ss.getSheetByName('歷史與想法');
  if (!logSheet) {
    logSheet = ss.insertSheet('歷史與想法');
    logSheet.getRange('A1:M1').setValues([
      ['日期', '當日領域', '推播標題', '你的回信想法', 'AI 調整方向', '狀態', '主線ID', '演化層級', '上一個節點', '待選分支清單', '路線模式', '演化狀態', '完整內容JSON']
    ]);
    logSheet.getRange('A1:M1').setFontWeight('bold').setBackground('#e8f0fe');
  }

  upgradeToEvolutionTree();
  getOrCreateLifeLogSheet_(ss);
  getOrCreatePolicyPoolSheet_(ss);
  getOrCreatePolicyLogSheet_(ss);
  if (typeof lit_getOrCreatePoolSheet_ === 'function') {
    lit_getOrCreatePoolSheet_(ss);
  }
  if (typeof lit_getOrCreateLogSheet_ === 'function') {
    lit_getOrCreateLogSheet_(ss);
  }
  if (typeof web_getOrCreateSessionSheet_ === 'function') {
    web_getOrCreateSessionSheet_(ss);
  }

  const defaultSheet = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

/**
 * 一鍵升級試算表：保留所有舊資料，自動補上演化樹追蹤欄位與「概念演化圖」分頁
 */
function upgradeToEvolutionTree() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName('歷史與想法');
  if (logSheet) {
    const headers = [
      ['日期', '當日領域', '推播標題', '你的回信想法', 'AI 調整方向', '狀態', '主線ID', '演化層級', '上一個節點', '待選分支清單', '路線模式', '演化狀態', '完整內容JSON']
    ];
    logSheet.getRange('A1:M1').setValues(headers);
    logSheet.getRange('A1:M1').setFontWeight('bold').setBackground('#e8f0fe');
    logSheet.setColumnWidth(7, 110);
    logSheet.setColumnWidth(8, 85);
    logSheet.setColumnWidth(9, 200);
    logSheet.setColumnWidth(10, 340);
    logSheet.setColumnWidth(11, 110);
    logSheet.setColumnWidth(12, 100);
    logSheet.setColumnWidth(13, 180);
  }

  getOrCreateEvolutionMapSheet_(ss);
}

function getOrCreateEvolutionMapSheet_(ss) {
  let mapSheet = ss.getSheetByName('概念演化圖');
  if (!mapSheet) {
    mapSheet = ss.insertSheet('概念演化圖');
    mapSheet.getRange('A1:G1').setValues([
      ['主線ID', '起始日期', '最後更新', '涉及領域', '演化路徑（節點脈絡）', '樹狀狀態', '概念演化圖連結（點擊看圖）']
    ]);
    mapSheet.setColumnWidth(1, 110);
    mapSheet.setColumnWidth(2, 105);
    mapSheet.setColumnWidth(3, 105);
    mapSheet.setColumnWidth(4, 180);
    mapSheet.setColumnWidth(5, 420);
    mapSheet.setColumnWidth(6, 100);
    mapSheet.setColumnWidth(7, 260);
    mapSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#f3e8fd');
  }
  return mapSheet;
}

function getOrCreateLifeLogSheet_(ss) {
  let lifeSheet = ss.getSheetByName('生活原理紀錄');
  if (!lifeSheet) {
    lifeSheet = ss.insertSheet('生活原理紀錄');
    lifeSheet.getRange('A1:G1').setValues([
      ['日期', '類型與領域', '推播標題', '你的回信', 'AI 調整方向', '狀態', '完整內容JSON']
    ]);
    lifeSheet.setColumnWidth(1, 110);
    lifeSheet.setColumnWidth(2, 200);
    lifeSheet.setColumnWidth(3, 300);
    lifeSheet.setColumnWidth(4, 320);
    lifeSheet.setColumnWidth(5, 240);
    lifeSheet.setColumnWidth(6, 90);
    lifeSheet.setColumnWidth(7, 180);
    lifeSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#fef7e0');
  } else if (!String(lifeSheet.getRange(1, 7).getValue() || '').trim()) {
    lifeSheet.getRange(1, 7).setValue('完整內容JSON').setFontWeight('bold').setBackground('#fef7e0');
    lifeSheet.setColumnWidth(7, 180);
  }
  return lifeSheet;
}

function getOrCreatePolicyPoolSheet_(ss) {
  let poolSheet = ss.getSheetByName('政策議題池');
  if (!poolSheet) {
    poolSheet = ss.insertSheet('政策議題池');
    poolSheet.getRange('A1:E13').setValues([
      ['議題主軸', '常見政策與名詞方向', '最近使用日期', '已出現次數', '啟用'],
      ['能源與電網轉型', '儲能系統、電網韌性、碳捕捉 CCS、新舊核能、綠能併網', '', 0, true],
      ['居住與都市更新', '社會住宅、容積獎勵、租屋補貼、公辦都更、空屋稅', '', 0, true],
      ['交通與都市規劃', '行人路權、軌道建設、通勤補貼、擁擠費、停車管理', '', 0, true],
      ['健保與長照制度', '健保總額制、DRG給付、長照財源、醫療人力、分級醫療', '', 0, true],
      ['勞工與退休年金', '勞保基金改革、個人退休帳戶、基本工資、彈性工時', '', 0, true],
      ['稅制與物價補貼', '普發現金 vs. 排富補貼、電價凍漲、貨物稅、資本利得稅', '', 0, true],
      ['少子化與教育資源', '公托 vs. 育兒津貼、高教退場、技職教育、產學落差', '', 0, true],
      ['碳費與產業轉型', '碳費與碳權交易、歐盟CBAM碳關稅、淨零轉型、產業補貼', '', 0, true],
      ['數位治理與AI監管', 'AI法規沙盒、個資保護、數位身分證、打詐法制、平台課稅', '', 0, true],
      ['金融與主權經濟', '主權基金、匯率與央行獨立性、房貸管制、通膨預期管理', '', 0, true],
      ['農業與糧食安全', '糧食自給率、農地種電、農業保險、產銷調節與冷鏈', '', 0, true],
      ['水資源與防災韌性', '再生水與海淡廠、管線漏水、都市海綿滯洪、民生備援', '', 0, true]
    ]);
    poolSheet.setColumnWidth(1, 160);
    poolSheet.setColumnWidth(2, 340);
    poolSheet.getRange('A1:E1').setFontWeight('bold').setBackground('#e6f4ea');
  }
  return poolSheet;
}

function getOrCreatePolicyLogSheet_(ss) {
  let policySheet = ss.getSheetByName('政策拆解紀錄');
  if (!policySheet) {
    policySheet = ss.insertSheet('政策拆解紀錄');
    policySheet.getRange('A1:H1').setValues([
      ['日期', '議題主軸', '推播標題', '你的回信', 'AI 調整方向', '狀態', '期數狀態', '完整內容JSON']
    ]);
    policySheet.setColumnWidth(1, 110);
    policySheet.setColumnWidth(2, 200);
    policySheet.setColumnWidth(3, 300);
    policySheet.setColumnWidth(4, 320);
    policySheet.setColumnWidth(5, 240);
    policySheet.setColumnWidth(6, 90);
    policySheet.setColumnWidth(7, 120);
    policySheet.setColumnWidth(8, 180);
    policySheet.getRange('A1:H1').setFontWeight('bold').setBackground('#e6f4ea');
  } else {
    if (!String(policySheet.getRange(1, 7).getValue() || '').trim()) {
      policySheet.getRange(1, 7).setValue('期數狀態').setFontWeight('bold').setBackground('#e6f4ea');
      policySheet.setColumnWidth(7, 120);
    }
    if (!String(policySheet.getRange(1, 8).getValue() || '').trim()) {
      policySheet.getRange(1, 8).setValue('完整內容JSON').setFontWeight('bold').setBackground('#e6f4ea');
      policySheet.setColumnWidth(8, 180);
    }
  }
  return policySheet;
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('🧠 每日腦力輸入')
      .addItem('切換模式：AUTO（優先 Pro，自動退回免費）', 'setTierAuto')
      .addItem('切換模式：FREE（純免費 Flash 模式）', 'setTierFree')
      .addItem('切換模式：PRO（強制付費＋聯網查證）', 'setTierPro')
      .addSeparator()
      .addItem('匯出知識歸檔 JSON（寄至信箱）', 'exportArchiveJson')
      .addItem('匯出 NotebookLM 友善摘要（.md 寄至信箱）', 'exportNotebookLmMarkdown')
      .addSeparator()
      .addItem('搬移舊場次至隱藏分頁（清理指令碼屬性）', 'migrateWebSessionsToSheet')
      .addItem('初始化／補齊所有分頁表頭', 'setupSystem')
      .addToUi();
  } catch (e) {
    console.log('略過建立試算表選單：' + e.message);
  }
}

function normalizeTierMode_(rawMode) {
  const m = String(rawMode || '').trim().toUpperCase();
  if (m === 'FREE' || m === 'PRO' || m === 'AUTO') {
    return m;
  }
  return 'AUTO';
}

function ensureTierModeConfigRow_(configSheet, defaultMode) {
  if (!configSheet) return -1;
  const lastRow = configSheet.getLastRow();
  if (lastRow >= 2) {
    const keys = configSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      const k = String(keys[i][0] || '').trim();
      if (k === '執行模式 (TIER_MODE)' || k === 'TIER_MODE') {
        return i + 2;
      }
    }
  }
  const newRow = Math.max(2, lastRow + 1);
  configSheet.getRange(newRow, 1, 1, 2).setValues([['執行模式 (TIER_MODE)', normalizeTierMode_(defaultMode)]]);
  return newRow;
}

function setTierMode_(targetMode) {
  const mode = normalizeTierMode_(targetMode);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('TIER_MODE', mode);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    const configSheet = ss.getSheetByName('設定');
    if (configSheet) {
      const rowIdx = ensureTierModeConfigRow_(configSheet, mode);
      if (rowIdx >= 2) {
        configSheet.getRange(rowIdx, 2).setValue(mode);
      }
    }
  }

  try {
    const cache = CacheService.getScriptCache();
    cache.remove('GEMINI_MODELS_CACHE_V1');
    cache.remove('GEMINI_MODELS_CACHE_V1_FREE');
    cache.remove('GEMINI_MODELS_CACHE_V1_PAID');
  } catch (e) {
    // 忽略快取清理異常
  }

  const msg = '已切換執行模式為：' + mode;
  console.log(msg);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(msg, '每日腦力輸入系統', 5);
  } catch (e) {
    // 非試算表 UI 執行時略過 toast
  }
  return mode;
}

function setTierAuto() {
  return setTierMode_('AUTO');
}

function setTierFree() {
  return setTierMode_('FREE');
}

function setTierPro() {
  return setTierMode_('PRO');
}

function triggerKnowledgeDigest() {
  const dayOfWeek = new Date().getDay();
  if (dayOfWeek >= 1 && dayOfWeek <= 5) {
    runWithAutoRetry_(function() {
      runKnowledgeDigest_(IS_TEST);
    }, 'retryKnowledgeDigest');
  }
}

function triggerLifeDigest() {
  const dayOfWeek = new Date().getDay();
  if (dayOfWeek >= 1 && dayOfWeek <= 5) {
    runWithAutoRetry_(function() {
      runLifeDigest_(IS_TEST);
    }, 'retryLifeDigest');
  }
}

function triggerPolicyDigest() {
  const dayOfWeek = new Date().getDay();
  if (dayOfWeek === 2 || dayOfWeek === 4 || dayOfWeek === 6 || dayOfWeek === 0) {
    runWithAutoRetry_(function() {
      runPolicyDigest_(IS_TEST);
    }, 'retryPolicyDigest');
  }
}


function triggerLiteratureDigest() {
  runWithAutoRetry_(function() {
    runLiteratureDigest_(false);
    runLiteratureQuizDigest_(false);
  }, 'retryLiteratureDigest');
}



function testDailyDigest() {
  runKnowledgeDigest_(true);
}

function testLifeDigest() {
  runLifeDigest_(true);
}

function testPolicyDigest() {
  runPolicyDigest_(true);
}

function isPlaceholderApiKey_(val) {
  const s = String(val || '').trim();
  if (!s) return true;
  return (
    s.indexOf('請在這裡貼上') !== -1 ||
    s.indexOf('已改存') !== -1 ||
    s.indexOf('建議改存') !== -1
  );
}

function parseBoolFlag_(val) {
  if (val === true) return true;
  return String(val || '').trim().toLowerCase() === 'true';
}

function loadBaseConfig_(ss) {
  const configSheet = ss.getSheetByName('設定');
  if (!configSheet) {
    throw new Error('找不到「設定」分頁，請先執行一次 setupSystem');
  }
  const lastRow = Math.max(7, configSheet.getLastRow());
  const configValues = configSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const config = {};
  for (let i = 0; i < configValues.length; i++) {
    const key = String(configValues[i][0] || '').trim();
    if (key) {
      config[key] = configValues[i][1];
    }
  }

  const props = PropertiesService.getScriptProperties();
  // 優先讀取 GEMINI_API_KEY_FREE，並向後相容舊鍵 GEMINI_API_KEY（實務上刪除舊鍵亦可獨立運作）
  const freePropKey = String(props.getProperty('GEMINI_API_KEY_FREE') || '').trim();
  const legacyPropKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  const rawSheetKey = String(config['Gemini API Key'] || '').trim();
  const sheetKey = isPlaceholderApiKey_(rawSheetKey) ? '' : rawSheetKey;
  const freeApiKey = freePropKey || legacyPropKey || sheetKey;

  if (isPlaceholderApiKey_(freeApiKey)) {
    throw new Error('找不到有效的免費 Gemini API Key，請於「專案設定 → 指令碼屬性」新增 GEMINI_API_KEY_FREE');
  }

  const rawPaidKey = String(props.getProperty('GEMINI_API_KEY_PAID') || '').trim();
  const paidApiKey = isPlaceholderApiKey_(rawPaidKey) ? '' : rawPaidKey;

  const propFallback = props.getProperty('USE_PAID_FALLBACK');
  const sheetFallback = config['啟用付費備援 (USE_PAID_FALLBACK)'] !== undefined
    ? config['啟用付費備援 (USE_PAID_FALLBACK)']
    : config['USE_PAID_FALLBACK'];
  const usePaidFallback = (propFallback !== null && propFallback !== undefined && String(propFallback).trim() !== '')
    ? parseBoolFlag_(propFallback)
    : parseBoolFlag_(sheetFallback);

  const propTier = String(props.getProperty('TIER_MODE') || '').trim();
  const sheetTier = String(config['執行模式 (TIER_MODE)'] || config['TIER_MODE'] || '').trim();
  const tierMode = normalizeTierMode_(propTier || sheetTier || 'AUTO');
  const emailVal = String(config['收件 Email'] || '').trim() || Session.getActiveUser().getEmail();

  return {
    apiKey: freeApiKey,
    freeApiKey: freeApiKey,
    paidApiKey: paidApiKey,
    usePaidFallback: usePaidFallback,
    email: emailVal,
    preferredModel: String(config['AI 模型'] || 'auto').trim(),
    wordLimit: Number(config['每則字數上限']) || 220,
    subjectPrefix: String(config['信件主旨前綴'] || '【每日腦力輸入】').trim(),
    tierMode: tierMode
  };
}

// ====================================================
// 信件一：【每日腦力輸入・知識演化樹】（週一～五・單則深挖）
// ====================================================
function isLastRowUnanswered_(sheet, statusCol) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const statusVal = String(sheet.getRange(lastRow, statusCol).getValue() || '').trim();
  return (statusVal === '');
}

function runKnowledgeDigest_(isTest) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const domainSheet = ss.getSheetByName('領域池');
  const logSheet = ss.getSheetByName('歷史與想法');
  if (!domainSheet || !logSheet) {
    throw new Error('找不到「領域池」或「歷史與想法」分頁');
  }
  if (!isTest && isLastRowUnanswered_(logSheet, 6)) {
    console.log('知識演化樹上一封尚未作答，本日略過寄送。');
    return;
  }
  const mapSheet = getOrCreateEvolutionMapSheet_(ss);

  const props = PropertiesService.getScriptProperties();

  let masteredTitles = [];
  try {
    masteredTitles = JSON.parse(props.getProperty('MASTERED_TITLES_JSON') || '[]');
  } catch (e) {
    masteredTitles = [];
  }

  let reinforceTarget = null;
  try {
    const rRaw = props.getProperty('WEB_REINFORCE_KNOWLEDGE_JSON');
    if (rRaw) reinforceTarget = JSON.parse(rRaw);
  } catch (e) {
    reinforceTarget = null;
  }

  let userChoice = 0;
  let forceNewTopic = false;
  let latestSavedThought = '';
  try {
    const kRaw = props.getProperty('WEB_PENDING_KNOWLEDGE_JSON');
    if (kRaw) {
      const kObj = JSON.parse(kRaw);
      userChoice = Number(kObj.choice || 0);
      forceNewTopic = (kObj.forceNewTopic === true);
      latestSavedThought = String(kObj.thought || '').trim();
    }
  } catch (e) {
    userChoice = 0;
  }

  const logLastRow = logSheet.getLastRow();
  let prevState = null;
  if (logLastRow >= 2) {
    const lastRowVals = logSheet.getRange(logLastRow, 1, 1, 12).getValues()[0];
    const prevTreeId = String(lastRowVals[6] || '').trim();
    if (prevTreeId) {
      let prevOptions = [];
      try {
        prevOptions = JSON.parse(String(lastRowVals[9] || '[]'));
      } catch (e) {
        prevOptions = [];
      }
      prevState = {
        rowIndex: logLastRow,
        date: String(lastRowVals[0] || ''),
        domain: String(lastRowVals[1] || ''),
        title: String(lastRowVals[2] || ''),
        treeId: prevTreeId,
        depth: Number(lastRowVals[7]) || 1,
        parentNode: String(lastRowVals[8] || ''),
        options: prevOptions,
        branchMode: String(lastRowVals[10] || 'EXTEND'),
        treeStatus: String(lastRowVals[11] || '進行中')
      };
    }
  }

  let accumulatedThoughts = [];
  try {
    accumulatedThoughts = JSON.parse(props.getProperty('ACCUMULATED_THOUGHTS_JSON') || '[]');
  } catch (e) {
    accumulatedThoughts = [];
  }

  const domainRows = domainSheet.getDataRange().getValues();
  const activeDomains = [];
  for (let i = 1; i < domainRows.length; i++) {
    if (domainRows[i][4] === true) {
      const dName = String(domainRows[i][0]);
      const dCount = Number(domainRows[i][3]) || 0;
      const dLastUsed = domainRows[i][2] ? new Date(domainRows[i][2]).getTime() : 0;
      const isWeakReinforce = (
        reinforceTarget &&
        reinforceTarget.domain &&
        (dName === reinforceTarget.domain ||
         reinforceTarget.domain.indexOf(dName) !== -1)
      );

      activeDomains.push({
        rowIndex: i + 1,
        name: dName,
        desc: String(domainRows[i][1]),
        lastUsed: dLastUsed,
        count: dCount,
        isWeak: isWeakReinforce
      });
    }
  }
  if (activeDomains.length === 0) {
    throw new Error('領域池中沒有任何已啟用的領域');
  }

  activeDomains.sort(function(a, b) {
    if (a.isWeak && !b.isWeak) return -1;
    if (!a.isWeak && b.isWeak) return 1;
    if (a.count !== b.count) return a.count - b.count;
    return a.lastUsed - b.lastUsed;
  });

  const lowFamiliarityDomains = [];
  for (let i = 0; i < activeDomains.length && i < 3; i++) {
    lowFamiliarityDomains.push(activeDomains[i]);
  }

  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const treePlan = determineTreePlan_(
    prevState,
    userChoice,
    forceNewTopic,
    lowFamiliarityDomains,
    todayStr
  );

  // 收集本主線先前已讀的各層標題（供結案濃縮關鍵詞用）
  const treeHistoryTitles = [];
  if (logLastRow >= 2 && treePlan.actionType === 'CONTINUE_BRANCH') {
    const allHist = logSheet.getRange(2, 1, logLastRow - 1, 8).getValues();
    for (let h = 0; h < allHist.length; h++) {
      if (String(allHist[h][6] || '').trim() === treePlan.treeId) {
        const hTitle = String(allHist[h][2] || '').trim();
        if (hTitle) {
          treeHistoryTitles.push('L' + (Number(allHist[h][7]) || (treeHistoryTitles.length + 1)) + ' ' + hTitle);
        }
      }
    }
  }

  const useThoughtsForRandomStart = (
    treePlan.actionType === 'START_FRESH' &&
    accumulatedThoughts.length > 0
  );
  const thoughtsForPrompt = useThoughtsForRandomStart ? accumulatedThoughts : [];

  const quizHistory = pickPastQuizTarget_(logSheet, masteredTitles, 1);

  const prompt = buildEvolutionKnowledgePrompt_(
    treePlan,
    lowFamiliarityDomains,
    thoughtsForPrompt,
    quizHistory.recentTitles,
    quizHistory.quizTarget,
    reinforceTarget,
    treeHistoryTitles
  );

  const result = callGeminiWithAutoModel_(cfg.freeApiKey, cfg.preferredModel, prompt, {
    tierMode: cfg.tierMode,
    preferPro: true,
    enableSearch: false,
    paidApiKey: cfg.paidApiKey,
    usePaidFallback: cfg.usePaidFallback
  });
  const digest = result.digest;
  const usedModel = result.usedModel;

  appendOptionD_(digest);

  const treeChartInfo = buildAndSaveTreeMap_(
    ss,
    logSheet,
    mapSheet,
    treePlan,
    digest,
    todayStr,
    isTest
  );

  const it = digest.item;
  let interactionUrl = '';
  if (!isTest) {
    const sessionId = web_createSession_('knowledge', {
      date: todayStr,
      title: it.title,
      domain: it.domain,
      treeId: treePlan.treeId,
      nextMode: digest.next_mode || 'EXTEND',
      nextOptions: digest.next_options || [],
      quiz: (digest.quiz && digest.quiz.question) ? digest.quiz : null
    });
    interactionUrl = web_buildInteractionUrl_(sessionId);
  }

  const htmlBody = buildEvolutionEmailHtml_(
    todayStr,
    digest,
    treePlan,
    treeChartInfo,
    latestSavedThought,
    accumulatedThoughts.length,
    usedModel,
    isTest,
    interactionUrl
  );

  let plainBody = (isTest ? '【測試模式：不建立網頁場次、不寫入試算表】\n\n' : '')
    + '【主線：' + treePlan.treeId + '｜第 ' + treePlan.nextDepth + ' 層｜' + it.domain + '】\n'
    + it.title + '\n\n'
    + '■ 時代背景與年代：' + it.era + '\n'
    + '■ 起因與問題意識：' + it.cause + '\n'
    + '■ 實驗／推演過程：' + it.process + '\n'
    + '■ 關鍵結果與突破：' + it.result + '\n'
    + '■ 承上啟下與當代啟示：' + it.takeaway + '\n\n';

  if (treeChartInfo.isCompleted) {
    plainBody += '🎉 解鎖成就：' + treeChartInfo.treeEmblem + '《' + treeChartInfo.treeName + '》演化樹！\n'
      + '核心脈絡：' + treeChartInfo.coreConcepts.join(' → ') + '\n\n';
  }

  if (digest.next_options && digest.next_options.length > 0) {
    const optHeader = (digest.next_mode === 'NEW_ORIGINS')
      ? '【本脈絡已收束・請選 1 個跨領域現象，明天從起源開始深挖（或選 4 隨機探索）】'
      : '【下一步演化分支・請選 1 個方向，明天繼續往下深挖】';
    plainBody += optHeader + '\n';
    for (let i = 0; i < digest.next_options.length; i++) {
      const opt = digest.next_options[i];
      plainBody += opt.id + '. [' + opt.domain + '] ' + opt.title + ' — ' + opt.teaser + '\n';
    }
  }

  plainBody += interactionUrl
    ? ('\n\n前往今日專屬作答與互動網頁：' + interactionUrl)
    : '\n\n（測試模式不產生互動網頁連結）';

  MailApp.sendEmail({
    to: cfg.email,
    subject: (isTest ? '[測試] ' : '') + cfg.subjectPrefix + ' ' + todayStr + '｜' + it.title,
    body: plainBody,
    htmlBody: htmlBody
  });

  if (!isTest) {
    props.deleteProperty('WEB_PENDING_KNOWLEDGE_JSON');
    props.deleteProperty('WEB_REINFORCE_KNOWLEDGE_JSON');

    if (useThoughtsForRandomStart && digest.used_thought_indices && digest.used_thought_indices.length > 0) {
      const usedMap = {};
      for (let u = 0; u < digest.used_thought_indices.length; u++) {
        usedMap[Number(digest.used_thought_indices[u])] = true;
      }
      const remainingThoughts = [];
      for (let k = 0; k < accumulatedThoughts.length; k++) {
        if (!usedMap[k]) {
          remainingThoughts.push(accumulatedThoughts[k]);
        }
      }
      if (remainingThoughts.length > 0) {
        props.setProperty('ACCUMULATED_THOUGHTS_JSON', JSON.stringify(remainingThoughts));
      } else {
        props.deleteProperty('ACCUMULATED_THOUGHTS_JSON');
      }
    }

    for (let i = 0; i < activeDomains.length; i++) {
      if (activeDomains[i].name === it.domain || it.domain.indexOf(activeDomains[i].name) !== -1) {
        domainSheet.getRange(activeDomains[i].rowIndex, 3).setValue(todayStr);
        domainSheet.getRange(activeDomains[i].rowIndex, 4).setValue(activeDomains[i].count + 1);
        break;
      }
    }

    const nextStatus = (digest.next_mode === 'NEW_ORIGINS') ? '已結案（待選新起點）' : '連載中';
    const archiveJson = JSON.stringify({
      item: digest.item || null,
      quiz: digest.quiz || null,
      tree_name: treeChartInfo.isCompleted ? treeChartInfo.treeName : '',
      tree_emblem: treeChartInfo.isCompleted ? treeChartInfo.treeEmblem : '',
      core_concepts: treeChartInfo.isCompleted ? treeChartInfo.coreConcepts : []
    });
    logSheet.appendRow([
      todayStr,
      it.domain,
      it.title,
      '',
      (digest.adjustment_note || '') + ' [' + usedModel + ']',
      '',
      treePlan.treeId,
      treePlan.nextDepth,
      treePlan.parentNodeTitle,
      JSON.stringify(digest.next_options || []),
      digest.next_mode || 'EXTEND',
      nextStatus,
      archiveJson
    ]);

  }
}



function determineTreePlan_(prevState, userChoice, forceNewTopic, lowFamiliarityDomains, todayStr) {
  const newTreeId = 'TREE-' + todayStr.replace(/-/g, '');
  const isForceOrRandom = forceNewTopic || (userChoice === 4);

  if (!prevState || isForceOrRandom) {
    const startDomain = lowFamiliarityDomains[0];
    return {
      actionType: 'START_FRESH',
      treeId: newTreeId,
      nextDepth: 1,
      parentNodeTitle: '（全新起點）',
      selectedOption: null,
      targetDomain: startDomain.name + '（' + startDomain.desc + '）',
      maxDepthReached: false
    };
  }

  let pickedOpt = null;
  if (prevState.options && prevState.options.length > 0) {
    const idx = (userChoice >= 1 && userChoice <= prevState.options.length) ? (userChoice - 1) : 0;
    pickedOpt = prevState.options[idx];
  }

  if (prevState.branchMode === 'NEW_ORIGINS' || prevState.treeStatus.indexOf('已結案') !== -1) {
    const chosenDomain = pickedOpt ? pickedOpt.domain : lowFamiliarityDomains[0].name;
    return {
      actionType: 'ORIGIN_FROM_RESULT',
      treeId: newTreeId,
      nextDepth: 1,
      parentNodeTitle: '（全新起點）',
      selectedOption: pickedOpt,
      targetDomain: chosenDomain,
      maxDepthReached: false
    };
  }

  const nextDepth = prevState.depth + 1;
  const maxDepthReached = (nextDepth >= 5);

  return {
    actionType: 'CONTINUE_BRANCH',
    treeId: prevState.treeId,
    nextDepth: nextDepth,
    parentNodeTitle: prevState.title,
    selectedOption: pickedOpt,
    targetDomain: pickedOpt ? pickedOpt.domain : prevState.domain,
    maxDepthReached: maxDepthReached
  };
}

function buildAndSaveTreeMap_(ss, logSheet, mapSheet, treePlan, digest, todayStr, isTest) {
  const it = digest.item;
  const nodes = [];
  let startDate = todayStr;
  const domainSet = [];

  const lastRow = logSheet.getLastRow();
  if (lastRow >= 2 && treePlan.actionType === 'CONTINUE_BRANCH') {
    const rows = logSheet.getRange(2, 1, lastRow - 1, 12).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][6]).trim() === treePlan.treeId) {
        if (nodes.length === 0 && rows[i][0]) startDate = String(rows[i][0]);
        const dName = String(rows[i][1] || '').trim();
        const tName = String(rows[i][2] || '').trim();
        if (dName && domainSet.indexOf(dName) === -1) domainSet.push(dName);
        if (tName) nodes.push({ depth: Number(rows[i][7]) || (nodes.length + 1), domain: dName, title: tName });
      }
    }
  }

  if (it.domain && domainSet.indexOf(it.domain) === -1) domainSet.push(it.domain);
  nodes.push({ depth: treePlan.nextDepth, domain: it.domain, title: it.title });

  // 優先使用 AI 濃縮的核心關鍵詞（如「耗散結構」「1/10 法則」），否則自動取簡短標題
  const coreConcepts = [];
  if (digest.core_concepts && digest.core_concepts.length > 0) {
    for (let c = 0; c < digest.core_concepts.length; c++) {
      const term = String(digest.core_concepts[c] || '').trim();
      if (term) coreConcepts.push(term);
    }
  }
  if (coreConcepts.length === 0) {
    for (let n = 0; n < nodes.length; n++) {
      const shortT = String(nodes[n].title || '').split(/[：:｜|（(]/)[0].trim();
      coreConcepts.push(shortT.length > 10 ? shortT.slice(0, 10) : shortT);
    }
  }

  const themeHeader = '%%{init: {\'theme\': \'base\', \'themeVariables\': {\'primaryColor\': \'#f3e8fd\', \'primaryTextColor\': \'#4a148c\', \'primaryBorderColor\': \'#9334e6\', \'lineColor\': \'#7627bb\', \'secondaryColor\': \'#e8f0fe\', \'fontSize\': \'15px\'}}}%%';
  const mermaidSrc = sanitizeMermaidSource_(digest.concept_mermaid, themeHeader, coreConcepts);
  let encoded = Utilities.base64EncodeWebSafe(Utilities.newBlob(mermaidSrc).getBytes());
  let chartImageUrl = 'https://mermaid.ink/img/' + encoded;

  if (chartImageUrl.length > 2200) {
    const safeFallbackSrc = buildFallbackMermaid_(themeHeader, coreConcepts);
    encoded = Utilities.base64EncodeWebSafe(Utilities.newBlob(safeFallbackSrc).getBytes());
    chartImageUrl = 'https://mermaid.ink/img/' + encoded;
  }
  const isCompleted = (digest.next_mode === 'NEW_ORIGINS');
  const rawTreeName = String(digest.tree_name || '').trim();
  const treeName = rawTreeName || (coreConcepts[coreConcepts.length - 1] || it.title);
  const treeEmblem = String(digest.tree_emblem || '').trim() || '🏆';
  const statusLabel = isCompleted ? ('已結案：' + treeEmblem + ' ' + treeName) : ('連載中（第 ' + nodes.length + ' 層）');
  const concisePathText = coreConcepts.join(' → ');

  if (!isTest) {
    const mapLastRow = mapSheet.getLastRow();
    let targetRow = -1;
    if (mapLastRow >= 2) {
      const ids = mapSheet.getRange(2, 1, mapLastRow - 1, 1).getValues();
      for (let r = 0; r < ids.length; r++) {
        if (String(ids[r][0]).trim() === treePlan.treeId) {
          targetRow = r + 2;
          break;
        }
      }
    }
    const rowData = [treePlan.treeId, startDate, todayStr, domainSet.join(' → '), concisePathText, statusLabel, chartImageUrl];
    if (targetRow !== -1) {
      mapSheet.getRange(targetRow, 1, 1, 7).setValues([rowData]);
    } else {
      mapSheet.appendRow(rowData);
    }
  }

  return {
    nodeCount: nodes.length,
    pathText: concisePathText,
    coreConcepts: coreConcepts,
    chartImageUrl: chartImageUrl,
    isCompleted: isCompleted,
    treeName: treeName,
    treeEmblem: treeEmblem
  };
}

function cleanMermaidLabel_(text) {
  let s = String(text || '')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/["'\x60()\[\]{}<>;|\\]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) s = '核心節點';
  if (s.length > 16) s = s.slice(0, 16);
  return s;
}

function buildFallbackMermaid_(themeHeader, coreConcepts) {
  const mLines = [themeHeader, 'flowchart LR'];
  const list = (coreConcepts && coreConcepts.length > 0) ? coreConcepts : ['核心概念'];
  const maxNodes = Math.min(list.length, 6);
  for (let i = 0; i < maxNodes; i++) {
    const cleanTerm = cleanMermaidLabel_(list[i]);
    mLines.push('  N' + (i + 1) + '(["' + cleanTerm + '"])');
    if (i > 0) mLines.push('  N' + i + ' --> N' + (i + 1));
  }
  return mLines.join('\n');
}

function sanitizeMermaidSource_(rawMermaid, themeHeader, coreConcepts) {
  const raw = String(rawMermaid || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/^\x60{3}(?:mermaid)?\s*/i, '')
    .replace(/\x60{3}\s*$/, '')
    .trim();

  if (!raw) {
    return buildFallbackMermaid_(themeHeader, coreConcepts);
  }

  const rawLines = raw.split('\n');
  const cleanLines = [];
  let headerLine = '';
  let edgeCount = 0;

  for (let i = 0; i < rawLines.length; i++) {
    const line = String(rawLines[i] || '').trim();
    if (!line || line.indexOf('%%') === 0) continue;

    if (!headerLine) {
      const hm = line.match(/^(graph|flowchart)\s+(TD|TB|LR|RL)\b/i);
      if (!hm) {
        return buildFallbackMermaid_(themeHeader, coreConcepts);
      }
      headerLine = 'flowchart ' + hm[2].toUpperCase();
      continue;
    }

    if (/\b(click|href|call|script)\b/i.test(line) || /https?:\/\//i.test(line)) {
      continue;
    }

    let safeLine = line.replace(/;+\s*$/g, '').replace(/\x60/g, '').trim();
    safeLine = safeLine.replace(/\(\[\s*"?([^"\]]+?)"?\s*\]\)/g, function(m, label) {
      return '(["' + cleanMermaidLabel_(label) + '"])';
    });
    safeLine = safeLine.replace(/\[\s*"?([^"\]]+?)"?\s*\]/g, function(m, label) {
      return '(["' + cleanMermaidLabel_(label) + '"])';
    });
    safeLine = safeLine.replace(/\|([^|]+)\|/g, function(m, edgeLabel) {
      return '|' + cleanMermaidLabel_(edgeLabel) + '|';
    });

    if (safeLine.indexOf('-->') !== -1 || safeLine.indexOf('---') !== -1 ||
        safeLine.indexOf('-.->') !== -1 || safeLine.indexOf('==>') !== -1) {
      edgeCount++;
    }

    if (safeLine && cleanLines.length < 18) {
      cleanLines.push('  ' + safeLine);
    }
  }

  if (!headerLine || cleanLines.length < 2 || edgeCount < 1) {
    return buildFallbackMermaid_(themeHeader, coreConcepts);
  }

  return themeHeader + '\n' + headerLine + '\n' + cleanLines.join('\n');
}

// ====================================================
// 信件二：【每日生活原理】（週一～五）
// ====================================================
function isValidLifeQaItem_(qa) {
  return !!(qa && String(qa.title || '').trim() && String(qa.core || '').trim());
}

function normalizeLifeDigest_(digest) {
  const rawItems = (digest && digest.items && digest.items.length) ? digest.items : [];
  const cleanItems = [];
  let qaCandidate = (digest && digest.qa_item) ? digest.qa_item : null;

  for (let i = 0; i < rawItems.length; i++) {
    const it = rawItems[i];
    if (!it) continue;
    const tagStr = String(it.tag || '').trim();
    const isQaCard = (tagStr === '生活答疑' || tagStr.indexOf('答疑') !== -1);
    if (isQaCard) {
      if (!isValidLifeQaItem_(qaCandidate) && isValidLifeQaItem_(it)) {
        qaCandidate = it;
      }
      continue;
    }
    cleanItems.push(it);
  }

  const hasValidQa = isValidLifeQaItem_(qaCandidate);
  if (digest) {
    digest.items = cleanItems;
    digest.qa_item = hasValidQa ? qaCandidate : null;
  }

  return {
    items: cleanItems,
    qaItem: hasValidQa ? qaCandidate : null,
    hasValidQa: hasValidQa
  };
}

function runLifeDigest_(isTest) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const lifeSheet = getOrCreateLifeLogSheet_(ss);
  if (!isTest && isLastRowUnanswered_(lifeSheet, 6)) {
    console.log('每日生活原理上一封尚未作答，本日略過寄送。');
    return;
  }
  const lifeSubjectPrefix = '【每日生活原理】';

  const props = PropertiesService.getScriptProperties();

  let masteredTitles = [];
  try {
    masteredTitles = JSON.parse(props.getProperty('LIFE_MASTERED_TITLES_JSON') || '[]');
  } catch (e) {
    masteredTitles = [];
  }

  let reinforceTarget = null;
  try {
    const rRaw = props.getProperty('WEB_REINFORCE_LIFE_JSON');
    if (rRaw) reinforceTarget = JSON.parse(rRaw);
  } catch (e) {
    reinforceTarget = null;
  }

  let questionPool = [];
  try {
    questionPool = JSON.parse(props.getProperty('LIFE_QUESTION_POOL_JSON') || '[]');
  } catch (e) {
    questionPool = [];
  }
  const legacyThought = String(props.getProperty('WEB_PENDING_LIFE_THOUGHT') || '').trim();
  if (legacyThought && questionPool.indexOf(legacyThought) === -1) {
    questionPool.push(legacyThought);
  }

  let pickedIdx = -1;
  let pickedQuestion = '';
  if (questionPool.length > 0) {
    pickedIdx = Math.floor(Math.random() * questionPool.length);
    pickedQuestion = String(questionPool[pickedIdx] || '').trim();
  }

  const quizHistory = pickPastQuizTarget_(lifeSheet, masteredTitles, 3);
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const prompt = buildLifePrompt_(
    cfg.wordLimit,
    quizHistory.recentTitles,
    quizHistory.quizTarget,
    reinforceTarget,
    questionPool,
    pickedIdx
  );

  const result = callGeminiWithAutoModel_(cfg.freeApiKey, cfg.preferredModel, prompt, {
    tierMode: cfg.tierMode,
    preferPro: (pickedIdx !== -1),
    enableSearch: true,
    paidApiKey: cfg.paidApiKey,
    usePaidFallback: cfg.usePaidFallback
  });
  const digest = result.digest;
  const usedModel = result.usedModel;

  appendOptionD_(digest);

  const normalizedLife = normalizeLifeDigest_(digest);
  const hasValidQa = normalizedLife.hasValidQa;

  const plainLines = [];
  const usedDomainsList = [];
  const titlesList = [];

  for (let i = 0; i < normalizedLife.items.length; i++) {
    const it = normalizedLife.items[i];
    let itemPlain = (i + 1) + '. [' + it.tag + '] ' + it.title + '\n原理：' + it.core + '\n踩雷：' + it.example;
    if (it.action) itemPlain += '\n該怎麼做：' + it.action;
    itemPlain += '\n口訣：' + it.question;
    plainLines.push(itemPlain);
    usedDomainsList.push(it.domain);
    titlesList.push(it.title);
  }

  const answeredMap = {};
  const answeredQuestions = [];
  if (pickedIdx !== -1 && hasValidQa) {
    answeredMap[pickedIdx] = true;
    const rawQa = normalizedLife.qaItem;
    if (rawQa && rawQa.answered_indices && rawQa.answered_indices.length > 0) {
      for (let a = 0; a < rawQa.answered_indices.length; a++) {
        const idxNum = Number(rawQa.answered_indices[a]);
        if (!isNaN(idxNum) && idxNum >= 0 && idxNum < questionPool.length) {
          answeredMap[idxNum] = true;
        }
      }
    }
    for (let q = 0; q < questionPool.length; q++) {
      if (answeredMap[q]) {
        answeredQuestions.push(questionPool[q]);
      }
    }
  } else if (pickedIdx !== -1 && !hasValidQa) {
    console.log('本日有抽出生活疑問，但 AI 未回傳有效 qa_item，保留疑問池內容留待下次排程再答。');
  }

  let normalizedQa = null;
  if (hasValidQa) {
    const qa = normalizedLife.qaItem;
    const qaLabel = answeredQuestions.length > 1
      ? answeredQuestions.join(' ／ ')
      : (answeredQuestions.length === 1 ? answeredQuestions[0] : (String(qa.question_text || '').trim() || pickedQuestion));

    const recordedQuestions = [];
    for (let aq = 0; aq < answeredQuestions.length; aq++) {
      recordedQuestions.push(answeredQuestions[aq]);
    }
    if (recordedQuestions.length === 0 && qaLabel) {
      recordedQuestions.push(qaLabel);
    }

    normalizedQa = {
      tag: String(qa.tag || '').trim() || '生活答疑',
      domain: String(qa.domain || '').trim() || '生活答疑',
      title: String(qa.title || '').trim(),
      question_text: qaLabel,
      answered_questions: recordedQuestions,
      core: String(qa.core || '').trim(),
      action: String(qa.action || '').trim(),
      question: String(qa.question || '').trim()
    };
    digest.qa_item = normalizedQa;

    let qaPlain = '[生活答疑] ' + normalizedQa.question_text + '\n'
      + normalizedQa.title + '\n原理：' + normalizedQa.core;
    if (normalizedQa.action) qaPlain += '\n該怎麼做：' + normalizedQa.action;
    if (normalizedQa.question) qaPlain += '\n口訣：' + normalizedQa.question;
    plainLines.push(qaPlain);
    usedDomainsList.push(normalizedQa.domain);
    titlesList.push(normalizedQa.title);
  }

  let interactionUrl = '';
  if (!isTest) {
    const sessionId = web_createSession_('life', {
      date: todayStr,
      title: titlesList.join(' | '),
      domain: usedDomainsList.join(' / '),
      quiz: (digest.quiz && digest.quiz.question) ? digest.quiz : null
    });
    interactionUrl = web_buildInteractionUrl_(sessionId);
  }

  const remainingPool = [];
  for (let r = 0; r < questionPool.length; r++) {
    if (!answeredMap[r]) {
      remainingPool.push(questionPool[r]);
    }
  }

  const htmlBody = buildLifeEmailHtml_(
    todayStr,
    digest,
    answeredQuestions,
    remainingPool.length,
    usedModel,
    isTest,
    interactionUrl
  );

  let quizPlain = '';
  if (digest.quiz && digest.quiz.question) {
    quizPlain = '\n\n【生活應用複習測驗】\n' + digest.quiz.question + '\n' + (digest.quiz.options || []).join('\n');
  }

  const linkPlain = interactionUrl
    ? ('\n\n前往今日生活測驗與答疑提問網頁：' + interactionUrl)
    : '\n\n（測試模式不產生互動網頁連結）';

  const plainBody = (isTest ? '【測試模式：不建立網頁場次、不寫入試算表】\n\n' : '')
    + plainLines.join('\n\n')
    + quizPlain
    + linkPlain;

  MailApp.sendEmail({
    to: cfg.email,
    subject: (isTest ? '[測試] ' : '') + lifeSubjectPrefix + ' ' + todayStr,
    body: plainBody,
    htmlBody: htmlBody
  });

  if (!isTest) {
    if (legacyThought) {
      props.deleteProperty('WEB_PENDING_LIFE_THOUGHT');
    }
    if (pickedIdx !== -1 && hasValidQa) {
      if (remainingPool.length > 0) {
        props.setProperty('LIFE_QUESTION_POOL_JSON', JSON.stringify(remainingPool));
      } else {
        props.deleteProperty('LIFE_QUESTION_POOL_JSON');
      }
    } else if (legacyThought && questionPool.length > 0) {
      props.setProperty('LIFE_QUESTION_POOL_JSON', JSON.stringify(questionPool));
    }
    props.deleteProperty('WEB_REINFORCE_LIFE_JSON');

    const archiveObj = {
      items: normalizedLife.items
    };
    if (hasValidQa && normalizedQa) {
      archiveObj.qa_item = normalizedQa;
    }
    const archiveJson = JSON.stringify(archiveObj);
    lifeSheet.appendRow([
      todayStr,
      usedDomainsList.join(' / '),
      titlesList.join(' | '),
      '',
      (digest.adjustment_note || '') + ' [' + usedModel + ']',
      '',
      archiveJson
    ]);

  }
}

function runPolicyDigest_(isTest) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const policyPoolSheet = getOrCreatePolicyPoolSheet_(ss);
  const policySheet = getOrCreatePolicyLogSheet_(ss);
  if (!isTest && isLastRowUnanswered_(policySheet, 6)) {
    console.log('政策演進脈絡上一封尚未作答，本日略過寄送。');
    return;
  }
  const policySubjectPrefix = '【政策演進脈絡】';

  const props = PropertiesService.getScriptProperties();

  let masteredTitles = [];
  try {
    masteredTitles = JSON.parse(props.getProperty('POLICY_MASTERED_TITLES_JSON') || '[]');
  } catch (e) {
    masteredTitles = [];
  }

  let reinforceTarget = null;
  try {
    const rRaw = props.getProperty('WEB_REINFORCE_POLICY_JSON');
    if (rRaw) reinforceTarget = JSON.parse(rRaw);
  } catch (e) {
    reinforceTarget = null;
  }

  let policyAction = 'continue';
  let hasExplicitPolicyAction = false;
  let userThought = '';
  try {
    const pRaw = props.getProperty('WEB_PENDING_POLICY_JSON');
    if (pRaw) {
      const pObj = JSON.parse(pRaw);
      if (pObj.policyAction === 'continue' || pObj.policyAction === 'switch') {
        policyAction = String(pObj.policyAction).trim();
        hasExplicitPolicyAction = true;
      }
      userThought = String(pObj.thought || '').trim();
    }
  } catch (e) {
    policyAction = 'continue';
    hasExplicitPolicyAction = false;
  }

  let prevSeries = null;
  try {
    const sRaw = props.getProperty('POLICY_SERIES_STATE_JSON');
    if (sRaw) prevSeries = JSON.parse(sRaw);
  } catch (e) {
    prevSeries = null;
  }

  const poolRows = policyPoolSheet.getDataRange().getValues();
  const activeTopics = [];
  let reinforceTopicObj = null;

  for (let i = 1; i < poolRows.length; i++) {
    if (poolRows[i][4] === true) {
      const tObj = {
        rowIndex: i + 1,
        name: String(poolRows[i][0]),
        desc: String(poolRows[i][1]),
        lastUsed: poolRows[i][2] ? new Date(poolRows[i][2]).getTime() : 0,
        count: Number(poolRows[i][3]) || 0
      };
      if (
        reinforceTarget &&
        reinforceTarget.domain &&
        (tObj.name === reinforceTarget.domain ||
         reinforceTarget.domain.indexOf(tObj.name) !== -1)
      ) {
        reinforceTopicObj = tObj;
      } else {
        activeTopics.push(tObj);
      }
    }
  }
  activeTopics.sort(function(a, b) { return a.lastUsed - b.lastUsed; });

  const prevStage = prevSeries ? (Number(prevSeries.stage) || 1) : 0;
  const reachedSeriesLimit = (prevStage >= 3);
  const allowContinueByStage = !reachedSeriesLimit || (hasExplicitPolicyAction && policyAction === 'continue');

  const canContinueSeries = (
    prevSeries &&
    prevSeries.topicName &&
    policyAction !== 'switch' &&
    !userThought &&
    prevSeries.prevNewProblem &&
    allowContinueByStage
  );

  let pickedPolicyTopic = null;
  let seriesStage = 1;
  let seriesPlan = null;

  if (canContinueSeries) {
    seriesStage = prevStage + 1;
    pickedPolicyTopic = {
      rowIndex: Number(prevSeries.topicRowIndex) || 0,
      name: String(prevSeries.topicName),
      desc: String(prevSeries.topicDesc || ''),
      count: 0
    };
    seriesPlan = {
      isContinuation: true,
      stage: seriesStage,
      prevTitle: String(prevSeries.prevTitle || ''),
      prevNewProblem: String(prevSeries.prevNewProblem || ''),
      prevProposal: String(prevSeries.prevProposal || '')
    };
  } else {
    pickedPolicyTopic = reinforceTopicObj || (activeTopics.length > 0 ? activeTopics[0] : null);
    if (!pickedPolicyTopic) {
      throw new Error('政策議題池中沒有任何已啟用的議題主軸');
    }
    seriesStage = 1;
    seriesPlan = {
      isContinuation: false,
      stage: 1,
      prevTitle: '',
      prevNewProblem: '',
      prevProposal: ''
    };
  }

  const quizHistory = pickPastQuizTarget_(policySheet, masteredTitles, 1);
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const prompt = buildPolicyPrompt_(
    cfg.wordLimit,
    pickedPolicyTopic,
    seriesPlan,
    quizHistory.recentTitles,
    quizHistory.quizTarget,
    reinforceTarget,
    userThought
  );

  const result = callGeminiWithAutoModel_(cfg.freeApiKey, cfg.preferredModel, prompt, {
    tierMode: cfg.tierMode,
    preferPro: false,
    enableSearch: true,
    paidApiKey: cfg.paidApiKey,
    usePaidFallback: cfg.usePaidFallback
  });
  const digest = result.digest;
  const usedModel = result.usedModel;

  appendOptionD_(digest);

  const it = digest.item || (digest.items && digest.items[0]) || {};
  const seriesCompleted = (seriesStage >= 3);

  let interactionUrl = '';
  if (!isTest) {
    const sessionId = web_createSession_('policy', {
      date: todayStr,
      title: it.title || pickedPolicyTopic.name,
      domain: pickedPolicyTopic.name,
      seriesStage: seriesStage,
      seriesCompleted: seriesCompleted,
      quiz: (digest.quiz && digest.quiz.question) ? digest.quiz : null
    });
    interactionUrl = web_buildInteractionUrl_(sessionId);
  }

  const htmlBody = buildPolicyEmailHtml_(
    todayStr,
    digest,
    pickedPolicyTopic,
    seriesPlan,
    seriesCompleted,
    usedModel,
    isTest,
    interactionUrl
  );

  let plainBody = (isTest ? '【測試模式：不建立網頁場次、不寫入試算表】\n\n' : '')
    + '【' + pickedPolicyTopic.name + '｜第 ' + seriesStage + ' 期】' + (it.title || '') + '\n\n'
    + '① 年代背景：' + (it.era || '') + '\n'
    + '② 說明問題：' + (it.problem || '') + '\n'
    + '③ 採用方式：' + (it.approach || '') + '\n'
    + '④ 解決情況／未解情況：' + (it.outcome || '') + '\n'
    + '⑤ 新的問題：' + (it.next_problem || '') + '\n'
    + '→ 新的解法提案：' + (it.next_proposal || '') + '\n';

  plainBody += interactionUrl
    ? ('\n前往今日思辨測驗與下期節奏選擇網頁：' + interactionUrl)
    : '\n（測試模式不產生互動網頁連結）';

  MailApp.sendEmail({
    to: cfg.email,
    subject: (isTest ? '[測試] ' : '') + policySubjectPrefix + ' ' + todayStr + '｜' + (it.title || pickedPolicyTopic.name),
    body: plainBody,
    htmlBody: htmlBody
  });

  if (!isTest) {
    props.deleteProperty('WEB_PENDING_POLICY_JSON');
    props.deleteProperty('WEB_REINFORCE_POLICY_JSON');

    props.setProperty('POLICY_SERIES_STATE_JSON', JSON.stringify({
      topicName: pickedPolicyTopic.name,
      topicDesc: pickedPolicyTopic.desc || '',
      topicRowIndex: pickedPolicyTopic.rowIndex || 0,
      stage: seriesStage,
      prevTitle: String(it.title || ''),
      prevNewProblem: String(it.next_problem || ''),
      prevProposal: String(it.next_proposal || '')
    }));

    if (!seriesPlan.isContinuation && pickedPolicyTopic.rowIndex >= 2) {
      policyPoolSheet.getRange(pickedPolicyTopic.rowIndex, 3).setValue(todayStr);
      policyPoolSheet.getRange(pickedPolicyTopic.rowIndex, 4).setValue((pickedPolicyTopic.count || 0) + 1);
    }

    const stageNote = '第 ' + seriesStage + ' 期' + (seriesCompleted ? '（收束）' : '（連載中）');
    const archiveJson = JSON.stringify({
      item: it,
      series_stage: seriesStage,
      series_completed: seriesCompleted,
      quiz: digest.quiz || null
    });

    policySheet.appendRow([
      todayStr,
      pickedPolicyTopic.name,
      it.title || '',
      '',
      (digest.adjustment_note || '') + ' [' + usedModel + ']',
      '',
      stageNote,
      archiveJson
    ]);
  }
}


// ==========================================
// 共用邏輯：批改測驗、歷史題庫挑選、回信抓取
// ==========================================


function pickPastQuizTarget_(sheet, masteredTitles, maxItemsPerRow) {
  const lastRow = sheet.getLastRow();
  const recentTitles = [];
  const pastQuizCandidates = [];
  const fallbackQuizCandidates = [];

  if (lastRow >= 2) {
    const startRow = Math.max(2, lastRow - 12);
    const recentRows = sheet.getRange(startRow, 1, lastRow - startRow + 1, 3).getValues();
    for (let i = 0; i < recentRows.length; i++) {
      const rDomains = String(recentRows[i][1] || '').split(' / ');
      const rTitles = String(recentRows[i][2] || '').split(' | ');
      if (recentRows[i][2]) recentTitles.push(recentRows[i][2]);

      const isLatestRow = (i === recentRows.length - 1);
      if (!isLatestRow || recentRows.length === 1) {
        for (let k = 0; k < rTitles.length && k < maxItemsPerRow; k++) {
          if (rTitles[k]) {
            const cand = { domain: rDomains[k] || rDomains[0] || '綜合', title: rTitles[k] };
            fallbackQuizCandidates.push(cand);
            if (masteredTitles.indexOf(rTitles[k]) === -1) {
              pastQuizCandidates.push(cand);
            }
          }
        }
      }
    }
  }

  const finalPool = pastQuizCandidates.length > 0 ? pastQuizCandidates : fallbackQuizCandidates;
  let quizTarget = null;
  if (finalPool.length > 0) {
    quizTarget = finalPool[Math.floor(Math.random() * finalPool.length)];
  }
  return { recentTitles: recentTitles, quizTarget: quizTarget };
}

function appendOptionD_(digest) {
  if (digest.quiz && digest.quiz.options && digest.quiz.options.length > 0) {
    digest.quiz.options = digest.quiz.options.slice(0, 3);
    digest.quiz.options.push('D. 沒印象，直接幫我複習');
  }
}


// ==========================================
// 提示詞建構：信件一（知識演化樹）、信件二、信件三
// ==========================================
function buildEvolutionKnowledgePrompt_(
  treePlan,
  lowFamiliarityDomains,
  accumulatedThoughts,
  recentTitles,
  quizTarget,
  reinforceTarget,
  treeHistoryTitles
) {
  const domList = [];
  for (let i = 0; i < lowFamiliarityDomains.length; i++) {
    const d = lowFamiliarityDomains[i];
    domList.push(
      (i + 1) + '. ' + d.name + '（' + d.desc + '，已出現 ' + d.count + ' 次）'
    );
  }

  const indexedThoughts = [];
  if (accumulatedThoughts && accumulatedThoughts.length > 0) {
    for (let t = 0; t < accumulatedThoughts.length; t++) {
      indexedThoughts.push('[' + t + '] ' + accumulatedThoughts[t]);
    }
  }
  const thoughtsHint = (indexedThoughts.length > 0)
    ? '\n【累積靈感庫（帶編號）】：\n' + indexedThoughts.join('\n') + '\n'
    : '';

  const histLine = (treeHistoryTitles && treeHistoryTitles.length > 0)
    ? ('\n【本主線先前各層標題】：' + treeHistoryTitles.join(' → ') + '\n')
    : '';

  let mission = '';
  if (treePlan.actionType === 'START_FRESH') {
    if (indexedThoughts.length > 0) {
      mission = '開啟全新知識演化樹第 1 層（隨機探索模式）：\n'
        + '請優先檢視下方累積靈感庫，挑選一個最值得深挖的核心起點；'
        + '若有多則靈感其實指向「同一個底層原因或可串成同一條主線」，請把它們整併為同一個第 1 層起點一次講透，'
        + '並在 JSON 的 "used_thought_indices" 陣列中回傳這次全部涵蓋到的靈感編號（例如 [0, 2]）。'
        + '若全數不適合，則改從「' + treePlan.targetDomain + '」挑選奠基概念，並將 "used_thought_indices" 設為 []。'
        + thoughtsHint;
    } else {
      mission = '開啟全新知識演化樹第 1 層：從「' + treePlan.targetDomain
        + '」挑選具完整脈絡或經典實驗的奠基概念，以書籍章節口吻敘述（避開近期重複主題），"used_thought_indices" 設為 []。';
    }
  } else if (treePlan.actionType === 'ORIGIN_FROM_RESULT') {
    const opt = treePlan.selectedOption || { title: '指定現象', teaser: '' };
    mission = '從現代現象回溯最初起源（新主線第 1 層）：'
      + '最終要抵達的目標現象為「' + opt.title + '」（領域：' + treePlan.targetDomain + '，' + opt.teaser + '）。\n'
      + '【第 1 層標題重要要求】：請退回到這個現象在歷史上的「最初源頭理論、經典實驗或轉折事件」開始講起，'
      + '並用該源頭概念來命名 JSON 的 "item.title"（例如：「認知失調理論：《當預言失靈》與信念防衛」），'
      + '嚴禁直接照抄最終目標「' + opt.title + '」當作本期標題！'
      + '"used_thought_indices" 設為 []。';
  } else {
    const optText = treePlan.selectedOption
      ? '「' + treePlan.selectedOption.title + '」（' + treePlan.selectedOption.teaser
        + '，領域：' + treePlan.selectedOption.domain + '）'
      : '承接「' + treePlan.parentNodeTitle + '」的下一步演變';
    mission = '知識演化樹第 ' + treePlan.nextDepth + ' 層：上一篇為「'
      + treePlan.parentNodeTitle + '」，本次深挖分支為 ' + optText
      + '。開頭 1～2 句自然銜接前文結果如何引出本篇問題，"used_thought_indices" 設為 []。'
      + histLine;
  }

  const badgeSpec = '結案成就卡欄位（僅於 next_mode 為 "NEW_ORIGINS" 時填寫，否則留空或 []）：\n'
    + '- tree_name：為整條演化樹取一個有故事感的成就名稱（約 6～14 字）。\n'
    + '- tree_emblem：挑 1 個最能代表此終點概念的 Emoji 徽章（如 🌀、🧬、⚖️、🔥）。\n'
    + '- core_concepts：將本主線從第 1 層到本日這一層，依序濃縮成 2～8 字極簡核心概念詞陣列（例如 ["耗散結構","1/10法則","島嶼法則","棲地破碎化","滅絕螺旋"]）。\n'
    + '- concept_mermaid：為最終核心概念畫一張 3～5 個極簡節點的 Mermaid 機制代表圖（開頭用 flowchart LR 或 flowchart TD，節點只放 2～6 字短詞並用圓角 (["..."])，例如循環螺旋就畫出 A --> B --> C --> A 迴路！不要包 ```mermaid）。';

  const branchRule = treePlan.maxDepthReached
    ? '已達第 ' + treePlan.nextDepth + ' 層，請收束總結並設 next_mode 為 "NEW_ORIGINS"。\n'
      + badgeSpec + '\nnext_options 依下列 3 個低熟悉度領域各給 1 個現代現象／結果：\n'
      + domList.join('\n')
    : '判斷結果後是否還有後續演變：有則設 next_mode 為 "EXTEND"，next_options 給 3 個不同切角延伸分支；若已無後續則設為 "NEW_ORIGINS"。\n'
      + badgeSpec + '\n若為 NEW_ORIGINS，next_options 依下列 3 個低熟悉度領域各給 1 個現代現象／結果：\n'
      + domList.join('\n');

  const quizRule = quizTarget
    ? '複習測驗：針對「' + quizTarget.title + '」（' + quizTarget.domain
      + '）出 1 題情境理解 3 選 1 單選題（A/B/C，系統自動加 D）'
      + ((reinforceTarget && reinforceTarget.title)
        ? '；上次在「' + reinforceTarget.title + '」答錯，可換情境測驗' : '') + '。'
    : '複習測驗：尚無題庫，quiz 回傳 null。';

  return '你是《槍炮、病菌與鋼鐵》風格的知識說書人，敘事詳盡有深度、有書卷感，禁空泛雞湯與標題黨。請用繁體中文（台灣用語）。\n'
    + mission + '\n\n'
    + '【正文規格：總字數約 650～850 字，細節飽滿】\n'
    + '- era（約 90-120 字）：具體年代與當時科學／社會背景\n'
    + '- cause（約 120-150 字）：起因、瓶頸或關鍵線索\n'
    + '- process（約 220-300 字）：實驗設計、對照組或推演轉折細節\n'
    + '- result（約 120-160 字）：關鍵結果與顛覆的舊認知\n'
    + '- takeaway（約 100-140 字）：承上啟下與當代啟示\n\n'
    + branchRule + '\n\n'
    + quizRule + '\n'
    + '近期已讀（避開重複）：' + (recentTitles.join('、') || '無') + '\n\n'
    + '嚴格回傳 JSON：\n'
    + '{"adjustment_note":"一句話說明層級與銜接","tree_name":"","tree_emblem":"","core_concepts":[],"concept_mermaid":"","used_thought_indices":[],"item":{"domain":"","title":"","era":"","cause":"","process":"","result":"","takeaway":""},"next_mode":"EXTEND 或 NEW_ORIGINS","next_options":[{"id":1,"domain":"","title":"","teaser":""},{"id":2,"domain":"","title":"","teaser":""},{"id":3,"domain":"","title":"","teaser":""}],"quiz":{"source_domain":"'
    + (quizTarget ? quizTarget.domain : '') + '","source_title":"'
    + (quizTarget ? quizTarget.title : '')
    + '","question":"","options":["A. ","B. ","C. "],"correct_option":"A 或 B 或 C","explanation":""}}';
}



function buildLifePrompt_(wordLimit, recentTitles, quizTarget, reinforceTarget, questionPool, pickedIdx) {
  const lifeLimit = Math.max(360, Math.round(wordLimit * 1.6));

  let card1Note = '挑選一個「多數人常搞錯或只知其然、不知其所以然」的生活常識（例如家電物理、居家化學、飲食保存、人體機制、消費或安全常識等，避開近期重複主題）。';
  if (reinforceTarget && reinforceTarget.title) {
    card1Note = '使用者昨天在生活測驗複習「' + reinforceTarget.title + '」時答錯或選了沒印象。請以這個核心原理為主軸，換一個**全新的生活場景**重新講解一次。';
  }

  let qaSection = '3. 【生活疑問答疑區（qa_item）】：本日無待解答的疑問，qa_item 欄位請直接回傳 null。\n';
  let qaJsonExample = 'null';
  const hasQuestion = (questionPool && questionPool.length > 0 && pickedIdx >= 0 && pickedIdx < questionPool.length);

  if (hasQuestion) {
    const pickedQuestion = String(questionPool[pickedIdx] || '').trim();
    const indexedLines = [];
    for (let i = 0; i < questionPool.length; i++) {
      indexedLines.push('[' + i + '] ' + questionPool[i]);
    }
    qaSection = '3. 【第 3 則：生活疑問答疑區（qa_item）】：\n'
      + '   - 本日主軸提問（必須解答）：[' + pickedIdx + '] 「' + pickedQuestion + '」\n'
      + '   - 完整待答疑問池（帶編號）：\n     ' + indexedLines.join('\n     ') + '\n'
      + '   - 【同源整併規則】：請檢查池中是否還有其他題目與 [' + pickedIdx + '] 背後是「同一個科學原理或相同解答」。'
      + '若有，請將它們一併整併在這次的 qa_item 中講透；若無，則只答 [' + pickedIdx + '] 即可。\n'
      + '   - 請在 qa_item.answered_indices 填入本次全部解答到的編號陣列（務必包含 ' + pickedIdx + '，例如 [' + pickedIdx + '] 或 [' + pickedIdx + ', 2]）。\n';

    qaJsonExample = '{"tag":"生活答疑","domain":"類別","title":"簡潔解答標題","question_text":"'
      + pickedQuestion.replace(/"/g, '\\"')
      + '","answered_indices":[' + pickedIdx + '],"core":"科學原理解說（若有整併多題請一併涵蓋各題差異）","action":"具體做法或結論","question":"一句話口訣"}';
  }

  let quizSection = '';
  if (quizTarget) {
    quizSection = '【生活應用複習測驗（單選題）】：\n'
      + '- 請針對使用者前幾天讀過的主題「' + quizTarget.title + '」（類別：' + quizTarget.domain + '），設計 1 題生活情境 3 選 1 單選題（選項 A、B、C，系統會自動加上 D「沒印象」）。\n'
      + '- 原則：考「遇到某個生活狀況時該怎麼做才對」，實用且不考死背。';
  } else {
    quizSection = '【生活應用複習測驗】：目前尚無歷史題庫，quiz 欄位請回傳 null。';
  }

  return '你是一位擅長把科學原理轉化成生活實戰的知識編輯，目標是補足讀者的生活常識與實用技巧。\n'
    + '嚴格禁止標題黨或未經證實的偏方，原理需符合科學事實。請使用繁體中文（台灣用語）。\n\n'
    + '今日任務：固定產出 **2 則** 卡片（每日常識 1 則 + 生活小技巧 1 則）+ 1 題生活複習單選題'
    + (hasQuestion ? ' + 1 則生活疑問答疑卡片' : '') + '：\n'
    + '每則字數控制在 ' + lifeLimit + ' 字左右：\n\n'
    + '1. 【第 1 則：每日常識 × 原理】（tag 固定填「每日常識」）：\n'
    + '   - ' + card1Note + '\n'
    + '   - core：解釋背後的科學或運作原理。\n'
    + '   - example：列出 2～3 個日常生活最常見的踩雷情境或誤區。\n'
    + '   - action：明確寫出「遇到這種狀況時，具體該怎麼做才正確」（2～3 個可直接執行的正確做法）。\n'
    + '   - question：給一句好記的「判斷原則／口訣」。\n\n'
    + '2. 【第 2 則：生活小技巧 × 原理】（tag 固定填「生活小技巧」）：\n'
    + '   - 挑選一個日常極為實用的解決技巧（例如：書本打濕怎麼救平、衣服沾到油漬怎麼清、軟管剩餘物怎麼擠乾淨、保鮮盒去異味、玻璃罐打不開等，避開近期重複主題）。\n'
    + '   - core：說明這個技巧背後的科學／物理／化學原理。\n'
    + '   - example：寫出 1～2 個一般人容易做錯導致失敗的地雷。\n'
    + '   - action：寫出「具體該怎麼做」的 2～3 個清楚步驟。\n'
    + '   - question：給一句好記的「實作口訣」。\n\n'
    + qaSection + '\n'
    + quizSection + '\n\n'
    + '最近已推播過的主題（請避開重複）：' + (recentTitles.join('、') || '無') + '\n\n'
    + '請嚴格依照以下 JSON 格式回傳（items 陣列共 2 筆）：\n'
    + '{\n'
    + '  "adjustment_note": "一句話說明今天的生活常識與小技巧安排",\n'
    + '  "items": [\n'
    + '    {\n'
    + '      "tag": "每日常識",\n'
    + '      "domain": "如：家電物理、飲食安全、居家化學",\n'
    + '      "title": "簡潔有力的標題",\n'
    + '      "core": "原理說明",\n'
    + '      "example": "常見踩雷情境",\n'
    + '      "action": "具體該怎麼做的步驟",\n'
    + '      "question": "判斷原則／口訣"\n'
    + '    },\n'
    + '    {\n'
    + '      "tag": "生活小技巧",\n'
    + '      "domain": "如：衣物清潔、居家收納、廚房物理",\n'
    + '      "title": "簡潔有力的標題",\n'
    + '      "core": "背後科學原理",\n'
    + '      "example": "常見錯誤做法與地雷",\n'
    + '      "action": "具體操作步驟",\n'
    + '      "question": "實作口訣"\n'
    + '    }\n'
    + '  ],\n'
    + '  "qa_item": ' + qaJsonExample + ',\n'
    + '  "quiz": {\n'
    + '    "source_domain": "' + (quizTarget ? quizTarget.domain : '') + '",\n'
    + '    "source_title": "' + (quizTarget ? quizTarget.title : '') + '",\n'
    + '    "question": "生活情境單選題題目",\n'
    + '    "options": ["A. 選項內容", "B. 選項內容", "C. 選項內容"],\n'
    + '    "correct_option": "A 或 B 或 C",\n'
    + '    "explanation": "一句話解釋為什麼這樣做才對"\n'
    + '  }\n'
    + '}';
}


function buildPolicyPrompt_(
  wordLimit,
  pickedPolicyTopic,
  seriesPlan,
  recentTitles,
  quizTarget,
  reinforceTarget,
  userThought
) {
  const policyLimit = Math.max(480, Math.round(wordLimit * 2.2));
  const topicDesc = pickedPolicyTopic.name + '（方向參考：' + pickedPolicyTopic.desc + '）';

  let mission = '';
  if (userThought) {
    mission = '使用者指名想從「' + userThought + '」切入了解（領域：' + pickedPolicyTopic.name
      + '）。請將它當作一個有前後因果的政策演進起點（第 1 期），從最初年代背景講起。';
  } else if (seriesPlan.isContinuation) {
    mission = '【政策演進短連載・第 ' + seriesPlan.stage + ' 期（續篇）】\n'
      + '領域：' + topicDesc + '\n'
      + '上一期標題：「' + seriesPlan.prevTitle + '」\n'
      + '上一期留下的「新的問題」：「' + seriesPlan.prevNewProblem + '」\n'
      + '上一期提到的「新的解法提案」：「' + seriesPlan.prevProposal + '」\n'
      + '本期任務：直接承接上一期留下的新問題與解法提案，說明該提案在實際推動（或他國實施）的年代背景、具體怎麼做、解決了什麼與未解什麼，以及最後又產生什麼新的問題！';
  } else {
    let reinforceHint = '';
    if (reinforceTarget && reinforceTarget.title) {
      reinforceHint = '（上次在複習「' + reinforceTarget.title + '」時較不熟，本次可挑選相近基本概念從頭建立脈絡）';
    }
    mission = '【政策演進短連載・第 1 期（開篇）】\n'
      + '請從「' + topicDesc + '」挑選一個適合培養基本觀念的經典公共議題起點' + reinforceHint
      + '（避開近期重複主題），先講最初的年代背景、當時遇到的核心問題與第一代採用方式。';
  }

  let quizSection = '';
  if (quizTarget) {
    quizSection = '【思辨檢核測驗（單選題）】：\n'
      + '- 針對先前讀過的主題「' + quizTarget.title + '」（主軸：' + quizTarget.domain
      + '），設計 1 題 3 選 1 單選題（選項 A、B、C，系統自動加 D「沒印象」）。\n'
      + '- 原則：考「為什麼需要新的解法」或「該制度解決了什麼、沒解決什麼」。';
  } else {
    quizSection = '【思辨檢核測驗】：目前尚無歷史題庫，quiz 欄位請回傳 null。';
  }

  return '你是一位嚴守政治中立、擅長用歷史因果脈絡說清楚制度演變的公共政策科普作家。\n'
    + '【絕對原則】：不得替任何政黨或立場背書，不得宣稱某政策「好」或「壞」；著重建立基本概念與上下因果脈絡。請使用繁體中文（台灣用語）。\n\n'
    + mission + '\n\n'
    + '【正文規格：總字數約 ' + policyLimit + ' 字，敘事連貫好懂】\n'
    + '- title：清楚好懂的標題（反映本階段主角與問題）。\n'
    + '- era（① 年代背景）：當時的社會、經濟、人口或法規背景。\n'
    + '- problem（② 說明問題）：當時具體遇到什麼困境、痛點或瓶頸（若為續篇，明確銜接上期的新問題）。\n'
    + '- approach（③ 採用方式）：後來實際採用了什麼制度、法案或技術做法（若為續篇，說明新解法提案怎麼運作）。\n'
    + '- outcome（④ 解決情況／未解情況）：客觀交代這套做法實際解決了什麼、哪些舊痛點仍然沒解決。\n'
    + '- next_problem（⑤ 新的問題）：這套做法跑起來後，又衍生出什麼新的副作用或新困境？\n'
    + '- next_proposal（→ 新的解法提案）：面對這個新問題，學界、政府或他國後來提出了哪些新解法方向？（供下一期承接）\n\n'
    + quizSection + '\n\n'
    + '最近已推播過的主題（請避開重複）：' + (recentTitles.join('、') || '無') + '\n\n'
    + '請嚴格依照以下 JSON 格式回傳：\n'
    + '{\n'
    + '  "adjustment_note": "一句話說明本次階段與前後銜接",\n'
    + '  "item": {\n'
    + '    "domain": "' + pickedPolicyTopic.name + '",\n'
    + '    "title": "本階段標題",\n'
    + '    "era": "年代背景",\n'
    + '    "problem": "說明問題",\n'
    + '    "approach": "採用方式",\n'
    + '    "outcome": "解決情況與未解情況",\n'
    + '    "next_problem": "衍生出的新的問題",\n'
    + '    "next_proposal": "對應提出的新解法提案"\n'
    + '  },\n'
    + '  "quiz": {\n'
    + '    "source_domain": "' + (quizTarget ? quizTarget.domain : '') + '",\n'
    + '    "source_title": "' + (quizTarget ? quizTarget.title : '') + '",\n'
    + '    "question": "單選題題目",\n'
    + '    "options": ["A. 選項內容", "B. 選項內容", "C. 選項內容"],\n'
    + '    "correct_option": "A 或 B 或 C",\n'
    + '    "explanation": "一句話說明核心因果或關鍵差異"\n'
    + '  }\n'
    + '}';
}


// ==========================================
// HTML 排版：信件一（知識演化樹）、信件二、信件三
// ==========================================

function buildEvolutionEmailHtml_(
  todayStr,
  digest,
  treePlan,
  treeChartInfo,
  latestSavedThought,
  totalAccumulatedCount,
  usedModel,
  isTest,
  interactionUrl
) {
  const testBanner = isTest
    ? '<div style="background:#fce8e6;color:#c5221f;padding:10px 14px;border-radius:8px;margin-bottom:16px;font-size:13px;font-weight:bold;">測試模式：本次執行不會建立網頁互動場次，也不會寫入試算表紀錄。</div>'
    : '';

  let continuityBanner = '';
  if (treePlan.actionType === 'CONTINUE_BRANCH') {
    continuityBanner = '<div style="background:#eef3fc;border-left:4px solid #1a73e8;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px;color:#3c4043;line-height:1.5;">'
      + '<strong>知識演化主線：' + escapeHtml_(treePlan.treeId)
      + '（第 ' + treePlan.nextDepth + ' 層）</strong><br>'
      + '承接上一章：「' + escapeHtml_(treePlan.parentNodeTitle) + '」'
      + '</div>';
  } else if (treePlan.actionType === 'ORIGIN_FROM_RESULT' && treePlan.selectedOption) {
    continuityBanner = '<div style="background:#f3e8fd;border-left:4px solid #8430ce;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px;color:#3c4043;line-height:1.5;">'
      + '<strong>開啟新演化主線：' + escapeHtml_(treePlan.treeId)
      + '（從現代結果回溯起源）</strong><br>'
      + '你選擇探索的現象：「' + escapeHtml_(treePlan.selectedOption.title)
      + '」→ 今天從它的最初源頭講起！'
      + '</div>';
  } else {
    continuityBanner = '<div style="background:#e6f4ea;border-left:4px solid #188038;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px;color:#3c4043;line-height:1.5;">'
      + '<strong>開啟新演化主線：' + escapeHtml_(treePlan.treeId) + '（第 1 層起點）</strong>'
      + '</div>';
  }

  const it = digest.item;
  const articleHtml = '<div style="border:1px solid #e0e0e0;border-radius:12px;padding:22px;margin-bottom:18px;background:#ffffff;">'
    + '<div style="margin-bottom:10px;">'
    + '<span style="display:inline-block;background:#e8f0fe;color:#1967d2;font-size:12px;font-weight:bold;padding:3px 10px;border-radius:4px;">第 '
    + treePlan.nextDepth + ' 層深挖</span>'
    + '<span style="font-size:13px;color:#5f6368;margin-left:8px;">' + escapeHtml_(it.domain) + '</span>'
    + '</div>'
    + '<h1 style="margin:0 0 16px 0;font-size:21px;line-height:1.4;color:#202124;">' + escapeHtml_(it.title) + '</h1>'
    + '<div style="margin-bottom:14px;padding:12px 14px;background:#f8f9fa;border-radius:8px;">'
    + '<div style="font-size:12px;font-weight:bold;color:#5f6368;margin-bottom:4px;">① 時代背景與年代</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#3c4043;">' + escapeHtml_(it.era) + '</div>'
    + '</div>'
    + '<div style="margin-bottom:14px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#1967d2;margin-bottom:4px;">② 起因與問題意識</div>'
    + '<div style="font-size:15px;line-height:1.75;color:#202124;">' + escapeHtml_(it.cause) + '</div>'
    + '</div>'
    + '<div style="margin-bottom:14px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#1967d2;margin-bottom:4px;">③ 實驗與推演過程</div>'
    + '<div style="font-size:15px;line-height:1.75;color:#202124;">' + escapeHtml_(it.process) + '</div>'
    + '</div>'
    + '<div style="margin-bottom:14px;padding:12px 14px;background:#f0f6ff;border-radius:8px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#174ea6;margin-bottom:4px;">④ 關鍵結果與突破</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#202124;">' + escapeHtml_(it.result) + '</div>'
    + '</div>'
    + '<div style="padding:12px 14px;background:#e6f4ea;border-radius:8px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#137333;margin-bottom:4px;">⑤ 承上啟下與當代啟示</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#202124;">' + escapeHtml_(it.takeaway) + '</div>'
    + '</div>'
    + '</div>';

  let mapSectionHtml = '';
  if (treeChartInfo.isCompleted) {
    let pillsHtml = '';
    const terms = treeChartInfo.coreConcepts || [];
    for (let t = 0; t < terms.length; t++) {
      const isLast = (t === terms.length - 1);
      const pillBg = isLast ? '#7627bb' : '#f3e8fd';
      const pillColor = isLast ? '#ffffff' : '#4a148c';
      pillsHtml += '<span style="display:inline-block;background:' + pillBg + ';color:' + pillColor + ';font-size:13px;font-weight:bold;padding:5px 11px;border-radius:999px;margin:3px 2px;">'
        + escapeHtml_(terms[t]) + '</span>';
      if (!isLast) {
        pillsHtml += '<span style="color:#9334e6;font-weight:bold;margin:0 3px;font-size:14px;">→</span>';
      }
    }

    mapSectionHtml = '<div style="border:2px solid #c58af9;border-radius:14px;padding:20px;margin-bottom:18px;background:linear-gradient(180deg,#faf5ff 0%,#ffffff 100%);">'
      + '<div style="text-align:center;margin-bottom:12px;">'
      + '<div style="font-size:36px;line-height:1.2;margin-bottom:6px;">' + escapeHtml_(treeChartInfo.treeEmblem || '🏆') + '</div>'
      + '<div style="display:inline-block;background:#ede9fe;color:#5b21b6;font-size:11px;font-weight:bold;letter-spacing:1px;padding:3px 10px;border-radius:999px;margin-bottom:6px;">EVOLUTION ACHIEVEMENT UNLOCKED</div>'
      + '<div style="font-size:18px;font-weight:bold;color:#4a148c;line-height:1.4;">恭喜解鎖《' + escapeHtml_(treeChartInfo.treeName || it.title) + '》演化樹！</div>'
      + '</div>'
      + '<div style="text-align:center;margin:12px 0 14px 0;line-height:2.1;">' + pillsHtml + '</div>'
      + '<div style="text-align:center;background:#ffffff;padding:12px;border-radius:10px;border:1px solid #e9d5ff;">'
      + '<div style="font-size:12px;color:#7627bb;font-weight:bold;margin-bottom:8px;">核心概念代表簡圖</div>'
      + '<img src="' + escapeHtml_(treeChartInfo.chartImageUrl) + '" alt="' + escapeHtml_(treeChartInfo.pathText || '概念演化代表簡圖') + '" style="max-width:100%;height:auto;border-radius:6px;">'
      + '<div style="margin-top:8px;font-size:12px;color:#5f6368;line-height:1.5;">純文字脈絡備援：' + escapeHtml_(treeChartInfo.pathText || '') + '</div>'
      + '</div>'
      + '</div>';
  }

  let optionsSectionHtml = '';
  if (digest.next_options && digest.next_options.length > 0) {
    const isNewOriginMode = (digest.next_mode === 'NEW_ORIGINS');
    const boxBg = isNewOriginMode ? '#fff8e1' : '#f8f9fa';
    const boxBorder = isNewOriginMode ? '#f9ab00' : '#dadce0';
    const titleColor = isNewOriginMode ? '#b06000' : '#202124';
    const sectionTitle = isNewOriginMode
      ? '此脈絡已告一段落・請選 1 個跨領域現代現象（或至網頁選 4 隨機探索）：'
      : '接下來你想往哪個方向繼續深挖？（請至互動網頁點選分支）：';

    let optCards = '';
    for (let i = 0; i < digest.next_options.length; i++) {
      const opt = digest.next_options[i];
      optCards += '<div style="background:#ffffff;border:1px solid #e0e0e0;border-radius:8px;padding:12px 14px;margin-top:8px;">'
        + '<div style="font-size:14px;font-weight:bold;color:#1a73e8;margin-bottom:4px;">'
        + '選項 ' + opt.id + '｜<span style="color:#5f6368;font-weight:normal;font-size:12px;">['
        + escapeHtml_(opt.domain) + ']</span> ' + escapeHtml_(opt.title)
        + '</div>'
        + '<div style="font-size:13px;color:#3c4043;line-height:1.5;">' + escapeHtml_(opt.teaser) + '</div>'
        + '</div>';
    }

    optionsSectionHtml = '<div style="border:1.5px solid ' + boxBorder
      + ';border-radius:10px;padding:16px;margin-bottom:18px;background:' + boxBg + ';">'
      + '<div style="font-size:14px;font-weight:bold;color:' + titleColor + ';margin-bottom:6px;">'
      + sectionTitle + '</div>'
      + optCards
      + '</div>';
  }

  const ctaHtml = interactionUrl
    ? '<div style="text-align:center;margin:24px 0 12px 0;">'
      + '<a href="' + escapeHtml_(interactionUrl) + '" target="_blank" style="display:inline-block;background:#1a73e8;color:#ffffff;text-decoration:none;font-size:15px;font-weight:bold;padding:13px 26px;border-radius:8px;">前往今日作答與分支選擇網頁</a>'
      + '<div style="font-size:12px;color:#5f6368;margin-top:8px;">複習測驗題目與分支選擇皆在網頁中一併完成</div>'
      + '</div>'
    : '<div style="text-align:center;font-size:13px;color:#c5221f;margin:20px 0 12px 0;">（測試模式不產生互動網頁連結）</div>';

  return '<div style="max-width:660px;margin:0 auto;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;color:#202124;">'
    + testBanner
    + '<p style="font-size:13px;color:#5f6368;margin-bottom:12px;">' + todayStr
    + ' 每日腦力輸入・知識演化樹（使用模型：' + escapeHtml_(usedModel) + '）</p>'
    + continuityBanner
    + articleHtml
    + mapSectionHtml
    + optionsSectionHtml
    + ctaHtml
    + '</div>';
}


function buildLifeEmailHtml_(todayStr, digest, answeredQuestions, remainingPoolCount, usedModel, isTest, interactionUrl) {
  const testBanner = isTest
    ? '<div style="background:#fce8e6;color:#c5221f;padding:10px 14px;border-radius:8px;margin-bottom:16px;font-size:13px;font-weight:bold;">測試模式：本次執行不會建立網頁互動場次，也不會寫入試算表紀錄。</div>'
    : '';

  let cardsHtml = '';
  for (let i = 0; i < digest.items.length; i++) {
    const it = digest.items[i];
    const isLifeHack = (it.tag === '生活小技巧');
    const badgeBg = isLifeHack ? '#f3e8fd' : '#fef7e0';
    const badgeColor = isLifeHack ? '#7627bb' : '#b06000';
    const exampleLabel = isLifeHack ? '常見錯誤與地雷：' : '常見踩雷情境：';
    const questionLabel = isLifeHack ? '實作口訣：' : '判斷原則：';

    const actionBlock = it.action
      ? '<p style="margin:0 0 10px 0;font-size:14px;line-height:1.6;color:#1a73e8;background:#f0f6ff;padding:10px 12px;border-radius:6px;"><strong>具體該怎麼做：</strong>' + escapeHtml_(it.action) + '</p>'
      : '';

    cardsHtml += '<div style="border:1px solid #e0e0e0;border-radius:10px;padding:18px;margin-bottom:16px;background:#ffffff;">'
      + '<div style="margin-bottom:8px;">'
      + '<span style="display:inline-block;background:' + badgeBg + ';color:' + badgeColor + ';font-size:12px;font-weight:bold;padding:3px 8px;border-radius:4px;">' + escapeHtml_(it.tag) + '</span>'
      + '<span style="font-size:12px;color:#5f6368;margin-left:6px;">' + escapeHtml_(it.domain) + '</span>'
      + '</div>'
      + '<h2 style="margin:0 0 10px 0;font-size:18px;color:#202124;">' + escapeHtml_(it.title) + '</h2>'
      + '<p style="margin:0 0 10px 0;font-size:15px;line-height:1.6;color:#3c4043;">' + escapeHtml_(it.core) + '</p>'
      + '<p style="margin:0 0 10px 0;font-size:14px;line-height:1.6;color:#5f6368;"><strong>' + exampleLabel + '</strong>' + escapeHtml_(it.example) + '</p>'
      + actionBlock
      + '<p style="margin:0;font-size:14px;line-height:1.6;color:#188038;background:#e6f4ea;padding:8px 12px;border-radius:6px;"><strong>' + questionLabel + '</strong>' + escapeHtml_(it.question) + '</p>'
      + '</div>';
  }

  let qaCardHtml = '';
  const qa = digest.qa_item;
  if (qa && qa.title) {
    let qHeaderHtml = '';
    if (answeredQuestions && answeredQuestions.length > 1) {
      let liHtml = '';
      for (let q = 0; q < answeredQuestions.length; q++) {
        liHtml += '<li>' + escapeHtml_(answeredQuestions[q]) + '</li>';
      }
      qHeaderHtml = '<div style="font-size:13px;color:#5f6368;margin-bottom:8px;">本次同原理一併解答了這 '
        + answeredQuestions.length + ' 題：<ul style="margin:4px 0 0 0;padding-left:18px;">' + liHtml + '</ul></div>';
    } else {
      const qOrig = (answeredQuestions && answeredQuestions.length === 1) ? answeredQuestions[0] : (qa.question_text || '');
      if (qOrig) {
        qHeaderHtml = '<div style="font-size:13px;color:#5f6368;margin-bottom:6px;">隨機抽中你的提問：「' + escapeHtml_(qOrig) + '」</div>';
      }
    }

    qaCardHtml = '<div style="border:1.5px solid #fbbc04;border-radius:10px;padding:18px;margin-bottom:16px;background:#fffdf4;">'
      + '<div style="margin-bottom:8px;">'
      + '<span style="display:inline-block;background:#fef7e0;color:#b06000;font-size:12px;font-weight:bold;padding:3px 8px;border-radius:4px;">💡 生活疑問答疑區</span>'
      + '<span style="font-size:12px;color:#5f6368;margin-left:6px;">' + escapeHtml_(qa.domain || '生活答疑') + '</span>'
      + '</div>'
      + qHeaderHtml
      + '<h2 style="margin:0 0 10px 0;font-size:18px;color:#202124;">' + escapeHtml_(qa.title) + '</h2>'
      + '<p style="margin:0 0 10px 0;font-size:15px;line-height:1.6;color:#3c4043;">' + escapeHtml_(qa.core) + '</p>'
      + (qa.action ? '<p style="margin:0 0 10px 0;font-size:14px;line-height:1.6;color:#1a73e8;background:#f0f6ff;padding:10px 12px;border-radius:6px;"><strong>具體該怎麼做：</strong>' + escapeHtml_(qa.action) + '</p>' : '')
      + (qa.question ? '<p style="margin:0 0 8px 0;font-size:14px;line-height:1.6;color:#188038;background:#e6f4ea;padding:8px 12px;border-radius:6px;"><strong>記憶口訣：</strong>' + escapeHtml_(qa.question) + '</p>' : '')
      + '<div style="font-size:12px;color:#5f6368;text-align:right;">疑問池尚有 ' + remainingPoolCount + ' 題排隊解答中</div>'
      + '</div>';
  }

  const ctaHtml = interactionUrl
    ? '<div style="text-align:center;margin:24px 0 12px 0;">'
      + '<a href="' + escapeHtml_(interactionUrl) + '" target="_blank" style="display:inline-block;background:#1a73e8;color:#ffffff;text-decoration:none;font-size:15px;font-weight:bold;padding:13px 26px;border-radius:8px;">前往今日生活測驗與答疑提問網頁</a>'
      + '<div style="font-size:12px;color:#5f6368;margin-top:8px;">測驗限答一次，但隨時都可打開此連結補丟新的生活疑問</div>'
      + '</div>'
    : '<div style="text-align:center;font-size:13px;color:#c5221f;margin:20px 0 12px 0;">（測試模式不產生互動網頁連結）</div>';

  return '<div style="max-width:640px;margin:0 auto;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;color:#202124;">'
    + testBanner
    + '<p style="font-size:13px;color:#5f6368;margin-bottom:16px;">' + todayStr + ' 每日生活原理（常識 × 技巧各 1 則・使用模型：' + escapeHtml_(usedModel) + '）</p>'
    + cardsHtml
    + qaCardHtml
    + ctaHtml
    + '</div>';
}


function buildPolicyEmailHtml_(todayStr, digest, pickedPolicyTopic, seriesPlan, seriesCompleted, usedModel, isTest, interactionUrl) {
  const testBanner = isTest
    ? '<div style="background:#fce8e6;color:#c5221f;padding:10px 14px;border-radius:8px;margin-bottom:16px;font-size:13px;font-weight:bold;">測試模式：本次執行不會建立網頁互動場次，也不會寫入試算表紀錄。</div>'
    : '';

  const it = digest.item || (digest.items && digest.items[0]) || {};
  const stageBadge = '第 ' + seriesPlan.stage + ' 期' + (seriesCompleted ? '（收束）' : '／共 3 期');

  let continuityBanner = '';
  if (seriesPlan.isContinuation) {
    continuityBanner = '<div style="background:#e0f2f1;border-left:4px solid #00695c;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px;color:#3c4043;line-height:1.55;">'
      + '<strong>政策演進續篇：' + escapeHtml_(pickedPolicyTopic.name) + '（' + stageBadge + '）</strong><br>'
      + '承接上期新問題：「' + escapeHtml_(seriesPlan.prevNewProblem) + '」'
      + '</div>';
  } else {
    continuityBanner = '<div style="background:#e6f4ea;border-left:4px solid #188038;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px;color:#3c4043;line-height:1.55;">'
      + '<strong>開啟政策演進脈絡：' + escapeHtml_(pickedPolicyTopic.name) + '（' + stageBadge + '）</strong>'
      + '</div>';
  }

  const cardHtml = '<div style="border:1px solid #e0e0e0;border-radius:12px;padding:20px;margin-bottom:18px;background:#ffffff;">'
    + '<div style="margin-bottom:10px;">'
    + '<span style="display:inline-block;background:#e0f2f1;color:#00695c;font-size:12px;font-weight:bold;padding:3px 9px;border-radius:4px;">' + stageBadge + '</span>'
    + '<span style="font-size:13px;color:#5f6368;margin-left:8px;">' + escapeHtml_(it.domain || pickedPolicyTopic.name) + '</span>'
    + '</div>'
    + '<h1 style="margin:0 0 16px 0;font-size:20px;line-height:1.4;color:#202124;">' + escapeHtml_(it.title || '') + '</h1>'
    + '<div style="margin-bottom:12px;padding:12px 14px;background:#f8f9fa;border-radius:8px;">'
    + '<div style="font-size:12px;font-weight:bold;color:#5f6368;margin-bottom:4px;">① 年代背景</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#3c4043;">' + escapeHtml_(it.era || '') + '</div>'
    + '</div>'
    + '<div style="margin-bottom:12px;padding:12px 14px;background:#fff8f6;border-left:3px solid #d93025;border-radius:6px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#c5221f;margin-bottom:4px;">② 說明問題</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#202124;">' + escapeHtml_(it.problem || '') + '</div>'
    + '</div>'
    + '<div style="margin-bottom:12px;padding:12px 14px;background:#f0f6ff;border-left:3px solid #1a73e8;border-radius:6px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#174ea6;margin-bottom:4px;">③ 採用方式</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#202124;">' + escapeHtml_(it.approach || '') + '</div>'
    + '</div>'
    + '<div style="margin-bottom:12px;padding:12px 14px;background:#f6fbf7;border-left:3px solid #188038;border-radius:6px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#137333;margin-bottom:4px;">④ 解決情況／未解情況</div>'
    + '<div style="font-size:15px;line-height:1.7;color:#202124;">' + escapeHtml_(it.outcome || '') + '</div>'
    + '</div>'
    + '<div style="padding:14px;background:#fef7e0;border:1px solid #fbbc04;border-radius:8px;">'
    + '<div style="font-size:13px;font-weight:bold;color:#b06000;margin-bottom:4px;">⑤ 衍生出的新問題</div>'
    + '<div style="font-size:15px;line-height:1.65;color:#202124;margin-bottom:10px;">' + escapeHtml_(it.next_problem || '') + '</div>'
    + '<div style="font-size:13px;font-weight:bold;color:#00695c;margin-bottom:4px;">→ 新的解法提案（下期可接續）</div>'
    + '<div style="font-size:15px;line-height:1.65;color:#202124;">' + escapeHtml_(it.next_proposal || '') + '</div>'
    + '</div>'
    + '</div>';

  const ctaHtml = interactionUrl
    ? '<div style="text-align:center;margin:24px 0 12px 0;">'
      + '<a href="' + escapeHtml_(interactionUrl) + '" target="_blank" style="display:inline-block;background:#00695c;color:#ffffff;text-decoration:none;font-size:15px;font-weight:bold;padding:13px 26px;border-radius:8px;">前往思辨測驗與下期選擇網頁</a>'
      + '<div style="font-size:12px;color:#5f6368;margin-top:8px;">可選擇繼續追本議題的新問題，或提早換下一個領域</div>'
      + '</div>'
    : '<div style="text-align:center;font-size:13px;color:#c5221f;margin:20px 0 12px 0;">（測試模式不產生互動網頁連結）</div>';

  return '<div style="max-width:640px;margin:0 auto;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;color:#202124;">'
    + testBanner
    + '<p style="font-size:13px;color:#5f6368;margin-bottom:14px;">' + todayStr
    + ' 政策演進脈絡（週二・四・六・日・使用模型：' + escapeHtml_(usedModel) + '）</p>'
    + continuityBanner
    + cardHtml
    + ctaHtml
    + '</div>';
}


// ==========================================
// Gemini API 動態模型輪巡、快取與雙金鑰分流／備援
// ==========================================
function sanitizeErrorText_(text) {
  return String(text || '').replace(/([?&]key=)[^&\s"']+/gi, '$1[REDACTED]');
}

function getAvailableGeminiModels_(apiKey, keyTag) {
  const tag = String(keyTag || 'FREE').toUpperCase();
  const cacheKey = 'GEMINI_MODELS_CACHE_V1_' + tag;
  const cache = CacheService.getScriptCache();
  try {
    const cachedRaw = cache.get(cacheKey);
    if (cachedRaw) {
      const cachedObj = JSON.parse(cachedRaw);
      if (cachedObj && cachedObj.flash && cachedObj.flash.length > 0) {
        return cachedObj;
      }
    }
  } catch (e) {
    // 略過異常快取
  }

  const listUrl = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + apiKey;
  let resp = null;
  try {
    resp = UrlFetchApp.fetch(listUrl, { method: 'get', muteHttpExceptions: true });
  } catch (err) {
    return { pro: ['gemini-pro-latest'], flash: ['gemini-flash-latest'] };
  }

  if (!resp || resp.getResponseCode() !== 200) {
    return { pro: ['gemini-pro-latest'], flash: ['gemini-flash-latest'] };
  }

  const data = JSON.parse(resp.getContentText());
  const models = data.models || [];
  const proCandidates = [];
  const flashCandidates = [];
  const excludedKeywords = [
    'tts', 'image', 'audio', 'live', 'thinking', 'embedding',
    'vision', 'robotics', 'computer-use', 'deep-research', 'aqa'
  ];

  for (let i = 0; i < models.length; i++) {
    const m = models[i];
    const rawName = String(m.name || '').replace('models/', '');
    const methods = m.supportedGenerationMethods || [];
    if (methods.indexOf('generateContent') === -1) continue;
    if (rawName.indexOf('gemini-') !== 0) continue;

    let isExcluded = false;
    for (let k = 0; k < excludedKeywords.length; k++) {
      if (rawName.indexOf(excludedKeywords[k]) !== -1) {
        isExcluded = true;
        break;
      }
    }
    if (isExcluded) continue;

    if (rawName.indexOf('pro') !== -1) {
      proCandidates.push(rawName);
    } else if (rawName.indexOf('flash') !== -1) {
      flashCandidates.push(rawName);
    }
  }

  proCandidates.sort(function(a, b) { return scoreModel_(b) - scoreModel_(a); });
  flashCandidates.sort(function(a, b) { return scoreModel_(b) - scoreModel_(a); });

  const result = {
    pro: proCandidates.length > 0 ? proCandidates : ['gemini-pro-latest'],
    flash: flashCandidates.length > 0 ? flashCandidates : ['gemini-flash-latest']
  };

  try {
    cache.put(cacheKey, JSON.stringify(result), 21600);
  } catch (e) {
    // 快取寫入失敗不影響流程
  }
  return result;
}

function getAvailableFlashModels_(apiKey) {
  return getAvailableGeminiModels_(apiKey, 'FREE').flash;
}

function scoreModel_(name) {
  let score = 0;
  const verMatch = name.match(/gemini-(\d+(?:\.\d+)?)/);
  if (verMatch) score += parseFloat(verMatch[1]) * 100;
  if (name.indexOf('lite') === -1) score += 20;
  if (name.indexOf('preview') === -1 && name.indexOf('exp') === -1) score += 10;
  if (name.indexOf('-00') === -1 && name.indexOf('latest') === -1) score += 5;
  return score;
}

function isRateLimitOrUnavailableError_(message) {
  const msg = String(message || '');
  return (
    msg.indexOf('(429)') !== -1 ||
    msg.indexOf('(503)') !== -1 ||
    msg.indexOf('RESOURCE_EXHAUSTED') !== -1 ||
    msg.indexOf('UNAVAILABLE') !== -1
  );
}

function isAuthOrKeyInvalidError_(message) {
  const msg = String(message || '');
  return (
    msg.indexOf('(401)') !== -1 ||
    msg.indexOf('(403)') !== -1 ||
    msg.indexOf('API key not valid') !== -1 ||
    msg.indexOf('API_KEY_INVALID') !== -1 ||
    msg.indexOf('UNAUTHENTICATED') !== -1 ||
    msg.indexOf('PERMISSION_DENIED') !== -1
  );
}

function summarizeShortError_(message) {
  const clean = sanitizeErrorText_(message).replace(/\s+/g, ' ').trim();
  return clean.length > 160 ? (clean.slice(0, 160) + '...') : clean;
}

function isTransientGeminiError_(message) {
  const msg = String(message || '');
  return (
    msg.indexOf('(503)') !== -1 ||
    msg.indexOf('(500)') !== -1 ||
    msg.indexOf('(502)') !== -1 ||
    msg.indexOf('(504)') !== -1 ||
    msg.indexOf('(429)') !== -1 ||
    msg.indexOf('UNAVAILABLE') !== -1 ||
    msg.indexOf('high demand') !== -1 ||
    msg.indexOf('RESOURCE_EXHAUSTED') !== -1 ||
    msg.indexOf('Timeout') !== -1 ||
    msg.indexOf('Address unavailable') !== -1 ||
    msg.indexOf('格式異常') !== -1 ||
    msg.indexOf('缺少標題') !== -1 ||
    msg.indexOf('缺少題目') !== -1
  );
}

function isGroundingJsonConflict_(message) {
  const msg = String(message || '').toLowerCase();
  if (msg.indexOf('(400)') === -1 && msg.indexOf('invalid_argument') === -1) {
    return false;
  }
  return (
    msg.indexOf('response_mime_type') !== -1 ||
    msg.indexOf('responsemimetype') !== -1 ||
    msg.indexOf('application/json') !== -1 ||
    msg.indexOf('google_search') !== -1 ||
    msg.indexOf('tool') !== -1 ||
    msg.indexOf('grounding') !== -1 ||
    msg.indexOf('controlled generation') !== -1
  );
}

function extractJsonFromText_(rawText) {
  let cleaned = String(rawText || '').trim();
  cleaned = cleaned
    .replace(/^\x60{3}(?:json)?\s*/i, '')
    .replace(/\x60{3}\s*$/, '')
    .trim();
  try {
    return JSON.parse(cleaned);
  } catch (e) {
    const firstBrace = cleaned.indexOf('{');
    const lastBrace = cleaned.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      return JSON.parse(cleaned.slice(firstBrace, lastBrace + 1));
    }
    throw e;
  }
}

function callSingleGeminiRequest_(apiKey, modelName, prompt, useJsonMime, useGoogleSearch, maxRetries) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + modelName + ':generateContent?key=' + apiKey;
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.7 }
  };
  if (useJsonMime) {
    payload.generationConfig.responseMimeType = 'application/json';
  }
  if (useGoogleSearch) {
    payload.tools = [{ google_search: {} }];
  }

  const retryDelaysMs = [3000];
  const retryLimit = (typeof maxRetries === 'number' && maxRetries >= 0)
    ? Math.min(maxRetries, retryDelaysMs.length)
    : retryDelaysMs.length;
  let lastErr = null;

  for (let attempt = 0; attempt <= retryLimit; attempt++) {
    try {
      const response = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      const code = response.getResponseCode();
      const text = response.getContentText();
      if (code !== 200) {
        throw new Error('Gemini API 呼叫失敗 (' + code + ')：' + sanitizeErrorText_(text));
      }

      const parsed = JSON.parse(text);
      const parts = (parsed.candidates && parsed.candidates[0] && parsed.candidates[0].content && parsed.candidates[0].content.parts)
        ? parsed.candidates[0].content.parts
        : [];
      const textSegments = [];
      for (let p = 0; p < parts.length; p++) {
        if (parts[p] && parts[p].text) {
          textSegments.push(String(parts[p].text));
        }
      }
      const combinedText = textSegments.join('\n').trim();
      if (!combinedText) {
        throw new Error('Gemini 回傳空內容（格式異常）');
      }
      return combinedText;
    } catch (err) {
      lastErr = new Error(sanitizeErrorText_(err.message));
      // 單次 Timeout 已耗時約 60 秒，直接跳出換下一個候選模型，不在同模型苦等
      const isTimeoutErr = (lastErr.message.indexOf('Timeout') !== -1);
      const canRetry = !isTimeoutErr && (attempt < retryLimit) && isTransientGeminiError_(lastErr.message);
      if (!canRetry) {
        break;
      }
      Utilities.sleep(retryDelaysMs[attempt]);
    }
  }
  throw lastErr || new Error('Gemini 呼叫失敗');
}

function callGeminiWithGroundingFallback_(apiKey, modelName, prompt, helperFlashModel, helperApiKey) {
  try {
    const rawDirect = callSingleGeminiRequest_(apiKey, modelName, prompt, true, true);
    return {
      digest: extractJsonFromText_(rawDirect),
      usedModel: modelName + ' + 聯網查證'
    };
  } catch (err) {
    if (!isGroundingJsonConflict_(err.message)) {
      throw err;
    }
    // 該模型不支援同時開啟聯網查證與固定 JSON 輸出，改採兩段式：
    // 第一段（輔助查證筆記）優先由 Flash 執行以節省 Pro 抵免額，第二段再由主模型定稿
    const researchPrompt = '請先使用聯網搜尋查證與以下任務相關的關鍵年代、科學事實、法規與真實背景，'
      + '並用繁體中文條列精簡查證筆記（約 300～500 字，不需輸出 JSON）：\n\n'
      + prompt;
    let researchNotes = '';
    let usedFlashHelper = false;
    const firstStageKey = helperApiKey || apiKey;
    if (helperFlashModel && helperFlashModel !== modelName) {
      try {
        researchNotes = callSingleGeminiRequest_(firstStageKey, helperFlashModel, researchPrompt, false, true);
        usedFlashHelper = true;
      } catch (helperErr) {
        console.log('Flash 輔助聯網查證失敗，改由主模型執行第一段查證：' + sanitizeErrorText_(helperErr.message));
      }
    }
    if (!researchNotes) {
      researchNotes = callSingleGeminiRequest_(apiKey, modelName, researchPrompt, false, true);
    }
    const jsonPrompt = prompt
      + '\n\n【以下為剛完成的聯網查證筆記，請優先以其中已核實的事實與年代撰寫內容，並嚴格輸出 JSON】：\n'
      + researchNotes;
    const rawFinal = callSingleGeminiRequest_(apiKey, modelName, jsonPrompt, true, false);
    const tag = usedFlashHelper ? ' + Flash輔助聯網' : ' + 兩段聯網查證';
    return {
      digest: extractJsonFromText_(rawFinal),
      usedModel: modelName + tag
    };
  }
}

function buildTryModelList_(preferredModel, candidates, maxCount, freeOnly) {
  const list = [];
  if (preferredModel && preferredModel.toLowerCase() !== 'auto') {
    if (!freeOnly || preferredModel.toLowerCase().indexOf('flash') !== -1) {
      list.push(preferredModel);
    }
  }
  for (let i = 0; i < candidates.length && list.length < maxCount; i++) {
    if (list.indexOf(candidates[i]) === -1) {
      list.push(candidates[i]);
    }
  }
  return list;
}

function callGeminiWithAutoModel_(apiKey, preferredModel, prompt, options) {
  const opts = options || {};
  const tierMode = normalizeTierMode_(opts.tierMode || 'AUTO');
  const preferPro = (opts.preferPro === true);
  const enableSearch = (opts.enableSearch === true);

  const freeApiKey = String(opts.freeApiKey || apiKey || '').trim();
  const paidApiKey = String(opts.paidApiKey || '').trim();
  const usePaidFallback = (opts.usePaidFallback === true);
  const hasSeparatePaidKey = !!(paidApiKey && paidApiKey !== freeApiKey);

  const startedAt = new Date().getTime();
  const maxBudgetMs = (typeof opts.maxBudgetMs === 'number' && opts.maxBudgetMs > 0)
    ? opts.maxBudgetMs
    : 270000;

  let lastError = '';
  let paidRouteAttempted = false;

  // ====================================================
  // 規則 3：專案判定需要使用付費模型／聯網功能時，若已設定付費 Key 則優先嘗試
  // 若無法使用（退訂／無抵用金／權限或異常），無縫退回下方規則 1（免費 Key 流程）
  // ====================================================
  const needsPaidCapability = (tierMode === 'PRO' || tierMode === 'AUTO') && (preferPro || enableSearch);
  if (needsPaidCapability && paidApiKey) {
    paidRouteAttempted = true;
    const paidAvailable = getAvailableGeminiModels_(paidApiKey, 'PAID');
    const paidFlashList = buildTryModelList_(preferredModel, paidAvailable.flash || [], 3, true);
    const helperFlashModel = paidFlashList.length > 0 ? paidFlashList[0] : '';

    if (preferPro) {
      const paidProList = buildTryModelList_(preferredModel, paidAvailable.pro || [], 3, false);
      for (let i = 0; i < paidProList.length; i++) {
        if ((new Date().getTime() - startedAt) >= maxBudgetMs) {
          lastError = 'Timeout（付費路線達總耗時保護上限）';
          break;
        }
        const modelName = paidProList[i];
        const t0 = new Date().getTime();
        if (enableSearch) {
          try {
            const gRes = callGeminiWithGroundingFallback_(paidApiKey, modelName, prompt, helperFlashModel, paidApiKey);
            return { digest: gRes.digest, usedModel: gRes.usedModel + ' [付費Key]' };
          } catch (searchErr) {
            lastError = modelName + ' (付費聯網): ' + summarizeShortError_(searchErr.message);
            if (isAuthOrKeyInvalidError_(searchErr.message)) {
              console.log('付費 Key 驗證無效（耗時 ' + Math.round((new Date().getTime() - t0) / 1000) + ' 秒），立即切換回免費 Key 流程。');
              break;
            }
            console.log('付費 Pro 聯網查證失敗，改採該 Pro 模型純 JSON 備援：' + lastError);
            try {
              const rawJsonOnly = callSingleGeminiRequest_(paidApiKey, modelName, prompt, true, false);
              return {
                digest: extractJsonFromText_(rawJsonOnly),
                usedModel: modelName + ' (純JSON備援) [付費Key]'
              };
            } catch (proErr) {
              lastError = modelName + ' (付費): ' + summarizeShortError_(proErr.message);
              console.log('付費模型 ' + modelName + ' 失敗（耗時 ' + Math.round((new Date().getTime() - t0) / 1000) + ' 秒）：' + lastError);
              if (isAuthOrKeyInvalidError_(proErr.message)) break;
            }
          }
        } else {
          try {
            const rawPro = callSingleGeminiRequest_(paidApiKey, modelName, prompt, true, false);
            return {
              digest: extractJsonFromText_(rawPro),
              usedModel: modelName + ' [付費Key]'
            };
          } catch (proErr) {
            lastError = modelName + ' (付費): ' + summarizeShortError_(proErr.message);
            console.log('付費模型 ' + modelName + ' 失敗（耗時 ' + Math.round((new Date().getTime() - t0) / 1000) + ' 秒）：' + lastError);
            if (isAuthOrKeyInvalidError_(proErr.message)) break;
          }
        }
      }
    } else if (enableSearch) {
      for (let s = 0; s < paidFlashList.length; s++) {
        if ((new Date().getTime() - startedAt) >= maxBudgetMs) {
          lastError = 'Timeout（付費聯網達總耗時保護上限）';
          break;
        }
        const sModel = paidFlashList[s];
        const t0 = new Date().getTime();
        try {
          const sfRes = callGeminiWithGroundingFallback_(paidApiKey, sModel, prompt, helperFlashModel, paidApiKey);
          return { digest: sfRes.digest, usedModel: sfRes.usedModel + ' [付費Key]' };
        } catch (sfErr) {
          lastError = sModel + ' (付費Flash聯網): ' + summarizeShortError_(sfErr.message);
          console.log('付費聯網模型 ' + sModel + ' 失敗（耗時 ' + Math.round((new Date().getTime() - t0) / 1000) + ' 秒）：' + lastError);
          if (isAuthOrKeyInvalidError_(sfErr.message)) break;
        }
      }
    }
    console.log('付費 Key 路線無法完成（' + lastError + '），自動退回免費 Key 動態輪巡流程。');
  }

  // ====================================================
  // 規則 1：優先使用免費 Key 動態輪巡可用模型（純 JSON，不開聯網）
  // ====================================================
  const freeAvailable = getAvailableGeminiModels_(freeApiKey, 'FREE');
  const freeFlashList = buildTryModelList_(preferredModel, freeAvailable.flash || [], 5, true);
  let sawRateLimitOr503 = false;
  let freeLastError = '';
  let budgetExceeded = false;

  for (let j = 0; j < freeFlashList.length; j++) {
    if ((new Date().getTime() - startedAt) >= maxBudgetMs) {
      budgetExceeded = true;
      freeLastError = 'Timeout（已達 4.5 分鐘執行安全上限，主動結束輪巡交由自動補跑處理）';
      console.log(freeLastError);
      break;
    }
    const flashModel = freeFlashList[j];
    const t0 = new Date().getTime();
    try {
      const rawFlash = callSingleGeminiRequest_(freeApiKey, flashModel, prompt, true, false);
      const suffix = paidRouteAttempted ? (' (' + tierMode + '退回免費Key)') : '';
      return {
        digest: extractJsonFromText_(rawFlash),
        usedModel: flashModel + suffix
      };
    } catch (flashErr) {
      freeLastError = flashModel + ': ' + summarizeShortError_(flashErr.message);
      console.log('免費模型 ' + flashModel + ' 失敗（耗時 ' + Math.round((new Date().getTime() - t0) / 1000) + ' 秒）：' + freeLastError);
      if (isRateLimitOrUnavailableError_(flashErr.message)) {
        sawRateLimitOr503 = true;
      }
      if (isAuthOrKeyInvalidError_(flashErr.message)) {
        break;
      }
    }
  }

  lastError = freeLastError || lastError;

  // 僅於遇到 HTTP 429 或 503，且 USE_PAID_FALLBACK=true、已設定不同把付費 Key、
  // 未超時、且前面未在規則 3 已用付費 Key 失敗時，才改用付費 Key 最多重試 1 次（動態挑可用模型）
  const hasRemainingBudget = ((new Date().getTime() - startedAt) < maxBudgetMs);
  if (!budgetExceeded && hasRemainingBudget && sawRateLimitOr503 && usePaidFallback && hasSeparatePaidKey && !paidRouteAttempted) {
    console.log('免費 Key 遇到 429/503 且已開啟 USE_PAID_FALLBACK，改用付費 Key 進行單次備援重試。');
    const paidFallbackAvail = getAvailableGeminiModels_(paidApiKey, 'PAID');
    const paidFallbackCandidates = buildTryModelList_(preferredModel, paidFallbackAvail.flash || [], 3, true);
    const paidFallbackModel = paidFallbackCandidates.length > 0
      ? paidFallbackCandidates[0]
      : ((paidFallbackAvail.pro && paidFallbackAvail.pro.length > 0) ? paidFallbackAvail.pro[0] : 'gemini-flash-latest');
    try {
      const rawPaidRetry = callSingleGeminiRequest_(paidApiKey, paidFallbackModel, prompt, true, false, 0);
      return {
        digest: extractJsonFromText_(rawPaidRetry),
        usedModel: paidFallbackModel + ' (429/503付費Key備援)'
      };
    } catch (paidRetryErr) {
      throw new Error('免費 Key 遇 429/503 後以付費 Key 單次備援重試仍失敗（模型：'
        + paidFallbackModel + '）：' + summarizeShortError_(paidRetryErr.message));
    }
  }

  // ====================================================
  // 規則 2：未設定付費 Key 或未啟用付費備援時，優雅回傳清楚錯誤訊息
  // ====================================================
  const fallbackHint = !paidApiKey
    ? '（未設定付費金鑰 GEMINI_API_KEY_PAID，維持純免費獨立運作）'
    : (!usePaidFallback ? '（USE_PAID_FALLBACK 未開啟）' : '');
  throw new Error('免費金鑰所有候選模型皆呼叫失敗（模式：' + tierMode + '）' + fallbackHint + '。最後錯誤：' + lastError);
}


function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function clearOneTimeRetryTriggers_(retryHandlerName) {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === retryHandlerName) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

function scheduleTransientRetry_(retryHandlerName, errorMessage) {
  if (!isTransientGeminiError_(errorMessage)) {
    return false;
  }
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const props = PropertiesService.getScriptProperties();
  const flagKey = 'RETRY_DATE_' + retryHandlerName;

  if (props.getProperty(flagKey) === todayStr) {
    return false;
  }

  clearOneTimeRetryTriggers_(retryHandlerName);
  ScriptApp.newTrigger(retryHandlerName)
    .timeBased()
    .after(15 * 60 * 1000)
    .create();
  props.setProperty(flagKey, todayStr);
  return true;
}

function runWithAutoRetry_(taskFn, retryHandlerName) {
  try {
    taskFn();
  } catch (err) {
    const scheduled = scheduleTransientRetry_(retryHandlerName, err.message);
    if (scheduled) {
      console.log('偵測到暫時性錯誤，已排定 15 分鐘後自動補跑：' + retryHandlerName);
      return;
    }
    throw err;
  }
}

function retryKnowledgeDigest() {
  clearOneTimeRetryTriggers_('retryKnowledgeDigest');
  runKnowledgeDigest_(false);
}

function retryLifeDigest() {
  clearOneTimeRetryTriggers_('retryLifeDigest');
  runLifeDigest_(false);
}

function retryPolicyDigest() {
  clearOneTimeRetryTriggers_('retryPolicyDigest');
  runPolicyDigest_(false);
}

function retryLiteratureDigest() {
  clearOneTimeRetryTriggers_('retryLiteratureDigest');
  runLiteratureDigest_(false);
  runLiteratureQuizDigest_(false);
}

// ==========================================
// 手動匯出 4 大模組紀錄 JSON 歸檔（寄送附件，零新增權限）
// ==========================================
function safeParseArchiveJson_(rawVal) {
  const s = String(rawVal || '').trim();
  if (!s) return null;
  try {
    return JSON.parse(s);
  } catch (e) {
    return { raw: s };
  }
}

function sanitizeLifeArchiveContent_(rawVal) {
  const parsed = safeParseArchiveJson_(rawVal);
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed) || parsed.raw !== undefined) {
    return parsed;
  }
  const cleaned = {};
  for (const key in parsed) {
    if (!Object.prototype.hasOwnProperty.call(parsed, key)) continue;
    if (key === 'quiz') continue;
    if (key === 'qa_item') {
      if (isValidLifeQaItem_(parsed.qa_item)) {
        cleaned.qa_item = parsed.qa_item;
      }
      continue;
    }
    cleaned[key] = parsed[key];
  }
  return cleaned;
}

function exportArchiveJson() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  const fileStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');

  const knowledgeList = [];
  const kSheet = ss.getSheetByName('歷史與想法');
  if (kSheet && kSheet.getLastRow() >= 2) {
    const kCols = Math.min(13, Math.max(12, kSheet.getLastColumn()));
    const kRows = kSheet.getRange(2, 1, kSheet.getLastRow() - 1, kCols).getValues();
    for (let i = 0; i < kRows.length; i++) {
      const r = kRows[i];
      if (!r[0] && !r[2]) continue;
      knowledgeList.push({
        date: String(r[0] || ''),
        domain: String(r[1] || ''),
        title: String(r[2] || ''),
        userReply: String(r[3] || ''),
        aiNote: String(r[4] || ''),
        status: String(r[5] || ''),
        treeId: String(r[6] || ''),
        depth: Number(r[7]) || 1,
        parentNode: String(r[8] || ''),
        nextOptions: safeParseArchiveJson_(r[9]),
        branchMode: String(r[10] || ''),
        treeStatus: String(r[11] || ''),
        content: kCols >= 13 ? safeParseArchiveJson_(r[12]) : null
      });
    }
  }

  const lifeList = [];
  const lSheet = ss.getSheetByName('生活原理紀錄');
  if (lSheet && lSheet.getLastRow() >= 2) {
    const lCols = Math.min(7, Math.max(6, lSheet.getLastColumn()));
    const lRows = lSheet.getRange(2, 1, lSheet.getLastRow() - 1, lCols).getValues();
    for (let i = 0; i < lRows.length; i++) {
      const r = lRows[i];
      if (!r[0] && !r[2]) continue;
      lifeList.push({
        date: String(r[0] || ''),
        domain: String(r[1] || ''),
        title: String(r[2] || ''),
        userReply: String(r[3] || ''),
        aiNote: String(r[4] || ''),
        status: String(r[5] || ''),
        content: lCols >= 7 ? sanitizeLifeArchiveContent_(r[6]) : null
      });
    }
  }

  const policyList = [];
  const pSheet = ss.getSheetByName('政策拆解紀錄');
  if (pSheet && pSheet.getLastRow() >= 2) {
    const pCols = Math.min(8, Math.max(6, pSheet.getLastColumn()));
    const pRows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, pCols).getValues();
    for (let i = 0; i < pRows.length; i++) {
      const r = pRows[i];
      if (!r[0] && !r[2]) continue;
      policyList.push({
        date: String(r[0] || ''),
        topic: String(r[1] || ''),
        title: String(r[2] || ''),
        userReply: String(r[3] || ''),
        aiNote: String(r[4] || ''),
        status: String(r[5] || ''),
        stageNote: pCols >= 7 ? String(r[6] || '') : '',
        content: pCols >= 8 ? safeParseArchiveJson_(r[7]) : null
      });
    }
  }

  const litList = [];
  const litSheet = ss.getSheetByName('文學賞析紀錄');
  if (litSheet && litSheet.getLastRow() >= 2) {
    const litCols = Math.min(14, Math.max(12, litSheet.getLastColumn()));
    const litRows = litSheet.getRange(2, 1, litSheet.getLastRow() - 1, litCols).getValues();
    for (let i = 0; i < litRows.length; i++) {
      const r = litRows[i];
      if (!r[0] && !r[1]) continue;
      litList.push({
        date: String(r[0] || ''),
        title: String(r[1] || ''),
        authorMeta: String(r[2] || ''),
        category: String(r[3] || ''),
        summary: String(r[4] || ''),
        spirit: String(r[5] || ''),
        quote: String(r[6] || ''),
        similarWorks: String(r[7] || ''),
        modernObservation: String(r[8] || ''),
        masteryStatus: String(r[9] || ''),
        usedQuizTypes: String(r[10] || ''),
        wrongCount: Number(r[11]) || 0,
        content: litCols >= 13 ? safeParseArchiveJson_(r[12]) : null,
        quizBank: litCols >= 14 ? safeParseArchiveJson_(r[13]) : []
      });
    }
  }

  const mapList = [];
  const mapSheet = ss.getSheetByName('概念演化圖');
  if (mapSheet && mapSheet.getLastRow() >= 2) {
    const mRows = mapSheet.getRange(2, 1, mapSheet.getLastRow() - 1, 7).getValues();
    for (let i = 0; i < mRows.length; i++) {
      const r = mRows[i];
      if (!r[0]) continue;
      mapList.push({
        treeId: String(r[0] || ''),
        startDate: String(r[1] || ''),
        lastUpdated: String(r[2] || ''),
        domains: String(r[3] || ''),
        pathText: String(r[4] || ''),
        status: String(r[5] || ''),
        chartImageUrl: String(r[6] || '')
      });
    }
  }

  const archivePayload = {
    schemaVersion: '1.0',
    exportedAt: nowStr,
    timezone: 'Asia/Taipei',
    summary: {
      knowledgeCount: knowledgeList.length,
      lifeCount: lifeList.length,
      policyCount: policyList.length,
      literatureCount: litList.length,
      evolutionMapCount: mapList.length
    },
    modules: {
      knowledge: knowledgeList,
      life: lifeList,
      policy: policyList,
      literature: litList
    },
    evolutionMaps: mapList
  };

  const jsonStr = JSON.stringify(archivePayload, null, 2);
  const fileName = 'daily-brain-archive-' + fileStamp + '.json';
  const blob = Utilities.newBlob(jsonStr, 'application/json', fileName);

  const summaryText = '已匯出每日腦力輸入系統歸檔 JSON（附件：' + fileName + '）\n\n'
    + '- 知識演化樹：' + knowledgeList.length + ' 筆\n'
    + '- 生活原理紀錄：' + lifeList.length + ' 筆\n'
    + '- 政策拆解紀錄：' + policyList.length + ' 筆\n'
    + '- 文學賞析紀錄：' + litList.length + ' 筆\n'
    + '- 概念演化圖：' + mapList.length + ' 條主線\n\n'
    + '此檔案採標準結構化 JSON 格式，可直接用於備份或日後匯入獨立知識圖鑑網頁應用。';

  MailApp.sendEmail({
    to: cfg.email,
    subject: '【每日腦力輸入系統】知識歸檔 JSON 匯出（' + fileStamp + '）',
    body: summaryText,
    attachments: [blob]
  });

  console.log('已將歸檔 JSON 寄送至信箱：' + fileName);
  try {
    ss.toast('已匯出歸檔並寄送附件至信箱：' + fileName, '每日腦力輸入系統', 6);
  } catch (e) {
    // 非試算表 UI 執行時略過 toast
  }
  return archivePayload.summary;
}

// ==========================================
// NotebookLM 友善純文字／Markdown 摘要匯出（寄送附件，零新增權限）
// ==========================================
function cleanForNotebookLm_(str) {
  return String(str || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\x60{3}[\s\S]*?\x60{3}/g, '')
    .replace(/\x60/g, '')
    .replace(/https?:\/\/\S+/g, '')
    .replace(/<[^>]+>/g, '')
    .replace(/[{}[\]]/g, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function formatNotebookLmDate_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function buildNotebookLmMarkdown_(dataBundle) {
  const lines = [];
  lines.push('# 每日腦力輸入系統・知識精華筆記');
  lines.push('');
  lines.push('匯出時間：' + dataBundle.exportedAt + '（Asia/Taipei）');
  lines.push('收錄內容：知識演化樹 ' + dataBundle.knowledge.length + ' 篇、生活原理與答疑 '
    + dataBundle.life.length + ' 篇、政策演進脈絡 ' + dataBundle.policy.length
    + ' 篇、世界經典文學賞析 ' + dataBundle.literature.length + ' 篇。');
  lines.push('');
  lines.push('---');
  lines.push('');

  // 一、知識演化樹
  lines.push('## 一、知識演化樹精選脈絡');
  lines.push('');
  if (dataBundle.evolutionMaps.length > 0) {
    lines.push('### 已累積的知識主線總覽');
    for (let m = 0; m < dataBundle.evolutionMaps.length; m++) {
      const mp = dataBundle.evolutionMaps[m];
      lines.push('- ' + cleanForNotebookLm_(mp.status || mp.treeId) + '（'
        + cleanForNotebookLm_(mp.domains) + '）：' + cleanForNotebookLm_(mp.pathText));
    }
    lines.push('');
  }
  for (let i = 0; i < dataBundle.knowledge.length; i++) {
    const k = dataBundle.knowledge[i];
    const it = (k.content && k.content.item) ? k.content.item : null;
    const title = cleanForNotebookLm_((it && it.title) || k.title);
    if (!title) continue;
    lines.push('### ' + title);
    lines.push('日期：' + k.date + '｜領域：' + cleanForNotebookLm_(k.domain)
      + '｜主線：' + cleanForNotebookLm_(k.treeId) + ' 第 ' + k.depth + ' 層');
    lines.push('');
    if (it) {
      if (it.era) lines.push('時代背景：' + cleanForNotebookLm_(it.era));
      if (it.cause) lines.push('起因與問題意識：' + cleanForNotebookLm_(it.cause));
      if (it.process) lines.push('實驗與推演過程：' + cleanForNotebookLm_(it.process));
      if (it.result) lines.push('關鍵結果與突破：' + cleanForNotebookLm_(it.result));
      if (it.takeaway) lines.push('承上啟下與當代啟示：' + cleanForNotebookLm_(it.takeaway));
    }
    if (k.content && k.content.tree_name) {
      const concepts = (k.content.core_concepts && k.content.core_concepts.length)
        ? k.content.core_concepts.join(' → ')
        : '';
      lines.push('演化樹結案主題：' + cleanForNotebookLm_(k.content.tree_name)
        + (concepts ? ('（核心脈絡：' + cleanForNotebookLm_(concepts) + '）') : ''));
    }
    lines.push('');
  }

  // 二、生活原理與答疑
  lines.push('---');
  lines.push('');
  lines.push('## 二、每日生活原理與答疑筆記');
  lines.push('');
  for (let l = 0; l < dataBundle.life.length; l++) {
    const lf = dataBundle.life[l];
    const content = lf.content;
    if (content && content.items && content.items.length > 0) {
      for (let c = 0; c < content.items.length; c++) {
        const card = content.items[c];
        if (!card || !card.title) continue;
        lines.push('### ' + cleanForNotebookLm_(card.title));
        lines.push('日期：' + lf.date + '｜分類：' + cleanForNotebookLm_(card.tag || '生活常識')
          + '（' + cleanForNotebookLm_(card.domain || lf.domain) + '）');
        lines.push('');
        if (card.core) lines.push('科學原理：' + cleanForNotebookLm_(card.core));
        if (card.example) lines.push('常見踩雷情境：' + cleanForNotebookLm_(card.example));
        if (card.action) lines.push('正確做法：' + cleanForNotebookLm_(card.action));
        if (card.question) lines.push('記憶口訣：' + cleanForNotebookLm_(card.question));
        lines.push('');
      }
      if (content.qa_item && isValidLifeQaItem_(content.qa_item)) {
        const qa = content.qa_item;
        const qList = (qa.answered_questions && qa.answered_questions.length > 0)
          ? qa.answered_questions.join('；')
          : (qa.question_text || '');
        lines.push('### 生活答疑：' + cleanForNotebookLm_(qa.title));
        lines.push('日期：' + lf.date + '｜領域：' + cleanForNotebookLm_(qa.domain || '生活答疑'));
        if (qList) lines.push('對應提問：' + cleanForNotebookLm_(qList));
        lines.push('');
        lines.push('原理解答：' + cleanForNotebookLm_(qa.core));
        if (qa.action) lines.push('具體建議：' + cleanForNotebookLm_(qa.action));
        if (qa.question) lines.push('記憶口訣：' + cleanForNotebookLm_(qa.question));
        lines.push('');
      }
    } else if (lf.title) {
      lines.push('### ' + cleanForNotebookLm_(lf.title));
      lines.push('日期：' + lf.date + '｜領域：' + cleanForNotebookLm_(lf.domain));
      lines.push('');
    }
  }

  // 三、政策演進脈絡
  lines.push('---');
  lines.push('');
  lines.push('## 三、政策演進因果脈絡');
  lines.push('');
  for (let p = 0; p < dataBundle.policy.length; p++) {
    const pol = dataBundle.policy[p];
    const pit = (pol.content && pol.content.item) ? pol.content.item : null;
    const pTitle = cleanForNotebookLm_((pit && pit.title) || pol.title);
    if (!pTitle) continue;
    lines.push('### ' + pTitle);
    lines.push('日期：' + pol.date + '｜議題主軸：' + cleanForNotebookLm_(pol.topic)
      + (pol.stageNote ? ('｜' + cleanForNotebookLm_(pol.stageNote)) : ''));
    lines.push('');
    if (pit) {
      if (pit.era) lines.push('年代背景：' + cleanForNotebookLm_(pit.era));
      if (pit.problem) lines.push('當時問題：' + cleanForNotebookLm_(pit.problem));
      if (pit.approach) lines.push('採用方式：' + cleanForNotebookLm_(pit.approach));
      if (pit.outcome) lines.push('解決與未解情況：' + cleanForNotebookLm_(pit.outcome));
      if (pit.next_problem) lines.push('衍生的新問題：' + cleanForNotebookLm_(pit.next_problem));
      if (pit.next_proposal) lines.push('後續新解法提案：' + cleanForNotebookLm_(pit.next_proposal));
    }
    lines.push('');
  }

  // 四、世界經典文學賞析
  lines.push('---');
  lines.push('');
  lines.push('## 四、世界經典文學賞析');
  lines.push('');
  for (let b = 0; b < dataBundle.literature.length; b++) {
    const bk = dataBundle.literature[b];
    const bc = bk.content;
    const bTitle = cleanForNotebookLm_((bc && bc.title) || bk.title);
    if (!bTitle) continue;
    lines.push('### 《' + bTitle + '》');
    lines.push('日期：' + bk.date + '｜作者與年代：' + cleanForNotebookLm_(bk.authorMeta)
      + '｜文學脈絡：' + cleanForNotebookLm_(bk.category));
    lines.push('');
    if (bc && (bc.summaryBackground || bc.summarySituation || bc.summaryTurningPoint)) {
      lines.push('內容簡介：' + cleanForNotebookLm_(
        (bc.summaryBackground || '') + '\n' + (bc.summarySituation || '') + '\n' + (bc.summaryTurningPoint || '')
      ));
    } else if (bk.summary) {
      lines.push('內容簡介：' + cleanForNotebookLm_(bk.summary));
    }
    const spiritTxt = (bc && bc.spirit) ? bc.spirit : bk.spirit;
    if (spiritTxt) lines.push('作品精神：' + cleanForNotebookLm_(spiritTxt));
    if (bc && bc.quote) {
      lines.push('經典金句：' + cleanForNotebookLm_(bc.quote));
      if (bc.quoteAnalysis) lines.push('金句賞析：' + cleanForNotebookLm_(bc.quoteAnalysis));
    } else if (bk.quote) {
      lines.push('經典金句與賞析：' + cleanForNotebookLm_(bk.quote));
    }
    if (bc && bc.similarWorks && bc.similarWorks.length > 0) {
      const simParts = [];
      for (let sw = 0; sw < bc.similarWorks.length; sw++) {
        const sObj = bc.similarWorks[sw];
        if (!sObj || !sObj.title) continue;
        simParts.push('《' + cleanForNotebookLm_(sObj.title) + '》（'
          + cleanForNotebookLm_(sObj.authorAndEra) + '）：' + cleanForNotebookLm_(sObj.comparison));
      }
      if (simParts.length > 0) {
        lines.push('類似作品對照：' + simParts.join('；'));
      }
    } else if (bk.similarWorks) {
      lines.push('類似作品對照：' + cleanForNotebookLm_(bk.similarWorks));
    }
    const obsTxt = (bc && bc.modernObservation) ? bc.modernObservation : bk.modernObservation;
    if (obsTxt) lines.push('當代世界觀察點：' + cleanForNotebookLm_(obsTxt));
    lines.push('');
  }

  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}

function exportNotebookLmMarkdown() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  const fileStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');

  const knowledgeList = [];
  const kSheet = ss.getSheetByName('歷史與想法');
  if (kSheet && kSheet.getLastRow() >= 2) {
    const kCols = Math.min(13, Math.max(12, kSheet.getLastColumn()));
    const kRows = kSheet.getRange(2, 1, kSheet.getLastRow() - 1, kCols).getValues();
    for (let i = 0; i < kRows.length; i++) {
      const r = kRows[i];
      if (!r[0] && !r[2]) continue;
      knowledgeList.push({
        date: formatNotebookLmDate_(r[0]),
        domain: String(r[1] || ''),
        title: String(r[2] || ''),
        treeId: String(r[6] || ''),
        depth: Number(r[7]) || 1,
        content: kCols >= 13 ? safeParseArchiveJson_(r[12]) : null
      });
    }
  }

  const lifeList = [];
  const lSheet = ss.getSheetByName('生活原理紀錄');
  if (lSheet && lSheet.getLastRow() >= 2) {
    const lCols = Math.min(7, Math.max(6, lSheet.getLastColumn()));
    const lRows = lSheet.getRange(2, 1, lSheet.getLastRow() - 1, lCols).getValues();
    for (let i = 0; i < lRows.length; i++) {
      const r = lRows[i];
      if (!r[0] && !r[2]) continue;
      lifeList.push({
        date: formatNotebookLmDate_(r[0]),
        domain: String(r[1] || ''),
        title: String(r[2] || ''),
        content: lCols >= 7 ? sanitizeLifeArchiveContent_(r[6]) : null
      });
    }
  }

  const policyList = [];
  const pSheet = ss.getSheetByName('政策拆解紀錄');
  if (pSheet && pSheet.getLastRow() >= 2) {
    const pCols = Math.min(8, Math.max(6, pSheet.getLastColumn()));
    const pRows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, pCols).getValues();
    for (let i = 0; i < pRows.length; i++) {
      const r = pRows[i];
      if (!r[0] && !r[2]) continue;
      policyList.push({
        date: formatNotebookLmDate_(r[0]),
        topic: String(r[1] || ''),
        title: String(r[2] || ''),
        stageNote: pCols >= 7 ? String(r[6] || '') : '',
        content: pCols >= 8 ? safeParseArchiveJson_(r[7]) : null
      });
    }
  }

  const litList = [];
  const litSheet = ss.getSheetByName('文學賞析紀錄');
  if (litSheet && litSheet.getLastRow() >= 2) {
    const litCols = Math.min(13, Math.max(12, litSheet.getLastColumn()));
    const litRows = litSheet.getRange(2, 1, litSheet.getLastRow() - 1, litCols).getValues();
    for (let i = 0; i < litRows.length; i++) {
      const r = litRows[i];
      if (!r[0] && !r[1]) continue;
      litList.push({
        date: formatNotebookLmDate_(r[0]),
        title: String(r[1] || ''),
        authorMeta: String(r[2] || ''),
        category: String(r[3] || ''),
        summary: String(r[4] || ''),
        spirit: String(r[5] || ''),
        quote: String(r[6] || ''),
        similarWorks: String(r[7] || ''),
        modernObservation: String(r[8] || ''),
        content: litCols >= 13 ? safeParseArchiveJson_(r[12]) : null
      });
    }
  }

  const mapList = [];
  const mapSheet = ss.getSheetByName('概念演化圖');
  if (mapSheet && mapSheet.getLastRow() >= 2) {
    const mRows = mapSheet.getRange(2, 1, mapSheet.getLastRow() - 1, 6).getValues();
    for (let i = 0; i < mRows.length; i++) {
      const r = mRows[i];
      if (!r[0]) continue;
      mapList.push({
        treeId: String(r[0] || ''),
        domains: String(r[3] || ''),
        pathText: String(r[4] || ''),
        status: String(r[5] || '')
      });
    }
  }

  const mdContent = buildNotebookLmMarkdown_({
    exportedAt: nowStr,
    knowledge: knowledgeList,
    life: lifeList,
    policy: policyList,
    literature: litList,
    evolutionMaps: mapList
  });

  const fileName = 'daily-brain-notebooklm-' + fileStamp + '.md';
  const blob = Utilities.newBlob(mdContent, 'text/markdown', fileName);

  const mailBody = '已匯出適合上傳 NotebookLM 製作通勤語音摘要的乾淨 Markdown 檔案（附件：' + fileName + '）。\n\n'
    + '本次已自動過濾 JSON 標籤、程式符號、隨堂考題庫與你的個人回信筆記，僅保留乾淨的知識正文：\n'
    + '- 知識演化樹：' + knowledgeList.length + ' 篇（含 ' + mapList.length + ' 條概念脈絡）\n'
    + '- 生活原理與答疑：' + lifeList.length + ' 篇\n'
    + '- 政策演進脈絡：' + policyList.length + ' 篇\n'
    + '- 世界經典文學賞析：' + litList.length + ' 篇\n\n'
    + '下載附件後直接拖曳至 NotebookLM 即可產生 Audio Overview 語音導覽！';

  MailApp.sendEmail({
    to: cfg.email,
    subject: '【每日腦力輸入系統】NotebookLM 知識摘要匯出（' + fileStamp + '）',
    body: mailBody,
    attachments: [blob]
  });

  console.log('已將 NotebookLM 友善摘要寄送至信箱：' + fileName);
  try {
    ss.toast('已匯出 NotebookLM 摘要並寄送至信箱：' + fileName, '每日腦力輸入系統', 6);
  } catch (e) {
    // 非試算表 UI 執行時略過 toast
  }
  return {
    fileName: fileName,
    knowledgeCount: knowledgeList.length,
    lifeCount: lifeList.length,
    policyCount: policyList.length,
    literatureCount: litList.length
  };
}

