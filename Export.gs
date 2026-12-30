// ====================================================
// Export.gs：知識歸檔 JSON 與 NotebookLM 友善摘要匯出（共用讀取器）
// 說明：透過既有寄信權限以附件寄出，零新增 Google Drive 權限，
//      且一律排除隱藏分頁「互動場次紀錄」與生活原理舊列中的 quiz 欄位。
// ====================================================

function formatSheetDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function formatNotebookLmDate_(val) {
  return formatSheetDate_(val);
}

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

/**
 * 共用歸檔讀取器：一次彙整 4 個紀錄分頁與概念演化圖（日期統一轉 yyyy-MM-dd）
 */
function collectAllArchiveData_(ss) {
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

  const knowledgeList = [];
  const kSheet = ss.getSheetByName('歷史與想法');
  if (kSheet && kSheet.getLastRow() >= 2) {
    const kCols = Math.min(13, Math.max(12, kSheet.getLastColumn()));
    const kRows = kSheet.getRange(2, 1, kSheet.getLastRow() - 1, kCols).getValues();
    for (let i = 0; i < kRows.length; i++) {
      const r = kRows[i];
      if (!r[0] && !r[2]) continue;
      knowledgeList.push({
        date: formatSheetDate_(r[0]),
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
        date: formatSheetDate_(r[0]),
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
        date: formatSheetDate_(r[0]),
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
        date: formatSheetDate_(r[0]),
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
        startDate: formatSheetDate_(r[1]),
        lastUpdated: formatSheetDate_(r[2]),
        domains: String(r[3] || ''),
        pathText: String(r[4] || ''),
        status: String(r[5] || ''),
        chartImageUrl: String(r[6] || '')
      });
    }
  }

  return {
    exportedAt: nowStr,
    knowledge: knowledgeList,
    life: lifeList,
    policy: policyList,
    literature: litList,
    evolutionMaps: mapList
  };
}

function exportArchiveJson() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadBaseConfig_(ss);
  const fileStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');
  const bundle = collectAllArchiveData_(ss);

  const archivePayload = {
    schemaVersion: '1.0',
    exportedAt: bundle.exportedAt,
    timezone: 'Asia/Taipei',
    summary: {
      knowledgeCount: bundle.knowledge.length,
      lifeCount: bundle.life.length,
      policyCount: bundle.policy.length,
      literatureCount: bundle.literature.length,
      evolutionMapCount: bundle.evolutionMaps.length
    },
    modules: {
      knowledge: bundle.knowledge,
      life: bundle.life,
      policy: bundle.policy,
      literature: bundle.literature
    },
    evolutionMaps: bundle.evolutionMaps
  };

  const jsonStr = JSON.stringify(archivePayload, null, 2);
  const fileName = 'daily-brain-archive-' + fileStamp + '.json';
  const blob = Utilities.newBlob(jsonStr, 'application/json', fileName);

  const summaryText = '已匯出每日腦力輸入系統歸檔 JSON（附件：' + fileName + '）\n\n'
    + '- 知識演化樹：' + bundle.knowledge.length + ' 筆\n'
    + '- 生活原理紀錄：' + bundle.life.length + ' 筆\n'
    + '- 政策拆解紀錄：' + bundle.policy.length + ' 筆\n'
    + '- 文學賞析紀錄：' + bundle.literature.length + ' 筆\n'
    + '- 概念演化圖：' + bundle.evolutionMaps.length + ' 條主線\n\n'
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
  const fileStamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');
  const bundle = collectAllArchiveData_(ss);
  const mdContent = buildNotebookLmMarkdown_(bundle);

  const fileName = 'daily-brain-notebooklm-' + fileStamp + '.md';
  const blob = Utilities.newBlob(mdContent, 'text/markdown', fileName);

  const mailBody = '已匯出適合上傳 NotebookLM 製作通勤語音摘要的乾淨 Markdown 檔案（附件：' + fileName + '）。\n\n'
    + '本次已自動過濾 JSON 標籤、程式符號、隨堂考題庫與你的個人回信筆記，僅保留乾淨的知識正文：\n'
    + '- 知識演化樹：' + bundle.knowledge.length + ' 篇（含 ' + bundle.evolutionMaps.length + ' 條概念脈絡）\n'
    + '- 生活原理與答疑：' + bundle.life.length + ' 篇\n'
    + '- 政策演進脈絡：' + bundle.policy.length + ' 篇\n'
    + '- 世界經典文學賞析：' + bundle.literature.length + ' 篇\n\n'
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
    knowledgeCount: bundle.knowledge.length,
    lifeCount: bundle.life.length,
    policyCount: bundle.policy.length,
    literatureCount: bundle.literature.length
  };
}
