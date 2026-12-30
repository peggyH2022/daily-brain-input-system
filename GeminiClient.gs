// ====================================================
// GeminiClient.gs：Gemini API 動態模型輪巡、快取與雙金鑰分流／備援
// 規範：
// 1. 嚴禁寫死單一模型版本號，免費／付費金鑰分開動態輪巡並快取 6 小時。
// 2. 穩定正式版優先於 preview / exp 測試版。
// 3. 付費任務（PRO/AUTO 且需 Pro 或聯網）優先用付費 Key，失敗自動退回免費 Key。
// 4. 免費 Key 輪巡失敗僅於 HTTP 429/503 且 USE_PAID_FALLBACK=true 時，
//    以不同把付費 Key 最多重試 1 次；未設付費 Key 時優雅回報錯誤獨立運作。
// 5. 內建 401/403 快退、Timeout 快切、4.5 分鐘時間安全線與日誌金鑰遮罩。
// ====================================================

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
  // 穩定正式版大幅優先於 preview / exp 測試版，避免免費層被限流較嚴或較慢的測試版卡住逾時
  if (name.indexOf('preview') === -1 && name.indexOf('exp') === -1) {
    score += 1000;
  }
  const verMatch = name.match(/gemini-(\d+(?:\.\d+)?)/);
  if (verMatch) score += parseFloat(verMatch[1]) * 100;
  if (name.indexOf('lite') === -1) score += 20;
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
