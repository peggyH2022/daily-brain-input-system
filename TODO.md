# 每日腦力輸入系統｜待辦與進度清單 (TODO.md)

## 已完成項目

### 核心架構與四大模組
- [x] 四大推播模組上線並採凌晨錯峰排程（知識演化樹、每日生活原理、政策演進脈絡、每週文學賞析與隨堂考）
- [x] 全面升級為獨立 Web App 互動網頁（支援手機螢幕與觸控按鈕，場次保存期限 60 天）
- [x] 生活原理答疑區（`LIFE_QUESTION_POOL_JSON`）與常駐隨手提問網址（`?token=...&mode=life_qa`），支援 AI 同原理提問整併
- [x] 知識演化樹 3+1 隨機探索、靈感同源歸納（僅清除 `used_thought_indices`）、結案成就解鎖卡與第 1 層源頭概念命名
- [x] 政策演進脈絡 v2.4 短連載（5 段因果、預設 3 期、滿期未指定則自動輪換領域）
- [x] 防囤信保護機制（未作答自動略過；文學僅擋未作答隨堂考）與 `runWithAutoRetry_` 15 分鐘自動補跑
- [x] OAuth 轉 GCP 正式環境並精簡 `appsscript.json` 為 4 項最小權限（已移除 `gmail.readonly`）
- [x] 清理歷史殘留函式與舊屬性鍵值

### 本次優化項目（2026-12）
- [x] 實作 `TIER_MODE`（`AUTO` / `FREE` / `PRO`）免費／付費雙模式與試算表選單一鍵切換（`setTierAuto` / `setTierFree` / `setTierPro`）
- [x] 升級動態模型輪巡＋`CacheService` 6 小時快取（不寫死單一模型版本號），並支援政策與生活模組的可選聯網查證與兩段式相容保護
- [x] 強化 `buildAndSaveTreeMap_` 的 `concept_mermaid` 特殊符號清洗、網址長度檢查與安全備援，信件內一律附上純文字節點脈絡
- [x] 強化 `Literature.gs` 回傳缺欄檢查（改為明確報錯並交由 `runWithAutoRetry_` 自動補跑），並統一共用設定與 `TIER_MODE`
- [x] 同步 `setupSystem` 與 4 個紀錄分頁初始化表頭至現行完整 JSON 欄位（M / G / H / M+N），既有資料零破壞
- [x] 新增 `exportArchiveJson()`，透過信件附件一鍵匯出 4 大模組紀錄與概念演化圖（維持零新增 OAuth 權限）
- [x] 補強「生活原理紀錄」G 欄歸檔格式（移除 `quiz`、省略空 `qa_item`、誤塞 `items` 移出補位、無效答疑不誤刪疑問池、舊資料匯出自動過濾）
- [x] 實作「分工用模」策略（`PRO`/`AUTO` 下僅高價值長文／隨堂考／答疑歸納優先用 Pro，一般任務與兩段式第一段查證維持 Flash 節省抵免額，`FREE` 全免費降級不受影響）
- [x] 新增 `exportNotebookLmMarkdown()` 與試算表選單項目，一鍵匯出不含 JSON 與程式符號的乾淨 `.md` 摘要附件供 NotebookLM 通勤語音使用
- [x] 將動態 `WEB_SESSION_*` 全面改存至試算表隱藏分頁「互動場次紀錄」（含 `migrateWebSessionsToSheet()` 一次性安全搬移工具與過渡期相容），大幅精簡指令碼屬性方便後台修改 `GEMINI_API_KEY`
- [x] 建立 `SPEC.md`、`TODO.md`、`README.md`、`SETUP_GUIDE.md`、`.gitignore`、`demo/index.html` 靜態預覽頁，並更新根目錄 `PORTFOLIO.md`

---

## 待辦與後續規劃

### 短期（上線與分享前確認）
- [x] 將本次更新同步推送至個人 Google Apps Script 專案（固定 Deployment ID 升級至 v2.7 `@10`），並完成 `migrateWebSessionsToSheet()` 搬移與指令碼屬性清理
- [x] 準備空白公開範本 Google 試算表，並將 `/copy` 連結填入 `README.md` 與 `SETUP_GUIDE.md`
- [ ] 實測一次 `testPolicyDigest` 與 `testLifeDigest`（分別在 `FREE` 與 `AUTO` 模式下確認模型選擇與聯網降級表現）
- [ ] 建立 GitHub 遠端 Repo 並推送初始版本，開啟 GitHub Pages（指向 `demo/`）以公開展示靜態互動預覽頁

### 中長期延伸方向
- [ ] 獨立知識圖鑑網頁版（PWA）：直接匯入 `exportArchiveJson()` 產出的 JSON 歸檔，提供離線瀏覽成就樹、關鍵字搜尋與錯題複習
- [ ] 個人學習統計儀表板：依月份統計各領域閱讀分佈、測驗正確率與成就解鎖總數
- [ ] 支援使用者自訂排程偏好（例如將文學隨堂考改為每週多次或單純只開部分模組）
