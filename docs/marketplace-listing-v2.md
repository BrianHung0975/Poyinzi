# Google Cloud Console & Workspace Marketplace Listing Checklist (v2.0)

Use this checklist when updating the **Poyinzi (破音字標注 Poyinzi)** OAuth configuration and Google Workspace Marketplace SDK store listing for v2.0.

---

## 1. OAuth Scope Cleanup

Ensure both the **Google Cloud Console → OAuth consent screen → Scopes** and **Google Workspace Marketplace SDK → App Configuration → OAuth Scopes** match `appsscript.json` exactly.

### Scopes to REMOVE
Remove these unused identity scopes so Google does not request unnecessary personal email or profile access during installation:
- [ ] `https://www.googleapis.com/auth/userinfo.email`
- [ ] `https://www.googleapis.com/auth/userinfo.profile`

### Scopes to KEEP
Keep only these two minimal scopes:
- [ ] `https://www.googleapis.com/auth/documents.currentonly`
- [ ] `https://www.googleapis.com/auth/script.container.ui`

---

## 2. Updated Store Listing URLs

Update the URLs in **Google Workspace Marketplace SDK → Store Listing** (and OAuth Consent Screen authorized links):

| Field | URL |
| :--- | :--- |
| **Homepage / Application URL** | `https://toobuzy.dev/Poyinzi/` |
| **Privacy Policy URL** | `https://toobuzy.dev/Poyinzi/privacy.html` |
| **Terms of Service URL** | `https://toobuzy.dev/Poyinzi/#terms` |
| **Support URL** | `https://forms.gle/PdeWb9z8v6pLjBLv7` |

---

## 3. Store Listing Copy — Traditional Chinese (`zh-TW`)

### App Title (`zh-TW`)
```text
破音字標注 Poyinzi
```

### Short Description (`zh-TW`, ≤ 100 characters)
```text
Google 文件注音排版與破音字校正：3 款 Bpmf 注音字型、一鍵純國字、4 層掃描、個人字典與選用 Gemini AI。
```

### Detailed Description (`zh-TW`)
```text
「破音字標注 Poyinzi」是專為台灣教師、家長與教材編寫者打造的 Google 文件™（Google Docs™）注音排版與破音字校正擴充功能。免下載字型，分享文件或匯出 PDF 後，對方不需安裝外掛或字型也能正常顯示注音。

【核心功能】
• 一鍵套用 3 款 Bpmf 字嗨注音字型
  支援 Bpmf Zihi Kai Std（標楷）、Bpmf Huninn（粉圓）、Bpmf Iansui（芫荽），選取文字即套用選取範圍，未選取文字時可一鍵套用整份文件（含頁首、頁尾與註腳）。

• 一鍵切換純國字（保留原字型與行距）
  利用 Bpmf 字型內建機制，在「注音」與「純國字」之間快速切換，不更換原本字型、不跑版，輕鬆產出學習單、考卷與教師解答版。

• 全文或選取範圍批次掃描（含頁首、頁尾與註腳）
  自動掃描文件中的破音字並於側邊欄列出上下文卡片，點選即可批次套用讀音並保留原本文字格式；預設一併涵蓋文件本文、主頁首、主頁尾與註腳，亦可於設定中自由開關。

• 4 層多音字掃描範圍與內建詞庫推薦
  提供「爭議（163 字）」、「審訂（578 字）」、「常用（668 字，預設）」與「全部（3,235 字）」四種掃描範圍，並內建 531 字本地詞庫推薦，大幅減少逐字比對時間。

• 個人字典與本機 JSON 備份匯出入
  一鍵將常用詞條與習慣讀音加入個人字典，支援免聲調注音搜尋、欄位縮放與刪除模式；可於瀏覽器本機匯出與匯入 JSON 備份檔（含差異預覽，支援合併或覆蓋），方便備份或與同事分享。

• 選用 Gemini AI 上下文輔助判讀（預設關閉）
  核心功能完全免費且免金鑰、於本地沙盒執行。若需要更進階的語境判讀，可選用自備 Google AI Studio Gemini API Key 並於勾選同意書後啟用 AI 輔助（AI 判讀仍可能出錯，套用前請人工確認）。

【隱私與最小權限設計】
• 僅請求 2 項最小必要權限（documents.currentonly 與 script.container.ui），僅存取目前開啟的文件，無法存取其他 Google Drive™ 檔案，也不會請求您的電子郵件或個人資料。
• 零開發者外部伺服器：所有核心掃描與轉換皆在 Google Apps Script 環境內完成，個人設定與字典僅保存在您個人帳號隔離的儲存空間。

【致謝與授權】
注音字型與破音字基礎資料源自 But Ko（ButTaiwan）之開源專案 ButTaiwan/bpmfvs（SIL OFL 1.1 / Apache-2.0），並結合中華民國教育部多音字審訂與調查參考資料。
```

---

## 4. Store Listing Copy — English (`en-US`)

### App Title (`en-US`)
```text
Poyinzi — Zhuyin & Heteronym Helper
```

### Short Description (`en-US`, ≤ 100 characters)
```text
Zhuyin fonts, 1-click Pure Hanzi, 4-tier heteronym scan, personal dictionary & optional Gemini AI.
```

### Detailed Description (`en-US`)
```text
Poyinzi is a free Google Docs™ Editor Add-on built for educators, parents, and curriculum authors working with Traditional Chinese and Zhuyin (Bopomofo). Recipients viewing shared Google Docs or exported PDFs see crisp Zhuyin annotations with no add-on or font installation required.

Key Features
• 3 Open-Source Bpmf Zhuyin Fonts in 1 Click
  Apply Bpmf Zihi Kai Std, Bpmf Huninn, or Bpmf Iansui to selected text or the entire active document—including primary header, footer, and footnotes.

• 1-Click Pure Hanzi Conversion (Same Font & Layout)
  Toggle between Zhuyin and Pure Hanzi without switching font families or breaking line spacing—ideal for producing student worksheets and answer keys from a single document.

• Full-Document or Selection Batch Scanning
  Scan selected text or the whole document (body plus primary header, footer, and footnotes when enabled, default ON). Review context cards in the sidebar and batch-apply readings while preserving original text formatting.

• 4-Tier Heteronym Scan Scopes
  Choose from Disputed (163 chars), MOE 101 Draft (578 chars), Common (668 chars, default), or All (3,235 chars) with built-in local phrase hints (531 characters) to speed up proofreading.

• Personal Dictionary with Local JSON Import/Export
  Save preferred character readings to your Personal Dictionary with tone-free Zhuyin search, adjustable grid columns, and delete mode. Export and import JSON backups locally in your browser with diff preview (Merge or Overwrite) to back up or share with colleagues.

• Optional Gemini AI Context Disambiguation (Off by Default)
  All core features run locally with no API key required. For long passages, optionally enter your own Google AI Studio Gemini API key and accept the consent notice to get AI reading suggestions (always review before applying).

Privacy-First Architecture
• Minimal OAuth Scopes: Requests only documents.currentonly and script.container.ui. Poyinzi can only access the currently open document upon your action—never other Google Drive™ files, and never your email or profile info.
• Zero Developer Servers: Core scanning and phonetic conversion run inside Google Apps Script, with preferences and dictionary entries isolated to your own Google account.

Attribution
Bpmf Zhuyin fonts and base heteronym data are derived from But Ko's (ButTaiwan) open-source ButTaiwan/bpmfvs project (SIL OFL 1.1 / Apache-2.0), enriched with Taiwan MOE heteronym reference scopes.
```
