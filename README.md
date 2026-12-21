繁體中文 | [English](README.en.md)

# 破音字標注 Poyinzi

Google Docs™ 注音排版、破音字校正與純國字切換工具（v2.0.0）

- **官方網站**：<https://toobuzy.dev/Poyinzi/>
- **Google Workspace Marketplace**：[前往免費安裝 破音字標注 Poyinzi](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)
- **隱私權政策**：[privacy.html](privacy.html)（線上版：<https://toobuzy.dev/Poyinzi/privacy.html>）

![破音字標注 Poyinzi 橫幅預覽](images/banner.jpg)

## 專案簡介

本儲存庫為 **破音字標注 Poyinzi** 的官方網站（GitHub Pages）。Poyinzi 是一款專為教育工作者與繁體中文教材製作設計的免費 Google Docs™ 擴充功能，整合三種 Bpmf 注音字型套用、4 層多音字掃描校正、無痛「注／純國字」切換、個人字典與選用台灣教育部標準 Gemini AI 上下文判讀。

## 主要功能

- **一鍵套用三種 Bpmf 注音字型**：快速套用 `Bpmf Zihi Kai Std`（字嗨注音標楷）、`Bpmf Huninn`（粉圓）與 `Bpmf Iansui`（芫荽）。支援反白範圍；未反白時自動套用全文並保留原字體大小。
- **「注／純」一鍵切換與單字去注音**：透過字嗨注音字型內建的 `U+E01E0`（`.ss00`）變體選擇符，在不更換字型、不跳行跑版的前提下，將選取範圍或全文轉為純國字（選單與歡迎頁皆提供 `純標楷`、`純粉圓`、`純芫荽`）。點選「注」或重套注音字型即可立即還原；每張破音字卡片選項末端亦內建「純國字」供局部隱藏注音。
- **4 層多音字掃描範圍與本地詞庫推薦**：
  - **爭議（163 字）**：2024 教育部《國語一字多音審訂表》常用語音調查報告具爭議字
  - **審訂（578 字）**：民國 101 年《國語一字多音審訂表》初稿
  - **常用（668 字，預設）**：常用核心破音字
  - **全部（3,235 字）**：完整多音字庫，其中 **531 字** 內建本地詞庫比對推薦規則
- **雙向一鍵定位與保留格式批次寫回**：點選側邊欄卡片可同步反白定位至文件該字；點擊工具列「定位」準星鈕可依游標或選取處捲動到對應卡片。批次套用嚴格由後往前寫回並保留粗體、顏色與底色格式。
- **個人字典與雙隱藏模式**：
  - 卡片右上角一鍵 `+` 加入或移除預設讀音，附狀態列即時「復原」
  - 專屬管理頁支援國字與免聲調注音搜尋、4–8 欄字體縮放、多選與滑鼠拖曳圈選批次刪除
  - 支援 JSON 匯出／匯入（匿名 ID 檔名），匯入前顯示新增／變更／相同／覆蓋移除差異預覽，可選「合併」或「覆蓋」
  - 支援兩種隱藏模式：字間虛線（inline）與折疊膠囊（capsule，可置頂或置底）
- **9 組自訂快捷鍵與精簡介面模式**：支援錄製上／下／左／右、確認、讀／套、AI、加入字典、展開隱藏共 9 組快捷鍵（中英文輸入法皆適用），搭配數字鍵 `1–9` 快選讀音。設定頁可開啟「在首頁隱藏底部連結列」精簡模式，將「注／純／定位／設定」收合至操作列右側。
- **本地優先隱私＋選用 BYOK Gemini AI 判讀**：核心掃描與詞庫比對全程於 Google Apps Script 環境內完成，不設開發者外部伺服器，僅請求 `documents.currentonly` 與 `script.container.ui` 兩項必要權限。選用的 Gemini AI（`gemini-3.5-flash-lite`）預設關閉，需填入自備 API Key 並勾選同意書才會啟用；會以完整段落＋前後鄰句分批送出（每批最多 40 目標字 / 2,200 字元），依台灣教育部《重編國語辭典修訂本》與《國語一字多音審訂表》標準判讀，並自動跳過個人字典與手動確認項（詳見[隱私權政策](privacy.html)）。

## 介面預覽

![破音字標注 Poyinzi 品牌總覽與一鍵注音排版](images/showcase/zh-tw/01-hero-zhuyin.webp)

| 注音・純國字一鍵切換（標楷・粉圓・芫荽） | 智慧破音字偵測與 4 層掃描 |
| :---: | :---: |
| ![純國字切換：字嗨注音標楷、粉圓、芫荽](images/showcase/zh-tw/02-pure-hanzi.webp) | ![一鍵掃描全文精準抓出破音字](images/showcase/zh-tw/03-heteronym-scan.webp) |

| 一鍵選音與批次更新 | 個人詞庫與偏好設定 |
| :---: | :---: |
| ![點選正確讀音並批次寫回文件](images/showcase/zh-tw/04-reading-select.webp) | ![個人詞庫管理與預設字型掃描設定](images/showcase/zh-tw/05-personal-dict.webp) |

## 安裝與使用方式

### 安裝步驟
1. 前往 [Google Workspace Marketplace 頁面](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)。
2. 點擊「安裝」並選擇 Google 帳號完成授權。
3. 開啟任一份 Google 文件™，於上方「擴充功能 (Extensions)」選單即可找到「破音字標注 Poyinzi」。

### 使用流程
1. **套用注音字型（反白或全文）**：於側邊欄歡迎頁或 `擴充功能 → 破音字標注 Poyinzi → 一鍵套用注音字型` 選擇字嗨注音標楷、粉圓或芫荽；亦可使用 `轉成純國字（去注音）`。
2. **掃描破音字**：開啟側邊欄後，反白文字或直接點擊「讀取」（掃描全文），可於設定頁切換 4 層掃描範圍。
3. **校正與批次套用**：確認各處讀音（可點選卡片定位、按 `+` 收進個人字典、使用快捷鍵或選用 Gemini AI），最後點擊「一鍵套用」寫回文件。需要無注音版本時，點擊「純」即可隱藏注音，點擊「注」可還原。

### 常見問題（找不到外掛？）
- **為什麼在 Chrome 擴充功能裡找不到破音字標注 Poyinzi？**  
  本工具是 **Google 文件™（Google Docs™）專屬外掛**，不是 Chrome 瀏覽器擴充功能，因此不會出現在 Chrome 網址列右側的擴充功能列或擴充功能清單中。
- **安裝完成後要從哪裡開啟？**  
  請先**重新整理**已開啟的 Google 文件™分頁，再從文件上方選單點擊 **擴充功能（Extensions）→ 破音字標注 Poyinzi**。
- **我已經用個人帳號安裝了，為什麼還是看不到？**  
  若瀏覽器同時登入多個 Google 帳號，請確認開啟文件的帳號與安裝外掛的帳號一致；若使用學校或公司帳號，外掛可能受 Google Workspace 管理員政策限制。

## 儲存庫結構

```text
.
├── index.html                  # 官方網站主頁（Logo Hero、內建精簡互動試玩區、可點擊設定元件與 SEO）
├── privacy.html                # 隱私權政策頁面
├── README.md                   # 繁體中文說明文件
├── README.en.md                # 英文說明文件
├── images/                     # 官網與 Marketplace 雙語展示截圖、Logo 封面
│   ├── showcase/
│   │   ├── zh-tw/              # 繁體中文 5 張 1280×800 展示圖（PNG + WebP）
│   │   └── en/                 # 英文 5 張 1280×800 展示圖（PNG + WebP）
│   ├── hero-workspace.{png,webp}
│   ├── feature-pure-hanzi-zoom.webp
│   ├── feature-personal-dict.webp
│   ├── feature-settings-ai.webp
│   ├── og-cover.jpg
│   ├── banner.jpg
│   ├── logo-mark.png
│   └── logo.jpg
```

### 重新渲染官網視覺素材

```bash
cd scripts/render-assets
npm install
npx playwright install chromium
node render.mjs
```

## 支援與回饋

如果有任何問題、建議或回報，歡迎透過以下方式聯絡：

- **支援表單**：[Google 表單](https://forms.gle/PdeWb9z8v6pLjBLv7)
- **聯絡信箱**：[brianhung0975@gmail.com](mailto:brianhung0975@gmail.com)

## 資料來源與授權聲明

本工具使用之字型與破音字資料，依各來源授權條款與標示規範使用：

- **注音字型**：`Bpmf Zihi Kai Std`（字嗨注音標楷）、`Bpmf Huninn`（粉圓）、`Bpmf Iansui`（芫荽），源自 But Ko（ButTaiwan）的 [ButTaiwan/bpmfvs](https://github.com/ButTaiwan/bpmfvs) 專案（**SIL OFL 1.1**）；「字嗨」為 ButTaiwan 註冊商標。
- **破音字與詞庫資料**：延伸自 [ButTaiwan/bpmfvs](https://github.com/ButTaiwan/bpmfvs) 之 `phonic_table_Z.txt` 與 `poyin_db.txt`（Copyright 2020 But Ko，依 [Apache License, Version 2.0](https://www.apache.org/licenses/LICENSE-2.0) 授權）。
- **修改說明**：將上述原始文字表轉製為精簡 JSON 格式供側邊欄前端掃描，並結合中華民國教育部審訂資料加上分級標記。
- **讀音審訂參考資料**：中華民國教育部《國語一字多音審訂表》101 年初稿、2024 常用語音調查報告與取音差異表。

## 授權與聲明

© 2026 破音字標注 Poyinzi. 版權所有。

Google Docs™ and Google Drive™ are trademarks of Google LLC. 本外掛與 Google LLC 無隸屬或背書關係。
